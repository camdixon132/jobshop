Attribute VB_Name = "modInvLines_Core"
Option Explicit

'==========================================================
' Inventory Master (tblInvMaster) - core operations
'
' - Add inventory rows (receipts/adjustments)
' - Consume FIFO from inventory (reduces Qty on oldest rows first)
' - Recalculate derived tool totals:
'       On Hand (inventory qty)
'       Allocated Qty (inventory qty allocated to releases, not yet staged to Milk Run)
'       Available Qty (On Hand - Allocated Qty)
'
' IMPORTANT:
' - This module ONLY reads/writes Inventory!tblInvMaster
' - It does NOT touch any legacy inventory tables
'==========================================================

Private Const INV_WO_CODE As String = "INV"

'Milk Run (for subtracting "INV already staged" from inventory allocations)
Private Const MR_SH As String = "Milk_Run"
Private Const MR_TBL As String = "tblMilkRun"
Private Const MR_STATUS_QUEUED As String = "Queued"
Private Const MR_SOURCE_INV As String = "INV"

'Allocations table (source of truth for "what is allocated to releases")
Private Const AL_SH As String = "Allocations"
Private Const AL_TBL As String = "tblAllocations"
Private Const AL_COL_RELID As String = "Release ID"
Private Const AL_COL_WO As String = "WO"
Private Const AL_COL_TOOL As String = "Tool"
Private Const AL_COL_QTY As String = "Alloc Qty"

'----------- Public API (kept stable for buttons/other modules) -----------

Public Sub InvLines_AddFromFinishShip(ByVal woNum As String, ByVal toolNo As String, ByVal qtyToInv As Double, ByVal notes As String)
    If qtyToInv <= 0# Then Exit Sub

    Dim lo As ListObject
    Dim lr As ListRow
    Dim cWO As Long, cTool As Long, cQty As Long, cTS As Long, cNotes As Long

    Set lo = modInvLines_Schema.InvLines_GetTable(True)

    cWO = FS_ColIndex(lo, modInvLines_Schema.INV_COL_WO)
    cTool = FS_ColIndex(lo, modInvLines_Schema.INV_COL_TOOL)
    cQty = FS_ColIndex(lo, modInvLines_Schema.INV_COL_QTY)
    cTS = FS_ColIndex(lo, modInvLines_Schema.INV_COL_TS)
    cNotes = FS_ColIndexSafe(lo, modInvLines_Schema.INV_COL_NOTES)

    Set lr = lo.ListRows.Add
    lr.Range.Cells(1, cWO).value = woNum
    lr.Range.Cells(1, cTool).value = toolNo
    lr.Range.Cells(1, cQty).value = qtyToInv
    lr.Range.Cells(1, cTS).value = VBA.Now
    If cNotes > 0 Then lr.Range.Cells(1, cNotes).value = notes

    InvLines_RecalcAvailableAll
End Sub

'Compatibility wrapper (some older Finish/Ship code called this name)
Public Sub InvLines_AddManual(ByVal toolNo As String, ByVal qtyToInv As Double, ByVal notes As String)
    InvLines_AddFromFinishShip vbNullString, toolNo, qtyToInv, notes
End Sub

Public Function InvLines_OnHandQty(ByVal toolNo As String) As Double
    Dim lo As ListObject
    Dim cTool As Long, cQty As Long
    Dim r As Long
    Dim qty As Double

    Set lo = modInvLines_Schema.InvLines_GetTable(True)
    If lo.DataBodyRange Is Nothing Then Exit Function

    cTool = FS_ColIndex(lo, modInvLines_Schema.INV_COL_TOOL)
    cQty = FS_ColIndex(lo, modInvLines_Schema.INV_COL_QTY)

    For r = 1 To lo.DataBodyRange.rows.Count
        If StrComp(Trim$(CStr(lo.DataBodyRange.Cells(r, cTool).value)), toolNo, vbTextCompare) = 0 Then
            qty = qty + FS_NzDbl(lo.DataBodyRange.Cells(r, cQty).value)
        End If
    Next r

    InvLines_OnHandQty = qty
End Function

'Consumes inventory FIFO for a tool (oldest rows first).
Public Sub InvLines_ConsumeFIFO(ByVal toolNo As String, ByVal qtyToConsume As Double, Optional ByVal noteAppend As String = vbNullString, Optional ByVal recalcAfter As Boolean = True)
    Dim lo As ListObject
    Dim cTool As Long, cQty As Long, cTS As Long, cNotes As Long
    Dim idxs() As Long, tss() As Double
    Dim n As Long, r As Long
    Dim remaining As Double
    Dim take As Double
    Dim curQty As Double
    Dim i As Long

    If qtyToConsume <= 0# Then Exit Sub

    Set lo = modInvLines_Schema.InvLines_GetTable(True)
    If lo.DataBodyRange Is Nothing Then Exit Sub

    cTool = FS_ColIndex(lo, modInvLines_Schema.INV_COL_TOOL)
    cQty = FS_ColIndex(lo, modInvLines_Schema.INV_COL_QTY)
    cTS = FS_ColIndex(lo, modInvLines_Schema.INV_COL_TS)
    cNotes = FS_ColIndexSafe(lo, modInvLines_Schema.INV_COL_NOTES)

    'Collect matching rows
    For r = 1 To lo.DataBodyRange.rows.Count
        If StrComp(Trim$(CStr(lo.DataBodyRange.Cells(r, cTool).value)), toolNo, vbTextCompare) = 0 Then
            n = n + 1
            ReDim Preserve idxs(1 To n)
            ReDim Preserve tss(1 To n)
            idxs(n) = r
            tss(n) = FS_NzDbl(lo.DataBodyRange.Cells(r, cTS).value)
        End If
    Next r
    If n = 0 Then Exit Sub

    'Sort by timestamp ascending (simple selection sort; n is usually small)
    For i = 1 To n - 1
        Dim j As Long, best As Long
        best = i
        For j = i + 1 To n
            If tss(j) < tss(best) Then best = j
        Next j
        If best <> i Then
            Dim tmpIdx As Long, tmpTs As Double
            tmpIdx = idxs(i): idxs(i) = idxs(best): idxs(best) = tmpIdx
            tmpTs = tss(i): tss(i) = tss(best): tss(best) = tmpTs
        End If
    Next i

    remaining = qtyToConsume

    'Consume
    For i = 1 To n
        If remaining <= 0# Then Exit For

        r = idxs(i)
        curQty = FS_NzDbl(lo.DataBodyRange.Cells(r, cQty).value)
        If curQty <= 0# Then GoTo NextRow

        take = remaining
        If take > curQty Then take = curQty

        lo.DataBodyRange.Cells(r, cQty).value = curQty - take

        If cNotes > 0 And Len(Trim$(noteAppend)) > 0 Then
            Dim prev As String
            prev = CStr(lo.DataBodyRange.Cells(r, cNotes).value)
            If Len(prev) > 0 Then
                lo.DataBodyRange.Cells(r, cNotes).value = prev & " | " & noteAppend
            Else
                lo.DataBodyRange.Cells(r, cNotes).value = noteAppend
            End If
        End If

        remaining = remaining - take

NextRow:
    Next i

    InvLines_DeleteZeroQtyRows lo, cQty
    If recalcAfter Then InvLines_RecalcAvailableAll
End Sub

'Rebuilds derived columns for ALL tools:
' - On Hand = sum(Qty) for tool (inventory only)
' - Allocated Qty = allocations to INV minus "INV already queued to Milk Run" for that tool (capped at On Hand)
' - Available Qty = On Hand - Allocated Qty
Public Sub InvLines_RecalcAvailableAll()
    Dim lo As ListObject
    Dim cTool As Long, cQty As Long, cAlloc As Long, cAvail As Long, cOnHand As Long
    Dim r As Long
    Dim toolNo As String

    Dim onHandByTool As Object
    Dim reqAllocByTool As Object
    Dim stagedInvByTool As Object
    Dim allocInInvByTool As Object

    Set lo = modInvLines_Schema.InvLines_GetTable(True)
    If lo.DataBodyRange Is Nothing Then Exit Sub

    cTool = FS_ColIndex(lo, modInvLines_Schema.INV_COL_TOOL)
    cQty = FS_ColIndex(lo, modInvLines_Schema.INV_COL_QTY)
    cAlloc = FS_ColIndex(lo, modInvLines_Schema.INV_COL_ALLOC)
    cAvail = FS_ColIndex(lo, modInvLines_Schema.INV_COL_AVAIL)
    cOnHand = FS_ColIndex(lo, modInvLines_Schema.INV_COL_ONHAND)

    Set onHandByTool = CreateObject("Scripting.Dictionary")
    Set reqAllocByTool = CreateObject("Scripting.Dictionary")
    Set stagedInvByTool = CreateObject("Scripting.Dictionary")
    Set allocInInvByTool = CreateObject("Scripting.Dictionary")

    '1) On Hand in inventory (sum Qty)
    For r = 1 To lo.DataBodyRange.rows.Count
        toolNo = Trim$(CStr(lo.DataBodyRange.Cells(r, cTool).value))
        If toolNo <> vbNullString Then
            If onHandByTool.Exists(toolNo) Then
                onHandByTool(toolNo) = CDbl(onHandByTool(toolNo)) + FS_NzDbl(lo.DataBodyRange.Cells(r, cQty).value)
            Else
                onHandByTool.Add toolNo, FS_NzDbl(lo.DataBodyRange.Cells(r, cQty).value)
            End If
        End If
    Next r

    '2) Required allocations to INV by tool (from tblAllocations)
    InvLines_ReadRequiredINVAllocations reqAllocByTool

    '3) Staged INV to Milk Run (Queued rows where Source=INV)
    InvLines_ReadStagedINVToMilkRun stagedInvByTool

    '4) Allocated qty remaining in Inventory = required - staged (>=0), capped at On Hand
    Dim k As Variant
    For Each k In onHandByTool.keys
        Dim oh As Double, req As Double, staged As Double, allocInv As Double
        oh = CDbl(onHandByTool(k))
        req = 0#: staged = 0#
        If reqAllocByTool.Exists(k) Then req = CDbl(reqAllocByTool(k))
        If stagedInvByTool.Exists(k) Then staged = CDbl(stagedInvByTool(k))

        allocInv = req - staged
        If allocInv < 0# Then allocInv = 0#
        If allocInv > oh Then allocInv = oh

        allocInInvByTool.Add k, allocInv
    Next k

    '5) Fill derived columns (tool-level totals repeated on each row)
    For r = 1 To lo.DataBodyRange.rows.Count
        toolNo = Trim$(CStr(lo.DataBodyRange.Cells(r, cTool).value))
        If toolNo <> vbNullString And onHandByTool.Exists(toolNo) Then
            Dim onh As Double, allc As Double, av As Double
            onh = CDbl(onHandByTool(toolNo))
            allc = 0#
            If allocInInvByTool.Exists(toolNo) Then allc = CDbl(allocInInvByTool(toolNo))
            av = onh - allc
            If av < 0# Then av = 0#

            lo.DataBodyRange.Cells(r, cOnHand).value = onh
            lo.DataBodyRange.Cells(r, cAlloc).value = allc
            lo.DataBodyRange.Cells(r, cAvail).value = av
        End If
    Next r
End Sub

'----------- Internal helpers -----------

Private Sub InvLines_DeleteZeroQtyRows(ByVal lo As ListObject, ByVal cQty As Long)
    Dim r As Long
    If lo.DataBodyRange Is Nothing Then Exit Sub

    For r = lo.DataBodyRange.rows.Count To 1 Step -1
        If FS_NzDbl(lo.DataBodyRange.Cells(r, cQty).value) <= 0# Then
            lo.ListRows(r).Delete
        End If
    Next r
End Sub

Private Sub InvLines_ReadRequiredINVAllocations(ByVal reqAllocByTool As Object)
    Dim loAlloc As ListObject
    Dim cWO As Long, cTool As Long, cQty As Long
    Dim r As Long
    Dim woNum As String, toolNo As String, qty As Double

    On Error Resume Next
    Set loAlloc = FS_GetTableOrError(AL_SH, AL_TBL)
    On Error GoTo 0
    If loAlloc Is Nothing Then Exit Sub
    If loAlloc.DataBodyRange Is Nothing Then Exit Sub

    cWO = FS_ColIndex(loAlloc, AL_COL_WO)
    cTool = FS_ColIndex(loAlloc, AL_COL_TOOL)
    cQty = FS_ColIndex(loAlloc, AL_COL_QTY)

    For r = 1 To loAlloc.DataBodyRange.rows.Count
        woNum = Trim$(CStr(loAlloc.DataBodyRange.Cells(r, cWO).value))
        If StrComp(woNum, INV_WO_CODE, vbTextCompare) = 0 Then
            toolNo = Trim$(CStr(loAlloc.DataBodyRange.Cells(r, cTool).value))
            qty = FS_NzDbl(loAlloc.DataBodyRange.Cells(r, cQty).value)
            If toolNo <> vbNullString And qty > 0# Then
                If reqAllocByTool.Exists(toolNo) Then
                    reqAllocByTool(toolNo) = CDbl(reqAllocByTool(toolNo)) + qty
                Else
                    reqAllocByTool.Add toolNo, qty
                End If
            End If
        End If
    Next r
End Sub

Private Sub InvLines_ReadStagedINVToMilkRun(ByVal stagedInvByTool As Object)
    Dim loMilk As ListObject
    Dim cStatus As Long, cSource As Long, cTool As Long, cQty As Long
    Dim r As Long
    Dim status As String, src As String, toolNo As String, qty As Double

    On Error Resume Next
    Set loMilk = FS_GetTableOrError(MR_SH, MR_TBL)
    On Error GoTo 0
    If loMilk Is Nothing Then Exit Sub
    If loMilk.DataBodyRange Is Nothing Then Exit Sub

    cStatus = FS_ColIndex(loMilk, "Status")
    cSource = FS_ColIndex(loMilk, "Source")
    cTool = FS_ColIndex(loMilk, "Tool")
    cQty = FS_ColIndex(loMilk, "Qty")

    For r = 1 To loMilk.DataBodyRange.rows.Count
        status = Trim$(CStr(loMilk.DataBodyRange.Cells(r, cStatus).value))
        If StrComp(status, MR_STATUS_QUEUED, vbTextCompare) <> 0 Then GoTo NextRow

        src = Trim$(CStr(loMilk.DataBodyRange.Cells(r, cSource).value))
        If StrComp(src, MR_SOURCE_INV, vbTextCompare) <> 0 Then GoTo NextRow

        toolNo = Trim$(CStr(loMilk.DataBodyRange.Cells(r, cTool).value))
        qty = FS_NzDbl(loMilk.DataBodyRange.Cells(r, cQty).value)

        If toolNo <> vbNullString And qty > 0# Then
            If stagedInvByTool.Exists(toolNo) Then
                stagedInvByTool(toolNo) = CDbl(stagedInvByTool(toolNo)) + qty
            Else
                stagedInvByTool.Add toolNo, qty
            End If
        End If

NextRow:
    Next r
End Sub
