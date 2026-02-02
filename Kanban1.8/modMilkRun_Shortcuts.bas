Attribute VB_Name = "modMilkRun_Shortcuts"
Option Explicit

'==========================================================
' Milk Run shortcuts
' - Adds a button-friendly macro to queue Milk Run items
'   directly from selected rows in Work Orders (tblWorkOrders).
'
' NOTE: Avoid the token "Date" in VBA identifiers/strings where possible
' because this workbook has had a Date-token collision before.
'==========================================================

Public Sub MilkRun_QueueSelectedWorkOrders()
    Dim wsWO As Worksheet, wsAlloc As Worksheet
    Dim loWO As ListObject, loAlloc As ListObject
    Dim sel As Range, bodySel As Range

    Dim rows As Object
    Dim area As Range, oneRow As Range
    Dim idx As Long

    Dim cWO As Long, cTool As Long, cRem As Long, cOrderType As Long
    Dim woNum As String, toolNo As String
    Dim orderType As String
    Dim qtyRem As Double
    Dim allocTotal As Double, queuedAlready As Double, allocAvail As Double
    Dim qtyToMR As Double, qtyToInv As Double, qtyToMR_Unalloc As Double

    Dim notes As String
    Dim isMulti As Boolean
    Dim anyMoved As Boolean
    Dim summary As String
    Dim keys() As Long, k As Variant, i As Long, j As Long, tmp As Long
    Dim msg As String
    Dim resp As VbMsgBoxResult


    On Error GoTo Fail

    'Tables
    Set wsWO = ThisWorkbook.Worksheets("Work Orders")
    Set loWO = wsWO.ListObjects("tblWorkOrders")

    Set wsAlloc = ThisWorkbook.Worksheets("Allocations")
    Set loAlloc = wsAlloc.ListObjects("tblAllocations")

    'Milk run table must exist (created by MilkRun_UpgradeSchema)
    If Not MR_SheetExists("Milk_Run") Then
        MsgBox "Milk_Run sheet not found. Run MilkRun_UpgradeSchema once.", vbExclamation
        Exit Sub
    End If
    If Not MR_TableExists("Milk_Run", "tblMilkRun") Then
        MsgBox "tblMilkRun not found. Run MilkRun_UpgradeSchema once.", vbExclamation
        Exit Sub
    End If

    'Selection must be inside tblWorkOrders
    If TypeName(Selection) <> "Range" Then
        MsgBox "Select one or more cells inside tblWorkOrders.", vbInformation
        Exit Sub
    End If
    Set sel = Selection

    Set bodySel = Intersect(sel, loWO.DataBodyRange)
    If bodySel Is Nothing Then
        MsgBox "Select one or more cells inside tblWorkOrders.", vbInformation
        Exit Sub
    End If

    'Columns
    cWO = MR_ColIndex(loWO, "WO", "WO")
    cTool = MR_ColIndex(loWO, "Tool", "Tool")
    cRem = MR_ColIndex(loWO, "Qty Remaining")
    cOrderType = FS_ColIndexSafe(loWO, "Order Type")

    'Gather unique row indices
    Set rows = CreateObject("Scripting.Dictionary")
    For Each area In bodySel.Areas
        For Each oneRow In area.rows
            idx = oneRow.Row - loWO.DataBodyRange.Row + 1
            If idx >= 1 And idx <= loWO.DataBodyRange.rows.Count Then
                If Not rows.Exists(CStr(idx)) Then rows.Add CStr(idx), True
            End If
        Next oneRow
    Next area

    If rows.Count = 0 Then
        MsgBox "No Work Orders rows detected in selection.", vbInformation
        Exit Sub
    End If

    isMulti = (rows.Count > 1)

    notes = InputBox("Notes (optional):", "Queue to Milk Run / Inventory", vbNullString)

    'Process in DESC row order so deletes don't shift indices
    ReDim keys(1 To rows.Count)
    i = 0
    For Each k In rows.keys
        i = i + 1
        keys(i) = CLng(k)
    Next k
    For i = LBound(keys) To UBound(keys) - 1
        For j = i + 1 To UBound(keys)
            If keys(i) < keys(j) Then
                tmp = keys(i): keys(i) = keys(j): keys(j) = tmp
            End If
        Next j
    Next i

    For i = LBound(keys) To UBound(keys)
        idx = keys(i)

        woNum = Trim$(CStr(loWO.DataBodyRange.Cells(idx, cWO).value))
        toolNo = Trim$(CStr(loWO.DataBodyRange.Cells(idx, cTool).value))
        qtyRem = MR_NzDbl(loWO.DataBodyRange.Cells(idx, cRem).value)

        orderType = vbNullString
        If cOrderType > 0 Then orderType = Trim$(CStr(loWO.DataBodyRange.Cells(idx, cOrderType).value))

        If Len(woNum) = 0 Or Len(toolNo) = 0 Then
            summary = summary & "Skipped row " & idx & " (missing WO or Tool)." & vbCrLf
            GoTo NextIdx
        End If
        If qtyRem <= 0.000001 Then
            summary = summary & "Skipped WO " & woNum & " / " & toolNo & " (Qty Remaining <= 0)." & vbCrLf
            GoTo NextIdx
        End If

        qtyToMR = 0#
        qtyToInv = 0#
        qtyToMR_Unalloc = 0#

        'Spot buys: WO itself is the demand (no allocations required). Default: send all to MR.
        If Len(orderType) > 0 Then
            If InStr(1, orderType, "Spot", vbTextCompare) > 0 Then
                qtyToMR_Unalloc = qtyRem
                GoTo DoMove
            End If
        End If

        'Kanban: determine alloc available (allocations - already queued MR)
        allocTotal = MR_SumAllocQtyForWO(loAlloc, woNum, toolNo)
        queuedAlready = modMilkRun_Core.MilkRun_GetQueuedQty(woNum, toolNo)
        allocAvail = allocTotal - queuedAlready
        If allocAvail < 0# Then allocAvail = 0#

        If allocAvail >= qtyRem Then
            qtyToMR = qtyRem
        Else
            'Need user decision
            msg = "WO " & woNum & " / Tool " & toolNo & vbCrLf & vbCrLf & _
                  "Qty Remaining: " & MR_FmtQty(qtyRem) & vbCrLf & _
                  "Released/Allocatable to Milk Run: " & MR_FmtQty(allocAvail) & vbCrLf & _
                  "Over by: " & MR_FmtQty(qtyRem - allocAvail) & vbCrLf & vbCrLf & _
                  "YES  = Queue released qty to Milk Run and put the extra into Inventory" & vbCrLf & _
                  "NO   = Cancel this line (do nothing)" & vbCrLf & _
                  "CANCEL = OVERSHIP (queue all to Milk Run; extra queued as SPOT)"
            resp = MsgBox(msg, vbYesNoCancel + vbExclamation, "Over released qty")
            If resp = vbNo Then
                summary = summary & "Canceled: WO " & woNum & " / " & toolNo & vbCrLf
                GoTo NextIdx
            ElseIf resp = vbYes Then
                qtyToMR = allocAvail
                qtyToInv = qtyRem - allocAvail
            Else
                qtyToMR = allocAvail
                qtyToMR_Unalloc = qtyRem - allocAvail
            End If
        End If

DoMove:
        '1) Queue to Milk Run (released portion via allocations)
        If qtyToMR > 0.000001 Then
            modMilkRun_Core.MilkRun_QueueFromAllocations loAlloc, woNum, toolNo, qtyToMR, notes
        End If

        '2) Queue unallocated portion to Milk Run (overship / spot buy)
        If qtyToMR_Unalloc > 0.000001 Then
            MR_AddUnallocatedMilkRunRow woNum, toolNo, qtyToMR_Unalloc, notes
        End If

        '3) Move remainder to Inventory (summary + lines)
        If qtyToInv > 0.000001 Then
            MR_AddToInventory toolNo, qtyToInv, woNum, notes
        End If

        '4) Remove from active WOs and archive it (represents the physical move)
        If (qtyToMR + qtyToMR_Unalloc + qtyToInv) > 0.000001 Then
            MR_ArchiveAndRemoveWO loWO, idx, qtyToMR + qtyToMR_Unalloc, qtyToInv
            anyMoved = True
            summary = summary & "Moved WO " & woNum & " / " & toolNo & ": " & _
                      IIf(qtyToMR + qtyToMR_Unalloc > 0, ("MR " & MR_FmtQty(qtyToMR + qtyToMR_Unalloc)), "") & _
                      IIf(qtyToMR + qtyToMR_Unalloc > 0 And qtyToInv > 0, " + ", "") & _
                      IIf(qtyToInv > 0, ("INV " & MR_FmtQty(qtyToInv)), "") & vbCrLf
        End If

NextIdx:
    Next i

    If anyMoved Then
        On Error Resume Next
        ThisWorkbook.Worksheets("Milk_Run").Activate
        On Error GoTo 0
        MsgBox "Queue complete:" & vbCrLf & vbCrLf & summary, vbInformation
    Else
        MsgBox summary, vbInformation
    End If

    Exit Sub

Fail:
    MsgBox "MilkRun_QueueSelectedWorkOrders failed: " & Err.Description, vbExclamation
End Sub


'==========================================================
' Helpers (module-local to avoid polluting common utilities)
'==========================================================

Private Function MR_ColIndex(ByVal lo As ListObject, ByVal headerName As String, Optional ByVal altName As String = "") As Long
    On Error GoTo TryAlt
    MR_ColIndex = lo.ListColumns(headerName).Index
    Exit Function
TryAlt:
    If altName <> "" Then
        Err.Clear
        On Error GoTo ErrHandler
        MR_ColIndex = lo.ListColumns(altName).Index
        Exit Function
    End If
ErrHandler:
    Err.Raise vbObjectError + 720, , "Missing column '" & headerName & IIf(altName <> "", " / " & altName, "") & "' in table '" & lo.name & "'."
End Function

Private Function MR_NzDbl(ByVal v As Variant) As Double
    If IsNumeric(v) Then
        MR_NzDbl = CDbl(v)
    Else
        MR_NzDbl = 0#
    End If
End Function

Private Function MR_FmtQty(ByVal x As Double) As String
    MR_FmtQty = Format$(x, "0.###")
End Function

Private Function MR_SheetExists(ByVal sheetName As String) As Boolean
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(sheetName)
    MR_SheetExists = Not (ws Is Nothing)
    On Error GoTo 0
End Function

Private Function MR_TableExists(ByVal sheetName As String, ByVal tableName As String) As Boolean
    Dim ws As Worksheet
    Dim lo As ListObject
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(sheetName)
    If ws Is Nothing Then
        MR_TableExists = False
        Exit Function
    End If
    Set lo = ws.ListObjects(tableName)
    MR_TableExists = Not (lo Is Nothing)
    On Error GoTo 0
End Function

Private Function MR_SumAllocQtyForWO(ByVal loAlloc As ListObject, ByVal woNum As String, ByVal toolNo As String) As Double
    Dim cWO As Long, cTool As Long, cQty As Long
    Dim r As Long
    Dim sumQ As Double

    MR_SumAllocQtyForWO = 0#
    If loAlloc.DataBodyRange Is Nothing Then Exit Function

    cWO = MR_ColIndex(loAlloc, "WO", "WO")
    cTool = MR_ColIndex(loAlloc, "Tool", "Tool")
    cQty = loAlloc.ListColumns("Alloc Qty").Index

    sumQ = 0#
    For r = 1 To loAlloc.DataBodyRange.rows.Count
        If CStr(loAlloc.DataBodyRange.Cells(r, cWO).value) = woNum Then
            If CStr(loAlloc.DataBodyRange.Cells(r, cTool).value) = toolNo Then
                sumQ = sumQ + MR_NzDbl(loAlloc.DataBodyRange.Cells(r, cQty).value)
            End If
        End If
    Next r

    MR_SumAllocQtyForWO = sumQ
End Function


'==========================================================
' NEW helpers for Queue behavior (MR + Inventory + Archive)
'==========================================================

Private Sub MR_AddUnallocatedMilkRunRow(ByVal woNum As String, ByVal toolNo As String, ByVal qty As Double, ByVal notes As String)
    Dim ws As Worksheet, lo As ListObject, lr As ListRow
    Dim cStatus As Long, cQueue As Long, cSource As Long, cRelID As Long, cTool As Long, cWO As Long, cQty As Long, cNotes As Long

    If qty <= 0# Then Exit Sub

    Set ws = ThisWorkbook.Worksheets("Milk_Run")
    Set lo = ws.ListObjects("tblMilkRun")

    Set lr = lo.ListRows.Add

    cStatus = MR_ColIndex(lo, "Status")
    cQueue = MR_ColIndex(lo, "Queued Timestamp")
    cSource = MR_ColIndex(lo, "Source")
    cRelID = MR_ColIndex(lo, "Release ID")
    cTool = MR_ColIndex(lo, "Tool")
    cWO = MR_ColIndex(lo, "WO", "WO")
    cQty = MR_ColIndex(lo, "Qty")
    cNotes = FS_ColIndexSafe(lo, "Notes")

    lr.Range.Cells(1, cStatus).value = "Queued"
    lr.Range.Cells(1, cQueue).value = VBA.Now
    lr.Range.Cells(1, cSource).value = "SPOT"
    lr.Range.Cells(1, cRelID).value = vbNullString
    lr.Range.Cells(1, cTool).value = toolNo
    lr.Range.Cells(1, cWO).value = woNum
    lr.Range.Cells(1, cQty).value = qty
    If cNotes > 0 Then lr.Range.Cells(1, cNotes).value = notes
End Sub

Private Sub MR_AddToInventory(ByVal toolNo As String, ByVal qty As Double, ByVal woNum As String, ByVal notes As String)
    If qty <= 0# Then Exit Sub
    'Single source of truth: Inventory!tblInvMaster
    modInvLines_Core.InvLines_AddFromFinishShip woNum, toolNo, qty, notes
End Sub

Private Sub MR_AddToInventoryLines(ByVal toolNo As String, ByVal woNum As String, ByVal qtyToInv As Double, ByVal notes As String)
    ' Append to tblInvMaster via the core InvLines module.
    modInvLines_Core.InvLines_AddFromFinishShip woNum, toolNo, qtyToInv, notes
End Sub


Private Function MR_EnsureInvLinesTable() As ListObject
    ' Use the canonical tblInvMaster table (do NOT create a second table on the Inventory sheet).
    Set MR_EnsureInvLinesTable = modInvLines_Schema.InvLines_GetTable(True)
End Function


Private Sub MR_ArchiveAndRemoveWO(ByVal loWO As ListObject, ByVal idx As Long, ByVal qtyToMR As Double, ByVal qtyToInv As Double)
    Dim wsArch As Worksheet, loArch As ListObject, lrArch As ListRow
    Dim lc As ListColumn
    Dim disp As String

    Set wsArch = ThisWorkbook.Worksheets("Work Orders_Archive")
    Set loArch = wsArch.ListObjects("tblWorkOrders_Archive")
    Set lrArch = loArch.ListRows.Add

    'Copy matching columns by header name
    For Each lc In loWO.ListColumns
        On Error Resume Next
        lrArch.Range.Cells(1, loArch.ListColumns(lc.name).Index).value = loWO.DataBodyRange.Cells(idx, lc.Index).value
        On Error GoTo 0
    Next lc

    'Stamp "done" fields in archive (if present)
    disp = vbNullString
    If qtyToMR > 0# And qtyToInv > 0# Then
        disp = "MR+INV"
    ElseIf qtyToMR > 0# Then
        disp = "Milk Run"
    ElseIf qtyToInv > 0# Then
        disp = "Inventory"
    End If

    MR_PutIfExists loArch, lrArch, "Status", "Done"
    MR_PutIfExists loArch, lrArch, "Qty Remaining", 0#
    MR_PutIfExists loArch, lrArch, "Qty Disposed", MR_NzDbl(MR_GetIfExists(loWO, idx, "Qty Disposed")) + MR_NzDbl(MR_GetIfExists(loWO, idx, "Qty Remaining"))
    MR_PutIfExists loArch, lrArch, "Done Disposition", disp
    MR_PutIfExists loArch, lrArch, "Done Date", Date

    'Remove from active
    loWO.ListRows(idx).Delete
End Sub

Private Sub MR_PutIfExists(ByVal lo As ListObject, ByVal lr As ListRow, ByVal headerName As String, ByVal v As Variant)
    On Error Resume Next
    lr.Range.Cells(1, lo.ListColumns(headerName).Index).value = v
    On Error GoTo 0
End Sub

Private Function MR_GetIfExists(ByVal lo As ListObject, ByVal idx As Long, ByVal headerName As String) As Variant
    On Error GoTo Missing
    MR_GetIfExists = lo.DataBodyRange.Cells(idx, lo.ListColumns(headerName).Index).value
    Exit Function
Missing:
    MR_GetIfExists = Empty
End Function
