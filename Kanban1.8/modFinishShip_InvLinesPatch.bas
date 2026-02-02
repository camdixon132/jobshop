Attribute VB_Name = "modFinishShip_InvLinesPatch"
Option Explicit

'==========================================================
' Finish/Ship - Inventory staging helpers (STRICT: no legacy tables)
'
' Purpose:
'   Stage the *inventory allocations* for selected release lines onto Milk Run.
'
' Behavior:
'   For each selected release row:
'     - Find how much is allocated from inventory (Allocations row with WO="INV")
'     - Subtract how much is already queued on Milk Run (Queued, Source="INV")
'     - Queue the remainder:
'         1) Consume FIFO from Inventory!tblInvMaster (Qty decreases)
'         2) Add a queued row in Milk_Run!tblMilkRun (Source="INV")
'     - Allocation "moves with the parts": inventory allocated decreases; Milk Run holds the allocation.
'
' Notes:
'   - This module must not reference any obsolete inventory tables.
'   - This module must not reference missing/renamed schema constants.
'   - Column matching is tolerant (e.g., "Tool" vs "Tool", "WO" vs "WO").
'==========================================================

Private Const INV_WO_CODE As String = "INV"

Public Sub FinishShip_QueueToMilkRun_FromInvLines_SelectedReleases()
    Dim loRel As ListObject, loAlloc As ListObject, loMilk As ListObject
    Dim selRows As Collection
    Dim rIdx As Variant

    Dim cRelID As Long, cRelTool As Long
    Dim cAllocRelID As Long, cAllocTool As Long, cAllocWO As Long, cAllocQty As Long
    Dim cMilkStatus As Long, cMilkSource As Long, cMilkRelID As Long, cMilkTool As Long, cMilkQty As Long

    Dim invAllocByKey As Object
    Dim queuedByKey As Object

    Dim relID As String, toolStr As String
    Dim allocQty As Double, alreadyQueued As Double, qtyToQueue As Double
    Dim r As Long, k As String

    'Tables
    Set loRel = FS_GetTableOrError(FS_SH_RELEASES, FS_TBL_RELEASES)
    If loRel Is Nothing Or loRel.DataBodyRange Is Nothing Then Exit Sub

    Set selRows = FS_SelectedTableRowIndices(loRel)
    If selRows Is Nothing Or selRows.Count = 0 Then
        MsgBox "Select one or more rows inside the Releases table first.", vbInformation
        Exit Sub
    End If

    Set loAlloc = FS_GetTableOrError(FS_SH_ALLOC, FS_TBL_ALLOC)
    If loAlloc Is Nothing Or loAlloc.DataBodyRange Is Nothing Then
        MsgBox "Allocations table not found or empty. Cannot stage inventory.", vbExclamation
        Exit Sub
    End If

    Set loMilk = FS_GetTableOrError("Milk_Run", "tblMilkRun")
    If loMilk Is Nothing Then
        MsgBox "Milk Run table (Milk_Run!tblMilkRun) not found.", vbExclamation
        Exit Sub
    End If

    'Column indices (tolerant)
    cRelID = ColAnyRequired(loRel, "Release ID", "Rel ID", "ReleaseID")
    cRelTool = ColAnyRequired(loRel, "Tool", "Tool", "ToolNo")

    cAllocRelID = ColAnyRequired(loAlloc, "Release ID", "Rel ID", "ReleaseID")
    cAllocTool = ColAnyRequired(loAlloc, "Tool", "Tool", "ToolNo")
    cAllocWO = ColAnyRequired(loAlloc, "WO", "WO", "WONum", "WO No")
    cAllocQty = ColAnyRequired(loAlloc, "Alloc Qty", "Qty", "Allocated Qty")

    cMilkStatus = ColAnyRequired(loMilk, "Status")
    cMilkSource = ColAnyRequired(loMilk, "Source")
    cMilkRelID = ColAnyRequired(loMilk, "Release ID", "Rel ID", "ReleaseID")
    cMilkTool = ColAnyRequired(loMilk, "Tool", "Tool", "ToolNo")
    cMilkQty = ColAnyRequired(loMilk, "Qty", "Alloc Qty", "Allocated Qty")

    Set invAllocByKey = CreateObject("Scripting.Dictionary")
    Set queuedByKey = CreateObject("Scripting.Dictionary")

    '1) Build INV allocation lookup: key = relID|tool
    For r = 1 To loAlloc.DataBodyRange.rows.Count
        If StrComp(Trim$(CStr(loAlloc.DataBodyRange.Cells(r, cAllocWO).value)), INV_WO_CODE, vbTextCompare) = 0 Then
            relID = Trim$(CStr(loAlloc.DataBodyRange.Cells(r, cAllocRelID).value))
            toolStr = Trim$(CStr(loAlloc.DataBodyRange.Cells(r, cAllocTool).value))
            allocQty = FS_NzDbl(loAlloc.DataBodyRange.Cells(r, cAllocQty).value)

            If relID <> vbNullString And toolStr <> vbNullString And allocQty > 0# Then
                k = relID & "|" & toolStr
                If invAllocByKey.Exists(k) Then
                    invAllocByKey(k) = CDbl(invAllocByKey(k)) + allocQty
                Else
                    invAllocByKey.Add k, allocQty
                End If
            End If
        End If
    Next r

    '2) Build already-queued lookup in Milk Run: key = relID|tool (Queued, Source=INV)
    If Not loMilk.DataBodyRange Is Nothing Then
        For r = 1 To loMilk.DataBodyRange.rows.Count
            If StrComp(Trim$(CStr(loMilk.DataBodyRange.Cells(r, cMilkStatus).value)), "Queued", vbTextCompare) = 0 Then
                If StrComp(Trim$(CStr(loMilk.DataBodyRange.Cells(r, cMilkSource).value)), INV_WO_CODE, vbTextCompare) = 0 Then
                    relID = Trim$(CStr(loMilk.DataBodyRange.Cells(r, cMilkRelID).value))
                    toolStr = Trim$(CStr(loMilk.DataBodyRange.Cells(r, cMilkTool).value))
                    allocQty = FS_NzDbl(loMilk.DataBodyRange.Cells(r, cMilkQty).value)

                    If relID <> vbNullString And toolStr <> vbNullString And allocQty > 0# Then
                        k = relID & "|" & toolStr
                        If queuedByKey.Exists(k) Then
                            queuedByKey(k) = CDbl(queuedByKey(k)) + allocQty
                        Else
                            queuedByKey.Add k, allocQty
                        End If
                    End If
                End If
            End If
        Next r
    End If

    '3) Process selected releases
    For Each rIdx In selRows
        relID = Trim$(CStr(loRel.DataBodyRange.Cells(CLng(rIdx), cRelID).value))
        toolStr = Trim$(CStr(loRel.DataBodyRange.Cells(CLng(rIdx), cRelTool).value))

        If relID = vbNullString Or toolStr = vbNullString Then GoTo NextSelected

        k = relID & "|" & toolStr
        If Not invAllocByKey.Exists(k) Then GoTo NextSelected

        allocQty = CDbl(invAllocByKey(k))
        alreadyQueued = 0#
        If queuedByKey.Exists(k) Then alreadyQueued = CDbl(queuedByKey(k))

        qtyToQueue = allocQty - alreadyQueued
        If qtyToQueue <= 0# Then GoTo NextSelected

        'Consume inventory now (allocation moves with parts; inventory Qty reduces)
        modInvLines_Core.InvLines_ConsumeFIFO toolStr, qtyToQueue, "Queued to Milk Run (Rel " & relID & ")", False

        'Add queued line to Milk Run (Source=INV)
        modMilkRun_Core.MilkRun_QueueFromInventoryReleaseLine relID, toolStr, qtyToQueue, "Staged from inventory"

NextSelected:
    Next rIdx

    'One recalc at the end (inv master)
    modInvLines_Core.InvLines_RecalcAvailableAll

    MsgBox "Staged selected release allocations to Milk Run (from Inventory).", vbInformation
End Sub

'==========================================================
' Local helpers (self-contained; avoids missing dependencies)
'==========================================================

Private Function ColAnyRequired(ByVal lo As ListObject, ParamArray headerNames() As Variant) As Long
    Dim i As Long, nm As String, idx As Long

    For i = LBound(headerNames) To UBound(headerNames)
        nm = CStr(headerNames(i))
        idx = ColIndexSafe(lo, nm)
        If idx > 0 Then
            ColAnyRequired = idx
            Exit Function
        End If
    Next i

    Err.Raise vbObjectError + 817, "FinishShip.InvLinesPatch", "Missing required column in table '" & lo.name & "': " & JoinVariant(headerNames)
End Function

Private Function ColIndexSafe(ByVal lo As ListObject, ByVal headerName As String) As Long
    On Error GoTo Fail
    ColIndexSafe = lo.ListColumns(headerName).Index
    Exit Function
Fail:
    ColIndexSafe = 0
End Function

Private Function JoinVariant(ByVal arr As Variant) As String
    Dim i As Long, s As String
    For i = LBound(arr) To UBound(arr)
        If Len(s) > 0 Then s = s & " | "
        s = s & CStr(arr(i))
    Next i
    JoinVariant = s
End Function
