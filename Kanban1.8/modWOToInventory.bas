Attribute VB_Name = "modWOToInventory"
Option Explicit

'======================================================================================
' Work Order -> Inventory posting (from Work Orders sheet selection)
'
' Select a cell in tblWorkOrders, then run:
'   WO_PostToInventory_FromSelectedWorkOrder
'
' What it does:
'   1) Prompts for Qty to move from WIP (Work Orders) to Inventory
'   2) Adds a row to Inventory!tblInvMaster (WO=<WO>, Tool=<Tool>, Qty=<Qty>)
'   3) Writes a WOFlow row with Event="Inventory" (this is what reduces WIP Qty Remaining in modEngine)
'   4) Shifts allocations from WO -> INV only as needed (defaults to moving unallocated bench pieces first)
'   5) Runs modEngine.Engine_Run
'   6) If Qty Remaining becomes 0, archives the WO row to Work Orders_Archive and deletes from active
'
' Notes:
' - This is intentionally aligned to the modEngine model:
'     * WIP remaining is reduced by WOFlow Event="Inventory" (not by tblInvMaster directly)
'     * Inventory availability is driven by tblInvMaster quantities
' - Allocation shifting uses tblMilkRun to avoid shifting allocations that are already staged to Milk Run.
'======================================================================================

Public Sub WO_PostToInventory_FromSelectedWorkOrder()
    Dim prevEvents As Boolean, prevUpdate As Boolean
    prevEvents = Application.EnableEvents
    prevUpdate = Application.ScreenUpdating

    On Error GoTo CleanFail
    Application.EnableEvents = False
    Application.ScreenUpdating = False

    Dim loWO As ListObject, loWOArch As ListObject, loAlloc As ListObject, loInv As ListObject, loFlow As ListObject, loMilk As ListObject
    Set loWO = GetTableByName("tblWorkOrders")
    Set loWOArch = GetTableByName("tblWorkOrders_Archive")
    Set loAlloc = GetTableByName("tblAllocations")
    Set loInv = GetTableByName("tblInvMaster")
    Set loFlow = GetTableByName("tblWOFlow")
    Set loMilk = GetTableByName("tblMilkRun") 'optional (may not exist)

    If loWO Is Nothing Or loAlloc Is Nothing Or loInv Is Nothing Or loFlow Is Nothing Then
        MsgBox "Missing required tables: tblWorkOrders, tblAllocations, tblInvMaster, or tblWOFlow.", vbCritical
        GoTo CleanExit
    End If

    If loWO.DataBodyRange Is Nothing Then
        MsgBox "tblWorkOrders has no rows.", vbExclamation
        GoTo CleanExit
    End If

    If Intersect(ActiveCell, loWO.DataBodyRange) Is Nothing Then
        MsgBox "Click a cell inside the Work Order row in tblWorkOrders, then try again.", vbExclamation
        GoTo CleanExit
    End If

    Dim woRow As Long
    woRow = ActiveCell.Row - loWO.DataBodyRange.Row + 1

    Dim cWO As Long, cTool As Long, cRemain As Long, cWOQty As Long, cComp As Long
    cWO = ColIndexAny(loWO, "WO", "WO #")
    cTool = ColIndexAny(loWO, "Tool", "Tool #")
    cRemain = ColIndexSafe(loWO, "Qty Remaining")
    cWOQty = ColIndexSafe(loWO, "WO Qty")
    cComp = ColIndexSafe(loWO, "Qty Completed")

    If cWO = 0 Or cTool = 0 Or cRemain = 0 Or cWOQty = 0 Then
        MsgBox "tblWorkOrders is missing required columns (WO, Tool, WO Qty, Qty Remaining).", vbCritical
        GoTo CleanExit
    End If

    Dim woNum As String, toolNo As String
    woNum = Trim$(CStr(loWO.DataBodyRange.Cells(woRow, cWO).value))
    toolNo = Trim$(CStr(loWO.DataBodyRange.Cells(woRow, cTool).value))

    If Len(woNum) = 0 Or Len(toolNo) = 0 Then
        MsgBox "Selected row is missing WO and/or Tool.", vbExclamation
        GoTo CleanExit
    End If

    Dim qtyRemaining As Double
    qtyRemaining = CDbl(val(loWO.DataBodyRange.Cells(woRow, cRemain).value))

    If qtyRemaining <= 0 Then
        MsgBox "This WO has no remaining quantity to move to inventory.", vbInformation
        GoTo CleanExit
    End If

    Dim qtyStr As String, qtyToPost As Double
    qtyStr = InputBox( _
        "Move how many pieces from WIP to Inventory?" & vbCrLf & vbCrLf & _
        "WO: " & woNum & vbCrLf & _
        "Tool: " & toolNo & vbCrLf & _
        "Qty Remaining (on bench): " & qtyRemaining, _
        "WO -> Inventory" _
    )

    If Len(qtyStr) = 0 Then GoTo CleanExit
    If Not IsNumeric(qtyStr) Then
        MsgBox "Please enter a numeric quantity.", vbExclamation
        GoTo CleanExit
    End If

    qtyToPost = CDbl(qtyStr)
    If qtyToPost <= 0 Then GoTo CleanExit
    If qtyToPost > qtyRemaining Then
        MsgBox "Cannot move more than Qty Remaining (" & qtyRemaining & ").", vbExclamation
        GoTo CleanExit
    End If

    Dim notes As String
    notes = InputBox("Optional notes (blank is OK):", "WO -> Inventory Notes", vbNullString)

    '--- Determine how much allocation should shift (defaults to moving unallocated BENCH pieces first)
    'allocTotal includes allocations that might already be staged to Milk Run.
    'mrAlloc is the allocated qty already staged to Milk Run (so not on the bench).
    'allocBench = allocations still physically on bench.
    'unallocBench = bench pieces not allocated.
    Dim allocTotal As Double, mrAlloc As Double, allocBench As Double, unallocBench As Double, shiftQty As Double
    allocTotal = SumAllocForWOAndTool(loAlloc, woNum, toolNo)
    mrAlloc = 0#
    If Not loMilk Is Nothing Then mrAlloc = SumMilkRunAllocatedForWOAndTool(loMilk, woNum, toolNo)

    allocBench = allocTotal - mrAlloc
    If allocBench < 0 Then allocBench = 0

    unallocBench = qtyRemaining - allocBench
    If unallocBench < 0 Then unallocBench = 0

    shiftQty = qtyToPost - unallocBench
    If shiftQty < 0 Then shiftQty = 0
    If shiftQty > allocBench Then shiftQty = allocBench

    '1) Add to Inventory (tblInvMaster)
    AddInvLine loInv, woNum, toolNo, qtyToPost, notes, shiftQty

    '2) Write WOFlow Inventory event (THIS is what reduces WIP Qty Remaining in the engine)
    AppendWOFlowInventory loFlow, woNum, toolNo, qtyToPost, notes

    '3) Shift allocations WO -> INV (only the portion that was allocated on the bench)
    If shiftQty > 0 Then
        ShiftAllocations_WO_To_INV loAlloc, woNum, toolNo, shiftQty
    End If

    '4) Update Qty Completed (optional column; matches how Finish/Ship avoids double counting)
    If cComp > 0 Then
        Dim compCur As Double, woQty As Double
        compCur = CDbl(val(loWO.DataBodyRange.Cells(woRow, cComp).value))
        woQty = CDbl(val(loWO.DataBodyRange.Cells(woRow, cWOQty).value))
        compCur = compCur + qtyToPost
        If woQty > 0 And compCur > woQty Then compCur = woQty
        loWO.DataBodyRange.Cells(woRow, cComp).value = compCur
    End If

    '5) Recalc everything
    modEngine.Engine_Run

    '6) Archive WO if it is now fully disposed (Qty Remaining = 0)
    If Not loWOArch Is Nothing Then
        Dim cRemainAfter As Long
        cRemainAfter = ColIndexSafe(loWO, "Qty Remaining")
        If cRemainAfter > 0 Then
            Dim qRemainAfter As Double
            qRemainAfter = CDbl(val(loWO.DataBodyRange.Cells(woRow, cRemainAfter).value))
            If qRemainAfter <= 0.000001 Then
                ArchiveWorkOrderRow loWO, loWOArch, woRow, "Inventory"
            End If
        End If
    End If

    MsgBox "Moved " & qtyToPost & " pcs from WO " & woNum & " to Inventory." & vbCrLf & _
           "Allocations shifted WO->INV: " & shiftQty & " pcs.", vbInformation

CleanExit:
    Application.ScreenUpdating = prevUpdate
    Application.EnableEvents = prevEvents
    Exit Sub

CleanFail:
    MsgBox "WO_PostToInventory failed: " & Err.Number & " - " & Err.Description, vbCritical
    Resume CleanExit
End Sub

'======================================================================================
' WOFlow append (Inventory event)
'======================================================================================

Private Sub AppendWOFlowInventory(ByVal loFlow As ListObject, ByVal woNum As String, ByVal toolNo As String, ByVal qty As Double, ByVal notes As String)
    Dim cTS As Long, cUser As Long, cWO As Long, cTool As Long, cEvt As Long, cMethod As Long, cRelID As Long, cQty As Long, cNotes As Long
    cTS = ColIndexAny(loFlow, "Timestamp", "Time Stamp")
    cUser = ColIndexSafe(loFlow, "User")
    cWO = ColIndexAny(loFlow, "WO", "WO #")
    cTool = ColIndexSafe(loFlow, "Tool")
    cEvt = ColIndexSafe(loFlow, "Event")
    cMethod = ColIndexSafe(loFlow, "Method")
    cRelID = ColIndexSafe(loFlow, "Release ID")
    cQty = ColIndexSafe(loFlow, "Qty")
    cNotes = ColIndexSafe(loFlow, "Notes")

    If cWO = 0 Or cTool = 0 Or cEvt = 0 Or cQty = 0 Then
        Err.Raise 5, , "tblWOFlow is missing required columns (WO, Tool, Event, Qty)."
    End If

    Dim lr As ListRow
    Set lr = loFlow.ListRows.Add

    If cTS > 0 Then lr.Range.Cells(1, cTS).value = VBA.Now
    If cUser > 0 Then lr.Range.Cells(1, cUser).value = Environ$("username")
    lr.Range.Cells(1, cWO).value = woNum
    lr.Range.Cells(1, cTool).value = toolNo
    lr.Range.Cells(1, cEvt).value = "Inventory"
    If cMethod > 0 Then lr.Range.Cells(1, cMethod).value = "WO->Inventory"
    If cRelID > 0 Then lr.Range.Cells(1, cRelID).value = vbNullString
    lr.Range.Cells(1, cQty).value = qty
    If cNotes > 0 Then lr.Range.Cells(1, cNotes).value = notes
End Sub

'======================================================================================
' Allocation shifting: WO rows -> INV rows (same Release ID + Tool)
'======================================================================================

Private Sub ShiftAllocations_WO_To_INV(ByVal loAlloc As ListObject, ByVal woNum As String, ByVal toolNo As String, ByVal shiftQty As Double)
    If shiftQty <= 0 Then Exit Sub
    If loAlloc.DataBodyRange Is Nothing Then Exit Sub

    Dim cRel As Long, cWO As Long, cTool As Long, cQty As Long
    cRel = ColIndexSafe(loAlloc, "Release ID")
    cWO = ColIndexAny(loAlloc, "WO", "WO #")
    cTool = ColIndexAny(loAlloc, "Tool", "Tool #")
    cQty = ColIndexSafe(loAlloc, "Alloc Qty")

    If cRel = 0 Or cWO = 0 Or cTool = 0 Or cQty = 0 Then
        Err.Raise 5, , "tblAllocations is missing required columns (Release ID, WO, Tool, Alloc Qty)."
    End If

    Dim r As Long, q As Double, take As Double, relID As String
    r = 1
    Do While r <= loAlloc.DataBodyRange.rows.Count And shiftQty > 0
        If Trim$(CStr(loAlloc.DataBodyRange.Cells(r, cWO).value)) = woNum _
           And Trim$(CStr(loAlloc.DataBodyRange.Cells(r, cTool).value)) = toolNo Then

            q = CDbl(val(loAlloc.DataBodyRange.Cells(r, cQty).value))
            If q > 0 Then
                take = q
                If take > shiftQty Then take = shiftQty

                relID = Trim$(CStr(loAlloc.DataBodyRange.Cells(r, cRel).value))

                'Decrease this WO allocation row
                loAlloc.DataBodyRange.Cells(r, cQty).value = q - take

                'Delete if zero
                If CDbl(val(loAlloc.DataBodyRange.Cells(r, cQty).value)) <= 0 Then
                    loAlloc.ListRows(r).Delete
                    r = r - 1
                End If

                'Increase/add INV allocation row
                AddOrIncreaseINVAllocation loAlloc, relID, toolNo, take

                shiftQty = shiftQty - take
            End If
        End If

        r = r + 1
    Loop

    If shiftQty > 0.0000001 Then
        MsgBox "Warning: Could not shift the full requested allocated quantity from WO to INV." & vbCrLf & _
               "Remaining shift amount: " & shiftQty, vbExclamation
    End If
End Sub

Private Sub AddOrIncreaseINVAllocation(ByVal loAlloc As ListObject, ByVal relID As String, ByVal toolNo As String, ByVal addQty As Double)
    If addQty <= 0 Then Exit Sub

    Dim cRel As Long, cWO As Long, cTool As Long, cQty As Long
    cRel = ColIndexSafe(loAlloc, "Release ID")
    cWO = ColIndexAny(loAlloc, "WO", "WO #")
    cTool = ColIndexAny(loAlloc, "Tool", "Tool #")
    cQty = ColIndexSafe(loAlloc, "Alloc Qty")

    Dim r As Long
    If Not loAlloc.DataBodyRange Is Nothing Then
        For r = 1 To loAlloc.DataBodyRange.rows.Count
            If Trim$(CStr(loAlloc.DataBodyRange.Cells(r, cRel).value)) = relID _
               And Trim$(CStr(loAlloc.DataBodyRange.Cells(r, cWO).value)) = "INV" _
               And Trim$(CStr(loAlloc.DataBodyRange.Cells(r, cTool).value)) = toolNo Then

                loAlloc.DataBodyRange.Cells(r, cQty).value = CDbl(val(loAlloc.DataBodyRange.Cells(r, cQty).value)) + addQty
                Exit Sub
            End If
        Next r
    End If

    Dim lr As ListRow
    Set lr = loAlloc.ListRows.Add
    lr.Range.Cells(1, cRel).value = relID
    lr.Range.Cells(1, cWO).value = "INV"
    lr.Range.Cells(1, cTool).value = toolNo
    lr.Range.Cells(1, cQty).value = addQty
End Sub

'======================================================================================
' Inventory write
'======================================================================================

Private Sub AddInvLine(ByVal loInv As ListObject, ByVal woNum As String, ByVal toolNo As String, ByVal qtyToPost As Double, ByVal notes As String, ByVal shiftQty As Double)
    Dim cWO As Long, cTool As Long, cQty As Long, cTS As Long, cNotes As Long
    cWO = ColIndexAny(loInv, "WO", "WO #")
    cTool = ColIndexAny(loInv, "Tool", "Tool #")
    cQty = ColIndexSafe(loInv, "Qty")

    If cWO = 0 Or cTool = 0 Or cQty = 0 Then
        Err.Raise 5, , "tblInvMaster is missing required columns (WO, Tool, Qty)."
    End If

    cTS = ColIndexAny(loInv, "Inv Timestamp", "Timestamp")
    cNotes = ColIndexSafe(loInv, "Notes")

    Dim lr As ListRow
    Set lr = loInv.ListRows.Add
    lr.Range.Cells(1, cWO).value = woNum
    lr.Range.Cells(1, cTool).value = toolNo
    lr.Range.Cells(1, cQty).value = qtyToPost
    If cTS > 0 Then lr.Range.Cells(1, cTS).value = VBA.Now
    If cNotes > 0 Then
        lr.Range.Cells(1, cNotes).value = "Posted from WO. Shifted WO->INV alloc: " & shiftQty & IIf(Len(notes) > 0, " | " & notes, vbNullString)
    End If
End Sub

'======================================================================================
' Archive Work Order row (active -> archive)
'======================================================================================

Private Sub ArchiveWorkOrderRow(ByVal loWO As ListObject, ByVal loWOArch As ListObject, ByVal woRowIndex As Long, ByVal doneDisposition As String)
    If loWO Is Nothing Or loWOArch Is Nothing Then Exit Sub
    If loWO.DataBodyRange Is Nothing Then Exit Sub
    If woRowIndex < 1 Or woRowIndex > loWO.DataBodyRange.rows.Count Then Exit Sub

    Dim newRow As ListRow
    Set newRow = loWOArch.ListRows.Add

    'Copy matching columns by header name (with WO/WO # compatibility)
    Dim cA As Long, cB As Long, h As String
    For cA = 1 To loWOArch.ListColumns.Count
        h = CStr(loWOArch.HeaderRowRange.Cells(1, cA).value)
        If Len(h) = 0 Then GoTo NextCol

        'Handle WO column name differences
        If StrComp(h, "WO #", vbTextCompare) = 0 Or StrComp(h, "WO", vbTextCompare) = 0 Then
            cB = ColIndexAny(loWO, "WO", "WO #")
        Else
            cB = ColIndexSafe(loWO, h)
        End If

        If cB > 0 Then
            newRow.Range.Cells(1, cA).value = loWO.DataBodyRange.Cells(woRowIndex, cB).value
        End If

NextCol:
    Next cA

    'Stamp disposition/date if those columns exist in archive
    Dim cDisp As Long, cDoneDate As Long
    cDisp = ColIndexSafe(loWOArch, "Done Disposition")
    cDoneDate = ColIndexSafe(loWOArch, "Done Date")
    If cDisp > 0 Then newRow.Range.Cells(1, cDisp).value = doneDisposition
    If cDoneDate > 0 Then newRow.Range.Cells(1, cDoneDate).value = VBA.Now

    'Delete from active
    loWO.ListRows(woRowIndex).Delete
End Sub

'======================================================================================
' Helpers: allocation sums + milk run allocated sums
'======================================================================================

Private Function SumAllocForWOAndTool(ByVal loAlloc As ListObject, ByVal woNum As String, ByVal toolNo As String) As Double
    SumAllocForWOAndTool = 0#
    If loAlloc Is Nothing Then Exit Function
    If loAlloc.DataBodyRange Is Nothing Then Exit Function

    Dim cWO As Long, cTool As Long, cQty As Long
    cWO = ColIndexAny(loAlloc, "WO", "WO #")
    cTool = ColIndexAny(loAlloc, "Tool", "Tool #")
    cQty = ColIndexSafe(loAlloc, "Alloc Qty")
    If cWO = 0 Or cTool = 0 Or cQty = 0 Then Exit Function

    Dim r As Long, vWO As String, vTool As String
    For r = 1 To loAlloc.DataBodyRange.rows.Count
        vWO = Trim$(CStr(loAlloc.DataBodyRange.Cells(r, cWO).value))
        vTool = Trim$(CStr(loAlloc.DataBodyRange.Cells(r, cTool).value))
        If vWO = woNum And vTool = toolNo Then
            SumAllocForWOAndTool = SumAllocForWOAndTool + CDbl(val(loAlloc.DataBodyRange.Cells(r, cQty).value))
        End If
    Next r
End Function

'Counts ONLY allocated milk run rows (Release ID not blank) that are still queued.
Private Function SumMilkRunAllocatedForWOAndTool(ByVal loMilk As ListObject, ByVal woNum As String, ByVal toolNo As String) As Double
    SumMilkRunAllocatedForWOAndTool = 0#
    If loMilk Is Nothing Then Exit Function
    If loMilk.DataBodyRange Is Nothing Then Exit Function

    Dim cStatus As Long, cRel As Long, cWO As Long, cTool As Long, cQty As Long
    cStatus = ColIndexSafe(loMilk, "Status")
    cRel = ColIndexSafe(loMilk, "Release ID")
    cWO = ColIndexAny(loMilk, "WO", "WO #")
    cTool = ColIndexAny(loMilk, "Tool", "Tool #")
    cQty = ColIndexSafe(loMilk, "Qty")

    If cStatus = 0 Or cRel = 0 Or cWO = 0 Or cTool = 0 Or cQty = 0 Then Exit Function

    Dim r As Long, st As String, relID As String, vWO As String, vTool As String
    For r = 1 To loMilk.DataBodyRange.rows.Count
        st = Trim$(CStr(loMilk.DataBodyRange.Cells(r, cStatus).value))
        If StrComp(st, "Queued", vbTextCompare) <> 0 Then GoTo NextMR

        relID = Trim$(CStr(loMilk.DataBodyRange.Cells(r, cRel).value))
        If Len(relID) = 0 Then GoTo NextMR 'unallocated MR does not count as allocated-on-bench

        vWO = Trim$(CStr(loMilk.DataBodyRange.Cells(r, cWO).value))
        vTool = Trim$(CStr(loMilk.DataBodyRange.Cells(r, cTool).value))
        If vWO = woNum And vTool = toolNo Then
            SumMilkRunAllocatedForWOAndTool = SumMilkRunAllocatedForWOAndTool + CDbl(val(loMilk.DataBodyRange.Cells(r, cQty).value))
        End If

NextMR:
    Next r
End Function

'======================================================================================
' Helpers: table / column utilities
'======================================================================================

Private Function GetTableByName(ByVal tableName As String) As ListObject
    Dim ws As Worksheet, lo As ListObject
    For Each ws In ThisWorkbook.Worksheets
        For Each lo In ws.ListObjects
            If StrComp(lo.name, tableName, vbTextCompare) = 0 Then
                Set GetTableByName = lo
                Exit Function
            End If
        Next lo
    Next ws
    Set GetTableByName = Nothing
End Function

Private Function ColIndexSafe(ByVal lo As ListObject, ByVal colName As String) As Long
    On Error Resume Next
    ColIndexSafe = lo.ListColumns(colName).Index
    On Error GoTo 0
End Function

Private Function ColIndexAny(ByVal lo As ListObject, ByVal colA As String, ByVal colB As String) As Long
    ColIndexAny = ColIndexSafe(lo, colA)
    If ColIndexAny = 0 Then ColIndexAny = ColIndexSafe(lo, colB)
End Function
