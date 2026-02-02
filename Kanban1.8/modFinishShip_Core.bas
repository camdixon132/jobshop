Attribute VB_Name = "modFinishShip_Core"
Option Explicit

Private Const FS_COL_RA_SHIPTS As String = "Shipped Timestamp"

'==========================================================
' Finish/Ship (Option B) - CORE v4
'
' v4 adds your requested behavior:
' - When loading selected Work Orders into Finish_Ship, the "Milk Run Qty"
'   auto-fills with the current allocated quantity for that WO+Tool.
'   (Capped at Qty Ready Now.)
'
' Reminder:
' - NO use of Date() anywhere (your project has a Date-token collision)
'==========================================================

Public Sub FinishShip_FromSelectedWorkOrders()
    Dim prevEvents As Boolean
    Dim loWO As ListObject
    Dim loFS As ListObject
    Dim loFlow As ListObject
    Dim loAlloc As ListObject
    Dim selRows As Collection

    Dim colWO As Long
    Dim colTool As Long
    Dim colWOQty As Long

    Dim r As Variant
    Dim woNum As String
    Dim toolNo As String
    Dim woQty As Double
    Dim disposed As Double
    Dim queued As Double
    Dim qtyReady As Double
    Dim allocQty As Double
    Dim milkDefault As Double

    Dim lr As ListRow

    prevEvents = Application.EnableEvents

    On Error GoTo CleanFail
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    modGlobals.gIsPosting = True

    Set loWO = FS_GetTableOrError(FS_SH_WORKORDERS, FS_TBL_WORKORDERS)
    Set loFS = FS_EnsureFinishShipTable()
    Set loFlow = FS_EnsureWOFlowTable()
    Set loAlloc = FS_GetTableOrError(FS_SH_ALLOC, FS_TBL_ALLOC)

    FS_ClearTableData loFS

    Set selRows = FS_SelectedTableRowIndices(loWO)
    If selRows.Count = 0 Then
        MsgBox "Select one or more rows inside the Work Orders table first.", vbExclamation
        GoTo CleanExit
    End If

    colWO = FS_ColIndex(loWO, FS_COL_WO_WONUM)
    colTool = FS_ColIndex(loWO, FS_COL_WO_TOOL)
    colWOQty = FS_ColIndex(loWO, FS_COL_WO_QTY)

    For Each r In selRows
        woNum = Trim$(CStr(loWO.DataBodyRange.Cells(CLng(r), colWO).value))
        toolNo = Trim$(CStr(loWO.DataBodyRange.Cells(CLng(r), colTool).value))

        If woNum <> vbNullString And toolNo <> vbNullString Then
            woQty = FS_NzDbl(loWO.DataBodyRange.Cells(CLng(r), colWOQty).value)

            queued = modMilkRun_Core.MilkRun_GetQueuedQty(woNum, toolNo)
            disposed = FS_GetDisposedQty(loFlow, woNum, toolNo) + queued 'ship + inventory + milk-run queued already done
            qtyReady = woQty - disposed
            If qtyReady < 0# Then qtyReady = 0#

            allocQty = FS_GetAllocatedQty(loAlloc, woNum, toolNo)
            milkDefault = allocQty
            If milkDefault > qtyReady Then milkDefault = qtyReady
            If milkDefault < 0# Then milkDefault = 0#

            Set lr = loFS.ListRows.Add
            FS_Put lr, FS_COL_FS_WO, woNum
            FS_Put lr, FS_COL_FS_TOOL, toolNo
            FS_Put lr, FS_COL_FS_WOQTY, woQty

            'Keep present for compatibility; treat as "ready" by default
            FS_Put lr, FS_COL_FS_QTYCOMP, qtyReady

            'This is the key column users edit (if needed)
            FS_Put lr, FS_COL_FS_READY, qtyReady

            FS_Put lr, FS_COL_FS_UPS, 0
            FS_Put lr, FS_COL_FS_MILK, milkDefault
            FS_Put lr, FS_COL_FS_HOLD, 0

            'Inventory remainder
            FS_PutFormula lr, FS_COL_FS_INV, "=[@[" & FS_COL_FS_READY & "]]-[@[" & FS_COL_FS_UPS & "]]-[@[" & FS_COL_FS_MILK & "]]-[@[" & FS_COL_FS_HOLD & "]]"

            FS_Put lr, FS_COL_FS_NOTES, vbNullString
        End If
    Next r

    ThisWorkbook.Worksheets(FS_SH_FINISHSHIP).Activate

CleanExit:
    modGlobals.gIsPosting = False
    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = True
    Exit Sub

CleanFail:
    MsgBox "Finish/Ship load failed: " & Err.Description, vbExclamation
    Resume CleanExit
End Sub
'Quick UPS NDA shipping directly from the Work Orders table (bypasses Finish_Ship staging).
'Ships FIFO against existing allocations (earliest allocations first), records to tblWOFlow,
'updates Releases shipped qty/status (and archives fully shipped releases), and increments
'Qty Completed on the selected WO to prevent WIP double-counting.
Public Sub FinishShip_UPSNDA_FromSelectedWorkOrder()
    If modGlobals.gIsPosting Then Exit Sub

    Dim prevCalc As XlCalculation
    prevCalc = Application.Calculation

    Dim prevEvents As Boolean
    prevEvents = Application.EnableEvents

    On Error GoTo EH

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    modGlobals.gIsPosting = True

    Dim loWO As ListObject, loAlloc As ListObject, loRel As ListObject, loFlow As ListObject
    Set loWO = FS_GetTableOrError(FS_SH_WORKORDERS, FS_TBL_WORKORDERS)
    Set loAlloc = FS_GetTableOrError(FS_SH_ALLOC, FS_TBL_ALLOC)
    Set loRel = FS_GetTableOrError(FS_SH_RELEASES, FS_TBL_RELEASES)
    Set loFlow = FS_EnsureWOFlowTable()

    'Must be selected inside tblWorkOrders
    Dim selRows As Collection
    Set selRows = FS_SelectedTableRowIndices(loWO)

    If selRows Is Nothing Or selRows.Count = 0 Then
        MsgBox "Click a cell inside tblWorkOrders (the WO row you want to ship), then run this macro again.", vbExclamation
        GoTo CleanUp
    End If

    Dim r As Long
    r = CLng(selRows(1)) 'use first selected row

    Dim cWO As Long, cTool As Long, cComp As Long
    cWO = FS_ColIndex(loWO, FS_COL_WO_WONUM)
    cTool = FS_ColIndex(loWO, FS_COL_WO_TOOL)
    cComp = FS_ColIndex(loWO, FS_COL_WO_QTYCOMP)

    Dim woNum As String, toolNo As String
    woNum = CStr(loWO.DataBodyRange.Cells(r, cWO).value)
    toolNo = CStr(loWO.DataBodyRange.Cells(r, cTool).value)

    If Len(Trim$(woNum)) = 0 Or Len(Trim$(toolNo)) = 0 Then
        MsgBox "The selected Work Order row is missing WO or Tool.", vbExclamation
        GoTo CleanUp
    End If

    Dim allocTotal As Double
    allocTotal = FS_GetAllocatedQty(loAlloc, woNum, toolNo)

    If allocTotal <= 0# Then
        MsgBox "This WO has no allocated qty to ship (allocations are what drive FIFO shipping).", vbExclamation
        GoTo CleanUp
    End If

    Dim qtyStr As String
    qtyStr = InputBox("UPS NDA Ship Qty for WO " & woNum & " (" & toolNo & ")" & vbCrLf & _
                      "Allocated Qty available to ship: " & allocTotal, _
                      "UPS NDA Ship Qty", CStr(allocTotal))

    If Len(Trim$(qtyStr)) = 0 Then GoTo CleanUp

    Dim qtyShip As Double
    qtyShip = val(qtyStr)

    If qtyShip <= 0# Then
        MsgBox "Ship qty must be > 0.", vbExclamation
        GoTo CleanUp
    End If

    If qtyShip > allocTotal Then
        MsgBox "Ship qty (" & qtyShip & ") cannot exceed allocated qty (" & allocTotal & ").", vbExclamation
        GoTo CleanUp
    End If

    'Ship FIFO from allocations
    FS_ShipFromAllocations loAlloc, loFlow, woNum, toolNo, qtyShip, FS_FLOW_METHOD_UPS, "UPS NDA (direct from Work Orders)"

    
    modEngine.Engine_Run

CleanUp:
    modGlobals.gIsPosting = False
    Application.ScreenUpdating = True
    Application.EnableEvents = prevEvents
    Application.Calculation = prevCalc
    Exit Sub

EH:
    MsgBox "FinishShip_UPSNDA_FromSelectedWorkOrder failed: " & Err.Description, vbExclamation
    Resume CleanUp
End Sub


Public Sub FinishShip_Commit()
    Dim prevEvents As Boolean

    Dim loWO As ListObject
    Dim loRel As ListObject
    Dim loAlloc As ListObject
    Dim loInv As ListObject
    Dim loFlow As ListObject
    Dim loFS As ListObject

    Dim colFS_WO As Long
    Dim colFS_Tool As Long
    Dim colFS_Ready As Long
    Dim colFS_UPS As Long
    Dim colFS_Milk As Long
    Dim colFS_Inv As Long
    Dim colFS_Hold As Long
    Dim colFS_Notes As Long

    Dim colWO_Qty As Long
    Dim colWO_Stage As Long

    
    Dim colWO_Comp As Long
    Dim rowsToArchive As Collection

    Dim fsRow As Long
    Dim woNum As String
    Dim toolNo As String
    Dim qtyReady As Double
    Dim qUPS As Double
    Dim qMilk As Double
    Dim qInv As Double
    Dim qHold As Double
    Dim notes As String

    Dim woRowIdx As Long
    Dim woQty As Double
    Dim disposedTotal As Double
    Dim allocOpen As Double, alreadyMR As Double, allocAvail As Double, allocAvailAfterUPS As Double
    Dim qMilkAlloc As Double, qMilkUnalloc As Double
    Dim colWO_OrderType As Long
    Dim woOrderType As String
    Dim isSpotBuy As Boolean
    Dim resp As VbMsgBoxResult

    Dim commitTS As Double


    Dim queuedAny As Boolean
    prevEvents = Application.EnableEvents

    On Error GoTo CleanFail
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    modGlobals.gIsPosting = True

    Set loWO = FS_GetTableOrError(FS_SH_WORKORDERS, FS_TBL_WORKORDERS)
    Set loRel = FS_GetTableOrError(FS_SH_RELEASES, FS_TBL_RELEASES)
    Set loAlloc = FS_GetTableOrError(FS_SH_ALLOC, FS_TBL_ALLOC)
    Set loInv = FS_GetTableOrError(FS_SH_INVENTORY, FS_TBL_INVENTORY)

    Set loFlow = FS_EnsureWOFlowTable()
    Set loFS = FS_EnsureFinishShipTable()

    commitTS = VBA.Now
    queuedAny = False: FinishShip_EnsureReleaseShipCols loRel
    FinishShip_EnsureArchiveTables loWO, loRel

    If loFS.DataBodyRange Is Nothing Then
        MsgBox "Finish_Ship table is empty.", vbInformation
        GoTo CleanExit
    End If

    colFS_WO = FS_ColIndex(loFS, FS_COL_FS_WO)
    colFS_Tool = FS_ColIndex(loFS, FS_COL_FS_TOOL)
    colFS_Ready = FS_ColIndex(loFS, FS_COL_FS_READY)
    colFS_UPS = FS_ColIndex(loFS, FS_COL_FS_UPS)
    colFS_Milk = FS_ColIndex(loFS, FS_COL_FS_MILK)
    colFS_Inv = FS_ColIndex(loFS, FS_COL_FS_INV)
    colFS_Hold = FS_ColIndex(loFS, FS_COL_FS_HOLD)
    colFS_Notes = FS_ColIndexSafe(loFS, FS_COL_FS_NOTES)

    colWO_Qty = FS_ColIndex(loWO, FS_COL_WO_QTY)
    colWO_Stage = FS_ColIndexSafe(loWO, FS_COL_WO_STAGE)
    
    colWO_Comp = FS_ColIndexSafe(loWO, "Qty Completed")
    colWO_OrderType = FS_ColIndexSafe(loWO, "Order Type")


    Set rowsToArchive = New Collection

    For fsRow = 1 To loFS.DataBodyRange.rows.Count
        woNum = Trim$(CStr(loFS.DataBodyRange.Cells(fsRow, colFS_WO).value))
        toolNo = Trim$(CStr(loFS.DataBodyRange.Cells(fsRow, colFS_Tool).value))
        If woNum = vbNullString Or toolNo = vbNullString Then GoTo NextFS

        qtyReady = FS_NzDbl(loFS.DataBodyRange.Cells(fsRow, colFS_Ready).value)
        If qtyReady <= 0# Then GoTo NextFS

        qUPS = FS_NzDbl(loFS.DataBodyRange.Cells(fsRow, colFS_UPS).value)
        qMilk = FS_NzDbl(loFS.DataBodyRange.Cells(fsRow, colFS_Milk).value)
        qInv = FS_NzDbl(loFS.DataBodyRange.Cells(fsRow, colFS_Inv).value)
        qHold = FS_NzDbl(loFS.DataBodyRange.Cells(fsRow, colFS_Hold).value)

        If colFS_Notes > 0 Then
            notes = CStr(loFS.DataBodyRange.Cells(fsRow, colFS_Notes).value)
        Else
            notes = vbNullString
        End If

        If (qUPS < 0#) Or (qMilk < 0#) Or (qInv < 0#) Or (qHold < 0#) Then
            MsgBox "Negative quantities are not allowed (WO " & woNum & ", Tool " & toolNo & ").", vbExclamation
            GoTo NextFS
        End If

        If Round(qUPS + qMilk + qInv + qHold, 6) <> Round(qtyReady, 6) Then
            MsgBox "Quantities must add up to Qty Ready Now (WO " & woNum & ", Tool " & toolNo & ").", vbExclamation
            GoTo NextFS
        End If


        'Pre-validate allocations:
        ' - UPS always requires allocations
        ' - Milk Run can be queued without allocations for Spot Buy, or via user override
        qMilkAlloc = qMilk
        qMilkUnalloc = 0#
        woOrderType = vbNullString
        isSpotBuy = False

        woRowIdx = FS_FindWorkOrderRow(loWO, woNum, toolNo)
        If (woRowIdx > 0) And (colWO_OrderType > 0) Then
            woOrderType = Trim$(CStr(loWO.DataBodyRange.Cells(woRowIdx, colWO_OrderType).value))
            If InStr(1, woOrderType, "spot", vbTextCompare) > 0 Then isSpotBuy = True
        End If

        allocOpen = FS_GetAllocatedQty(loAlloc, woNum, toolNo)
        alreadyMR = modMilkRun_Core.MilkRun_GetQueuedQty(woNum, toolNo)
        allocAvail = allocOpen - alreadyMR

        'UPS requires allocations (release-backed shipping)
        If qUPS > 0# Then
            If allocAvail < qUPS - 0.000001 Then
                MsgBox "Not enough allocations to ship UPS qty for this line:" & vbCrLf & _
                       "WO " & woNum & " / Tool " & toolNo & vbCrLf & _
                       "Requested UPS: " & qUPS & vbCrLf & _
                       "Open allocations: " & allocOpen & vbCrLf & _
                       "Already queued to Milk Run: " & alreadyMR & vbCrLf & _
                       "Available now: " & allocAvail & vbCrLf & vbCrLf & _
                       "No changes were made for this Finish/Ship line.", vbExclamation
                GoTo NextFS
            End If
            allocAvailAfterUPS = allocAvail - qUPS
        Else
            allocAvailAfterUPS = allocAvail
        End If

        'Milk Run: queue allocated portion normally; optionally queue the remainder as SPOT/UNALLOCATED
        If qMilk > 0# Then
            If allocAvailAfterUPS >= qMilk - 0.000001 Then
                qMilkAlloc = qMilk
                qMilkUnalloc = 0#
            Else
                qMilkAlloc = allocAvailAfterUPS
                If qMilkAlloc < 0# Then qMilkAlloc = 0#
                qMilkUnalloc = qMilk - qMilkAlloc

                If Not isSpotBuy Then
                    
resp = MsgBox("Milk Run qty exceeds allocation for this WO/Tool." & vbCrLf & vbCrLf & _
              "WO " & woNum & " / Tool " & toolNo & vbCrLf & _
              "Order Type: " & IIf(woOrderType = vbNullString, "(blank)", woOrderType) & vbCrLf & _
              "Requested MR: " & qMilk & vbCrLf & _
              "Allocated available (after UPS): " & allocAvailAfterUPS & vbCrLf & _
              "Unallocated remainder: " & qMilkUnalloc & vbCrLf & vbCrLf & _
              "Choose what to do:" & vbCrLf & _
              "YES = queue allocated to Milk Run AND move the remainder to Inventory" & vbCrLf & _
              "NO  = cancel (no changes)" & vbCrLf & _
              "CANCEL = OVERSHIP (queue ALL to Milk Run; remainder will be UNALLOCATED)", _
              vbYesNoCancel + vbExclamation, "Milk Run Allocation Warning")

If resp = vbNo Then
    GoTo NextFS
ElseIf resp = vbYes Then
    'Queue allocated to Milk Run, move remainder to Inventory
    qInv = qInv + qMilkUnalloc
    qMilk = qMilkAlloc
    qMilkUnalloc = 0#
Else
    'CANCEL = Overship -> keep qMilkUnalloc, it will be queued as UNALLOCATED
End If
                End If
            End If
        End If

        If qUPS > 0# Then FS_ShipFromAllocations loAlloc, loFlow, woNum, toolNo, qUPS, FS_FLOW_METHOD_UPS, notes
        If qMilkAlloc > 0# Then
            queuedAny = True
            modMilkRun_Core.MilkRun_QueueFromAllocations loAlloc, woNum, toolNo, qMilkAlloc, notes
        End If
        If qMilkUnalloc > 0# Then
            queuedAny = True
            modMilkRun_SpotBuy.MilkRun_QueueSpotBuy woNum, toolNo, qMilkUnalloc, notes, IIf(isSpotBuy, "SPOT", "UNALLOCATED")
        End If

        If qInv > 0# Then
            FS_AddInventoryOnHand loInv, toolNo, qInv
            modInvLines_Core.InvLines_AddFromFinishShip woNum, toolNo, qInv, notes
            FS_AppendFlow loFlow, woNum, toolNo, FS_FLOW_EVENT_INV, vbNullString, vbNullString, qInv, notes
            Dim qInvShift As Double

            qInvShift = qInv

            Dim allocCanShift As Double

            allocCanShift = allocAvailAfterUPS - qMilkAlloc

            If allocCanShift < 0# Then allocCanShift = 0#

            If qInvShift > allocCanShift Then qInvShift = allocCanShift

            If qInvShift > 0# Then FS_ShiftAllocationsToInventory loAlloc, toolNo, woNum, qInvShift
End If

        'Update Qty Completed (prevents double-counting WIP after moving parts to MR/INV/UPS)
        If colWO_Comp > 0 Then
            woRowIdx = FS_FindWorkOrderRow(loWO, woNum, toolNo)
            If woRowIdx > 0 Then
                Dim compCur As Double, compAdd As Double
                compCur = FS_NzDbl(loWO.DataBodyRange.Cells(woRowIdx, colWO_Comp).value)
                woQty = FS_NzDbl(loWO.DataBodyRange.Cells(woRowIdx, colWO_Qty).value)
                compAdd = qUPS + qMilkAlloc + qMilkUnalloc + qInv
                If compAdd > 0# Then
                    compCur = compCur + compAdd
                    If woQty > 0# And compCur > woQty Then compCur = woQty
                    loWO.DataBodyRange.Cells(woRowIdx, colWO_Comp).value = compCur
                End If
            End If
        End If


        'Archive WO if fully disposed (ship + inventory >= WO qty)
        woRowIdx = FS_FindWorkOrderRow(loWO, woNum, toolNo)
        If woRowIdx > 0 Then
            woQty = FS_NzDbl(loWO.DataBodyRange.Cells(woRowIdx, colWO_Qty).value)
            disposedTotal = FS_GetDisposedQty(loFlow, woNum, toolNo) + modMilkRun_Core.MilkRun_GetQueuedQty(woNum, toolNo)

            If disposedTotal >= woQty - 0.000001 Then
                If colWO_Stage > 0 Then loWO.DataBodyRange.Cells(woRowIdx, colWO_Stage).value = "Done"
                rowsToArchive.Add woRowIdx
            End If
        End If

NextFS:
    Next fsRow

    FS_DeleteZeroAllocationRows loAlloc

    FinishShip_UpdateReleasesShipped loRel, loFlow
    FinishShip_ArchiveFullyShippedReleases loRel, commitTS
    FinishShip_ArchiveWorkOrdersByRowIndex loWO, rowsToArchive

    On Error Resume Next
    modEngine.Engine_Run
    On Error GoTo 0

    If queuedAny Then
        On Error Resume Next
        ThisWorkbook.Worksheets("Milk_Run").Activate
        On Error GoTo 0
    End If

    MsgBox "Finish/Ship committed.", vbInformation

CleanExit:
    modGlobals.gIsPosting = False
    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = True
    Exit Sub

CleanFail:
    MsgBox "Finish/Ship commit failed: " & Err.Description, vbExclamation
    Resume CleanExit
End Sub

'==========================================================
' Ship from Inventory (when a release is covered by INV)
' Usage:
'   1) On Releases sheet, select one or more rows inside tblReleases
'   2) Run: FinishShip_ShipFromInventory_SelectedReleases
'
' Behavior:
'   - Ships the FULL inventory allocation for each selected release line
'     (WO = "INV" in tblAllocations), using one chosen method for the run.
'   - Consumes from Inventory!tblInvMaster (FIFO).
'   - Writes WOFlow rows (WO="INV") so Shipped Qty / Ship Status update works.
'   - Archives releases when fully shipped (same logic as finish/ship commit).
'==========================================================

Public Sub FinishShip_ShipFromInventory_SelectedReleases()
    Dim prevEvents As Boolean
    Dim loRel As ListObject
    Dim loAlloc As ListObject
    Dim loInv As ListObject
    Dim loFlow As ListObject
    Dim selRows As Collection

    Dim cRelID As Long, cTool As Long
    Dim r As Variant
    Dim relID As String, toolNo As String
    Dim invAllocQty As Double
    Dim onhand As Double

    Dim method As String
    Dim notes As String
    Dim resp As VbMsgBoxResult
    Dim commitTS As Double

    Dim queuedAny As Boolean
    prevEvents = Application.EnableEvents

    On Error GoTo CleanFail
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    modGlobals.gIsPosting = True

    Set loRel = FS_GetTableOrError(FS_SH_RELEASES, FS_TBL_RELEASES)
    Set loAlloc = FS_GetTableOrError(FS_SH_ALLOC, FS_TBL_ALLOC)
    Set loInv = FS_GetTableOrError(FS_SH_INVENTORY, FS_TBL_INVENTORY)
    Set loFlow = FS_EnsureWOFlowTable()

    Set selRows = FS_SelectedTableRowIndices(loRel)
    If selRows.Count = 0 Then
        MsgBox "Select one or more rows inside the Releases table first.", vbExclamation
        GoTo CleanExit
    End If

    resp = MsgBox("Ship selected release lines FROM INVENTORY using Milk Run?" & vbCrLf & _
                  "Yes = Milk Run" & vbCrLf & _
                  "No  = UPS NDA" & vbCrLf & _
                  "Cancel = abort", vbYesNoCancel + vbQuestion, "Ship From Inventory")
    If resp = vbCancel Then GoTo CleanExit
    If resp = vbYes Then
        method = FS_FLOW_METHOD_MILK
    Else
        method = FS_FLOW_METHOD_UPS
    End If

    notes = InputBox("Optional notes for this shipment (blank is OK):", "Ship From Inventory Notes", vbNullString)

    cRelID = FS_ColIndex(loRel, FS_COL_R_RELID)
    cTool = FS_ColIndex(loRel, FS_COL_R_TOOL)

    commitTS = VBA.Now
    queuedAny = False

    For Each r In selRows
        relID = Trim$(CStr(loRel.DataBodyRange.Cells(CLng(r), cRelID).value))
        toolNo = Trim$(CStr(loRel.DataBodyRange.Cells(CLng(r), cTool).value))
        If relID = vbNullString Or toolNo = vbNullString Then GoTo NextLine

        invAllocQty = FS_GetInvAllocationQty(loAlloc, relID, toolNo)
        If invAllocQty <= 0# Then GoTo NextLine

        onhand = FS_GetInventoryOnHand(loInv, toolNo)
        If onhand + 0.000001 < invAllocQty Then
            MsgBox "Inventory on-hand is less than the INV allocation for:" & vbCrLf & _
                   "Release: " & relID & vbCrLf & _
                   "Tool: " & toolNo & vbCrLf & _
                   "INV Alloc: " & invAllocQty & vbCrLf & _
                   "On Hand: " & onhand & vbCrLf & vbCrLf & _
                   "Fix inventory/allocations first (recalc/auto-allocate), then try again.", vbExclamation
            GoTo NextLine
        End If

        '1) Decrement inventory on-hand immediately so staged parts are not "available" to other demand
        FS_SubtractInventoryOnHand loInv, toolNo, invAllocQty

        If method = FS_FLOW_METHOD_MILK Then
            'Milk run now stages into the Milk_Run queue (no SHIP event yet, allocations remain until weekly commit)
            queuedAny = True
            modMilkRun_Core.MilkRun_QueueFromInventoryReleaseLine relID, toolNo, invAllocQty, notes
        Else
            'UPS NDA ships immediately: decrement INV allocations + write WOFlow SHIP rows
            FS_ShipInvAllocForRelease loAlloc, loFlow, relID, toolNo, invAllocQty, method, notes
        End If

NextLine:
    Next r

    'Clean up allocations with 0
    FS_DeleteZeroAllocationRows loAlloc

    'If UPS NDA shipped, update shipped qty/status and archive fully shipped releases.
    'If Milk Run staged, do NOT mark shipped yet.
    If method <> FS_FLOW_METHOD_MILK Then
        FinishShip_UpdateReleasesShipped loRel, loFlow
        FinishShip_ArchiveFullyShippedReleases loRel, commitTS
    End If

    On Error Resume Next
    modEngine.Engine_Run
    On Error GoTo 0

    MsgBox "Inventory shipment posted.", vbInformation

CleanExit:
    modGlobals.gIsPosting = False
    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = True
    Exit Sub

CleanFail:
    MsgBox "Ship from inventory failed: " & Err.Description, vbExclamation
    Resume CleanExit
End Sub

Private Function FS_GetInvAllocationQty(ByVal loAlloc As ListObject, ByVal relID As String, ByVal toolNo As String) As Double
    Dim cRel As Long, cWO As Long, cTool As Long, cQty As Long
    Dim i As Long

    FS_GetInvAllocationQty = 0#
    If loAlloc Is Nothing Then Exit Function
    If loAlloc.DataBodyRange Is Nothing Then Exit Function

    cRel = FS_ColIndex(loAlloc, FS_COL_A_RELID)
    cWO = FS_ColIndex(loAlloc, FS_COL_A_WO)
    cTool = FS_ColIndex(loAlloc, FS_COL_A_TOOL)
    cQty = FS_ColIndex(loAlloc, FS_COL_A_QTY)

    For i = 1 To loAlloc.DataBodyRange.rows.Count
        If CStr(loAlloc.DataBodyRange.Cells(i, cRel).value) = relID Then
            If CStr(loAlloc.DataBodyRange.Cells(i, cWO).value) = FS_INV_WO_CODE Then
                If CStr(loAlloc.DataBodyRange.Cells(i, cTool).value) = toolNo Then
                    FS_GetInvAllocationQty = FS_GetInvAllocationQty + FS_NzDbl(loAlloc.DataBodyRange.Cells(i, cQty).value)
                End If
            End If
        End If
    Next i
End Function

Private Function FS_GetInventoryOnHand(ByVal loInv As ListObject, ByVal toolNo As String) As Double
    'Source of truth is Inventory!tblInvMaster (no legacy summary/lines tables).
    FS_GetInventoryOnHand = modInvLines_Core.InvLines_OnHandQty(toolNo)
End Function


Private Sub FS_SubtractInventoryOnHand(ByVal loInv As ListObject, ByVal toolNo As String, ByVal qtyToSubtract As Double)
    If qtyToSubtract <= 0# Then Exit Sub
    'Consume FIFO from Inventory!tblInvMaster
    modInvLines_Core.InvLines_ConsumeFIFO toolNo, qtyToSubtract, "Finish/Ship consume"
End Sub


Private Sub FS_ShipInvAllocForRelease(ByVal loAlloc As ListObject, ByVal loFlow As ListObject, ByVal relID As String, ByVal toolNo As String, ByVal qtyToShip As Double, ByVal method As String, ByVal notes As String)
    Dim remaining As Double
    Dim cRel As Long, cWO As Long, cTool As Long, cQty As Long
    Dim i As Long
    Dim aQty As Double, takeQty As Double

    remaining = qtyToShip
    If remaining <= 0# Then Exit Sub
    If loAlloc.DataBodyRange Is Nothing Then Exit Sub

    cRel = FS_ColIndex(loAlloc, FS_COL_A_RELID)
    cWO = FS_ColIndex(loAlloc, FS_COL_A_WO)
    cTool = FS_ColIndex(loAlloc, FS_COL_A_TOOL)
    cQty = FS_ColIndex(loAlloc, FS_COL_A_QTY)

    For i = 1 To loAlloc.DataBodyRange.rows.Count
        If remaining <= 0# Then Exit For

        If CStr(loAlloc.DataBodyRange.Cells(i, cRel).value) = relID Then
            If CStr(loAlloc.DataBodyRange.Cells(i, cWO).value) = FS_INV_WO_CODE Then
                If CStr(loAlloc.DataBodyRange.Cells(i, cTool).value) = toolNo Then
                    aQty = FS_NzDbl(loAlloc.DataBodyRange.Cells(i, cQty).value)
                    If aQty > 0# Then
                        takeQty = aQty
                        If takeQty > remaining Then takeQty = remaining

                        loAlloc.DataBodyRange.Cells(i, cQty).value = aQty - takeQty
                        FS_AppendFlow loFlow, FS_INV_WO_CODE, toolNo, FS_FLOW_EVENT_SHIP, method, relID, takeQty, notes

                        remaining = remaining - takeQty
                    End If
                End If
            End If
        End If
    Next i

    If remaining > 0.000001 Then
        MsgBox "Not enough INV allocations to ship " & qtyToShip & " for " & relID & " / " & toolNo & ".", vbExclamation
    End If
End Sub


'==========================================================
' Internal helpers
'==========================================================

Private Function FS_GetAllocatedQty(ByVal loAlloc As ListObject, ByVal woNum As String, ByVal toolNo As String) As Double
    Dim colWO As Long, colTool As Long, colQty As Long
    Dim r As Long
    Dim q As Double

    FS_GetAllocatedQty = 0#
    If loAlloc Is Nothing Then Exit Function
    If loAlloc.DataBodyRange Is Nothing Then Exit Function

    colWO = FS_ColIndex(loAlloc, FS_COL_A_WO)
    colTool = FS_ColIndex(loAlloc, FS_COL_A_TOOL)
    colQty = FS_ColIndex(loAlloc, FS_COL_A_QTY)

    For r = 1 To loAlloc.DataBodyRange.rows.Count
        If CStr(loAlloc.DataBodyRange.Cells(r, colWO).value) = woNum Then
            If CStr(loAlloc.DataBodyRange.Cells(r, colTool).value) = toolNo Then
                q = FS_NzDbl(loAlloc.DataBodyRange.Cells(r, colQty).value)
                If q > 0# Then FS_GetAllocatedQty = FS_GetAllocatedQty + q
            End If
        End If
    Next r
End Function

Private Sub FS_ShipFromAllocations(ByVal loAlloc As ListObject, ByVal loFlow As ListObject, ByVal woNum As String, ByVal toolNo As String, ByVal qtyToShip As Double, ByVal method As String, ByVal notes As String)
    Dim remaining As Double
    Dim colRel As Long, colWO As Long, colTool As Long, colQty As Long
    Dim r As Long
    Dim aQty As Double, takeQty As Double
    Dim relID As String

    remaining = qtyToShip
    If remaining <= 0# Then Exit Sub
    If loAlloc.DataBodyRange Is Nothing Then Exit Sub

    colRel = FS_ColIndex(loAlloc, FS_COL_A_RELID)
    colWO = FS_ColIndex(loAlloc, FS_COL_A_WO)
    colTool = FS_ColIndex(loAlloc, FS_COL_A_TOOL)
    colQty = FS_ColIndex(loAlloc, FS_COL_A_QTY)

    For r = 1 To loAlloc.DataBodyRange.rows.Count
        If remaining <= 0# Then Exit For

        If CStr(loAlloc.DataBodyRange.Cells(r, colWO).value) = woNum Then
            If CStr(loAlloc.DataBodyRange.Cells(r, colTool).value) = toolNo Then
                aQty = FS_NzDbl(loAlloc.DataBodyRange.Cells(r, colQty).value)
                If aQty > 0# Then
                    takeQty = aQty
                    If takeQty > remaining Then takeQty = remaining
                    relID = CStr(loAlloc.DataBodyRange.Cells(r, colRel).value)

                    loAlloc.DataBodyRange.Cells(r, colQty).value = aQty - takeQty
                    FS_AppendFlow loFlow, woNum, toolNo, FS_FLOW_EVENT_SHIP, method, relID, takeQty, notes

                    remaining = remaining - takeQty
                End If
            End If
        End If
    Next r

    If remaining > 0.000001 Then
        MsgBox "Not enough allocations to ship " & qtyToShip & _
               " for WO " & woNum & " / Tool " & toolNo & "." & vbCrLf & _
               "Ship exceeded allocated qty by " & remaining & ".", vbExclamation
    End If
End Sub

Private Sub FS_ShiftAllocationsToInventory(ByVal loAlloc As ListObject, ByVal toolNo As String, ByVal woNum As String, ByVal qtyToShift As Double)
    Dim remaining As Double
    Dim colRel As Long, colWO As Long, colTool As Long, colQty As Long
    Dim colRelKey As Long, colAllocDay As Long, colNotes As Long
    Dim r As Long
    Dim aQty As Double, takeQty As Double
    Dim relID As String, relKey As String

    remaining = qtyToShift
    If remaining <= 0# Then Exit Sub
    If loAlloc.DataBodyRange Is Nothing Then Exit Sub

    colRel = FS_ColIndex(loAlloc, FS_COL_A_RELID)
    colWO = FS_ColIndex(loAlloc, FS_COL_A_WO)
    colTool = FS_ColIndex(loAlloc, FS_COL_A_TOOL)
    colQty = FS_ColIndex(loAlloc, FS_COL_A_QTY)

    colRelKey = FS_ColIndexSafe(loAlloc, FS_COL_A_RELKEY)
    colAllocDay = FS_ColIndexSafe(loAlloc, "Alloc Date")
    colNotes = FS_ColIndexSafe(loAlloc, FS_COL_A_NOTES)

    For r = 1 To loAlloc.DataBodyRange.rows.Count
        If remaining <= 0# Then Exit For

        If CStr(loAlloc.DataBodyRange.Cells(r, colWO).value) = woNum Then
            If CStr(loAlloc.DataBodyRange.Cells(r, colTool).value) = toolNo Then
                aQty = FS_NzDbl(loAlloc.DataBodyRange.Cells(r, colQty).value)
                If aQty > 0# Then
                    takeQty = aQty
                    If takeQty > remaining Then takeQty = remaining
                    relID = CStr(loAlloc.DataBodyRange.Cells(r, colRel).value)

                    If colRelKey > 0 Then
                        relKey = CStr(loAlloc.DataBodyRange.Cells(r, colRelKey).value)
                    Else
                        relKey = relID & "|" & toolNo
                    End If

                    loAlloc.DataBodyRange.Cells(r, colQty).value = aQty - takeQty
                    FS_AddOrIncreaseInvAllocation loAlloc, relID, toolNo, relKey, takeQty, colAllocDay, colNotes, colRelKey

                    remaining = remaining - takeQty
                End If
            End If
        End If
    Next r
End Sub

Private Sub FS_AddOrIncreaseInvAllocation(ByVal loAlloc As ListObject, ByVal relID As String, ByVal toolNo As String, ByVal relKey As String, ByVal qty As Double, ByVal colAllocDay As Long, ByVal colNotes As Long, ByVal colRelKey As Long)
    Dim colRel As Long, colWO As Long, colTool As Long, colQty As Long
    Dim r As Long
    Dim lr As ListRow
    Dim dayStamp As Double

    If qty <= 0# Then Exit Sub

    colRel = FS_ColIndex(loAlloc, FS_COL_A_RELID)
    colWO = FS_ColIndex(loAlloc, FS_COL_A_WO)
    colTool = FS_ColIndex(loAlloc, FS_COL_A_TOOL)
    colQty = FS_ColIndex(loAlloc, FS_COL_A_QTY)

    If Not loAlloc.DataBodyRange Is Nothing Then
        For r = 1 To loAlloc.DataBodyRange.rows.Count
            If CStr(loAlloc.DataBodyRange.Cells(r, colWO).value) = FS_INV_WO_CODE Then
                If CStr(loAlloc.DataBodyRange.Cells(r, colRel).value) = relID Then
                    If CStr(loAlloc.DataBodyRange.Cells(r, colTool).value) = toolNo Then
                        loAlloc.DataBodyRange.Cells(r, colQty).value = FS_NzDbl(loAlloc.DataBodyRange.Cells(r, colQty).value) + qty
                        Exit Sub
                    End If
                End If
            End If
        Next r
    End If

    Set lr = loAlloc.ListRows.Add
    FS_Put lr, FS_COL_A_RELID, relID
    FS_Put lr, FS_COL_A_WO, FS_INV_WO_CODE
    FS_Put lr, FS_COL_A_TOOL, toolNo
    FS_Put lr, FS_COL_A_QTY, qty

    dayStamp = Int(VBA.Now)
    If colAllocDay > 0 Then lr.Range.Cells(1, colAllocDay).value = dayStamp
    If colNotes > 0 Then lr.Range.Cells(1, colNotes).value = "Shifted to inventory from " & relKey
    If colRelKey > 0 Then lr.Range.Cells(1, colRelKey).value = relKey
End Sub

Private Sub FS_AddInventoryOnHand(ByVal loInv As ListObject, ByVal toolNo As String, ByVal qtyToAdd As Double)
    If qtyToAdd <= 0# Then Exit Sub
    'Add as a new row in Inventory!tblInvMaster
    modInvLines_Core.InvLines_AddManual toolNo, qtyToAdd, "Finish/Ship add"
End Sub


Private Sub FS_AppendFlow(ByVal loFlow As ListObject, ByVal woNum As String, ByVal toolNo As String, ByVal evt As String, ByVal method As String, ByVal relID As String, ByVal qty As Double, ByVal notes As String)
    Dim lr As ListRow
    If qty <= 0# Then Exit Sub

    Set lr = loFlow.ListRows.Add
    FS_Put lr, FS_COL_F_TS, VBA.Now
    FS_Put lr, FS_COL_F_USER, Application.UserName
    FS_Put lr, FS_COL_F_WO, woNum
    FS_Put lr, FS_COL_F_TOOL, toolNo
    FS_Put lr, FS_COL_F_EVENT, evt
    FS_Put lr, FS_COL_F_METHOD, method
    FS_Put lr, FS_COL_F_RELID, relID
    FS_Put lr, FS_COL_F_QTY, qty
    FS_Put lr, FS_COL_F_NOTES, notes
End Sub

Private Function FS_GetDisposedQty(ByVal loFlow As ListObject, ByVal woNum As String, ByVal toolNo As String) As Double
    Dim colWO As Long, colTool As Long, colEvt As Long, colQty As Long
    Dim r As Long
    Dim evt As String

    FS_GetDisposedQty = 0#
    If loFlow Is Nothing Then Exit Function
    If loFlow.DataBodyRange Is Nothing Then Exit Function

    colWO = FS_ColIndex(loFlow, FS_COL_F_WO)
    colTool = FS_ColIndex(loFlow, FS_COL_F_TOOL)
    colEvt = FS_ColIndex(loFlow, FS_COL_F_EVENT)
    colQty = FS_ColIndex(loFlow, FS_COL_F_QTY)

    For r = 1 To loFlow.DataBodyRange.rows.Count
        If CStr(loFlow.DataBodyRange.Cells(r, colWO).value) = woNum Then
            If CStr(loFlow.DataBodyRange.Cells(r, colTool).value) = toolNo Then
                evt = CStr(loFlow.DataBodyRange.Cells(r, colEvt).value)
                If (evt = FS_FLOW_EVENT_SHIP) Or (evt = FS_FLOW_EVENT_INV) Then
                    FS_GetDisposedQty = FS_GetDisposedQty + FS_NzDbl(loFlow.DataBodyRange.Cells(r, colQty).value)
                End If
            End If
        End If
    Next r
End Function

'--- Release update + archiving

Private Sub FinishShip_UpdateReleasesShipped(ByVal loRel As ListObject, ByVal loFlow As ListObject)
    Dim shipped As Object
    Dim colEvt As Long, colRelID As Long, colTool As Long, colQty As Long
    Dim r As Long, rid As String, t As String, k As String, q As Double
    Dim colRelID2 As Long, colTool2 As Long, colQty2 As Long, colShip As Long, colStatus As Long
    Dim rr As Long, key As String, shipQty As Double, relQty As Double

    Set shipped = CreateObject("Scripting.Dictionary")

    If Not loFlow.DataBodyRange Is Nothing Then
        colEvt = FS_ColIndex(loFlow, FS_COL_F_EVENT)
        colRelID = FS_ColIndex(loFlow, FS_COL_F_RELID)
        colTool = FS_ColIndex(loFlow, FS_COL_F_TOOL)
        colQty = FS_ColIndex(loFlow, FS_COL_F_QTY)

        For r = 1 To loFlow.DataBodyRange.rows.Count
            If CStr(loFlow.DataBodyRange.Cells(r, colEvt).value) = FS_FLOW_EVENT_SHIP Then
                rid = CStr(loFlow.DataBodyRange.Cells(r, colRelID).value)
                t = CStr(loFlow.DataBodyRange.Cells(r, colTool).value)
                If rid <> vbNullString And t <> vbNullString Then
                    k = rid & "|" & t
                    q = FS_NzDbl(loFlow.DataBodyRange.Cells(r, colQty).value)
                    If shipped.Exists(k) Then shipped(k) = CDbl(shipped(k)) + q Else shipped.Add k, q
                End If
            End If
        Next r
    End If

    If loRel.DataBodyRange Is Nothing Then Exit Sub

    colRelID2 = FS_ColIndex(loRel, FS_COL_R_RELID)
    colTool2 = FS_ColIndex(loRel, FS_COL_R_TOOL)
    colQty2 = FS_ColIndex(loRel, FS_COL_R_QTY)
    colShip = FS_ColIndex(loRel, FS_COL_R_SHIPPEDQTY)
    colStatus = FS_ColIndex(loRel, FS_COL_R_SHIPSTATUS)

    For rr = 1 To loRel.DataBodyRange.rows.Count
        rid = CStr(loRel.DataBodyRange.Cells(rr, colRelID2).value)
        t = CStr(loRel.DataBodyRange.Cells(rr, colTool2).value)
        key = rid & "|" & t

        If shipped.Exists(key) Then shipQty = CDbl(shipped(key)) Else shipQty = 0#
        relQty = FS_NzDbl(loRel.DataBodyRange.Cells(rr, colQty2).value)

        loRel.DataBodyRange.Cells(rr, colShip).value = shipQty

        If shipQty >= relQty - 0.000001 Then
            loRel.DataBodyRange.Cells(rr, colStatus).value = "Shipped"
        ElseIf shipQty <= 0.000001 Then
            loRel.DataBodyRange.Cells(rr, colStatus).value = "Open"
        Else
            loRel.DataBodyRange.Cells(rr, colStatus).value = "Partial"
        End If
    Next rr
End Sub

Private Sub FinishShip_ArchiveFullyShippedReleases(ByVal loRel As ListObject, ByVal commitTS As Double)
    Dim loArch As ListObject
    Dim colRelID As Long, colQty As Long, colShip As Long
    Dim statusByRel As Object
    Dim r As Long, rid As String, rid2 As String
    Dim fullyLine As Boolean

    Set loArch = FinishShip_EnsureReleaseArchiveTable(loRel)

    Dim colShipTS As Long
    colShipTS = FS_ColIndexSafe(loArch, FS_COL_RA_SHIPTS)
    If colShipTS = 0 Then
        MsgBox "Releases_Archive is missing the 'Shipped Timestamp' column. Run FinishShip_UpgradeSchema once.", vbExclamation
        Exit Sub
    End If

    If loRel.DataBodyRange Is Nothing Then Exit Sub

    colRelID = FS_ColIndex(loRel, FS_COL_R_RELID)
    colQty = FS_ColIndex(loRel, FS_COL_R_QTY)
    colShip = FS_ColIndex(loRel, FS_COL_R_SHIPPEDQTY)

    Set statusByRel = CreateObject("Scripting.Dictionary")

    For r = 1 To loRel.DataBodyRange.rows.Count
        rid = CStr(loRel.DataBodyRange.Cells(r, colRelID).value)
        If rid <> vbNullString Then
            fullyLine = (FS_NzDbl(loRel.DataBodyRange.Cells(r, colShip).value) >= FS_NzDbl(loRel.DataBodyRange.Cells(r, colQty).value) - 0.000001)
            If statusByRel.Exists(rid) Then
                statusByRel(rid) = (CBool(statusByRel(rid)) And fullyLine)
            Else
                statusByRel.Add rid, fullyLine
            End If
        End If
    Next r

    For r = loRel.DataBodyRange.rows.Count To 1 Step -1
        rid2 = CStr(loRel.DataBodyRange.Cells(r, colRelID).value)
        If rid2 <> vbNullString Then
            If statusByRel.Exists(rid2) Then
                If CBool(statusByRel(rid2)) Then
                    FS_CopyListRowValues loRel.ListRows(r), loArch
                    loArch.ListRows(loArch.ListRows.Count).Range.Cells(1, colShipTS).value = commitTS
                    loRel.ListRows(r).Delete
                End If
            End If
        End If
    Next r
End Sub

Private Sub FinishShip_ArchiveWorkOrdersByRowIndex(ByVal loWO As ListObject, ByVal rowsToArchive As Collection)
    Dim loArch As ListObject
    Dim idxs() As Long
    Dim i As Long, rowIdx As Long

    If rowsToArchive Is Nothing Then Exit Sub
    If rowsToArchive.Count = 0 Then Exit Sub

    Set loArch = FinishShip_EnsureWorkOrderArchiveTable(loWO)
    idxs = FS_CollectionToLongArray(rowsToArchive)
    If UBound(idxs) < LBound(idxs) Then Exit Sub

    FS_SortLongArrayDescending idxs

    For i = LBound(idxs) To UBound(idxs)
        rowIdx = idxs(i)
        If rowIdx >= 1 And rowIdx <= loWO.ListRows.Count Then
            FS_CopyListRowValues loWO.ListRows(rowIdx), loArch
            loWO.ListRows(rowIdx).Delete
        End If
    Next i
End Sub
