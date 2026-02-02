Attribute VB_Name = "modEngine"
Option Explicit
'======================================================================================
' modEngine - Single "truth table" engine
'
' TRUTH TABLES (inputs):
'   - tblReleases    (demand)
'   - tblWorkOrders  (WIP supply header)
'   - tblInvMaster   (inventory lines)
'   - tblMilkRun     (staging queue; does NOT create supply, only indicates location/state)
'   - tblWOFlow      (ship/inventory-post audit log; shipped reduces demand)
'   - tblAllocations (commitments/reservations; this engine is the ONLY writer)
'
' OUTPUTS (derived columns):
'   - tblReleases: Shipped Qty, Ship Status, Covered Qty, Short Qty, Status, Covered By, RelToolKey
'   - tblWorkOrders: Qty Shipped, Qty Remaining, Qty Allocated, Qty Available
'   - tblInvMaster: On Hand, Allocated Qty, Available Qty
'   - tblAllocations: RelToolKey
'
' ENTRY POINT:
'   - Engine_Run  (this replaces the old "recalc + allocate + coverage" behavior)
'
' IMPORTANT DESIGN RULES:
'   - Items already shipped (WOFlow Event="Ship") reduce remaining need on Releases.
'   - Milk Run queued rows are NOT a supply source to allocate from.
'     They only (a) remove physical supply from WIP/INV locations, and (b) represent a location of already-allocated parts.
'     Special-case MR rows with blank Release ID are treated as reserved but unallocatable supply (removed from availability).
'======================================================================================

'-------------------------
' Sheet/Table names (must match workbook)
'-------------------------
Private Const SH_RELEASES As String = "Releases"
Private Const TBL_RELEASES As String = "tblReleases"

Private Const SH_WORKORDERS As String = "Work Orders"
Private Const TBL_WORKORDERS As String = "tblWorkOrders"

Private Const SH_ALLOC As String = "Allocations"
Private Const TBL_ALLOC As String = "tblAllocations"

Private Const SH_FLOW As String = "WOFlow"
Private Const TBL_FLOW As String = "tblWOFlow"

Private Const SH_INV As String = "Inventory"
Private Const TBL_INV As String = "tblInvMaster"

Private Const SH_MR As String = "Milk_Run"
Private Const TBL_MR As String = "tblMilkRun"

Private Const SH_REL_ARCH As String = "Releases_Archive"
Private Const TBL_REL_ARCH As String = "tblReleases_Archive"

'-------------------------
' Conventions / constants
'-------------------------
Private Const INV_WO_CODE As String = "INV"

Private Const FLOW_EVENT_SHIP As String = "Ship"
Private Const FLOW_EVENT_INV  As String = "Inventory"

Private Const MR_STATUS_QUEUED As String = "Queued"
Private Const MR_SOURCE_WO     As String = "WO"
Private Const MR_SOURCE_INV    As String = "INV"

Private Const EPS As Double = 0.000001



'======================================================================================
' Public entry point (use this as your ONLY engine macro)
'======================================================================================

Public Sub Engine_Run()
Debug.Print "Engine_Run START", Now

    Dim prevSU As Boolean, prevEvents As Boolean, prevCalc As XlCalculation
    prevSU = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevCalc = Application.Calculation

    On Error GoTo CleanFail
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual
    modGlobals.gIsPosting = True

    Engine_Run_Internal

CleanExit:
    modGlobals.gIsPosting = False
    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = prevSU
    Application.Calculation = prevCalc
    Exit Sub

CleanFail:
    'Never leave Excel in a broken state
     MsgBox "Engine_Run failed: " & Err.Number & " - " & Err.Description, vbCritical
    Debug.Print "Engine_Run failed: " & Err.Number & " - " & Err.Description
    Resume CleanExit
End Sub

'Compatibility alias: if you want to keep your current button wired to "Recalc_CoverageAndSupply",
'delete the old module and keep this.
Public Sub Recalc_CoverageAndSupply()
    Engine_Run
End Sub

'======================================================================================
' Core engine phases
'======================================================================================

Private Sub Engine_Run_Internal()
    Dim loRel As ListObject, loWO As ListObject, loAlloc As ListObject
    Dim loFlow As ListObject, loInv As ListObject, loMR As ListObject, loRelArch As ListObject

    Set loRel = GetTable(SH_RELEASES, TBL_RELEASES, True)
    Set loWO = GetTable(SH_WORKORDERS, TBL_WORKORDERS, True)
    Set loAlloc = GetTable(SH_ALLOC, TBL_ALLOC, True)
    Set loFlow = GetTable(SH_FLOW, TBL_FLOW, False)
    Set loInv = GetTable(SH_INV, TBL_INV, True)
    Set loMR = GetTable(SH_MR, TBL_MR, False)
    Set loRelArch = GetTable(SH_REL_ARCH, TBL_REL_ARCH, True)

    '1) Ensure required columns exist
    EnsureColumns

    '2) Keys (RelToolKey) - keep fresh on Releases + Allocations
    FillRelToolKeyValues loRel
    FillRelToolKeyValues loAlloc

    '3) Compute shipped qty per Release line (WOFlow -> Releases)
    Dim shippedByRelKey As Object, shipTSByRelID As Object
    Set shippedByRelKey = CreateObject("Scripting.Dictionary")
    Set shipTSByRelID = CreateObject("Scripting.Dictionary")
    If Not loFlow Is Nothing Then
        BuildShippedMaps loFlow, shippedByRelKey, shipTSByRelID
    End If
    ApplyReleaseShipped loRel, shippedByRelKey

    '4) Precompute Milk Run queued maps (for WIP/INV physical removal + display)
    Dim mrByRelTotal As Object, mrByRelInv As Object
    Dim mrByWO_Total As Object, mrByWO_Alloc As Object
    Dim mrInvStagedByTool As Object
    Set mrByRelTotal = CreateObject("Scripting.Dictionary")
    Set mrByRelInv = CreateObject("Scripting.Dictionary")
    Set mrByWO_Total = CreateObject("Scripting.Dictionary")
    Set mrByWO_Alloc = CreateObject("Scripting.Dictionary")
    Set mrInvStagedByTool = CreateObject("Scripting.Dictionary")

    If Not loMR Is Nothing Then
        BuildMilkRunMaps loMR, mrByRelTotal, mrByRelInv, mrByWO_Total, mrByWO_Alloc, mrInvStagedByTool
    End If

    '5) Allocation summary maps
    Dim allocByRelKey As Object, allocByWOKey As Object, invAllocByTool As Object
    Set allocByRelKey = CreateObject("Scripting.Dictionary")
    Set allocByWOKey = CreateObject("Scripting.Dictionary")
    Set invAllocByTool = CreateObject("Scripting.Dictionary")
    BuildAllocationMaps loAlloc, allocByRelKey, allocByWOKey, invAllocByTool

    '6) Recalc Work Orders derived columns (Qty Shipped/Remaining/Allocated/Available)
    Dim shipByWOKey As Object, invByWOKey As Object
    Set shipByWOKey = CreateObject("Scripting.Dictionary")
    Set invByWOKey = CreateObject("Scripting.Dictionary")
    If Not loFlow Is Nothing Then
        BuildWOFlowSums loFlow, shipByWOKey, invByWOKey
    End If
    RecalcWorkOrdersSupply loWO, allocByWOKey, shipByWOKey, invByWOKey, mrByWO_Total, mrByWO_Alloc

    '7) Recalc Inventory derived (On Hand / Allocated / Available)
    Dim invAvailByTool As Object
    Set invAvailByTool = CreateObject("Scripting.Dictionary")
    RecalcInvMasterDerived loInv, invAllocByTool, mrInvStagedByTool, invAvailByTool

    '8) Normalize allocations vs remaining need (prevents "stale" allocations from blocking)
    TrimAllocationsAgainstNeed loRel, loAlloc, mrByRelTotal, allocByRelKey

    'Rebuild alloc maps after trim (since table changed)
    allocByRelKey.RemoveAll
    allocByWOKey.RemoveAll
    invAllocByTool.RemoveAll
    BuildAllocationMaps loAlloc, allocByRelKey, allocByWOKey, invAllocByTool

    '9) Allocate shortages (ONE canonical engine)
    AllocateShortages loRel, loWO, loAlloc, invAvailByTool, allocByRelKey, allocByWOKey, mrByWO_Total, mrByWO_Alloc

    '10) Refresh keys + derived again after allocations
    FillRelToolKeyValues loAlloc

    allocByRelKey.RemoveAll
    allocByWOKey.RemoveAll
    invAllocByTool.RemoveAll

BuildAllocationMaps loAlloc, allocByRelKey, allocByWOKey, invAllocByTool
RecalcWorkOrdersSupply loWO, allocByWOKey, shipByWOKey, invByWOKey, mrByWO_Total, mrByWO_Alloc
RecalcInvMasterDerived loInv, invAllocByTool, mrInvStagedByTool, invAvailByTool


    '11) Coverage/status display on Releases
    RecalcReleasesCoverage loRel, loAlloc, shippedByRelKey, mrByRelTotal, mrByRelInv

    '12) Archive fully shipped releases + delete their leftover allocations
    ArchiveFullyShippedReleases loRel, loRelArch, loAlloc, shipTSByRelID

End Sub

'======================================================================================
' Phase helpers
'======================================================================================

Private Sub EnsureColumns()
    Dim loRel As ListObject, loWO As ListObject, loAlloc As ListObject, loInv As ListObject
    Set loRel = GetTable(SH_RELEASES, TBL_RELEASES, True)
    Set loWO = GetTable(SH_WORKORDERS, TBL_WORKORDERS, True)
    Set loAlloc = GetTable(SH_ALLOC, TBL_ALLOC, True)
    Set loInv = GetTable(SH_INV, TBL_INV, True)

    'Releases columns
    EnsureColumn loRel, "RelToolKey"
    EnsureColumn loRel, "Shipped Qty"
    EnsureColumn loRel, "Ship Status"
    EnsureColumn loRel, "Covered Qty"
    EnsureColumn loRel, "Short Qty"
    EnsureColumn loRel, "Status"
    EnsureColumn loRel, "Covered By"

    'Allocations columns
    EnsureColumn loAlloc, "RelToolKey"
    EnsureColumn loAlloc, "Alloc Date" 'helps sort/debug

    'Work Orders columns
    EnsureColumn loWO, "Qty Shipped"
    EnsureColumn loWO, "Qty Remaining"
    EnsureColumn loWO, "Qty Allocated"
    EnsureColumn loWO, "Qty Available"

    'Inventory derived columns
    EnsureColumn loInv, "On Hand"
    EnsureColumn loInv, "Allocated Qty"
    EnsureColumn loInv, "Available Qty"
End Sub

Private Sub FillRelToolKeyValues(ByVal loAny As ListObject)
    Dim cRelID As Long, cTool As Long, cKey As Long
    If loAny Is Nothing Then Exit Sub
    If loAny.DataBodyRange Is Nothing Then Exit Sub
    If Not HasColumn(loAny, "RelToolKey") Then Exit Sub

    cKey = ColIndexSafe(loAny, "RelToolKey")

    'Releases + Allocations both have Release ID + Tool
    cRelID = ColIndexSafe(loAny, "Release ID")
    cTool = ColIndexSafe(loAny, "Tool")

    Dim r As Long, relID As String, toolNo As String
    For r = 1 To loAny.DataBodyRange.rows.Count
        relID = Trim$(CStr(loAny.DataBodyRange.Cells(r, cRelID).value))
        toolNo = Trim$(CStr(loAny.DataBodyRange.Cells(r, cTool).value))
        If relID <> vbNullString And toolNo <> vbNullString Then
            loAny.DataBodyRange.Cells(r, cKey).value = relID & "|" & toolNo
        Else
            loAny.DataBodyRange.Cells(r, cKey).value = vbNullString
        End If
    Next r
End Sub

'-------------------------
' WOFlow -> shipped maps
'-------------------------
Private Sub BuildShippedMaps(ByVal loFlow As ListObject, ByVal shippedByRelKey As Object, ByVal shipTSByRelID As Object)
    Dim cEvt As Long, cRelID As Long, cTool As Long, cQty As Long, cTS As Long
    If loFlow Is Nothing Then Exit Sub
    If loFlow.DataBodyRange Is Nothing Then Exit Sub

    cEvt = ColIndexSafe(loFlow, "Event")
    cRelID = ColIndexSafe(loFlow, "Release ID")
    cTool = ColIndexSafe(loFlow, "Tool")
    cQty = ColIndexSafe(loFlow, "Qty")
    cTS = ColIndexSafe(loFlow, "Timestamp")

    Dim r As Long, evt As String, relID As String, toolNo As String, k As String
    Dim q As Double, tsVal As Variant
    For r = 1 To loFlow.DataBodyRange.rows.Count
        evt = Trim$(CStr(loFlow.DataBodyRange.Cells(r, cEvt).value))
        If evt = FLOW_EVENT_SHIP Then
            relID = Trim$(CStr(loFlow.DataBodyRange.Cells(r, cRelID).value))
            toolNo = Trim$(CStr(loFlow.DataBodyRange.Cells(r, cTool).value))
            If relID <> vbNullString And toolNo <> vbNullString Then
                k = relID & "|" & toolNo
                q = NzDbl(loFlow.DataBodyRange.Cells(r, cQty).value)
                If shippedByRelKey.Exists(k) Then
                    shippedByRelKey(k) = CDbl(shippedByRelKey(k)) + q
                Else
                    shippedByRelKey.Add k, q
                End If

                'Max ship timestamp per Release ID for archiving stamp
                tsVal = loFlow.DataBodyRange.Cells(r, cTS).value
                If Not IsEmpty(tsVal) Then
                    If shipTSByRelID.Exists(relID) Then
                        If NzDate(tsVal) > NzDate(shipTSByRelID(relID)) Then shipTSByRelID(relID) = tsVal
                    Else
                        shipTSByRelID.Add relID, tsVal
                    End If
                End If
            End If
        End If
    Next r
End Sub

Private Sub ApplyReleaseShipped(ByVal loRel As ListObject, ByVal shippedByRelKey As Object)
    If loRel Is Nothing Then Exit Sub
    If loRel.DataBodyRange Is Nothing Then Exit Sub

    Dim cKey As Long, cQty As Long, cSh As Long, cShipStatus As Long
    cKey = ColIndexSafe(loRel, "RelToolKey")
    cQty = ColIndexSafe(loRel, "Release Qty")
    cSh = ColIndexSafe(loRel, "Shipped Qty")
    cShipStatus = ColIndexSafe(loRel, "Ship Status")

    Dim r As Long, k As String
    Dim rq As Double, sh As Double
    For r = 1 To loRel.DataBodyRange.rows.Count
        k = Trim$(CStr(loRel.DataBodyRange.Cells(r, cKey).value))
        rq = NzDbl(loRel.DataBodyRange.Cells(r, cQty).value)
        sh = 0#
        If k <> vbNullString And shippedByRelKey.Exists(k) Then sh = CDbl(shippedByRelKey(k))

        loRel.DataBodyRange.Cells(r, cSh).value = sh

        If rq <= 0# Then
            loRel.DataBodyRange.Cells(r, cShipStatus).value = vbNullString
        ElseIf sh >= rq - EPS Then
            loRel.DataBodyRange.Cells(r, cShipStatus).value = "SHIPPED"
        ElseIf sh > EPS Then
            loRel.DataBodyRange.Cells(r, cShipStatus).value = "PARTIAL"
        Else
            loRel.DataBodyRange.Cells(r, cShipStatus).value = vbNullString
        End If
    Next r
End Sub

'-------------------------
' Milk Run maps
'-------------------------
Private Sub BuildMilkRunMaps(ByVal loMR As ListObject, _
                            ByVal mrByRelTotal As Object, ByVal mrByRelInv As Object, _
                            ByVal mrByWO_Total As Object, ByVal mrByWO_Alloc As Object, _
                            ByVal mrInvStagedByTool As Object)
    If loMR Is Nothing Then Exit Sub
    If loMR.DataBodyRange Is Nothing Then Exit Sub

    Dim cStatus As Long, cSrc As Long, cRelID As Long, cTool As Long, cWO As Long, cQty As Long
    cStatus = ColIndexSafe(loMR, "Status")
    cSrc = ColIndexSafe(loMR, "Source")
    cRelID = ColIndexSafe(loMR, "Release ID")
    cTool = ColIndexSafe(loMR, "Tool")
    'MilkRun table header is "WO" in workbook
    cWO = ColIndexAny(loMR, "WO", "WO")
    cQty = ColIndexSafe(loMR, "Qty")

    Dim r As Long, status As String, src As String, relID As String, toolNo As String, woNum As String
    Dim q As Double, relKey As String, woKey As String
    For r = 1 To loMR.DataBodyRange.rows.Count
        status = Trim$(CStr(loMR.DataBodyRange.Cells(r, cStatus).value))
        If status = MR_STATUS_QUEUED Then
            src = Trim$(CStr(loMR.DataBodyRange.Cells(r, cSrc).value))
            relID = Trim$(CStr(loMR.DataBodyRange.Cells(r, cRelID).value))
            toolNo = Trim$(CStr(loMR.DataBodyRange.Cells(r, cTool).value))
            woNum = Trim$(CStr(loMR.DataBodyRange.Cells(r, cWO).value))
            q = NzDbl(loMR.DataBodyRange.Cells(r, cQty).value)
            If q <= 0# Then GoTo NextMR

            'By release line (for display + min allocation clamp)
            If relID <> vbNullString And toolNo <> vbNullString Then
                relKey = relID & "|" & toolNo
                AddToDict mrByRelTotal, relKey, q
                If src = MR_SOURCE_INV Then AddToDict mrByRelInv, relKey, q
            End If

            'By WO (for physical removal and WIP availability)
            If woNum <> vbNullString And toolNo <> vbNullString Then
                woKey = woNum & "|" & toolNo
                AddToDict mrByWO_Total, woKey, q
                'Allocated MR rows are those tied to a Release ID
                If relID <> vbNullString Then AddToDict mrByWO_Alloc, woKey, q
            End If

            'Inventory staged by tool (for inv derived)
            If src = MR_SOURCE_INV And toolNo <> vbNullString Then
                AddToDict mrInvStagedByTool, toolNo, q
            End If
        End If
NextMR:
    Next r
End Sub

'-------------------------
' Allocation maps
'-------------------------
Private Sub BuildAllocationMaps(ByVal loAlloc As ListObject, ByVal allocByRelKey As Object, ByVal allocByWOKey As Object, ByVal invAllocByTool As Object)
    If loAlloc Is Nothing Then Exit Sub
    If loAlloc.DataBodyRange Is Nothing Then Exit Sub

    Dim cRelID As Long, cWO As Long, cTool As Long, cQty As Long, cKey As Long
    cRelID = ColIndexSafe(loAlloc, "Release ID")
    cWO = ColIndexSafe(loAlloc, "WO")
    cTool = ColIndexSafe(loAlloc, "Tool")
    cQty = ColIndexSafe(loAlloc, "Alloc Qty")
    cKey = ColIndexSafe(loAlloc, "RelToolKey")

    Dim r As Long, relID As String, woNum As String, toolNo As String, relKey As String, woKey As String
    Dim q As Double

    For r = 1 To loAlloc.DataBodyRange.rows.Count
        q = NzDbl(loAlloc.DataBodyRange.Cells(r, cQty).value)
        If q <= 0# Then GoTo NextA

        relKey = Trim$(CStr(loAlloc.DataBodyRange.Cells(r, cKey).value))
        If relKey = vbNullString Then
            relID = Trim$(CStr(loAlloc.DataBodyRange.Cells(r, cRelID).value))
            toolNo = Trim$(CStr(loAlloc.DataBodyRange.Cells(r, cTool).value))
            If relID <> vbNullString And toolNo <> vbNullString Then relKey = relID & "|" & toolNo
        End If

        woNum = Trim$(CStr(loAlloc.DataBodyRange.Cells(r, cWO).value))
        toolNo = Trim$(CStr(loAlloc.DataBodyRange.Cells(r, cTool).value))
        If woNum <> vbNullString And toolNo <> vbNullString Then woKey = woNum & "|" & toolNo Else woKey = vbNullString

        If relKey <> vbNullString Then AddToDict allocByRelKey, relKey, q
        If woKey <> vbNullString Then AddToDict allocByWOKey, woKey, q
        If woNum = INV_WO_CODE And toolNo <> vbNullString Then AddToDict invAllocByTool, toolNo, q

NextA:
    Next r
End Sub

'-------------------------
' WOFlow sums by WO (ship + inv)
'-------------------------
Private Sub BuildWOFlowSums(ByVal loFlow As ListObject, ByVal shipByWOKey As Object, ByVal invByWOKey As Object)
    If loFlow Is Nothing Then Exit Sub
    If loFlow.DataBodyRange Is Nothing Then Exit Sub

    Dim cWO As Long, cTool As Long, cEvt As Long, cQty As Long
    cWO = ColIndexAny(loFlow, "WO", "WO")
    cTool = ColIndexSafe(loFlow, "Tool")
    cEvt = ColIndexSafe(loFlow, "Event")
    cQty = ColIndexSafe(loFlow, "Qty")

    Dim r As Long, woNum As String, toolNo As String, evt As String, k As String
    Dim q As Double
    For r = 1 To loFlow.DataBodyRange.rows.Count
        woNum = Trim$(CStr(loFlow.DataBodyRange.Cells(r, cWO).value))
        toolNo = Trim$(CStr(loFlow.DataBodyRange.Cells(r, cTool).value))
        If woNum = vbNullString Or toolNo = vbNullString Then GoTo NextF

        evt = Trim$(CStr(loFlow.DataBodyRange.Cells(r, cEvt).value))
        q = NzDbl(loFlow.DataBodyRange.Cells(r, cQty).value)
        If q = 0# Then GoTo NextF

        k = woNum & "|" & toolNo
        If evt = FLOW_EVENT_SHIP Then
            AddToDict shipByWOKey, k, q
        ElseIf evt = FLOW_EVENT_INV Then
            AddToDict invByWOKey, k, q
        End If
NextF:
    Next r
End Sub

'-------------------------
' Work Orders derived supply (correctly nets MR-queued allocated qty out of "alloc remaining on bench")
'-------------------------
Private Sub RecalcWorkOrdersSupply(ByVal loWO As ListObject, ByVal allocByWOKey As Object, _
                                  ByVal shipByWOKey As Object, ByVal invByWOKey As Object, _
                                  ByVal mrByWO_Total As Object, ByVal mrByWO_Alloc As Object)
    If loWO Is Nothing Then Exit Sub
    If loWO.DataBodyRange Is Nothing Then Exit Sub

    Dim cWO As Long, cTool As Long, cWOQty As Long
    Dim cShipped As Long, cRemain As Long, cAlloc As Long, cAvail As Long

    cWO = ColIndexSafe(loWO, "WO")
    cTool = ColIndexSafe(loWO, "Tool")
    cWOQty = ColIndexSafe(loWO, "WO Qty")
    cShipped = ColIndexSafe(loWO, "Qty Shipped")
    cRemain = ColIndexSafe(loWO, "Qty Remaining")
    cAlloc = ColIndexSafe(loWO, "Qty Allocated")
    cAvail = ColIndexSafe(loWO, "Qty Available")

    Dim r As Long, woNum As String, toolNo As String, k As String
    Dim woQty As Double, qShip As Double, qInv As Double, qMR As Double, qMRAlloc As Double
    Dim qAllocTotal As Double, qAllocBench As Double, qRemain As Double, qAvail As Double

    For r = 1 To loWO.DataBodyRange.rows.Count
        woNum = Trim$(CStr(loWO.DataBodyRange.Cells(r, cWO).value))
        toolNo = Trim$(CStr(loWO.DataBodyRange.Cells(r, cTool).value))
        woQty = NzDbl(loWO.DataBodyRange.Cells(r, cWOQty).value)

        If woNum = vbNullString Or toolNo = vbNullString Or woQty <= 0# Then
            loWO.DataBodyRange.Cells(r, cShipped).value = vbNullString
            loWO.DataBodyRange.Cells(r, cRemain).value = vbNullString
            loWO.DataBodyRange.Cells(r, cAlloc).value = vbNullString
            loWO.DataBodyRange.Cells(r, cAvail).value = vbNullString
            GoTo NextWO
        End If

        k = woNum & "|" & toolNo

        qShip = 0#: If shipByWOKey.Exists(k) Then qShip = CDbl(shipByWOKey(k))
        qInv = 0#: If invByWOKey.Exists(k) Then qInv = CDbl(invByWOKey(k))
        qMR = 0#: If mrByWO_Total.Exists(k) Then qMR = CDbl(mrByWO_Total(k))
        qMRAlloc = 0#: If mrByWO_Alloc.Exists(k) Then qMRAlloc = CDbl(mrByWO_Alloc(k))

        qAllocTotal = 0#: If allocByWOKey.Exists(k) Then qAllocTotal = CDbl(allocByWOKey(k))

        'Physical remaining on WIP bench: WO qty - (posted to inventory + queued to MR + shipped)
        qRemain = woQty - (qInv + qMR + qShip)
        If qRemain < 0# Then qRemain = 0#

        'Allocations that are still sitting on the WIP bench
        'Allocated MR rows are no longer on the bench; net them out.
        qAllocBench = qAllocTotal - qMRAlloc
        If qAllocBench < 0# Then qAllocBench = 0#

        qAvail = qRemain - qAllocBench
        If qAvail < 0# Then qAvail = 0#

        loWO.DataBodyRange.Cells(r, cShipped).value = qShip
        loWO.DataBodyRange.Cells(r, cRemain).value = qRemain
        loWO.DataBodyRange.Cells(r, cAlloc).value = qAllocTotal
        loWO.DataBodyRange.Cells(r, cAvail).value = qAvail

NextWO:
    Next r
End Sub

'-------------------------
' Inventory derived (tool totals repeated each row) + invAvailByTool output
'-------------------------
Private Sub RecalcInvMasterDerived(ByVal loInv As ListObject, ByVal invAllocByTool As Object, ByVal mrInvStagedByTool As Object, ByVal invAvailByTool As Object)
    If loInv Is Nothing Then Exit Sub
    If loInv.DataBodyRange Is Nothing Then Exit Sub

    Dim cTool As Long, cQty As Long, cOnHand As Long, cAlloc As Long, cAvail As Long
    cTool = ColIndexSafe(loInv, "Tool")
    cQty = ColIndexSafe(loInv, "Qty")
    cOnHand = ColIndexSafe(loInv, "On Hand")
    cAlloc = ColIndexSafe(loInv, "Allocated Qty")
    cAvail = ColIndexSafe(loInv, "Available Qty")

    Dim onHandByTool As Object
    Set onHandByTool = CreateObject("Scripting.Dictionary")

    Dim r As Long, toolNo As String, q As Double
    For r = 1 To loInv.DataBodyRange.rows.Count
        toolNo = Trim$(CStr(loInv.DataBodyRange.Cells(r, cTool).value))
        If toolNo <> vbNullString Then
            q = NzDbl(loInv.DataBodyRange.Cells(r, cQty).value)
            AddToDict onHandByTool, toolNo, q
        End If
    Next r

    Dim toolKey As Variant, oh As Double, req As Double, staged As Double, allocInInv As Double, avail As Double

    invAvailByTool.RemoveAll

    For Each toolKey In onHandByTool.keys
        oh = CDbl(onHandByTool(toolKey))
        req = 0#: If invAllocByTool.Exists(toolKey) Then req = CDbl(invAllocByTool(toolKey))
        staged = 0#: If mrInvStagedByTool.Exists(toolKey) Then staged = CDbl(mrInvStagedByTool(toolKey))

        'Allocated qty "remaining in inventory" = required INV allocations - staged INV->MR
        allocInInv = req - staged
        If allocInInv < 0# Then allocInInv = 0#
        If allocInInv > oh Then allocInInv = oh

        avail = oh - allocInInv
        If avail < 0# Then avail = 0#

        invAvailByTool.Add CStr(toolKey), avail
    Next toolKey

    'Fill derived columns (repeat tool totals on each row for that tool)
    For r = 1 To loInv.DataBodyRange.rows.Count
        toolNo = Trim$(CStr(loInv.DataBodyRange.Cells(r, cTool).value))
        If toolNo <> vbNullString And onHandByTool.Exists(toolNo) Then
            oh = CDbl(onHandByTool(toolNo))
            req = 0#: If invAllocByTool.Exists(toolNo) Then req = CDbl(invAllocByTool(toolNo))
            staged = 0#: If mrInvStagedByTool.Exists(toolNo) Then staged = CDbl(mrInvStagedByTool(toolNo))

            allocInInv = req - staged
            If allocInInv < 0# Then allocInInv = 0#
            If allocInInv > oh Then allocInInv = oh

            avail = oh - allocInInv
            If avail < 0# Then avail = 0#

            loInv.DataBodyRange.Cells(r, cOnHand).value = oh
            loInv.DataBodyRange.Cells(r, cAlloc).value = allocInInv
            loInv.DataBodyRange.Cells(r, cAvail).value = avail
        End If
    Next r
End Sub

'-------------------------
' Allocation trimming (prevents stale allocations from exceeding remaining need)
'   - Max allowed allocations per release line = max(ReleaseQty - ShippedQty, MRQueuedQty)
'-------------------------
Private Sub TrimAllocationsAgainstNeed(ByVal loRel As ListObject, ByVal loAlloc As ListObject, ByVal mrByRelTotal As Object, ByVal allocByRelKey As Object)
    If loRel Is Nothing Or loAlloc Is Nothing Then Exit Sub
    If loRel.DataBodyRange Is Nothing Then Exit Sub
    If loAlloc.DataBodyRange Is Nothing Then Exit Sub

    Dim needByRelKey As Object
    Set needByRelKey = CreateObject("Scripting.Dictionary")

    Dim cRKey As Long, cRQty As Long, cSh As Long
    cRKey = ColIndexSafe(loRel, "RelToolKey")
    cRQty = ColIndexSafe(loRel, "Release Qty")
    cSh = ColIndexSafe(loRel, "Shipped Qty")

    Dim r As Long, k As Variant, rq As Double, sh As Double, need As Double, mrQ As Double
    For r = 1 To loRel.DataBodyRange.rows.Count
        k = Trim$(CStr(loRel.DataBodyRange.Cells(r, cRKey).value))
        If k <> vbNullString Then
            rq = NzDbl(loRel.DataBodyRange.Cells(r, cRQty).value)
            sh = NzDbl(loRel.DataBodyRange.Cells(r, cSh).value)
            need = rq - sh
            If need < 0# Then need = 0#
            mrQ = 0#: If mrByRelTotal.Exists(k) Then mrQ = CDbl(mrByRelTotal(k))
            If mrQ > need Then need = mrQ 'never trim below queued MR
            needByRelKey(k) = need
        End If
    Next r

    Dim cAKey As Long, cAQ As Long
    cAKey = ColIndexSafe(loAlloc, "RelToolKey")
    cAQ = ColIndexSafe(loAlloc, "Alloc Qty")

    'If allocation total > allowed, reduce from bottom-up (latest allocations first)
    Dim i As Long, excess As Double, curTotal As Double, allowed As Double, take As Double
    For Each k In allocByRelKey.keys
        curTotal = CDbl(allocByRelKey(k))
        If needByRelKey.Exists(k) Then
            allowed = CDbl(needByRelKey(k))
        Else
            allowed = 0#
        End If

        excess = curTotal - allowed
        If excess > EPS Then
            For i = loAlloc.DataBodyRange.rows.Count To 1 Step -1
                If excess <= EPS Then Exit For
                If Trim$(CStr(loAlloc.DataBodyRange.Cells(i, cAKey).value)) = CStr(k) Then
                    take = NzDbl(loAlloc.DataBodyRange.Cells(i, cAQ).value)
                    If take > 0# Then
                        If take > excess Then
                            loAlloc.DataBodyRange.Cells(i, cAQ).value = take - excess
                            excess = 0#
                        Else
                            loAlloc.DataBodyRange.Cells(i, cAQ).value = 0#
                            excess = excess - take
                        End If
                    End If
                End If
            Next i
        End If
    Next k

    'Delete zero rows (bottom-up)
    For i = loAlloc.DataBodyRange.rows.Count To 1 Step -1
        If NzDbl(loAlloc.DataBodyRange.Cells(i, cAQ).value) <= EPS Then
            loAlloc.ListRows(i).Delete
        End If
    Next i
End Sub

'-------------------------
' Allocate shortages (WIP first, then Inventory)
'-------------------------
Private Sub AllocateShortages(ByVal loRel As ListObject, ByVal loWO As ListObject, ByVal loAlloc As ListObject, _
                              ByVal invAvailByTool As Object, _
                              ByVal allocByRelKey As Object, ByVal allocByWOKey As Object, _
                              ByVal mrByWO_Total As Object, ByVal mrByWO_Alloc As Object)

    If loRel Is Nothing Or loWO Is Nothing Or loAlloc Is Nothing Then Exit Sub
    If loRel.DataBodyRange Is Nothing Then Exit Sub
    If loWO.DataBodyRange Is Nothing Then Exit Sub

    'Build in-memory available WIP supply by WO|Tool using current Work Orders table values
    Dim woAvailByKey As Object
    Set woAvailByKey = CreateObject("Scripting.Dictionary")

    Dim cWONum As Long, cWOTool As Long, cWOAvail As Long
    cWONum = ColIndexSafe(loWO, "WO")
    cWOTool = ColIndexSafe(loWO, "Tool")
    cWOAvail = ColIndexSafe(loWO, "Qty Available")

    Dim r As Long, woNum As String, toolNo As String, kWO As String, av As Double
    For r = 1 To loWO.DataBodyRange.rows.Count
        woNum = Trim$(CStr(loWO.DataBodyRange.Cells(r, cWONum).value))
        toolNo = Trim$(CStr(loWO.DataBodyRange.Cells(r, cWOTool).value))
        If woNum <> vbNullString And toolNo <> vbNullString Then
            kWO = woNum & "|" & toolNo
            av = NzDbl(loWO.DataBodyRange.Cells(r, cWOAvail).value)
            If av > EPS Then woAvailByKey(kWO) = av
        End If
    Next r

    'Build WO candidates per Tool (table order = priority)
    Dim wosByTool As Object
    Set wosByTool = CreateObject("Scripting.Dictionary")

    Dim rr As Long
    For rr = 1 To loWO.DataBodyRange.rows.Count
        woNum = Trim$(CStr(loWO.DataBodyRange.Cells(rr, cWONum).value))
        toolNo = Trim$(CStr(loWO.DataBodyRange.Cells(rr, cWOTool).value))
        If woNum <> vbNullString And toolNo <> vbNullString Then
            kWO = woNum & "|" & toolNo
            If woAvailByKey.Exists(kWO) Then
                If Not wosByTool.Exists(toolNo) Then Set wosByTool(toolNo) = New Collection
                wosByTool(toolNo).Add kWO
            End If
        End If
    Next rr

    'Release columns
    Dim cRelID As Long, cTool As Long, cRQty As Long, cShipped As Long, cKey As Long
    cRelID = ColIndexSafe(loRel, "Release ID")
    cTool = ColIndexSafe(loRel, "Tool")
    cRQty = ColIndexSafe(loRel, "Release Qty")
    cShipped = ColIndexSafe(loRel, "Shipped Qty")
    cKey = ColIndexSafe(loRel, "RelToolKey")

    Dim relID As String, relKey As String, rq As Double, sh As Double, remainingNeed As Double
    Dim alreadyAlloc As Double, openNeed As Double

    For r = 1 To loRel.DataBodyRange.rows.Count
        relID = Trim$(CStr(loRel.DataBodyRange.Cells(r, cRelID).value))
        toolNo = Trim$(CStr(loRel.DataBodyRange.Cells(r, cTool).value))
        If relID = vbNullString Or toolNo = vbNullString Then GoTo NextRel

        relKey = Trim$(CStr(loRel.DataBodyRange.Cells(r, cKey).value))
        If relKey = vbNullString Then relKey = relID & "|" & toolNo

        rq = NzDbl(loRel.DataBodyRange.Cells(r, cRQty).value)
        sh = NzDbl(loRel.DataBodyRange.Cells(r, cShipped).value)

        remainingNeed = rq - sh
        If remainingNeed < 0# Then remainingNeed = 0#

        alreadyAlloc = 0#: If allocByRelKey.Exists(relKey) Then alreadyAlloc = CDbl(allocByRelKey(relKey))

        openNeed = remainingNeed - alreadyAlloc
        If openNeed <= EPS Then GoTo NextRel

        'A) Allocate from WIP work orders for this tool
        If wosByTool.Exists(toolNo) Then
            Dim coll As Collection
            Set coll = wosByTool(toolNo)

            Dim idx As Long
            For idx = 1 To coll.Count
                If openNeed <= EPS Then Exit For

                kWO = CStr(coll(idx))
                If woAvailByKey.Exists(kWO) Then
                    av = CDbl(woAvailByKey(kWO))
                    If av > EPS Then
                        Dim takeQty As Double
                        takeQty = av
                        If takeQty > openNeed Then takeQty = openNeed

                        woNum = Left$(kWO, InStr(1, kWO, "|") - 1)

                        AppendAllocation loAlloc, relID, woNum, toolNo, takeQty, vbNullString

                        'Update in-memory maps
                        woAvailByKey(kWO) = av - takeQty
                        If CDbl(woAvailByKey(kWO)) <= EPS Then woAvailByKey.Remove kWO

                        AddToDict allocByRelKey, relKey, takeQty
                        AddToDict allocByWOKey, kWO, takeQty

                        openNeed = openNeed - takeQty
                    End If
                End If
            Next idx
        End If

        'B) Allocate remaining from Inventory
        If openNeed > EPS Then
            Dim invAv As Double
            invAv = 0#
            If invAvailByTool.Exists(toolNo) Then invAv = CDbl(invAvailByTool(toolNo))

            If invAv > EPS Then
                Dim takeInv As Double
                takeInv = invAv
                If takeInv > openNeed Then takeInv = openNeed

                AppendAllocation loAlloc, relID, INV_WO_CODE, toolNo, takeInv, "INV"

                invAvailByTool(toolNo) = invAv - takeInv
                If CDbl(invAvailByTool(toolNo)) < 0# Then invAvailByTool(toolNo) = 0#

                AddToDict allocByRelKey, relKey, takeInv
                AddToDict allocByWOKey, INV_WO_CODE & "|" & toolNo, takeInv

                openNeed = openNeed - takeInv
            End If
        End If

NextRel:
    Next r

    'Delete any zero allocations (defensive)
    CleanupZeroAllocations loAlloc

End Sub

Private Sub AppendAllocation(ByVal loAlloc As ListObject, ByVal relID As String, ByVal woNum As String, ByVal toolNo As String, ByVal qty As Double, ByVal notes As String)
    If qty <= EPS Then Exit Sub
    Dim lr As ListRow
    Set lr = loAlloc.ListRows.Add

    PutValue lr, "Release ID", relID
    PutValue lr, "WO", woNum
    PutValue lr, "Tool", toolNo
    PutValue lr, "Alloc Qty", qty
    PutValue lr, "Alloc Date", VBA.Now
    If HasColumn(loAlloc, "Notes") Then PutValue lr, "Notes", notes

    'RelToolKey maintained by FillRelToolKeyValues
End Sub

'-------------------------
' Releases coverage/status (keeps your existing UI columns meaningful)
'-------------------------
Private Sub RecalcReleasesCoverage(ByVal loRel As ListObject, ByVal loAlloc As ListObject, _
                                  ByVal shippedByRelKey As Object, _
                                  ByVal mrByRelTotal As Object, ByVal mrByRelInv As Object)

    If loRel Is Nothing Then Exit Sub
    If loRel.DataBodyRange Is Nothing Then Exit Sub

    Dim cRelID As Long, cTool As Long, cKey As Long
    Dim cRQty As Long, cCov As Long, cShort As Long, cStatus As Long, cCoveredBy As Long
    Dim cShipStatus As Long, cShippedQty As Long

    cRelID = ColIndexSafe(loRel, "Release ID")
    cTool = ColIndexSafe(loRel, "Tool")
    cKey = ColIndexSafe(loRel, "RelToolKey")
    cRQty = ColIndexSafe(loRel, "Release Qty")

    cCov = ColIndexSafe(loRel, "Covered Qty")
    cShort = ColIndexSafe(loRel, "Short Qty")
    cStatus = ColIndexSafe(loRel, "Status")
    cCoveredBy = ColIndexSafe(loRel, "Covered By")

    cShipStatus = ColIndexSafe(loRel, "Ship Status")
    cShippedQty = ColIndexSafe(loRel, "Shipped Qty")

    'Pre-sum allocations by rel key and by WO=INV (for breakdown)
    Dim allocByRel As Object, invAllocByRel As Object
    Set allocByRel = CreateObject("Scripting.Dictionary")
    Set invAllocByRel = CreateObject("Scripting.Dictionary")

    If Not loAlloc Is Nothing Then
        If Not loAlloc.DataBodyRange Is Nothing Then
            Dim cAKey As Long, cAQ As Long, cAWO As Long
            cAKey = ColIndexSafe(loAlloc, "RelToolKey")
            cAQ = ColIndexSafe(loAlloc, "Alloc Qty")
            cAWO = ColIndexSafe(loAlloc, "WO")

            Dim ar As Long, k As String, q As Double, woNum As String
            For ar = 1 To loAlloc.DataBodyRange.rows.Count
                k = Trim$(CStr(loAlloc.DataBodyRange.Cells(ar, cAKey).value))
                q = NzDbl(loAlloc.DataBodyRange.Cells(ar, cAQ).value)
                If k <> vbNullString And q > EPS Then
                    AddToDict allocByRel, k, q
                    woNum = Trim$(CStr(loAlloc.DataBodyRange.Cells(ar, cAWO).value))
                    If woNum = INV_WO_CODE Then AddToDict invAllocByRel, k, q
                End If
            Next ar
        End If
    End If

    Dim r As Long, relID As String, toolNo As String, relKey As String
    Dim rq As Double, shippedQty As Double
    Dim cov As Double, invCov As Double
    Dim mrQ As Double, mrInvQ As Double
    Dim invInInv As Double, wipOnBench As Double, shortNeed As Double, remainingNeed As Double
    Dim sBreak As String

    For r = 1 To loRel.DataBodyRange.rows.Count
        relID = Trim$(CStr(loRel.DataBodyRange.Cells(r, cRelID).value))
        toolNo = Trim$(CStr(loRel.DataBodyRange.Cells(r, cTool).value))
        relKey = Trim$(CStr(loRel.DataBodyRange.Cells(r, cKey).value))
        rq = NzDbl(loRel.DataBodyRange.Cells(r, cRQty).value)

        If relID = vbNullString Or toolNo = vbNullString Or rq <= 0# Or relKey = vbNullString Then
            loRel.DataBodyRange.Cells(r, cCov).value = vbNullString
            loRel.DataBodyRange.Cells(r, cShort).value = vbNullString
            loRel.DataBodyRange.Cells(r, cStatus).value = vbNullString
            loRel.DataBodyRange.Cells(r, cCoveredBy).value = vbNullString
            GoTo NextRow
        End If

        shippedQty = NzDbl(loRel.DataBodyRange.Cells(r, cShippedQty).value)
        remainingNeed = rq - shippedQty
        If remainingNeed < 0# Then remainingNeed = 0#

        cov = 0#: If allocByRel.Exists(relKey) Then cov = CDbl(allocByRel(relKey))
        invCov = 0#: If invAllocByRel.Exists(relKey) Then invCov = CDbl(invAllocByRel(relKey))

        mrQ = 0#: If mrByRelTotal.Exists(relKey) Then mrQ = CDbl(mrByRelTotal(relKey))
        mrInvQ = 0#: If mrByRelInv.Exists(relKey) Then mrInvQ = CDbl(mrByRelInv(relKey))

        'Breakdown:
        ' - INV still in inventory = INV allocations not staged to MR
        invInInv = invCov - mrInvQ
        If invInInv < 0# Then invInInv = 0#

        ' - WIP still on bench = total allocations minus INV minus MR(WO portion)
        Dim mrWipQ As Double
        mrWipQ = mrQ - mrInvQ
        If mrWipQ < 0# Then mrWipQ = 0#

        wipOnBench = (cov - invCov) - mrWipQ
        If wipOnBench < 0# Then wipOnBench = 0#

        shortNeed = remainingNeed - cov
        If shortNeed < 0# Then shortNeed = 0#

        'Numeric covered/short are against remaining need (after shipped reduction)
        loRel.DataBodyRange.Cells(r, cCov).value = cov
        loRel.DataBodyRange.Cells(r, cShort).value = shortNeed

        sBreak = vbNullString
        If invInInv > EPS Then sBreak = sBreak & "INV " & QtyText(invInInv)
        If wipOnBench > EPS Then sBreak = sBreak & IIf(Len(sBreak) > 0, " | ", "") & "WIP " & QtyText(wipOnBench)
        If mrQ > EPS Then sBreak = sBreak & IIf(Len(sBreak) > 0, " | ", "") & "MR " & QtyText(mrQ)
        If shippedQty > EPS Then sBreak = sBreak & IIf(Len(sBreak) > 0, " | ", "") & "SH " & QtyText(shippedQty)
        If shortNeed > EPS Then sBreak = sBreak & IIf(Len(sBreak) > 0, " | ", "") & "SHORT " & QtyText(shortNeed)
        loRel.DataBodyRange.Cells(r, cCoveredBy).value = sBreak

        'Status text
        If UCase$(Trim$(CStr(loRel.DataBodyRange.Cells(r, cShipStatus).value))) = "SHIPPED" Then
            loRel.DataBodyRange.Cells(r, cStatus).value = "Shipped"
        ElseIf mrQ >= remainingNeed - EPS And shippedQty <= EPS And remainingNeed > 0# Then
            loRel.DataBodyRange.Cells(r, cStatus).value = "Milk Run"
            loRel.DataBodyRange.Cells(r, cShipStatus).value = "Milk Run"
        ElseIf shortNeed <= EPS And remainingNeed > 0# Then
            loRel.DataBodyRange.Cells(r, cStatus).value = "Covered"
        ElseIf cov <= EPS And shippedQty <= EPS And mrQ <= EPS Then
            loRel.DataBodyRange.Cells(r, cStatus).value = "Uncovered"
        Else
            loRel.DataBodyRange.Cells(r, cStatus).value = "Partial"
        End If

NextRow:
    Next r
End Sub

'-------------------------
' Archive fully shipped releases (moves lines to tblReleases_Archive)
'   - A Release ID is fully shipped only if ALL its lines have Ship Status = "SHIPPED"
'-------------------------
Private Sub ArchiveFullyShippedReleases(ByVal loRel As ListObject, ByVal loArch As ListObject, ByVal loAlloc As ListObject, ByVal shipTSByRelID As Object)
    If loRel Is Nothing Or loArch Is Nothing Then Exit Sub
    If loRel.DataBodyRange Is Nothing Then Exit Sub

    Dim cRelID As Long, cShipStatus As Long, cRQty As Long, cShipped As Long
    cRelID = ColIndexSafe(loRel, "Release ID")
    cShipStatus = ColIndexSafe(loRel, "Ship Status")
    cRQty = ColIndexSafe(loRel, "Release Qty")
    cShipped = ColIndexSafe(loRel, "Shipped Qty")

    Dim totalLines As Object, shippedLines As Object
    Set totalLines = CreateObject("Scripting.Dictionary")
    Set shippedLines = CreateObject("Scripting.Dictionary")

    Dim r As Long, relID As String, isShipped As Boolean, rq As Double, sh As Double
    For r = 1 To loRel.DataBodyRange.rows.Count
        relID = Trim$(CStr(loRel.DataBodyRange.Cells(r, cRelID).value))
        If relID <> vbNullString Then
            If totalLines.Exists(relID) Then
                totalLines(relID) = CLng(totalLines(relID)) + 1
            Else
                totalLines.Add relID, 1
            End If

            rq = NzDbl(loRel.DataBodyRange.Cells(r, cRQty).value)
            sh = NzDbl(loRel.DataBodyRange.Cells(r, cShipped).value)
            isShipped = (rq > 0# And sh >= rq - EPS) Or (UCase$(Trim$(CStr(loRel.DataBodyRange.Cells(r, cShipStatus).value))) = "SHIPPED")

            If isShipped Then
                If shippedLines.Exists(relID) Then
                    shippedLines(relID) = CLng(shippedLines(relID)) + 1
                Else
                    shippedLines.Add relID, 1
                End If
            End If
        End If
    Next r

    'Find fully shipped Release IDs
    Dim fully As Object
    Set fully = CreateObject("Scripting.Dictionary")

    Dim k As Variant
    For Each k In totalLines.keys
        If shippedLines.Exists(k) Then
            If CLng(shippedLines(k)) = CLng(totalLines(k)) Then
                fully.Add CStr(k), True
            End If
        End If
    Next k

    If fully.Count = 0 Then Exit Sub

    'Archive lines (copy row values by header name)
    Dim shipStampCol As Long
    shipStampCol = 0
    If HasColumn(loArch, "Shipped Timestamp") Then shipStampCol = ColIndexSafe(loArch, "Shipped Timestamp")

    'Delete rows bottom-up while archiving
    For r = loRel.DataBodyRange.rows.Count To 1 Step -1
        relID = Trim$(CStr(loRel.DataBodyRange.Cells(r, cRelID).value))
        If relID <> vbNullString Then
            If fully.Exists(relID) Then
                Dim newRow As ListRow
                Set newRow = loArch.ListRows.Add
                CopyRowByHeaders loRel, r, loArch, newRow.Index

                If shipStampCol > 0 Then
                    If shipTSByRelID.Exists(relID) Then
                        loArch.DataBodyRange.Cells(newRow.Index, shipStampCol).value = shipTSByRelID(relID)
                    Else
                        loArch.DataBodyRange.Cells(newRow.Index, shipStampCol).value = VBA.Now
                    End If
                End If

                loRel.ListRows(r).Delete
            End If
        End If
    Next r

    'Remove leftover allocations for archived releases (defensive)
    If loAlloc Is Nothing Then Exit Sub
    If loAlloc.DataBodyRange Is Nothing Then Exit Sub

    Dim cArel As Long
    cArel = ColIndexSafe(loAlloc, "Release ID")

    For r = loAlloc.DataBodyRange.rows.Count To 1 Step -1
        relID = Trim$(CStr(loAlloc.DataBodyRange.Cells(r, cArel).value))
        If relID <> vbNullString Then
            If fully.Exists(relID) Then
                loAlloc.ListRows(r).Delete
            End If
        End If
    Next r
End Sub

'======================================================================================
' Small utilities (self-contained, avoids relying on polluted helper modules)
'======================================================================================

Private Function GetTable(ByVal sheetName As String, ByVal tableName As String, Optional ByVal required As Boolean = True) As ListObject
    Dim ws As Worksheet
    Dim lo As ListObject

    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(sheetName)
    On Error GoTo 0
    If ws Is Nothing Then
        If required Then Err.Raise vbObjectError + 2001, "GetTable", "Missing sheet: " & sheetName
        Set GetTable = Nothing
        Exit Function
    End If

    On Error Resume Next
    Set lo = ws.ListObjects(tableName)
    On Error GoTo 0
    If lo Is Nothing Then
        If required Then Err.Raise vbObjectError + 2002, "GetTable", "Missing table on [" & sheetName & "]: " & tableName
        Set GetTable = Nothing
        Exit Function
    End If

    Set GetTable = lo
End Function

Private Sub EnsureColumn(ByVal lo As ListObject, ByVal colName As String)
    If lo Is Nothing Then Exit Sub
    If Not HasColumn(lo, colName) Then
        lo.ListColumns.Add.name = colName
    End If
End Sub

Private Function HasColumn(ByVal lo As ListObject, ByVal colName As String) As Boolean
    Dim lc As ListColumn
    On Error Resume Next
    Set lc = lo.ListColumns(colName)
    HasColumn = Not (lc Is Nothing)
    On Error GoTo 0
End Function

Private Function ColIndexSafe(ByVal lo As ListObject, ByVal colName As String) As Long
    Dim i As Long
    For i = 1 To lo.ListColumns.Count
        If StrComp(CStr(lo.ListColumns(i).name), colName, vbTextCompare) = 0 Then
            ColIndexSafe = i
            Exit Function
        End If
    Next i
    Err.Raise vbObjectError + 2101, "ColIndexSafe", "Missing column on [" & lo.name & "]: " & colName
End Function

Private Function ColIndexAny(ByVal lo As ListObject, ByVal primaryName As String, ByVal altName As String) As Long
    If HasColumn(lo, primaryName) Then
        ColIndexAny = ColIndexSafe(lo, primaryName)
        Exit Function
    End If
    If altName <> "" And HasColumn(lo, altName) Then
        ColIndexAny = ColIndexSafe(lo, altName)
        Exit Function
    End If
    Err.Raise vbObjectError + 2102, "ColIndexAny", "Missing column on [" & lo.name & "]: " & primaryName & IIf(altName <> "", " / " & altName, "")
End Function

Private Function NzDbl(ByVal v As Variant) As Double
    If IsError(v) Or IsEmpty(v) Or v = vbNullString Then
        NzDbl = 0#
    ElseIf IsNumeric(v) Then
        NzDbl = CDbl(v)
    Else
        NzDbl = 0#
    End If
End Function

Private Function NzDate(ByVal v As Variant) As Date
    On Error GoTo CleanFail
    If IsDate(v) Then
        NzDate = CDate(v)
    Else
        NzDate = 0
    End If
    Exit Function
CleanFail:
    NzDate = 0
End Function

Private Sub AddToDict(ByVal d As Object, ByVal k As String, ByVal amount As Double)
    If d.Exists(k) Then
        d(k) = CDbl(d(k)) + amount
    Else
        d.Add k, amount
    End If
End Sub

Private Function QtyText(ByVal q As Double) As String
    If Abs(q - Int(q)) < EPS Then
        QtyText = CStr(CLng(q))
    Else
        QtyText = Format$(q, "0.###")
    End If
End Function

Private Sub PutValue(ByVal lr As ListRow, ByVal colName As String, ByVal v As Variant)
    Dim lo As ListObject
    Set lo = lr.Parent
    lr.Range.Cells(1, ColIndexSafe(lo, colName)).value = v
End Sub

Private Sub CleanupZeroAllocations(ByVal loAlloc As ListObject)
    If loAlloc Is Nothing Then Exit Sub
    If loAlloc.DataBodyRange Is Nothing Then Exit Sub

    Dim cQ As Long
    cQ = ColIndexSafe(loAlloc, "Alloc Qty")

    Dim r As Long
    For r = loAlloc.DataBodyRange.rows.Count To 1 Step -1
        If NzDbl(loAlloc.DataBodyRange.Cells(r, cQ).value) <= EPS Then
            loAlloc.ListRows(r).Delete
        End If
    Next r
End Sub

Private Sub CopyRowByHeaders(ByVal loSrc As ListObject, ByVal srcRow As Long, ByVal loDst As ListObject, ByVal dstRow As Long)
    Dim i As Long, nm As String
    For i = 1 To loDst.ListColumns.Count
        nm = CStr(loDst.ListColumns(i).name)
        If HasColumn(loSrc, nm) Then
            loDst.DataBodyRange.Cells(dstRow, i).value = loSrc.DataBodyRange.Cells(srcRow, ColIndexSafe(loSrc, nm)).value
        End If
    Next i
End Sub
