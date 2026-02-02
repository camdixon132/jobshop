Attribute VB_Name = "modMilkRun_Core"
Option Explicit

'Release archive stamp column
Private Const FS_COL_RA_SHIPTS As String = "Shipped Timestamp"

'==========================================================
' Milk Run - staging + finalize commit
'
' Key idea:
' - "Milk Run Qty" from Finish_Ship no longer creates SHIP events immediately.
' - It creates rows in tblMilkRun with Status="Queued".
' - While queued, that qty is treated as "disposed" so it can't be double-staged.
' - When you finalize the weekly milk run, you run MilkRun_CommitAllQueued:
'     - decrements allocations
'     - writes WOFlow SHIP events (method = Milk)
'     - updates Release shipped qty/status
'     - archives fully shipped releases (stamps Shipped Timestamp)
'
' NOTE: Avoid the token "Date" everywhere (project has a Date-token collision).
'==========================================================

Private Const MR_SH As String = "Milk_Run"
Private Const MR_TBL As String = "tblMilkRun"

Private Const MR_STATUS_QUEUED As String = "Queued"
Private Const MR_STATUS_COMMITTED As String = "Committed"
Private Const MR_SOURCE_WO As String = "WO"
Private Const MR_SOURCE_INV As String = "INV"
Private Const MR_INV_WO_CODE As String = "INV"


'Column headers (must match schema)
Private Const MR_COL_STATUS As String = "Status"
Private Const MR_COL_QUEUETS As String = "Queued Timestamp"
Private Const MR_COL_COMMITTS As String = "Committed Timestamp"
Private Const MR_COL_SOURCE As String = "Source"
Private Const MR_COL_RELID As String = "Release ID"
Private Const MR_COL_TOOL As String = "Tool"
Private Const MR_COL_WO As String = "WO"
Private Const MR_COL_QTY As String = "Qty"
Private Const MR_COL_NOTES As String = "Notes"


'Helper: accept either new or legacy column headers (e.g., "WO" vs "WO")
Private Function MR_ColIndexAny(ByVal loAny As ListObject, ByVal primaryName As String, Optional ByVal altName As String = "") As Long
    If primaryName <> "" And HasColumn(loAny, primaryName) Then
        MR_ColIndexAny = FS_ColIndex(loAny, primaryName)
        Exit Function
    End If
    If altName <> "" And HasColumn(loAny, altName) Then
        MR_ColIndexAny = FS_ColIndex(loAny, altName)
        Exit Function
    End If
    Err.Raise vbObjectError + 9201, "MR_ColIndexAny", "Missing column on table [" & loAny.name & "]: " & primaryName & IIf(altName <> "", " / " & altName, "")
End Function



'==========================================================
' Public: used by FinishShip core
'==========================================================

Public Function MilkRun_GetQueuedQty(ByVal woNum As String, ByVal toolNo As String) As Double
    Dim loMilk As ListObject
    Dim cStatus As Long, cWO As Long, cTool As Long, cQty As Long
    Dim r As Long

    MilkRun_GetQueuedQty = 0#
    On Error GoTo CleanFail

    Set loMilk = FS_GetTableOrError(MR_SH, MR_TBL)
    If loMilk.DataBodyRange Is Nothing Then Exit Function

    cStatus = FS_ColIndex(loMilk, MR_COL_STATUS)
    cWO = MR_ColIndexAny(loMilk, MR_COL_WO, "WO")
    cTool = MR_ColIndexAny(loMilk, MR_COL_TOOL, "Tool")
    cQty = FS_ColIndex(loMilk, MR_COL_QTY)

    For r = 1 To loMilk.DataBodyRange.rows.Count
        If CStr(loMilk.DataBodyRange.Cells(r, cStatus).value) = MR_STATUS_QUEUED Then
            If CStr(loMilk.DataBodyRange.Cells(r, cWO).value) = woNum Then
                If CStr(loMilk.DataBodyRange.Cells(r, cTool).value) = toolNo Then
                    MilkRun_GetQueuedQty = MilkRun_GetQueuedQty + FS_NzDbl(loMilk.DataBodyRange.Cells(r, cQty).value)
                End If
            End If
        End If
    Next r

    Exit Function

CleanFail:
    'If milk run table doesn't exist yet, treat as 0 but provide a helpful message once
    MilkRun_GetQueuedQty = 0#
End Function

'Queue milk-run qty by splitting across allocation rows (one queue row per release id)
Public Sub MilkRun_QueueFromAllocations(ByVal loAlloc As ListObject, ByVal woNum As String, ByVal toolNo As String, ByVal qtyToQueue As Double, ByVal notes As String)
    Dim loMilk As ListObject
    Dim remaining As Double

    Dim cRel As Long, cWO As Long, cTool As Long, cQty As Long
    Dim r As Long
    Dim aQty As Double, takeQty As Double
    Dim relID As String

    If qtyToQueue <= 0# Then Exit Sub

    Set loMilk = FS_GetTableOrError(MR_SH, MR_TBL)

    remaining = qtyToQueue
    If loAlloc.DataBodyRange Is Nothing Then Err.Raise vbObjectError + 610, , "Allocations table is empty."

    cRel = FS_ColIndex(loAlloc, FS_COL_A_RELID)
    cWO = FS_ColIndex(loAlloc, FS_COL_A_WO)
    cTool = FS_ColIndex(loAlloc, FS_COL_A_TOOL)
    cQty = FS_ColIndex(loAlloc, FS_COL_A_QTY)

    For r = 1 To loAlloc.DataBodyRange.rows.Count
        If remaining <= 0# Then Exit For

        If CStr(loAlloc.DataBodyRange.Cells(r, cWO).value) = woNum Then
            If CStr(loAlloc.DataBodyRange.Cells(r, cTool).value) = toolNo Then
                aQty = FS_NzDbl(loAlloc.DataBodyRange.Cells(r, cQty).value)
                If aQty > 0# Then
                    takeQty = aQty
                    If takeQty > remaining Then takeQty = remaining

                    relID = CStr(loAlloc.DataBodyRange.Cells(r, cRel).value)
                    MilkRun_AddRow loMilk, MR_SOURCE_WO, relID, toolNo, woNum, takeQty, notes

                    remaining = remaining - takeQty
                End If
            End If
        End If
    Next r

    If remaining > 0.000001 Then
        MsgBox "Not enough allocations to queue Milk Run qty for:" & vbCrLf & _
               "WO " & woNum & " / Tool " & toolNo & vbCrLf & _
               "Requested: " & qtyToQueue & vbCrLf & _
               "Unqueued: " & remaining, vbExclamation
    End If
End Sub

'Queue directly from inventory (used by "Ship From Inventory" when method is Milk)
Public Sub MilkRun_QueueFromInventoryReleaseLine(ByVal relID As String, ByVal toolNo As String, ByVal qtyToQueue As Double, ByVal notes As String)
    Dim loMilk As ListObject
    If qtyToQueue <= 0# Then Exit Sub

    Set loMilk = FS_GetTableOrError(MR_SH, MR_TBL)
    MilkRun_AddRow loMilk, MR_SOURCE_INV, relID, toolNo, MR_INV_WO_CODE, qtyToQueue, notes
End Sub

'==========================================================
' Finalize milk run
'==========================================================

Public Sub MilkRun_CommitAllQueued()
    MilkRun_CommitInternal False
End Sub

Public Sub MilkRun_CommitSelected()
    MilkRun_CommitInternal True
End Sub

Private Sub MilkRun_CommitInternal(ByVal onlySelected As Boolean)
    Dim prevEvents As Boolean

    Dim loMilk As ListObject
    Dim loAlloc As ListObject
    Dim loRel As ListObject
    Dim loFlow As ListObject

    Dim commitTS As Double

    Dim cStatus As Long, cCommit As Long, cRelID As Long, cTool As Long, cWO As Long, cQty As Long, cNotes As Long, cSource As Long
    Dim r As Long
    Dim doRow As Boolean
    Dim skipAlloc As Boolean

    Dim status As String, relID As String, toolNo As String, woNum As String, notes As String, src As String
    Dim qty As Double

    prevEvents = Application.EnableEvents

    On Error GoTo CleanFail
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    modGlobals.gIsPosting = True

    Set loMilk = FS_GetTableOrError(MR_SH, MR_TBL)
    Set loAlloc = FS_GetTableOrError(FS_SH_ALLOC, FS_TBL_ALLOC)
    Set loRel = FS_GetTableOrError(FS_SH_RELEASES, FS_TBL_RELEASES)
    Set loFlow = FS_EnsureWOFlowTable()


    If loMilk.DataBodyRange Is Nothing Then
        MsgBox "Milk_Run queue is empty.", vbInformation
        GoTo CleanExit
    End If

    commitTS = VBA.Now

    cStatus = FS_ColIndex(loMilk, MR_COL_STATUS)
    cCommit = FS_ColIndex(loMilk, MR_COL_COMMITTS)
    cSource = FS_ColIndex(loMilk, MR_COL_SOURCE)
    cRelID = FS_ColIndex(loMilk, MR_COL_RELID)
    cTool = MR_ColIndexAny(loMilk, MR_COL_TOOL, "Tool")
    cWO = MR_ColIndexAny(loMilk, MR_COL_WO, "WO")
    cQty = FS_ColIndex(loMilk, MR_COL_QTY)
    cNotes = FS_ColIndexSafe(loMilk, MR_COL_NOTES)

    For r = 1 To loMilk.DataBodyRange.rows.Count
        status = CStr(loMilk.DataBodyRange.Cells(r, cStatus).value)
        If status <> MR_STATUS_QUEUED Then GoTo NextRow

        If onlySelected Then
            doRow = (Not Intersect(loMilk.DataBodyRange.rows(r), Selection) Is Nothing)
            If Not doRow Then GoTo NextRow
        End If

        src = CStr(loMilk.DataBodyRange.Cells(r, cSource).value)
        relID = CStr(loMilk.DataBodyRange.Cells(r, cRelID).value)
        toolNo = CStr(loMilk.DataBodyRange.Cells(r, cTool).value)
        woNum = CStr(loMilk.DataBodyRange.Cells(r, cWO).value)
        qty = FS_NzDbl(loMilk.DataBodyRange.Cells(r, cQty).value)

        If cNotes > 0 Then notes = CStr(loMilk.DataBodyRange.Cells(r, cNotes).value) Else notes = vbNullString

        If qty <= 0# Then GoTo NextRow

        '1) Decrement allocations for that specific release+wo+tool
        skipAlloc = (Len(Trim$(relID)) = 0)
        If StrComp(Trim$(src), "UNALLOCATED", vbTextCompare) = 0 Then skipAlloc = True
        If StrComp(Trim$(src), "SPOT", vbTextCompare) = 0 Then skipAlloc = True

        If Not skipAlloc Then
            MilkRun_DecrementAllocation loAlloc, relID, woNum, toolNo, qty
        End If

        '2) Write WOFlow ship event (method milk)
        MilkRun_AppendFlow loFlow, woNum, toolNo, relID, qty, notes

        '3) Mark row committed
        loMilk.DataBodyRange.Cells(r, cStatus).value = MR_STATUS_COMMITTED
        loMilk.DataBodyRange.Cells(r, cCommit).value = commitTS

NextRow:
    Next r

    FS_DeleteZeroAllocationRows loAlloc

    'Update Releases shipped qty/status and archive fully shipped releases (stamp shipped timestamp)
    MilkRun_UpdateReleasesShipped loRel, loFlow
    MilkRun_ArchiveFullyShippedReleases loRel, commitTS

    On Error Resume Next
    modEngine.Engine_Run
    On Error GoTo 0

    MsgBox "Milk Run committed.", vbInformation

CleanExit:
    modGlobals.gIsPosting = False
    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = True
    Exit Sub

CleanFail:
    MsgBox "Milk Run commit failed: " & Err.Description, vbExclamation
    Resume CleanExit
End Sub

'==========================================================
' Internals
'==========================================================

Private Sub MilkRun_AddRow(ByVal loMilk As ListObject, ByVal src As String, ByVal relID As String, ByVal toolNo As String, ByVal woNum As String, ByVal qty As Double, ByVal notes As String)
    Dim lr As ListRow
    Dim cStatus As Long, cQueue As Long, cSource As Long, cRelID As Long, cTool As Long, cWO As Long, cQty As Long, cNotes As Long

    Set lr = loMilk.ListRows.Add

    cStatus = FS_ColIndex(loMilk, MR_COL_STATUS)
    cQueue = FS_ColIndex(loMilk, MR_COL_QUEUETS)
    cSource = FS_ColIndex(loMilk, MR_COL_SOURCE)
    cRelID = FS_ColIndex(loMilk, MR_COL_RELID)
    cTool = MR_ColIndexAny(loMilk, MR_COL_TOOL, "Tool")
    cWO = MR_ColIndexAny(loMilk, MR_COL_WO, "WO")
    cQty = FS_ColIndex(loMilk, MR_COL_QTY)
    cNotes = FS_ColIndexSafe(loMilk, MR_COL_NOTES)

    lr.Range.Cells(1, cStatus).value = MR_STATUS_QUEUED
    lr.Range.Cells(1, cQueue).value = VBA.Now
    lr.Range.Cells(1, cSource).value = src
    lr.Range.Cells(1, cRelID).value = relID
    lr.Range.Cells(1, cTool).value = toolNo
    lr.Range.Cells(1, cWO).value = woNum
    lr.Range.Cells(1, cQty).value = qty
    If cNotes > 0 Then lr.Range.Cells(1, cNotes).value = notes
End Sub

Private Sub MilkRun_DecrementAllocation(ByVal loAlloc As ListObject, ByVal relID As String, ByVal woNum As String, ByVal toolNo As String, ByVal qtyToDec As Double)
    Dim remaining As Double
    Dim cRel As Long, cWO As Long, cTool As Long, cQty As Long
    Dim r As Long
    Dim cur As Double, takeQty As Double

    remaining = qtyToDec
    If remaining <= 0# Then Exit Sub
    If loAlloc.DataBodyRange Is Nothing Then Err.Raise vbObjectError + 611, , "Allocations table is empty."

    cRel = FS_ColIndex(loAlloc, FS_COL_A_RELID)
    cWO = FS_ColIndex(loAlloc, FS_COL_A_WO)
    cTool = FS_ColIndex(loAlloc, FS_COL_A_TOOL)
    cQty = FS_ColIndex(loAlloc, FS_COL_A_QTY)

    For r = 1 To loAlloc.DataBodyRange.rows.Count
        If remaining <= 0# Then Exit For

        If CStr(loAlloc.DataBodyRange.Cells(r, cRel).value) = relID Then
            If CStr(loAlloc.DataBodyRange.Cells(r, cWO).value) = woNum Then
                If CStr(loAlloc.DataBodyRange.Cells(r, cTool).value) = toolNo Then
                    cur = FS_NzDbl(loAlloc.DataBodyRange.Cells(r, cQty).value)
                    If cur > 0# Then
                        takeQty = cur
                        If takeQty > remaining Then takeQty = remaining
                        loAlloc.DataBodyRange.Cells(r, cQty).value = cur - takeQty
                        remaining = remaining - takeQty
                    End If
                End If
            End If
        End If
    Next r

    If remaining > 0.000001 Then
        Err.Raise vbObjectError + 612, , "Not enough allocation to commit milk run for Release " & relID & " / WO " & woNum & " / Tool " & toolNo
    End If
End Sub

Private Sub MilkRun_AppendFlow(ByVal loFlow As ListObject, ByVal woNum As String, ByVal toolNo As String, ByVal relID As String, ByVal qty As Double, ByVal notes As String)
    Dim lr As ListRow

    Set lr = loFlow.ListRows.Add
    lr.Range.Cells(1, FS_ColIndex(loFlow, FS_COL_F_TS)).value = VBA.Now
    lr.Range.Cells(1, FS_ColIndex(loFlow, FS_COL_F_USER)).value = Application.UserName
    lr.Range.Cells(1, FS_ColIndex(loFlow, FS_COL_F_WO)).value = woNum
    lr.Range.Cells(1, FS_ColIndex(loFlow, FS_COL_F_TOOL)).value = toolNo
    lr.Range.Cells(1, FS_ColIndex(loFlow, FS_COL_F_EVENT)).value = FS_FLOW_EVENT_SHIP
    lr.Range.Cells(1, FS_ColIndex(loFlow, FS_COL_F_METHOD)).value = FS_FLOW_METHOD_MILK
    lr.Range.Cells(1, FS_ColIndex(loFlow, FS_COL_F_RELID)).value = relID
    lr.Range.Cells(1, FS_ColIndex(loFlow, FS_COL_F_QTY)).value = qty
    lr.Range.Cells(1, FS_ColIndex(loFlow, FS_COL_F_NOTES)).value = notes
End Sub

Private Sub MilkRun_UpdateReleasesShipped(ByVal loRel As ListObject, ByVal loFlow As ListObject)
    'Same logic as FinishShip core: shipped qty/status come from WOFlow SHIP rows
    Dim shipped As Object
    Dim colEvt As Long, colRelID As Long, colTool As Long, colQty As Long
    Dim r As Long, rid As String, t As String, k As String, q As Double
    Dim colRelID2 As Long, colTool2 As Long, colQty2 As Long, colShip As Long, colStatus As Long
    Dim rr As Long, key As String, shipQty As Double, relQty As Double

    FS_EnsureColumn loRel, FS_COL_R_SHIPPEDQTY
    FS_EnsureColumn loRel, FS_COL_R_SHIPSTATUS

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

Private Sub MilkRun_ArchiveFullyShippedReleases(ByVal loRel As ListObject, ByVal commitTS As Double)
    Dim loArch As ListObject
    Dim colShipTS As Long

    Dim colRelID As Long, colQty As Long, colShip As Long
    Dim statusByRel As Object
    Dim r As Long, rid As String, rid2 As String
    Dim fullyLine As Boolean

    Set loArch = FinishShip_EnsureReleaseArchiveTable(loRel)

    colShipTS = FS_ColIndexSafe(loArch, FS_COL_RA_SHIPTS)
    If colShipTS = 0 Then
        MsgBox "Releases_Archive is missing the 'Shipped Timestamp' column.", vbExclamation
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


'-----------------------------------------------------------------
' Local helper: check whether a ListObject contains a column header.
' (Keeps MilkRun module self-contained; avoids dependency on modUtilities.)
'-----------------------------------------------------------------
Private Function HasColumn(ByVal lo As ListObject, ByVal headerName As String) As Boolean
    Dim lc As ListColumn
    Dim target As String, candidate As String

    If lo Is Nothing Then Exit Function
    target = LCase$(Application.Trim$(Replace(headerName, ChrW(160), " ")))

    For Each lc In lo.ListColumns
        candidate = LCase$(Application.Trim$(Replace(lc.name, ChrW(160), " ")))
        If candidate = target Then
            HasColumn = True
            Exit Function
        End If
    Next lc
End Function

