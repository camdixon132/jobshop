Attribute VB_Name = "modFinishShip_Schema"
Option Explicit

'==========================================================
' Schema / sheet / table creation for Finish/Ship (Option B)
' v3: Adds Releases_Archive[Shipped Timestamp] as a one-time schema step.
'     Core code will assume it exists (no auto-add inside Commit).
'==========================================================

Private Const FS_COL_RA_SHIPTS As String = "Shipped Timestamp"

Public Sub FinishShip_UpgradeSchema()
    Dim prevEvents As Boolean
    Dim loWO As ListObject
    Dim loRel As ListObject

    prevEvents = Application.EnableEvents

    On Error GoTo CleanFail
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    modGlobals.gIsPosting = True

    Set loWO = FS_GetTableOrError(FS_SH_WORKORDERS, FS_TBL_WORKORDERS)
    Set loRel = FS_GetTableOrError(FS_SH_RELEASES, FS_TBL_RELEASES)

    FinishShip_EnsureReleaseShipCols loRel
    FS_EnsureWOFlowTable
    FS_EnsureFinishShipTable
    FinishShip_EnsureArchiveTables loWO, loRel

    'One-time archive schema extras
    FinishShip_EnsureReleaseArchiveShipTimestamp loRel

    MsgBox "Finish/Ship schema upgrade complete.", vbInformation

CleanExit:
    modGlobals.gIsPosting = False
    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = True
    Exit Sub

CleanFail:
    MsgBox "Finish/Ship schema upgrade failed: " & Err.Description, vbExclamation
    Resume CleanExit
End Sub

Public Sub FinishShip_EnsureReleaseShipCols(ByVal loRel As ListObject)
    FS_EnsureColumn loRel, FS_COL_R_SHIPPEDQTY
    FS_EnsureColumn loRel, FS_COL_R_SHIPSTATUS
End Sub

Public Sub FinishShip_EnsureArchiveTables(ByVal loWO As ListObject, ByVal loRel As ListObject)
    FinishShip_EnsureWorkOrderArchiveTable loWO
    FinishShip_EnsureReleaseArchiveTable loRel
End Sub

Public Sub FinishShip_EnsureReleaseArchiveShipTimestamp(ByVal loRel As ListObject)
    Dim loArch As ListObject
    Dim colShipTS As Long

    Set loArch = FinishShip_EnsureReleaseArchiveTable(loRel)

    colShipTS = FS_ColIndexSafe(loArch, FS_COL_RA_SHIPTS)
    If colShipTS = 0 Then
        loArch.ListColumns.Add.name = FS_COL_RA_SHIPTS
    End If
End Sub

Public Function FS_EnsureWOFlowTable() As ListObject
    Dim ws As Worksheet
    Dim lo As ListObject

    Set ws = FS_EnsureSheet(FS_SH_FLOW)
    Set lo = FS_GetTableIfExists(ws, FS_TBL_FLOW)

    If lo Is Nothing Then
        ws.Cells.Clear
        ws.Range("A1").value = FS_COL_F_TS
        ws.Range("B1").value = FS_COL_F_USER
        ws.Range("C1").value = FS_COL_F_WO
        ws.Range("D1").value = FS_COL_F_TOOL
        ws.Range("E1").value = FS_COL_F_EVENT
        ws.Range("F1").value = FS_COL_F_METHOD
        ws.Range("G1").value = FS_COL_F_RELID
        ws.Range("H1").value = FS_COL_F_QTY
        ws.Range("I1").value = FS_COL_F_NOTES

        Set lo = ws.ListObjects.Add(xlSrcRange, ws.Range("A1:I2"), , xlYes)
        lo.name = FS_TBL_FLOW
        lo.ListRows(1).Delete
    End If

    Set FS_EnsureWOFlowTable = lo
End Function

Public Function FS_EnsureFinishShipTable() As ListObject
    Dim ws As Worksheet
    Dim lo As ListObject

    Set ws = FS_EnsureSheet(FS_SH_FINISHSHIP)
    Set lo = FS_GetTableIfExists(ws, FS_TBL_FINISHSHIP)

    If lo Is Nothing Then
        ws.Cells.Clear
        ws.Range("A1").value = FS_COL_FS_WO
        ws.Range("B1").value = FS_COL_FS_TOOL
        ws.Range("C1").value = FS_COL_FS_WOQTY
        ws.Range("D1").value = FS_COL_FS_QTYCOMP
        ws.Range("E1").value = FS_COL_FS_READY
        ws.Range("F1").value = FS_COL_FS_UPS
        ws.Range("G1").value = FS_COL_FS_MILK
        ws.Range("H1").value = FS_COL_FS_INV
        ws.Range("I1").value = FS_COL_FS_HOLD
        ws.Range("J1").value = FS_COL_FS_NOTES

        Set lo = ws.ListObjects.Add(xlSrcRange, ws.Range("A1:J2"), , xlYes)
        lo.name = FS_TBL_FINISHSHIP
        lo.ListRows(1).Delete

        ws.Columns("A:J").ColumnWidth = 14
        ws.Columns("J:J").ColumnWidth = 28
    Else
        EnsureFinishShipColumn lo, FS_COL_FS_WO
        EnsureFinishShipColumn lo, FS_COL_FS_TOOL
        EnsureFinishShipColumn lo, FS_COL_FS_WOQTY
        EnsureFinishShipColumn lo, FS_COL_FS_QTYCOMP
        EnsureFinishShipColumn lo, FS_COL_FS_READY
        EnsureFinishShipColumn lo, FS_COL_FS_UPS
        EnsureFinishShipColumn lo, FS_COL_FS_MILK
        EnsureFinishShipColumn lo, FS_COL_FS_INV
        EnsureFinishShipColumn lo, FS_COL_FS_HOLD
        EnsureFinishShipColumn lo, FS_COL_FS_NOTES
    End If

    Set FS_EnsureFinishShipTable = lo
End Function

Private Sub EnsureFinishShipColumn(ByVal lo As ListObject, ByVal headerName As String)
    If FS_ColIndexSafe(lo, headerName) > 0 Then Exit Sub
    lo.ListColumns.Add.name = headerName
End Sub

Public Function FinishShip_EnsureWorkOrderArchiveTable(ByVal loWO As ListObject) As ListObject
    Dim ws As Worksheet
    Dim lo As ListObject

    Set ws = FS_EnsureSheet(FS_SH_WO_ARCH)
    Set lo = FS_GetTableIfExists(ws, FS_TBL_WO_ARCH)

    If lo Is Nothing Then
        ws.Cells.Clear
        FS_CopyTableHeaders loWO, ws.Range("A1")
        Set lo = ws.ListObjects.Add(xlSrcRange, ws.Range("A1").Resize(2, loWO.ListColumns.Count), , xlYes)
        lo.name = FS_TBL_WO_ARCH
        lo.ListRows(1).Delete
    End If

    Set FinishShip_EnsureWorkOrderArchiveTable = lo
End Function

Public Function FinishShip_EnsureReleaseArchiveTable(ByVal loRel As ListObject) As ListObject
    Dim ws As Worksheet
    Dim lo As ListObject

    Set ws = FS_EnsureSheet(FS_SH_REL_ARCH)
    Set lo = FS_GetTableIfExists(ws, FS_TBL_REL_ARCH)

    If lo Is Nothing Then
        ws.Cells.Clear
        FS_CopyTableHeaders loRel, ws.Range("A1")
        Set lo = ws.ListObjects.Add(xlSrcRange, ws.Range("A1").Resize(2, loRel.ListColumns.Count), , xlYes)
        lo.name = FS_TBL_REL_ARCH
        lo.ListRows(1).Delete
    End If

    Set FinishShip_EnsureReleaseArchiveTable = lo
End Function
