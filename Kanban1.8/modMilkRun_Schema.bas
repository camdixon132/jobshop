Attribute VB_Name = "modMilkRun_Schema"
Option Explicit

'==========================================================
' Milk Run - one-time schema upgrade
' Creates:
'   Sheet: Milk_Run
'   Table: tblMilkRun
'
' Core logic will assume this exists (no auto-create on every commit).
'==========================================================

Private Const MR_SH As String = "Milk_Run"
Private Const MR_TBL As String = "tblMilkRun"

'Column headers (keep stable)
Public Const MR_COL_STATUS As String = "Status"
Public Const MR_COL_QUEUETS As String = "Queued Timestamp"
Public Const MR_COL_COMMITTS As String = "Committed Timestamp"
Public Const MR_COL_SOURCE As String = "Source"
Public Const MR_COL_RELID As String = "Release ID"
Public Const MR_COL_TOOL As String = "Tool"
Public Const MR_COL_WO As String = "WO"
Public Const MR_COL_QTY As String = "Qty"
Public Const MR_COL_NOTES As String = "Notes"

Public Sub MilkRun_UpgradeSchema()
    Dim prevEvents As Boolean
    Dim ws As Worksheet
    Dim lo As ListObject

    prevEvents = Application.EnableEvents

    On Error GoTo CleanFail
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    modGlobals.gIsPosting = True

    Set ws = FS_EnsureSheet(MR_SH)
    Set lo = FS_GetTableIfExists(ws, MR_TBL)

    If lo Is Nothing Then
        ws.Cells.Clear

        ws.Range("A1").value = MR_COL_STATUS
        ws.Range("B1").value = MR_COL_QUEUETS
        ws.Range("C1").value = MR_COL_COMMITTS
        ws.Range("D1").value = MR_COL_SOURCE
        ws.Range("E1").value = MR_COL_RELID
        ws.Range("F1").value = MR_COL_TOOL
        ws.Range("G1").value = MR_COL_WO
        ws.Range("H1").value = MR_COL_QTY
        ws.Range("I1").value = MR_COL_NOTES

        Set lo = ws.ListObjects.Add(xlSrcRange, ws.Range("A1:I2"), , xlYes)
        lo.name = MR_TBL
        lo.ListRows(1).Delete

        ws.Columns("A:I").ColumnWidth = 16
        ws.Columns("I:I").ColumnWidth = 30
    Else
        'Rename legacy WO column header if present
        If HasColumn(lo, "WO") And Not HasColumn(lo, "WO") Then
            lo.ListColumns("WO").name = "WO"
        End If
        FS_EnsureColumn lo, MR_COL_STATUS
        FS_EnsureColumn lo, MR_COL_QUEUETS
        FS_EnsureColumn lo, MR_COL_COMMITTS
        FS_EnsureColumn lo, MR_COL_SOURCE
        FS_EnsureColumn lo, MR_COL_RELID
        FS_EnsureColumn lo, MR_COL_TOOL
        FS_EnsureColumn lo, MR_COL_WO
        FS_EnsureColumn lo, MR_COL_QTY
        FS_EnsureColumn lo, MR_COL_NOTES
    End If

    'One-time formatting
    On Error Resume Next
    lo.ListColumns(MR_COL_QUEUETS).DataBodyRange.NumberFormat = "m/d/yyyy h:mm AM/PM"
    lo.ListColumns(MR_COL_COMMITTS).DataBodyRange.NumberFormat = "m/d/yyyy h:mm AM/PM"
    lo.ListColumns(MR_COL_QTY).DataBodyRange.NumberFormat = "0.###"
    On Error GoTo 0

    MsgBox "Milk Run schema upgrade complete.", vbInformation

CleanExit:
    modGlobals.gIsPosting = False
    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = True
    Exit Sub

CleanFail:
    MsgBox "Milk Run schema upgrade failed: " & Err.Description, vbExclamation
    Resume CleanExit
End Sub

'--- Helpers (local to avoid cross-module dependencies) ----------------------
Private Function HasColumn(ByVal lo As ListObject, ByVal headerName As String) As Boolean
    On Error GoTo SafeFail
    Dim nm As String, i As Long
    nm = NormalizeHeader(headerName)
    For i = 1 To lo.ListColumns.Count
        If NormalizeHeader(lo.ListColumns(i).name) = nm Then
            HasColumn = True
            Exit Function
        End If
    Next i
SafeFail:
    HasColumn = False
End Function

Private Function NormalizeHeader(ByVal s As String) As String
    'Trim and remove non-breaking spaces
    NormalizeHeader = Trim$(Replace$(s, Chr$(160), " "))
End Function

