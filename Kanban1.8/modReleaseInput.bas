Attribute VB_Name = "modReleaseInput"
Option Explicit

'========================
' Release_Input constants
'========================
Public Const SH_RELEASE_INPUT As String = "Release_Input"
Public Const SH_RELEASES As String = "Releases"

Public Const TBL_RELEASE_INPUT As String = "tblReleaseInput"
Public Const TBL_RELEASES As String = "tblReleases"

'Header cells on Release_Input (not in the table)
Public Const CELL_RI_QBJOB As String = "C2"
Public Const CELL_RI_RELDATE As String = "C3"
Public Const CELL_RI_LEADWKS As String = "C4"
Public Const CELL_RI_RELID_PREVIEW As String = "C5" 'optional display cell

'Table column names on Release_Input
Public Const COL_RI_TOOL As String = "Tool"
Public Const COL_RI_QTY As String = "Release QTY"

'Table column names on Releases (tblReleases)
Public Const COL_R_RELEASEID As String = "Release ID"
Public Const COL_R_RELDATE As String = "Release Date"
Public Const COL_R_QBJOB As String = "QB Job #"
Public Const COL_R_TOOL As String = "Tool"
Public Const COL_R_QTY As String = "Release Qty"
Public Const COL_R_SHIPDATE As String = "Ship Date"

'========================
' Public entry points
'========================

Public Sub EnsureReleaseInputDefaults(Optional ByVal wsIn As Worksheet)
    Dim ws As Worksheet
    If wsIn Is Nothing Then
        Set ws = ThisWorkbook.Worksheets(SH_RELEASE_INPUT)
    Else
        Set ws = wsIn
    End If

    'Release Date default
    If Trim$(CStr(ws.Range(CELL_RI_RELDATE).value)) = vbNullString Then
        ws.Range(CELL_RI_RELDATE).value = Date
    End If

    'Lead time default (weeks)
    If Trim$(CStr(ws.Range(CELL_RI_LEADWKS).value)) = vbNullString Then
        ws.Range(CELL_RI_LEADWKS).value = 8
    End If

    'Preview Release ID if possible
    UpdateReleaseIDPreview ws
End Sub

Public Sub UpdateReleaseIDPreview(Optional ByVal wsIn As Worksheet)
    Dim ws As Worksheet
    If wsIn Is Nothing Then
        Set ws = ThisWorkbook.Worksheets(SH_RELEASE_INPUT)
    Else
        Set ws = wsIn
    End If

    Dim qbJob As String, relDate As Variant
    qbJob = Trim$(CStr(ws.Range(CELL_RI_QBJOB).value))
    relDate = ws.Range(CELL_RI_RELDATE).value

    If qbJob <> vbNullString And IsDate(relDate) Then
        ws.Range(CELL_RI_RELID_PREVIEW).value = BuildReleaseID(qbJob, CDate(relDate))
    Else
        ws.Range(CELL_RI_RELID_PREVIEW).value = vbNullString
    End If
End Sub

Public Sub PostRelease_FromInput()
    Dim wsIn As Worksheet, wsRel As Worksheet
    Set wsIn = ThisWorkbook.Worksheets(SH_RELEASE_INPUT)
    Set wsRel = ThisWorkbook.Worksheets(SH_RELEASES)

    EnsureReleaseInputDefaults wsIn

    Dim qbJob As String
    qbJob = Trim$(CStr(wsIn.Range(CELL_RI_QBJOB).value))
    If qbJob = vbNullString Then
        MsgBox "QB Job # is required (cell " & CELL_RI_QBJOB & ").", vbExclamation
        Exit Sub
    End If

    Dim relDate As Date
    If Not IsDate(wsIn.Range(CELL_RI_RELDATE).value) Then
        MsgBox "Release Date must be a valid date (cell " & CELL_RI_RELDATE & ").", vbExclamation
        Exit Sub
    End If
    relDate = CDate(wsIn.Range(CELL_RI_RELDATE).value)

    Dim leadWeeks As Double
    leadWeeks = val(wsIn.Range(CELL_RI_LEADWKS).value)
    If leadWeeks <= 0 Then leadWeeks = 8

    Dim releaseID As String
    releaseID = BuildReleaseID(qbJob, relDate)

    'Get input table
    Dim loIn As ListObject
    Set loIn = wsIn.ListObjects(TBL_RELEASE_INPUT)

    If loIn.DataBodyRange Is Nothing Then
        MsgBox "Enter at least one Tool line in " & TBL_RELEASE_INPUT & ".", vbExclamation
        Exit Sub
    End If

    'Validate and count valid lines
    Dim r As ListRow, tool As String, qty As Double, validCount As Long
    validCount = 0

    For Each r In loIn.ListRows
        tool = Trim$(CStr(GetCellFromTableRow(loIn, r.Index, COL_RI_TOOL).value))
        qty = val(GetCellFromTableRow(loIn, r.Index, COL_RI_QTY).value)

        If tool <> vbNullString And qty > 0 Then
            validCount = validCount + 1
        End If
    Next r

    If validCount = 0 Then
        MsgBox "No valid lines found. Each line needs Tool and Release QTY > 0.", vbExclamation
        Exit Sub
    End If

    'Post lines into Releases table
    Dim loRel As ListObject
    Set loRel = wsRel.ListObjects(TBL_RELEASES)

    Dim shipDate As Date
    shipDate = DateAdd("d", CLng(leadWeeks * 7), relDate)

    Application.ScreenUpdating = False

    'Prevent downstream event macros (Releases sheet Worksheet_Change, etc.)
    gIsPosting = True
    Application.EnableEvents = False

    Dim newRow As ListRow
    For Each r In loIn.ListRows
        tool = Trim$(CStr(GetCellFromTableRow(loIn, r.Index, COL_RI_TOOL).value))
        qty = val(GetCellFromTableRow(loIn, r.Index, COL_RI_QTY).value)

        If tool <> vbNullString And qty > 0 Then
            Set newRow = loRel.ListRows.Add

            GetCellFromTableRow(loRel, newRow.Index, COL_R_RELEASEID).value = releaseID
            GetCellFromTableRow(loRel, newRow.Index, COL_R_RELDATE).value = relDate
            GetCellFromTableRow(loRel, newRow.Index, COL_R_QBJOB).value = qbJob
            GetCellFromTableRow(loRel, newRow.Index, COL_R_TOOL).value = tool
            GetCellFromTableRow(loRel, newRow.Index, COL_R_QTY).value = qty
            GetCellFromTableRow(loRel, newRow.Index, COL_R_SHIPDATE).value = shipDate
        End If
    Next r

    'Auto-allocate this new release, then refresh all value-based coverage/supply

    Call modEngine.Engine_Run

    Application.EnableEvents = True
    gIsPosting = False
    Application.ScreenUpdating = True

    'Reset the entry form after successful post
    ResetReleaseInput

    MsgBox "Posted Release " & releaseID & " (" & validCount & " line(s)).", vbInformation
End Sub

Public Sub ResetReleaseInput()
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets("Release_Input")

    'Application.ScreenUpdating = False

    gIsPosting = True
    Application.EnableEvents = False

    'Clear header fields
    ws.Range(CELL_RI_QBJOB).value = vbNullString
    ws.Range(CELL_RI_RELDATE).value = Date
    ws.Range(CELL_RI_LEADWKS).value = 8
    ws.Range(CELL_RI_RELID_PREVIEW).value = vbNullString

    'Clear ONLY user-entry columns in the table.
    'Do NOT clear the entire DataBodyRange, or it will wipe any formula/display columns
    'you add to tblReleaseInput (Min/Max/Inv/MR/etc.).
    Dim lo As ListObject
    Set lo = ws.ListObjects(TBL_RELEASE_INPUT)

    If Not lo.DataBodyRange Is Nothing Then
        ClearReleaseInputEntryColumns lo
    End If

    Application.EnableEvents = True
    gIsPosting = False
    Application.ScreenUpdating = True
End Sub

Private Sub ClearReleaseInputEntryColumns(ByVal lo As ListObject)
    'Only clear the columns the user types into.
    'Leaving all other columns intact preserves any formulas you add for Tool Master display.
    Dim rngClear As Range
    Dim rngTool As Range, rngQty As Range

    On Error Resume Next
    Set rngTool = lo.ListColumns(COL_RI_TOOL).DataBodyRange
    Set rngQty = lo.ListColumns(COL_RI_QTY).DataBodyRange
    On Error GoTo 0

    If Not rngTool Is Nothing Then Set rngClear = rngTool
    If Not rngQty Is Nothing Then
        If rngClear Is Nothing Then
            Set rngClear = rngQty
        Else
            Set rngClear = Union(rngClear, rngQty)
        End If
    End If

    If Not rngClear Is Nothing Then rngClear.ClearContents
End Sub

'========================
' Helpers (table-safe)
'========================

Public Function BuildReleaseID(ByVal qbJob As String, ByVal relDate As Date) As String
    'Format: R-<QBJOB>-<yymmdd>
    BuildReleaseID = "R-" & qbJob & "-" & Format$(relDate, "yymmdd")
End Function

Private Function GetCellFromTableRow(ByVal lo As ListObject, ByVal rowIndex As Long, ByVal colName As String) As Range
    Dim colIdx As Long
    colIdx = lo.ListColumns(colName).Index
    Set GetCellFromTableRow = lo.DataBodyRange.Cells(rowIndex, colIdx)
End Function

