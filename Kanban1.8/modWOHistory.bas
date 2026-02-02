Attribute VB_Name = "modWOHistory"
Option Explicit

'=========================================================
' WO History logger
'
' Creates (if missing):
' - Sheet: "WO History"
' - Table: tblWOHistory
'
' Appends one row per stage change.
'=========================================================

Private Const SHEET_HISTORY As String = "WO History"
Private Const TBL_HISTORY As String = "tblWOHistory"

'Columns in history table (created in this order)
Private Const H_TIMESTAMP As String = "Timestamp"
Private Const H_USER As String = "User"
Private Const H_WO As String = "WO"
Private Const H_PARENT As String = "WO Parent"
Private Const H_LINE As String = "Line #"
Private Const H_TOOL As String = "Tool"
Private Const H_STAGE As String = "Stage"
Private Const H_STAGE_DATE As String = "Stage Date"
Private Const H_STATUS As String = "Status"
Private Const H_DONE_DISP As String = "Done Disposition"
Private Const H_DONE_DATE As String = "Done Date"
Private Const H_SOURCE As String = "Source"

Public Sub LogStageChange(ByVal lo As ListObject, ByVal listRowIndex As Long, Optional ByVal source As String = "")
    On Error GoTo CleanFail
    If lo Is Nothing Then Exit Sub
    If lo.DataBodyRange Is Nothing Then Exit Sub
    If listRowIndex < 1 Or listRowIndex > lo.ListRows.Count Then Exit Sub

    Dim wsH As Worksheet, loH As ListObject
    Set wsH = EnsureHistorySheet()
    Set loH = EnsureHistoryTable(wsH)

    Dim lr As ListRow
    Set lr = loH.ListRows.Add

    WriteField lr, H_TIMESTAMP, Now
    WriteField lr, H_USER, Application.UserName

    WriteField lr, H_WO, GetVal(lo, listRowIndex, "WO")
    WriteField lr, H_PARENT, GetVal(lo, listRowIndex, "WO Parent")
    WriteField lr, H_LINE, GetVal(lo, listRowIndex, "Line #")
    WriteField lr, H_TOOL, GetVal(lo, listRowIndex, "Tool")

    'These column constants come from modWOStage
    WriteField lr, H_STAGE, GetVal(lo, listRowIndex, modWOStage.COL_STAGE)
    WriteField lr, H_STAGE_DATE, GetVal(lo, listRowIndex, modWOStage.COL_STAGE_DATE)
    WriteField lr, H_STATUS, GetVal(lo, listRowIndex, modWOStage.COL_STATUS)
    WriteField lr, H_DONE_DISP, GetVal(lo, listRowIndex, modWOStage.COL_DONE_DISPOSITION)
    WriteField lr, H_DONE_DATE, GetVal(lo, listRowIndex, modWOStage.COL_DONE_DATE)

    WriteField lr, H_SOURCE, source
    Exit Sub

CleanFail:
    'Fail silent: history logging should never block workflow
End Sub

'---------------- helpers ----------------

Private Function EnsureHistorySheet() As Worksheet
    On Error GoTo CreateIt
    Set EnsureHistorySheet = ThisWorkbook.Worksheets(SHEET_HISTORY)
    Exit Function
CreateIt:
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
    ws.name = SHEET_HISTORY
    Set EnsureHistorySheet = ws
End Function

Private Function EnsureHistoryTable(ByVal ws As Worksheet) As ListObject
    On Error GoTo CreateIt

    Dim lo As ListObject
    Set lo = ws.ListObjects(TBL_HISTORY)
    Set EnsureHistoryTable = lo
    Exit Function

CreateIt:
    ws.Cells.Clear

    Dim headers As Variant
    headers = Array(H_TIMESTAMP, H_USER, H_WO, H_PARENT, H_LINE, H_TOOL, H_STAGE, H_STAGE_DATE, H_STATUS, H_DONE_DISP, H_DONE_DATE, H_SOURCE)

    Dim i As Long
    For i = LBound(headers) To UBound(headers)
        ws.Cells(1, i + 1).value = headers(i)
        ws.Cells(1, i + 1).Font.Bold = True
    Next i

    Dim rng As Range
    Set rng = ws.Range(ws.Cells(1, 1), ws.Cells(2, UBound(headers) + 1))

    Dim loNew As ListObject
    Set loNew = ws.ListObjects.Add(xlSrcRange, rng, , xlYes)
    loNew.name = TBL_HISTORY

    'Remove the blank data row
    If loNew.ListRows.Count > 0 Then loNew.ListRows(1).Delete

    Set EnsureHistoryTable = loNew
End Function

Private Sub WriteField(ByVal lr As ListRow, ByVal headerName As String, ByVal v As Variant)
    On Error Resume Next
    lr.Range.Cells(1, lr.Parent.ListColumns(headerName).Index).value = v
    On Error GoTo 0
End Sub

Private Function GetVal(ByVal lo As ListObject, ByVal listRowIndex As Long, ByVal colName As String) As Variant
    On Error GoTo Nope
    GetVal = lo.DataBodyRange.Cells(listRowIndex, lo.ListColumns(colName).Index).value
    Exit Function
Nope:
    GetVal = vbNullString
End Function
