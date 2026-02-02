VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Sheet1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Option Explicit

Private Sub Worksheet_Change(ByVal target As Range)
    'Guardrail: ignore programmatic posting
    If gIsPosting Then Exit Sub

    On Error GoTo SafeExit
    Application.EnableEvents = False

    Dim lo As ListObject
    Set lo = Nothing

    'Find the Releases table
    On Error Resume Next
    Set lo = Me.ListObjects("tblReleases")
    On Error GoTo SafeExit

    If lo Is Nothing Then GoTo SafeExit
    If lo.DataBodyRange Is Nothing Then GoTo SafeExit

    'Only respond to changes inside the table body
    Dim inTable As Range
    Set inTable = Intersect(target, lo.DataBodyRange)
    If inTable Is Nothing Then GoTo SafeExit

    'Watched columns (by name, reorder-safe)
    Dim rngWatch As Range
    Set rngWatch = Union( _
        lo.ListColumns("Release Date").DataBodyRange, _
        lo.ListColumns("QB Job #").DataBodyRange, _
        lo.ListColumns("Tool").DataBodyRange, _
        lo.ListColumns("Release Qty").DataBodyRange _
    )

    Dim watch As Range
    Set watch = Intersect(inTable, rngWatch)
    If watch Is Nothing Then GoTo SafeExit

    Dim c As Range
    For Each c In watch.Cells
        Dim rowIndex As Long
        rowIndex = c.Row - lo.DataBodyRange.Row + 1
        If rowIndex < 1 Or rowIndex > lo.ListRows.Count Then GoTo NextCell

        Dim qbJob As String, tool As String
        Dim qty As Variant, relDateVal As Variant

        qbJob = Trim$(CStr(GetTblCell(lo, rowIndex, "QB Job #").value))
        tool = Trim$(CStr(GetTblCell(lo, rowIndex, "Tool").value))
        qty = GetTblCell(lo, rowIndex, "Release Qty").value
        relDateVal = GetTblCell(lo, rowIndex, "Release Date").value

        If qbJob <> vbNullString And tool <> vbNullString And IsNumeric(qty) And qty <> 0 Then

            'Stamp Release Date only if blank
            If Trim$(CStr(relDateVal)) = vbNullString Then
                GetTblCell(lo, rowIndex, "Release Date").value = Date
                relDateVal = Date
            End If

            'Build Release ID if Release Date is valid
            'Build Release ID only if blank (prevents breaking existing allocations)
            If Trim$(CStr(GetTblCell(lo, rowIndex, "Release ID").value)) = vbNullString Then
                If IsDate(relDateVal) Then
                    GetTblCell(lo, rowIndex, "Release ID").value = _
                        "R-" & CleanKey(qbJob) & "-" & Format$(CDate(relDateVal), "yymmdd")
                End If
            End If

        End If

NextCell:
    Next c

SafeExit:
    Application.EnableEvents = True
End Sub

'--- Helpers (reorder-safe) ---

Private Function GetTblCell(ByVal lo As ListObject, ByVal rowIndex As Long, ByVal colName As String) As Range
    Set GetTblCell = lo.DataBodyRange.Cells(rowIndex, lo.ListColumns(colName).Index)
End Function

Private Function CleanKey(ByVal s As String) As String
    s = Replace(s, " ", "")
    s = Replace(s, "/", "-")
    s = Replace(s, "\", "-")
    s = Replace(s, ":", "-")
    s = Replace(s, "|", "-")
    CleanKey = s
End Function



