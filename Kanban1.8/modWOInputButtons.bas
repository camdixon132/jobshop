Attribute VB_Name = "modWOInputButtons"
Option Explicit

Public Sub Reset_WO_Input()
    Dim prevEvents As Boolean, prevUpdate As Boolean
    prevEvents = Application.EnableEvents
    prevUpdate = Application.ScreenUpdating

    On Error GoTo CleanFail
    Application.EnableEvents = False
    Application.ScreenUpdating = False

    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets("WO_Input")

    'Clear header fields (keep defaults)
    ws.Range("C2").ClearContents   'QB Job #
    ws.Range("C3").ClearContents   'Order Type
    ws.Range("C5").ClearContents   'WO Parent
    ws.Range("C7").ClearContents   'Release ID (optional)

    'Defaults
    ws.Range("C4").value = VBA.Date  'WO Date defaults to today (editable)
    ws.Range("C6").value = 6         'Terms defaults to 6 weeks

    'Clear input table rows
    Dim lo As ListObject
    Set lo = ws.ListObjects("tblWOInput")

    If Not lo.DataBodyRange Is Nothing Then
        lo.ListColumns("Tool").DataBodyRange.ClearContents
        lo.ListColumns("WO Qty").DataBodyRange.ClearContents
        lo.ListColumns("Due Date").DataBodyRange.ClearContents
        lo.ListColumns("Alt. #").DataBodyRange.ClearContents
        lo.ListColumns("DueDate_Manual").DataBodyRange.ClearContents
    End If

CleanExit:
    Application.ScreenUpdating = prevUpdate
    Application.EnableEvents = prevEvents
    Exit Sub

CleanFail:
    'Restore Excel state even if something errors
    Resume CleanExit
End Sub


