Attribute VB_Name = "modWODelete"
Option Explicit

Public Sub HARD_DELETE_Selected_WOs()
    On Error GoTo ErrHandler

    Dim wsWO As Worksheet, wsAlloc As Worksheet
    Dim loWO As ListObject, loAlloc As ListObject

    Set wsWO = ThisWorkbook.Worksheets("Work Orders")
    Set wsAlloc = ThisWorkbook.Worksheets("Allocations")

    Set loWO = wsWO.ListObjects("tblWorkOrders")
    Set loAlloc = wsAlloc.ListObjects("tblAllocations")

    If loWO.DataBodyRange Is Nothing Then Exit Sub

    Dim sel As Range
    Set sel = Intersect(Selection, loWO.DataBodyRange)
    If sel Is Nothing Then
        MsgBox "Select one or more Work Order rows first.", vbExclamation
        Exit Sub
    End If

    'Collect WO's to delete (unique)
    Dim dict As Object
    Set dict = CreateObject("Scripting.Dictionary")

    Dim r As Range, idx As Long, woNum As String
    For Each r In sel.rows
        idx = r.Row - loWO.DataBodyRange.Row + 1
        If idx >= 1 And idx <= loWO.DataBodyRange.rows.Count Then
            woNum = Trim$(CStr(loWO.DataBodyRange.Cells(idx, loWO.ListColumns("WO").Index).value))
            If woNum <> "" Then dict(UCase$(woNum)) = True
        End If
    Next r

    If dict.Count = 0 Then Exit Sub

    If MsgBox("Permanently delete " & dict.Count & " Work Order line(s) AND any linked allocations?" & vbCrLf & _
              "(TEST CLEANUP ONLY)", vbCritical + vbYesNo) <> vbYes Then Exit Sub

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    gIsPosting = True

    '-----------------------
    ' Delete allocations first (if any)
    '-----------------------
    If Not loAlloc.DataBodyRange Is Nothing Then
        Dim woColA As Long
        woColA = loAlloc.ListColumns("WO").Index

        Dim i As Long
        For i = loAlloc.DataBodyRange.rows.Count To 1 Step -1
            woNum = Trim$(CStr(loAlloc.DataBodyRange.Cells(i, woColA).value))
            If woNum <> "" Then
                If dict.Exists(UCase$(woNum)) Then
                    loAlloc.ListRows(i).Delete
                End If
            End If
        Next i
    End If

    '-----------------------
    ' Delete WO rows
    '-----------------------
    Dim woColW As Long
    woColW = loWO.ListColumns("WO").Index

    Dim j As Long
    For j = loWO.DataBodyRange.rows.Count To 1 Step -1
        woNum = Trim$(CStr(loWO.DataBodyRange.Cells(j, woColW).value))
        If woNum <> "" Then
            If dict.Exists(UCase$(woNum)) Then
                loWO.ListRows(j).Delete
            End If
        End If
    Next j

CleanExit:
    gIsPosting = False
    Application.EnableEvents = True
    Application.ScreenUpdating = True

    'Refresh all value-based coverage/supply after deletes
Call modEngine.Engine_Run


    Exit Sub

ErrHandler:
    MsgBox "Delete failed: " & Err.Number & " - " & Err.Description, vbExclamation
    Resume CleanExit
End Sub


