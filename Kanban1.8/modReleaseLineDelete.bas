Attribute VB_Name = "modReleaseLineDelete"
Option Explicit

Public Sub HARD_DELETE_Selected_Release_Lines()
    Dim wsRel As Worksheet, wsAlloc As Worksheet
    Dim loRel As ListObject, loAlloc As ListObject
    Dim rng As Range, c As Range
    Dim dict As Object: Set dict = CreateObject("Scripting.Dictionary")

    Set wsRel = ThisWorkbook.Worksheets("Releases")
    Set wsAlloc = ThisWorkbook.Worksheets("Allocations")
    Set loRel = wsRel.ListObjects("tblReleases")
    Set loAlloc = wsAlloc.ListObjects("tblAllocations")

    If loRel.DataBodyRange Is Nothing Then
        MsgBox "tblReleases is empty.", vbInformation
        Exit Sub
    End If

    Set rng = Intersect(Selection, loRel.DataBodyRange)
    If rng Is Nothing Then
        MsgBox "Select one or more cells inside tblReleases first.", vbExclamation
        Exit Sub
    End If

    'Columns we need in Releases
    Dim cRelID As Long, cTool As Long, cKey As Long
    cRelID = ColIndexSafe(loRel, "Release ID")
    cTool = ColIndexSafe(loRel, "Tool")
    cKey = ColIndexSafe(loRel, "RelToolKey") 'optional but preferred

    If cRelID = 0 Or cTool = 0 Then
        MsgBox "tblReleases must have columns 'Release ID' and 'Tool'.", vbCritical
        Exit Sub
    End If

    'Collect selected release line keys (prefer RelToolKey, fallback to ReleaseID|Tool)
    Dim rowIdx As Long, key As String
    For Each c In rng.Cells
        rowIdx = c.Row - loRel.HeaderRowRange.Row
        If rowIdx >= 1 And rowIdx <= loRel.ListRows.Count Then
            If cKey > 0 Then
                key = Trim$(CStr(loRel.DataBodyRange.Cells(rowIdx, cKey).value))
            Else
                key = Trim$(CStr(loRel.DataBodyRange.Cells(rowIdx, cRelID).value)) & "|" & _
                      Trim$(CStr(loRel.DataBodyRange.Cells(rowIdx, cTool).value))
            End If
            If Len(key) > 0 Then dict(key) = True
        End If
    Next c

    If dict.Count = 0 Then
        MsgBox "No valid release lines found in selection.", vbExclamation
        Exit Sub
    End If

    If MsgBox("Hard delete the selected release line(s) AND any linked allocations?", _
              vbQuestion + vbYesNo, "Confirm") <> vbYes Then Exit Sub

    Application.EnableEvents = False
    Application.ScreenUpdating = False

    'Delete matching allocation rows
    If Not loAlloc.DataBodyRange Is Nothing Then
        Dim aRelID As Long, aTool As Long, aKey As Long
        aRelID = ColIndexSafe(loAlloc, "Release ID")
        aTool = ColIndexSafe(loAlloc, "Tool")
        aKey = ColIndexSafe(loAlloc, "RelToolKey") 'optional

        Dim i As Long, k As String
        For i = loAlloc.ListRows.Count To 1 Step -1
            If aKey > 0 Then
                k = Trim$(CStr(loAlloc.DataBodyRange.Cells(i, aKey).value))
            Else
                k = Trim$(CStr(loAlloc.DataBodyRange.Cells(i, aRelID).value)) & "|" & _
                    Trim$(CStr(loAlloc.DataBodyRange.Cells(i, aTool).value))
            End If
            If Len(k) > 0 Then
                If dict.Exists(k) Then loAlloc.ListRows(i).Delete
            End If
        Next i
    End If

    'Delete selected release lines only
    Dim j As Long, rk As String
    For j = loRel.ListRows.Count To 1 Step -1
        If cKey > 0 Then
            rk = Trim$(CStr(loRel.DataBodyRange.Cells(j, cKey).value))
        Else
            rk = Trim$(CStr(loRel.DataBodyRange.Cells(j, cRelID).value)) & "|" & _
                 Trim$(CStr(loRel.DataBodyRange.Cells(j, cTool).value))
        End If
        If Len(rk) > 0 Then
            If dict.Exists(rk) Then loRel.ListRows(j).Delete
        End If
    Next j

    'Refresh value-based outputs
    Call modEngine.Engine_Run

CleanUp:
    Application.EnableEvents = True
    Application.ScreenUpdating = True

    MsgBox "Deleted " & dict.Count & " release line(s).", vbInformation
End Sub

Private Function ColIndexSafe(ByVal lo As ListObject, ByVal headerName As String) As Long
    On Error GoTo Fail
    ColIndexSafe = lo.ListColumns(headerName).Index
    Exit Function
Fail:
    ColIndexSafe = 0
End Function


