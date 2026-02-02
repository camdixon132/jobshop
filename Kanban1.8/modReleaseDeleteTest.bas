Attribute VB_Name = "modReleaseDeleteTest"
Option Explicit

'TEST ONLY: Hard delete selected Release rows + linked Allocations.
Public Sub HARD_DELETE_Selected_Releases()
    On Error GoTo ErrHandler

    Dim wsRel As Worksheet, wsAlloc As Worksheet
    Dim loRel As ListObject, loAlloc As ListObject

    Set wsRel = ThisWorkbook.Worksheets("Releases")
    Set wsAlloc = ThisWorkbook.Worksheets("Allocations")

    Set loRel = wsRel.ListObjects("tblReleases")
    Set loAlloc = wsAlloc.ListObjects("tblAllocations")

    If loRel.DataBodyRange Is Nothing Then Exit Sub

    Dim sel As Range
    Set sel = Intersect(Selection, loRel.DataBodyRange)
    If sel Is Nothing Then
        MsgBox "Select one or more Release row(s) inside tblReleases first.", vbExclamation
        Exit Sub
    End If

    'Collect Release IDs to delete (unique)
    Dim relDict As Object
    Set relDict = CreateObject("Scripting.Dictionary")

    Dim r As Range, idx As Long, relID As String
    For Each r In sel.rows
        idx = r.Row - loRel.DataBodyRange.Row + 1
        If idx >= 1 And idx <= loRel.DataBodyRange.rows.Count Then
            relID = Trim$(CStr(loRel.DataBodyRange.Cells(idx, loRel.ListColumns("Release ID").Index).value))
            If relID <> "" Then relDict(UCase$(relID)) = True
        End If
    Next r

    If relDict.Count = 0 Then Exit Sub

    If MsgBox("TEST CLEANUP: Permanently delete " & relDict.Count & " Release(s)" & vbCrLf & _
              "AND delete any linked Allocations?" & vbCrLf & vbCrLf & _
              "This cannot be undone.", vbCritical + vbYesNo) <> vbYes Then Exit Sub

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    gIsPosting = True

    '1) Delete allocations for those releases

    Dim aRelCol As Long

    If Not loAlloc.DataBodyRange Is Nothing Then
        aRelCol = loAlloc.ListColumns("Release ID").Index

        Dim i As Long, aRel As String
        For i = loAlloc.DataBodyRange.rows.Count To 1 Step -1
            aRel = Trim$(CStr(loAlloc.DataBodyRange.Cells(i, aRelCol).value))
            If aRel <> "" Then
                If relDict.Exists(UCase$(aRel)) Then
                    loAlloc.ListRows(i).Delete
                End If
            End If
        Next i
    End If


    '3) Delete Releases rows
    Dim relCol As Long: relCol = loRel.ListColumns("Release ID").Index
    Dim k As Long, rid As String
    For k = loRel.DataBodyRange.rows.Count To 1 Step -1
        rid = Trim$(CStr(loRel.DataBodyRange.Cells(k, relCol).value))
        If rid <> "" Then
            If relDict.Exists(UCase$(rid)) Then
                loRel.ListRows(k).Delete
            End If
        End If
    Next k
    
    'Refresh value-based coverage/supply after deleting Allocations + Releases
    Call modEngine.Engine_Run

CleanExit:
    gIsPosting = False
    Application.EnableEvents = True
    Application.ScreenUpdating = True


    Exit Sub

ErrHandler:
    MsgBox "Release delete failed: " & Err.Number & " - " & Err.Description, vbExclamation
    Resume CleanExit
End Sub
