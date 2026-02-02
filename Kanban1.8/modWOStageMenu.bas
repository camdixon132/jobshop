Attribute VB_Name = "modWOStageMenu"
Option Explicit

'=========================================================================
' WO Stage Picker Menu (button-driven, reliable)
'
' UX:
' 1) Select one or more cells/rows inside tblWorkOrders on "Work Orders"
' 2) Click a button on the headers assigned to ShowWOStageMenu
' 3) Click a stage in the popup menu -> applied immediately to all selected rows
' 4) Logs to WO History via modWOHistory.LogStageChange
'
' Dependencies:
' - Sheet: "Work Orders"
' - Table: tblWorkOrders
' - Column: "Stage"
' - Stage list: named range lstWOStages OR fallback Lists!D2:D9
' - Rules: modWOStage.ApplyStageRules_ForTableRow(lo, rowIndex)
'=========================================================================

Private Const SHEET_WORKORDERS As String = "Work Orders"
Private Const SHEET_LISTS As String = "Lists"
Private Const TBL_WORKORDERS As String = "tblWorkOrders"
Private Const COL_STAGE As String = "Stage"

Private Const MENU_NAME As String = "WOStageMenu"

Private mSelectedRowIdx As Object 'Scripting.Dictionary

Public Sub ShowWOStageMenu()
    On Error GoTo Fail

    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets(SHEET_WORKORDERS)

    If Not ActiveSheet Is ws Then ws.Activate

    CaptureSelectedRows ws
    If mSelectedRowIdx Is Nothing Or mSelectedRowIdx.Count = 0 Then
        MsgBox "Select one or more cells inside the Work Orders table first.", vbExclamation
        Exit Sub
    End If

    DeleteExistingMenu

    Dim cB As CommandBar
    Set cB = Application.CommandBars.Add(name:=MENU_NAME, Position:=msoBarPopup, Temporary:=True)

    Dim stages As Collection
    Set stages = GetStageList()

    Dim s As Variant
    For Each s In stages
        Dim btn As CommandBarButton
        Set btn = cB.Controls.Add(Type:=msoControlButton)
        btn.Caption = CStr(s)
        btn.OnAction = "WOStageMenu_Click"
    Next s

    cB.ShowPopup
    Exit Sub

Fail:
    MsgBox "Stage menu failed: " & Err.Description, vbExclamation
End Sub

Public Sub WOStageMenu_Click()
    On Error GoTo Fail

    Dim stageText As String
    stageText = Application.CommandBars.ActionControl.Caption
    If stageText = "" Then Exit Sub

    If mSelectedRowIdx Is Nothing Or mSelectedRowIdx.Count = 0 Then
        MsgBox "No rows were captured. Select rows in Work Orders and try again.", vbExclamation
        Exit Sub
    End If

    Dim ws As Worksheet, lo As ListObject
    Set ws = ThisWorkbook.Worksheets(SHEET_WORKORDERS)
    Set lo = ws.ListObjects(TBL_WORKORDERS)
    If lo.DataBodyRange Is Nothing Then Exit Sub

    Application.EnableEvents = False

    Dim k As Variant, i As Long
    For Each k In mSelectedRowIdx.keys
        i = CLng(k)

        lo.DataBodyRange.Cells(i, lo.ListColumns(COL_STAGE).Index).value = stageText

        'Rules + side effects
        modWOStage.ApplyStageRules_ForTableRow lo, i

        'History
        modWOHistory.LogStageChange lo, i, "StageMenu"
    Next k

    Application.EnableEvents = True

    Set mSelectedRowIdx = Nothing
    Exit Sub

Fail:
    Application.EnableEvents = True
    MsgBox "Apply stage failed: " & Err.Description, vbExclamation
End Sub

'---------------- Helpers ----------------

Private Sub CaptureSelectedRows(ByVal ws As Worksheet)
    On Error GoTo CleanFail

    Dim lo As ListObject
    Set lo = ws.ListObjects(TBL_WORKORDERS)
    If lo.DataBodyRange Is Nothing Then Exit Sub

    Dim hit As Range
    Set hit = Intersect(Selection, lo.DataBodyRange)
    If hit Is Nothing Then Exit Sub

    Dim dict As Object
    Set dict = CreateObject("Scripting.Dictionary")

    Dim c As Range, idx As Long
    For Each c In hit.Cells
        idx = c.Row - lo.DataBodyRange.Row + 1
        If idx >= 1 And idx <= lo.ListRows.Count Then dict(CStr(idx)) = True
    Next c

    Set mSelectedRowIdx = dict
    Exit Sub

CleanFail:
End Sub

Private Function GetStageList() As Collection
    Dim col As New Collection
    On Error GoTo Fallback

    'Prefer named range if it exists
    Dim nm As name
    Set nm = ThisWorkbook.names("lstWOStages")

    Dim rng As Range
    Set rng = nm.RefersToRange

    Dim cell As Range
    For Each cell In rng.Cells
        If Trim$(CStr(cell.value)) <> "" Then col.Add CStr(cell.value)
    Next cell

    If col.Count = 0 Then GoTo Fallback
    Set GetStageList = col
    Exit Function

Fallback:
    'Fallback to Lists!D2:D9
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets(SHEET_LISTS)

    Dim rng2 As Range
    Set rng2 = ws.Range("$D$2:$D$9")

    Dim c2 As Range
    For Each c2 In rng2.Cells
        If Trim$(CStr(c2.value)) <> "" Then col.Add CStr(c2.value)
    Next c2

    If col.Count = 0 Then
        col.Add "Material Needs Ordering"
        col.Add "Material Ordered"
        col.Add "Material Received"
        col.Add "Soft Turning"
        col.Add "Heat Treat"
        col.Add "Hard Turn"
        col.Add "Finishing"
        col.Add "Done"
    End If

    Set GetStageList = col
End Function

Private Sub DeleteExistingMenu()
    On Error Resume Next
    Application.CommandBars(MENU_NAME).Delete
    On Error GoTo 0
End Sub
