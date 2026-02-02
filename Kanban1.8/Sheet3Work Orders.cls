VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Sheet3"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Option Explicit

'=========================================================
' Work Orders sheet event code (Sheet "Work Orders")
'
' Purpose:
' - When user manually edits Stage or Qty Completed in tblWorkOrders:
'     - Apply stage side-effects via modWOStage
'     - Log stage history via modWOHistory
'
' Notes:
' - This DOES NOT depend on Forms dropdowns.
' - Menu/button based bulk stage changes should ALSO log history by calling
'   modWOHistory.LogStageChange (recommended) or by adding a call inside
'   modWOStage.ApplyStageRules_ForTableRow.
'=========================================================

Private Const TBL_WORKORDERS As String = "tblWorkOrders"

Private Sub Worksheet_Change(ByVal target As Range)
    On Error GoTo SafeExit

    If Application.EnableEvents = False Then Exit Sub

    'Avoid firing while posting/automation is running
    On Error Resume Next
    If modGlobals.gIsPosting Then Exit Sub
    On Error GoTo SafeExit

    Dim lo As ListObject
    Set lo = Me.ListObjects(TBL_WORKORDERS)
    If lo Is Nothing Then Exit Sub
    If lo.DataBodyRange Is Nothing Then Exit Sub

    Dim rngStage As Range, rngQtyDone As Range
    Set rngStage = GetTableColumnDataBody(lo, modWOStage.COL_STAGE)
    Set rngQtyDone = GetTableColumnDataBody(lo, modWOStage.COL_QTYCOMPLETED)

    Dim hitStage As Range, hitQty As Range
    If Not rngStage Is Nothing Then Set hitStage = Intersect(target, rngStage)
    If Not rngQtyDone Is Nothing Then Set hitQty = Intersect(target, rngQtyDone)

    If hitStage Is Nothing And hitQty Is Nothing Then Exit Sub

    Application.EnableEvents = False

    'Handle Stage edits
    If Not hitStage Is Nothing Then
        Dim c As Range, idx As Long
        For Each c In hitStage.Cells
            idx = c.Row - lo.DataBodyRange.Row + 1
            If idx >= 1 And idx <= lo.ListRows.Count Then
                modWOStage.ApplyStageRules_ForTableRow lo, idx

                'Log history (new stage + timestamp)
                modWOHistory.LogStageChange lo, idx, "ManualEdit"
            End If
        Next c
    End If

    'Handle Qty Completed edits (Done guard)
    If Not hitQty Is Nothing Then
        Dim q As Range, idx2 As Long
        For Each q In hitQty.Cells
            idx2 = q.Row - lo.DataBodyRange.Row + 1
            If idx2 >= 1 And idx2 <= lo.ListRows.Count Then
                modWOStage.ApplyDoneCompletionGuard lo, idx2
                'Optional: do not log history here; stage history logs on stage changes
            End If
        Next q
    End If

SafeExit:
    Application.EnableEvents = True
End Sub

Private Function GetTableColumnDataBody(ByVal lo As ListObject, ByVal colName As String) As Range
    On Error GoTo Nope
    Dim lc As ListColumn
    Set lc = lo.ListColumns(colName)
    If lc.DataBodyRange Is Nothing Then GoTo Nope
    Set GetTableColumnDataBody = lc.DataBodyRange
    Exit Function
Nope:
    Set GetTableColumnDataBody = Nothing
End Function

