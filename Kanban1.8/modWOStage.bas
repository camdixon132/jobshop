Attribute VB_Name = "modWOStage"
Option Explicit

    '=== Work Orders Stage Tracking ===
    'This module enforces a detailed Stage workflow on tblWorkOrders:
    '  Material Needs Ordering
    '  Material Ordered
    '  Material Received
    '  Soft Turning (Blades or In-House)
    '  Heat Treat
    '  Hard Turn
    '  Finishing
    '  Done
    '
    'It automatically stamps Stage Date and updates the existing Work Orders [Status]
    'column as a simple lifecycle:
    '  Stage blank  -> Status = "Open"
    '  Stage = Done -> Status = "Closed"
    '  Otherwise    -> Status = "In Process"

    

    Public Const COL_STAGE As String = "Stage"
    Public Const COL_STAGE_DATE As String = "Stage Date"
    Public Const COL_STAGE_NOTES As String = "Stage Notes"
    Public Const COL_OUTSIDE_VENDOR As String = "Outside Vendor"
    Public Const COL_DONE_DISPOSITION As String = "Done Disposition"
    Public Const COL_DONE_DATE As String = "Done Date"

    Public Const COL_STATUS As String = "Status"
    Public Const COL_WOQTY As String = "WO Qty"
    Public Const COL_QTYCOMPLETED As String = "Qty Completed"

    'Set to True if you want to allow marking Stage="Done" with partial completion.
    Public Const ALLOW_PARTIAL_DONE As Boolean = False


    'Main entry point used by the Work Orders sheet's Worksheet_Change handler.
    Public Sub ApplyStageRules_ForTableRow(ByVal lo As ListObject, ByVal listRowIndex As Long)
        On Error GoTo CleanFail

        If lo Is Nothing Then Exit Sub
        If lo.DataBodyRange Is Nothing Then Exit Sub
        If listRowIndex < 1 Or listRowIndex > lo.ListRows.Count Then Exit Sub

        Dim vStage As String
        vStage = Trim$(CStr(GetCell(lo, listRowIndex, COL_STAGE).value))

        'Stamp Stage Date when Stage is set/changed (always stamp on edit)
        If vStage <> "" Then
            GetCell(lo, listRowIndex, COL_STAGE_DATE).value = Date
        Else
            'If Stage cleared, clear stage-related fields (optional; conservative)
            GetCell(lo, listRowIndex, COL_STAGE_DATE).ClearContents
            GetCell(lo, listRowIndex, COL_DONE_DATE).ClearContents
            'Do not clear notes/vendor/disposition automatically (user may want to keep them)
        End If

        'Update lifecycle Status based on Stage
        Dim targetStatus As String
        If vStage = "" Then
            targetStatus = "Open"
        ElseIf LCase$(vStage) = "done" Then
            targetStatus = "Closed"
        Else
            targetStatus = "In Process"
        End If
        GetCell(lo, listRowIndex, COL_STATUS).value = targetStatus

        'Enforce "Done" rules
        If LCase$(vStage) = "done" Then
            Dim woQty As Double, qtyDone As Double
            woQty = CDblNz(GetCell(lo, listRowIndex, COL_WOQTY).value)
            qtyDone = CDblNz(GetCell(lo, listRowIndex, COL_QTYCOMPLETED).value)

            If (Not ALLOW_PARTIAL_DONE) Then
                If woQty > 0 And qtyDone < woQty Then
                    'Auto-complete Qty Completed when marking Stage="Done"
                    qtyDone = woQty
                    GetCell(lo, listRowIndex, COL_QTYCOMPLETED).value = qtyDone
                End If
            End If

            'Stamp Done Date
            GetCell(lo, listRowIndex, COL_DONE_DATE).value = Date

        Else
            'If not done, don't show a stale Done Date
            GetCell(lo, listRowIndex, COL_DONE_DATE).ClearContents
        End If

        Exit Sub

CleanFail:
        'Fail silently to avoid breaking data entry; you can add logging later if desired.
    End Sub

    'Apply lifecycle Status rules if Qty Completed changes while Stage is Done
    Public Sub ApplyDoneCompletionGuard(ByVal lo As ListObject, ByVal listRowIndex As Long)
        On Error GoTo CleanFail
        If lo Is Nothing Then Exit Sub
        If lo.DataBodyRange Is Nothing Then Exit Sub

        Dim vStage As String
        vStage = Trim$(CStr(GetCell(lo, listRowIndex, COL_STAGE).value))
        If LCase$(vStage) <> "done" Then Exit Sub
        If ALLOW_PARTIAL_DONE Then Exit Sub

        Dim woQty As Double, qtyDone As Double
        woQty = CDblNz(GetCell(lo, listRowIndex, COL_WOQTY).value)
        qtyDone = CDblNz(GetCell(lo, listRowIndex, COL_QTYCOMPLETED).value)

        If woQty > 0 And qtyDone < woQty Then
            GetCell(lo, listRowIndex, COL_STAGE).value = "Finishing"
            GetCell(lo, listRowIndex, COL_STATUS).value = "In Process"
            GetCell(lo, listRowIndex, COL_DONE_DATE).ClearContents
            MsgBox "Qty Completed is now less than WO Qty, so this line cannot remain Stage='Done'.", vbExclamation
        End If
        Exit Sub

CleanFail:
    End Sub

    'Helpers
        '=========================================================
    ' History logging
    '=========================================================
    Private Function HasColumn(ByVal lo As ListObject, ByVal colName As String) As Boolean
        On Error GoTo Nope
        Dim tmp As Long
        tmp = lo.ListColumns(colName).Index
        HasColumn = True
        Exit Function
Nope:
        HasColumn = False
    End Function

Private Function GetCell(ByVal lo As ListObject, ByVal listRowIndex As Long, ByVal colName As String) As Range
        Set GetCell = lo.DataBodyRange.Cells(listRowIndex, lo.ListColumns(colName).Index)
    End Function

    Private Function CDblNz(ByVal v As Variant) As Double
        If IsError(v) Then
            CDblNz = 0
        ElseIf IsNumeric(v) Then
            CDblNz = CDbl(v)
        ElseIf Trim$(CStr(v)) = "" Then
            CDblNz = 0
        Else
            CDblNz = 0
        End If
    End Function

