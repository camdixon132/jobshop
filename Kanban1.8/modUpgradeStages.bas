Attribute VB_Name = "modUpgradeStages"
    Option Explicit

    '=== One-time upgrade macro ===
    'Creates/updates:
    ' - Lists: WO stages list + Done Disposition list (and named ranges)
    ' - Work Orders table: adds Stage columns if missing
    ' - Data validation dropdowns for Stage and Done Disposition

    Public Sub Upgrade_AddWOStageTracking()
        On Error GoTo Fail

        Dim wsLists As Worksheet, wsWO As Worksheet
        Dim loWO As ListObject

        Set wsLists = ThisWorkbook.Worksheets("Lists")
        Set wsWO = ThisWorkbook.Worksheets("Work Orders")
        Set loWO = wsWO.ListObjects("tblWorkOrders")

        Application.ScreenUpdating = False
        Application.EnableEvents = False

        '1) Ensure Lists area exists
        EnsureListsBlocks wsLists

        '2) Ensure table columns exist on Work Orders
        EnsureWOColumns loWO

        '3) Apply data validation
        ApplyWOValidation loWO

        Application.EnableEvents = True
        Application.ScreenUpdating = True

        MsgBox "Upgrade complete: Stage tracking added to tblWorkOrders.", vbInformation
        Exit Sub

Fail:
        Application.EnableEvents = True
        Application.ScreenUpdating = True
        MsgBox "Upgrade failed: " & Err.Description, vbExclamation
    End Sub

    Private Sub EnsureListsBlocks(ByVal ws As Worksheet)
        'We place blocks starting at D1 and H1 to avoid your existing lists in A:B.
        Dim stageHeaderCell As Range, dispHeaderCell As Range
        Set stageHeaderCell = ws.Range("D1")
        Set dispHeaderCell = ws.Range("H1")

        'Stages block
        stageHeaderCell.value = "WO_Stages"
        Dim stages As Variant
        stages = Array( _
            "Material Needs Ordering", _
            "Material Ordered", _
            "Material Received", _
            "Soft Turning (Blades or In-House)", _
            "Heat Treat", _
            "Hard Turn", _
            "Finishing", _
            "Done" _
        )

        Dim i As Long
        For i = LBound(stages) To UBound(stages)
            ws.Range("D2").Offset(i, 0).value = stages(i)
        Next i

        'Done Disposition block
        dispHeaderCell.value = "DoneDisposition"
        Dim disp As Variant
        disp = Array("UPS NDA", "Milk Run", "Inventory")
        For i = LBound(disp) To UBound(disp)
            ws.Range("H2").Offset(i, 0).value = disp(i)
        Next i

        'Create/Update named ranges for Data Validation
        'Use RefersTo in R1C1-style absolute refs.
        ThisWorkbook.names.Add name:="lstWOStages", refersTo:="=" & ws.name & "!$D$2:$D$9"
        ThisWorkbook.names.Add name:="lstDoneDisposition", refersTo:="=" & ws.name & "!$H$2:$H$4"
    End Sub

    Private Sub EnsureWOColumns(ByVal lo As ListObject)
        'Add columns at end if missing
        EnsureColumn lo, modWOStage.COL_STAGE
        EnsureColumn lo, modWOStage.COL_STAGE_DATE
        EnsureColumn lo, modWOStage.COL_STAGE_NOTES
        EnsureColumn lo, modWOStage.COL_OUTSIDE_VENDOR
        EnsureColumn lo, modWOStage.COL_DONE_DISPOSITION
        EnsureColumn lo, modWOStage.COL_DONE_DATE

        'Date formats
        lo.ListColumns(modWOStage.COL_STAGE_DATE).DataBodyRange.NumberFormat = "m/d/yyyy"
        lo.ListColumns(modWOStage.COL_DONE_DATE).DataBodyRange.NumberFormat = "m/d/yyyy"
    End Sub

    Private Sub EnsureColumn(ByVal lo As ListObject, ByVal colName As String)
        If ColumnExists(lo, colName) Then Exit Sub
        lo.ListColumns.Add.name = colName
    End Sub

    Private Function ColumnExists(ByVal lo As ListObject, ByVal colName As String) As Boolean
        On Error GoTo Nope
        Dim tmp As Long
        tmp = lo.ListColumns(colName).Index
        ColumnExists = True
        Exit Function
Nope:
        ColumnExists = False
    End Function

    Private Sub ApplyWOValidation(ByVal lo As ListObject)
        'Stage dropdown
        With lo.ListColumns(modWOStage.COL_STAGE).DataBodyRange.Validation
            .Delete
            .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Operator:=xlBetween, Formula1:="=lstWOStages"
            .IgnoreBlank = True
            .InCellDropdown = True
            .ShowError = True
            .ErrorTitle = "Invalid Stage"
            .ErrorMessage = "Pick a Stage from the dropdown."
        End With

        'Done Disposition dropdown
        With lo.ListColumns(modWOStage.COL_DONE_DISPOSITION).DataBodyRange.Validation
            .Delete
            .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Operator:=xlBetween, Formula1:="=lstDoneDisposition"
            .IgnoreBlank = True
            .InCellDropdown = True
            .ShowError = True
            .ErrorTitle = "Invalid Disposition"
            .ErrorMessage = "Pick: UPS NDA, Milk Run, or Inventory."
        End With
    End Sub
