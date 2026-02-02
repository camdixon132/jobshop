Attribute VB_Name = "modWoView"
Option Explicit

'==========================================================
' modWoView (REVISED)
' Purpose: View-page convenience macros that DO NOT write
' directly to tblWorkOrders. All WO creation/appending is
' routed through WO_Input + PostWOInput_ToWorkOrders.
'
' Keeps the original public macro names so existing buttons
' don't break.
'==========================================================

'----------------------------------------------------------
' Macro: New Work Order (multi-line)
' Old behavior: directly appended rows into tblWorkOrders.
' New behavior: prepares WO_Input with N blank input lines.
'----------------------------------------------------------
Public Sub NewWorkOrder_MultiLine()
    On Error GoTo ErrHandler

    Dim nLines As Variant
    nLines = Application.InputBox("How many lines for this NEW Work Order?", "New Work Order", 1, Type:=1)
    If nLines = False Then Exit Sub
    If CLng(nLines) < 1 Or CLng(nLines) > 99 Then
        MsgBox "Enter a number from 1 to 99.", vbExclamation
        Exit Sub
    End If

    Dim wsIn As Worksheet
    Set wsIn = ThisWorkbook.Worksheets(modWOInputPost.INPUT_SHEET)

    Application.ScreenUpdating = False
    Application.EnableEvents = False

    'Clear input + keep defaults
    modWOInputButtons.Reset_WO_Input
    modWOInput_AutoFill.EnsureHeaderDefaults wsIn

    'Ensure enough blank rows exist in tblWOInput
    Dim loIn As ListObject
    Set loIn = wsIn.ListObjects(modWOInputPost.INPUT_TABLE)
    EnsureInputRowCount loIn, CLng(nLines)

    'Go to first Tool cell
    wsIn.Activate
    If Not loIn.DataBodyRange Is Nothing Then
        loIn.ListColumns("Tool").DataBodyRange.Cells(1, 1).Select
    Else
        wsIn.Range("A1").Select
    End If

CleanExit:
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    Exit Sub

ErrHandler:
    MsgBox "NewWorkOrder_MultiLine error: " & Err.Description, vbExclamation
    Resume CleanExit
End Sub

'----------------------------------------------------------
' Macro: Add lines to selected parent
' Old behavior: directly appended rows into tblWorkOrders.
' New behavior: reads selected WO Parent and preps WO_Input
' to post additional lines under that same parent (C5).
'----------------------------------------------------------
Public Sub AddLines_ToSelectedParent()
    On Error GoTo ErrHandler

    Dim wsWO As Worksheet
    Set wsWO = ThisWorkbook.Worksheets(modWOInputPost.WO_SHEET)

    Dim loWO As ListObject
    Set loWO = wsWO.ListObjects(modWOInputPost.WO_TABLE)

    If loWO.DataBodyRange Is Nothing Then
        MsgBox "No work orders yet.", vbInformation
        Exit Sub
    End If

    Dim hit As Range
    Set hit = Intersect(ActiveCell, loWO.DataBodyRange)
    If hit Is Nothing Then
        MsgBox "Click a cell inside the Work Orders table first.", vbExclamation
        Exit Sub
    End If

    Dim rowIndex As Long
    rowIndex = hit.Row - loWO.DataBodyRange.Row + 1

    Dim parentCode As String
    parentCode = CStr(loWO.DataBodyRange.Cells(rowIndex, loWO.ListColumns("WO Parent").Index).value)
    If Trim$(parentCode) = "" Then
        MsgBox "Selected row has no WO Parent.", vbExclamation
        Exit Sub
    End If

    Dim addN As Variant
    addN = Application.InputBox("How many NEW lines to add under " & parentCode & "?", "Add WO Lines", 1, Type:=1)
    If addN = False Then Exit Sub
    If CLng(addN) < 1 Or CLng(addN) > 99 Then
        MsgBox "Enter a number from 1 to 99.", vbExclamation
        Exit Sub
    End If

    Dim wsIn As Worksheet
    Set wsIn = ThisWorkbook.Worksheets(modWOInputPost.INPUT_SHEET)

    Application.ScreenUpdating = False
    Application.EnableEvents = False

    'Start from a clean input page
    modWOInputButtons.Reset_WO_Input

    'Prefill header values from selected WO row when available
    wsIn.Range(modWOInput_AutoFill.CELL_WOPARENT).value = parentCode

    If HasColumn(loWO, "QB Job #") Then
        wsIn.Range(modWOInput_AutoFill.CELL_QBJOB).value = _
            loWO.DataBodyRange.Cells(rowIndex, loWO.ListColumns("QB Job #").Index).value
    End If

    If HasColumn(loWO, "Order Type") Then
        wsIn.Range(modWOInput_AutoFill.CELL_ORDERTYPE).value = _
            loWO.DataBodyRange.Cells(rowIndex, loWO.ListColumns("Order Type").Index).value
    End If

    If HasColumn(loWO, "WO Date") Then
        wsIn.Range(modWOInput_AutoFill.CELL_WODATE).value = _
            loWO.DataBodyRange.Cells(rowIndex, loWO.ListColumns("WO Date").Index).value
    End If

    'Release ID stays blank by default; user can choose one if desired
    wsIn.Range(modWOInput_AutoFill.CELL_RELEASEID).ClearContents

    modWOInput_AutoFill.EnsureHeaderDefaults wsIn

    'Ensure enough blank rows exist in tblWOInput
    Dim loIn As ListObject
    Set loIn = wsIn.ListObjects(modWOInputPost.INPUT_TABLE)
    EnsureInputRowCount loIn, CLng(addN)

    'Go to first Tool cell
    wsIn.Activate
    If Not loIn.DataBodyRange Is Nothing Then
        loIn.ListColumns("Tool").DataBodyRange.Cells(1, 1).Select
    End If

CleanExit:
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    Exit Sub

ErrHandler:
    MsgBox "AddLines_ToSelectedParent error: " & Err.Description, vbExclamation
    Resume CleanExit
End Sub

'----------------------------------------------------------
' Optional helper: delete selected WO rows (button wrapper)
'----------------------------------------------------------
Public Sub DeleteSelectedWorkOrders()
    modWODelete.HARD_DELETE_Selected_WOs
End Sub

'========================
' Helpers
'========================
Private Sub EnsureInputRowCount(ByVal lo As ListObject, ByVal desiredRows As Long)
    Dim currentRows As Long
    If lo.DataBodyRange Is Nothing Then
        currentRows = 0
    Else
        currentRows = lo.DataBodyRange.rows.Count
    End If

    Do While currentRows < desiredRows
        lo.ListRows.Add
        currentRows = currentRows + 1
    Loop
End Sub

Private Function HasColumn(ByVal lo As ListObject, ByVal headerName As String) As Boolean
    On Error GoTo Nope
    Dim lc As ListColumn
    Set lc = lo.ListColumns(headerName)
    HasColumn = True
    Exit Function
Nope:
    HasColumn = False
End Function
