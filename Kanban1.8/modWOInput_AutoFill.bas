Attribute VB_Name = "modWOInput_AutoFill"
Option Explicit

'========================
' TABLE / SHEET NAMES (your renamed tables)
'========================
Private Const SH_RELEASES As String = "Releases"
Private Const SH_WORKORDERS As String = "Work Orders"

Private Const TBL_RELEASES As String = "tblReleases"
Private Const TBL_WORKORDERS As String = "tblWorkOrders"
Private Const TBL_WO_INPUT As String = "tblWOInput"
Private Const TBL_TOOLS As String = "tblTools"
Private Const COL_TOOLS_TOOL As String = "Tool"

'========================
' WO_Input header cells (your layout)
'========================
Public Const CELL_QBJOB As String = "C2"
Public Const CELL_ORDERTYPE As String = "C3"
Public Const CELL_WODATE As String = "C4"
Public Const CELL_WOPARENT As String = "C5"
Public Const CELL_TERMS As String = "C6"
Public Const CELL_RELEASEID As String = "C7"

'========================
' Releases columns (exact header text)
'========================
Private Const COL_REL_ID As String = "Release ID"
Private Const COL_REL_QBJOB As String = "QB Job #"
Private Const COL_REL_TOOL As String = "Tool"
Private Const COL_REL_SHORT As String = "Short QTY"

'========================
' Work Orders columns (needed for parent/date reuse)
'========================
Private Const COL_WO_PARENT As String = "WO Parent"
Private Const COL_WO_DATE As String = "WO Date"
Private Const COL_WO_QBJOB As String = "QB Job #"
Private Const COL_WO_ORDERTYPE As String = "Order Type"
Private Const COL_WO_STATUS As String = "Status"

Private Const STATUS_CANCELLED As String = "Cancelled"

'========================
' WO_Input table columns (exact header text)
'========================
Private Const COL_IN_TOOL As String = "Tool"
Private Const COL_IN_QTY As String = "WO QTY"
Private Const COL_IN_DUE As String = "Due Date"
Private Const COL_IN_ALT As String = "Alt. #"
Private Const COL_IN_DUEMAN As String = "DueDate_Manual"
'========================
' WO Parent stored counter
'========================
Private Const NAME_WO_NEXTPARENT As String = "WO_NextParent"

'========================
' Core helpers (column-order safe)
'========================
Private Function lo(ByVal sheetName As String, ByVal tableName As String) As ListObject
    Set lo = ThisWorkbook.Worksheets(sheetName).ListObjects(tableName)
End Function

Private Function colIdx(ByVal lo As ListObject, ByVal colName As String) As Long
    Dim want As String: want = UCase$(Trim$(colName))
    Dim lc As ListColumn

    For Each lc In lo.ListColumns
        If UCase$(Trim$(lc.name)) = want Then
            colIdx = lc.Index
            Exit Function
        End If
    Next lc

    Err.Raise 9, "colIdx", "Column not found [" & colName & "] in table [" & lo.name & "] on sheet [" & lo.Parent.name & "]"
End Function

Private Function NzStr(ByVal v As Variant) As String
    If IsError(v) Or IsEmpty(v) Then
        NzStr = ""
    Else
        NzStr = Trim$(CStr(v))
    End If
End Function

Private Function NzDbl(ByVal v As Variant) As Double
    If IsError(v) Or IsEmpty(v) Or v = "" Then
        NzDbl = 0#
    ElseIf IsNumeric(v) Then
        NzDbl = CDbl(v)
    Else
        NzDbl = 0#
    End If
End Function

Private Function NormalizeKey(ByVal s As String) As String
    NormalizeKey = UCase$(Trim$(s))
End Function

'=========================================================
' BACKWARD-COMPAT FUNCTIONS (used by modWOInputPost)
'=========================================================

'Returns FIRST matching worksheet row number in tblReleases (0 if not found)
Public Function FindReleaseRow(ByVal wsRel As Worksheet, ByVal releaseID As String) As Long
    Dim loRel As ListObject
    Set loRel = wsRel.ListObjects(TBL_RELEASES)

    If loRel.DataBodyRange Is Nothing Then
        FindReleaseRow = 0
        Exit Function
    End If

    Dim i As Long, idCol As Long
    idCol = loRel.ListColumns(COL_REL_ID).Index

    For i = 1 To loRel.DataBodyRange.rows.Count
        If NormalizeKey(NzStr(loRel.DataBodyRange.Cells(i, idCol).value)) = NormalizeKey(releaseID) Then
            FindReleaseRow = loRel.DataBodyRange.Cells(i, idCol).Row 'absolute sheet row
            Exit Function
        End If
    Next i

    FindReleaseRow = 0
End Function

Public Function ReleaseTool(ByVal wsRel As Worksheet, ByVal absRow As Long) As String
    ReleaseTool = ReleaseValue(wsRel, absRow, COL_REL_TOOL)
End Function

Public Function ReleaseShortQty(ByVal wsRel As Worksheet, ByVal absRow As Long) As Double
    ReleaseShortQty = NzDbl(ReleaseValue(wsRel, absRow, COL_REL_SHORT))
End Function

Private Function ReleaseValue(ByVal wsRel As Worksheet, ByVal absRow As Long, ByVal headerName As String) As Variant
    Dim loRel As ListObject
    Set loRel = wsRel.ListObjects(TBL_RELEASES)

    If loRel.DataBodyRange Is Nothing Then
        ReleaseValue = ""
        Exit Function
    End If

    Dim relIndex As Long
    relIndex = absRow - loRel.DataBodyRange.Row + 1
    If relIndex < 1 Or relIndex > loRel.DataBodyRange.rows.Count Then
        ReleaseValue = ""
        Exit Function
    End If

    ReleaseValue = loRel.DataBodyRange.Cells(relIndex, loRel.ListColumns(headerName).Index).value
End Function

'=========================================================
' DEFAULTS ON WO_Input
'=========================================================
Public Sub EnsureHeaderDefaults(ByVal wsIn As Worksheet)
    'WO Date default = today (editable)
    If Not IsDate(wsIn.Range(CELL_WODATE).value) Then
        wsIn.Range(CELL_WODATE).value = Date
    End If

    'Terms default = 6 weeks (editable)
    If Not (IsNumeric(wsIn.Range(CELL_TERMS).value) And CLng(wsIn.Range(CELL_TERMS).value) > 0) Then
        wsIn.Range(CELL_TERMS).value = 6
    End If

    'Ensure Tool Master mirror columns in tblWOInput (MIN/MAX/etc.)
    Call EnsureWOInputToolMirrorFormulas(wsIn)

End Sub

'=========================================================
' WO PARENT RULE (QB Job + WO Date + Order Type)
'=========================================================
Private Function ParseParentNumber(ByVal parentText As String) As Long
    Dim t As String
    t = UCase$(Trim$(parentText))
    If Len(t) < 2 Then ParseParentNumber = 0: Exit Function
    If Left$(t, 1) <> "W" Then ParseParentNumber = 0: Exit Function
    t = Mid$(t, 2)
    If IsNumeric(t) Then ParseParentNumber = CLng(t) Else ParseParentNumber = 0
End Function



Private Sub EnsureWOParentCounterInitialized()
    Dim maxN As Long, currentN As Long

    maxN = 0
    maxN = MaxParentInListObject(lo(SH_WORKORDERS, TBL_WORKORDERS))

    Dim loA As ListObject
    Set loA = TryGetListObject("Work Orders_Archive", "tblWorkOrders_Archive")
    If Not loA Is Nothing Then
        Dim aMax As Long
        aMax = MaxParentInListObject(loA)
        If aMax > maxN Then maxN = aMax
    End If

    currentN = GetWorkbookNameLong(NAME_WO_NEXTPARENT, 0)

    'If missing/invalid, or behind what's already in the workbook, advance it.
    If currentN <= maxN Then
        SetWorkbookNameLong NAME_WO_NEXTPARENT, maxN + 1
    ElseIf currentN < 1 Then
        SetWorkbookNameLong NAME_WO_NEXTPARENT, maxN + 1
    End If
End Sub

Private Function MaxParentInListObject(ByVal loWO As ListObject) As Long
    Dim maxN As Long, n As Long, i As Long, cP As Long
    maxN = 0
    If loWO Is Nothing Then Exit Function

    On Error Resume Next
    cP = loWO.ListColumns(COL_WO_PARENT).Index
    On Error GoTo 0
    If cP <= 0 Then Exit Function

    If Not loWO.DataBodyRange Is Nothing Then
        For i = 1 To loWO.DataBodyRange.rows.Count
            n = ParseParentNumber(NzStr(loWO.DataBodyRange.Cells(i, cP).value))
            If n > maxN Then maxN = n
        Next i
    End If

    MaxParentInListObject = maxN
End Function

Private Function TryGetListObject(ByVal sheetName As String, ByVal tableName As String) As ListObject
    On Error Resume Next
    Set TryGetListObject = ThisWorkbook.Worksheets(sheetName).ListObjects(tableName)
    On Error GoTo 0
End Function

Private Function GetWorkbookNameLong(ByVal nameText As String, ByVal defaultValue As Long) As Long
    On Error GoTo Fail
    GetWorkbookNameLong = CLng(Evaluate(ThisWorkbook.names(nameText).refersTo))
    Exit Function
Fail:
    GetWorkbookNameLong = defaultValue
End Function

Private Sub SetWorkbookNameLong(ByVal nameText As String, ByVal value As Long)
    On Error Resume Next
    ThisWorkbook.names(nameText).refersTo = "=" & CLng(value)
    If Err.Number <> 0 Then
        Err.Clear
        ThisWorkbook.names.Add name:=nameText, refersTo:="=" & CLng(value)
    End If
    On Error GoTo 0
End Sub


Private Function NextParentCode(ByVal loWO As ListObject) As String
    'Uses a stored counter (WO_NextParent) so WO Parent numbers never get reused.
    Dim n As Long
    EnsureWOParentCounterInitialized
    n = GetWorkbookNameLong(NAME_WO_NEXTPARENT, 1)
    NextParentCode = "W" & Format$(n, "000")
    SetWorkbookNameLong NAME_WO_NEXTPARENT, n + 1
End Function
Public Function GetOrCreateParent(ByVal qbJob As String, ByVal woDate As Date, ByVal orderType As String) As String
    'Always return a NEW WO Parent when the WO_Input header is blank.
    'If the user wants to add more lines to an existing WO Parent, they can type/paste it into the header.
    Dim loWO As ListObject
    Set loWO = lo(SH_WORKORDERS, TBL_WORKORDERS)
    GetOrCreateParent = NextParentCode(loWO)
End Function
'=========================================================
' MAIN: MULTI-TOOL AUTOFILL FROM RELEASE ID (C7)
' - Reads tblReleases rows where Release ID matches
' - Uses Releases[Short QTY] as the "need" (already netted by your formulas)
' - Fills tblWOInput with multiple lines (skips <= 0)
' - Sets QB Job, Order Type=Kanban, WO Date default today, Terms default 6
' - Sets WO Parent if blank using QB Job + WO Date + Order Type
'=========================================================
Public Sub AutofillFromRelease(ByVal wsIn As Worksheet)

    Dim releaseID As String
    releaseID = NzStr(wsIn.Range(CELL_RELEASEID).value)
    If releaseID = "" Then Exit Sub

    EnsureHeaderDefaults wsIn

    'Always Kanban when using a Release
    wsIn.Range(CELL_ORDERTYPE).value = "Kanban"

    Dim loRel As ListObject
    Set loRel = lo(SH_RELEASES, TBL_RELEASES)

    If loRel.DataBodyRange Is Nothing Then Exit Sub

    Dim idCol As Long, qbCol As Long, toolCol As Long, shortCol As Long
    idCol = colIdx(loRel, COL_REL_ID)
    qbCol = colIdx(loRel, COL_REL_QBJOB)
    toolCol = colIdx(loRel, COL_REL_TOOL)
    shortCol = colIdx(loRel, COL_REL_SHORT)

    'Dictionary: Tool -> total Short QTY (in case a tool appears more than once)
    Dim dict As Object
    Set dict = CreateObject("Scripting.Dictionary")

    Dim firstQBJob As String
    firstQBJob = ""

    Dim i As Long
    For i = 1 To loRel.DataBodyRange.rows.Count
        If NormalizeKey(NzStr(loRel.DataBodyRange.Cells(i, idCol).value)) = NormalizeKey(releaseID) Then

            If firstQBJob = "" Then
                firstQBJob = NzStr(loRel.DataBodyRange.Cells(i, qbCol).value)
            End If

            Dim t As String
            t = NzStr(loRel.DataBodyRange.Cells(i, toolCol).value)

            Dim need As Double
            need = NzDbl(loRel.DataBodyRange.Cells(i, shortCol).value)

            If t <> "" And need > 0 Then
                If dict.Exists(t) Then
                    dict(t) = CDbl(dict(t)) + need
                Else
                    dict.Add t, need
                End If
            End If

        End If
    Next i

    'Fill QB Job if found
    If firstQBJob <> "" Then wsIn.Range(CELL_QBJOB).value = firstQBJob

    'Clear WO_Input lines
    Dim loIn As ListObject
    Set loIn = wsIn.ListObjects(TBL_WO_INPUT)

    If loIn.DataBodyRange Is Nothing Then Exit Sub

    loIn.ListColumns(COL_IN_TOOL).DataBodyRange.ClearContents
    loIn.ListColumns(COL_IN_QTY).DataBodyRange.ClearContents
    loIn.ListColumns(COL_IN_DUE).DataBodyRange.ClearContents
    loIn.ListColumns(COL_IN_ALT).DataBodyRange.ClearContents
    loIn.ListColumns(COL_IN_DUEMAN).DataBodyRange.ClearContents

    'Write tools to input table
    Dim outRow As Long
    outRow = 1

    Dim key As Variant
    For Each key In dict.keys
        If outRow > loIn.DataBodyRange.rows.Count Then Exit For

        loIn.DataBodyRange.Cells(outRow, colIdx(loIn, COL_IN_TOOL)).value = CStr(key)
        loIn.DataBodyRange.Cells(outRow, colIdx(loIn, COL_IN_QTY)).value = CLng(Application.WorksheetFunction.RoundUp(CDbl(dict(key)), 0))

        outRow = outRow + 1
    Next key

    'Create WO Parent if blank
    If NzStr(wsIn.Range(CELL_WOPARENT).value) = "" Then
        Dim d As Date
        d = DateValue(CDate(wsIn.Range(CELL_WODATE).value))
        wsIn.Range(CELL_WOPARENT).value = GetOrCreateParent(NzStr(wsIn.Range(CELL_QBJOB).value), d, NzStr(wsIn.Range(CELL_ORDERTYPE).value))
    End If

End Sub


'========================================================
' Tool Master mirror columns (WO_Input tblWOInput)
'========================================================
Public Sub EnsureWOInputToolMirrorFormulas(Optional ByVal wsIn As Worksheet)
    On Error GoTo SafeExit

    Dim ws As Worksheet
    If wsIn Is Nothing Then
        Set ws = ThisWorkbook.Worksheets("WO_Input")
    Else
        Set ws = wsIn
    End If

    Dim loIn As ListObject
    Set loIn = ws.ListObjects(TBL_WO_INPUT)

    Dim sep As String
    sep = Application.International(xlListSeparator)

    'Columns after DueDate_Manual that should mirror tblTools (exact header text)
    Dim mirrorCols As Variant
    mirrorCols = Array("MIN", "MAX", "In Process", "Inventory", "Milk Run", "Released", "Total In House")

    Dim i As Long, colName As String, f As String
    For i = LBound(mirrorCols) To UBound(mirrorCols)
        colName = CStr(mirrorCols(i))
        If HasListColumn(loIn, colName) Then
            f = ToolMirrorFormula(colName)
            ApplyTableColumnFormula loIn.ListColumns(colName), f
        End If
    Next i

SafeExit:
End Sub

'Reset WO input WITHOUT wiping mirror formulas
Public Sub WOInput_ResetPreserveMirror()
    Dim ws As Worksheet, loIn As ListObject
    Set ws = ThisWorkbook.Worksheets("WO_Input")
    Set loIn = ws.ListObjects(TBL_WO_INPUT)

    If loIn.DataBodyRange Is Nothing Then Exit Sub

    'Clear only user-entry columns
    If HasListColumn(loIn, "Tool") Then loIn.ListColumns("Tool").DataBodyRange.ClearContents
    If HasListColumn(loIn, "WO Qty") Then loIn.ListColumns("WO Qty").DataBodyRange.ClearContents
    If HasListColumn(loIn, "Due Date") Then loIn.ListColumns("Due Date").DataBodyRange.ClearContents
    If HasListColumn(loIn, "Alt. #") Then loIn.ListColumns("Alt. #").DataBodyRange.ClearContents
    If HasListColumn(loIn, "DueDate_Manual") Then loIn.ListColumns("DueDate_Manual").DataBodyRange.ClearContents

    'Re-apply mirror formulas (in case anything wiped them)
    Call EnsureWOInputToolMirrorFormulas(ws)
End Sub


    'Mirror a single column from tblTools into the current row of tblWOInput
    'Example output (semicolon locales): =IFERROR(INDEX(tblTools[MIN];MATCH([@Tool];tblTools[Tool];0));"")
Private Function ToolMirrorFormula(ByVal returnCol As String) As String
    Dim sep As String
    sep = Application.International(xlListSeparator) ' "," or ";"

    ToolMirrorFormula = "=IFERROR(" & _
                        "INDEX(" & TBL_TOOLS & "[" & returnCol & "]" & sep & _
                            "MATCH([@Tool]" & sep & TBL_TOOLS & "[" & COL_TOOLS_TOOL & "]" & sep & "0)" & _
                        ")" & sep & _
                        """" & """" & _
                        ")"
End Function



Private Function HasListColumn(ByVal lo As ListObject, ByVal headerName As String) As Boolean
    On Error Resume Next
    Dim idx As Long
    idx = lo.ListColumns(headerName).Index
    HasListColumn = (Err.Number = 0)
    Err.Clear
    On Error GoTo 0
End Function

Private Sub ApplyTableColumnFormula(ByVal lc As ListColumn, ByVal f As String)
    On Error GoTo SafeExit

    'If table currently has rows, apply to the whole DataBodyRange
    If Not lc.DataBodyRange Is Nothing Then
        lc.DataBodyRange.formula = f
    Else
        'If the table has no rows, we can't apply to a DataBodyRange
        If lc.Parent.ListRows.Count > 0 Then
            lc.Range.Cells(2, 1).formula = f
        End If
    End If

SafeExit:
End Sub

