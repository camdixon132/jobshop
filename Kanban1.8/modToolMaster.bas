Attribute VB_Name = "modToolMaster"
Option Explicit

'==========================================================
' Tool Master (tblTools) + Tool type-ahead (substring)
'
' Goals:
' - Maintain a master table of tools (Tool + Description + Min/Max etc.)
' - Add computed columns:
'     In Process, Inventory, Milk Run, Released, Total In House
' - Provide "Google-like" tool entry: typing "26160" can resolve to "P26160WD"
'   by substring match (ignores leading "P"), plus a dropdown list of matches.
'
' Design notes:
' - Schema work is ONE-TIME: ToolMaster_UpgradeSchema
' - Recalc work is explicit: ToolMaster_Recalc (you can hook it into your main recalc later)
' - Avoid using the token "Date" anywhere (project has a Date-token collision in some modules)
'==========================================================

'Sheet/table names
Public Const TM_SH As String = "Tool Master"
Public Const TM_TBL As String = "tblTools"

'Tool table headers (keep stable)
Public Const TM_COL_TOOL As String = "Tool"
Public Const TM_COL_DESC As String = "Description"
Public Const TM_COL_CLASS As String = "Kanban Card Class"
Public Const TM_COL_JOB As String = "JOB NUMBER"
Public Const TM_COL_MIN As String = "MIN"
Public Const TM_COL_MAX As String = "MAX"

Public Const TM_COL_INPROC As String = "In Process"
Public Const TM_COL_INV As String = "Inventory"
Public Const TM_COL_MILK As String = "Milk Run"
Public Const TM_COL_REL As String = "Released"
Public Const TM_COL_TOTAL As String = "Total In House"

'Lists helper (suggestions)
Private Const TM_SUGG_SHEET As String = "Lists"
Private Const TM_SUGG_NM As String = "nmToolSuggestions"
Private Const TM_SUGG_COL As Long = 11 'K
Private Const TM_SUGG_FIRSTROW As Long = 2
Private Const TM_SUGG_MAX As Long = 80

'==========================================================
' One-time schema
'==========================================================

Public Sub ToolMaster_UpgradeSchema()
    Dim prevEvents As Boolean
    prevEvents = Application.EnableEvents

    On Error GoTo CleanFail
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    modGlobals.gIsPosting = True

    Dim ws As Worksheet
    Set ws = EnsureSheet(TM_SH)

    'The current sheet has 2 header rows (row 1 and row 3) and a blank row 2.
    'To create a real Excel table, we normalize it to:
    '  Row 1: headers
    '  Row 2+: data
    NormalizeToolMasterLayout ws

    Dim lastRow As Long
    lastRow = LastUsedRow(ws, 1) 'col A

    If lastRow < 2 Then Err.Raise vbObjectError + 710, , "Tool Master has no tool rows."

    'Ensure headers in A1:F1 exist (based on your current layout)
    ws.Cells(1, 1).value = TM_COL_TOOL
    ws.Cells(1, 2).value = TM_COL_DESC
    ws.Cells(1, 3).value = TM_COL_CLASS
    ws.Cells(1, 4).value = TM_COL_JOB
    ws.Cells(1, 5).value = TM_COL_MIN
    ws.Cells(1, 6).value = TM_COL_MAX

    'Add new headers if missing
    ws.Cells(1, 7).value = TM_COL_INPROC
    ws.Cells(1, 8).value = TM_COL_INV
    ws.Cells(1, 9).value = TM_COL_MILK
    ws.Cells(1, 10).value = TM_COL_REL
    ws.Cells(1, 11).value = TM_COL_TOTAL

    'Build or update tblTools
    Dim lo As ListObject
    Set lo = GetTableIfExists(ws, TM_TBL)

    Dim refRng As Range
    Set refRng = ws.Range(ws.Cells(1, 1), ws.Cells(lastRow, 11))

    If lo Is Nothing Then
        Set lo = ws.ListObjects.Add(xlSrcRange, refRng, , xlYes)
        lo.name = TM_TBL
    Else
        'Resize to include new columns / rows
        lo.Resize refRng
    End If

    'Format numeric columns
    On Error Resume Next
    lo.ListColumns(TM_COL_INPROC).DataBodyRange.NumberFormat = "0.###"
    lo.ListColumns(TM_COL_INV).DataBodyRange.NumberFormat = "0.###"
    lo.ListColumns(TM_COL_MILK).DataBodyRange.NumberFormat = "0.###"
    lo.ListColumns(TM_COL_REL).DataBodyRange.NumberFormat = "0.###"
    lo.ListColumns(TM_COL_TOTAL).DataBodyRange.NumberFormat = "0.###"
    On Error GoTo 0

    'Total in house formula
    EnsureTotalInHouseFormula lo

    'Ensure suggestions helper exists
    EnsureToolSuggestionRange

    MsgBox "Tool Master schema upgrade complete.", vbInformation

CleanExit:
    modGlobals.gIsPosting = False
    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = True
    Exit Sub

CleanFail:
    MsgBox "Tool Master schema upgrade failed: " & Err.Description, vbExclamation
    Resume CleanExit
End Sub

Private Sub NormalizeToolMasterLayout(ByVal ws As Worksheet)
    'If row 2 is blank and row 3 contains alternate headers, move data up.
    Dim a2 As String, a3 As String
    a2 = Trim$(CStr(ws.Cells(2, 1).value))
    a3 = Trim$(CStr(ws.Cells(3, 1).value))

    If a2 = vbNullString And UCase$(a3) = "TOOL#" Then
        Dim lastRow As Long
        lastRow = LastUsedRow(ws, 1)
        If lastRow >= 4 Then
            ws.Range(ws.Cells(4, 1), ws.Cells(lastRow, 6)).Cut Destination:=ws.Cells(2, 1)
            ws.rows(3).ClearContents
        End If
    End If

    'If row 2 is still blank but row 3 isn't the alt header, just remove blank row 2
    If Trim$(CStr(ws.Cells(2, 1).value)) = vbNullString Then
        'only delete if row 3 is not empty tool
        If Trim$(CStr(ws.Cells(3, 1).value)) <> vbNullString Then
            ws.rows(2).Delete
        End If
    End If
End Sub

Private Sub EnsureTotalInHouseFormula(ByVal lo As ListObject)
    Dim cTotal As Long, cIn As Long, cInv As Long, cMilk As Long
    cTotal = ColIndexSafe(lo, TM_COL_TOTAL)
    cIn = ColIndexSafe(lo, TM_COL_INPROC)
    cInv = ColIndexSafe(lo, TM_COL_INV)
    cMilk = ColIndexSafe(lo, TM_COL_MILK)

    If cTotal = 0 Or cIn = 0 Or cInv = 0 Or cMilk = 0 Then Exit Sub
    If lo.DataBodyRange Is Nothing Then Exit Sub

    Dim formulaStr As String
    formulaStr = "=[@[" & TM_COL_INPROC & "]]+[@[" & TM_COL_MILK & "]]+[@[" & TM_COL_INV & "]]"

    On Error Resume Next
    lo.ListColumns(TM_COL_TOTAL).DataBodyRange.formula = formulaStr
    On Error GoTo 0
End Sub

'==========================================================
' Recalc (writes values into tblTools)
'==========================================================

Public Sub ToolMaster_Recalc()
    Dim prevEvents As Boolean
    prevEvents = Application.EnableEvents

    On Error GoTo CleanFail
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    modGlobals.gIsPosting = True

    Dim loTools As ListObject
    Set loTools = GetTableOrError(TM_SH, TM_TBL)

    If loTools.DataBodyRange Is Nothing Then GoTo CleanExit

    'Build dictionaries keyed by normalized tool
    Dim dInProc As Object, dInv As Object, dMilk As Object, dRel As Object
    Set dInProc = CreateObject("Scripting.Dictionary")
    Set dInv = CreateObject("Scripting.Dictionary")
    Set dMilk = CreateObject("Scripting.Dictionary")
    Set dRel = CreateObject("Scripting.Dictionary")

    BuildInProcessDict dInProc
    BuildInventoryDict dInv
    BuildMilkRunDict dMilk
    BuildReleasedDict dRel

    'Write back to tblTools
    Dim cTool As Long, cIn As Long, cInv As Long, cMilk As Long, cRel As Long
    cTool = ColIndexSafe(loTools, TM_COL_TOOL)
    cIn = ColIndexSafe(loTools, TM_COL_INPROC)
    cInv = ColIndexSafe(loTools, TM_COL_INV)
    cMilk = ColIndexSafe(loTools, TM_COL_MILK)
    cRel = ColIndexSafe(loTools, TM_COL_REL)

    Dim r As Long
    For r = 1 To loTools.DataBodyRange.rows.Count
        Dim toolVal As String, k As String
        toolVal = CStr(loTools.DataBodyRange.Cells(r, cTool).value)
        k = NormToolKey(toolVal)

        If cIn > 0 Then loTools.DataBodyRange.Cells(r, cIn).value = DictGetDbl(dInProc, k)
        If cInv > 0 Then loTools.DataBodyRange.Cells(r, cInv).value = DictGetDbl(dInv, k)
        If cMilk > 0 Then loTools.DataBodyRange.Cells(r, cMilk).value = DictGetDbl(dMilk, k)
        If cRel > 0 Then loTools.DataBodyRange.Cells(r, cRel).value = DictGetDbl(dRel, k)
    Next r

    'Total in house formula stays as formula

CleanExit:
    modGlobals.gIsPosting = False
    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = True
    Exit Sub

CleanFail:
    MsgBox "Tool Master recalc failed: " & Err.Description, vbExclamation
    Resume CleanExit
End Sub

Private Sub BuildInProcessDict(ByVal d As Object)
    On Error Resume Next
    Dim loWO As ListObject
    Set loWO = GetTableIfExists(EnsureSheet("Work Orders"), "tblWorkOrders")
    On Error GoTo 0
    If loWO Is Nothing Then Exit Sub
    If loWO.DataBodyRange Is Nothing Then Exit Sub

    Dim cTool As Long, cStatus As Long, cRemain As Long
    cTool = ColIndexSafe(loWO, "Tool")
    cStatus = ColIndexSafe(loWO, "Status")
    cRemain = ColIndexSafe(loWO, "Qty Remaining")
    If cTool = 0 Or cRemain = 0 Then Exit Sub

    Dim r As Long
    For r = 1 To loWO.DataBodyRange.rows.Count
        Dim statusVal As String, toolVal As String, k As String, q As Double
        toolVal = CStr(loWO.DataBodyRange.Cells(r, cTool).value)
        k = NormToolKey(toolVal)
        If k = vbNullString Then GoTo NextR

        statusVal = vbNullString
        If cStatus > 0 Then statusVal = CStr(loWO.DataBodyRange.Cells(r, cStatus).value)

        'Count anything not Closed as in-process
        If UCase$(statusVal) <> "CLOSED" Then
            q = NzDbl(loWO.DataBodyRange.Cells(r, cRemain).value)
            If q <> 0# Then DictAddDbl d, k, q
        End If
NextR:
    Next r
End Sub

Private Sub BuildInventoryDict(ByVal d As Object)
    On Error Resume Next
    Dim loInv As ListObject
    Set loInv = GetTableIfExists(EnsureSheet("Inventory"), "tblInventory")
    On Error GoTo 0
    If loInv Is Nothing Then Exit Sub
    If loInv.DataBodyRange Is Nothing Then Exit Sub

    Dim cTool As Long, cOnHand As Long
    cTool = ColIndexSafe(loInv, "Tool")
    cOnHand = ColIndexSafe(loInv, "On Hand Qty")
    If cTool = 0 Or cOnHand = 0 Then Exit Sub

    Dim r As Long
    For r = 1 To loInv.DataBodyRange.rows.Count
        Dim toolVal As String, k As String, q As Double
        toolVal = CStr(loInv.DataBodyRange.Cells(r, cTool).value)
        k = NormToolKey(toolVal)
        If k = vbNullString Then GoTo NextR
        q = NzDbl(loInv.DataBodyRange.Cells(r, cOnHand).value)
        If q <> 0# Then DictAddDbl d, k, q
NextR:
    Next r
End Sub

Private Sub BuildMilkRunDict(ByVal d As Object)
    'Milk run queued qty by tool
    On Error Resume Next
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets("Milk_Run")
    Dim loMilk As ListObject
    Set loMilk = ws.ListObjects("tblMilkRun")
    On Error GoTo 0
    If loMilk Is Nothing Then Exit Sub
    If loMilk.DataBodyRange Is Nothing Then Exit Sub

    Dim cStatus As Long, cTool As Long, cQty As Long
    cStatus = ColIndexSafe(loMilk, "Status")
    cTool = ColIndexSafe(loMilk, "Tool")
    cQty = ColIndexSafe(loMilk, "Qty")
    If cStatus = 0 Or cTool = 0 Or cQty = 0 Then Exit Sub

    Dim r As Long
    For r = 1 To loMilk.DataBodyRange.rows.Count
        If UCase$(CStr(loMilk.DataBodyRange.Cells(r, cStatus).value)) = "QUEUED" Then
            Dim toolVal As String, k As String, q As Double
            toolVal = CStr(loMilk.DataBodyRange.Cells(r, cTool).value)
            k = NormToolKey(toolVal)
            If k = vbNullString Then GoTo NextR
            q = NzDbl(loMilk.DataBodyRange.Cells(r, cQty).value)
            If q <> 0# Then DictAddDbl d, k, q
        End If
NextR:
    Next r
End Sub

Private Sub BuildReleasedDict(ByVal d As Object)
    'Released demand remaining by tool (OPEN RELEASE QTY, not Short Qty).
    'Counts Release Qty minus Shipped Qty (if present). Coverage/WIP/MR does NOT reduce "Released".
    On Error Resume Next
    Dim loRel As ListObject
    Set loRel = GetTableIfExists(EnsureSheet("Releases"), "tblReleases")
    On Error GoTo 0
    If loRel Is Nothing Then Exit Sub
    If loRel.DataBodyRange Is Nothing Then Exit Sub

    Dim cTool As Long, cRelQty As Long, cShipped As Long
    cTool = ColIndexSafe(loRel, "Tool")
    cRelQty = ColIndexSafe(loRel, "Release Qty")
    cShipped = ColIndexSafe(loRel, "Shipped Qty") 'may be missing in older schemas
    If cTool = 0 Or cRelQty = 0 Then Exit Sub

    Dim r As Long
    For r = 1 To loRel.DataBodyRange.rows.Count
        Dim rq As Double, sq As Double, openQ As Double
        rq = NzDbl(loRel.DataBodyRange.Cells(r, cRelQty).value)
        sq = 0#
        If cShipped > 0 Then sq = NzDbl(loRel.DataBodyRange.Cells(r, cShipped).value)
        openQ = rq - sq
        If openQ < 0# Then openQ = 0#

        If openQ > 0# Then
            Dim toolVal As String, k As String
            toolVal = CStr(loRel.DataBodyRange.Cells(r, cTool).value)
            k = NormToolKey(toolVal)
            If k <> vbNullString Then DictAddDbl d, k, openQ
        End If
    Next r
End Sub

'==========================================================
' Tool "Google-like" entry helper (called by sheet events)
'==========================================================

Public Sub ToolSuggest_ResolveInCell(ByVal targetCell As Range)
    On Error GoTo SafeExit
    If targetCell Is Nothing Then Exit Sub
    If targetCell.Cells.CountLarge <> 1 Then Exit Sub

    Dim typed As String
    typed = Trim$(CStr(targetCell.value))
    If typed = vbNullString Then Exit Sub

    Dim loTools As ListObject
    Set loTools = Nothing
    On Error Resume Next
    Set loTools = GetTableOrError(TM_SH, TM_TBL)
    On Error GoTo SafeExit

    If loTools Is Nothing Then Exit Sub

    Dim matches() As String
    matches = FindToolMatches(loTools, typed, TM_SUGG_MAX)

    If UBound(matches) < 0 Then Exit Sub

    EnsureToolSuggestionRange
    WriteSuggestions matches

    ApplyValidation targetCell

    'If only one match, auto-resolve the cell immediately
    If UBound(matches) = 0 Then
        targetCell.value = matches(0)
    End If

SafeExit:
End Sub

'==========================================================
' Helpers
'==========================================================

Private Function FindToolMatches(ByVal loTools As ListObject, ByVal typed As String, ByVal maxOut As Long) As String()
    Dim res() As String
    ReDim res(-1 To -1)

    Dim cTool As Long
    cTool = ColIndexSafe(loTools, TM_COL_TOOL)
    If cTool = 0 Then
        FindToolMatches = res
        Exit Function
    End If
    If loTools.DataBodyRange Is Nothing Then
        FindToolMatches = res
        Exit Function
    End If

    Dim typedNorm As String
    typedNorm = NormToolKey(typed)

    Dim r As Long, outN As Long
    outN = -1

    For r = 1 To loTools.DataBodyRange.rows.Count
        Dim toolVal As String
        toolVal = CStr(loTools.DataBodyRange.Cells(r, cTool).value)
        If toolVal <> vbNullString Then
            Dim toolNorm As String, toolDigits As String
            toolNorm = UCase$(toolVal)
            toolDigits = toolNorm
            If Left$(toolDigits, 1) = "P" Then toolDigits = Mid$(toolDigits, 2)

            If InStr(1, toolNorm, UCase$(typed), vbTextCompare) > 0 Or _
               InStr(1, toolDigits, typedNorm, vbTextCompare) > 0 Then

                outN = outN + 1
                ReDim Preserve res(0 To outN)
                res(outN) = toolVal

                If outN + 1 >= maxOut Then Exit For
            End If
        End If
    Next r

    FindToolMatches = res
End Function

Private Sub EnsureToolSuggestionRange()
    Dim ws As Worksheet
    Set ws = EnsureSheet(TM_SUGG_SHEET)

    'Header
    ws.Cells(1, TM_SUGG_COL).value = "Tool Suggestions"

    'Named range points to a fixed list area
    Dim rng As Range
    Set rng = ws.Range(ws.Cells(TM_SUGG_FIRSTROW, TM_SUGG_COL), ws.Cells(TM_SUGG_FIRSTROW + TM_SUGG_MAX - 1, TM_SUGG_COL))

    On Error Resume Next
    ThisWorkbook.names(TM_SUGG_NM).Delete
    On Error GoTo 0

    ThisWorkbook.names.Add name:=TM_SUGG_NM, refersTo:=rng
End Sub

Private Sub WriteSuggestions(ByRef matches() As String)
    Dim ws As Worksheet
    Set ws = EnsureSheet(TM_SUGG_SHEET)

    Dim i As Long
    For i = 0 To TM_SUGG_MAX - 1
        ws.Cells(TM_SUGG_FIRSTROW + i, TM_SUGG_COL).value = vbNullString
    Next i

    Dim n As Long
    n = UBound(matches)
    If n < 0 Then Exit Sub

    For i = 0 To n
        ws.Cells(TM_SUGG_FIRSTROW + i, TM_SUGG_COL).value = matches(i)
    Next i
End Sub

Private Sub ApplyValidation(ByVal targetCell As Range)
    On Error Resume Next
    targetCell.Validation.Delete
    On Error GoTo 0

    On Error Resume Next
    targetCell.Validation.Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Operator:=xlBetween, Formula1:="=" & TM_SUGG_NM
    targetCell.Validation.IgnoreBlank = True
    targetCell.Validation.InCellDropdown = True
    On Error GoTo 0
End Sub

Private Function NormToolKey(ByVal s As String) As String
    Dim t As String
    t = UCase$(Trim$(CStr(s)))
    If t = vbNullString Then
        NormToolKey = vbNullString
        Exit Function
    End If

    'Strip leading P for numeric-only search (keeps letters after number intact)
    If Left$(t, 1) = "P" Then t = Mid$(t, 2)

    NormToolKey = t
End Function

Private Sub DictAddDbl(ByVal d As Object, ByVal k As String, ByVal addVal As Double)
    If k = vbNullString Then Exit Sub
    If d.Exists(k) Then
        d(k) = CDbl(d(k)) + addVal
    Else
        d.Add k, addVal
    End If
End Sub

Private Function DictGetDbl(ByVal d As Object, ByVal k As String) As Double
    If k = vbNullString Then
        DictGetDbl = 0#
    ElseIf d.Exists(k) Then
        DictGetDbl = CDbl(d(k))
    Else
        DictGetDbl = 0#
    End If
End Function

Private Function NzDbl(ByVal v As Variant) As Double
    If IsNumeric(v) Then NzDbl = CDbl(v) Else NzDbl = 0#
End Function

Private Function ColIndexSafe(ByVal lo As ListObject, ByVal headerName As String) As Long
    Dim lc As ListColumn
    For Each lc In lo.ListColumns
        If StrComp(CStr(lc.name), headerName, vbTextCompare) = 0 Then
            ColIndexSafe = lc.Index
            Exit Function
        End If
    Next lc
    ColIndexSafe = 0
End Function

Private Function EnsureSheet(ByVal sheetName As String) As Worksheet
    On Error Resume Next
    Set EnsureSheet = ThisWorkbook.Worksheets(sheetName)
    On Error GoTo 0
    If EnsureSheet Is Nothing Then
        Set EnsureSheet = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        EnsureSheet.name = sheetName
    End If
End Function

Private Function GetTableIfExists(ByVal ws As Worksheet, ByVal tblName As String) As ListObject
    On Error Resume Next
    Set GetTableIfExists = ws.ListObjects(tblName)
    On Error GoTo 0
End Function

Private Function GetTableOrError(ByVal sheetName As String, ByVal tblName As String) As ListObject
    Dim ws As Worksheet
    Set ws = EnsureSheet(sheetName)
    Set GetTableOrError = GetTableIfExists(ws, tblName)
    If GetTableOrError Is Nothing Then
        Err.Raise vbObjectError + 711, , "Missing table: " & tblName & " on sheet " & sheetName
    End If
End Function

Private Function LastUsedRow(ByVal ws As Worksheet, ByVal colIdx As Long) As Long
    LastUsedRow = ws.Cells(ws.rows.Count, colIdx).End(xlUp).Row
End Function
