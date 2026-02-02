Attribute VB_Name = "modWOInputPost"
Option Explicit

'========================
' SHEET / TABLE NAMES
'========================
Public Const INPUT_SHEET As String = "WO_Input"
Public Const INPUT_TABLE As String = "tblWOInput"

Public Const WO_SHEET As String = "Work Orders"
Public Const WO_TABLE As String = "tblWorkOrders"

Public Const REL_SHEET As String = "Releases"
Public Const REL_TABLE As String = "tblReleases"

Public Const ALLOC_SHEET As String = "Allocations"
Public Const ALLOC_TABLE As String = "tblAllocations"

'========================
' TABLE HELPERS (REORDER-SAFE + GOOD ERROR MESSAGE)
'========================
Private Function ColIndexSafe(lo As ListObject, ByVal colName As String) As Long
    Dim want As String: want = UCase$(Trim$(colName))
    Dim lc As ListColumn

    For Each lc In lo.ListColumns
        If UCase$(Trim$(lc.name)) = want Then
            ColIndexSafe = lc.Index
            Exit Function
        End If
    Next lc

    Dim msg As String
    msg = "Column not found: [" & colName & "]" & vbCrLf & _
          "Table: " & lo.name & " (Sheet: " & lo.Parent.name & ")" & vbCrLf & vbCrLf & _
          "Existing headers:" & vbCrLf

    For Each lc In lo.ListColumns
        msg = msg & " - [" & lc.name & "]" & vbCrLf
    Next lc

    Err.Raise vbObjectError + 913, "ColIndexSafe", msg
End Function

Private Function HasColumn(lo As ListObject, ByVal colName As String) As Boolean
    Dim want As String: want = UCase$(Trim$(colName))
    Dim lc As ListColumn
    For Each lc In lo.ListColumns
        If UCase$(Trim$(lc.name)) = want Then
            HasColumn = True
            Exit Function
        End If
    Next lc
    HasColumn = False
End Function

Private Function CellInRow(lo As ListObject, lr As ListRow, ByVal colName As String) As Range
    Set CellInRow = lr.Range.Cells(1, ColIndexSafe(lo, colName))
End Function

'========================
' MAX LINE # FOR A WO PARENT
'========================
Private Function MaxLineForParent(loWO As ListObject, parentCode As String) As Long
    Dim i As Long, maxLine As Long
    Dim pCol As Long, lCol As Long

    maxLine = 0
    If loWO.DataBodyRange Is Nothing Then
        MaxLineForParent = 0
        Exit Function
    End If

    pCol = ColIndexSafe(loWO, "WO Parent")
    lCol = ColIndexSafe(loWO, "Line #")

    For i = 1 To loWO.DataBodyRange.rows.Count
        If CStr(loWO.DataBodyRange.Cells(i, pCol).value) = parentCode Then
            If IsNumeric(loWO.DataBodyRange.Cells(i, lCol).value) Then
                If CLng(loWO.DataBodyRange.Cells(i, lCol).value) > maxLine Then
                    maxLine = CLng(loWO.DataBodyRange.Cells(i, lCol).value)
                End If
            End If
        End If
    Next i

    MaxLineForParent = maxLine
End Function

'========================
' BUILD TOOL->SHORTQTY MAP FOR A RELEASE (MULTI-TOOL SAFE)
'========================
Private Function BuildReleaseNeedMap(ByVal releaseID As String, ByVal loRel As ListObject) As Object
    Dim need As Object
    Set need = CreateObject("Scripting.Dictionary") 'key=UCase(tool), value=Double short qty

    If loRel.DataBodyRange Is Nothing Then
        Set BuildReleaseNeedMap = need
        Exit Function
    End If

    Dim idCol As Long, toolCol As Long, shortCol As Long
    idCol = ColIndexSafe(loRel, "Release ID")
    toolCol = ColIndexSafe(loRel, "Tool")
    shortCol = ColIndexSafe(loRel, "Short QTY")

    Dim i As Long, rid As String, tool As String, sQty As Double, key As String
    For i = 1 To loRel.DataBodyRange.rows.Count
        rid = Trim$(CStr(loRel.DataBodyRange.Cells(i, idCol).value))
        If StrComp(rid, releaseID, vbTextCompare) = 0 Then
            tool = Trim$(CStr(loRel.DataBodyRange.Cells(i, toolCol).value))
            If tool <> "" Then
                key = UCase$(tool)
                If IsNumeric(loRel.DataBodyRange.Cells(i, shortCol).value) Then
                    sQty = CDbl(loRel.DataBodyRange.Cells(i, shortCol).value)
                Else
                    sQty = 0
                End If

                'If duplicate tool rows exist, keep the largest short qty (or you can sumyour call)
                If need.Exists(key) Then
                    If sQty > CDbl(need(key)) Then need(key) = sQty
                Else
                    need.Add key, sQty
                End If
            End If
        End If
    Next i

    Set BuildReleaseNeedMap = need
End Function

'========================
' MAIN POST MACRO
'========================
Public Sub PostWOInput_ToWorkOrders()
    On Error GoTo ErrHandler

    Dim wsIn As Worksheet: Set wsIn = ThisWorkbook.Worksheets(INPUT_SHEET)
    Dim wsWO As Worksheet: Set wsWO = ThisWorkbook.Worksheets(WO_SHEET)
    Dim wsRel As Worksheet: Set wsRel = ThisWorkbook.Worksheets(REL_SHEET)
    Dim wsAlloc As Worksheet: Set wsAlloc = ThisWorkbook.Worksheets(ALLOC_SHEET)

    Dim loIn As ListObject: Set loIn = wsIn.ListObjects(INPUT_TABLE)
    Dim loWO As ListObject: Set loWO = wsWO.ListObjects(WO_TABLE)
    Dim loRel As ListObject: Set loRel = wsRel.ListObjects(REL_TABLE)
    Dim loAlloc As ListObject: Set loAlloc = wsAlloc.ListObjects(ALLOC_TABLE)

    '========================
    ' HEADER VALUES
    '========================
    Dim qbJob As String
    Dim orderType As String
    Dim releaseID As String
    Dim woDate As Date
    Dim termsWeeks As Long
    Dim parentCode As String

    qbJob = Trim$(CStr(wsIn.Range("C2").value))
    orderType = Trim$(CStr(wsIn.Range("C3").value))
    releaseID = Trim$(CStr(wsIn.Range("C7").value))

    If qbJob = "" Then
        MsgBox "QB Job # is required.", vbExclamation
        Exit Sub
    End If

    If orderType = "" Then
        MsgBox "Order Type is required.", vbExclamation
        Exit Sub
    End If

    ' WO DATE (AUTO DEFAULT)
    If IsDate(wsIn.Range("C4").value) Then
        woDate = DateValue(wsIn.Range("C4").value)
    Else
        woDate = Date
        wsIn.Range("C4").value = woDate
    End If

    ' TERMS DEFAULT = 6 WEEKS
    If IsNumeric(wsIn.Range("C6").value) And CLng(wsIn.Range("C6").value) > 0 Then
        termsWeeks = CLng(wsIn.Range("C6").value)
    Else
        termsWeeks = 6
        wsIn.Range("C6").value = termsWeeks
    End If

    ' WO PARENT (AUTO CREATED ON INPUT PAGE)
    parentCode = Trim$(CStr(wsIn.Range("C5").value))
    If parentCode = "" Then
        parentCode = modWOInput_AutoFill.GetOrCreateParent(qbJob, woDate, orderType)
        wsIn.Range("C5").value = parentCode
    End If

    'Lock events during posting
    gIsPosting = True
    Application.EnableEvents = False
    Application.ScreenUpdating = False

    
    'Pre-compute next WO line number for this parent (speed)
    Dim nextLineNum As Long
    nextLineNum = MaxLineForParent(loWO, parentCode)
'========================
    ' RELEASE NEED MAP (IF USED)
    '========================
    Dim need As Object
    Set need = Nothing

    If releaseID <> "" Then
        Set need = BuildReleaseNeedMap(releaseID, loRel)

        If need.Count = 0 Then
            MsgBox "Release ID not found (or has no tools): " & releaseID, vbExclamation
            GoTo CleanExit
        End If
    End If

    '========================
    ' POST EACH INPUT LINE
    '========================
    Dim lrIn As ListRow
    Dim posted As Long
    posted = 0

    For Each lrIn In loIn.ListRows

        Dim toolVal As String
        Dim qtyVal As Variant

        toolVal = Trim$(CStr(CellInRow(loIn, lrIn, "Tool").value))
        qtyVal = CellInRow(loIn, lrIn, "WO Qty").value

        If toolVal = "" And (IsEmpty(qtyVal) Or qtyVal = "") Then GoTo NextInputLine

        If toolVal = "" Then
            MsgBox "Missing Tool.", vbExclamation
            GoTo CleanExit
        End If

        If Not IsNumeric(qtyVal) Or CLng(qtyVal) <= 0 Then
            MsgBox "WO Qty must be a positive number.", vbExclamation
            GoTo CleanExit
        End If

        Dim relShortQty As Double
        relShortQty = 0

        If releaseID <> "" Then
            Dim key As String: key = UCase$(toolVal)

            If Not need.Exists(key) Then
                MsgBox "Tool [" & toolVal & "] is not part of Release [" & releaseID & "].", vbExclamation
                GoTo CleanExit
            End If

            relShortQty = CDbl(need(key))
        End If

        '========================
        ' CREATE WO ROW
        '========================
        Dim newWO As ListRow
        Set newWO = loWO.ListRows.Add

        nextLineNum = nextLineNum + 1

        CellInRow(loWO, newWO, "WO Parent").value = parentCode
        CellInRow(loWO, newWO, "Line #").value = nextLineNum
        CellInRow(loWO, newWO, "WO").value = parentCode & "-" & Format$(nextLineNum, "00")
        CellInRow(loWO, newWO, "Tool").value = toolVal
        CellInRow(loWO, newWO, "WO Qty").value = CLng(qtyVal)
        CellInRow(loWO, newWO, "Status").value = "Open"
        CellInRow(loWO, newWO, "Order Type").value = orderType
        CellInRow(loWO, newWO, "WO Date").value = woDate
        CellInRow(loWO, newWO, "Due Date").value = CellInRow(loIn, lrIn, "Due Date").value
        CellInRow(loWO, newWO, "Alt. #").value = CellInRow(loIn, lrIn, "Alt. #").value
        CellInRow(loWO, newWO, "QB Job #").value = qbJob

        'Only write Terms (Weeks) if that column exists (your locked columns list doesn't include it)
        If HasColumn(loWO, "Terms (Weeks)") Then
            CellInRow(loWO, newWO, "Terms (Weeks)").value = termsWeeks
        End If

        '========================
        ' CREATE ALLOCATION
        '========================
        If releaseID <> "" Then
            Dim allocQty As Double
            allocQty = Application.WorksheetFunction.Min(CDbl(qtyVal), CDbl(relShortQty))

            If allocQty > 0 Then
                Dim newAlloc As ListRow
                Set newAlloc = loAlloc.ListRows.Add

                CellInRow(loAlloc, newAlloc, "Release ID").value = releaseID
                CellInRow(loAlloc, newAlloc, "WO").value = CellInRow(loWO, newWO, "WO").value
                CellInRow(loAlloc, newAlloc, "Tool").value = toolVal
                CellInRow(loAlloc, newAlloc, "Alloc Qty").value = allocQty
                CellInRow(loAlloc, newAlloc, "Alloc Date").value = Date
                CellInRow(loAlloc, newAlloc, "Notes").value = ""

                'Reduce remaining short qty so multiple lines can't over-allocate the same tool
                Dim k2 As String: k2 = UCase$(toolVal)
                need(k2) = Application.WorksheetFunction.Max(0, CDbl(need(k2)) - allocQty)
            End If
        End If

        posted = posted + 1

NextInputLine:
    Next lrIn

    If posted = 0 Then
        MsgBox "No valid WO lines to post.", vbInformation
        GoTo CleanExit
    End If

    '========================
    ' CLEAR INPUT ROWS
    '========================
    If HasColumn(loIn, "Tool") Then loIn.ListColumns("Tool").DataBodyRange.ClearContents
    If HasColumn(loIn, "WO Qty") Then loIn.ListColumns("WO Qty").DataBodyRange.ClearContents
    If HasColumn(loIn, "Due Date") Then loIn.ListColumns("Due Date").DataBodyRange.ClearContents
    If HasColumn(loIn, "Alt. #") Then loIn.ListColumns("Alt. #").DataBodyRange.ClearContents
    If HasColumn(loIn, "DueDate_Manual") Then loIn.ListColumns("DueDate_Manual").DataBodyRange.ClearContents
    
    '========================
    ' CLEAR HEADER FIELDS (reset form)
    '========================
    With wsIn   'or whatever your WO_Input sheet variable is named
        .Range(modWOInput_AutoFill.CELL_RELEASEID).ClearContents
        .Range(modWOInput_AutoFill.CELL_QBJOB).ClearContents
        .Range(modWOInput_AutoFill.CELL_WOPARENT).ClearContents
    End With

'Put default header values back (date/terms/etc.)
Call modWOInput_AutoFill.EnsureHeaderDefaults(wsIn)


    'Refresh value-based coverage/supply after posting
    Call modEngine.Engine_Run

    MsgBox "Posted " & posted & " Work Order line(s).", vbInformation

CleanExit:
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    gIsPosting = False
    Exit Sub

ErrHandler:
    'Make sure Excel isn't left broken after an error
    Dim msg As String
    msg = "PostWOInput_ToWorkOrders error " & Err.Number & ":" & vbCrLf & Err.Description
    Resume CleanExit
End Sub


