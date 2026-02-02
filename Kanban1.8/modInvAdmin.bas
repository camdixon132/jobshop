Attribute VB_Name = "modInvAdmin"
Option Explicit

'======================================================================================
' ADMIN MAINTENANCE:
' Delete Inventory line(s) and remove linked INV allocations, then run the engine.
'
' Why this exists:
' - The current engine does not automatically "unallocate due to supply shrinking" when an inventory
'   line is manually deleted. So INV allocations can remain even when the inventory is gone.
'
' What this macro does:
' - Deletes selected row(s) from tblInvMaster
' - For each deleted inv row, reduces tblAllocations rows where WO="INV" and Tool matches,
'   by up to the deleted inventory Qty (bottom-up), deleting rows or reducing Alloc Qty as needed.
' - Runs modEngine.Engine_Run
'
' SAFETY:
' - Intended for admin use only.
'======================================================================================

Public Sub Inv_AdminDeleteSelectedInvLines()
    Dim prevEvents As Boolean, prevUpdate As Boolean
    prevEvents = Application.EnableEvents
    prevUpdate = Application.ScreenUpdating

    On Error GoTo CleanFail
    Application.EnableEvents = False
    Application.ScreenUpdating = False

    Dim loInv As ListObject, loAlloc As ListObject
    Set loInv = GetTableByName("tblInvMaster")
    Set loAlloc = GetTableByName("tblAllocations")

    If loInv Is Nothing Or loAlloc Is Nothing Then
        MsgBox "Missing required table(s): tblInvMaster and/or tblAllocations.", vbCritical
        GoTo CleanExit
    End If
    If loInv.DataBodyRange Is Nothing Then
        MsgBox "tblInvMaster has no rows.", vbInformation
        GoTo CleanExit
    End If

    Dim sel As Range, hit As Range
    Set sel = Selection
    Set hit = Intersect(sel, loInv.DataBodyRange)
    If hit Is Nothing Then
        MsgBox "Select one or more cells inside tblInvMaster (Inventory) rows, then run again.", vbExclamation
        GoTo CleanExit
    End If

    'Collect unique inventory row indices affected by selection
    Dim rowsDict As Object
    Set rowsDict = CreateObject("Scripting.Dictionary")

    Dim area As Range, c As Range
    For Each area In hit.Areas
        For Each c In area.Cells
            Dim idx As Long
            idx = c.Row - loInv.DataBodyRange.Row + 1
            If idx >= 1 And idx <= loInv.DataBodyRange.rows.Count Then
                If Not rowsDict.Exists(CStr(idx)) Then rowsDict.Add CStr(idx), idx
            End If
        Next c
    Next area

    If rowsDict.Count = 0 Then GoTo CleanExit

    'Column indices
    Dim cTool As Long, cQty As Long
    cTool = ColIndexAny(loInv, "Tool", "Tool #")
    cQty = ColIndexSafe(loInv, "Qty")
    If cTool = 0 Or cQty = 0 Then
        MsgBox "tblInvMaster is missing required columns (Tool, Qty).", vbCritical
        GoTo CleanExit
    End If

    'Build a summary for confirmation and also a per-tool removal tally
    Dim perToolRemove As Object
    Set perToolRemove = CreateObject("Scripting.Dictionary")

    Dim k As Variant, invIdx As Long
    Dim toolNo As String, q As Double
    Dim summary As String
    summary = "You are about to DELETE " & rowsDict.Count & " inventory line(s)." & vbCrLf & vbCrLf & _
              "This will also REDUCE INV allocations (tblAllocations where WO = ""INV"") by up to the deleted Qty for each Tool." & vbCrLf & vbCrLf & _
              "Lines:" & vbCrLf

    For Each k In rowsDict.keys
        invIdx = CLng(rowsDict(k))
        toolNo = Trim$(CStr(loInv.DataBodyRange.Cells(invIdx, cTool).value))
        q = CDbl(val(loInv.DataBodyRange.Cells(invIdx, cQty).value))

        summary = summary & " - Tool " & toolNo & " | Qty " & q & vbCrLf

        If Len(toolNo) > 0 And q > 0 Then
            If perToolRemove.Exists(toolNo) Then
                perToolRemove(toolNo) = CDbl(perToolRemove(toolNo)) + q
            Else
                perToolRemove.Add toolNo, q
            End If
        End If
    Next k

    Dim resp As VbMsgBoxResult
    resp = MsgBox(summary & vbCrLf & "Proceed?", vbCritical Or vbYesNo, "ADMIN: Delete Inventory Lines")
    If resp <> vbYes Then GoTo CleanExit

    'Delete inventory rows bottom-up
    Dim idxList() As Long
    idxList = DictValuesToLongArray(rowsDict)
    QuickSortLong idxList, LBound(idxList), UBound(idxList)

    Dim i As Long
    For i = UBound(idxList) To LBound(idxList) Step -1
        loInv.ListRows(idxList(i)).Delete
    Next i

    'Reduce INV allocations per tool
    For Each k In perToolRemove.keys
        Call ReduceInvAllocationsForTool(loAlloc, CStr(k), CDbl(perToolRemove(k)))
    Next k

    'Re-run engine to refresh coverage/supply
    modEngine.Engine_Run

    MsgBox "Done. Inventory line(s) deleted and linked INV allocations reduced. Engine recalculated.", vbInformation

CleanExit:
    Application.ScreenUpdating = prevUpdate
    Application.EnableEvents = prevEvents
    Exit Sub

CleanFail:
    MsgBox "Inv_AdminDeleteSelectedInvLines failed: " & Err.Number & " - " & Err.Description, vbCritical
    Resume CleanExit
End Sub


'======================================================================================
' Allocation reduction: reduce tblAllocations rows where WO="INV" and Tool matches
'======================================================================================

Private Sub ReduceInvAllocationsForTool(ByVal loAlloc As ListObject, ByVal toolNo As String, ByVal qtyToRemove As Double)
    If qtyToRemove <= 0 Then Exit Sub
    If loAlloc Is Nothing Then Exit Sub
    If loAlloc.DataBodyRange Is Nothing Then Exit Sub

    Dim cWO As Long, cTool As Long, cQty As Long
    cWO = ColIndexAny(loAlloc, "WO", "WO #")
    cTool = ColIndexAny(loAlloc, "Tool", "Tool #")
    cQty = ColIndexSafe(loAlloc, "Alloc Qty")

    If cWO = 0 Or cTool = 0 Or cQty = 0 Then
        Err.Raise 5, , "tblAllocations is missing required columns (WO, Tool, Alloc Qty)."
    End If

    Dim r As Long, q As Double
    'Bottom-up so deletes are safe
    For r = loAlloc.DataBodyRange.rows.Count To 1 Step -1
        If qtyToRemove <= 0 Then Exit For

        If Trim$(CStr(loAlloc.DataBodyRange.Cells(r, cWO).value)) = "INV" _
           And Trim$(CStr(loAlloc.DataBodyRange.Cells(r, cTool).value)) = toolNo Then

            q = CDbl(val(loAlloc.DataBodyRange.Cells(r, cQty).value))
            If q <= 0 Then
                loAlloc.ListRows(r).Delete
            ElseIf q <= qtyToRemove + 0.0000001 Then
                qtyToRemove = qtyToRemove - q
                loAlloc.ListRows(r).Delete
            Else
                loAlloc.DataBodyRange.Cells(r, cQty).value = q - qtyToRemove
                qtyToRemove = 0
                Exit For
            End If
        End If
    Next r
End Sub


'======================================================================================
' Utilities
'======================================================================================

Private Function GetTableByName(ByVal tableName As String) As ListObject
    Dim ws As Worksheet, lo As ListObject
    For Each ws In ThisWorkbook.Worksheets
        For Each lo In ws.ListObjects
            If StrComp(lo.name, tableName, vbTextCompare) = 0 Then
                Set GetTableByName = lo
                Exit Function
            End If
        Next lo
    Next ws
    Set GetTableByName = Nothing
End Function

Private Function ColIndexSafe(ByVal lo As ListObject, ByVal colName As String) As Long
    On Error Resume Next
    ColIndexSafe = lo.ListColumns(colName).Index
    On Error GoTo 0
End Function

Private Function ColIndexAny(ByVal lo As ListObject, ByVal colA As String, ByVal colB As String) As Long
    ColIndexAny = ColIndexSafe(lo, colA)
    If ColIndexAny = 0 Then ColIndexAny = ColIndexSafe(lo, colB)
End Function

Private Function DictValuesToLongArray(ByVal d As Object) As Long()
    Dim arr() As Long
    ReDim arr(0 To d.Count - 1) As Long

    Dim i As Long, k As Variant
    i = 0
    For Each k In d.keys
        arr(i) = CLng(d(k))
        i = i + 1
    Next k

    DictValuesToLongArray = arr
End Function

Private Sub QuickSortLong(ByRef arr() As Long, ByVal lo As Long, ByVal hi As Long)
    Dim i As Long, j As Long, pivot As Long, tmp As Long
    i = lo
    j = hi
    pivot = arr((lo + hi) \ 2)
    Do While i <= j
        Do While arr(i) < pivot
            i = i + 1
        Loop
        Do While arr(j) > pivot
            j = j - 1
        Loop
        If i <= j Then
            tmp = arr(i)
            arr(i) = arr(j)
            arr(j) = tmp
            i = i + 1
            j = j - 1
        End If
    Loop
    If lo < j Then QuickSortLong arr, lo, j
    If i < hi Then QuickSortLong arr, i, hi
End Sub
