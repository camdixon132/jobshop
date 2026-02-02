Attribute VB_Name = "modFinishShip_Common"
Option Explicit

'==========================================================
' Common helpers + shared constants for Finish/Ship (Option B)
'==========================================================

'--- Core sheets/tables
Public Const FS_SH_WORKORDERS          As String = "Work Orders"
Public Const FS_SH_RELEASES            As String = "Releases"
Public Const FS_SH_ALLOC               As String = "Allocations"
Public Const FS_SH_INVENTORY           As String = "Inventory"

Public Const FS_TBL_WORKORDERS         As String = "tblWorkOrders"
Public Const FS_TBL_RELEASES           As String = "tblReleases"
Public Const FS_TBL_ALLOC              As String = "tblAllocations"
Public Const FS_TBL_INVENTORY          As String = "tblInvMaster"

'--- New sheets/tables
Public Const FS_SH_FLOW                As String = "WOFlow"
Public Const FS_TBL_FLOW               As String = "tblWOFlow"

Public Const FS_SH_FINISHSHIP          As String = "Finish_Ship"
Public Const FS_TBL_FINISHSHIP         As String = "tblFinishShip"

'--- Archive sheets/tables
Public Const FS_SH_WO_ARCH             As String = "Work Orders_Archive"
Public Const FS_TBL_WO_ARCH            As String = "tblWorkOrders_Archive"

Public Const FS_SH_REL_ARCH            As String = "Releases_Archive"
Public Const FS_TBL_REL_ARCH           As String = "tblReleases_Archive"

'--- Special WO code used for inventory allocations
Public Const FS_INV_WO_CODE            As String = "INV"

'--- Work Orders columns
Public Const FS_COL_WO_WONUM           As String = "WO"
Public Const FS_COL_WO_TOOL            As String = "Tool"
Public Const FS_COL_WO_QTY             As String = "WO Qty"
Public Const FS_COL_WO_QTYCOMP         As String = "Qty Completed"
Public Const FS_COL_WO_STAGE           As String = "Stage"

'--- Releases columns
Public Const FS_COL_R_RELID            As String = "Release ID"
Public Const FS_COL_R_TOOL             As String = "Tool"
Public Const FS_COL_R_QTY              As String = "Release Qty"
Public Const FS_COL_R_SHIPPEDQTY       As String = "Shipped Qty"
Public Const FS_COL_R_SHIPSTATUS       As String = "Ship Status"

'--- Allocations columns
Public Const FS_COL_A_RELID            As String = "Release ID"
Public Const FS_COL_A_WO               As String = "WO"
Public Const FS_COL_A_TOOL             As String = "Tool"
Public Const FS_COL_A_QTY              As String = "Alloc Qty"
Public Const FS_COL_A_DATE             As String = "Alloc Date"
Public Const FS_COL_A_NOTES            As String = "Notes"
Public Const FS_COL_A_RELKEY           As String = "RelToolKey"

'--- Inventory columns
Public Const FS_COL_I_TOOL             As String = "Tool"
Public Const FS_COL_I_ONHAND           As String = "On Hand"
Public Const FS_COL_I_NOTES            As String = "Notes"

'--- Flow columns
Public Const FS_COL_F_TS               As String = "Timestamp"
Public Const FS_COL_F_USER             As String = "User"
Public Const FS_COL_F_WO               As String = "WO"
Public Const FS_COL_F_TOOL             As String = "Tool"
Public Const FS_COL_F_EVENT            As String = "Event"
Public Const FS_COL_F_METHOD           As String = "Method"
Public Const FS_COL_F_RELID            As String = "Release ID"
Public Const FS_COL_F_QTY              As String = "Qty"
Public Const FS_COL_F_NOTES            As String = "Notes"

'--- Finish/Ship staging columns
Public Const FS_COL_FS_WO              As String = "WO"
Public Const FS_COL_FS_TOOL            As String = "Tool"
Public Const FS_COL_FS_WOQTY           As String = "WO Qty"
Public Const FS_COL_FS_QTYCOMP         As String = "Qty Completed"
Public Const FS_COL_FS_READY           As String = "Qty Ready Now"
Public Const FS_COL_FS_UPS             As String = "UPS NDA Qty"
Public Const FS_COL_FS_MILK            As String = "Milk Run Qty"
Public Const FS_COL_FS_INV             As String = "Inventory Qty"
Public Const FS_COL_FS_HOLD            As String = "Hold Qty"
Public Const FS_COL_FS_NOTES           As String = "Notes"

'--- Flow events/methods
Public Const FS_FLOW_EVENT_SHIP        As String = "Ship"
Public Const FS_FLOW_EVENT_INV         As String = "Inventory"
Public Const FS_FLOW_METHOD_UPS        As String = "UPS NDA"
Public Const FS_FLOW_METHOD_MILK       As String = "Milk Run"

'==========================================================
' Generic helpers (Public so other modules can call them)
'==========================================================

Public Function FS_GetTableOrError(ByVal sheetName As String, ByVal tableName As String) As ListObject
    Dim ws As Worksheet
    On Error GoTo Fail
    Set ws = ThisWorkbook.Worksheets(sheetName)
    Set FS_GetTableOrError = ws.ListObjects(tableName)
    Exit Function
Fail:
    Err.Raise vbObjectError + 731, "FinishShip", "Missing required table: " & tableName & " on sheet '" & sheetName & "'."
End Function

Public Function FS_EnsureSheet(ByVal sheetName As String) As Worksheet
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(sheetName)
    On Error GoTo 0

    If ws Is Nothing Then
        Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        ws.name = sheetName
    End If

    Set FS_EnsureSheet = ws
End Function

Public Function FS_GetTableIfExists(ByVal ws As Worksheet, ByVal tableName As String) As ListObject
    On Error GoTo Nope
    Set FS_GetTableIfExists = ws.ListObjects(tableName)
    Exit Function
Nope:
    Set FS_GetTableIfExists = Nothing
End Function

Public Sub FS_EnsureColumn(ByVal lo As ListObject, ByVal headerName As String)
    If FS_ColIndexSafe(lo, headerName) > 0 Then Exit Sub
    lo.ListColumns.Add.name = headerName
End Sub

Public Function FS_ColIndex(ByVal lo As ListObject, ByVal headerName As String) As Long
    FS_ColIndex = lo.ListColumns(headerName).Index
End Function

Public Function FS_ColIndexSafe(ByVal lo As ListObject, ByVal headerName As String) As Long
    On Error GoTo Fail
    FS_ColIndexSafe = lo.ListColumns(headerName).Index
    Exit Function
Fail:
    FS_ColIndexSafe = 0
End Function

Public Function FS_NzDbl(ByVal v As Variant) As Double
    If IsError(v) Then
        FS_NzDbl = 0#
    ElseIf IsNumeric(v) Then
        FS_NzDbl = CDbl(v)
    ElseIf Len(Trim$(CStr(v))) = 0 Then
        FS_NzDbl = 0#
    Else
        FS_NzDbl = 0#
    End If
End Function

Public Sub FS_ClearTableData(ByVal lo As ListObject)
    If lo Is Nothing Then Exit Sub
    If lo.DataBodyRange Is Nothing Then Exit Sub
    lo.DataBodyRange.Delete
End Sub

Public Sub FS_Put(ByVal lr As ListRow, ByVal headerName As String, ByVal v As Variant)
    Dim idx As Long
    idx = lr.Parent.ListColumns(headerName).Index
    lr.Range.Cells(1, idx).value = v
End Sub

Public Sub FS_PutFormula(ByVal lr As ListRow, ByVal headerName As String, ByVal f As String)
    Dim idx As Long
    idx = lr.Parent.ListColumns(headerName).Index
    lr.Range.Cells(1, idx).formula = f
End Sub

Public Function FS_SelectedTableRowIndices(ByVal lo As ListObject) As Collection
    Dim result As Collection
    Dim sel As Range
    Dim intersectRange As Range
    Dim area As Range
    Dim rr As Range
    Dim idx As Long

    Set result = New Collection

    On Error Resume Next
    Set sel = Selection
    On Error GoTo 0

    If sel Is Nothing Then
        Set FS_SelectedTableRowIndices = result
        Exit Function
    End If

    Set intersectRange = Intersect(sel, lo.DataBodyRange)
    If intersectRange Is Nothing Then
        Set FS_SelectedTableRowIndices = result
        Exit Function
    End If

    For Each area In intersectRange.Areas
        For Each rr In area.rows
            idx = rr.Row - lo.DataBodyRange.Row + 1
            On Error Resume Next
            result.Add idx, CStr(idx)
            On Error GoTo 0
        Next rr
    Next area

    Set FS_SelectedTableRowIndices = result
End Function

Public Function FS_FindWorkOrderRow(ByVal loWO As ListObject, ByVal woNum As String, ByVal toolNo As String) As Long
    Dim cWO As Long, cTool As Long, r As Long

    FS_FindWorkOrderRow = 0
    If loWO Is Nothing Then Exit Function
    If loWO.DataBodyRange Is Nothing Then Exit Function

    cWO = FS_ColIndex(loWO, FS_COL_WO_WONUM)
    cTool = FS_ColIndex(loWO, FS_COL_WO_TOOL)

    For r = 1 To loWO.DataBodyRange.rows.Count
        If CStr(loWO.DataBodyRange.Cells(r, cWO).value) = woNum Then
            If CStr(loWO.DataBodyRange.Cells(r, cTool).value) = toolNo Then
                FS_FindWorkOrderRow = r
                Exit Function
            End If
        End If
    Next r
End Function

Public Sub FS_DeleteZeroAllocationRows(ByVal loAlloc As ListObject)
    Dim cQty As Long, r As Long

    If loAlloc Is Nothing Then Exit Sub
    If loAlloc.DataBodyRange Is Nothing Then Exit Sub

    cQty = FS_ColIndex(loAlloc, FS_COL_A_QTY)

    For r = loAlloc.DataBodyRange.rows.Count To 1 Step -1
        If FS_NzDbl(loAlloc.DataBodyRange.Cells(r, cQty).value) <= 0.000001 Then
            loAlloc.ListRows(r).Delete
        End If
    Next r
End Sub

Public Sub FS_CopyTableHeaders(ByVal loSource As ListObject, ByVal topLeft As Range)
    Dim c As Long
    For c = 1 To loSource.ListColumns.Count
        topLeft.Offset(0, c - 1).value = loSource.HeaderRowRange.Cells(1, c).value
    Next c
End Sub

Public Sub FS_CopyListRowValues(ByVal src As ListRow, ByVal loDest As ListObject)
    Dim lr As ListRow
    Dim c As Long

    Set lr = loDest.ListRows.Add
    For c = 1 To src.Range.Columns.Count
        lr.Range.Cells(1, c).value = src.Range.Cells(1, c).value
    Next c
End Sub

Public Function FS_CollectionToLongArray(ByVal col As Collection) As Long()
    Dim arr() As Long
    Dim i As Long

    If col Is Nothing Then
        ReDim arr(0 To -1)
        FS_CollectionToLongArray = arr
        Exit Function
    End If

    ReDim arr(0 To col.Count - 1)
    For i = 1 To col.Count
        arr(i - 1) = CLng(col(i))
    Next i

    FS_CollectionToLongArray = arr
End Function

Public Sub FS_SortLongArrayDescending(ByRef arr() As Long)
    Dim i As Long, j As Long
    Dim tmp As Long

    For i = LBound(arr) To UBound(arr) - 1
        For j = i + 1 To UBound(arr)
            If arr(j) > arr(i) Then
                tmp = arr(i)
                arr(i) = arr(j)
                arr(j) = tmp
            End If
        Next j
    Next i
End Sub
