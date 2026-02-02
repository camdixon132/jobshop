Attribute VB_Name = "modInvLines_Schema"
Option Explicit

'==========================================================
' Inventory Master (tblInvMaster) - schema + table access
'
' SINGLE SOURCE OF TRUTH for inventory-on-hand in the building
' (excluding Milk Run / Shipping staging).
'
' Sheet: Inventory
' Table: tblInvMaster
'
' Required columns (in this exact order):
'   1) WO
'   2) Tool
'   3) Qty
'   4) Inv Timestamp
'   5) Notes
'   6) Allocated Qty
'   7) Available Qty
'   8) On Hand
'
' NOTE:
' - Columns 6-8 are derived tool-level totals repeated on each row for that Tool.
'==========================================================

Public Const INV_SH As String = "Inventory"
Public Const INV_TBL As String = "tblInvMaster"

Public Const INV_COL_WO As String = "WO"
Public Const INV_COL_TOOL As String = "Tool"
Public Const INV_COL_QTY As String = "Qty"
Public Const INV_COL_TS As String = "Inv Timestamp"
Public Const INV_COL_NOTES As String = "Notes"
Public Const INV_COL_ALLOC As String = "Allocated Qty"
Public Const INV_COL_AVAIL As String = "Available Qty"
Public Const INV_COL_ONHAND As String = "On Hand"

'Returns the inventory master table. If requireExists is True, raises a clear error if missing.
Public Function InvLines_GetTable(Optional ByVal requireExists As Boolean = True) As ListObject
    Dim ws As Worksheet
    Dim lo As ListObject

    On Error GoTo Fail

    Set ws = ThisWorkbook.Worksheets(INV_SH)

    On Error Resume Next
    Set lo = ws.ListObjects(INV_TBL)
    On Error GoTo Fail

    If lo Is Nothing Then
        If requireExists Then
            Err.Raise vbObjectError + 7001, "InvLines_GetTable", _
                "Missing table '" & INV_TBL & "' on sheet '" & INV_SH & "'."
        Else
            Set InvLines_GetTable = Nothing
            Exit Function
        End If
    End If

    Set InvLines_GetTable = lo
    Exit Function

Fail:
    Err.Raise vbObjectError + 7002, "InvLines_GetTable", _
        "Unable to access '" & INV_SH & "!" & INV_TBL & "': " & Err.Description
End Function

'Creates/repairs the Inventory sheet + tblInvMaster, and validates headers/order.
Public Sub InvLines_UpgradeSchema()
    Dim prevEvents As Boolean
    Dim ws As Worksheet
    Dim lo As ListObject
    Dim hdrs As Variant
    Dim i As Long

    prevEvents = Application.EnableEvents
    Application.EnableEvents = False
    Application.ScreenUpdating = False

    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(INV_SH)
    On Error GoTo 0

    If ws Is Nothing Then
        Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        ws.name = INV_SH
    End If

    Set lo = Nothing
    On Error Resume Next
    Set lo = ws.ListObjects(INV_TBL)
    On Error GoTo 0

    hdrs = Array( _
        INV_COL_WO, INV_COL_TOOL, INV_COL_QTY, INV_COL_TS, INV_COL_NOTES, _
        INV_COL_ALLOC, INV_COL_AVAIL, INV_COL_ONHAND _
    )

    If lo Is Nothing Then
        'Create at A1 with header row only.
        ws.Range("A1").Resize(1, UBound(hdrs) + 1).value = hdrs
        Set lo = ws.ListObjects.Add(xlSrcRange, ws.Range("A1").Resize(1, UBound(hdrs) + 1), , xlYes)
        lo.name = INV_TBL
    End If

    'Validate exact headers + order
    For i = LBound(hdrs) To UBound(hdrs)
        If CStr(lo.HeaderRowRange.Cells(1, i + 1).value) <> CStr(hdrs(i)) Then
            Err.Raise vbObjectError + 7003, "InvLines_UpgradeSchema", _
                "tblInvMaster header mismatch at position " & (i + 1) & _
                ". Expected '" & hdrs(i) & "' but found '" & CStr(lo.HeaderRowRange.Cells(1, i + 1).value) & "'."
        End If
    Next i

    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = True
End Sub
