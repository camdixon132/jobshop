Attribute VB_Name = "modUtilities"
Option Explicit

'==========================================================
' modUtilities
' Generic helpers + diagnostics (no business logic).
'
' This module is intentionally defensive:
' - Required tables: must exist, or show as an issue
' - Optional tables: checked only if present
'==========================================================

Public Sub ValidateSchemaAndHeaders()
    Dim issues As String
    issues = vbNullString

    '-----------------------------
    ' Required tables (core model)
    '-----------------------------
    CheckTableHeaders issues, "tblReleases", Array( _
        "Release ID", "Release Date", "QB Job #", "Tool", "Release Qty", _
        "Ship Date", "Covered Qty", "Short Qty", "Status", "RelToolKey" _
    )

    CheckTableHeaders issues, "tblWOInput", Array( _
        "Tool", "WO Qty", "Due Date", "Alt. #", "DueDate_Manual" _
    )

    CheckTableHeaders issues, "tblWorkOrders", Array( _
        "WO Parent", "Line #", "WO", "Tool", "WO Qty", "Status", "Order Type", _
        "Qty Completed", "Qty Allocated", "Qty Available", "WO Date", "Due Date", _
        "Alt. #", "QB Job #", "Qty Remaining", "Stage", "Stage Date", "Stage Notes", _
        "Outside Vendor", "Done Date" _
    )

    CheckTableHeaders issues, "tblAllocations", Array( _
        "Release ID", "WO", "Tool", "Alloc Qty", "Alloc Date", "Notes", "RelToolKey" _
    )

    CheckTableHeaders issues, "tblWOHistory", Array( _
        "Timestamp", "User", "WO", "WO Parent", "Line #", "Tool", _
        "Stage", "Stage Date", "Status", "Done Date", "Source" _
    )

    CheckTableHeaders issues, "tblInventory", Array( _
        "Tool", "On Hand Qty", "Reserved Qty", "Available Qty", "Notes" _
    )

    CheckTableHeaders issues, "tblReleaseInput", Array( _
        "Tool", "Release QTY" _
    )

    '-----------------------------
    ' Optional tables / columns
    ' (checked only if present)
    '-----------------------------
    'If you keep Done Disposition columns around for legacy UX, that's fine.
    CheckTableHeadersOptional issues, "tblWorkOrders", Array("Done Disposition")
    CheckTableHeadersOptional issues, "tblWOHistory", Array("Done Disposition")

    'Newer functionality may add these tables; validate only if they exist.
    CheckTableHeadersOptional issues, "tblWOFlow", Array( _
        "Timestamp", "User", "WO", "Tool", "Event", "Method", "Release ID", "Qty", "Notes" _
    )
    CheckTableHeadersOptional issues, "tblFinishShip", Array( _
        "WO", "Tool", "WO Qty", "Qty Completed", "Qty Ready Now", _
        "UPS NDA Qty", "Milk Run Qty", "Inventory Qty", "Hold Qty", "Notes" _
    )

    If Len(issues) = 0 Then
        MsgBox "Schema/Header validation: OK." & vbCrLf & _
               "All required tables and column headers were found.", _
               vbInformation, "Validate Schema"
    Else
        MsgBox "Schema/Header validation found problems:" & vbCrLf & vbCrLf & issues, _
               vbExclamation, "Validate Schema"
    End If
End Sub

'-----------------------------
' Internals
'-----------------------------

'Required: table must exist and contain headers
Private Sub CheckTableHeaders(ByRef issues As String, ByVal tableName As String, ByVal requiredHeaders As Variant)
    Dim lo As ListObject
    Set lo = FindTableByName(tableName)

    If lo Is Nothing Then
        issues = issues & "- Missing table: " & tableName & vbCrLf
        Exit Sub
    End If

    Dim i As Long
    For i = LBound(requiredHeaders) To UBound(requiredHeaders)
        Dim headerName As String
        headerName = CStr(requiredHeaders(i))

        If Not TableHasHeader(lo, headerName) Then
            issues = issues & "- " & tableName & " (" & lo.Parent.name & ") missing header: '" & headerName & "'" & vbCrLf
        End If
    Next i
End Sub

'Optional: if table is missing, skip; if present, enforce headers
Private Sub CheckTableHeadersOptional(ByRef issues As String, ByVal tableName As String, ByVal requiredHeaders As Variant)
    Dim lo As ListObject
    Set lo = FindTableByName(tableName)

    If lo Is Nothing Then Exit Sub

    Dim i As Long
    For i = LBound(requiredHeaders) To UBound(requiredHeaders)
        Dim headerName As String
        headerName = CStr(requiredHeaders(i))

        If Not TableHasHeader(lo, headerName) Then
            issues = issues & "- " & tableName & " (" & lo.Parent.name & ") missing header: '" & headerName & "'" & vbCrLf
        End If
    Next i
End Sub

Private Function FindTableByName(ByVal tableName As String) As ListObject
    Dim ws As Worksheet
    Dim lo As ListObject

    For Each ws In ThisWorkbook.Worksheets
        For Each lo In ws.ListObjects
            If StrComp(lo.name, tableName, vbTextCompare) = 0 Then
                Set FindTableByName = lo
                Exit Function
            End If
        Next lo
    Next ws
End Function

Private Function TableHasHeader(ByVal lo As ListObject, ByVal headerName As String) As Boolean
    On Error GoTo Nope
    Dim lc As ListColumn
    Set lc = lo.ListColumns(headerName)
    TableHasHeader = True
    Exit Function
Nope:
    TableHasHeader = False
End Function
