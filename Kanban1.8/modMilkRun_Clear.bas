Attribute VB_Name = "modMilkRun_Clear"
Option Explicit

'Deletes committed rows from the Milk Run table.
'delRows is expected to contain DataBody row indices (1..ListRows.Count).
'Rows are deleted from bottom->top to avoid index shifting.
Public Sub MilkRun_ClearCommittedRows(ByVal loMilk As ListObject, ByVal delRows As Collection)
    On Error GoTo SafeExit
    If loMilk Is Nothing Then Exit Sub
    If delRows Is Nothing Then Exit Sub
    If loMilk.ListRows.Count = 0 Then Exit Sub

    Dim d As Object
    Set d = CreateObject("Scripting.Dictionary")

    Dim v As Variant
    For Each v In delRows
        If IsNumeric(v) Then
            Dim idx As Long
            idx = CLng(v)
            If idx >= 1 And idx <= loMilk.ListRows.Count Then
                If Not d.Exists(CStr(idx)) Then d.Add CStr(idx), idx
            End If
        End If
    Next v

    If d.Count = 0 Then Exit Sub

    Dim arr() As Long
    ReDim arr(1 To d.Count)

    Dim i As Long
    i = 0
    Dim k As Variant
    For Each k In d.keys
        i = i + 1
        arr(i) = CLng(d(k))
    Next k

    'Sort descending
    Dim a As Long, b As Long, t As Long
    For a = 1 To UBound(arr) - 1
        For b = a + 1 To UBound(arr)
            If arr(a) < arr(b) Then
                t = arr(a): arr(a) = arr(b): arr(b) = t
            End If
        Next b
    Next a

    For i = 1 To UBound(arr)
        If arr(i) >= 1 And arr(i) <= loMilk.ListRows.Count Then
            loMilk.ListRows(arr(i)).Delete
        End If
    Next i

SafeExit:
End Sub
