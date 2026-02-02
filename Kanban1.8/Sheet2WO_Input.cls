VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Sheet2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Option Explicit

'=== WO_Input header cell addresses (keep in sync with the sheet layout) ===
Private Const CELL_QBJOB As String = "C2"
Private Const CELL_ORDERTYPE As String = "C3"
Private Const CELL_WODATE As String = "C4"
Private Const CELL_WOPARENT As String = "C5"
Private Const CELL_TERMS As String = "C6"
Private Const CELL_RELEASEID As String = "C7"


Private Sub Worksheet_Change(ByVal target As Range)
    On Error GoTo SafeExit
    If Application.EnableEvents = False Then Exit Sub

    Application.EnableEvents = False

    'Always keep header defaults (WO Date + Terms)
    modWOInput_AutoFill.EnsureHeaderDefaults Me

    '========================
    ' 1) Release ID changed (C7) -> autofill from release (multi-tool)
    '========================
    If Not Intersect(target, Me.Range(CELL_RELEASEID)) Is Nothing Then
        modWOInput_AutoFill.AutofillFromRelease Me
        GoTo SafeExit
    End If

    '========================
    ' 2) QB Job / WO Date / Order Type changed -> set WO Parent if blank
    '    (Do NOT overwrite if user typed their own)
    '========================
    Dim watchHdr As Range
    Set watchHdr = Union(Me.Range(CELL_QBJOB), _
                         Me.Range(CELL_WODATE), _
                         Me.Range(CELL_ORDERTYPE))

    If Not Intersect(target, watchHdr) Is Nothing Then

        Dim parentNow As String
        parentNow = Trim$(CStr(Me.Range(CELL_WOPARENT).value))

        If parentNow = "" Then
            Dim qb As String, ot As String
            qb = Trim$(CStr(Me.Range(CELL_QBJOB).value))
            ot = Trim$(CStr(Me.Range(CELL_ORDERTYPE).value))

            If qb <> "" And ot <> "" And IsDate(Me.Range(CELL_WODATE).value) Then
                Me.Range(CELL_WOPARENT).value = _
                    modWOInput_AutoFill.GetOrCreateParent( _
                        qb, _
                        DateValue(CDate(Me.Range(CELL_WODATE).value)), _
                        ot _
                    )
            End If
        End If

        GoTo SafeExit
    End If

    '========================
    ' 3) Track manual Due Date edits in tblWOInput
    '    If user types a due date, set DueDate_Manual = TRUE
    '    If user clears it, set DueDate_Manual = FALSE
    '========================
    Dim lo As ListObject
    On Error Resume Next
    Set lo = Me.ListObjects("tblWOInput")
    On Error GoTo SafeExit

    If Not lo Is Nothing Then
        If Not lo.DataBodyRange Is Nothing Then

            Dim rngDue As Range
            Set rngDue = lo.ListColumns("Due Date").DataBodyRange

            Dim hitDue As Range
            Set hitDue = Intersect(target, rngDue)

            If Not hitDue Is Nothing Then
                Dim c As Range
                For Each c In hitDue.Cells
                    Dim rowIndex As Long
                    rowIndex = c.Row - lo.DataBodyRange.Row + 1

                    If rowIndex >= 1 And rowIndex <= lo.DataBodyRange.rows.Count Then
                        If Len(Trim$(CStr(c.value))) = 0 Then
                            lo.ListColumns("DueDate_Manual").DataBodyRange.Cells(rowIndex, 1).value = False
                        Else
                            lo.ListColumns("DueDate_Manual").DataBodyRange.Cells(rowIndex, 1).value = True
                        End If
                    End If
                Next c
            End If

        End If
    End If

SafeExit:
    Application.EnableEvents = True
End Sub


