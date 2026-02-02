Attribute VB_Name = "modResetExcel"
Option Explicit

'Run this if things "do nothing" due to events/calculation being stuck OFF.
Public Sub ResetExcelFlags()
    On Error Resume Next
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    Application.Calculation = xlCalculationAutomatic
    On Error GoTo 0
    MsgBox "Reset complete: Events ON, ScreenUpdating ON, Calculation AUTO.", vbInformation
End Sub
