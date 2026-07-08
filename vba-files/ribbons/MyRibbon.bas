Attribute VB_Name = "MyRibbon"
Option Explicit

Public Sub RunByButtonId(ByRef control As Office.IRibbonControl)
    On Error GoTo ErrorHandler

    ' Button id is treated as the target macro name.
    Application.Run "'" & ThisWorkbook.Name & "'!" & control.Id
    Exit Sub

ErrorHandler:
    MsgBox "Ribbon action failed for '" & control.Id & "': " & Err.Description, vbCritical
End Sub
