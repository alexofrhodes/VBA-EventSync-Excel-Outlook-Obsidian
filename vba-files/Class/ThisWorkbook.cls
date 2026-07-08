VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ThisWorkbook"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Option Explicit


Private Sub Workbook_SheetSelectionChange(ByVal Sh As Object, ByVal target As Range)
  On Error Resume Next
  DPClose
  On Error GoTo 0
End Sub

Private Sub Workbook_SheetBeforeDoubleClick(ByVal Sh As Object, ByVal target As Range, Cancel As Boolean)
  Dim ws As Worksheet
  Dim tblEvents As ListObject
  Dim targetTable As ListObject
  Dim pathCol As ListColumn
  Dim clickedHeaderValue As String
  Dim cellText As String

  If target.Cells.CountLarge > 1 Then Exit Sub
  If TypeName(Sh) <> "Worksheet" Then Exit Sub

  Set ws = Sh

  On Error Resume Next
  Set targetTable = GetListObjectAtCell(ws, target)
  On Error GoTo 0

  If Not targetTable Is Nothing Then
    cellText = UCase$(Trim$(CStr(target.value)))
    If cellText = "TRUE" Then
      target.value = "FALSE"
      Cancel = True
      Exit Sub
    ElseIf cellText = "FALSE" Then
      target.value = "TRUE"
      Cancel = True
      Exit Sub
    End If
  End If

  On Error Resume Next
  Set tblEvents = GetEventTableForSheet(ws)
  On Error GoTo 0
  If tblEvents Is Nothing Then Exit Sub

  If target.row <= tblEvents.HeaderRowRange.row Then Exit Sub

  If target.Column >= tblEvents.Range.Column And target.Column <= (tblEvents.Range.Column + tblEvents.ListColumns.Count - 1) Then
    On Error Resume Next
    Set pathCol = tblEvents.ListColumns("Target Calendar Path")
    On Error GoTo 0

    If Not pathCol Is Nothing Then
      If target.Column = pathCol.Range.Column Then
        Cancel = True
        frmCalendarPicker.Show
        Exit Sub
      End If
    End If

    clickedHeaderValue = CStr(ws.Cells(tblEvents.HeaderRowRange.row, target.Column).value)
    If InStr(1, clickedHeaderValue, "Time", vbTextCompare) > 0 Then
      Cancel = True
      DPOpen target.Parent.name, target.address, target.Left + target.Width + 10, target.Top
      Exit Sub
    End If
  End If
End Sub

Private Function GetListObjectAtCell(ByVal ws As Worksheet, ByVal target As Range) As ListObject
  Dim tbl As ListObject

  For Each tbl In ws.ListObjects
    If Not Intersect(target, tbl.Range) Is Nothing Then
      Set GetListObjectAtCell = tbl
      Exit Function
    End If
  Next tbl
End Function


