VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmCalendarPicker 
   Caption         =   "UserForm1"
   ClientHeight    =   3285
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   4785
   OleObjectBlob   =   "frmCalendarPicker.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmCalendarPicker"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False


Option Explicit



Private Sub UserForm_Initialize()
    
    moveMe
    
    Dim tblConfig As ListObject
    Dim row As ListRow
    Dim sourceSheet As Worksheet
    
    ' Clear out any residual list entries
    lstCalendars.Clear
    
    On Error Resume Next
    Set sourceSheet = ActiveCell.Worksheet
    Set tblConfig = GetConfigTableForSheet(sourceSheet)

    If tblConfig Is Nothing Then
        Set tblConfig = GetActiveConfigTable()
    End If
    On Error GoTo 0
    
    If tblConfig Is Nothing Then
        MsgBox "Config table not found on the current manager sheet.", vbCritical
        Unload Me
        Exit Sub
    End If
    
    ' Extract unique active paths from your dynamic configuration table
    If Not tblConfig.DataBodyRange Is Nothing Then
        For Each row In tblConfig.ListRows
            If Trim(CStr(row.Range(1, 3).value)) <> "" Then
                lstCalendars.AddItem row.Range(1, 3).value
            End If
        Next row
    End If
End Sub
Sub moveMe()
  Dim pointcoordinates As pointcoordinatestype, horizontaloffsetinpoints As Double, verticaloffsetinpoints As Double
    With Me
        horizontaloffsetinpoints = (.Width - .InsideWidth) / 2
        verticaloffsetinpoints = 1
        Call GetPointCoordinates(ActiveCell.Offset(0, 1), pointcoordinates)
        .StartUpPosition = 0
        .Top = pointcoordinates.Top - verticaloffsetinpoints
        .Left = pointcoordinates.Left - horizontaloffsetinpoints
    End With
End Sub
Private Sub btnSelect_Click()
    applySelection
End Sub

Private Sub lstCalendars_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    applySelection
End Sub

Sub applySelection()
    ' Ensure a selection exists before pushing value back to the cell
    If lstCalendars.ListIndex <> -1 Then
        ActiveCell.value = lstCalendars.value
        Unload Me
    Else
        MsgBox "Please select a calendar folder path from the list.", vbExclamation
    End If
End Sub
