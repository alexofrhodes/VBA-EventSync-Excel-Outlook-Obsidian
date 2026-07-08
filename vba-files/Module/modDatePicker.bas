Attribute VB_Name = "modDatePicker"
Option Explicit
'------------------------------------------------------------------------------'
' Author : Stela H. Seo (https://github.com/stelaseo/)                         '
' Project: Excel VBA Date Picker                                               '
' Website: https://github.com/stelaseo/Excel-DatePicker/tree/main              '
' Date   : December 16, 2022                                                   '
' Version: 1.8 (Refactored)                                                    '
'------------------------------------------------------------------------------'

Private Const DP_NAME As String = "SSDP_OBJECT"
Private Const DP_BACKGROUND As Long = &HFFF7F7F7
Private Const DP_SELECTED As Long = &HFFDAEFE2

Private Const DP_DAY_PREFIX As String = "SSDP_Calendar_DAY_"
Private Const DP_DAY_COLUMNS As Integer = 7
Private Const DP_DAY_ROWS As Integer = 6
Private Const DP_DAY_WIDTH As Single = 28
Private Const DP_DAY_HEIGHT As Single = 24
Private Const DP_DAY_IN_COLOR As Long = &HFF000000
Private Const DP_DAY_OUT_COLOR As Long = &HFF7F7F7F

Private Const DP_WEEK_PREFIX As String = "SSDP_Calendar_WEEK_"
Private Const DP_WEEK_WIDTH As Single = DP_DAY_WIDTH
Private Const DP_WEEK_HEIGHT As Single = DP_DAY_HEIGHT

Private Const DP_MONTH_PREFIX As String = "SSDP_Calendar_MONTH_"
Private Const DP_MONTH_COLUMNS As Integer = 4
Private Const DP_MONTH_ROWS As Integer = 3
Private Const DP_MONTH_WIDTH As Single = DP_DAY_WIDTH * 7 / 4
Private Const DP_MONTH_HEIGHT As Single = DP_DAY_HEIGHT * 7 / 3

Private Const DP_TITLE_NAME As String = "SSDP_Calendar_TITLE"
Private Const DP_TITLE_WIDTH As Single = DP_DAY_WIDTH * 5
Private Const DP_TITLE_HEIGHT As Single = 32

Private Const DP_SEL_BTN_TODAY As String = "SSDP_Calendar_TODAY"
Private Const DP_SEL_BTN_PREVIOUS As String = "SSDP_Calendar_PREV"
Private Const DP_SEL_BTN_NEXT As String = "SSDP_Calendar_NEXT"
Private Const DP_SEL_BTN_CLOSE As String = "SSDP_Calendar_CLOSE"
Private Const DP_SEL_BTN_WIDTH As Single = DP_DAY_WIDTH
Private Const DP_SEL_BTN_HEIGHT As Single = DP_TITLE_HEIGHT

Private Const DP_PANEL_BORDER_COLOR As Long = &HFFF7EBDE
Private Const DP_PANEL_BORDER_THICKNESS As Single = 4
Private Const DP_PANEL_MARGIN As Single = 10
Private Const DP_PANEL_NAME As String = "SSDP_Calendar_Panel"
Private Const DP_PANEL_WIDTH As Single = DP_DAY_WIDTH * 7 + DP_PANEL_MARGIN * 2
Private Const DP_PANEL_HEIGHT As Single = DP_TITLE_HEIGHT + DP_DAY_HEIGHT * 7 + DP_PANEL_MARGIN * 2

Private dpCloseOnDaySelection As Boolean

Private dpSheetName As String

Private firstDayOfCalendar As Date
Private firstDayOfMonth As Date
Private lastDayOfCalendar As Date
Private lastDayOfMonth As Date

Private selectedDate As Date
Private selectMonth As Boolean
Private targetAddress As String
Private targetMonth As Integer
Private targetYear As Integer

Private Const DP_DEFAULT_TIMEFORMAT As String = "dd/mm/yyyy hh:nn"
Private Const DP_TIME_INCREMENT As Integer = 30                     ' <===========================
Private Const DP_TIME_COLUMN_WIDTH As Single = DP_DAY_WIDTH * 1.5
Private Const DP_TIME_BUTTON_HEIGHT As Single = 20
Private Const DP_TIME_PREFIX As String = "SSDP_Time_"
Private Const DP_NO_TIME_BUTTON As String = "SSDP_No_Time"
Private Const DP_UNDO_BUTTON As String = "SSDP_Undo_Action"

' State Tracking Variable to allow restoration of data
Private originalValue As Variant

Public Function DPClose()
    DPCloseNonActiveSheets dpSheetName
    If Not IsEmpty(dpSheetName) And dpSheetName <> "" Then
        Dim dp As Variant
        Set dp = DPFind(Sheets(dpSheetName))
        If Not dp Is Nothing Then
            dp.Delete
        End If
    End If
End Function

Public Function DPOpen(ByVal sheetName As String, ByVal address As String, ByVal x As Single, ByVal y As Single, Optional ByVal closeOnDaySelection As Boolean = False)
    DPCloseNonActiveSheets sheetName
    x = WorksheetFunction.Max(0, x)
    y = WorksheetFunction.Max(0, y)
    dpCloseOnDaySelection = closeOnDaySelection
    
    If Not IsEmpty(dpSheetName) And dpSheetName <> "" Then
        Dim dp As Variant
        
        ' Cache initial value configuration before layout generation begins
        originalValue = Sheets(dpSheetName).Range(address).value
        
        selectedDate = -1
        selectMonth = False
        targetAddress = address
        
        If IsDate(originalValue) And Not IsEmpty(originalValue) Then
            selectedDate = CDate(originalValue)
        Else
            selectedDate = Date
        End If
        
        ' Safe structural calculations layout pass
        targetYear = Year(selectedDate)
        targetMonth = Month(selectedDate)
        firstDayOfMonth = DateSerial(targetYear, targetMonth, 1)
        lastDayOfMonth = DateAdd("d", -1, DateAdd("m", 1, firstDayOfMonth))
        firstDayOfCalendar = DateAdd("d", -(Weekday(firstDayOfMonth) - 1), firstDayOfMonth)
        lastDayOfCalendar = DateAdd("d", DP_DAY_COLUMNS * DP_DAY_ROWS - 1, firstDayOfCalendar)
        
        Set dp = DPFind(Sheets(dpSheetName))
        If dp Is Nothing Then
            Set dp = DPCreate(x, y)
        Else
            dp.Left = x
            dp.Top = y
            dp.Visible = True
        End If
        
        DPUpdate
    End If
End Function

Private Function DPCreate(ByVal initialX As Single, ByVal initialY As Single) As Variant

    Dim totalButtons As Integer

    Select Case DP_TIME_INCREMENT
        Case 15: totalButtons = 96
        Case 30: totalButtons = 48
        Case 60: totalButtons = 24
        Case Else
            MsgBox "Invalid increment! Please enter 15 or 30 or 60.", vbExclamation
            DPClose
            Exit Function
    End Select

    Dim staticComponents As Integer

    'Panel + Title +
    'Today + TodayLabel +
    'Prev + PrevLabel +
    'Next + NextLabel +
    'Close + CloseLabel +
    'Week +
    'Months +
    'Days +
    'NoTime +
    'Undo

    staticComponents = _
        1 + _
        1 + _
        4 * 2 + _
        DP_DAY_COLUMNS + _
        (DP_MONTH_COLUMNS * DP_MONTH_ROWS) + _
        (DP_DAY_COLUMNS * DP_DAY_ROWS) + _
2

    ReDim Items(0 To staticComponents + totalButtons)

    Dim currentHour As Integer
    Dim currentMinute As Integer
    Dim i As Integer
    Dim x As Single
    Dim y As Single

    Dim targetSheet As Worksheet
    Set targetSheet = Sheets(dpSheetName)

    x = initialX
    y = initialY
    i = 0

    Items(i) = DP_PANEL_NAME

    With targetSheet.Shapes.AddShape(msoShapeRectangle, x, y, DP_PANEL_WIDTH, DP_PANEL_HEIGHT)
        .name = DP_PANEL_NAME
        .Fill.ForeColor.RGB = DP_BACKGROUND
        .line.ForeColor.RGB = DP_PANEL_BORDER_COLOR
        .line.Weight = DP_PANEL_BORDER_THICKNESS
    End With

    x = initialX + DP_PANEL_MARGIN
    y = initialY + DP_PANEL_MARGIN

    Dim titleLeft As Single
    Dim titleRight As Single

    titleLeft = x
    titleRight = titleLeft + DP_TITLE_WIDTH

    '========================
    ' Title
    '========================

    i = i + 1
    Items(i) = DP_TITLE_NAME

    With targetSheet.Shapes.AddShape(msoShapeRectangle, titleLeft, y, DP_TITLE_WIDTH, DP_TITLE_HEIGHT)
        .name = DP_TITLE_NAME
        .Fill.ForeColor.RGB = DP_BACKGROUND
        .line.Visible = False
        .TextFrame.Characters.Font.Color = &H0
        .TextFrame.Characters.Text = "MONTH YEAR"
        .TextFrame.MarginTop = 0
        .TextFrame.MarginBottom = 0
        .TextFrame.HorizontalAlignment = xlHAlignLeft
        .TextFrame.VerticalAlignment = xlVAlignCenter
        .OnAction = "'DPClickNavigate 0'"
    End With

    '========================
    ' Today
    '========================

    i = i + 1
    Items(i) = DP_SEL_BTN_TODAY

    With targetSheet.Shapes.AddShape(msoShapeRectangle, titleRight - 2 * DP_SEL_BTN_WIDTH, y, DP_SEL_BTN_WIDTH, DP_SEL_BTN_HEIGHT)
        .name = DP_SEL_BTN_TODAY
        .Fill.ForeColor.RGB = DP_BACKGROUND
        .line.Visible = False
        .OnAction = "'DPClickToday'"
    End With

    i = i + 1
    Items(i) = DP_SEL_BTN_TODAY & "_LABEL"

    With targetSheet.Shapes.AddShape(msoShapeFlowchartMerge, _
        titleRight - 2 * DP_SEL_BTN_WIDTH + DP_SEL_BTN_WIDTH / 2 - DP_SEL_BTN_WIDTH / 6, _
        y + 8, _
        DP_SEL_BTN_WIDTH / 3, _
        DP_SEL_BTN_HEIGHT / 3)

        .name = DP_SEL_BTN_TODAY & "_LABEL"
        .Fill.ForeColor.RGB = &HFF000000
        .line.Visible = False
        .OnAction = "'DPClickToday'"
    End With

    '========================
    ' Previous
    '========================
    Dim shp As Shape
    Set shp = targetSheet.Shapes(DP_SEL_BTN_TODAY & "_LABEL")
    
    i = i + 1
    Items(i) = DP_SEL_BTN_PREVIOUS

    With targetSheet.Shapes.AddShape(msoShapeRectangle, shp.Left + shp.Width * 3, y, DP_SEL_BTN_WIDTH, DP_SEL_BTN_HEIGHT)
        .name = DP_SEL_BTN_PREVIOUS
        .Fill.ForeColor.RGB = DP_BACKGROUND
        .line.Visible = False
        .OnAction = "'DPClickNavigate -1'"
    End With

    i = i + 1
    Items(i) = DP_SEL_BTN_PREVIOUS & "_LABEL"

    With targetSheet.Shapes.AddShape(msoShapeChevron, _
        shp.Left + shp.Width * 3, _
        y + 8, _
        DP_SEL_BTN_WIDTH / 3, _
        DP_SEL_BTN_HEIGHT / 3)

        .name = DP_SEL_BTN_PREVIOUS & "_LABEL"
        .Fill.ForeColor.RGB = &HFF000000
        .line.Visible = False
        .Flip msoFlipHorizontal
        .OnAction = "'DPClickNavigate -1'"
    End With

    '========================
    ' Next
    '========================
    Set shp = targetSheet.Shapes(DP_SEL_BTN_PREVIOUS & "_LABEL")

    i = i + 1
    Items(i) = DP_SEL_BTN_NEXT

    With targetSheet.Shapes.AddShape(msoShapeRectangle, shp.Left + shp.Width * 3, y, DP_SEL_BTN_WIDTH, DP_SEL_BTN_HEIGHT)
        .name = DP_SEL_BTN_NEXT
        .Fill.ForeColor.RGB = DP_BACKGROUND
        .line.Visible = False
        .OnAction = "'DPClickNavigate 1'"
    End With

    i = i + 1
    Items(i) = DP_SEL_BTN_NEXT & "_LABEL"

    With targetSheet.Shapes.AddShape(msoShapeChevron, _
        shp.Left + shp.Width * 3, _
        y + 8, _
        DP_SEL_BTN_WIDTH / 3, _
        DP_SEL_BTN_HEIGHT / 3)

        .name = DP_SEL_BTN_NEXT & "_LABEL"
        .Fill.ForeColor.RGB = &HFF000000
        .line.Visible = False
        .OnAction = "'DPClickNavigate 1'"
    End With

    '========================
    ' Close
    '========================
    Set shp = targetSheet.Shapes(DP_SEL_BTN_NEXT & "_LABEL")

    i = i + 1
    Items(i) = DP_SEL_BTN_CLOSE

    With targetSheet.Shapes.AddShape(msoShapeRectangle, shp.Left + shp.Width * 3, y, DP_SEL_BTN_WIDTH, DP_SEL_BTN_HEIGHT)
        .name = DP_SEL_BTN_CLOSE
        .Fill.ForeColor.RGB = DP_BACKGROUND
        .line.Visible = False
        .OnAction = "'DPClose'"
    End With

    i = i + 1
    Items(i) = DP_SEL_BTN_CLOSE & "_LABEL"

    With targetSheet.Shapes.AddTextbox( _
        msoTextOrientationHorizontal, _
        shp.Left + shp.Width * 3, _
        y + 8, _
        DP_SEL_BTN_WIDTH / 3, _
        DP_SEL_BTN_HEIGHT / 3)

        .name = DP_SEL_BTN_CLOSE & "_LABEL"
        .line.Visible = False
        .Fill.Visible = msoFalse
        
        With .TextFrame
            .Characters.Text = "X"
            .Characters.Font.Bold = True
            .Characters.Font.Size = 12
            .Characters.Font.Color = vbRed
            .HorizontalAlignment = xlHAlignCenter
            .VerticalAlignment = xlVAlignCenter
        End With

        .OnAction = "'DPClose'"
    End With


    Dim row As Integer, col As Integer, value As Integer
    x = initialX + DP_PANEL_MARGIN
    y = initialY + DP_PANEL_MARGIN + DP_TITLE_HEIGHT
    value = 1
    For row = 1 To DP_MONTH_ROWS
        For col = 1 To DP_MONTH_COLUMNS
            i = i + 1
            Items(i) = DP_MONTH_PREFIX + CStr(row) + CStr(col)
            With targetSheet.Shapes.AddShape(MsoAutoShapeType.msoShapeRectangle, x, y, DP_MONTH_WIDTH, DP_MONTH_HEIGHT)
                .name = DP_MONTH_PREFIX + CStr(row) + CStr(col)
                .Fill.ForeColor.RGB = DP_BACKGROUND
                .line.Visible = False
                .TextFrame.Characters.Font.Color = &H0
                .TextFrame.Characters.Text = MonthName(CStr(value), True)
                .TextFrame.HorizontalAlignment = XlHAlign.xlHAlignCenter
                .TextFrame.VerticalAlignment = XlVAlign.xlVAlignCenter
                .OnAction = "'DPClickMonth " + CStr(value) + "'"
            End With
            value = value + 1
            x = x + DP_MONTH_WIDTH
        Next col
        x = initialX + DP_PANEL_MARGIN
        y = y + DP_MONTH_HEIGHT
    Next row
    
    x = initialX + DP_PANEL_MARGIN
    y = initialY + DP_PANEL_MARGIN + DP_TITLE_HEIGHT
    For col = 1 To DP_DAY_COLUMNS
        i = i + 1
        Items(i) = DP_WEEK_PREFIX + CStr(col)
        With targetSheet.Shapes.AddShape(MsoAutoShapeType.msoShapeRectangle, x, y, DP_WEEK_WIDTH, DP_WEEK_HEIGHT)
            .name = DP_WEEK_PREFIX + CStr(col)
            .Fill.ForeColor.RGB = DP_BACKGROUND
            .line.Visible = False
            .TextFrame.Characters.Font.Color = &H0
            .TextFrame.Characters.Text = WeekdayName(col, True)
            .TextFrame.HorizontalAlignment = XlHAlign.xlHAlignCenter
            .TextFrame.VerticalAlignment = XlVAlign.xlVAlignCenter
            .OnAction = "'DPClickWeekDay " + CStr(col) + "'"
        End With
        x = x + DP_WEEK_WIDTH
    Next col
    
    x = initialX + DP_PANEL_MARGIN
    y = y + DP_WEEK_HEIGHT
    For row = 1 To DP_DAY_ROWS
        For col = 1 To DP_DAY_COLUMNS
            i = i + 1
            Items(i) = DP_DAY_PREFIX + CStr(row) + CStr(col)
            With targetSheet.Shapes.AddShape(MsoAutoShapeType.msoShapeRectangle, x, y, DP_DAY_WIDTH, DP_DAY_HEIGHT)
                .name = DP_DAY_PREFIX + CStr(row) + CStr(col)
                .Fill.ForeColor.RGB = DP_BACKGROUND
                .line.Visible = False
                .TextFrame.Characters.Font.Color = &H0
                .TextFrame.HorizontalAlignment = XlHAlign.xlHAlignCenter
                .TextFrame.VerticalAlignment = XlVAlign.xlVAlignCenter
                .OnAction = "'DPClickDay " + CStr(row) + ", " + CStr(col) + "'"
            End With
            x = x + DP_DAY_WIDTH
        Next col
        x = initialX + DP_PANEL_MARGIN
        y = y + DP_DAY_HEIGHT
    Next row

    Dim timeRow As Integer, time As Date, totalTimeSlots As Integer
    Dim incrementMinutes As Integer, timeColumns As Integer, rowsPerColumn As Integer
    incrementMinutes = DP_TIME_INCREMENT
    totalTimeSlots = 24 * 60 / incrementMinutes
    
    Select Case incrementMinutes
        Case 15: timeColumns = 8
        Case 30: timeColumns = 4
        Case Else: timeColumns = 2
    End Select
    rowsPerColumn = totalTimeSlots / timeColumns
    
    x = initialX + DP_PANEL_WIDTH + DP_PANEL_MARGIN
    y = initialY + DP_PANEL_MARGIN * 3
    time = TimeSerial(0, 0, 0)
    
    For timeRow = 1 To totalTimeSlots
        i = i + 1
        Items(i) = DP_TIME_PREFIX & CStr(timeRow)
        With targetSheet.Shapes.AddShape(MsoAutoShapeType.msoShapeRectangle, x, y, DP_TIME_COLUMN_WIDTH, DP_TIME_BUTTON_HEIGHT)
            .name = DP_TIME_PREFIX & CStr(timeRow)
            .Fill.ForeColor.RGB = DP_BACKGROUND
            .line.Visible = True
            .TextFrame.Characters.Font.Color = &H0
            .TextFrame.Characters.Text = Format(time, "hh:nn")
            .TextFrame.HorizontalAlignment = XlHAlign.xlHAlignCenter
            .TextFrame.VerticalAlignment = XlVAlign.xlVAlignCenter
            .OnAction = "'DPClickTime """ & Format(time, "hh:nn") & """'"
        End With
        time = DateAdd("n", incrementMinutes, time)
        y = y + DP_TIME_BUTTON_HEIGHT
        If (timeRow Mod rowsPerColumn = 0) Then
            y = initialY + DP_PANEL_MARGIN * 3
            x = x + DP_TIME_COLUMN_WIDTH + DP_PANEL_MARGIN
        End If
    Next timeRow
    
    ' Split workspace above time columns for layout balancing controls
    x = initialX + DP_PANEL_WIDTH + DP_PANEL_MARGIN
    y = targetSheet.Shapes(DP_TIME_PREFIX & "1").Top - DP_TIME_BUTTON_HEIGHT - DP_PANEL_MARGIN
    
    i = i + 1
    Items(i) = DP_NO_TIME_BUTTON
    With targetSheet.Shapes.AddShape(MsoAutoShapeType.msoShapeRectangle, x, y, DP_TIME_COLUMN_WIDTH, DP_TIME_BUTTON_HEIGHT)
        .name = DP_NO_TIME_BUTTON
        .Fill.ForeColor.RGB = DP_BACKGROUND
        .line.Visible = True
        .TextFrame.Characters.Font.Color = &H0
        .TextFrame.Characters.Text = "No Time"
        .TextFrame.HorizontalAlignment = XlHAlign.xlHAlignCenter
        .TextFrame.VerticalAlignment = XlVAlign.xlVAlignCenter
        .OnAction = "'DPClickNoTime'"
    End With
    
    ' Create the absolute Undo operation layout right next to No Time
    i = i + 1
    Items(i) = DP_UNDO_BUTTON
    With targetSheet.Shapes.AddShape(MsoAutoShapeType.msoShapeRectangle, x + DP_TIME_COLUMN_WIDTH + DP_PANEL_MARGIN, y, DP_TIME_COLUMN_WIDTH, DP_TIME_BUTTON_HEIGHT)
        .name = DP_UNDO_BUTTON
        .Fill.ForeColor.RGB = RGB(240, 210, 210) ' Soft light red tint indicating cancel/undo
        .line.Visible = True
        .TextFrame.Characters.Font.Color = RGB(150, 0, 0)
        .TextFrame.Characters.Font.Bold = True
        .TextFrame.Characters.Text = "Undo"
        .TextFrame.HorizontalAlignment = XlHAlign.xlHAlignCenter
        .TextFrame.VerticalAlignment = XlVAlign.xlVAlignCenter
        .OnAction = "'DPClickUndo'"
    End With

    Dim dp As Variant
    Set dp = targetSheet.Shapes.Range(Items).Group
    dp.name = DP_NAME
    Set DPCreate = dp
End Function

Public Function DPClickUndo()
    Debug.Print "Restoring original state..."
    Sheets(dpSheetName).Range(targetAddress).value = originalValue
    DPClose
End Function

Public Function DPClickTime(ByVal selectedTime As String)
    With Sheets(dpSheetName).Range(targetAddress)
        .NumberFormat = "dd/mm/yyyy hh:mm"
        .value = DateSerial(Year(selectedDate), Month(selectedDate), Day(selectedDate)) + CDate(selectedTime)
    End With
    If dpCloseOnDaySelection Then DPClose Else DPUpdate
End Function

Public Function DPClickNoTime()
    With Sheets(dpSheetName).Range(targetAddress)
        .NumberFormat = "dd/mm/yyyy"
        .value = DateSerial(Year(selectedDate), Month(selectedDate), Day(selectedDate))
    End With
    If dpCloseOnDaySelection Then DPClose Else DPUpdate
End Function

Public Function DPClickToday()
    selectedDate = Date
    With Sheets(dpSheetName).Range(targetAddress)
        .NumberFormat = "dd/mm/yyyy"
        .value = selectedDate
    End With
    DPCalculateTarget selectedDate
    DPUpdate
End Function

Public Function DPClickDay(ByVal row As Integer, ByVal col As Integer)
    If Not IsEmpty(dpSheetName) And dpSheetName <> "" And Not DPFind(Sheets(dpSheetName)) Is Nothing Then
        selectedDate = DateAdd("d", DP_DAY_COLUMNS * (row - 1) + (col - 1), firstDayOfCalendar)
        With Sheets(dpSheetName).Range(targetAddress)
            .NumberFormat = "dd/mm/yyyy"
            .value = DateSerial(Year(selectedDate), Month(selectedDate), Day(selectedDate))
        End With
        If dpCloseOnDaySelection Then DPClose Else DPUpdate
    End If
End Function

Public Function DPClickMonth(ByVal value As Integer)
    If Not IsEmpty(dpSheetName) And dpSheetName <> "" And Not DPFind(Sheets(dpSheetName)) Is Nothing Then
        selectMonth = False
        DPCalculateTarget DateSerial(targetYear, value, 1)
        DPUpdate
    End If
End Function

Public Function DPClickNavigate(ByVal value As Integer)
    If Not IsEmpty(dpSheetName) And dpSheetName <> "" And Not DPFind(Sheets(dpSheetName)) Is Nothing Then
        If value = 0 Then
            selectMonth = Not selectMonth
        Else
            If selectMonth Then
                DPCalculateTarget DateSerial(targetYear + value, targetMonth, 1)
            Else
                DPCalculateTarget DateAdd("m", value, DateSerial(targetYear, targetMonth, 1))
            End If
        End If
        DPUpdate
    End If
End Function

Public Function DPClickWeekDay(ByVal value As Integer)
    ' Do Nothing
End Function

Private Function DPCalculateTarget(ByVal targetDate As Date)
    targetDate = WorksheetFunction.Max(DateSerial(1901, 1, 1), WorksheetFunction.Min(DateSerial(9998, 12, 31), targetDate))
    selectedDate = targetDate
    targetYear = Year(targetDate)
    targetMonth = Month(targetDate)
    firstDayOfMonth = DateSerial(targetYear, targetMonth, 1)
    lastDayOfMonth = DateAdd("d", -1, DateAdd("m", 1, firstDayOfMonth))
    firstDayOfCalendar = DateAdd("d", -(Weekday(firstDayOfMonth) - 1), firstDayOfMonth)
    lastDayOfCalendar = DateAdd("d", DP_DAY_COLUMNS * DP_DAY_ROWS - 1, firstDayOfCalendar)
End Function

Private Function DPCloseNonActiveSheets(ByVal sheetName As String)
    Dim dp As Variant
    If dpSheetName <> sheetName Then
        On Error Resume Next
        Set dp = DPFind(Sheets(dpSheetName))
        If Not dp Is Nothing Then dp.Delete
        On Error GoTo 0
    End If
    dpSheetName = sheetName
End Function

Private Function DPFind(targetSheet As Worksheet) As Variant
    Dim oShape As Shape
    For Each oShape In targetSheet.Shapes
        If oShape.name = DP_NAME Then
            Set DPFind = oShape
            Exit Function
        End If
    Next oShape
    Set DPFind = Nothing
End Function

Private Function DPUpdate()
    Dim row As Integer, col As Integer, panelHeight As Single
    panelHeight = DP_PANEL_HEIGHT
    Dim targetSheet As Worksheet
    Set targetSheet = Sheets(dpSheetName)
    
    For row = 1 To DP_MONTH_ROWS
        For col = 1 To DP_MONTH_COLUMNS
            targetSheet.Shapes(DP_MONTH_PREFIX + CStr(row) + CStr(col)).Visible = selectMonth
        Next col
    Next row
    
    For col = 1 To DP_DAY_COLUMNS
        targetSheet.Shapes(DP_WEEK_PREFIX + CStr(col)).Visible = Not selectMonth
    Next col
    
    If selectMonth Then
        targetSheet.Shapes(DP_TITLE_NAME).TextFrame.Characters.Text = CStr(targetYear)
        For row = 1 To DP_DAY_ROWS
            For col = 1 To DP_DAY_COLUMNS
                targetSheet.Shapes(DP_DAY_PREFIX + CStr(row) + CStr(col)).Visible = False
            Next col
        Next row
    Else
        Dim currentDay As Date
        currentDay = firstDayOfCalendar
        targetSheet.Shapes(DP_TITLE_NAME).TextFrame.Characters.Text = MonthName(targetMonth) & " " & CStr(targetYear)
        
        For row = 1 To DP_DAY_ROWS
            If currentDay <= lastDayOfMonth Then
                For col = 1 To DP_DAY_COLUMNS
                    With targetSheet.Shapes(DP_DAY_PREFIX + CStr(row) + CStr(col))
                        .TextFrame.Characters.Text = CStr(Day(currentDay))
                        .Visible = True
                        If DateSerial(Year(currentDay), Month(currentDay), Day(currentDay)) = DateSerial(Year(selectedDate), Month(selectedDate), Day(selectedDate)) Then
                            .Fill.ForeColor.RGB = DP_SELECTED
                        Else
                            .Fill.ForeColor.RGB = DP_BACKGROUND
                        End If
                        If firstDayOfMonth <= currentDay And currentDay <= lastDayOfMonth Then
                            .TextFrame.Characters.Font.Color = DP_DAY_IN_COLOR
                        Else
                            .TextFrame.Characters.Font.Color = DP_DAY_OUT_COLOR
                        End If
                    End With
                    currentDay = DateAdd("d", 1, currentDay)
                Next col
            Else
                For col = 1 To DP_DAY_COLUMNS
                    targetSheet.Shapes(DP_DAY_PREFIX + CStr(row) + CStr(col)).Visible = False
                    currentDay = DateAdd("d", 1, currentDay)
                Next col
                panelHeight = panelHeight - DP_DAY_HEIGHT
            End If
        Next row
    End If
    targetSheet.Shapes(DP_PANEL_NAME).Height = panelHeight
End Function
