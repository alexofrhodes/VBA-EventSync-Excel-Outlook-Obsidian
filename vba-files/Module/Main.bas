Attribute VB_Name = "Main"
Option Explicit

' =========================================================================
' GLOBAL ENUMS, TYPES & CONSTANTS
' =========================================================================
Public Enum SyncTarget
    TargetOutlookOnly = 1
    TargetMarkdownOnly = 2
    TargetBothEcosystems = 3
End Enum

Public Type CalendarEvent
    EntryID As String
    CalendarPath As String
    Subject As String
    StartTime As Date
    EndTime As Date
    Body As String
    Attachments As String
    SavedMDFilename As String
    DerivedMDPath As String
End Type

Private Const SETTINGS_TABLE_NAME As String = "SettingsTable"
Private Const CONFIG_TABLE_NAME As String = "ConfigTable"
Private Const EVENT_TABLE_NAME As String = "EventTable"
Private Const SETTINGS_TABLE_PREFIX As String = "SettingsTable_"
Private Const CONFIG_TABLE_PREFIX As String = "ConfigTable_"
Private Const EVENT_TABLE_PREFIX As String = "EventTable_"

Private Type SyncRunStats
    AddedEvents As Long
    ModifiedEvents As Long
    DeletedEvents As Long
End Type

Private mSyncStats As SyncRunStats
Private mSyncLogEnabled As Boolean
Private mSyncLogBuffer As String
Private mSyncLogFilePath As String

Private Function FindListObjectByNameOrPrefix(ByVal ws As Worksheet, ByVal exactName As String, ByVal PREFIX As String) As ListObject
    Dim tbl As ListObject

    If ws Is Nothing Then
        Exit Function
    End If

    For Each tbl In ws.ListObjects
        If StrComp(tbl.name, exactName, vbTextCompare) = 0 Then
            Set FindListObjectByNameOrPrefix = tbl
            Exit Function
        End If

        If PREFIX <> "" Then
            If Len(tbl.name) >= Len(PREFIX) Then
                If StrComp(Left$(tbl.name, Len(PREFIX)), PREFIX, vbTextCompare) = 0 Then
                    Set FindListObjectByNameOrPrefix = tbl
                    Exit Function
                End If
            End If
        End If
    Next tbl
End Function

Public Function GetSettingsTableForSheet(ByVal ws As Worksheet) As ListObject
    Set GetSettingsTableForSheet = FindListObjectByNameOrPrefix(ws, SETTINGS_TABLE_NAME, SETTINGS_TABLE_PREFIX)
End Function

Public Function GetConfigTableForSheet(ByVal ws As Worksheet) As ListObject
    Set GetConfigTableForSheet = FindListObjectByNameOrPrefix(ws, CONFIG_TABLE_NAME, CONFIG_TABLE_PREFIX)
End Function

Public Function GetEventTableForSheet(ByVal ws As Worksheet) As ListObject
    Set GetEventTableForSheet = FindListObjectByNameOrPrefix(ws, EVENT_TABLE_NAME, EVENT_TABLE_PREFIX)
End Function

Private Function SheetHasManagerLayout(ByVal ws As Worksheet) As Boolean
    SheetHasManagerLayout = Not GetConfigTableForSheet(ws) Is Nothing And Not GetEventTableForSheet(ws) Is Nothing
End Function

Private Function ResolveContextSheet() As Worksheet
    Dim ws As Worksheet
    Dim callerName As String
    Dim shp As Shape

    On Error Resume Next
    callerName = CStr(Application.Caller)
    On Error GoTo 0

    If callerName <> "" Then
        For Each ws In ThisWorkbook.Worksheets
            On Error Resume Next
            Set shp = ws.Shapes(callerName)
            On Error GoTo 0

            If Not shp Is Nothing Then
                Set ResolveContextSheet = ws
                Exit Function
            End If
            Set shp = Nothing
        Next ws
    End If

    If SheetHasManagerLayout(ActiveSheet) Then
        Set ResolveContextSheet = ActiveSheet
        Exit Function
    End If

    For Each ws In ThisWorkbook.Worksheets
        If SheetHasManagerLayout(ws) Then
            Set ResolveContextSheet = ws
            Exit Function
        End If
    Next ws
End Function

Public Function GetActiveConfigTable() As ListObject
    Set GetActiveConfigTable = GetConfigTableForSheet(ResolveContextSheet())
End Function

Public Function GetActiveEventTable() As ListObject
    Set GetActiveEventTable = GetEventTableForSheet(ResolveContextSheet())
End Function

Private Function BuildTableSuffix(ByVal ws As Worksheet) As String
    Dim s As String
    s = SanitizeFileName(ws.name)
    s = Replace(s, "-", "_")
    s = Replace(s, " ", "_")
    BuildTableSuffix = s
End Function

Private Function CreateManagerSheet() As Worksheet
    Dim ws As Worksheet
    Dim idx As Long
    Dim candidate As String

    idx = 1
    Do
        candidate = "EventManager_" & Format$(idx, "000")
        On Error Resume Next
        Set ws = Sheets(candidate)
        On Error GoTo 0

        If ws Is Nothing Then
            Exit Do
        End If

        idx = idx + 1
        Set ws = Nothing
    Loop

    Set ws = Sheets.Add(After:=Sheets(Sheets.Count))
    ws.name = candidate
    Set CreateManagerSheet = ws
End Function

' =========================================================================
' 1. SELECTION-BASED MAIL PREVIEW ENGINE
' =========================================================================
Sub PreviewSelectedEventsMail()
    Dim olApp As Outlook.Application
    Dim olMail As Outlook.MailItem
    Dim tblEvents As ListObject
    Dim selectedCell As Range
    Dim htmlTable As String
    Dim rowIdx As Long
    Dim processedRows As String
    Dim attList() As String
    Dim i As Long
    Dim attPath As Variant
    
    Set tblEvents = GetActiveEventTable()
    If tblEvents Is Nothing Then
        MsgBox "No active event table found.", vbExclamation
        Exit Sub
    End If
    If tblEvents.DataBodyRange Is Nothing Then
        Exit Sub
    End If
    
    ' Build HTML styling: "width: auto" combined with "white-space: nowrap" forces column autofit
    htmlTable = "<table border='1' style='border-collapse:collapse; font-family:Arial; font-size:11pt; width:auto;'>" & _
                "<tr style='background-color:#F2F2F2; white-space:nowrap;'>" & _
                "<th style='padding:6px 12px;'>Subject</th>" & _
                "<th style='padding:6px 12px;'>Start Time</th>" & _
                "<th style='padding:6px 12px;'>End Time</th>" & _
                "<th style='padding:6px 12px;'>Description</th>" & _
                "</tr>"
    
    Set olApp = New Outlook.Application
    Set olMail = olApp.CreateItem(olMailItem)
    
    processedRows = ","
    
    ' Loop through selected cells to discover chosen visible rows
    For Each selectedCell In Selection
        If Not Intersect(selectedCell, tblEvents.DataBodyRange) Is Nothing Then
            rowIdx = selectedCell.row - tblEvents.DataBodyRange.row + 1
            
            ' Check visibility and avoid evaluating duplicate clicks on the same row
            If Not tblEvents.ListRows(rowIdx).Range.EntireRow.Hidden And InStr(processedRows, "," & rowIdx & ",") = 0 Then
                processedRows = processedRows & rowIdx & ","
                
                With tblEvents.ListRows(rowIdx)
                    ' Append details into the HTML table structure with strict padding and no-wrap parameters
                    htmlTable = htmlTable & "<tr>" & _
                                "<td style='padding:6px 12px; white-space:nowrap;'><b>" & Trim(CStr(.Range(1, tblEvents.ListColumns("Subject").Index).value)) & "</b></td>" & _
                                "<td style='padding:6px 12px; white-space:nowrap;'>" & .Range(1, tblEvents.ListColumns("Start Time").Index).value & "</td>" & _
                                "<td style='padding:6px 12px; white-space:nowrap;'>" & .Range(1, tblEvents.ListColumns("End Time").Index).value & "</td>" & _
                                "<td style='padding:6px 12px;'>" & Replace(Trim(CStr(.Range(1, tblEvents.ListColumns("Body").Index).value)), vbCrLf, "<br>") & "</td>" & _
                                "</tr>"
                    
                    ' Harvest and attach local files listed in the row
                    attList = Split(CStr(.Range(1, tblEvents.ListColumns("Attachments").Index).value), ";")
                    For i = LBound(attList) To UBound(attList)
                        attPath = Trim(attList(i))
                        If attPath <> "" Then
                            If CreateObject("Scripting.FileSystemObject").FileExists(attPath) Then
                                olMail.Attachments.Add attPath
                            End If
                        End If
                    Next i
                End With
            End If
        End If
    Next selectedCell
    
    htmlTable = htmlTable & "</table>"
    
    ' Construct and dispatch the message based on your Config settings
        With olMail
            .Subject = "Event Schedules and Briefings Summary"
            .HTMLBody = "<p>Hello,</p><p>Please review the requested calendar events schedule:</p>" & htmlTable
            
            ' Read the actual cell value from your Config settings table
            If UCase(GetGlobalSetting("Mail Action Defaults")) = "SEND" Then
'                .Send
                MsgBox "Placeholder. Not yet implemented."
            Else
                .Display
            End If
        End With
End Sub

' =========================================================================
' 2. HIGH-LEVEL USER ENDPOINTS WITH SAFE CLEANUP DISPATCHING
' =========================================================================


Sub SyncAllBidirectional()
    If Not EnsureSyncSelection() Then Exit Sub

    On Error GoTo ErrorHandler
    Application.ScreenUpdating = False
    BeginSyncRun "Ecosystem Sync"
    
    Call HandleOrphanedOutlookIDs(TargetBothEcosystems)
    Call PullNewOutlookEvents
    Call PullNewMarkdownEvents
    Call PushAndReconcileMatrix(TargetBothEcosystems)
    
    EndSyncRun
    ResetEnvironment
    MsgBox BuildSyncCompletionMessage("Ecosystem Sync Complete!"), vbInformation
    Exit Sub
    
ErrorHandler:
    AppendSyncLog "ERROR", Err.Description
    EndSyncRun
    ResetEnvironment
    MsgBox "Sync Error: " & Err.Description, vbCritical
End Sub

Public Sub SyncMarkdownPushOnly()
    If Not EnsureSyncSelection() Then Exit Sub

    On Error GoTo ErrorHandler
    Application.ScreenUpdating = False
    BeginSyncRun "Markdown Push"

    Call HandleOrphanedOutlookIDs(TargetMarkdownOnly)
    Call PushAndReconcileMatrix(TargetMarkdownOnly)

    EndSyncRun
    ResetEnvironment
    MsgBox BuildSyncCompletionMessage("Markdown Push Complete!"), vbInformation
    Exit Sub

ErrorHandler:
    AppendSyncLog "ERROR", Err.Description
    EndSyncRun
    ResetEnvironment
    MsgBox "Markdown Push Error: " & Err.Description, vbCritical

End Sub
Public Sub SyncMarkdownPullOnly()
    If Not EnsureSyncSelection() Then Exit Sub

    On Error GoTo ErrorHandler
    Application.ScreenUpdating = False
    BeginSyncRun "Markdown Pull"

    Call PullNewMarkdownEvents

    EndSyncRun
    ResetEnvironment
    MsgBox BuildSyncCompletionMessage("Markdown Pull Complete!"), vbInformation
    Exit Sub

ErrorHandler:
    AppendSyncLog "ERROR", Err.Description
    EndSyncRun
    ResetEnvironment
    MsgBox "Markdown Pull Error: " & Err.Description, vbCritical

End Sub
Public Sub SyncMarkdownBidirectional()
    If Not EnsureSyncSelection() Then Exit Sub

    On Error GoTo ErrorHandler
    Application.ScreenUpdating = False
    BeginSyncRun "Markdown Bidirectional Sync"

    Call HandleOrphanedOutlookIDs(TargetMarkdownOnly)
    Call PullNewMarkdownEvents
    Call PushAndReconcileMatrix(TargetMarkdownOnly)

    EndSyncRun
    ResetEnvironment
    MsgBox BuildSyncCompletionMessage("Markdown Bidirectional Sync Complete!"), vbInformation
    Exit Sub

ErrorHandler:
    AppendSyncLog "ERROR", Err.Description
    EndSyncRun
    ResetEnvironment
    MsgBox "Markdown Sync Error: " & Err.Description, vbCritical

End Sub
Public Sub SyncOutlookPushOnly()
    If Not EnsureSyncSelection() Then Exit Sub

    On Error GoTo ErrorHandler
    Application.ScreenUpdating = False
    BeginSyncRun "Outlook Push"

    Call HandleOrphanedOutlookIDs(TargetOutlookOnly)
    Call PushAndReconcileMatrix(TargetOutlookOnly)

    EndSyncRun
    ResetEnvironment
    MsgBox BuildSyncCompletionMessage("Outlook Push Complete!"), vbInformation
    Exit Sub

ErrorHandler:
    AppendSyncLog "ERROR", Err.Description
    EndSyncRun
    ResetEnvironment
    MsgBox "Outlook Push Error: " & Err.Description, vbCritical

End Sub
Public Sub SyncOutlookPullOnly()
    If Not EnsureSyncSelection() Then Exit Sub

    On Error GoTo ErrorHandler
    Application.ScreenUpdating = False
    BeginSyncRun "Outlook Pull"

    Call PullNewOutlookEvents

    EndSyncRun
    ResetEnvironment
    MsgBox BuildSyncCompletionMessage("Outlook Pull Complete!"), vbInformation
    Exit Sub

ErrorHandler:
    AppendSyncLog "ERROR", Err.Description
    EndSyncRun
    ResetEnvironment
    MsgBox "Outlook Pull Error: " & Err.Description, vbCritical

End Sub
Public Sub SyncOutlookBidirectional()
    If Not EnsureSyncSelection() Then Exit Sub

    On Error GoTo ErrorHandler
    Application.ScreenUpdating = False
    BeginSyncRun "Outlook Bidirectional Sync"

    Call HandleOrphanedOutlookIDs(TargetOutlookOnly)
    Call PullNewOutlookEvents
    Call PushAndReconcileMatrix(TargetOutlookOnly)

    EndSyncRun
    ResetEnvironment
    MsgBox BuildSyncCompletionMessage("Outlook Bidirectional Sync Complete!"), vbInformation
    Exit Sub

ErrorHandler:
    AppendSyncLog "ERROR", Err.Description
    EndSyncRun
    ResetEnvironment
    MsgBox "Outlook Sync Error: " & Err.Description, vbCritical

End Sub
' =========================================================================
' 3. ADAPTIVE INTELLIGENT CLEANUP SUB-SYSTEMS
' =========================================================================
Private Sub HandleOrphanedOutlookIDs(ByVal target As SyncTarget)
    Dim olApp As Outlook.Application
    Dim olNS As Outlook.Namespace
    Dim tblEvents As ListObject
    Dim tblConfig As ListObject
    Dim configRow As ListRow
    Dim fso As New Scripting.FileSystemObject
    Dim absoluteVaultPath As String
    Dim loopFolder As Scripting.Folder
    Dim loopFile As Scripting.File
    Dim evt As CalendarEvent
    Dim calPath As String
    Dim subPath As String
    
    Set tblEvents = GetActiveEventTable()
    Set tblConfig = GetActiveConfigTable()
    If tblEvents Is Nothing Or tblConfig Is Nothing Then
        Exit Sub
    End If
    absoluteVaultPath = ResolveAbsolutePath(GetGlobalSetting("Base MD Vault Path"))
    
    If target = TargetOutlookOnly Or target = TargetBothEcosystems Then
        Set olApp = New Outlook.Application
        Set olNS = olApp.GetNamespace("MAPI")
    End If
    
    ' SYSTEM RULE: If file exists in vault but its ID is missing from Excel, strip ID matching rules
    If target = TargetMarkdownOnly Or target = TargetBothEcosystems Then
        For Each configRow In tblConfig.ListRows
            If UCase(configRow.Range(1, 1).value) = "TRUE" Then
                calPath = configRow.Range(1, 3).value
                subPath = absoluteVaultPath & "\" & Replace(calPath, "\", "_")
                
                If fso.FolderExists(subPath) Then
                    Set loopFolder = fso.GetFolder(subPath)
                    For Each loopFile In loopFolder.Files
                        If LCase(fso.GetExtensionName(loopFile.name)) = "md" Then
                            ReadMarkdownFile loopFile.path, evt, fso
                            If Trim(evt.EntryID) <> "" Then
                                ' If Excel has completely lost track of this entry ID, clear out the asset mapping
                                If CheckEntryExists(evt.EntryID, tblEvents) Is Nothing Then
                                    evt.EntryID = ""
                                    Call WriteMarkdownFile(loopFile.path, evt, fso)
                                    mSyncStats.ModifiedEvents = mSyncStats.ModifiedEvents + 1
                                    AppendSyncLog "MODIFIED", "Cleared orphaned EventID in markdown: " & loopFile.path
                                End If
                            End If
                        End If
                    Next loopFile
                End If
            End If
        Next configRow
    End If
End Sub

' =========================================================================
' 4. OUTBOUND RECONCILIATION ENGINE WITH HARD REMOVAL MATRIX
' =========================================================================
Private Sub PushAndReconcileMatrix(ByVal target As SyncTarget)
    Dim olApp As Outlook.Application
    Dim olNS As Outlook.Namespace
    Dim tblEvents As ListObject
    Dim tblConfig As ListObject
    Dim row As ListRow
    Dim fso As New Scripting.FileSystemObject
    Dim filterStart As Date
    Dim filterEnd As Date
    Dim absoluteVaultPath As String
    Dim evt As CalendarEvent
    Dim currentRowCount As Long
    Dim totalRows As Long
    
    absoluteVaultPath = ResolveAbsolutePath(GetGlobalSetting("Base MD Vault Path"))
    GetSyncFilters filterStart, filterEnd
    Set tblEvents = GetActiveEventTable()
    If tblEvents Is Nothing Then
        Exit Sub
    End If

    Set tblConfig = GetActiveConfigTable()

    If target = TargetMarkdownOnly Or target = TargetBothEcosystems Then
        If Not tblConfig Is Nothing Then
            EnsureVaultAndCalendarFolders tblConfig, absoluteVaultPath, fso
        End If
    End If
    
    If tblEvents.DataBodyRange Is Nothing Then
        Exit Sub
    End If
    totalRows = tblEvents.ListRows.Count
    
    If target = TargetOutlookOnly Or target = TargetBothEcosystems Then
        Set olApp = New Outlook.Application
        Set olNS = olApp.GetNamespace("MAPI")
    End If
    
    For Each row In tblEvents.ListRows
        If Not row.Range.EntireRow.Hidden Then
            currentRowCount = currentRowCount + 1
            Application.StatusBar = "Running deep structural reconciliation engine: " & currentRowCount & " of " & totalRows
            Call MapRowToEventStructure(row, tblEvents, absoluteVaultPath, evt)
            
            ' SYSTEM RULE: Missing or cleared start date triggers active server/vault structural erasure
            If evt.StartTime = DateSerial(1900, 1, 1) Or evt.StartTime = 0 Then
                Call ProcessHardErasureRules(evt, row, tblEvents, olNS, fso, target)
            ElseIf evt.StartTime >= filterStart And evt.StartTime <= filterEnd Then
                Call ReconcileSingleEvent(evt, row, tblEvents, olNS, fso, target, absoluteVaultPath)
            End If
        End If
    Next row
End Sub

Private Sub ProcessHardErasureRules(ByRef evt As CalendarEvent, ByRef row As ListRow, ByRef tbl As ListObject, ByRef olNS As Outlook.Namespace, ByRef fso As Scripting.FileSystemObject, ByVal target As SyncTarget)
    Dim olAppt As Outlook.AppointmentItem
    
    ' A. Server-Side Deletion Logic
    If (target = TargetOutlookOnly Or target = TargetBothEcosystems) And Trim(evt.EntryID) <> "" Then
        On Error Resume Next
        Set olAppt = olNS.GetItemFromID(evt.EntryID)
        If Not olAppt Is Nothing Then
            olAppt.Delete
            row.Range(1, tbl.ListColumns("Event ID").Index).value = ""
            evt.EntryID = ""
            mSyncStats.DeletedEvents = mSyncStats.DeletedEvents + 1
            AppendSyncLog "DELETED", "Deleted Outlook event: " & Trim(evt.Subject)
        End If
        On Error GoTo 0
    End If
    
    ' B. Vault Metadata Stripping Execution Matrix
    If (target = TargetMarkdownOnly Or target = TargetBothEcosystems) And fso.FileExists(evt.DerivedMDPath) Then
        ' Re-write markdown file with completely stripped timeline front-matter boundaries
        Call WriteMarkdownFile(evt.DerivedMDPath, evt, fso)
    End If
End Sub

' =========================================================================
' 5. PRODUCTION PIPELINES & PARSERS
' =========================================================================
Private Sub ReconcileSingleEvent(ByRef evt As CalendarEvent, ByRef row As ListRow, ByRef tbl As ListObject, ByRef olNS As Outlook.Namespace, ByRef fso As Scripting.FileSystemObject, ByVal target As SyncTarget, ByVal basePath As String)
    Dim olFolder As Outlook.Folder
    Dim olAppt As Outlook.AppointmentItem
    Dim mdFileExists As Boolean
    Dim isNewItem As Boolean
    Dim isAllDay As Boolean
    Dim defaultDurationMinutes As Variant
    Dim reminderBeforeMinutes As Variant
    Dim intendedEnd As Variant
    Dim shouldCountModified As Boolean
    Dim desiredFilename As String
    Dim subFolder As String
    
    isNewItem = False
    defaultDurationMinutes = GetOptionalLongSetting("Default Event Duration (Minutes)")
    reminderBeforeMinutes = GetOptionalLongSetting("Notification Before (Minutes)")
    subFolder = basePath & "\" & Replace(evt.CalendarPath, "\", "_")
    
    If target = TargetMarkdownOnly Or target = TargetBothEcosystems Then
        mdFileExists = fso.FileExists(evt.DerivedMDPath)
        If mdFileExists Then
            If fso.GetFile(evt.DerivedMDPath).DateLastModified > Now - 0.0002 Then
                ReadMarkdownFile evt.DerivedMDPath, evt, fso
                WriteEventStructureToRow row, tbl, evt
            End If
        End If
    End If
    
    If target = TargetOutlookOnly Or target = TargetBothEcosystems Then
        Set olFolder = GetFolderFromPath(evt.CalendarPath, olNS)
        If Not olFolder Is Nothing Then
            On Error Resume Next
            If Trim(evt.EntryID) <> "" Then
                Set olAppt = olNS.GetItemFromID(evt.EntryID)
            End If
            On Error GoTo 0
            
            If olAppt Is Nothing Then
                Set olAppt = olFolder.Items.Add(olAppointmentItem)
                isNewItem = True
            End If
            
            With olAppt
                If Not isNewItem Then
                    shouldCountModified = Not AppointmentMatchesEvent(olAppt, evt, GetEffectiveOutlookEnd(evt, defaultDurationMinutes), reminderBeforeMinutes)
                End If

                If Not isNewItem And mdFileExists Then
                    If .LastModificationTime > fso.GetFile(evt.DerivedMDPath).DateLastModified Then
                        evt.Subject = Trim(.Subject)
                        evt.StartTime = .Start
                        If .AllDayEvent Then
                            evt.EndTime = DateAdd("d", -1, .End)
                        Else
                            evt.EndTime = .End
                        End If
                        evt.Body = NormalizeEventBody(.Body)
                        NormalizeCalendarEvent evt
                        WriteEventStructureToRow row, tbl, evt
                        shouldCountModified = True
                    End If
                End If
                
                NormalizeCalendarEvent evt
                isAllDay = IsAllDayStart(evt.StartTime)
                intendedEnd = GetEffectiveOutlookEnd(evt, defaultDurationMinutes)
                .Subject = evt.Subject
                .Start = evt.StartTime
                .AllDayEvent = isAllDay
                
                If Not IsEmpty(intendedEnd) Then
                    .End = CDate(intendedEnd)
                End If

                If Not IsEmpty(reminderBeforeMinutes) Then
                    .ReminderSet = True
                    .ReminderMinutesBeforeStart = CLng(reminderBeforeMinutes)
                End If
                .Body = evt.Body
                SyncOutlookAttachments olAppt, evt.Attachments, fso
                .Save
                
                If Trim(evt.EntryID) = "" Then
                    evt.EntryID = .EntryID
                    row.Range(1, tbl.ListColumns("Event ID").Index).value = evt.EntryID
                End If

                If isNewItem Then
                    mSyncStats.AddedEvents = mSyncStats.AddedEvents + 1
                    AppendSyncLog "ADDED", "Created Outlook event: " & Trim(evt.Subject)
                ElseIf shouldCountModified Then
                    mSyncStats.ModifiedEvents = mSyncStats.ModifiedEvents + 1
                    AppendSyncLog "MODIFIED", "Updated Outlook event: " & Trim(evt.Subject)
                End If
            End With
        End If
    End If

    If target = TargetMarkdownOnly Or target = TargetBothEcosystems Then
        If Not fso.FolderExists(subFolder) Then
            CreateFolderStructure subFolder, fso
        End If

        desiredFilename = GenerateChronologicalName(evt.StartTime, evt.Subject)
        If evt.SavedMDFilename <> desiredFilename Then
            Dim oldPath As String
            oldPath = subFolder & "\" & evt.SavedMDFilename
            If fso.FileExists(oldPath) Then
                fso.MoveFile oldPath, subFolder & "\" & desiredFilename
            End If
            evt.SavedMDFilename = desiredFilename
            row.Range(1, tbl.ListColumns("Markdown Filename").Index).value = desiredFilename
            evt.DerivedMDPath = subFolder & "\" & desiredFilename
        End If

        EnsureParentFolderForFile evt.DerivedMDPath, fso
        Call WriteMarkdownFile(evt.DerivedMDPath, evt, fso)
        If isNewItem Then
            AppendSyncLog "ADDED", "Wrote markdown event file: " & evt.DerivedMDPath
        ElseIf shouldCountModified Then
            AppendSyncLog "MODIFIED", "Wrote markdown event file: " & evt.DerivedMDPath
        End If
    End If
End Sub

Sub PullNewOutlookEvents()
    Dim olApp As Outlook.Application
    Dim olNS As Outlook.Namespace
    Dim tblEvents As ListObject
    Dim tblConfig As ListObject
    Dim filterStart As Date
    Dim filterEnd As Date
    
    GetSyncFilters filterStart, filterEnd
    Set olApp = New Outlook.Application
    Set olNS = olApp.GetNamespace("MAPI")
    Set tblEvents = GetActiveEventTable()
    Set tblConfig = GetActiveConfigTable()

    If tblEvents Is Nothing Or tblConfig Is Nothing Then
        Exit Sub
    End If
    
    IngestNewOutlookPipeline tblConfig, tblEvents, olNS, filterStart, filterEnd
End Sub

Sub PullNewMarkdownEvents()
    Dim tblEvents As ListObject
    Dim tblConfig As ListObject
    Dim fso As New Scripting.FileSystemObject
    Dim absoluteVaultPath As String
    
    absoluteVaultPath = ResolveAbsolutePath(GetGlobalSetting("Base MD Vault Path"))
    Set tblConfig = GetActiveConfigTable()
    Set tblEvents = GetActiveEventTable()

    If tblEvents Is Nothing Or tblConfig Is Nothing Then
        Exit Sub
    End If
    
    ProvisionSelectedDirectories tblConfig, absoluteVaultPath, fso
    IngestNewMarkdownPipeline tblConfig, tblEvents, absoluteVaultPath, fso
End Sub

Private Sub ReadMarkdownFile(ByVal path As String, ByRef evt As CalendarEvent, ByRef fso As Scripting.FileSystemObject)
    Dim txtStream As TextStream
    Dim content As String
    Dim lines() As String
    Dim line As Variant
    Dim isFrontMatter As Boolean
    Dim cleanBody As String
    
    Set txtStream = fso.OpenTextFile(path, ForReading, False, TristateTrue)
    content = txtStream.ReadAll
    txtStream.Close

    evt.EntryID = ""
    evt.Subject = ""
    evt.StartTime = 0
    evt.EndTime = 0
    evt.Body = ""
    
    lines = Split(content, vbCrLf)
    isFrontMatter = False
    cleanBody = ""
    
    For Each line In lines
        If Trim(line) = "---" Then
            isFrontMatter = Not isFrontMatter
        Else
            If isFrontMatter Then
                If InStr(line, "Subject:") = 1 Then
                    evt.Subject = Trim(Mid(line, 9))
                End If
                If InStr(line, "Start:") = 1 Then
                    evt.StartTime = CDate(Trim(Mid(line, 7)))
                End If
                If InStr(line, "End:") = 1 Then
                    evt.EndTime = CDate(Trim(Mid(line, 5)))
                End If
                If InStr(line, "EventID:") = 1 Then
                    evt.EntryID = Trim(Mid(line, 9))
                End If
            Else
                cleanBody = cleanBody & line & vbCrLf
            End If
        End If
    Next line
    evt.Body = NormalizeEventBody(cleanBody)
    NormalizeCalendarEvent evt
End Sub

Private Sub WriteMarkdownFile(ByVal path As String, ByRef evt As CalendarEvent, ByRef fso As Scripting.FileSystemObject)
    Dim txtStream As TextStream
    NormalizeCalendarEvent evt
    Set txtStream = fso.CreateTextFile(path, True, True)
    
    With txtStream
        .WriteLine "---"
        If Trim(evt.EntryID) <> "" Then
            .WriteLine "EventID: " & Trim(evt.EntryID)
        End If
        .WriteLine "Subject: " & Trim(evt.Subject)
        ' SYSTEM RULE: Omit dates completely from output headers if cleared
        If HasEventDate(evt.StartTime) Then
            .WriteLine "Start: " & evt.StartTime
            If HasEventDate(evt.EndTime) Then
                .WriteLine "End: " & evt.EndTime
            End If
        End If
        .WriteLine "TargetCalendar: " & Trim(evt.CalendarPath)
        .WriteLine "---"
        .WriteLine evt.Body
        .Close
    End With
End Sub

Private Sub MapRowToEventStructure(ByRef row As ListRow, ByRef tbl As ListObject, ByVal basePath As String, ByRef evt As CalendarEvent)
    Dim sTime As Variant
    Dim eTime As Variant
    
    With evt
        .EntryID = Trim(CStr(row.Range(1, tbl.ListColumns("Event ID").Index).value))
        .CalendarPath = Trim(CStr(row.Range(1, tbl.ListColumns("Target Calendar Path").Index).value))
        .Subject = Trim(CStr(row.Range(1, tbl.ListColumns("Subject").Index).value))
        
        sTime = row.Range(1, tbl.ListColumns("Start Time").Index).value
        If IsDate(sTime) Then
            .StartTime = CDate(sTime)
        Else
            .StartTime = 0
        End If
        
        eTime = row.Range(1, tbl.ListColumns("End Time").Index).value
        If IsDate(eTime) Then
            .EndTime = CDate(eTime)
        Else
            .EndTime = 0
        End If
        
        .Body = NormalizeEventBody(CStr(row.Range(1, tbl.ListColumns("Body").Index).value))
        .Attachments = Trim(CStr(row.Range(1, tbl.ListColumns("Attachments").Index).value))
        .SavedMDFilename = Trim(CStr(row.Range(1, tbl.ListColumns("Markdown Filename").Index).value))
        NormalizeCalendarEvent evt
        
        If .SavedMDFilename = "" Then
            .SavedMDFilename = GenerateChronologicalName(.StartTime, .Subject)
            row.Range(1, tbl.ListColumns("Markdown Filename").Index).value = .SavedMDFilename
        End If
        .DerivedMDPath = basePath & "\" & Replace(.CalendarPath, "\", "_") & "\" & .SavedMDFilename
    End With
End Sub

Private Sub WriteEventStructureToRow(ByRef row As ListRow, ByRef tbl As ListObject, ByRef evt As CalendarEvent)
    NormalizeCalendarEvent evt
    row.Range(1, tbl.ListColumns("Subject").Index).value = Trim(evt.Subject)
    
    If evt.StartTime <> 0 Then
        row.Range(1, tbl.ListColumns("Start Time").Index).value = evt.StartTime
    Else
        row.Range(1, tbl.ListColumns("Start Time").Index).value = ""
    End If
    
    If evt.EndTime <> 0 Then
        row.Range(1, tbl.ListColumns("End Time").Index).value = evt.EndTime
    Else
        row.Range(1, tbl.ListColumns("End Time").Index).value = ""
    End If
    
    row.Range(1, tbl.ListColumns("Body").Index).value = evt.Body
End Sub

Private Sub IngestNewOutlookPipeline(ByRef tblConfig As ListObject, ByRef tblEvents As ListObject, ByRef olNS As Outlook.Namespace, ByVal filterStart As Date, ByVal filterEnd As Date)
    Dim configRow As ListRow
    Dim olFolder As Outlook.Folder
    Dim olItems As Outlook.Items
    Dim olAppt As Outlook.AppointmentItem
    Dim calPath As String
    
    If tblConfig.DataBodyRange Is Nothing Then
        Exit Sub
    End If
    
    For Each configRow In tblConfig.ListRows
        If UCase(configRow.Range(1, 1).value) = "TRUE" Then
            calPath = Trim(CStr(configRow.Range(1, 3).value))
            Set olFolder = GetFolderFromPath(calPath, olNS)
            
            If Not olFolder Is Nothing Then
                Set olItems = olFolder.Items
                olItems.IncludeRecurrences = True
                
                For Each olAppt In olItems
                    If olAppt.Start >= filterStart And olAppt.Start <= filterEnd Then
                        If CheckEntryExists(olAppt.EntryID, tblEvents) Is Nothing Then
                            Call CreateRowFromOutlook(tblEvents, olAppt, calPath)
                        End If
                    End If
                Next olAppt
            End If
        End If
    Next configRow
End Sub

Private Sub IngestNewMarkdownPipeline(ByRef tblConfig As ListObject, ByRef tblEvents As ListObject, ByVal basePath As String, ByRef fso As Scripting.FileSystemObject)
    Dim configRow As ListRow
    Dim loopFolder As Scripting.Folder
    Dim loopFile As Scripting.File
    Dim subPath As String
    Dim calPath As String
    Dim evt As CalendarEvent
    Dim correctedName As String
    
    If tblConfig.DataBodyRange Is Nothing Then
        Exit Sub
    End If
    
    For Each configRow In tblConfig.ListRows
        If UCase(configRow.Range(1, 1).value) = "TRUE" Then
            calPath = Trim(CStr(configRow.Range(1, 3).value))
            subPath = basePath & "\" & Replace(calPath, "\", "_")
            
            If fso.FolderExists(subPath) Then
                Set loopFolder = fso.GetFolder(subPath)
                For Each loopFile In loopFolder.Files
                    If LCase(fso.GetExtensionName(loopFile.name)) = "md" Then
                        evt.EntryID = ""
                        evt.Subject = ""
                        ReadMarkdownFile loopFile.path, evt, fso
                        
                        If Trim(evt.Subject) <> "" Then
                            If CheckEntryExists(evt.EntryID, tblEvents) Is Nothing And CheckSubjectExists(evt.Subject, tblEvents) Is Nothing Then
                                correctedName = GenerateChronologicalName(evt.StartTime, evt.Subject)
                                If loopFile.name <> correctedName Then
                                    On Error Resume Next
                                    loopFile.name = correctedName
                                    On Error GoTo 0
                                    mSyncStats.ModifiedEvents = mSyncStats.ModifiedEvents + 1
                                    AppendSyncLog "MODIFIED", "Renamed markdown event file to " & correctedName
                                End If
                                evt.SavedMDFilename = correctedName
                                Call CreateRowFromMarkdown(tblEvents, evt, calPath)
                            End If
                        End If
                    End If
                Next loopFile
            End If
        End If
    Next configRow
End Sub


Function GenerateChronologicalName(ByVal dt As Date, ByVal subj As String) As String
    Dim ts As String
    
    If dt = 0 Then
        ts = Format(Now, "YYYYMMDD_HHNNSS")
    Else
        ts = Format(dt, "YYYYMMDD_HHNNSS")
    End If
    
    If Trim(subj) = "" Then
        subj = "UnscheduledEvent"
    End If
    
    GenerateChronologicalName = ts & "_" & SanitizeFileName(Trim(subj)) & ".md"
End Function

Private Sub BeginSyncRun(ByVal runName As String)
    mSyncStats.AddedEvents = 0
    mSyncStats.ModifiedEvents = 0
    mSyncStats.DeletedEvents = 0
    mSyncLogBuffer = ""
    mSyncLogFilePath = ""
    mSyncLogEnabled = GetBooleanSetting("Log Sync Actions", True)

    If mSyncLogEnabled Then
        mSyncLogFilePath = BuildSyncLogPath(runName)
        AppendSyncLog "START", runName
    End If
End Sub

Private Sub EndSyncRun()
    If mSyncLogEnabled Then
        AppendSyncLog "SUMMARY", "Added=" & mSyncStats.AddedEvents & ", Modified=" & mSyncStats.ModifiedEvents & ", Deleted=" & mSyncStats.DeletedEvents
        FlushSyncLog
    End If
End Sub

Private Sub AppendSyncLog(ByVal actionName As String, ByVal details As String)
    If Not mSyncLogEnabled Then
        Exit Sub
    End If

    mSyncLogBuffer = mSyncLogBuffer & Format$(Now, "yyyy-mm-dd hh:nn:ss") & " | " & actionName & " | " & details & vbCrLf
End Sub

Private Sub FlushSyncLog()
    Dim fso As New Scripting.FileSystemObject
    Dim ts As TextStream

    If Not mSyncLogEnabled Then
        Exit Sub
    End If

    If Trim(mSyncLogBuffer) = "" Or Trim(mSyncLogFilePath) = "" Then
        Exit Sub
    End If

    On Error Resume Next
    Set ts = fso.CreateTextFile(mSyncLogFilePath, True, True)
    If Not ts Is Nothing Then
        ts.Write mSyncLogBuffer
        ts.Close
    End If
    On Error GoTo 0
End Sub

Private Function BuildSyncLogPath(ByVal runName As String) As String
    Dim fso As New Scripting.FileSystemObject
    Dim logFolder As String

    If Trim(ThisWorkbook.Path) = "" Then
        logFolder = Environ$("TEMP") & "\EventManagerLogs"
    Else
        logFolder = ThisWorkbook.Path & "\logs"
    End If

    If Not fso.FolderExists(logFolder) Then
        CreateFolderStructure logFolder, fso
    End If

    BuildSyncLogPath = logFolder & "\" & SanitizeFileName(runName) & "_" & Format$(Now, "yyyymmdd_hhnnss") & ".log"
End Function

Private Function BuildSyncCompletionMessage(ByVal completionTitle As String) As String
    BuildSyncCompletionMessage = completionTitle & vbCrLf & _
        "Added: " & mSyncStats.AddedEvents & vbCrLf & _
        "Modified: " & mSyncStats.ModifiedEvents & vbCrLf & _
        "Deleted: " & mSyncStats.DeletedEvents
End Function

Private Function EnsureSyncSelection() As Boolean
    Dim tblConfig As ListObject

    Set tblConfig = GetActiveConfigTable()
    If tblConfig Is Nothing Then
        MsgBox "No active ConfigTable found for the current manager sheet.", vbExclamation
        Exit Function
    End If

    If Not HasSelectedConfigStore(tblConfig) Then
        MsgBox "Select at least one True row in ConfigTable_EventManager before syncing.", vbExclamation
        Exit Function
    End If

    EnsureSyncSelection = True
End Function

Private Function HasSelectedConfigStore(ByRef tblConfig As ListObject) As Boolean
    Dim configRow As ListRow

    If tblConfig Is Nothing Then
        Exit Function
    End If

    If tblConfig.DataBodyRange Is Nothing Then
        Exit Function
    End If

    For Each configRow In tblConfig.ListRows
        If UCase$(Trim$(CStr(configRow.Range(1, 1).Value))) = "TRUE" Then
            HasSelectedConfigStore = True
            Exit Function
        End If
    Next configRow
End Function

Private Function GetOptionalLongSetting(ByVal settingName As String) As Variant
    Dim rawValue As String

    rawValue = Trim$(GetGlobalSetting(settingName))
    If rawValue = "" Then
        Exit Function
    End If

    If IsNumeric(rawValue) Then
        GetOptionalLongSetting = CLng(rawValue)
    End If
End Function

Private Function GetBooleanSetting(ByVal settingName As String, Optional ByVal defaultValue As Boolean = False) As Boolean
    Dim rawValue As String

    rawValue = UCase$(Trim$(GetGlobalSetting(settingName)))
    If rawValue = "" Then
        GetBooleanSetting = defaultValue
        Exit Function
    End If

    Select Case rawValue
        Case "TRUE", "YES", "1", "ON"
            GetBooleanSetting = True
        Case "FALSE", "NO", "0", "OFF"
            GetBooleanSetting = False
        Case Else
            GetBooleanSetting = defaultValue
    End Select
End Function

Private Function GetEffectiveOutlookEnd(ByRef evt As CalendarEvent, ByVal durationSetting As Variant) As Variant
    If IsAllDayStart(evt.StartTime) Then
        GetEffectiveOutlookEnd = BuildOutlookAllDayEnd(evt.StartTime, evt.EndTime)
    ElseIf HasEventDate(evt.EndTime) Then
        GetEffectiveOutlookEnd = evt.EndTime
    ElseIf Not IsEmpty(durationSetting) Then
        GetEffectiveOutlookEnd = DateAdd("n", CLng(durationSetting), evt.StartTime)
    End If
End Function

Private Function AppointmentMatchesEvent(ByRef olAppt As Outlook.AppointmentItem, ByRef evt As CalendarEvent, ByVal intendedEnd As Variant, ByVal reminderBeforeMinutes As Variant) As Boolean
    If Trim$(olAppt.Subject) <> Trim$(evt.Subject) Then Exit Function
    If olAppt.Start <> evt.StartTime Then Exit Function
    If olAppt.AllDayEvent <> IsAllDayStart(evt.StartTime) Then Exit Function
    If NormalizeEventBody(olAppt.Body) <> evt.Body Then Exit Function

    If Not IsEmpty(intendedEnd) Then
        If olAppt.End <> CDate(intendedEnd) Then Exit Function
    End If

    If Not IsEmpty(reminderBeforeMinutes) Then
        If olAppt.ReminderSet = False Then Exit Function
        If olAppt.ReminderMinutesBeforeStart <> CLng(reminderBeforeMinutes) Then Exit Function
    End If

    AppointmentMatchesEvent = True
End Function

Private Function NormalizeEventBody(ByVal rawBody As String) As String
    Dim normalized As String

    normalized = Replace(rawBody, vbCrLf, vbLf)
    normalized = Replace(normalized, vbCr, vbLf)

    Do While Len(normalized) > 0 And Left$(normalized, 1) = vbLf
        normalized = Mid$(normalized, 2)
    Loop

    Do While Len(normalized) > 0 And Right$(normalized, 1) = vbLf
        normalized = Left$(normalized, Len(normalized) - 1)
    Loop

    NormalizeEventBody = Replace(normalized, vbLf, vbCrLf)
End Function

Private Function HasEventDate(ByVal dt As Date) As Boolean
    HasEventDate = dt <> 0 And dt <> DateSerial(1900, 1, 1)
End Function

Private Function IsAllDayStart(ByVal dt As Date) As Boolean
    If Not HasEventDate(dt) Then
        Exit Function
    End If

    IsAllDayStart = (dt = DateValue(dt))
End Function

Private Function BuildOutlookAllDayEnd(ByVal startTime As Date, ByVal endTime As Date) As Date
    Dim lastDay As Date

    lastDay = DateValue(startTime)
    If HasEventDate(endTime) And DateValue(endTime) >= lastDay Then
        lastDay = DateValue(endTime)
    End If

    BuildOutlookAllDayEnd = DateAdd("d", 1, lastDay)
End Function

Private Function BuildDefaultTimedEnd(ByVal startTime As Date) As Date
    BuildDefaultTimedEnd = startTime + TimeSerial(0, 30, 0)
End Function

Private Sub NormalizeCalendarEvent(ByRef evt As CalendarEvent)
    evt.Body = NormalizeEventBody(evt.Body)

    If Not HasEventDate(evt.StartTime) Then
        evt.StartTime = 0
        evt.EndTime = 0
        Exit Sub
    End If

    If IsAllDayStart(evt.StartTime) Then
        evt.StartTime = DateValue(evt.StartTime)

        If HasEventDate(evt.EndTime) Then
            evt.EndTime = DateValue(evt.EndTime)
            If evt.EndTime < evt.StartTime Then
                evt.EndTime = evt.StartTime
            End If
        Else
            evt.EndTime = evt.StartTime
        End If
    ElseIf Not HasEventDate(evt.EndTime) Then
        evt.EndTime = 0
    End If
End Sub

Private Sub ProvisionSelectedDirectories(ByRef tblConfig As ListObject, ByVal basePath As String, ByRef fso As Scripting.FileSystemObject)
    EnsureVaultAndCalendarFolders tblConfig, basePath, fso
End Sub

Private Sub EnsureVaultAndCalendarFolders(ByRef tblConfig As ListObject, ByVal basePath As String, ByRef fso As Scripting.FileSystemObject)
    Dim row As ListRow
    Dim targetFolder As String

    If Trim(basePath) <> "" Then
        If Not fso.FolderExists(basePath) Then
            CreateFolderStructure basePath, fso
        End If
    End If

    If tblConfig Is Nothing Then
        Exit Sub
    End If

    If tblConfig.DataBodyRange Is Nothing Then
        Exit Sub
    End If

    For Each row In tblConfig.ListRows
        If UCase(row.Range(1, 1).value) = "TRUE" Then
            targetFolder = basePath & "\" & Replace(Trim(CStr(row.Range(1, 3).value)), "\", "_")
            If Not fso.FolderExists(targetFolder) Then
                CreateFolderStructure targetFolder, fso
            End If
        End If
    Next row
End Sub

Private Sub EnsureParentFolderForFile(ByVal filePath As String, ByRef fso As Scripting.FileSystemObject)
    Dim parentDir As String

    parentDir = fso.GetParentFolderName(filePath)
    If Trim(parentDir) = "" Then
        Exit Sub
    End If

    If Not fso.FolderExists(parentDir) Then
        CreateFolderStructure parentDir, fso
    End If
End Sub

Private Sub SyncOutlookAttachments(ByRef olAppt As Outlook.AppointmentItem, ByVal semiColonList As String, ByRef fso As Scripting.FileSystemObject)
    Dim attList() As String
    Dim i As Long
    
    attList = Split(semiColonList, ";")
    For i = olAppt.Attachments.Count To 1 Step -1
        olAppt.Attachments.Remove i
    Next i
    
    For i = LBound(attList) To UBound(attList)
        If Trim(attList(i)) <> "" And fso.FileExists(Trim(attList(i))) Then
            olAppt.Attachments.Add Trim(attList(i))
        End If
    Next i
End Sub

Function GetFolderFromPath(ByVal fullPath As String, ByRef olNS As Outlook.Namespace) As Outlook.Folder
    Dim pathParts() As String
    Dim storeName As String
    Dim olFolder As Outlook.Folder
    Dim i As Long
    
    If InStr(fullPath, "\") = 0 Then
        Exit Function
    End If
    
    pathParts = Split(Trim(fullPath), "\")
    storeName = pathParts(0)
    
    On Error Resume Next
    Set olFolder = olNS.Stores(storeName).GetRootFolder
    For i = 1 To UBound(pathParts)
        Set olFolder = olFolder.Folders(pathParts(i))
    Next i
    On Error GoTo 0
    
    Set GetFolderFromPath = olFolder
End Function

Function ResolveAbsolutePath(ByVal targetPath As String) As String
    Dim fso As New Scripting.FileSystemObject
    Dim baseDir As String
    
    baseDir = ActiveWorkbook.path
    targetPath = Replace(Trim(targetPath), "/", "\")
    
    If InStr(targetPath, "..\") = 1 Then
        baseDir = fso.GetFolder(baseDir).ParentFolder.path
        targetPath = Mid(targetPath, 4)
    ElseIf InStr(targetPath, ".\") = 1 Then
        targetPath = Mid(targetPath, 3)
    End If
    
    If InStr(targetPath, ":") = 0 Then
        ResolveAbsolutePath = fso.BuildPath(baseDir, targetPath)
    Else
        ResolveAbsolutePath = targetPath
    End If
End Function

Private Sub CreateFolderStructure(ByVal folderPath As String, ByRef fso As Scripting.FileSystemObject)
    Dim parentDir As String
    
    If Not fso.FolderExists(folderPath) Then
        parentDir = fso.GetParentFolderName(folderPath)
        If Not fso.FolderExists(parentDir) Then
            Call CreateFolderStructure(parentDir, fso)
        End If
        fso.CreateFolder folderPath
    End If
End Sub

Function SanitizeFileName(ByVal fileName As String) As String
    Dim illegalChars As Variant
    Dim i As Long
    
    illegalChars = Array("\", "/", ":", "*", "?", """", "<", ">", "|")
    For i = LBound(illegalChars) To UBound(illegalChars)
        fileName = Replace(fileName, CStr(illegalChars(i)), "_")
    Next i
    
    SanitizeFileName = Trim(fileName)
End Function

Private Function GetGlobalSetting(ByVal settingName As String) As String
    Dim tblSettings As ListObject

    Set tblSettings = GetSettingsTableForSheet(ResolveContextSheet())
    If tblSettings Is Nothing Then
        Exit Function
    End If

    On Error Resume Next
    GetGlobalSetting = Application.WorksheetFunction.VLookup(Trim(settingName), tblSettings.Range, 2, False)
    On Error GoTo 0
End Function

Private Sub GetSyncFilters(ByRef startDate As Date, ByRef endDate As Date)
    Dim s As String
    Dim e As String
    
    s = GetGlobalSetting("Filter Start Date")
    e = GetGlobalSetting("Filter End Date")
    
    If IsDate(s) Then
        startDate = CDate(s)
    Else
        startDate = DateSerial(1900, 1, 1)
    End If
    
    If IsDate(e) Then
        endDate = CDate(e)
    Else
        endDate = DateSerial(2099, 12, 31)
    End If
End Sub

Private Function CheckEntryExists(ByVal id As String, ByRef tbl As ListObject) As Range
    If Trim(id) = "" Or tbl.DataBodyRange Is Nothing Then
        Exit Function
    End If
    
    On Error Resume Next
    Set CheckEntryExists = tbl.ListColumns("Event ID").DataBodyRange.Find(Trim(id), LookIn:=xlValues, LookAt:=xlWhole)
    On Error GoTo 0
End Function

Private Function CheckSubjectExists(ByVal subj As String, ByRef tbl As ListObject) As Range
    If Trim(subj) = "" Or tbl.DataBodyRange Is Nothing Then
        Exit Function
    End If
    
    On Error Resume Next
    Set CheckSubjectExists = tbl.ListColumns("Subject").DataBodyRange.Find(Trim(subj), LookIn:=xlValues, LookAt:=xlWhole)
    On Error GoTo 0
End Function

Private Sub CreateRowFromOutlook(ByRef tbl As ListObject, ByRef olAppt As Outlook.AppointmentItem, ByVal calPath As String)
    Dim newRow As ListRow
    Dim evt As CalendarEvent

    evt.EntryID = Trim(olAppt.EntryID)
    evt.CalendarPath = Trim(calPath)
    evt.Subject = Trim(olAppt.Subject)
    evt.StartTime = olAppt.Start
    If olAppt.AllDayEvent Then
        evt.EndTime = DateAdd("d", -1, olAppt.End)
    Else
        evt.EndTime = olAppt.End
    End If
    evt.Body = NormalizeEventBody(olAppt.Body)
    NormalizeCalendarEvent evt

    Set newRow = tbl.ListRows.Add
    
    With newRow
        .Range(1, tbl.ListColumns("Event ID").Index).value = evt.EntryID
        .Range(1, tbl.ListColumns("Target Calendar Path").Index).value = evt.CalendarPath
        .Range(1, tbl.ListColumns("Subject").Index).value = evt.Subject
        .Range(1, tbl.ListColumns("Start Time").Index).value = evt.StartTime
        .Range(1, tbl.ListColumns("End Time").Index).value = evt.EndTime
        .Range(1, tbl.ListColumns("Body").Index).value = evt.Body
    End With

    mSyncStats.AddedEvents = mSyncStats.AddedEvents + 1
    AppendSyncLog "ADDED", "Imported Outlook event into table: " & evt.Subject
End Sub

Private Sub CreateRowFromMarkdown(ByRef tbl As ListObject, ByRef evt As CalendarEvent, ByVal calPath As String)
    Dim newRow As ListRow
    evt.CalendarPath = Trim(calPath)
    NormalizeCalendarEvent evt
    Set newRow = tbl.ListRows.Add
    
    With newRow
        .Range(1, tbl.ListColumns("Event ID").Index).value = Trim(evt.EntryID)
        .Range(1, tbl.ListColumns("Target Calendar Path").Index).value = evt.CalendarPath
        .Range(1, tbl.ListColumns("Subject").Index).value = Trim(evt.Subject)
        .Range(1, tbl.ListColumns("Start Time").Index).value = evt.StartTime
        .Range(1, tbl.ListColumns("End Time").Index).value = evt.EndTime
        .Range(1, tbl.ListColumns("Body").Index).value = evt.Body
        .Range(1, tbl.ListColumns("Markdown Filename").Index).value = Trim(evt.SavedMDFilename)
    End With

    mSyncStats.AddedEvents = mSyncStats.AddedEvents + 1
    AppendSyncLog "ADDED", "Imported markdown event into table: " & evt.Subject
End Sub

Private Sub ResetEnvironment()
    Application.ScreenUpdating = True
    Application.StatusBar = False
End Sub


'================================================


Private Sub PrepareAttachmentsFolder()
    Dim fso As Object
    Dim attachFolder As String

    Set fso = CreateObject("Scripting.FileSystemObject")
    attachFolder = ActiveWorkbook.path & "\Attachments"

    If Not fso.FolderExists(attachFolder) Then
        fso.CreateFolder attachFolder
    End If
End Sub
Private Function BuildSettingsTable(ws As Worksheet, ByVal tableSuffix As String) As ListObject

    Const syncHeaderRow As Long = 5
    Const settingsHeaderRow As Long = syncHeaderRow + 1
    Const configHeaderRow As Long = settingsHeaderRow + 10

    ws.Cells.Clear
    ws.Range("A" & settingsHeaderRow & ":B" & settingsHeaderRow).value = Array("Setting Name", "Value")

    Dim tbl As ListObject
    Set tbl = ws.ListObjects.Add(xlSrcRange, ws.Range("A" & settingsHeaderRow & ":B" & (settingsHeaderRow + 8)), , xlYes)
    tbl.name = SETTINGS_TABLE_PREFIX & tableSuffix

    tbl.ListRows(1).Range.value = Array("Mail Action Defaults", "Preview")
    tbl.ListRows(2).Range.value = Array("Force Sync Attachments", "TRUE")
    tbl.ListRows(3).Range.value = Array("Filter Start Date", Date - 1)
    tbl.ListRows(4).Range.value = Array("Filter End Date", "")
    tbl.ListRows(5).Range.value = Array("Base MD Vault Path", "./MarkdownVault")
    tbl.ListRows(6).Range.value = Array("Default Event Duration (Minutes)", "")
    tbl.ListRows(7).Range.value = Array("Notification Before (Minutes)", "")
    tbl.ListRows(8).Range.value = Array("Log Sync Actions", "TRUE")

    ws.Range("A" & configHeaderRow & ":C" & configHeaderRow).value = Array("Select", "Store Name", "Calendar Path")

    Dim cfg As ListObject
    Set cfg = ws.ListObjects.Add(xlSrcRange, ws.Range("A" & configHeaderRow & ":C" & configHeaderRow), , xlYes)
    cfg.name = CONFIG_TABLE_PREFIX & tableSuffix

    Set BuildSettingsTable = cfg

End Function
Private Sub BuildEventsTableLayout(ws As Worksheet)

    Dim shp As Shape

    For Each shp In ws.Shapes
        If shp.Left >= ws.Columns(5).Left Then
            shp.Delete
        End If
    Next shp

    ws.Range(ws.Cells(4, 5), ws.Cells(ws.Rows.Count, ws.Columns.Count)).Clear

End Sub
Private Sub BuildHeaderButtons(ws As Worksheet)

    Dim settingsBtn As Shape
    Dim buttonTop As Double
    Dim buttonWidth As Double

    buttonTop = 4
    buttonWidth = 100

    Set settingsBtn = ws.Shapes.AddShape(msoShapeRoundedRectangle, ws.Range("E1").Left, buttonTop, buttonWidth, 26)
    With settingsBtn

        .name = "Btn_ToggleSettingsPanel"
        .OnAction = "ToggleSettingsPanel"
        .line.Visible = msoFalse
        .Fill.ForeColor.RGB = RGB(95, 95, 95)
        .Placement = xlmove

        With .TextFrame2
            .TextRange.Text = "Settings"
            .TextRange.Font.Size = 10
            .TextRange.Font.Bold = msoTrue
            .TextRange.Font.Fill.ForeColor.RGB = RGB(255, 255, 255)
            .TextRange.ParagraphFormat.Alignment = msoAlignCenter
            .VerticalAnchor = msoAnchorMiddle
        End With
    End With

End Sub

Public Sub CreateNewManagerSheet()

    Dim wsManager As Worksheet
    Dim tblConfig As ListObject
    Dim tableSuffix As String

    Set wsManager = CreateManagerSheet()
    tableSuffix = BuildTableSuffix(wsManager)
 
    PrepareAttachmentsFolder

    ' 1. BUILD CONFIG FIRST (left side)
    Set tblConfig = BuildSettingsTable(wsManager, tableSuffix)

    ' 2. DISCOVER DATA
    DiscoverOutlookCalendarsIntoTable tblConfig
    
    ' 3. EVENTS AREA ON SAME SHEET (one spacer column between config and edit table)
    BuildEventsTableLayout wsManager
    BuildEventTable wsManager, tableSuffix

    ' 4. FINAL UI FIX
    FinalizeUI wsManager

    ' 5. Build Settings button last to avoid autofit/resize drift.
    BuildHeaderButtons wsManager

    wsManager.Activate

    MsgBox "Framework reconfigured successfully!", vbInformation
End Sub

Private Sub DeleteShapeIfExists(ByVal ws As Worksheet, ByVal shapeName As String)
    On Error Resume Next
    ws.Shapes(shapeName).Delete
    On Error GoTo 0
End Sub

Public Sub ToggleSettingsPanel()
    Dim ws As Worksheet
    Dim hideNow As Boolean

    Set ws = ResolveContextSheet()
    If ws Is Nothing Then
        Exit Sub
    End If

    hideNow = Not ws.Columns("A:D").Hidden
    ws.Columns("A:D").Hidden = hideNow

    ws.Activate
    Application.GoTo ws.Range("A1"), True
End Sub
Public Sub RebuildStoreCalendarOnly()

    Dim wsConfig As Worksheet
    Dim tblConfig As ListObject

    Set wsConfig = ResolveContextSheet()
    Set tblConfig = GetConfigTableForSheet(wsConfig)

    If wsConfig Is Nothing Or tblConfig Is Nothing Then
        MsgBox "No manager sheet/config table found.", vbExclamation
        Exit Sub
    End If

    ClearConfigTable tblConfig
    DiscoverOutlookCalendarsIntoTable tblConfig

    MsgBox "Store / Calendar list refreshed.", vbInformation

End Sub
Private Sub DiscoverOutlookCalendarsIntoTable(tblConfig As ListObject)

    Dim olApp As Outlook.Application
    Dim olNS As Outlook.Namespace
    Dim olStore As Outlook.Store
    Dim olFolder As Outlook.Folder

    Dim wsConfig As Worksheet
    Set wsConfig = tblConfig.Parent

    Set olApp = New Outlook.Application
    Set olNS = olApp.GetNamespace("MAPI")

    For Each olStore In olNS.Stores

        For Each olFolder In olStore.GetRootFolder.Folders

            If olFolder.DefaultItemType = olAppointmentItem Then

                ProcessFolderAndSubs olFolder, _
                                     olStore.DisplayName, _
                                     tblConfig, _
                                     olStore.DisplayName & "\" & olFolder.name

            End If

        Next olFolder

    Next olStore

    ' reset selection column
    If Not tblConfig.DataBodyRange Is Nothing Then
        tblConfig.ListColumns("Select").DataBodyRange.value = False
    End If

End Sub
Private Sub ClearConfigTable(tbl As ListObject)

    On Error Resume Next

    If Not tbl.DataBodyRange Is Nothing Then
        tbl.DataBodyRange.Delete
    End If

    On Error GoTo 0

End Sub
Private Sub BuildEventTable(ws As Worksheet, ByVal tableSuffix As String)

    Dim headers As Variant
    Dim tbl As ListObject
    Dim rng As Range

    headers = Array( _
        "Event ID", "Target Calendar Path", "Subject", _
        "Start Time", "End Time", "Body", _
        "Attachments", "Markdown Filename" _
    )

    Set rng = ws.Range(ws.Cells(5, 5), ws.Cells(5, 5 + UBound(headers)))
    rng.value = headers

    Set tbl = ws.ListObjects.Add(xlSrcRange, rng, , xlYes)
    tbl.name = EVENT_TABLE_PREFIX & tableSuffix

    ' Row 4 indicators
    Dim flags As Variant
    
    flags = Array( _
        "Automatic", _
        "Mandatory for NEW (double click)", _
        "Mandatory", _
        "Mandatory (double click)", _
        "Optional (double click)", _
        "Optional", _
        "Optional", _
        "Automatic" _
    )
    
    With ws.Range(ws.Cells(4, 5), ws.Cells(4, 5 + UBound(flags)))
        .value = flags
        .Font.Color = RGB(120, 120, 120) ' gray
        .Font.Bold = True
    End With
    

End Sub
Private Sub FinalizeUI(ws As Worksheet)

    ws.Columns("A:C").AutoFit
    ws.Columns("E:L").AutoFit

    ws.Activate
    ws.Range("E6").Select

    With ActiveWindow
        .FreezePanes = False
        .FreezePanes = True
    End With

End Sub
Private Sub ProcessFolderAndSubs(ByVal currentFolder As Outlook.Folder, ByVal storeName As String, ByRef tbl As ListObject, ByVal currentPath As String)
    Dim newRow As ListRow
    Dim subFolder As Outlook.Folder
    
    Set newRow = tbl.ListRows.Add
    With newRow
        .Range(1, 1).value = "FALSE"
        .Range(1, 2).value = Trim(storeName)
        .Range(1, 3).value = Trim(currentPath)
    End With
    
    If currentFolder.Folders.Count > 0 Then
        For Each subFolder In currentFolder.Folders
            If subFolder.DefaultItemType = olAppointmentItem Then
                Call ProcessFolderAndSubs(subFolder, storeName, tbl, currentPath & "\" & subFolder.name)
            End If
        Next subFolder
    End If
End Sub

