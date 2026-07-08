# EventSync (Excel - Outlook - Obsidian)

EventSync is an Excel VBA automation workbook that synchronizes calendar events between:

- Excel Table
- Outlook calendars (via Outlook COM)
- Markdown files in a vault (Obsidian-friendly)

The project uses a manager-sheet model inside `EventSync.xlsm` and stores VBA source in the `vba-files` folder for source control and xVBA tooling.

## Features

- Sync between Excel, Outlook and Markdown
- Outlook-only sync modes (pull, push, bidirectional)
- Markdown-only sync modes (pull, push, bidirectional)
- Event reconciliation by Outlook EntryID
- Markdown front-matter read/write
- Attachment sync to Outlook items
- Ribbon-based command execution

## Repository Layout

- `EventSync.xlsm`: main workbook
- `vba-files/`: VBA source modules (Class/Form/Module)
- `ribbons/customUI14.xml`: custom Ribbon UI definition
- `MarkdownVault/`: markdown target vault (default local path)
- `Attachments/`: local attachment staging folder
- `logs/`: runtime logs
- `xvba_modules/`: xVBA package dependencies
- `package.json`, `config.json`: xVBA tooling metadata

## Manager Sheet Architecture

Each manager sheet is generated as `EventManager_###` and contains:

- Settings table in columns A:B (`SettingsTable_<suffix>`)
- Calendar config table in columns A:C (`ConfigTable_<suffix>`)
- Event table starting at column E (`EventTable_<suffix>`)

Runtime actions resolve context dynamically (active sheet / caller shape) so commands target the correct manager sheet.

## Main VBA Commands

These procedures are exposed for Ribbon execution:

- `CreateNewManagerSheet`
- `RebuildStoreCalendarOnly`
- `SyncAllBidirectional`
- `SyncOutlookBidirectional`
- `SyncOutlookPullOnly`
- `SyncOutlookPushOnly`
- `SyncMarkdownBidirectional`
- `SyncMarkdownPullOnly`
- `SyncMarkdownPushOnly`
- `PreviewSelectedEventsMail`
- `ToggleSettingsPanel`

## Markdown File Format

Event markdown files are written with YAML-like front matter:

```text
---
EventID: <Outlook EntryID>
Subject: <Subject>
Start: <DateTime>
End: <DateTime>
TargetCalendar: <Store\\Calendar\\Subcalendar>
---
<Body>
```

If start/end are cleared in Excel, dates are omitted from front matter.

## Setup

1. Open `EventSync.xlsm` in Excel.
2. Enable macros.
3. Ensure Outlook is installed and configured with at least one calendar store.
4. Use `Create New Manager Sheet` from the Ribbon to initialize a new manager sheet.
5. Use `Rebuild Store (Calendar Only)` if needed to refresh available Outlook calendars.

## Worksheet events

- Handled by ThisWorkbook for all sheets
- Double click to toggle TRUE/FALSE in settings tables
- Double click to show Date/Time picker in Events Table
- Double click to pick target Calendar in Events Table when adding new row

## Dependencies

VBA code uses:

- Outlook Object Model (`Outlook.Application`, `Outlook.Namespace`, etc.)
- FileSystemObject (`Scripting.FileSystemObject`)

If your VBA project uses early binding, ensure the proper references are available in Excel VBA references.

## License
