# Sticky Notes Insights

Export active Simple Sticky Notes content into weekly Markdown files, then optionally clear the note bodies after capture. Supports legacy text migration and startup registration.

## Features

- Reads active (non-deleted) notes from the Simple Sticky Notes SQLite database.
- Writes captures into `sticky_notes_insights_YYYY-Www.md` grouped by week and day.
- Prevents duplicate captures for the same timestamp.
- Optional dry run to export without clearing note text.
- Optional migration from the legacy `this week's insights.txt`.
- Optional startup registration via the current user Run key.

## Requirements

- Windows PowerShell
- Simple Sticky Notes installed
- System.Data.SQLite.dll available (the script attempts to locate it; you can provide a path if needed)

## Usage

Basic export and clear:

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File .\sticky_notes_insights.ps1
```

Dry run (export only):

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File .\sticky_notes_insights.ps1 -DryRun
```

Custom database path and output directory:

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File .\sticky_notes_insights.ps1 `
  -NotesDbPath "$env:USERPROFILE\Documents\Simple Sticky Notes\Notes.db" `
  -InsightsOutputDir "D:\LLMRAG"
```

Register startup launcher (current user Run key):

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File .\sticky_notes_insights.ps1 -InstallTask
```

Migrate legacy insights file:

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File .\sticky_notes_insights.ps1 -MigrateLegacyInsights
```

## Parameters

- `-NotesDbPath`: path to the Simple Sticky Notes database.
- `-InsightsOutputDir`: output directory for Markdown files.
- `-SQLiteAssemblyPath`: explicit path to `System.Data.SQLite.dll`.
- `-DryRun`: export only, do not clear note bodies.
- `-MigrateLegacyInsights`: migrate legacy text captures.
- `-InstallTask`: register startup launcher.

## Output Format

- Weekly file: `sticky_notes_insights_YYYY-Www.md`
- Sections by day with timestamped entries per capture.

