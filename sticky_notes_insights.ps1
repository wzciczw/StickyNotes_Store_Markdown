param(
    [switch]$InstallTask,
    [string]$TaskName = "SimpleStickyNotesInsightsStartup",
    [string]$RunTime = "17:00",
    [string]$NotesDbPath = "$env:USERPROFILE\Documents\Simple Sticky Notes\Notes.db",
    [string]$InsightsOutputDir = "D:\LLMRAG",
    [string]$LegacyInsightsFilePath = "$env:USERPROFILE\Documents\this week's insights.txt",
    [string]$LegacyArchiveDir = "D:\LLMRAG\legacy",
    [string]$SQLiteAssemblyPath = "",
    [switch]$MigrateLegacyInsights,
    [switch]$DryRun
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

function Ensure-Directory {
    param([string]$Path)

    if (-not (Test-Path -LiteralPath $Path)) {
        New-Item -Path $Path -ItemType Directory -Force | Out-Null
    }
}

function Ensure-ParentDirectory {
    param([string]$Path)

    $parent = Split-Path -Path $Path -Parent
    if ($parent -and -not (Test-Path -LiteralPath $parent)) {
        New-Item -Path $parent -ItemType Directory -Force | Out-Null
    }
}

function Get-Utf8Encoding {
    return New-Object System.Text.UTF8Encoding($false)
}

function Write-Utf8File {
    param(
        [string]$Path,
        [AllowEmptyString()]
        [string]$Content
    )

    Ensure-ParentDirectory -Path $Path
    [System.IO.File]::WriteAllText($Path, $Content, (Get-Utf8Encoding))
}

function Append-Utf8File {
    param(
        [string]$Path,
        [AllowEmptyString()]
        [string]$Content
    )

    Ensure-ParentDirectory -Path $Path
    [System.IO.File]::AppendAllText($Path, $Content, (Get-Utf8Encoding))
}

function Resolve-SQLiteAssemblyPath {
    param([string]$PreferredPath)

    $candidatePaths = New-Object System.Collections.Generic.List[string]

    if ($PreferredPath) {
        [void]$candidatePaths.Add($PreferredPath)
    }

    [void]$candidatePaths.Add("$env:ProgramFiles\Intel\Intel Connectivity Performance Suite\System.Data.SQLite.dll")
    [void]$candidatePaths.Add("$env:ProgramFiles\Intel\SUR\QUEENCREEK\System.Data.SQLite.dll")

    foreach ($p in $candidatePaths | Select-Object -Unique) {
        if ((Test-Path -LiteralPath $p) -and ([System.IO.Path]::GetExtension($p) -ieq ".dll")) {
            return $p
        }
    }

    $searchRoots = @("$env:ProgramFiles", "${env:ProgramFiles(x86)}")
    foreach ($root in $searchRoots) {
        if (-not (Test-Path -LiteralPath $root)) {
            continue
        }

        $found = Get-ChildItem -Path $root -Filter "System.Data.SQLite.dll" -Recurse -ErrorAction SilentlyContinue |
            Select-Object -First 1 -ExpandProperty FullName

        if ($found) {
            return $found
        }
    }

    throw "Could not find System.Data.SQLite.dll. Pass -SQLiteAssemblyPath explicitly."
}

function Load-SQLiteAssembly {
    param([string]$AssemblyPath)

    $loadedAssembly = [AppDomain]::CurrentDomain.GetAssemblies() |
        Where-Object { $_.GetName().Name -eq "System.Data.SQLite" } |
        Select-Object -First 1

    if ($loadedAssembly) {
        return
    }

    Add-Type -Path $AssemblyPath
}

function Ensure-RichTextSupport {
    $loadedAssembly = [AppDomain]::CurrentDomain.GetAssemblies() |
        Where-Object { $_.GetName().Name -eq "System.Windows.Forms" } |
        Select-Object -First 1

    if ($loadedAssembly) {
        return
    }

    Add-Type -AssemblyName System.Windows.Forms
}

function Convert-NoteDataToText {
    param([byte[]]$RichTextData)

    if (-not $RichTextData -or $RichTextData.Length -eq 0) {
        return ""
    }

    Ensure-RichTextSupport

    $richText = [System.Text.Encoding]::UTF8.GetString($RichTextData)
    if ([string]::IsNullOrWhiteSpace($richText)) {
        return ""
    }

    $textBox = New-Object System.Windows.Forms.RichTextBox
    try {
        $textBox.Rtf = $richText
        return [string]$textBox.Text
    }
    catch {
        return ""
    }
    finally {
        $textBox.Dispose()
    }
}

function Get-NoteBodyText {
    param(
        [AllowEmptyString()]
        [string]$PlainText,
        [byte[]]$RichTextData
    )

    $richTextBody = Convert-NoteDataToText -RichTextData $RichTextData
    if (-not [string]::IsNullOrWhiteSpace($richTextBody)) {
        return $richTextBody.TrimEnd()
    }

    return ([string]$PlainText).TrimEnd()
}

function Get-EmptyNoteData {
    param([byte[]]$SourceRichTextData)

    Ensure-RichTextSupport

    $textBox = New-Object System.Windows.Forms.RichTextBox
    try {
        if ($SourceRichTextData -and $SourceRichTextData.Length -gt 0) {
            $sourceRichText = [System.Text.Encoding]::UTF8.GetString($SourceRichTextData)
            if (-not [string]::IsNullOrWhiteSpace($sourceRichText)) {
                try {
                    $textBox.Rtf = $sourceRichText
                }
                catch {
                    # Fall back to the control's default empty document when existing RTF cannot be loaded.
                }
            }
        }

        $textBox.Clear()
        return ,([System.Text.Encoding]::UTF8.GetBytes($textBox.Rtf))
    }
    finally {
        $textBox.Dispose()
    }
}

function Get-ActiveNotes {
    param([System.Data.SQLite.SQLiteConnection]$Connection)

    $sql = @"
SELECT
    ID,
    COALESCE(TITLE, '') AS TITLE,
    COALESCE(TEXT, '') AS TEXT,
    DATA
FROM NOTES
WHERE DELETED = 0
ORDER BY UPDATED DESC;
"@

    $cmd = $Connection.CreateCommand()
    $cmd.CommandText = $sql
    $reader = $cmd.ExecuteReader()

    $rows = New-Object System.Collections.Generic.List[object]
    try {
        while ($reader.Read()) {
            $dataBytes = @()
            if (-not $reader.IsDBNull($reader.GetOrdinal("DATA"))) {
                $dataBytes = [byte[]]$reader["DATA"]
            }

            $bodyText = Get-NoteBodyText -PlainText ([string]$reader["TEXT"]) -RichTextData $dataBytes
            if ([string]::IsNullOrWhiteSpace($bodyText)) {
                continue
            }

            [void]$rows.Add([pscustomobject]@{
                    Id           = [int]$reader["ID"]
                    Title        = [string]$reader["TITLE"]
                    Text         = $bodyText
                    RichTextData = $dataBytes
                })
        }
    }
    finally {
        $reader.Close()
    }

    return $rows
}

function Clear-ActiveNotesText {
    param(
        [System.Data.SQLite.SQLiteConnection]$Connection,
        [System.Data.SQLite.SQLiteTransaction]$Transaction,
        [object[]]$Notes
    )

    $sql = @"
UPDATE NOTES
SET
    TEXT = '',
    DATA = @Data,
    UPDATED = julianday('now')
WHERE ID = @Id
  AND DELETED = 0;
"@

    $cmd = $Connection.CreateCommand()
    $cmd.Transaction = $Transaction
    $cmd.CommandText = $sql

    [void]$cmd.Parameters.Add("@Data", [System.Data.DbType]::Binary)
    [void]$cmd.Parameters.Add("@Id", [System.Data.DbType]::Int32)

    $affectedRows = 0
    foreach ($note in $Notes) {
        $cmd.Parameters["@Data"].Value = Get-EmptyNoteData -SourceRichTextData $note.RichTextData
        $cmd.Parameters["@Id"].Value = $note.Id
        $affectedRows += $cmd.ExecuteNonQuery()
    }

    return $affectedRows
}

function Get-WeekTag {
    param([datetime]$Now)

    $culture = [System.Globalization.CultureInfo]::InvariantCulture
    $week = $culture.Calendar.GetWeekOfYear($Now, [System.Globalization.CalendarWeekRule]::FirstFourDayWeek, [System.DayOfWeek]::Monday)
    return "{0}-W{1:D2}" -f $Now.Year, $week
}

function Get-WeeklyMarkdownPath {
    param(
        [string]$OutputDir,
        [datetime]$CapturedAt,
        [string]$WeekTag = ""
    )

    Ensure-Directory -Path $OutputDir

    if (-not $WeekTag) {
        $WeekTag = Get-WeekTag -Now $CapturedAt
    }

    return Join-Path $OutputDir ("sticky_notes_insights_{0}.md" -f $WeekTag)
}

function Ensure-WeeklyMarkdownHeader {
    param(
        [string]$FilePath,
        [string]$WeekTag
    )

    if (Test-Path -LiteralPath $FilePath) {
        return
    }

    $header = @(
        "# Sticky Notes Insights - $WeekTag",
        ""
    ) -join "`r`n"

    Write-Utf8File -Path $FilePath -Content $header
}

function Test-CaptureExists {
    param(
        [string]$FilePath,
        [datetime]$CapturedAt
    )

    if (-not (Test-Path -LiteralPath $FilePath)) {
        return $false
    }

    $marker = "<!-- capture: {0} -->" -f $CapturedAt.ToString("yyyy-MM-dd HH:mm:ss")
    $content = Get-Content -LiteralPath $FilePath -Raw -ErrorAction SilentlyContinue
    return $content -like "*$marker*"
}

function Ensure-MarkdownDayHeading {
    param(
        [string]$FilePath,
        [datetime]$CapturedAt
    )

    $dayTag = $CapturedAt.ToString("yyyy-MM-dd")
    $dayHeading = "## $dayTag"

    if (Test-Path -LiteralPath $FilePath) {
        $content = Get-Content -LiteralPath $FilePath -Raw -ErrorAction SilentlyContinue
        if ($content -match ("(?m)^## {0}$" -f [regex]::Escape($dayTag))) {
            return
        }
    }

    Append-Utf8File -Path $FilePath -Content ("`r`n$dayHeading`r`n`r`n")
}

function Append-InsightsMarkdown {
    param(
        [string]$OutputDir,
        [object[]]$Notes,
        [datetime]$CapturedAt,
        [string]$WeekTag = ""
    )

    if (-not $WeekTag) {
        $WeekTag = Get-WeekTag -Now $CapturedAt
    }

    $filePath = Get-WeeklyMarkdownPath -OutputDir $OutputDir -CapturedAt $CapturedAt -WeekTag $WeekTag
    Ensure-WeeklyMarkdownHeader -FilePath $filePath -WeekTag $WeekTag

    if (Test-CaptureExists -FilePath $filePath -CapturedAt $CapturedAt) {
        return [pscustomobject]@{
            FilePath  = $filePath
            Added     = $false
            Duplicate = $true
        }
    }

    Ensure-MarkdownDayHeading -FilePath $filePath -CapturedAt $CapturedAt

    $timeTag = $CapturedAt.ToString("HH:mm:ss")
    $captureMarker = "<!-- capture: {0} -->" -f $CapturedAt.ToString("yyyy-MM-dd HH:mm:ss")

    $lines = New-Object System.Collections.Generic.List[string]
    [void]$lines.Add($captureMarker)

    foreach ($note in $Notes) {
        $title = $note.Title.Trim()
        if (-not $title) {
            $title = "Untitled"
        }

        [void]$lines.Add("### $timeTag - $title")
        [void]$lines.Add("")
        [void]$lines.Add($note.Text.TrimEnd())
        [void]$lines.Add("")
    }

    Append-Utf8File -Path $filePath -Content (($lines -join "`r`n") + "`r`n")

    return [pscustomobject]@{
        FilePath  = $filePath
        Added     = $true
        Duplicate = $false
    }
}

function Parse-LegacyInsightsContent {
    param(
        [AllowEmptyString()]
        [string]$Content
    )

    if ([string]::IsNullOrWhiteSpace($Content)) {
        return @()
    }

    $normalizedContent = $Content -replace "`r`n", "`n"
    $entryPattern = "(?ms)^===== (?<capturedAt>\d{4}-\d{2}-\d{2} \d{2}:\d{2}:\d{2}) \| Week (?<weekTag>\d{4}-W\d{2}) =====\n*(?<body>.*?)(?=^===== |\z)"
    $notePattern = "(?ms)^\[ID (?<id>\d+)\] (?<title>.*)\n(?<text>.*?)(?=^\[ID \d+\] |\z)"

    $entries = New-Object System.Collections.Generic.List[object]
    foreach ($entryMatch in [regex]::Matches($normalizedContent, $entryPattern)) {
        $capturedAt = [datetime]::ParseExact(
            $entryMatch.Groups["capturedAt"].Value,
            "yyyy-MM-dd HH:mm:ss",
            [System.Globalization.CultureInfo]::InvariantCulture
        )
        $weekTag = $entryMatch.Groups["weekTag"].Value
        $body = $entryMatch.Groups["body"].Value.Trim()

        $notes = New-Object System.Collections.Generic.List[object]
        foreach ($noteMatch in [regex]::Matches($body, $notePattern)) {
            $noteText = $noteMatch.Groups["text"].Value.Trim()
            if ([string]::IsNullOrWhiteSpace($noteText)) {
                continue
            }

            [void]$notes.Add([pscustomobject]@{
                    Id    = [int]$noteMatch.Groups["id"].Value
                    Title = $noteMatch.Groups["title"].Value.Trim()
                    Text  = $noteText
                })
        }

        if ($notes.Count -eq 0) {
            continue
        }

        [void]$entries.Add([pscustomobject]@{
                CapturedAt = $capturedAt
                WeekTag    = $weekTag
                Notes      = [object[]]$notes.ToArray()
            })
    }

    return [object[]]$entries.ToArray()
}

function Import-LegacyInsightsFile {
    param(
        [string]$LegacyFilePath,
        [string]$OutputDir,
        [string]$ArchiveDir
    )

    if (-not (Test-Path -LiteralPath $LegacyFilePath)) {
        return [pscustomobject]@{
            LegacyFilePath = $LegacyFilePath
            ImportedCount  = 0
            SkippedCount   = 0
            ArchivePath    = $null
        }
    }

    $content = Get-Content -LiteralPath $LegacyFilePath -Raw -Encoding UTF8
    $entries = @(Parse-LegacyInsightsContent -Content $content)

    $importedCount = 0
    $skippedCount = 0
    foreach ($entry in $entries) {
        $result = Append-InsightsMarkdown -OutputDir $OutputDir -Notes $entry.Notes -CapturedAt $entry.CapturedAt -WeekTag $entry.WeekTag
        if ($result.Added) {
            $importedCount++
        }
        else {
            $skippedCount++
        }
    }

    $archivePath = $null
    if ($entries.Count -gt 0) {
        Ensure-Directory -Path $ArchiveDir
        $archiveName = "{0}.migrated{1}" -f [System.IO.Path]::GetFileNameWithoutExtension($LegacyFilePath), [System.IO.Path]::GetExtension($LegacyFilePath)
        $archivePath = Join-Path $ArchiveDir $archiveName
        Move-Item -LiteralPath $LegacyFilePath -Destination $archivePath -Force
    }

    return [pscustomobject]@{
        LegacyFilePath = $LegacyFilePath
        ImportedCount  = $importedCount
        SkippedCount   = $skippedCount
        ArchivePath    = $archivePath
    }
}

function Install-StartupTask {
    param([string]$TaskNameToInstall)

    $scriptPath = $PSCommandPath
    if (-not $scriptPath) {
        throw "Cannot resolve script path for task registration."
    }

    $runKeyPath = "HKCU:\Software\Microsoft\Windows\CurrentVersion\Run"
    $launcherCommand = ('"{0}" -NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File "{1}"' -f
        "C:\Windows\System32\WindowsPowerShell\v1.0\powershell.exe",
        $scriptPath)

    if (-not (Test-Path -LiteralPath $runKeyPath)) {
        New-Item -Path $runKeyPath -Force | Out-Null
    }

    New-ItemProperty -Path $runKeyPath -Name $TaskNameToInstall -PropertyType String -Value $launcherCommand -Force | Out-Null
    Write-Output "Startup launcher installed in: $runKeyPath\$TaskNameToInstall"
}

if ($InstallTask) {
    Install-StartupTask -TaskNameToInstall $TaskName
    return
}

if ($MigrateLegacyInsights) {
    $migration = Import-LegacyInsightsFile -LegacyFilePath $LegacyInsightsFilePath -OutputDir $InsightsOutputDir -ArchiveDir $LegacyArchiveDir
    if ($migration.ArchivePath) {
        Write-Output "Migrated $($migration.ImportedCount) legacy capture(s) to: $InsightsOutputDir"
        if ($migration.SkippedCount -gt 0) {
            Write-Output "Skipped $($migration.SkippedCount) duplicate legacy capture(s)."
        }
        Write-Output "Archived legacy file to: $($migration.ArchivePath)"
    }
    else {
        Write-Output "No legacy insights file found at: $LegacyInsightsFilePath"
    }
    return
}

if (-not (Test-Path -LiteralPath $NotesDbPath)) {
    throw "Notes DB not found: $NotesDbPath"
}

$resolvedSQLitePath = Resolve-SQLiteAssemblyPath -PreferredPath $SQLiteAssemblyPath
Load-SQLiteAssembly -AssemblyPath $resolvedSQLitePath

$connection = New-Object System.Data.SQLite.SQLiteConnection("Data Source=$NotesDbPath;Version=3;")
$connection.Open()

try {
    $notes = @(Get-ActiveNotes -Connection $connection)
    if ($notes.Count -eq 0) {
        Write-Output "No active note text found. Nothing to export or clear."
        return
    }

    $appendResult = Append-InsightsMarkdown -OutputDir $InsightsOutputDir -Notes $notes -CapturedAt (Get-Date)
    if ($appendResult.Duplicate) {
        Write-Output "Capture already exists in: $($appendResult.FilePath)"
    }
    else {
        Write-Output "Exported $($notes.Count) active note(s) to: $($appendResult.FilePath)"
    }

    if ($DryRun) {
        Write-Output "DryRun enabled. Notes were not cleared."
        return
    }

    $tx = $connection.BeginTransaction()
    try {
        $cleared = Clear-ActiveNotesText -Connection $connection -Transaction $tx -Notes $notes
        $tx.Commit()
        Write-Output "Cleared text in $cleared active note row(s)."
    }
    catch {
        $tx.Rollback()
        throw
    }
}
finally {
    $connection.Close()
}
