

<# Outlook-Calendar-Manager.ps1

.SYNOPSIS
Queries, imports, and removes holiday entries in selected users' default Outlook calendars.

.DESCRIPTION
Run on Windows in an STA PowerShell session. The Microsoft.Graph.Authentication,
.Calendar, and .Users modules are required; ImportExcel is optional for .xlsx files.
Click PowerShell modules in the window banner to check, install (current user, from
the PowerShell Gallery), or update them, then restart the tool. The Entra
app must have the consented application permissions needed to read and write calendar
events and Outlook categories and read mailbox settings (for example Calendars.ReadWrite
and MailboxSettings.ReadWrite). Delegated sign-in is not supported. Configure your own
application and tenant IDs in Microsoft Graph Settings. Enter the client secret
in Microsoft Graph Settings to reuse it until the tool closes, or in the per-run password
prompt. The secret is not saved to disk or logged.

The window has three tabs that share the Microsoft Graph settings, export folder, and log:

Query Calendars - Enter one or more UPN / email addresses separated by commas,
semicolons, or new lines, and/or import a CSV / XLSX users file with a UPN or
UserPrincipalName column. Choose a date range, an entry type (all events, all-day
only or timed only) and optional Subject, Category and
Region filters. View query results lists every matching entry with its category,
region and immutable calendar entry ID. The queried users can be reused on the
Import tab and the query results can be selected for removal on the Remove tab.

Import Calendar Entries - Select a users file (or use the Query tab users) and the
.HOL file. Choose a region from the file's headers; a file with only one region
selects it automatically. The category defaults to the region name unless you
enter a custom category. Skip existing holidays compares subject and date on each
calendar and skips matches so repeated imports do not create duplicates.

Remove Calendar Entries - Use the last query results or load an edited Results
export (CSV / XLSX) that contains Target Username and Calendar Entry ID columns.
Select entries in the selection dialog, review them in the Remove tab preview,
and click Confirm Deletion.
Deleted entries cannot be restored by this tool.

Select an existing export folder and edit the filename in Export path. The path's
.csv or .xlsx extension controls both outputs. Each run creates a -Query, -Import
or -Remove pair of Log and Results files. Log captures run details and parsed
holidays; Results captures one row per entry, including its category, region and
immutable Graph event ID when available. Output names are timestamped; existing
files are never overwritten (a -2, -3 suffix is added instead).
Excel runs keep CSV journals in the selected folder until each workbook is saved;
failed Excel exports retain their CSV journals. Import and removal files are created
only after confirmation.

Use the 100%, 125%, or 150% zoom buttons in the banner. Scroll the window when
the enlarged content does not fit on the screen. Open a tab's details link for
instructions, version, and project information. The window remains movable and resizable during
background work. Use Hide log or
Show log to collapse or reopen the log without losing its contents. A second copy
in the same Windows session is blocked; other PowerShell sessions are unaffected.
Settings changes are not persisted.

See README.md for setup, permissions, usage, and important safety information.

.EXAMPLE
powershell.exe -STA -NoProfile -File ".\Outlook-Calendar-Manager.ps1"

.NOTES
  Version:        3.5
  Author:         KNail (https://github.com/knail)
  Creation Date:  2025-08-01
  Purpose/Change: Structured logging, section markup, and improved error reporting
                  2.2 - Added selectable / editable log and audit file location
                  2.3 - Added CSV user lists and Excel audit exports
                  2.4 - Added a live status pane and a separate activity CSV with event IDs
                  3.0 - Added Graph settings, a background import, and paired exports
                  3.1 - Added Query / Import / Remove tabs, duplicate skipping, and category / region columns
                  3.2 - Renamed to Outlook-Calendar-Manager and moved to its own folder with a README
                  3.3 - Removed organization-specific settings and improved duplicate handling
                  3.4 - Added scrollable zoom, tab details, and clearer required-input guidance
                  3.5 - Improved zoom and resize layout and removal table sizing
#>

#Requires -Version 5.1

# ==================================================
# MARK: VS Code Launch
# ==================================================
param([switch]$StartedFromVSCode)

if ($Host.Name -eq 'Visual Studio Code Host') {
    if (-not $PSCommandPath) { throw 'Save and run the entire Outlook Calendar Manager script file instead of running a selection in VS Code.' }
    $PowerShellFile = if ($PSVersionTable.PSEdition -eq 'Desktop') { 'powershell.exe' } else { 'pwsh.exe' }
    $PowerShellPath = Join-Path $PSHOME $PowerShellFile
    # Keep the WinForms message loop independent of the editor's run pipeline.
    $LaunchInfo = [Diagnostics.ProcessStartInfo]::new($PowerShellPath, "-NoProfile -STA -File `"$PSCommandPath`" -StartedFromVSCode")
    $LaunchInfo.UseShellExecute = $False
    $LaunchInfo.CreateNoWindow = $True
    $AppProcess = [Diagnostics.Process]::Start($LaunchInfo)
    $AppProcess.Dispose()
    return
}
# ==================================================
# ^^^^^ VS Code Launch ^^^^^
# ==================================================

# ==================================================
# MARK: Script Configuration
# ==================================================
$ScriptStartTime = Get-Date
$ScriptVersion = '3.5'
$LogTimeStamp = $ScriptStartTime.ToString('yyyy-MM-dd_HHmm')
$LogDirectory = 'C:\Scripts'
$DefaultExportName = "$LogTimeStamp-Outlook-Calendar-Manager.csv"
$ClientId = ''
$TenantId = ''
$LogColumns = @('Date Time', 'Action Performed', 'Activity', 'Level', 'Target Username', 'Calendar Entry ID', 'Message')
$ResultColumns = @('Date Time', 'Action Performed', 'Activity', 'Target Username', 'Subject', 'Start', 'End', 'All Day', 'Category', 'Region', 'Show As', 'Calendar Entry ID', 'Message')
$EntryColumns = @('Target Username', 'Subject', 'Start', 'End', 'All Day', 'Category', 'Region', 'Show As', 'Calendar Entry ID')
# PowerShell modules listed in the PowerShell Modules dialog. Microsoft Graph modules must stay on the same version.
$ModuleCatalog = @(
    [pscustomobject]@{ Name = 'Microsoft.Graph.Authentication'; Purpose = 'Connect to Microsoft Graph'; Required = $True }
    [pscustomobject]@{ Name = 'Microsoft.Graph.Calendar'; Purpose = 'Query, create, and remove calendar entries'; Required = $True }
    [pscustomobject]@{ Name = 'Microsoft.Graph.Users'; Purpose = 'Mailbox time zones and Outlook categories'; Required = $True }
    [pscustomobject]@{ Name = 'ImportExcel'; Purpose = 'Read and write .xlsx files (CSV works without it)'; Required = $False }
)
# ==================================================
# ^^^^^ Script Configuration ^^^^^
# ==================================================

# ==================================================
# MARK: Helper Functions
# ==================================================
# ========================================
# MARK: Export Paths and Writers
# ========================================
function Resolve-LogFilePath {
    param([string]$Path, [string]$SelectedFolder, [bool]$CanExportExcel, [string]$TimeStamp, [string]$Operation = 'Import')

    if (-not $SelectedFolder) { throw 'Select a Logs / Results folder before continuing.' }
    if ([string]::IsNullOrWhiteSpace($Path)) { throw 'Enter an export filename.' }
    $Candidate = [Environment]::ExpandEnvironmentVariables($Path.Trim().Trim('"'))
    if (-not [IO.Path]::IsPathRooted($Candidate)) {
        $Candidate = Join-Path -Path $SelectedFolder -ChildPath $Candidate
    }
    $FullPath = [IO.Path]::GetFullPath($Candidate)
    $Directory = [IO.Path]::GetDirectoryName($FullPath)
    if (-not $Directory -or $Directory.TrimEnd('\') -ne $SelectedFolder.TrimEnd('\') -or -not [IO.Directory]::Exists($Directory)) {
        throw 'Use the Folder button to select an existing export folder. You can rename the file in Export path.'
    }
    $FileName = [IO.Path]::GetFileNameWithoutExtension($FullPath)
    if (-not $FileName -or $FileName.IndexOfAny([IO.Path]::GetInvalidFileNameChars()) -ge 0) {
        throw 'Enter a valid filename before the extension.'
    }
    $Extension = [IO.Path]::GetExtension($FullPath).ToLowerInvariant()
    if (-not $Extension) { $Extension = '.csv' }
    if ($Extension -notin '.csv', '.xlsx') { throw 'Use a .csv or .xlsx extension.' }
    if ($Extension -eq '.xlsx' -and -not $CanExportExcel) {
        throw 'Excel export requires ImportExcel (Export-Excel). Choose .csv or install the module and reopen the importer.'
    }
    if ($FileName -notmatch '^\d{4}-\d{2}-\d{2}_\d{4}-') { $FileName = "$TimeStamp-$FileName" }
    # Never overwrite an earlier run: add -2, -3, ... until both output names are free.
    for ($Number = 1; ; $Number++) {
        $Suffix = if ($Number -gt 1) { "-$Number" } else { '' }
        $LogPath = Join-Path -Path $Directory -ChildPath "$FileName-$Operation-Log$Suffix$Extension"
        $ResultsPath = Join-Path -Path $Directory -ChildPath "$FileName-$Operation-Results$Suffix$Extension"
        if (-not [IO.File]::Exists($LogPath) -and -not [IO.File]::Exists($ResultsPath)) { break }
    }
    [PSCustomObject]@{
        BasePath    = Join-Path -Path $Directory -ChildPath "$FileName$Extension"
        LogPath     = $LogPath
        ResultsPath = $ResultsPath
        IsExcel     = $Extension -eq '.xlsx'
    }
}

function Initialize-LogFile {
    param([string]$Path, [string[]]$Columns)

    $Stream = [IO.File]::Open($Path, [IO.FileMode]::CreateNew, [IO.FileAccess]::Write, [IO.FileShare]::Read)
    try {
        $Writer = [IO.StreamWriter]::new($Stream, [Text.UTF8Encoding]::new($True))
        try {
            $Writer.WriteLine((($Columns | ForEach-Object { '"' + $_ + '"' }) -join ','))
        } finally {
            $Writer.Dispose()
        }
    } finally {
        $Stream.Dispose()
    }
}

function Export-LogEntries {
    param([string]$Path, [object[]]$Entries)
    $Entries | Export-Csv -LiteralPath $Path -Encoding UTF8 -Append -NoTypeInformation -ErrorAction Stop
}

function Export-ExcelAuditLog {
    param([string]$CsvPath, [string]$ExcelPath, [string[]]$Columns, [string]$SheetName)

    $BaseName = [IO.Path]::GetFileNameWithoutExtension($ExcelPath)
    $TemporaryPath = Join-Path ([IO.Path]::GetDirectoryName($ExcelPath)) "$BaseName-$([guid]::NewGuid().ToString('N')).xlsx"
    $AuditData = [Data.DataTable]::new()
    try {
        # Keep IDs, dates and user-provided text as strings, not Excel formulas or numbers.
        foreach ($Column in $Columns) { [void]$AuditData.Columns.Add($Column, [string]) }
        Import-Csv -LiteralPath $CsvPath -ErrorAction Stop | ForEach-Object {
            $Values = [object[]]::new($Columns.Count)
            $CsvRow = $_
            for ($Index = 0; $Index -lt $Columns.Count; $Index++) { $Values[$Index] = $CsvRow.($Columns[$Index]) }
            [void]$AuditData.Rows.Add($Values)
        }
        ImportExcel\Export-Excel -Path $TemporaryPath -InputObject $AuditData -WorksheetName $SheetName -TableName $SheetName -TableStyle Light21 -FreezeTopRow -ErrorAction Stop -WarningAction Stop
        [IO.File]::Move($TemporaryPath, $ExcelPath)
    } finally {
        $AuditData.Dispose()
        if ([IO.File]::Exists($TemporaryPath)) { Remove-Item -LiteralPath $TemporaryPath -ErrorAction Continue }
    }
}
# ========================================
# ^^^^^ Export Paths and Writers ^^^^^
# ========================================

# ========================================
# MARK: Worker Messages and Journaling
# ========================================
function Write-Log {
    param(
        [string]$Message, [string]$Level = 'INFO', [string]$Section = 'General',
        [string]$Activity = '', [string]$Target = '', [string]$CalendarEntryId = ''
    )
    $Entry = [PSCustomObject][ordered]@{
        'Date Time'         = Get-Date -Format 'yyyy-MM-dd_HHmmss'
        'Action Performed'  = $Activity
        'Activity'          = $Section
        'Level'             = $Level
        'Target Username'   = $Target
        'Calendar Entry ID' = $CalendarEntryId
        'Message'           = $Message
    }
    $Messages.Enqueue(@{ Kind = 'Log'; Entry = $Entry })
    if ($RunState.LogJournal) {
        try { Export-LogEntries -Path $RunState.LogJournal -Entries $Entry } catch {
            throw "Could not write log '$($RunState.LogJournal)'. $($_.Exception.Message)"
        }
    } else {
        $RunState.Pending.Add($Entry)
    }
}

function Write-CalendarResult {
    param([string]$User, [PSObject]$Entry, [string]$Action, [string]$Message, [string]$CalendarEntryId, [string]$Activity = 'Calendar Import')

    $Row = [ordered]@{
        'Date Time'        = Get-Date -Format 'yyyy-MM-dd_HHmmss'
        'Action Performed' = $Action
        'Activity'         = $Activity
        'Target Username'  = $User
    }
    foreach ($Column in @('Subject', 'Start', 'End', 'All Day', 'Category', 'Region', 'Show As')) {
        $Row[$Column] = if ($Entry) { [string]$Entry.$Column } else { '' }
    }
    $Row['Calendar Entry ID'] = $CalendarEntryId
    $Row['Message'] = $Message
    try { Export-LogEntries -Path $RunState.ResultsJournal -Entries ([PSCustomObject]$Row) } catch {
        $IdInfo = if ($CalendarEntryId) { " Calendar entry ID: $CalendarEntryId." } else { '' }
        throw "Could not write results for '$User' / '$($Row.Subject)' on $($Row.Start). Outcome: $Action.$IdInfo $($_.Exception.Message)"
    }
}

function Request-ImportInput {
    param([string]$Kind, [string]$Message, [string]$Title = '')
    $Reply = [Threading.Tasks.TaskCompletionSource[object]]::new()
    $Messages.Enqueue(@{ Kind = $Kind; Message = $Message; Title = $Title; Reply = $Reply })
    return $Reply.Task.GetAwaiter().GetResult()
}
# ========================================
# ^^^^^ Worker Messages and Journaling ^^^^^
# ========================================

# ========================================
# MARK: Run Exports and Graph Connection
# ========================================
function Initialize-RunExports {
    param($Settings, $RunState, $Summary)

    $Exports = $Settings.Exports
    foreach ($Path in @($Exports.LogPath, $Exports.ResultsPath)) {
        if (Test-Path -LiteralPath $Path -ErrorAction Stop) { throw "Export destination already exists: '$Path'. Choose another filename." }
    }
    $LogJournal = $Exports.LogPath
    $ResultsJournal = $Exports.ResultsPath
    if ($Exports.IsExcel) {
        $RunId = [guid]::NewGuid().ToString('N').Substring(0, 12)
        $LogJournal = [IO.Path]::ChangeExtension($LogJournal, "$RunId.recovery.csv")
        $ResultsJournal = [IO.Path]::ChangeExtension($ResultsJournal, "$RunId.recovery.csv")
    }
    Initialize-LogFile -Path $LogJournal -Columns $Settings.LogColumns
    $RunState.LogJournal = $LogJournal
    $Summary.LogPath = $LogJournal
    if ($RunState.Pending.Count) { Export-LogEntries -Path $LogJournal -Entries $RunState.Pending.ToArray() }
    $RunState.Pending.Clear()
    Initialize-LogFile -Path $ResultsJournal -Columns $Settings.ResultColumns
    $RunState.ResultsJournal = $ResultsJournal
    $Summary.ResultsPath = $ResultsJournal
    Write-Log -Message "Both output journals are writable in '$([IO.Path]::GetDirectoryName($LogJournal))'." -Section 'Logging' -Activity 'ExportsReady'
}

function Complete-RunExports {
    param($Settings, $RunState, $Summary)

    if (-not $RunState.ResultsJournal -or -not $Settings.Exports.IsExcel) { return }
    foreach ($Output in @(
        @{ Key = 'ResultsPath'; Journal = $RunState.ResultsJournal; Path = $Settings.Exports.ResultsPath; Columns = $Settings.ResultColumns; Sheet = 'Results' }
        @{ Key = 'LogPath'; Journal = $RunState.LogJournal; Path = $Settings.Exports.LogPath; Columns = $Settings.LogColumns; Sheet = 'Log' }
    )) {
        try {
            Export-ExcelAuditLog -CsvPath $Output.Journal -ExcelPath $Output.Path -Columns $Output.Columns -SheetName $Output.Sheet
            $Summary[$Output.Key] = $Output.Path
            Remove-Item -LiteralPath $Output.Journal -ErrorAction Stop
        } catch {
            if ($Summary.Level -ne 'ERROR') { $Summary.Level = 'WARN' }
            $Warning = "Could not finalize $($Output.Sheet) Excel export or remove its journal. CSV retained at '$($Output.Journal)'. $($_.Exception.Message)"
            $Summary.Message += "`n$Warning"
            $Messages.Enqueue(@{ Kind = 'Notice'; Message = $Warning })
        }
    }
}

function Connect-CalendarGraph {
    param($Settings, [hashtable]$RunState, [string[]]$Commands)

    $MissingGraphCommands = @(($Commands + 'Disconnect-MgGraph') | Where-Object { -not (Get-Command $_ -ErrorAction SilentlyContinue) })
    if ($MissingGraphCommands.Count) { throw "Required Microsoft Graph commands are unavailable: $($MissingGraphCommands -join ', '). Use the PowerShell modules button in the window banner to install or update the Microsoft Graph modules, then restart Calendar Manager." }
    $ClientSecretCredential = Request-ImportInput -Kind 'Credential' -Message $Settings.ClientId
    if ($Null -eq $ClientSecretCredential) {
        Write-Log -Message 'Credential entry cancelled; no calendar changes were made.' -Section 'Authentication' -Activity 'AuthenticationCancelled'
        return $False
    }
    # Graph can still need the credential when it acquires a token for a request.
    $RunState.GraphCredential = $ClientSecretCredential
    Write-Log -Message 'Connecting to Microsoft Graph using application credentials.' -Section 'Authentication' -Activity 'ConnectionStarted'
    Connect-MgGraph -TenantId $Settings.TenantId -ClientSecretCredential $ClientSecretCredential -ContextScope Process -ErrorAction Stop | Out-Null
    $RunState.GraphConnected = $True
    Write-Log -Message 'Connected to Microsoft Graph.' -Level 'OK' -Section 'Authentication' -Activity 'ConnectionSucceeded'
    return $True
}

function Complete-CalendarRun {
    param($Settings, [hashtable]$RunState, $Summary)

    try {
        if ($RunState.GraphConnected) { Disconnect-MgGraph -ErrorAction Stop | Out-Null }
    } catch {
        if ($Summary.Level -ne 'ERROR') { $Summary.Level = 'WARN' }
        $Warning = "Could not disconnect from Microsoft Graph. $($_.Exception.Message)"
        $Summary.Message += "`n$Warning"
        $Messages.Enqueue(@{ Kind = 'Notice'; Message = $Warning })
    } finally {
        if ($RunState.GraphCredential) {
            $RunState.GraphCredential.Password.Dispose()
            $RunState.GraphCredential = $Null
        }
        Complete-RunExports -Settings $Settings -RunState $RunState -Summary $Summary
    }
}

function Resolve-UserTimeZone {
    param([string]$User, [string]$FallbackTimeZone)

    $UserTimeZone = $Null
    $TimeZoneLookupError = ''
    try { $UserTimeZone = (Get-MgUserMailboxSetting -UserId $User -ErrorAction Stop).TimeZone } catch { $TimeZoneLookupError = $_.Exception.Message }
    if ([string]::IsNullOrWhiteSpace($UserTimeZone)) {
        $UserTimeZone = $FallbackTimeZone
        Write-Log -Message "Using fallback time zone '$UserTimeZone'. $TimeZoneLookupError" -Level 'WARN' -Section 'Mailbox Settings' -Activity 'DefaultTimeZoneUsed' -Target $User
    } else {
        Write-Log -Message "Using mailbox time zone '$UserTimeZone'." -Section 'Mailbox Settings' -Activity 'MailboxTimeZoneUsed' -Target $User
    }
    return $UserTimeZone
}
# ========================================
# ^^^^^ Run Exports and Graph Connection ^^^^^
# ========================================

# ========================================
# MARK: Calendar Entry Helpers
# ========================================
function Get-CalendarEntryKey {
    param($Entry)
    return "$($Entry.'Target Username')|$($Entry.'Calendar Entry ID')"
}

function ConvertTo-UpnList {
    param([string]$Text)

    $Seen = [Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    $Invalid = [Collections.Generic.List[string]]::new()
    $Users = foreach ($Token in ($Text -split '[,;\s]+')) {
        $Value = $Token.Trim()
        if (-not $Value) { continue }
        if ($Value -notmatch '^[^@\s]+@[^@\s]+\.[^@\s]+$') { $Invalid.Add($Value); continue }
        if ($Seen.Add($Value)) { $Value }
    }
    if ($Invalid.Count) { throw "These entries are not valid UPN / email addresses: $($Invalid -join ', ')" }
    if (-not $Seen.Count) { throw 'Enter at least one UPN or email address.' }
    return @($Users)
}

function Test-TextContains {
    param([string[]]$Values, [string]$Text)

    if ([string]::IsNullOrWhiteSpace($Text)) { return $True }
    foreach ($Value in $Values) {
        if ($Value -and $Value.IndexOf($Text.Trim(), [StringComparison]::OrdinalIgnoreCase) -ge 0) { return $True }
    }
    return $False
}

function Get-GraphDateValue {
    param($Value)
    if (-not $Value -or -not $Value.DateTime) { return $Null }
    return [datetime]::Parse($Value.DateTime, [Globalization.CultureInfo]::InvariantCulture, [Globalization.DateTimeStyles]::None)
}

function Get-CalendarEntries {
    param([string]$User, [datetime]$Start, [datetime]$End, [string]$TimeZone)

    $Prefer = 'IdType="ImmutableId"'
    if ($TimeZone) { $Prefer += ', outlook.timezone="{0}"' -f $TimeZone }
    Get-MgUserCalendarView -UserId $User -StartDateTime $Start.ToString('yyyy-MM-ddTHH:mm:ss') -EndDateTime $End.ToString('yyyy-MM-ddTHH:mm:ss') -All `
        -Property @('id', 'subject', 'start', 'end', 'isAllDay', 'categories', 'location', 'showAs') -Headers @{ Prefer = $Prefer } -ErrorAction Stop
}

function ConvertTo-CalendarEntryRow {
    param([string]$User, $CalendarEvent)

    $Format = if ($CalendarEvent.IsAllDay) { 'yyyy-MM-dd' } else { 'yyyy-MM-dd HH:mm:ss' }
    $EventStart = Get-GraphDateValue -Value $CalendarEvent.Start
    $EventEnd = Get-GraphDateValue -Value $CalendarEvent.End
    [PSCustomObject][ordered]@{
        'Target Username'   = $User
        'Subject'           = [string]$CalendarEvent.Subject
        'Start'             = if ($EventStart) { $EventStart.ToString($Format) } else { '' }
        'End'               = if ($EventEnd) { $EventEnd.ToString($Format) } else { '' }
        'All Day'           = if ($CalendarEvent.IsAllDay) { 'Yes' } else { 'No' }
        'Category'          = (@($CalendarEvent.Categories) -join '; ')
        'Region'            = [string]$CalendarEvent.Location.DisplayName
        'Show As'           = [string]$CalendarEvent.ShowAs
        'Calendar Entry ID' = [string]$CalendarEvent.Id
    }
}

function Read-RemovalEntries {
    param([string]$Path)

    $Data = @(switch ([IO.Path]::GetExtension($Path)) {
        '.csv' { Import-Csv -LiteralPath $Path -ErrorAction Stop }
        '.xlsx' { ImportExcel\Import-Excel -Path ([Management.Automation.WildcardPattern]::Escape($Path)) -ErrorAction Stop }
        default { throw 'The removal file must be .csv or .xlsx.' }
    })
    if ($Data.Count -eq 0) { throw 'The removal file contains no rows.' }
    $Names = @($Data[0].PSObject.Properties.Name)
    $FindColumn = { param([string[]]$Options) $Options | Where-Object { $_ -in $Names } | Select-Object -First 1 }
    $UserColumn = & $FindColumn 'Target Username', 'UserPrincipalName', 'UPN'
    $IdColumn = & $FindColumn 'Calendar Entry ID', 'EventId'
    if (-not $UserColumn -or -not $IdColumn) { throw "The removal file must contain 'Target Username' and 'Calendar Entry ID' columns (from this tool's Results export)." }
    $ColumnMap = [ordered]@{
        'Subject'  = & $FindColumn 'Subject', 'Holiday'
        'Start'    = & $FindColumn 'Start', 'Holiday Date'
        'End'      = & $FindColumn 'End'
        'All Day'  = & $FindColumn 'All Day'
        'Category' = & $FindColumn 'Category'
        'Region'   = & $FindColumn 'Region'
        'Show As'  = & $FindColumn 'Show As'
    }
    $ActionColumn = & $FindColumn 'Action Performed'
    $Seen = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
    $Skipped = 0
    $Entries = foreach ($Row in $Data) {
        $User = ([string]$Row.$UserColumn).Trim()
        $Id = ([string]$Row.$IdColumn).Trim()
        $AlreadyRemoved = $ActionColumn -and ([string]$Row.$ActionColumn).Trim() -in 'EventRemoved', 'EventNotFound'
        if (-not $User -or -not $Id -or $AlreadyRemoved -or -not $Seen.Add("$User|$Id")) { $Skipped++; continue }
        $Entry = [ordered]@{ 'Target Username' = $User }
        foreach ($Column in $ColumnMap.Keys) {
            $Entry[$Column] = if ($ColumnMap[$Column]) { ([string]$Row.($ColumnMap[$Column])).Trim() } else { '' }
        }
        $Entry['Calendar Entry ID'] = $Id
        [PSCustomObject]$Entry
    }
    return [PSCustomObject]@{ Entries = @($Entries); Skipped = $Skipped }
}
# ========================================
# ^^^^^ Calendar Entry Helpers ^^^^^
# ========================================

# ========================================
# MARK: PowerShell Module Inventory
# ========================================
function Get-InstalledModuleVersions {
    param([string[]]$Names)
    # Returns the highest installed version of each module visible to this PowerShell edition.
    $Versions = @{}
    foreach ($Module in @(Get-Module -ListAvailable -Name $Names -ErrorAction SilentlyContinue)) {
        if (-not $Versions[$Module.Name] -or $Module.Version -gt $Versions[$Module.Name]) { $Versions[$Module.Name] = $Module.Version }
    }
    return $Versions
}

function Invoke-ModuleTask {
    # Runs in a background runspace. Installs only from the PowerShell Gallery for the current user.
    param([string[]]$Names, [object[]]$Installs)

    $Result = @{
        Installed = @{}; Latest = @{}
        Errors = [Collections.Generic.List[string]]::new()
        Changed = [Collections.Generic.List[string]]::new()
    }
    try {
        # Windows PowerShell 5.1 can default to TLS 1.0, which the PowerShell Gallery rejects.
        [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
        if ($PSVersionTable.PSEdition -eq 'Desktop' -and
            -not (Get-PackageProvider -ListAvailable -Name NuGet -ErrorAction SilentlyContinue | Where-Object { $_.Version -ge [version]'2.8.5.201' })) {
            Install-PackageProvider -Name NuGet -MinimumVersion 2.8.5.201 -Scope CurrentUser -Force -ErrorAction Stop | Out-Null
        }
        foreach ($Install in @($Installs)) {
            if (-not $Install) { continue }
            try {
                $InstallParameters = @{ Name = $Install.Name; Repository = 'PSGallery'; Scope = 'CurrentUser'; Force = $True; Confirm = $False; ErrorAction = 'Stop' }
                if ($Install.Version) { $InstallParameters.RequiredVersion = $Install.Version }
                # -Force skips the untrusted-repository prompt; the user already confirmed in the dialog.
                Install-Module @InstallParameters
                $Result.Changed.Add($Install.Name)
            } catch { $Result.Errors.Add("$($Install.Name): $($_.Exception.Message)") }
        }
        $FindErrors = $Null
        $Found = @(Find-Module -Name $Names -Repository PSGallery -ErrorAction SilentlyContinue -ErrorVariable FindErrors)
        foreach ($Module in $Found) { $Result.Latest[$Module.Name] = [string]$Module.Version }
        foreach ($FindError in @($FindErrors)) { $Result.Errors.Add("Latest version check: $($FindError.Exception.Message)") }
    } catch { $Result.Errors.Add($_.Exception.Message) }
    $Result.Installed = Get-InstalledModuleVersions -Names $Names
    return $Result
}
# ========================================
# ^^^^^ PowerShell Module Inventory ^^^^^
# ========================================
# ==================================================
# ^^^^^ Helper Functions ^^^^^
# ==================================================

# ==================================================
# MARK: Import Workflow
# ==================================================
# ========================================
# MARK: Validate Selection and Load User List
# ========================================
function Read-TargetUsers {
    param([string]$Path, [switch]$PreviewOnly)

    if (-not $PreviewOnly) { Write-Log -Message "Reading target users file '$Path'." -Section 'User List' -Activity 'ImportStarted' }
    $Data = @(switch ([IO.Path]::GetExtension($Path)) {
        '.csv' { Import-Csv -LiteralPath $Path -ErrorAction Stop }
        '.xlsx' { ImportExcel\Import-Excel -Path ([Management.Automation.WildcardPattern]::Escape($Path)) -ErrorAction Stop }
        default { throw 'The target users file must be .csv or .xlsx.' }
    })
    if ($Data.Count -eq 0) { throw 'The target users file contains no user rows.' }
    $Column = if ($Data[0].PSObject.Properties.Name -contains 'UserPrincipalName') { 'UserPrincipalName' } elseif ($Data[0].PSObject.Properties.Name -contains 'UPN') { 'UPN' }
    if (-not $Column) { throw "The target users file must contain a 'UserPrincipalName' or 'UPN' column." }
    $TargetUsers = @($Data | ForEach-Object { ([string]($_.$Column)).Trim() } | Where-Object { $_ } | Select-Object -Unique)
    if ($TargetUsers.Count -eq 0) { throw 'The target users file contains no non-empty UPN values.' }
    if (-not $PreviewOnly) { Write-Log -Message "Imported $($TargetUsers.Count) unique user UPN(s)." -Level 'OK' -Section 'User List' -Activity 'ImportCompleted' }
    return $TargetUsers
}
# ========================================
# ^^^^^ Validate Selection and Load User List ^^^^^
# ========================================

# ========================================
# MARK: Parse Holiday File
# ========================================
function Read-HolidayEvents {
    param([string]$Path, [string]$Region, [switch]$PreviewOnly, [switch]$ListRegions)

    $RegionPattern = '^\[(.+?)\]\s*(\d+)?$'
    if ($ListRegions) {
        return (Get-Content -LiteralPath $Path -ErrorAction Stop | ForEach-Object {
            if ($_.Trim() -match $RegionPattern) { $Matches[1].Trim() }
        } | Select-Object -Unique)
    }
    if (-not $PreviewOnly) { Write-Log -Message "Reading Outlook holiday file '$Path'; requested region [$Region]." -Section 'Holiday File' -Activity 'ParseStarted' }
    $Lines = @(Get-Content -LiteralPath $Path -ErrorAction Stop)
    $RegionFound = $False
    $EventCount = 0
    $LineIndex = 0

    for ($Index = 0; $Index -lt $Lines.Count; $Index++) {
        if ($Lines[$Index].Trim() -match $RegionPattern -and $Matches[1].Trim() -eq $Region) {
            $RegionFound = $True
            $CountFromLine = $Matches[2]
            $LineIndex = $Index + 1
            if (-not $CountFromLine -and $LineIndex -lt $Lines.Count) {
                $CountFromLine = $Lines[$LineIndex].Trim()
                $LineIndex++
            }
            if ($CountFromLine -notmatch '^\d+$' -or -not [int]::TryParse($CountFromLine, [ref]$EventCount) -or $EventCount -le 0 -or $EventCount -gt ($Lines.Count - $LineIndex)) {
                throw "The .HOL region [$Region] on line $($Index + 1) has an invalid event count."
            }
            if (-not $PreviewOnly) { Write-Log -Message "Found region [$Region] on line $($Index + 1); declared rows: $EventCount." -Section 'Holiday File' -Activity 'RegionFound' }
            break
        }
    }
    if (-not $RegionFound) { throw "The region [$Region] was not found in '$Path'." }

    $ParsedEvents = [Collections.Generic.List[object]]::new()
    $SkippedRowCount = 0
    for ($Index = $LineIndex; $Index -lt $LineIndex + $EventCount; $Index++) {
        $Line = $Lines[$Index].Trim()
        if ($Line -notmatch '^(.+),\s*(\d{4}/\d{2}/\d{2})$') {
            $SkippedRowCount++
            if (-not $PreviewOnly) { Write-Log -Message "Skipping non-event row $($Index + 1): $Line" -Level 'WARN' -Section 'Holiday File' -Activity 'NonEventRowSkipped' }
            continue
        }
        $Subject = $Matches[1].Trim()
        $Date = [datetime]::MinValue
        if (-not [datetime]::TryParseExact($Matches[2], 'yyyy/MM/dd', [Globalization.CultureInfo]::InvariantCulture, [Globalization.DateTimeStyles]::None, [ref]$Date)) {
            throw "Invalid holiday date '$($Matches[2])' on line $($Index + 1) of '$Path'."
        }
        $ParsedEvents.Add([PSCustomObject]@{ Subject = $Subject; Start = $Date; End = $Date.AddDays(1) })
        if (-not $PreviewOnly) { Write-Log -Message ('Line {0}: parsed holiday "{1}" for {2:yyyy-MM-dd}.' -f ($Index + 1), $Subject, $Date) -Section 'Holiday File' -Activity 'HolidayParsed' }
    }
    if ($ParsedEvents.Count -eq 0) { throw "No holiday events were parsed for region [$Region]." }
    if (-not $PreviewOnly) { Write-Log -Message "Parsed $($ParsedEvents.Count) holiday event(s) from [$Region]; skipped $SkippedRowCount row(s)." -Level 'OK' -Section 'Holiday File' -Activity 'ParseCompleted' }
    return [PSCustomObject]@{ Events = $ParsedEvents; SkippedRows = $SkippedRowCount }
}
# ========================================
# ^^^^^ Parse Holiday File ^^^^^
# ========================================

# ========================================
# MARK: Ensure Calendar Category
# ========================================
function Ensure-YellowCategory {
    param([string]$UserId, [string]$CALCategory)

    $Categories = @()
    try {
        $Categories = Get-MgUserOutlookMasterCategory -UserId $UserId -ErrorAction Stop
    } catch {
        Write-Log -Message "Could not read categories; attempting to create '$CALCategory'. $($_.Exception.Message)" -Level 'WARN' -Section 'Calendar Category' -Activity 'CategoryQueryFailed' -Target $UserId
    }
    if ($Categories | Where-Object { $_.DisplayName -eq $CALCategory }) {
        Write-Log -Message "Category '$CALCategory' already exists." -Section 'Calendar Category' -Activity 'CategoryExists' -Target $UserId
        return
    }
    try {
        New-MgUserOutlookMasterCategory -UserId $UserId -DisplayName $CALCategory -Color 'preset3' -ErrorAction Stop | Out-Null
    } catch {
        Write-Log -Message "Could not create category '$CALCategory'; event creation will still be attempted. $($_.Exception.Message)" -Level 'WARN' -Section 'Calendar Category' -Activity 'CategoryCreateFailed' -Target $UserId
        return
    }
    Write-Log -Message "Created category '$CALCategory'." -Level 'OK' -Section 'Calendar Category' -Activity 'CategoryCreated' -Target $UserId
}
# ========================================
# ^^^^^ Ensure Calendar Category ^^^^^
# ========================================

# ========================================
# MARK: Confirm and Connect to Microsoft Graph
# ========================================
function Invoke-HolidayCalendarImport {
    param($Settings, $Messages)

    $RunState = @{ LogJournal = ''; ResultsJournal = ''; Pending = [Collections.Generic.List[object]]::new(); GraphCredential = $Null; GraphConnected = $False }
    $Summary = @{ Operation = 'Import'; Title = 'Holiday Calendar Import'; Message = ''; Level = 'INFO'; LogPath = ''; ResultsPath = ''; Review = $False }
    $Start = Get-Date
    try {
        Write-Log -Message 'Started holiday calendar import validation.' -Section 'Startup' -Activity 'RunStarted'
        if ($Settings.ExcelModulePath) { Import-Module -Name $Settings.ExcelModulePath -ErrorAction Stop }
        $TargetUsers = @(if ($Settings.Users) {
            Write-Log -Message "Using $(@($Settings.Users).Count) user(s) from the Query Calendars tab." -Section 'User List' -Activity 'QueryUsersUsed'
            @($Settings.Users)
        } else { Read-TargetUsers -Path $Settings.UsersPath })
        $Parsed = Read-HolidayEvents -Path $Settings.HolidayPath -Region $Settings.Region
        $Exports = $Settings.Exports
        $DuplicateNote = if ($Settings.SkipExisting) { 'Holidays already on a calendar (same subject and date) are skipped.' } else { 'Skip existing holidays is off; repeating an import can create duplicates.' }
        $Question = "Import $($Parsed.Events.Count) holiday event(s) for $($TargetUsers.Count) user(s)?`n`n" +
            "Region: $($Settings.Region)`nCategory: $($Settings.Category)`nAvailability: $($Settings.Status)`nFallback time zone: $($Settings.TimeZone.DisplayName)`n`n" +
            "Log: $($Exports.LogPath)`nResults: $($Exports.ResultsPath)`n`n$DuplicateNote"
        if (-not (Request-ImportInput -Kind 'Confirm' -Message $Question -Title 'Confirm Calendar Import')) {
            Write-Log -Message 'Import cancelled; no calendar changes were made.' -Section 'Confirmation' -Activity 'RunCancelled'
            return $Summary
        }
        Write-Log -Message "Confirmed import of $($Parsed.Events.Count) event(s) for $($TargetUsers.Count) user(s). Skip existing holidays: $($Settings.SkipExisting)." -Section 'Confirmation' -Activity 'ImportConfirmed'

        Initialize-RunExports -Settings $Settings -RunState $RunState -Summary $Summary
        $RequiredGraphCommands = @('Connect-MgGraph', 'Get-MgUserOutlookMasterCategory', 'New-MgUserOutlookMasterCategory', 'Get-MgUserMailboxSetting', 'New-MgUserEvent')
        if ($Settings.SkipExisting) { $RequiredGraphCommands += 'Get-MgUserCalendarView' }
        if (-not (Connect-CalendarGraph -Settings $Settings -RunState $RunState -Commands $RequiredGraphCommands)) { return $Summary }
        $Summary.Review = $True

        # ==============================
        # MARK: Create User Calendar Events
        # ==============================
        $SucceededCount = 0
        $FailedCount = 0
        $SkippedCount = 0
        $MissingEventIdCount = 0
        $RangeStart = ($Parsed.Events | Sort-Object -Property Start | Select-Object -First 1).Start.AddDays(-1)
        $RangeEnd = ($Parsed.Events | Sort-Object -Property End -Descending | Select-Object -First 1).End.AddDays(1)
        foreach ($User in $TargetUsers) {
            Write-Log -Message 'Processing calendar for user.' -Section 'Calendar Import' -Activity 'UserStarted' -Target $User
            Ensure-YellowCategory -UserId $User -CALCategory $Settings.Category
            $UserTimeZone = Resolve-UserTimeZone -User $User -FallbackTimeZone $Settings.TimeZone.Id
            $ExistingEntries = @{}
            $CheckError = ''
            if ($Settings.SkipExisting) {
                try {
                    foreach ($Existing in @(Get-CalendarEntries -User $User -Start $RangeStart -End $RangeEnd -TimeZone $UserTimeZone)) {
                        $ExistingStart = Get-GraphDateValue -Value $Existing.Start
                        if (-not $Existing.IsAllDay -or -not $ExistingStart) { continue }
                        $Key = '{0}|{1:yyyy-MM-dd}' -f ([string]$Existing.Subject).Trim(), $ExistingStart
                        if (-not $ExistingEntries.ContainsKey($Key)) { $ExistingEntries[$Key] = [string]$Existing.Id }
                    }
                    Write-Log -Message "Found $($ExistingEntries.Count) existing all-day entr(ies) in the holiday date range." -Section 'Duplicate Check' -Activity 'ExistingEntriesChecked' -Target $User
                } catch {
                    $CheckError = $_.Exception.Message
                    Write-Log -Message "Could not check existing entries; no holidays will be created for this user to avoid duplicates. $CheckError" -Level 'ERROR' -Section 'Duplicate Check' -Activity 'DuplicateCheckFailed' -Target $User
                }
            }
            foreach ($Eachevent in $Parsed.Events) {
                $CalendarEntryId = ''
                $Description = "'{0}' on {1:yyyy-MM-dd}" -f $Eachevent.Subject, $Eachevent.Start
                $EntryDetails = [PSCustomObject]@{
                    'Subject' = $Eachevent.Subject; 'Start' = $Eachevent.Start.ToString('yyyy-MM-dd'); 'End' = $Eachevent.End.ToString('yyyy-MM-dd')
                    'All Day' = 'Yes'; 'Category' = $Settings.Category; 'Region' = $Settings.Region; 'Show As' = $Settings.Status
                }
                $Key = '{0}|{1:yyyy-MM-dd}' -f $Eachevent.Subject.Trim(), $Eachevent.Start
                if ($CheckError) {
                    $FailedCount++
                    $Action = 'EventNotCreated'
                    $Level = 'ERROR'
                    $Message = "Did not create $Description because existing entries could not be checked."
                } elseif ($ExistingEntries.ContainsKey($Key)) {
                    $SkippedCount++
                    $CalendarEntryId = $ExistingEntries[$Key]
                    $Action = 'EventSkippedExisting'
                    $Level = 'INFO'
                    $Message = "Skipped $Description; it already exists on the calendar."
                } else {
                    try {
                        $CreatedEvent = New-MgUserEvent -UserId $User -Headers @{ Prefer = 'IdType="ImmutableId"' } -BodyParameter @{
                            Subject    = $Eachevent.Subject
                            Start      = @{ DateTime = $Eachevent.Start.ToString('o'); TimeZone = $UserTimeZone }
                            End        = @{ DateTime = $Eachevent.End.ToString('o'); TimeZone = $UserTimeZone }
                            ShowAs     = $Settings.Status
                            IsAllDay   = $True
                            Location   = @{ DisplayName = $Settings.Region }
                            Categories = @($Settings.Category)
                            Body       = @{ ContentType = 'Text'; Content = $Settings.Region }
                        } -ErrorAction Stop
                        $SucceededCount++
                        $CalendarEntryId = $CreatedEvent.Id
                        if ($Settings.SkipExisting) { $ExistingEntries[$Key] = [string]$CalendarEntryId }
                        if ([string]::IsNullOrWhiteSpace($CalendarEntryId)) {
                            $MissingEventIdCount++
                            $Action = 'EventCreatedWithoutId'
                            $Level = 'WARN'
                            $Message = "Created $Description, but Graph returned no event ID. Check the target calendar before retrying."
                        } else {
                            $Action = 'EventCreated'
                            $Level = 'OK'
                            $Message = "Created holiday event $Description."
                        }
                    } catch {
                        $FailedCount++
                        $Action = 'EventFailed'
                        $Level = 'ERROR'
                        $Message = "Failed to create holiday event $Description. $($_.Exception.Message)"
                    }
                }
                Write-CalendarResult -User $User -Entry $EntryDetails -Action $Action -Message $Message -CalendarEntryId $CalendarEntryId
                Write-Log -Message $Message -Level $Level -Section 'Calendar Import' -Activity $Action -Target $User -CalendarEntryId $CalendarEntryId
            }
            Write-Log -Message 'Finished processing calendar for user.' -Section 'Calendar Import' -Activity 'UserCompleted' -Target $User
        }
        # ==============================
        # ^^^^^ Create User Calendar Events ^^^^^
        # ==============================

        $Summary.Level = if ($FailedCount -or $MissingEventIdCount) { 'WARN' } else { 'OK' }
        $Duration = (New-TimeSpan -Start $Start).ToString('hh\:mm\:ss')
        $SummaryLines = @("Created: $SucceededCount", "Skipped existing: $SkippedCount", "Failed: $FailedCount", "Created without ID: $MissingEventIdCount", "Users: $($TargetUsers.Count)", "Duration: $Duration")
        $Summary.Message = $SummaryLines -join "`n"
        Write-Log -Message (($SummaryLines -join '; ') + '.') -Level $Summary.Level -Section 'Completion' -Activity 'RunCompleted'
    } catch {
        $Summary.Level = 'ERROR'
        $Summary.Message = $_.Exception.Message
        try { Write-Log -Message $Summary.Message -Level 'ERROR' -Section 'Import' -Activity 'RunFailed' } catch {
            $Summary.Message += "`n$($_.Exception.Message)"
        }
    } finally {
        Complete-CalendarRun -Settings $Settings -RunState $RunState -Summary $Summary
    }
    return $Summary
}
# ========================================
# ^^^^^ Confirm and Connect to Microsoft Graph ^^^^^
# ========================================
# ==================================================
# ^^^^^ Import Workflow ^^^^^
# ==================================================

# ==================================================
# MARK: Query and Removal Workflow
# ==================================================
# ========================================
# MARK: Query Calendar Entries
# ========================================
function Invoke-CalendarQuery {
    param($Settings, $Messages)

    $RunState = @{ LogJournal = ''; ResultsJournal = ''; Pending = [Collections.Generic.List[object]]::new(); GraphCredential = $Null; GraphConnected = $False }
    $Summary = @{ Operation = 'Query'; Title = 'Calendar Query'; Message = ''; Level = 'INFO'; LogPath = ''; ResultsPath = ''; Review = $False; Entries = [Collections.Generic.List[object]]::new() }
    $Start = Get-Date
    try {
        $Users = @($Settings.Users)
        Write-Log -Message "Started calendar query for $($Users.Count) user(s) from the $($Settings.QuerySource)." -Section 'Startup' -Activity 'RunStarted'
        $FilterText = "Dates: {0:yyyy-MM-dd} to {1:yyyy-MM-dd}; Entry type: {2}; Subject contains: '{3}'; Category contains: '{4}'; Region contains: '{5}'." -f
            $Settings.From, $Settings.To, $Settings.EntryType, $Settings.SubjectFilter, $Settings.CategoryFilter, $Settings.RegionFilter
        Write-Log -Message $FilterText -Section 'Query Filter' -Activity 'FilterApplied'
        if ($Settings.ExcelModulePath) { Import-Module -Name $Settings.ExcelModulePath -ErrorAction Stop }
        Initialize-RunExports -Settings $Settings -RunState $RunState -Summary $Summary
        if (-not (Connect-CalendarGraph -Settings $Settings -RunState $RunState -Commands @('Connect-MgGraph', 'Get-MgUserMailboxSetting', 'Get-MgUserCalendarView'))) { return $Summary }
        $Summary.Review = $True

        # ==============================
        # MARK: Query Each User Calendar
        # ==============================
        $FailedUsers = 0
        $EmptyUsers = 0
        foreach ($User in $Users) {
            Write-Log -Message 'Querying calendar for user.' -Section 'Calendar Query' -Activity 'UserStarted' -Target $User
            try {
                $UserTimeZone = Resolve-UserTimeZone -User $User -FallbackTimeZone $Settings.TimeZone.Id
                # Pad the Graph range by a day; exact dates are filtered below in the mailbox time zone.
                $Found = @(Get-CalendarEntries -User $User -Start $Settings.From.AddDays(-1) -End $Settings.To.AddDays(2) -TimeZone $UserTimeZone)
            } catch {
                $FailedUsers++
                $Message = "Calendar query failed. $($_.Exception.Message)"
                Write-CalendarResult -User $User -Entry $Null -Action 'QueryFailed' -Activity 'Calendar Query' -Message $Message
                Write-Log -Message $Message -Level 'ERROR' -Section 'Calendar Query' -Activity 'QueryFailed' -Target $User
                continue
            }
            $MatchCount = 0
            foreach ($CalendarEvent in $Found) {
                $EventStart = Get-GraphDateValue -Value $CalendarEvent.Start
                if (-not $EventStart -or $EventStart.Date -lt $Settings.From.Date -or $EventStart.Date -gt $Settings.To.Date) { continue }
                if ($Settings.EntryType -eq 'AllDay' -and -not $CalendarEvent.IsAllDay) { continue }
                if ($Settings.EntryType -eq 'Timed' -and $CalendarEvent.IsAllDay) { continue }
                if (-not (Test-TextContains -Values @($CalendarEvent.Subject) -Text $Settings.SubjectFilter)) { continue }
                if (-not (Test-TextContains -Values @($CalendarEvent.Categories) -Text $Settings.CategoryFilter)) { continue }
                if (-not (Test-TextContains -Values @($CalendarEvent.Location.DisplayName) -Text $Settings.RegionFilter)) { continue }
                $Row = ConvertTo-CalendarEntryRow -User $User -CalendarEvent $CalendarEvent
                $MatchCount++
                $Summary.Entries.Add($Row)
                $Message = "Found '$($Row.Subject)' on $($Row.Start)."
                Write-CalendarResult -User $User -Entry $Row -Action 'EntryFound' -Activity 'Calendar Query' -Message $Message -CalendarEntryId $Row.'Calendar Entry ID'
                Write-Log -Message $Message -Section 'Calendar Query' -Activity 'EntryFound' -Target $User -CalendarEntryId $Row.'Calendar Entry ID'
            }
            if (-not $MatchCount) {
                $EmptyUsers++
                Write-CalendarResult -User $User -Entry $Null -Action 'NoEntriesFound' -Activity 'Calendar Query' -Message 'No calendar entries matched the query.'
            }
            Write-Log -Message "Found $MatchCount matching entr(ies) of $($Found.Count) returned by Graph." -Level 'OK' -Section 'Calendar Query' -Activity 'UserCompleted' -Target $User
        }
        # ==============================
        # ^^^^^ Query Each User Calendar ^^^^^
        # ==============================

        $Summary.Level = if ($FailedUsers) { 'WARN' } else { 'OK' }
        $Duration = (New-TimeSpan -Start $Start).ToString('hh\:mm\:ss')
        $SummaryLines = @("Entries found: $($Summary.Entries.Count)", "Users queried: $($Users.Count)", "Users without matches: $EmptyUsers", "Failed users: $FailedUsers", "Duration: $Duration")
        $Summary.Message = $SummaryLines -join "`n"
        Write-Log -Message (($SummaryLines -join '; ') + '.') -Level $Summary.Level -Section 'Completion' -Activity 'RunCompleted'
    } catch {
        $Summary.Level = 'ERROR'
        $Summary.Message = $_.Exception.Message
        try { Write-Log -Message $Summary.Message -Level 'ERROR' -Section 'Query' -Activity 'RunFailed' } catch {
            $Summary.Message += "`n$($_.Exception.Message)"
        }
    } finally {
        Complete-CalendarRun -Settings $Settings -RunState $RunState -Summary $Summary
    }
    return $Summary
}
# ========================================
# ^^^^^ Query Calendar Entries ^^^^^
# ========================================

# ========================================
# MARK: Remove Calendar Entries
# ========================================
function Invoke-CalendarRemoval {
    param($Settings, $Messages)

    $RunState = @{ LogJournal = ''; ResultsJournal = ''; Pending = [Collections.Generic.List[object]]::new(); GraphCredential = $Null; GraphConnected = $False }
    $Summary = @{ Operation = 'Remove'; Title = 'Remove Calendar Entries'; Message = ''; Level = 'INFO'; LogPath = ''; ResultsPath = ''; Review = $False; RemovedKeys = [Collections.Generic.List[string]]::new() }
    $Start = Get-Date
    try {
        $Entries = @($Settings.Entries)
        $UserCount = @($Entries | ForEach-Object { $_.'Target Username' } | Sort-Object -Unique).Count
        Write-Log -Message "Started removal review for $($Entries.Count) selected entr(ies) across $UserCount user(s) from the $($Settings.Source)." -Section 'Startup' -Activity 'RunStarted'
        foreach ($Entry in $Entries) {
            Write-Log -Message "Selected '$($Entry.Subject)' on $($Entry.Start) for removal." -Section 'Removal Selection' -Activity 'EntrySelected' -Target $Entry.'Target Username' -CalendarEntryId $Entry.'Calendar Entry ID'
        }
        if ($Settings.ExcelModulePath) { Import-Module -Name $Settings.ExcelModulePath -ErrorAction Stop }
        $Question = "Permanently delete $($Entries.Count) calendar entr(ies) for $UserCount user(s)?`n`n" +
            "Source: $($Settings.Source)`nLog: $($Settings.Exports.LogPath)`nResults: $($Settings.Exports.ResultsPath)`n`n" +
            "Deleted entries cannot be restored by this tool. Deleting a meeting you organize sends a cancellation to its attendees."
        if (-not (Request-ImportInput -Kind 'ConfirmDelete' -Message $Question -Title 'Confirm Calendar Removal')) {
            Write-Log -Message 'Removal cancelled; no calendar entries were deleted.' -Section 'Confirmation' -Activity 'RunCancelled'
            return $Summary
        }
        Write-Log -Message "Confirmed removal of $($Entries.Count) entr(ies) for $UserCount user(s)." -Section 'Confirmation' -Activity 'RemovalConfirmed'
        Initialize-RunExports -Settings $Settings -RunState $RunState -Summary $Summary
        if (-not (Connect-CalendarGraph -Settings $Settings -RunState $RunState -Commands @('Connect-MgGraph', 'Remove-MgUserEvent'))) { return $Summary }
        $Summary.Review = $True

        # ==============================
        # MARK: Delete Selected Entries
        # ==============================
        $RemovedCount = 0
        $NotFoundCount = 0
        $FailedCount = 0
        foreach ($Entry in $Entries) {
            $User = $Entry.'Target Username'
            $CalendarEntryId = $Entry.'Calendar Entry ID'
            $Description = "'{0}' on {1}" -f $Entry.Subject, $Entry.Start
            try {
                Remove-MgUserEvent -UserId $User -EventId $CalendarEntryId -Headers @{ Prefer = 'IdType="ImmutableId"' } -ErrorAction Stop
                $RemovedCount++
                $Action = 'EventRemoved'
                $Level = 'OK'
                $Message = "Removed $Description."
                $Summary.RemovedKeys.Add((Get-CalendarEntryKey -Entry $Entry))
            } catch {
                if ($_.Exception.Message -match 'ErrorItemNotFound|NotFound|\b404\b') {
                    $NotFoundCount++
                    $Action = 'EventNotFound'
                    $Level = 'WARN'
                    $Message = "Entry $Description was not found; it may already have been removed. $($_.Exception.Message)"
                    $Summary.RemovedKeys.Add((Get-CalendarEntryKey -Entry $Entry))
                } else {
                    $FailedCount++
                    $Action = 'EventRemoveFailed'
                    $Level = 'ERROR'
                    $Message = "Failed to remove $Description. $($_.Exception.Message)"
                }
            }
            Write-CalendarResult -User $User -Entry $Entry -Action $Action -Activity 'Calendar Removal' -Message $Message -CalendarEntryId $CalendarEntryId
            Write-Log -Message $Message -Level $Level -Section 'Calendar Removal' -Activity $Action -Target $User -CalendarEntryId $CalendarEntryId
        }
        # ==============================
        # ^^^^^ Delete Selected Entries ^^^^^
        # ==============================

        $Summary.Level = if ($FailedCount -or $NotFoundCount) { 'WARN' } else { 'OK' }
        $Duration = (New-TimeSpan -Start $Start).ToString('hh\:mm\:ss')
        $SummaryLines = @("Removed: $RemovedCount", "Not found: $NotFoundCount", "Failed: $FailedCount", "Users: $UserCount", "Duration: $Duration")
        $Summary.Message = $SummaryLines -join "`n"
        Write-Log -Message (($SummaryLines -join '; ') + '.') -Level $Summary.Level -Section 'Completion' -Activity 'RunCompleted'
    } catch {
        $Summary.Level = 'ERROR'
        $Summary.Message = $_.Exception.Message
        try { Write-Log -Message $Summary.Message -Level 'ERROR' -Section 'Removal' -Activity 'RunFailed' } catch {
            $Summary.Message += "`n$($_.Exception.Message)"
        }
    } finally {
        Complete-CalendarRun -Settings $Settings -RunState $RunState -Summary $Summary
    }
    return $Summary
}
# ========================================
# ^^^^^ Remove Calendar Entries ^^^^^
# ========================================
# ==================================================
# ^^^^^ Query and Removal Workflow ^^^^^
# ==================================================

# ==================================================
# MARK: GUI Helpers
# ==================================================
function New-FormLabel {
    param([string]$Text)
    $Label = [Windows.Forms.Label]::new()
    $Label.Text = $Text
    $Label.AutoSize = $True
    $Label.Anchor = 'Left'
    return $Label
}

function New-FormButton {
    param([string]$Text)
    $Button = [Windows.Forms.Button]::new()
    $Button.Text = $Text
    $Button.AutoSize = $True
    $Button.MinimumSize = [Drawing.Size]::new(95, 29)
    return $Button
}

function New-FormRadio {
    param([string]$Text)
    $Radio = [Windows.Forms.RadioButton]::new()
    $Radio.Text = $Text
    $Radio.AutoSize = $True
    $Radio.Anchor = 'Left'
    return $Radio
}

function New-FormTable {
    param([bool]$Fill = $False)
    $Table = [Windows.Forms.TableLayoutPanel]::new()
    $Table.AutoSize = -not $Fill
    $Table.AutoSizeMode = 'GrowAndShrink'
    $Table.Dock = if ($Fill) { 'Fill' } else { 'Top' }
    $Table.ColumnCount = 3
    [void]$Table.ColumnStyles.Add([Windows.Forms.ColumnStyle]::new('AutoSize'))
    [void]$Table.ColumnStyles.Add([Windows.Forms.ColumnStyle]::new('Percent', 100))
    [void]$Table.ColumnStyles.Add([Windows.Forms.ColumnStyle]::new('AutoSize'))
    return $Table
}

function Add-FormRow {
    param($Table, [string]$Label, $Field, $Button, [string]$HelpText, $LabelControl)
    $Row = $Table.RowCount
    $Table.RowCount++
    [void]$Table.RowStyles.Add([Windows.Forms.RowStyle]::new('AutoSize'))
    if (-not $LabelControl) { $LabelControl = New-FormLabel -Text $Label }
    $Table.Controls.Add($LabelControl, 0, $Row)
    $Field.Dock = 'Fill'
    $Table.Controls.Add($Field, 1, $Row)
    if ($Button) {
        $Button.Margin = [Windows.Forms.Padding]::new(8, 3, 3, 3)
        $Table.Controls.Add($Button, 2, $Row)
    } elseif ($HelpText) {
        $Field.Dock = 'None'
        $Field.Anchor = 'Left, Right'
        $Field.Margin = [Windows.Forms.Padding]::new(3, 7, 3, 7)
        $HelpLabel = New-FormLabel -Text $HelpText
        if (-not [Windows.Forms.SystemInformation]::HighContrast) { $HelpLabel.ForeColor = [Drawing.Color]::FromArgb(82, 82, 82) }
        $HelpLabel.Margin = [Windows.Forms.Padding]::new(10, 4, 3, 4)
        $Table.Controls.Add($HelpLabel, 2, $Row)
    } else {
        $Table.SetColumnSpan($Field, 2)
    }
}

function Add-FormSection {
    param($Table, [string]$Title, $Child, [Drawing.Font]$TitleFont)
    $Group = [Windows.Forms.GroupBox]::new()
    $Group.Text = $Title
    $Group.Dock = 'Fill'
    $Group.AutoSize = $True
    $Group.AutoSizeMode = 'GrowAndShrink'
    $Group.Font = $TitleFont
    $Child.Font = $Table.Font
    $Group.BackColor = if ([Windows.Forms.SystemInformation]::HighContrast) { [Drawing.SystemColors]::Window } else { [Drawing.Color]::White }
    $Group.Margin = [Windows.Forms.Padding]::new(0, 4, 0, 4)
    $Group.Padding = [Windows.Forms.Padding]::new(14, 5, 14, 7)
    $Group.Controls.Add($Child)
    $Row = $Table.RowCount
    $Table.RowCount++
    [void]$Table.RowStyles.Add([Windows.Forms.RowStyle]::new('AutoSize'))
    $Table.Controls.Add($Group, 0, $Row)
    $Table.SetColumnSpan($Group, 3)
}

function Set-PreviewGridStyle {
    param([Windows.Forms.DataGridView]$Grid, [Drawing.Font]$HeaderFont, [bool]$HighContrast)

    $Grid.BorderStyle = 'FixedSingle'
    $Grid.BackgroundColor = [Drawing.SystemColors]::Window
    $Grid.CellBorderStyle = 'SingleHorizontal'
    $Grid.ColumnHeadersBorderStyle = 'Single'
    $Grid.ColumnHeadersDefaultCellStyle.Font = $HeaderFont
    $Grid.ColumnHeadersDefaultCellStyle.Padding = [Windows.Forms.Padding]::new(8, 3, 8, 3)
    $Grid.ColumnHeadersHeightSizeMode = 'DisableResizing'
    $Grid.ColumnHeadersHeight = [Math]::Max(34, $HeaderFont.Height + 12)
    $Grid.DefaultCellStyle.Padding = [Windows.Forms.Padding]::new(8, 2, 8, 2)
    $Grid.RowTemplate.Height = [Math]::Max(28, $Grid.Font.Height + 10)
    if (-not $HighContrast) {
        $Grid.EnableHeadersVisualStyles = $False
        $Grid.GridColor = [Drawing.Color]::FromArgb(225, 222, 217)
        $Grid.ColumnHeadersDefaultCellStyle.BackColor = [Drawing.Color]::FromArgb(233, 227, 233)
        $Grid.ColumnHeadersDefaultCellStyle.ForeColor = [Drawing.Color]::FromArgb(75, 35, 64)
        $Grid.ColumnHeadersDefaultCellStyle.SelectionBackColor = $Grid.ColumnHeadersDefaultCellStyle.BackColor
        $Grid.ColumnHeadersDefaultCellStyle.SelectionForeColor = $Grid.ColumnHeadersDefaultCellStyle.ForeColor
        $Grid.AlternatingRowsDefaultCellStyle.BackColor = [Drawing.Color]::FromArgb(248, 246, 242)
        $Grid.DefaultCellStyle.SelectionBackColor = [Drawing.Color]::FromArgb(100, 53, 86)
        $Grid.DefaultCellStyle.SelectionForeColor = [Drawing.Color]::White
    }
    foreach ($Column in $Grid.Columns) {
        switch ($Column.Name) {
            'Target Username' { $Column.FillWeight = 160; $Column.MinimumWidth = 150 }
            'Subject' { $Column.FillWeight = 175; $Column.MinimumWidth = 145 }
            { $_ -in 'Start', 'End' } { $Column.FillWeight = 95; $Column.MinimumWidth = 128 }
            'All Day' { $Column.FillWeight = 45; $Column.MinimumWidth = 70 }
            'Show As' { $Column.FillWeight = 55; $Column.MinimumWidth = 74 }
            'Calendar Entry ID' { $Column.FillWeight = 145; $Column.MinimumWidth = 122 }
            'Holiday' { $Column.FillWeight = 200 }
        }
    }
}

function Add-PreviewGridRows {
    param([Windows.Forms.DataGridView]$Grid, [string[]]$Columns, [object[]]$Rows)

    foreach ($Row in $Rows) {
        $Values = [object[]]@($Columns | ForEach-Object { [string]$Row.$_ })
        [void]$Grid.Rows.Add($Values)
    }
}

function Set-RemovalGridColumnWidths {
    param([Windows.Forms.DataGridView]$Grid)

    $MaximumWidth = [int](400 * $Grid.Font.SizeInPoints / 9)
    foreach ($Column in $Grid.Columns) {
        $HeaderFont = if ($Grid.ColumnHeadersDefaultCellStyle.Font) { $Grid.ColumnHeadersDefaultCellStyle.Font } else { $Grid.Font }
        $Width = [Windows.Forms.TextRenderer]::MeasureText($Column.HeaderText, $HeaderFont).Width +
            $Grid.ColumnHeadersDefaultCellStyle.Padding.Horizontal + 24
        if ($Column -isnot [Windows.Forms.DataGridViewCheckBoxColumn]) {
            $Count = [Math]::Min(100, $Grid.Rows.Count)
            for ($Index = 0; $Index -lt $Count; $Index++) {
                $Value = [string]$Grid.Rows[$Index].Cells[$Column.Index].Value
                $CellWidth = [Windows.Forms.TextRenderer]::MeasureText($Value, $Grid.Font).Width +
                    $Grid.DefaultCellStyle.Padding.Horizontal + 8
                $Width = [Math]::Max($Width, $CellWidth)
            }
        }
        $Column.Width = [Math]::Max($Column.MinimumWidth, [Math]::Min($MaximumWidth, $Width))
    }
}

function Show-SourcePreview {
    param([string]$Title, [string[]]$Columns, [object[]]$Rows, [Drawing.Size]$Size = [Drawing.Size]::new(560, 340))

    $Dialog = [Windows.Forms.Form]::new()
    $HeaderFont = [Drawing.Font]::new($Form.Font, [Drawing.FontStyle]::Bold)
    try {
        $Dialog.Text = $Title
        $Dialog.StartPosition = 'CenterParent'
        $Dialog.ShowInTaskbar = $False
        $Dialog.ClientSize = $Size
        $Dialog.MinimumSize = [Drawing.Size]::new(420, 260)
        $Dialog.Font = $Form.Font
        $Dialog.BackColor = $Form.BackColor
        $Dialog.Padding = [Windows.Forms.Padding]::new(14)
        $Grid = [Windows.Forms.DataGridView]::new()
        $Grid.Dock = 'Fill'
        $Grid.ReadOnly = $True
        $Grid.AllowUserToAddRows = $False
        $Grid.AllowUserToDeleteRows = $False
        $Grid.RowHeadersVisible = $False
        $Grid.AutoSizeColumnsMode = 'Fill'
        $Grid.ClipboardCopyMode = 'EnableAlwaysIncludeHeaderText'
        foreach ($Column in $Columns) { [void]$Grid.Columns.Add($Column, $Column) }
        Set-PreviewGridStyle -Grid $Grid -HeaderFont $HeaderFont -HighContrast ([Windows.Forms.SystemInformation]::HighContrast)
        Add-PreviewGridRows -Grid $Grid -Columns $Columns -Rows $Rows
        $Footer = [Windows.Forms.TableLayoutPanel]::new()
        $Footer.Dock = 'Bottom'
        $Footer.AutoSize = $True
        $Footer.ColumnCount = 2
        $Footer.Padding = [Windows.Forms.Padding]::new(0, 8, 0, 0)
        [void]$Footer.ColumnStyles.Add([Windows.Forms.ColumnStyle]::new('Percent', 100))
        [void]$Footer.ColumnStyles.Add([Windows.Forms.ColumnStyle]::new('AutoSize'))
        $Hint = New-FormLabel -Text 'Select cells and press Ctrl+C to copy.'
        $Close = New-FormButton -Text 'Close'
        $Close.DialogResult = 'Cancel'
        $Footer.Controls.Add($Hint, 0, 0)
        $Footer.Controls.Add($Close, 1, 0)
        $Dialog.Controls.Add($Grid)
        $Dialog.Controls.Add($Footer)
        $Dialog.CancelButton = $Close
        [void]$Dialog.ShowDialog($Form)
    } finally {
        $Dialog.Dispose()
        $HeaderFont.Dispose()
    }
}

function Show-EntrySelection {
    param([string]$Title, [object[]]$Entries, $Selected)

    $Columns = @('Target Username', 'Subject', 'Start', 'End', 'All Day', 'Category', 'Region', 'Show As', 'Calendar Entry ID')
    $Working = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
    foreach ($Key in @($Selected)) { if ($Key) { [void]$Working.Add($Key) } }
    $Dialog = [Windows.Forms.Form]::new()
    $CountFont = [Drawing.Font]::new($Form.Font, [Drawing.FontStyle]::Bold)
    try {
        $Dialog.Text = $Title
        $Dialog.StartPosition = 'CenterParent'
        $Dialog.ShowInTaskbar = $False
        $Dialog.ClientSize = [Drawing.Size]::new(1040, 540)
        $Dialog.MinimumSize = [Drawing.Size]::new(760, 380)
        $Dialog.Font = $Form.Font
        $Dialog.BackColor = $Form.BackColor
        $DialogLayout = [Windows.Forms.TableLayoutPanel]::new()
        $DialogLayout.Dock = 'Fill'
        $DialogLayout.Padding = [Windows.Forms.Padding]::new(14)
        $DialogLayout.ColumnCount = 1
        $DialogLayout.RowCount = 4
        [void]$DialogLayout.ColumnStyles.Add([Windows.Forms.ColumnStyle]::new('Percent', 100))
        [void]$DialogLayout.RowStyles.Add([Windows.Forms.RowStyle]::new('AutoSize'))
        [void]$DialogLayout.RowStyles.Add([Windows.Forms.RowStyle]::new('AutoSize'))
        [void]$DialogLayout.RowStyles.Add([Windows.Forms.RowStyle]::new('Percent', 100))
        [void]$DialogLayout.RowStyles.Add([Windows.Forms.RowStyle]::new('AutoSize'))
        $Dialog.Controls.Add($DialogLayout)

        # ==============================
        # MARK: Selection Toolbar
        # ==============================
        $Toolbar = [Windows.Forms.FlowLayoutPanel]::new()
        $Toolbar.AutoSize = $True
        $Toolbar.Dock = 'Fill'
        $UserFilter = [Windows.Forms.ComboBox]::new()
        $UserFilter.DropDownStyle = 'DropDownList'
        $UserFilter.Width = 270
        [void]$UserFilter.Items.Add('All users')
        foreach ($User in @($Entries | ForEach-Object { $_.'Target Username' } | Sort-Object -Unique)) { [void]$UserFilter.Items.Add($User) }
        $UserFilter.SelectedIndex = 0
        $TextFilter = [Windows.Forms.TextBox]::new()
        $TextFilter.Width = 190
        $SelectShown = New-FormButton -Text 'Select shown'
        $ClearShown = New-FormButton -Text 'Clear shown'
        $CountLabel = New-FormLabel -Text ''
        $CountLabel.Font = $CountFont
        $CountLabel.Margin = [Windows.Forms.Padding]::new(12, 8, 3, 3)
        $UserLabel = New-FormLabel -Text 'User:'
        $TextLabel = New-FormLabel -Text 'Contains:'
        foreach ($Label in @($UserLabel, $TextLabel)) { $Label.Margin = [Windows.Forms.Padding]::new(3, 8, 3, 3) }
        foreach ($Item in @($UserLabel, $UserFilter, $TextLabel, $TextFilter, $SelectShown, $ClearShown, $CountLabel)) { $Toolbar.Controls.Add($Item) }
        $DialogLayout.Controls.Add($Toolbar, 0, 0)
        $SelectAll = & $NewLink 'Select all entries'
        $ClearAll = & $NewLink 'Clear all selections'
        $AllEntriesHint = New-FormLabel -Text '(includes entries hidden by filters)'
        $DialogLayout.Controls.Add((& $NewFlow @($SelectAll, $ClearAll, $AllEntriesHint)), 0, 1)
        # ==============================
        # ^^^^^ Selection Toolbar ^^^^^
        # ==============================

        # ==============================
        # MARK: Selection Grid and Buttons
        # ==============================
        $Grid = [Windows.Forms.DataGridView]::new()
        $Grid.Dock = 'Fill'
        $Grid.AllowUserToAddRows = $False
        $Grid.AllowUserToDeleteRows = $False
        $Grid.AllowUserToResizeRows = $False
        $Grid.RowHeadersVisible = $False
        $Grid.AutoSizeColumnsMode = 'None'
        $Grid.ScrollBars = 'Both'
        $Grid.SelectionMode = 'FullRowSelect'
        $Grid.Margin = [Windows.Forms.Padding]::new(0, 8, 0, 8)
        $CheckColumn = [Windows.Forms.DataGridViewCheckBoxColumn]::new()
        $CheckColumn.Name = 'Remove'
        $CheckColumn.HeaderText = 'Remove'
        $CheckColumn.FillWeight = 45
        $CheckColumn.MinimumWidth = 74
        [void]$Grid.Columns.Add($CheckColumn)
        foreach ($Column in $Columns) {
            $Index = $Grid.Columns.Add($Column, $Column)
            $Grid.Columns[$Index].ReadOnly = $True
        }
        Set-PreviewGridStyle -Grid $Grid -HeaderFont $CountFont -HighContrast ([Windows.Forms.SystemInformation]::HighContrast)
        foreach ($Entry in $Entries) {
            $Key = Get-CalendarEntryKey -Entry $Entry
            $Values = [object[]](@($Working.Contains($Key)) + @($Columns | ForEach-Object { [string]$Entry.$_ }))
            $RowIndex = $Grid.Rows.Add($Values)
            $Grid.Rows[$RowIndex].Tag = $Key
        }
        Set-RemovalGridColumnWidths -Grid $Grid
        $DialogLayout.Controls.Add($Grid, 0, 2)

        $Buttons = [Windows.Forms.FlowLayoutPanel]::new()
        $Buttons.AutoSize = $True
        $Buttons.Dock = 'Fill'
        $Buttons.FlowDirection = 'RightToLeft'
        $Apply = New-FormButton -Text 'Apply selection'
        $Apply.DialogResult = 'OK'
        $Cancel = New-FormButton -Text 'Cancel'
        $Cancel.DialogResult = 'Cancel'
        $Buttons.Controls.Add($Apply)
        $Buttons.Controls.Add($Cancel)
        $DialogLayout.Controls.Add($Buttons, 0, 3)
        $Dialog.AcceptButton = $Apply
        $Dialog.CancelButton = $Cancel
        # ==============================
        # ^^^^^ Selection Grid and Buttons ^^^^^
        # ==============================

        $UpdateCount = { $CountLabel.Text = "$($Working.Count) of $(@($Entries).Count) selected" }
        $Grid.Add_CurrentCellDirtyStateChanged({ if ($Grid.IsCurrentCellDirty) { [void]$Grid.CommitEdit('CurrentCellChange') } })
        $Grid.Add_CellValueChanged({
            param($Sender, $EventArgs)
            if ($EventArgs.ColumnIndex -ne 0 -or $EventArgs.RowIndex -lt 0) { return }
            $Row = $Grid.Rows[$EventArgs.RowIndex]
            if ([bool]$Row.Cells[0].Value) { [void]$Working.Add($Row.Tag) } else { [void]$Working.Remove($Row.Tag) }
            & $UpdateCount
        })
        $ApplyFilter = {
            $Grid.CurrentCell = $Null
            $User = if ($UserFilter.SelectedIndex -gt 0) { [string]$UserFilter.SelectedItem } else { '' }
            $Text = $TextFilter.Text.Trim()
            foreach ($Row in $Grid.Rows) {
                $Show = -not $User -or [string]$Row.Cells['Target Username'].Value -eq $User
                if ($Show -and $Text) {
                    $Show = $False
                    foreach ($Name in $Columns) {
                        if (([string]$Row.Cells[$Name].Value).IndexOf($Text, [StringComparison]::OrdinalIgnoreCase) -ge 0) { $Show = $True; break }
                    }
                }
                $Row.Visible = $Show
            }
        }
        $SetSelection = {
            param([bool]$Value, [switch]$All)
            $Grid.CurrentCell = $Null
            foreach ($Row in $Grid.Rows) {
                if (($All -or $Row.Visible) -and [bool]$Row.Cells[0].Value -ne $Value) {
                    $Row.Cells[0].Value = $Value
                }
            }
        }
        $SelectShown.Add_Click({ & $SetSelection $True })
        $ClearShown.Add_Click({ & $SetSelection $False })
        $SelectAll.Add_LinkClicked({ & $SetSelection $True -All })
        $ClearAll.Add_LinkClicked({ & $SetSelection $False -All })
        $UserFilter.Add_SelectedIndexChanged($ApplyFilter)
        $TextFilter.Add_TextChanged($ApplyFilter)
        & $UpdateCount
        if ($Dialog.ShowDialog($Form) -eq 'OK') { return , ([string[]]@($Working)) }
        return $Null
    } finally {
        $Dialog.Dispose()
        $CountFont.Dispose()
    }
}

function Show-DeleteConfirmation {
    param([string]$Message, [string]$Title)

    $Dialog = [Windows.Forms.Form]::new()
    try {
        $Dialog.Text = if ($Title) { $Title } else { 'Confirm Calendar Removal' }
        $Dialog.StartPosition = 'CenterParent'
        $Dialog.FormBorderStyle = 'FixedDialog'
        $Dialog.ShowInTaskbar = $False
        $Dialog.MinimizeBox = $False
        $Dialog.MaximizeBox = $False
        $Dialog.AutoSize = $True
        $Dialog.AutoSizeMode = 'GrowAndShrink'
        $Dialog.Font = $Form.Font
        $Table = [Windows.Forms.TableLayoutPanel]::new()
        $Table.AutoSize = $True
        $Table.AutoSizeMode = 'GrowAndShrink'
        $Table.Padding = [Windows.Forms.Padding]::new(14)
        $Table.ColumnCount = 2
        $Table.RowCount = 2
        $Text = New-FormLabel -Text $Message
        $Text.MaximumSize = [Drawing.Size]::new(540, 0)
        $Text.Margin = [Windows.Forms.Padding]::new(3, 3, 3, 12)
        $Table.Controls.Add($Text, 0, 0)
        $Table.SetColumnSpan($Text, 2)
        $Buttons = [Windows.Forms.FlowLayoutPanel]::new()
        $Buttons.AutoSize = $True
        $Buttons.FlowDirection = 'RightToLeft'
        $Buttons.Anchor = 'Right'
        $Buttons.Margin = [Windows.Forms.Padding]::new(3, 12, 3, 3)
        $Ok = New-FormButton -Text 'Confirm Deletion'
        $Ok.DialogResult = 'OK'
        if (-not [Windows.Forms.SystemInformation]::HighContrast) {
            $Ok.FlatStyle = 'Flat'
            $Ok.UseVisualStyleBackColor = $False
            $Ok.BackColor = [Drawing.Color]::FromArgb(164, 38, 44)
            $Ok.ForeColor = [Drawing.Color]::White
            $Ok.FlatAppearance.BorderColor = [Drawing.Color]::FromArgb(139, 31, 37)
            $Ok.FlatAppearance.MouseOverBackColor = [Drawing.Color]::FromArgb(139, 31, 37)
            $Ok.FlatAppearance.MouseDownBackColor = [Drawing.Color]::FromArgb(118, 26, 31)
        }
        $Cancel = New-FormButton -Text 'Cancel'
        $Cancel.DialogResult = 'Cancel'
        $Buttons.Controls.Add($Cancel)
        $Buttons.Controls.Add($Ok)
        $Table.Controls.Add($Buttons, 0, 1)
        $Table.SetColumnSpan($Buttons, 2)
        $Dialog.Controls.Add($Table)
        $Dialog.CancelButton = $Cancel
        # Default focus stays on Cancel so pressing Enter cannot approve a deletion.
        $Dialog.Add_Shown({ [void]$Cancel.Focus() })
        return ($Dialog.ShowDialog($Form) -eq 'OK')
    } finally { $Dialog.Dispose() }
}

function Show-RunSummary {
    param([string]$Title, [string]$Message, [string]$Level, [string]$LogPath, [string]$ResultsPath)

    $Dialog = [Windows.Forms.Form]::new()
    $SummaryFont = [Drawing.Font]::new($Form.Font.FontFamily, ($Form.Font.SizeInPoints + 1))
    $KeyFont = [Drawing.Font]::new($SummaryFont, [Drawing.FontStyle]::Bold)
    $HighContrast = [Windows.Forms.SystemInformation]::HighContrast
    try {
        $Scale = $Dialog.DeviceDpi / 96
        $ContentWidth = [int](820 * $Scale)
        $Dialog.Text = $Title
        $Dialog.StartPosition = 'CenterParent'
        $Dialog.FormBorderStyle = 'FixedDialog'
        $Dialog.ShowInTaskbar = $False
        $Dialog.MinimizeBox = $False
        $Dialog.MaximizeBox = $False
        $Dialog.AutoSize = $True
        $Dialog.AutoSizeMode = 'GrowAndShrink'
        $Dialog.Font = $SummaryFont
        $Dialog.BackColor = if ($HighContrast) { [Drawing.SystemColors]::Control } else { $Form.BackColor }

        # ==============================
        # MARK: Summary Rows
        # ==============================
        # "Key: value" lines become aligned two-column rows; other lines span both columns.
        $Rows = [Collections.Generic.List[object]]::new()
        foreach ($Line in ($Message.Trim() -split "`r?`n")) {
            if (-not $Line.Trim()) { $Rows.Add(@{ Gap = $True }) }
            elseif ($Line -match '^([A-Za-z][A-Za-z ]{0,30}):\s+(.+)$') { $Rows.Add(@{ Key = "$($Matches[1]):"; Value = $Matches[2] }) }
            else { $Rows.Add(@{ Text = $Line }) }
        }
        if ($LogPath -or $ResultsPath) { $Rows.Add(@{ Gap = $True }) }
        if ($LogPath) { $Rows.Add(@{ Key = 'Log:'; Value = $LogPath }) }
        if ($ResultsPath) { $Rows.Add(@{ Key = 'Results:'; Value = $ResultsPath }) }
        $KeyWidth = 0
        foreach ($Row in $Rows) {
            if ($Row.Key) { $KeyWidth = [Math]::Max($KeyWidth, [Windows.Forms.TextRenderer]::MeasureText($Row.Key, $KeyFont).Width) }
        }

        $Lines = [Windows.Forms.TableLayoutPanel]::new()
        $Lines.AutoSize = $True
        $Lines.AutoSizeMode = 'GrowAndShrink'
        $Lines.ColumnCount = 2
        $Lines.Margin = [Windows.Forms.Padding]::new(0)
        [void]$Lines.ColumnStyles.Add([Windows.Forms.ColumnStyle]::new('AutoSize'))
        [void]$Lines.ColumnStyles.Add([Windows.Forms.ColumnStyle]::new('AutoSize'))
        $LineMargin = [Windows.Forms.Padding]::new(3, [int](5 * $Scale), 3, [int](5 * $Scale))
        foreach ($Row in $Rows) {
            $RowIndex = $Lines.RowCount
            $Lines.RowCount++
            if ($Row.Gap) {
                [void]$Lines.RowStyles.Add([Windows.Forms.RowStyle]::new('Absolute', [int](12 * $Scale)))
                continue
            }
            [void]$Lines.RowStyles.Add([Windows.Forms.RowStyle]::new('AutoSize'))
            if ($Row.Key) {
                $KeyLabel = New-FormLabel -Text $Row.Key
                $KeyLabel.Font = $KeyFont
                $KeyLabel.Anchor = 'Left, Top'
                $KeyLabel.Margin = $LineMargin
                $ValueLabel = New-FormLabel -Text $Row.Value
                $ValueLabel.Anchor = 'Left, Top'
                $ValueLabel.Margin = [Windows.Forms.Padding]::new([int](12 * $Scale), $LineMargin.Top, 3, $LineMargin.Bottom)
                $ValueLabel.MaximumSize = [Drawing.Size]::new(($ContentWidth - $KeyWidth - [int](24 * $Scale)), 0)
                $Lines.Controls.Add($KeyLabel, 0, $RowIndex)
                $Lines.Controls.Add($ValueLabel, 1, $RowIndex)
            } else {
                $TextLabel = New-FormLabel -Text $Row.Text
                $TextLabel.Anchor = 'Left, Top'
                $TextLabel.Margin = $LineMargin
                $TextLabel.MaximumSize = [Drawing.Size]::new($ContentWidth, 0)
                $Lines.Controls.Add($TextLabel, 0, $RowIndex)
                $Lines.SetColumnSpan($TextLabel, 2)
            }
        }
        # ==============================
        # ^^^^^ Summary Rows ^^^^^
        # ==============================

        # ==============================
        # MARK: Summary Layout and Buttons
        # ==============================
        $Content = [Windows.Forms.TableLayoutPanel]::new()
        $Content.AutoSize = $True
        $Content.AutoSizeMode = 'GrowAndShrink'
        $Content.Dock = 'Fill'
        $Content.ColumnCount = 2
        $Content.Margin = [Windows.Forms.Padding]::new(0)
        $Content.Padding = [Windows.Forms.Padding]::new([int](22 * $Scale), [int](18 * $Scale), [int](22 * $Scale), [int](18 * $Scale))
        $Content.BackColor = if ($HighContrast) { [Drawing.SystemColors]::Window } else { [Drawing.Color]::White }
        $Content.MinimumSize = [Drawing.Size]::new(($ContentWidth + [int](110 * $Scale)), 0)
        $SystemIcon = switch ($Level) { 'ERROR' { [Drawing.SystemIcons]::Error } 'WARN' { [Drawing.SystemIcons]::Warning } default { [Drawing.SystemIcons]::Information } }
        $IconBox = [Windows.Forms.PictureBox]::new()
        $IconBox.Image = $SystemIcon.ToBitmap()
        $IconBox.SizeMode = 'AutoSize'
        $IconBox.Margin = [Windows.Forms.Padding]::new(0, [int](6 * $Scale), [int](18 * $Scale), 0)
        $Content.Controls.Add($IconBox, 0, 0)
        $Content.Controls.Add($Lines, 1, 0)

        $Footer = [Windows.Forms.FlowLayoutPanel]::new()
        $Footer.AutoSize = $True
        $Footer.Dock = 'Fill'
        $Footer.FlowDirection = 'RightToLeft'
        $Footer.Margin = [Windows.Forms.Padding]::new(0)
        $Footer.Padding = [Windows.Forms.Padding]::new([int](12 * $Scale), [int](10 * $Scale), [int](12 * $Scale), [int](10 * $Scale))
        $Ok = New-FormButton -Text 'OK'
        $Ok.DialogResult = 'OK'
        $Footer.Controls.Add($Ok)

        $Outer = [Windows.Forms.TableLayoutPanel]::new()
        $Outer.AutoSize = $True
        $Outer.AutoSizeMode = 'GrowAndShrink'
        $Outer.ColumnCount = 1
        $Outer.Margin = [Windows.Forms.Padding]::new(0)
        $Outer.Controls.Add($Content, 0, 0)
        $Outer.Controls.Add($Footer, 0, 1)
        $Dialog.Controls.Add($Outer)
        $Dialog.AcceptButton = $Ok
        $Dialog.CancelButton = $Ok
        $Dialog.Add_Shown({ [void]$Ok.Focus() })
        # ==============================
        # ^^^^^ Summary Layout and Buttons ^^^^^
        # ==============================
        [void]$Dialog.ShowDialog($Form)
    } finally {
        if ($IconBox -and $IconBox.Image) { $IconBox.Image.Dispose() }
        $Dialog.Dispose()
        $KeyFont.Dispose()
        $SummaryFont.Dispose()
    }
}

function Show-GraphSettings {
    $Dialog = [Windows.Forms.Form]::new()
    try {
        $Dialog.Text = 'Microsoft Graph Settings'
        $Dialog.StartPosition = 'CenterParent'
        $Dialog.FormBorderStyle = 'FixedDialog'
        $Dialog.ShowInTaskbar = $False
        $Dialog.MinimizeBox = $False
        $Dialog.MaximizeBox = $False
        $Dialog.ClientSize = [Drawing.Size]::new(535, 180)
        $Dialog.Font = $Form.Font
        $Table = New-FormTable
        $Table.Padding = [Windows.Forms.Padding]::new(10)
        $ClientIdTextBox = [Windows.Forms.TextBox]::new()
        $TenantIdTextBox = [Windows.Forms.TextBox]::new()
        $ClientIdTextBox.Text = $Script:ClientId
        $TenantIdTextBox.Text = $Script:TenantId
        Add-FormRow -Table $Table -Label 'Application (client) ID:' -Field $ClientIdTextBox
        Add-FormRow -Table $Table -Label 'Directory (tenant) ID:' -Field $TenantIdTextBox
        $SecretBox = [Windows.Forms.TextBox]::new()
        $SecretBox.UseSystemPasswordChar = $True
        Add-FormRow -Table $Table -Label 'Client secret value:' -Field $SecretBox
        $HasSecret = $Null -ne $GraphSession.ClientSecret
        # The placeholder only signals that a secret is set; the real secret is never placed in the box.
        $SecretPlaceholder = @{ Text = [string]::new('*', 16); Active = $False }
        $ShowSecretPlaceholder = {
            if ($GraphSession.ClientSecret -and -not $SecretBox.Text) {
                $SecretBox.Text = $SecretPlaceholder.Text
                $SecretPlaceholder.Active = $True
            }
        }
        $SecretBox.Add_Enter({
            if ($SecretPlaceholder.Active) {
                $SecretPlaceholder.Active = $False
                $SecretBox.Text = ''
            }
        })
        $SecretBox.Add_Leave($ShowSecretPlaceholder)
        & $ShowSecretPlaceholder
        $SecretStatusLabel = New-FormLabel -Text $(if ($HasSecret) { 'A secret is set for this session (shown masked). Leave it unchanged to keep it with the same IDs.' }
            else { 'Optional. Leave blank to be prompted for each run.' })
        $SecretStatusLabel.MaximumSize = [Drawing.Size]::new(390, 0)
        Add-FormRow -Table $Table -Label '' -Field $SecretStatusLabel
        $ClearSecret = [Windows.Forms.CheckBox]::new()
        $ClearSecret.Text = 'Confirm clearing the session secret'
        $ClearSecret.AutoSize = $True
        $ClearSecret.Anchor = 'Left'
        $ClearSecret.Enabled = $HasSecret
        $ClearSecretButton = New-FormButton -Text 'Clear secret'
        $ClearSecretButton.Enabled = $False
        $ClearSecretButton.Margin = [Windows.Forms.Padding]::new(12, 3, 3, 3)
        $ClearSecret.Add_CheckedChanged({
            $SecretBox.Enabled = -not $ClearSecret.Checked
            $ClearSecretButton.Enabled = $ClearSecret.Checked -and $Null -ne $GraphSession.ClientSecret
        })
        $ClearSecretButton.Add_Click({
            if ($GraphSession.ClientSecret) { $GraphSession.ClientSecret.Dispose() }
            $GraphSession.ClientSecret = $Null
            $SecretPlaceholder.Active = $False
            $SecretBox.Text = ''
            $ClearSecret.Checked = $False
            $ClearSecret.Enabled = $False
            $ClearSecretButton.Enabled = $False
            $SecretStatusLabel.Text = 'Session secret cleared. Enter a new secret, or leave blank to be prompted for each run.'
            [void]$SecretBox.Focus()
        })
        $ClearSecretFlow = [Windows.Forms.FlowLayoutPanel]::new()
        $ClearSecretFlow.AutoSize = $True
        $ClearSecretFlow.AutoSizeMode = 'GrowAndShrink'
        $ClearSecretFlow.WrapContents = $False
        $ClearSecretFlow.Margin = [Windows.Forms.Padding]::new(0)
        $ClearSecretFlow.Controls.Add($ClearSecret)
        $ClearSecretFlow.Controls.Add($ClearSecretButton)
        Add-FormRow -Table $Table -Label '' -Field $ClearSecretFlow
        $Save = New-FormButton -Text 'OK'
        $Cancel = New-FormButton -Text 'Cancel'
        $Cancel.DialogResult = 'Cancel'
        $ButtonRow = $Table.RowCount
        $Table.Controls.Add($Save, 1, $ButtonRow)
        $Save.Anchor = 'Right'
        $Table.Controls.Add($Cancel, 2, $ButtonRow)
        $Dialog.Controls.Add($Table)
        $Dialog.ClientSize = [Drawing.Size]::new($Dialog.ClientSize.Width, $Table.GetPreferredSize([Drawing.Size]::new($Dialog.ClientSize.Width, 0)).Height)
        $Dialog.AcceptButton = $Save
        $Dialog.CancelButton = $Cancel
        $Save.Add_Click({
            $ParsedGuid = [guid]::Empty
            if (-not [guid]::TryParse($ClientIdTextBox.Text.Trim(), [ref]$ParsedGuid) -or $ParsedGuid -eq [guid]::Empty -or
                -not [guid]::TryParse($TenantIdTextBox.Text.Trim(), [ref]$ParsedGuid) -or $ParsedGuid -eq [guid]::Empty) {
                [void][Windows.Forms.MessageBox]::Show($Dialog, 'Enter a valid non-empty GUID for both IDs.', 'Microsoft Graph Settings', 'OK', 'Warning')
                return
            }
            $Dialog.DialogResult = 'OK'
        })
        if ($Dialog.ShowDialog($Form) -eq 'OK') {
            $NewClientId = ([guid]$ClientIdTextBox.Text.Trim()).ToString()
            $NewTenantId = ([guid]$TenantIdTextBox.Text.Trim()).ToString()
            $EnteredSecret = if ($SecretPlaceholder.Active) { '' } else { $SecretBox.Text }
            $SetSecret = -not $ClearSecret.Checked -and -not [string]::IsNullOrWhiteSpace($EnteredSecret)
            if ($SetSecret -or $NewClientId -ne $Script:ClientId -or $NewTenantId -ne $Script:TenantId) {
                $NewSecret = if ($SetSecret) { ConvertTo-SecureString -String $EnteredSecret -AsPlainText -Force }
                if ($GraphSession.ClientSecret) { $GraphSession.ClientSecret.Dispose() }
                $GraphSession.ClientSecret = $NewSecret
            }
            $Script:ClientId = $NewClientId
            $Script:TenantId = $NewTenantId
            $GraphClientValue.Text = $Script:ClientId
            $GraphTenantValue.Text = $Script:TenantId
        }
    } finally { $Dialog.Dispose() }
}

function Show-GraphCredential {
    param([string]$ApplicationId)
    $Dialog = [Windows.Forms.Form]::new()
    try {
        $Dialog.Text = 'Microsoft Graph Client Secret'
        $Dialog.StartPosition = 'CenterParent'
        $Dialog.FormBorderStyle = 'FixedDialog'
        $Dialog.ShowInTaskbar = $False
        $Dialog.MinimizeBox = $False
        $Dialog.MaximizeBox = $False
        $Dialog.ClientSize = [Drawing.Size]::new(470, 115)
        $Dialog.Font = $Form.Font
        $Table = New-FormTable
        $Table.Padding = [Windows.Forms.Padding]::new(10)
        $SecretBox = [Windows.Forms.TextBox]::new()
        $SecretBox.UseSystemPasswordChar = $True
        Add-FormRow -Table $Table -Label 'Client secret value:' -Field $SecretBox
        $Ok = New-FormButton -Text 'Connect'
        $Ok.DialogResult = 'OK'
        $Ok.Enabled = $False
        $SecretBox.Add_TextChanged({ $Ok.Enabled = -not [string]::IsNullOrWhiteSpace($SecretBox.Text) })
        $Cancel = New-FormButton -Text 'Cancel'
        $Cancel.DialogResult = 'Cancel'
        $Table.Controls.Add($Ok, 1, 1)
        $Ok.Anchor = 'Right'
        $Table.Controls.Add($Cancel, 2, 1)
        $Dialog.Controls.Add($Table)
        $Dialog.AcceptButton = $Ok
        $Dialog.CancelButton = $Cancel
        if ($Dialog.ShowDialog($Form) -eq 'OK') {
            return [PSCredential]::new($ApplicationId, (ConvertTo-SecureString -String $SecretBox.Text -AsPlainText -Force))
        }
    } finally { $Dialog.Dispose() }
}

function Show-ModuleManager {
    $Dialog = [Windows.Forms.Form]::new()
    $TaskTimer = [Windows.Forms.Timer]::new()
    $HeaderFont = [Drawing.Font]::new($Form.Font, [Drawing.FontStyle]::Bold)
    $IntroFont = [Drawing.Font]::new($Form.Font.FontFamily, ($Form.Font.SizeInPoints + 1.5), [Drawing.FontStyle]::Regular, [Drawing.GraphicsUnit]::Point)
    $VersionFont = [Drawing.Font]::new($Form.Font.FontFamily, ($Form.Font.SizeInPoints + 1.5), [Drawing.FontStyle]::Bold, [Drawing.GraphicsUnit]::Point)
    $HighContrast = [Windows.Forms.SystemInformation]::HighContrast
    $Names = [string[]]@($ModuleCatalog | ForEach-Object { $_.Name })
    $Task = @{ Worker = $Null; Invocation = $Null; Busy = $False; Installing = $False }
    $Inventory = @{
        Installed = (Get-InstalledModuleVersions -Names $Names); Latest = @{}; Checked = $False
        Changed = [Collections.Generic.List[string]]::new()
    }
    try {
        $Scale = $Dialog.DeviceDpi / 96
        $Dialog.Text = 'PowerShell Modules'
        $Dialog.StartPosition = 'CenterParent'
        $Dialog.FormBorderStyle = 'FixedDialog'
        $Dialog.ShowInTaskbar = $False
        $Dialog.MinimizeBox = $False
        $Dialog.MaximizeBox = $False
        $Dialog.AutoSize = $True
        $Dialog.AutoSizeMode = 'GrowAndShrink'
        $Dialog.Font = $Form.Font
        $Dialog.BackColor = if ($HighContrast) { [Drawing.SystemColors]::Control } else { $Form.BackColor }
        $ToneColors = if ($HighContrast) {
            @{ Good = [Drawing.SystemColors]::WindowText; Warn = [Drawing.SystemColors]::WindowText; Bad = [Drawing.SystemColors]::WindowText; Neutral = [Drawing.SystemColors]::WindowText }
        } else {
            @{ Good = [Drawing.Color]::FromArgb(0, 110, 51); Warn = [Drawing.Color]::FromArgb(156, 87, 0); Bad = [Drawing.Color]::FromArgb(170, 30, 30); Neutral = $Form.ForeColor }
        }
        $EditionName = if ($PSVersionTable.PSEdition -eq 'Desktop') { 'Windows PowerShell' } else { 'PowerShell' }
        $UserModulePath = Join-Path ([Environment]::GetFolderPath('MyDocuments')) $(if ($PSVersionTable.PSEdition -eq 'Desktop') { 'WindowsPowerShell\Modules' } else { 'PowerShell\Modules' })

        # ==============================
        # MARK: Module Rows
        # ==============================
        $Grid = [Windows.Forms.TableLayoutPanel]::new()
        $Grid.AutoSize = $True
        $Grid.AutoSizeMode = 'GrowAndShrink'
        $Grid.ColumnCount = 8
        $Grid.CellBorderStyle = 'Single'
        $Grid.BackColor = if ($HighContrast) { [Drawing.SystemColors]::Window } else { [Drawing.Color]::White }
        $Grid.Margin = [Windows.Forms.Padding]::new(0, [int](8 * $Scale), 0, [int](8 * $Scale))
        for ($Index = 0; $Index -lt 8; $Index++) { [void]$Grid.ColumnStyles.Add([Windows.Forms.ColumnStyle]::new('AutoSize')) }
        $CellMargin = [Windows.Forms.Padding]::new([int](6 * $Scale), [int](7 * $Scale), [int](6 * $Scale), [int](7 * $Scale))
        $Grid.RowCount = 1
        [void]$Grid.RowStyles.Add([Windows.Forms.RowStyle]::new('AutoSize'))
        $Column = 0
        foreach ($HeaderText in @('Module', 'Used for', 'Needed', 'Installed', 'Latest', 'Status', '', '')) {
            $Header = New-FormLabel -Text $HeaderText
            $Header.Font = $HeaderFont
            $Header.Margin = $CellMargin
            $Grid.Controls.Add($Header, $Column, 0)
            $Column++
        }
        $RowControls = @{}
        foreach ($Module in $ModuleCatalog) {
            $RowIndex = $Grid.RowCount
            $Grid.RowCount++
            [void]$Grid.RowStyles.Add([Windows.Forms.RowStyle]::new('AutoSize'))
            $Controls = @{
                Name = (New-FormLabel -Text $Module.Name); Purpose = (New-FormLabel -Text $Module.Purpose)
                Needed = (New-FormLabel -Text $(if ($Module.Required) { 'Required' } else { 'Optional' }))
                Installed = (New-FormLabel -Text ''); Latest = (New-FormLabel -Text ''); Status = (New-FormLabel -Text '')
                Install = (New-FormButton -Text 'Install'); Update = (New-FormButton -Text 'Update')
            }
            $Controls.Name.Font = $HeaderFont
            $Controls.Purpose.MaximumSize = [Drawing.Size]::new([int](230 * $Scale), 0)
            $Column = 0
            foreach ($Key in @('Name', 'Purpose', 'Needed', 'Installed', 'Latest', 'Status', 'Install', 'Update')) {
                $Control = $Controls[$Key]
                $Control.Margin = $CellMargin
                if ($Control -is [Windows.Forms.Button]) {
                    $Control.MinimumSize = [Drawing.Size]::new([int](78 * $Scale), [int](27 * $Scale))
                    $Control.AutoSizeMode = 'GrowAndShrink'
                    $Control.Margin = [Windows.Forms.Padding]::new([int](5 * $Scale))
                    $Control.Anchor = 'None'
                    $Control.Tag = $Module.Name
                }
                $Grid.Controls.Add($Control, $Column, $RowIndex)
                $Column++
            }
            $RowControls[$Module.Name] = $Controls
        }
        # ==============================
        # ^^^^^ Module Rows ^^^^^
        # ==============================

        # ==============================
        # MARK: Module Status and Targets
        # ==============================
        $GetModuleStatus = {
            param($Module)
            $Installed = $Inventory.Installed[$Module.Name]
            $Latest = $Inventory.Latest[$Module.Name]
            if (-not $Installed) {
                if ($Module.Required) { @{ Text = 'Missing (required)'; Tone = 'Bad'; CanInstall = $True } }
                else { @{ Text = 'Not installed'; Tone = 'Warn'; CanInstall = $True } }
            } elseif ($Latest -and $Latest -gt $Installed) { @{ Text = 'Update available'; Tone = 'Warn'; CanUpdate = $True } }
            elseif ($Latest) { @{ Text = 'Up to date'; Tone = 'Good' } }
            elseif ($Inventory.Checked) { @{ Text = 'Latest unknown'; Tone = 'Neutral' } }
            else { @{ Text = 'Checking...'; Tone = 'Neutral' } }
        }
        $RenderRows = {
            $AnyAction = $False
            foreach ($Module in $ModuleCatalog) {
                $Controls = $RowControls[$Module.Name]
                $Status = & $GetModuleStatus $Module
                $Controls.Installed.Text = if ($Inventory.Installed[$Module.Name]) { [string]$Inventory.Installed[$Module.Name] } else { '-' }
                $Controls.Latest.Text = if ($Inventory.Latest[$Module.Name]) { [string]$Inventory.Latest[$Module.Name] } elseif ($Inventory.Checked) { 'Unavailable' } else { 'Checking...' }
                $Controls.Status.Text = $Status.Text
                $Controls.Status.ForeColor = $ToneColors[$Status.Tone]
                $Controls.Status.Font = if ($Status.Tone -in 'Bad', 'Warn') { $HeaderFont } else { $Dialog.Font }
                $Controls.Install.Enabled = -not $Task.Busy -and [bool]$Status.CanInstall
                $Controls.Update.Enabled = -not $Task.Busy -and [bool]$Status.CanUpdate
                if ($Status.CanInstall -or $Status.CanUpdate) { $AnyAction = $True }
            }
            $InstallAll.Enabled = -not $Task.Busy -and $AnyAction
            $Refresh.Enabled = -not $Task.Busy
        }
        $GetTargets = {
            param([string[]]$Requested)
            $Requested = [string[]]@($Requested | Where-Object { $_ } | ForEach-Object { [string]$_ })
            $Targets = [Collections.Generic.List[object]]::new()
            $GraphRequested = @($Requested | Where-Object { $_ -like 'Microsoft.Graph.*' }).Count -gt 0
            # Graph modules must load the same version, so every Graph module is pinned to one shared target version.
            # The lowest known gallery version is used so the pinned version exists for each Graph module.
            $GraphTarget = @($ModuleCatalog | Where-Object { $_.Name -like 'Microsoft.Graph.*' } |
                ForEach-Object { $Inventory.Latest[$_.Name] } | Where-Object { $_ } | Sort-Object) | Select-Object -First 1
            foreach ($Module in $ModuleCatalog) {
                $Installed = $Inventory.Installed[$Module.Name]
                $Latest = $Inventory.Latest[$Module.Name]
                $IsGraph = $Module.Name -like 'Microsoft.Graph.*'
                if ($IsGraph) {
                    if (-not $GraphRequested) { continue }
                    # Without a known target version, reinstall every Graph module from the latest release together.
                    if ($GraphTarget -and $Installed -and [version]$Installed -eq [version]$GraphTarget) { continue }
                    $Version = if ($GraphTarget) { [string]$GraphTarget } else { '' }
                } else {
                    if ($Module.Name -notin $Requested) { continue }
                    $Version = ''
                }
                $Targets.Add([pscustomobject]@{
                    Name = $Module.Name
                    Version = $Version
                    From = if ($Installed) { [string]$Installed } else { 'not installed' }
                    To = if ($Version) { $Version } elseif ($Latest) { [string]$Latest } else { 'latest' }
                })
            }
            return $Targets
        }
        # ==============================
        # ^^^^^ Module Status and Targets ^^^^^
        # ==============================

        # ==============================
        # MARK: Module Background Tasks
        # ==============================
        $StartTask = {
            param([object[]]$Installs)
            $Task.Busy = $True
            $Task.Installing = @($Installs).Count -gt 0
            $StatusText.ForeColor = $ToneColors.Neutral
            $StatusText.Text = if ($Task.Installing) { "Installing $(@($Installs | ForEach-Object { $_.Name }) -join ', ')... This can take a few minutes." }
                else { 'Checking the PowerShell Gallery for the latest versions...' }
            $Dialog.UseWaitCursor = $Task.Installing
            & $RenderRows
            $Worker = [PowerShell]::Create()
            try {
                foreach ($FunctionName in @('Get-InstalledModuleVersions', 'Invoke-ModuleTask')) {
                    $Definition = (Get-Item -LiteralPath "Function:\$FunctionName").Definition
                    [void]$Worker.AddScript("function $FunctionName {`n$Definition`n}", $False).AddStatement()
                }
                [void]$Worker.AddCommand('Invoke-ModuleTask').AddParameter('Names', $Names).AddParameter('Installs', [object[]]@($Installs))
                $Task.Worker = $Worker
                $Task.Invocation = $Worker.BeginInvoke()
                $TaskTimer.Start()
            } catch {
                $Worker.Dispose()
                $Task.Worker = $Null
                $Task.Busy = $Task.Installing = $False
                $Dialog.UseWaitCursor = $False
                $StatusText.ForeColor = $ToneColors.Bad
                $StatusText.Text = "Could not start the module task: $($_.Exception.Message)"
                & $RenderRows
            }
        }
        $TaskTimer.Interval = 200
        $TaskTimer.Add_Tick({
            if (-not $Task.Invocation.IsCompleted) { return }
            $TaskTimer.Stop()
            $WasInstalling = $Task.Installing
            $Errors = [Collections.Generic.List[string]]::new()
            try {
                $Output = @($Task.Worker.EndInvoke($Task.Invocation) | Where-Object { $_.PSObject.BaseObject -is [hashtable] })
                foreach ($WorkerError in $Task.Worker.Streams.Error) { $Errors.Add($WorkerError.Exception.Message) }
                if (-not $Output.Count) { throw 'The module task did not return a result.' }
                $Result = $Output[-1].PSObject.BaseObject
                $Inventory.Installed = $Result.Installed
                foreach ($Key in $Result.Latest.Keys) {
                    $ParsedVersion = $Null
                    if ([version]::TryParse($Result.Latest[$Key], [ref]$ParsedVersion)) { $Inventory.Latest[$Key] = $ParsedVersion }
                }
                $Inventory.Checked = $True
                foreach ($Name in $Result.Changed) { if ($Name -notin $Inventory.Changed) { $Inventory.Changed.Add($Name) } }
                foreach ($Message in $Result.Errors) { $Errors.Add($Message) }
            } catch { $Errors.Add($_.Exception.Message) }
            finally {
                $Task.Worker.Dispose()
                $Task.Worker = $Null
                $Task.Busy = $Task.Installing = $False
                $Dialog.UseWaitCursor = $False
            }
            $StatusLines = [Collections.Generic.List[string]]::new()
            if ($WasInstalling -and $Result -and $Result.Changed.Count) { $StatusLines.Add("Installed: $($Result.Changed -join ', ').") }
            if ($Inventory.Changed.Count) { $StatusLines.Add('Restart Calendar Manager to use the new module versions.') }
            if ($Errors.Count) { $StatusLines.Add("Problems: $($Errors -join ' | ')") }
            if (-not $StatusLines.Count) { $StatusLines.Add("Latest versions checked at $((Get-Date).ToString('HH:mm:ss')).") }
            $StatusText.ForeColor = if ($Errors.Count) { $ToneColors.Bad } elseif ($Inventory.Changed.Count) { $ToneColors.Good } else { $ToneColors.Neutral }
            $StatusText.Text = $StatusLines -join "`n"
            & $RenderRows
            if ($WasInstalling -and $Errors.Count) {
                [void][Windows.Forms.MessageBox]::Show($Dialog, "Some modules could not be installed or updated.`n`n$($Errors -join "`n`n")", 'PowerShell Modules', 'OK', 'Warning')
            }
        })
        $RequestInstall = {
            param([string[]]$Requested)
            $Targets = @(& $GetTargets $Requested)
            if (-not $Targets.Count) { return }
            $TargetLines = ($Targets | ForEach-Object { "    $($_.Name): $($_.From) -> $($_.To)" }) -join "`n"
            $GraphNote = if (@($Targets | Where-Object { $_.Name -like 'Microsoft.Graph.*' }).Count) { "`n`nMicrosoft Graph modules are installed together on the same version so they load correctly." } else { '' }
            $Question = "Install or update these modules from the PowerShell Gallery for the current user?`n`n$TargetLines`n`n" +
                "Install location: $UserModulePath$GraphNote`n`nRestart Calendar Manager afterwards to use the new versions."
            if ([Windows.Forms.MessageBox]::Show($Dialog, $Question, 'PowerShell Modules', 'YesNo', 'Question') -eq 'Yes') {
                & $StartTask ([object[]]$Targets)
            }
        }
        # ==============================
        # ^^^^^ Module Background Tasks ^^^^^
        # ==============================

        # ==============================
        # MARK: Module Layout and Buttons
        # ==============================
        # Each intro sentence gets its own label so the lines are spaced apart and easy to scan.
        $Intro = [Windows.Forms.TableLayoutPanel]::new()
        $Intro.AutoSize = $True
        $Intro.AutoSizeMode = 'GrowAndShrink'
        $Intro.ColumnCount = 1
        $Intro.Margin = [Windows.Forms.Padding]::new(0, 0, 0, [int](4 * $Scale))
        $IntroLines = @(
            'These are the modules Calendar Manager uses, checked for the PowerShell edition it is running in.'
            'Windows PowerShell 5.1 and PowerShell 7 keep separate module folders, so each edition needs its own installs.'
            'Install and Update download from the PowerShell Gallery for the current user only. No admin rights are needed.'
            "Install location: $UserModulePath"
            'Microsoft Graph modules are always installed together on the same version so they load correctly.'
            'Restart Calendar Manager after installing or updating to use the new versions.'
        )
        foreach ($IntroLine in $IntroLines) {
            $IntroLabel = New-FormLabel -Text $IntroLine
            $IntroLabel.Font = $IntroFont
            $IntroLabel.MaximumSize = [Drawing.Size]::new([int](900 * $Scale), 0)
            $IntroLabel.Margin = [Windows.Forms.Padding]::new(3, [int](3 * $Scale), 3, [int](3 * $Scale))
            $Intro.Controls.Add($IntroLabel, 0, $Intro.Controls.Count)
        }
        $VersionText = New-FormLabel -Text "PowerShell Version: $EditionName $($PSVersionTable.PSVersion)"
        $VersionText.Font = $VersionFont
        $VersionText.ForeColor = if ($HighContrast) { [Drawing.SystemColors]::WindowText } else { [Drawing.Color]::FromArgb(0, 32, 96) }
        $VersionText.Margin = [Windows.Forms.Padding]::new(3, [int](6 * $Scale), 3, 0)
        $StatusText = New-FormLabel -Text ''
        $StatusText.MaximumSize = [Drawing.Size]::new([int](900 * $Scale), 0)
        $StatusText.Margin = [Windows.Forms.Padding]::new(3, 0, 3, [int](4 * $Scale))

        $Footer = [Windows.Forms.FlowLayoutPanel]::new()
        $Footer.AutoSize = $True
        $Footer.Dock = 'Fill'
        $Footer.FlowDirection = 'RightToLeft'
        $Footer.Margin = [Windows.Forms.Padding]::new(0)
        $CloseButton = New-FormButton -Text 'Close'
        $CloseButton.DialogResult = 'Cancel'
        $InstallAll = New-FormButton -Text 'Install / update all'
        $Refresh = New-FormButton -Text 'Check again'
        $Footer.Controls.AddRange(@($CloseButton, $InstallAll, $Refresh))

        $Outer = [Windows.Forms.TableLayoutPanel]::new()
        $Outer.AutoSize = $True
        $Outer.AutoSizeMode = 'GrowAndShrink'
        $Outer.ColumnCount = 1
        $Outer.Padding = [Windows.Forms.Padding]::new([int](14 * $Scale))
        $Outer.Controls.Add($Intro, 0, 0)
        $Outer.Controls.Add($VersionText, 0, 1)
        $Outer.Controls.Add($Grid, 0, 2)
        $Outer.Controls.Add($StatusText, 0, 3)
        $Outer.Controls.Add($Footer, 0, 4)
        $Dialog.Controls.Add($Outer)
        $Dialog.CancelButton = $CloseButton

        foreach ($Controls in $RowControls.Values) {
            $Controls.Install.Add_Click({ param($Sender, $EventArgs) & $RequestInstall ([string[]]@([string]$Sender.Tag)) })
            $Controls.Update.Add_Click({ param($Sender, $EventArgs) & $RequestInstall ([string[]]@([string]$Sender.Tag)) })
        }
        $InstallAll.Add_Click({
            $Requested = @($ModuleCatalog | Where-Object { $Status = & $GetModuleStatus $_; $Status.CanInstall -or $Status.CanUpdate } | ForEach-Object { $_.Name })
            & $RequestInstall $Requested
        })
        $Refresh.Add_Click({ & $StartTask @() })
        $Dialog.Add_FormClosing({
            param($Sender, $EventArgs)
            if ($Task.Installing) {
                $EventArgs.Cancel = $True
                [void][Windows.Forms.MessageBox]::Show($Dialog, 'Wait for the module install to finish before closing this window.', 'PowerShell Modules', 'OK', 'Information')
            } elseif ($Task.Busy) {
                # Abandon a version check that is still waiting on the network.
                $TaskTimer.Stop()
                [void]$Task.Worker.BeginStop($Null, $Null)
                $Task.Worker = $Null
                $Task.Busy = $False
            }
        })
        $Dialog.Add_Shown({ & $StartTask @() })
        & $RenderRows
        # ==============================
        # ^^^^^ Module Layout and Buttons ^^^^^
        # ==============================
        [void]$Dialog.ShowDialog($Form)
        return @{ Installed = $Inventory.Installed; Changed = @($Inventory.Changed) }
    } finally {
        $TaskTimer.Dispose()
        if ($Task.Worker -and -not $Task.Busy) { $Task.Worker.Dispose() }
        $Dialog.Dispose()
        $HeaderFont.Dispose()
        $IntroFont.Dispose()
        $VersionFont.Dispose()
    }
}

function Add-StatusRow {
    param($Entry)
    $Values = [object[]]@($LogColumns | ForEach-Object { $Entry.$_ })
    $Row = $StatusGrid.Rows.Add($Values)
    if ($StatusGrid.Visible) { $StatusGrid.FirstDisplayedScrollingRowIndex = $Row }
    $StatusLabel.Text = $Entry.Message
}
# ==================================================
# ^^^^^ GUI Helpers ^^^^^
# ==================================================

# ==================================================
# MARK: Background Runspace
# ==================================================
function Start-CalendarWorker {
    param($Settings)

    $EntryPoint = switch ($Settings.Operation) {
        'Query' { 'Invoke-CalendarQuery' }
        'Import' { 'Invoke-HolidayCalendarImport' }
        'Remove' { 'Invoke-CalendarRemoval' }
        default { throw "Unknown operation: $($Settings.Operation)" }
    }
    $Script:Messages = [Collections.Concurrent.ConcurrentQueue[object]]::new()
    $Script:Worker = [PowerShell]::Create()
    try {
        foreach ($Name in @(
            'Initialize-LogFile', 'Export-LogEntries', 'Export-ExcelAuditLog', 'Write-Log', 'Write-CalendarResult', 'Request-ImportInput',
            'Initialize-RunExports', 'Complete-RunExports', 'Connect-CalendarGraph', 'Complete-CalendarRun', 'Resolve-UserTimeZone',
            'Get-CalendarEntryKey', 'Test-TextContains', 'Get-GraphDateValue', 'Get-CalendarEntries', 'ConvertTo-CalendarEntryRow',
            'Read-TargetUsers', 'Read-HolidayEvents', 'Ensure-YellowCategory', $EntryPoint
        )) {
            $Definition = (Get-Item -LiteralPath "Function:\$Name").Definition
            [void]$Script:Worker.AddScript("function $Name {`n$Definition`n}", $False).AddStatement()
        }
        [void]$Script:Worker.AddCommand($EntryPoint).AddParameter('Settings', $Settings).AddParameter('Messages', $Script:Messages)
        $Script:WorkerSettings = $Settings
        $Script:Invocation = $Script:Worker.BeginInvoke()
        $RunTimer.Start()
    } catch {
        $Script:Worker.Dispose()
        $Script:Worker = $Null
        throw
    }
}

function Receive-CalendarWorker {
    $RunTimer.Stop()
    $Title = if ($Script:WorkerSettings) { "$($Script:WorkerSettings.Operation) Calendar Entries" } else { 'Calendar Run' }
    try {
        $Item = $Null
        for ($Index = 0; $Index -lt 100 -and $Script:Messages.TryDequeue([ref]$Item); $Index++) {
            if ($Item.Kind -eq 'Log') {
                Add-StatusRow -Entry $Item.Entry
            } elseif ($Item.Kind -eq 'Notice') {
                $StatusLabel.Text = $Item.Message
            } else {
                try {
                    $DialogTitle = if ($Item.Title) { $Item.Title } else { $Title }
                    $Reply = switch ($Item.Kind) {
                        'Confirm' { [Windows.Forms.MessageBox]::Show($Form, $Item.Message, $DialogTitle, 'YesNo', 'Question', 'Button2') -eq 'Yes' }
                        'ConfirmDelete' { Show-DeleteConfirmation -Message $Item.Message -Title $DialogTitle }
                        'Credential' {
                            if ($GraphSession.ClientSecret) {
                                # The worker disposes the per-run copy after connecting.
                                [PSCredential]::new($Item.Message, $GraphSession.ClientSecret.Copy())
                            } else { Show-GraphCredential -ApplicationId $Item.Message }
                        }
                        default { throw "Unknown worker request: $($Item.Kind)" }
                    }
                    $Item.Reply.SetResult($Reply)
                } catch { $Item.Reply.SetException($_.Exception) }
            }
        }
        if (-not $Script:Invocation.IsCompleted -or -not $Script:Messages.IsEmpty) { return }
        $Output = $Script:Worker.EndInvoke($Script:Invocation)
        if ($Output.Count -ne 1 -or $Output[0].PSObject.BaseObject -isnot [hashtable]) {
            throw "The background run did not produce a summary. $($Script:Worker.Streams.Error -join '; ')"
        }
        $Summary = $Output[0].PSObject.BaseObject
        foreach ($WorkerError in $Script:Worker.Streams.Error) { Write-Error -ErrorRecord $WorkerError -ErrorAction Continue }
        $Script:Worker.Dispose()
        $Script:Worker = $Null

        # ========================================
        # MARK: Apply Run Results to Shared State
        # ========================================
        if ($Summary.Operation -eq 'Query' -and $Summary.Review) {
            $State.QueryUsers = @($Script:WorkerSettings.Users)
            $State.QueryEntries = @($Summary.Entries)
            if ($State.RemoveSource -eq 'Query') { $State.Selected.Clear() }
        } elseif ($Summary.Operation -eq 'Remove' -and $Summary.RemovedKeys.Count) {
            $Removed = [Collections.Generic.HashSet[string]]::new([string[]]@($Summary.RemovedKeys), [StringComparer]::Ordinal)
            $State.QueryEntries = @($State.QueryEntries | Where-Object { -not $Removed.Contains((Get-CalendarEntryKey -Entry $_)) })
            $State.FileEntries = @($State.FileEntries | Where-Object { -not $Removed.Contains((Get-CalendarEntryKey -Entry $_)) })
            foreach ($Key in $Removed) { [void]$State.Selected.Remove($Key) }
        }
        # ========================================
        # ^^^^^ Apply Run Results to Shared State ^^^^^
        # ========================================

        if ($Summary.Message -or $Summary.LogPath -or $Summary.ResultsPath) {
            Show-RunSummary -Title $Summary.Title -Message $Summary.Message -Level $Summary.Level -LogPath $Summary.LogPath -ResultsPath $Summary.ResultsPath
        }
    } catch {
        if ($Script:Worker -and $Script:Invocation.IsCompleted) { $Script:Worker.Dispose(); $Script:Worker = $Null }
        $StatusLabel.Text = $_.Exception.Message
        [void][Windows.Forms.MessageBox]::Show($Form, $_.Exception.Message, 'Background Run Error', 'OK', 'Error')
    } finally {
        if ($Script:Worker) { $RunTimer.Start() } else { & $SetRunning $False }
    }
}
# ==================================================
# ^^^^^ Background Runspace ^^^^^
# ==================================================

# ==================================================
# MARK: Display Main Form
# ==================================================
function Show-HolidayCalendarForm {
    # ========================================
    # MARK: Form and Resizable Layout
    # ========================================
    $ExcelModules = @(Get-Module -ListAvailable -Name ImportExcel)
    $ExcelImportModule = $ExcelModules | Where-Object { $_.ExportedCommands.ContainsKey('Import-Excel') } | Select-Object -First 1
    $ExcelExportModule = $ExcelModules | Where-Object { $_.ExportedCommands.ContainsKey('Export-Excel') } | Select-Object -First 1
    $ExcelBothModule = $ExcelModules | Where-Object { $_.ExportedCommands.ContainsKey('Import-Excel') -and $_.ExportedCommands.ContainsKey('Export-Excel') } | Select-Object -First 1
    $ModuleState = @{ Installed = (Get-InstalledModuleVersions -Names @($ModuleCatalog | ForEach-Object { $_.Name })) }
    $Script:Worker = $Null
    $Script:WorkerSettings = $Null
    $ExportSelection = @{ Folder = '' }
    $GraphSession = @{ ClientSecret = $Null }
    # Shared between tabs: Query results feed the Import and Remove tabs.
    $State = @{
        QueryUsers = @(); QueryEntries = @(); QueryUserPreview = @(); QueryUserError = ''
        FileEntries = @(); FileSkipped = 0; FileError = ''; RemoveSource = 'Query'
        Selected = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
    }
    $Form = [Windows.Forms.Form]::new()
    $RunTimer = [Windows.Forms.Timer]::new()
    $ActionToolTip = [Windows.Forms.ToolTip]::new()
    $ToolTipFont = [Drawing.Font]::new('Segoe UI', 10)
    $ToolTipHeadingFont = [Drawing.Font]::new('Segoe UI', 11, [Drawing.FontStyle]::Bold)
    $StandardFont = [Drawing.Font]::new('Segoe UI', 9)
    $GraphLabelFont = [Drawing.Font]::new($StandardFont, [Drawing.FontStyle]::Bold)
    $ProceedButtonFont = [Drawing.Font]::new($StandardFont, [Drawing.FontStyle]::Bold)
    $SectionTitleFont = [Drawing.Font]::new($StandardFont, [Drawing.FontStyle]::Bold)
    $TabFont = [Drawing.Font]::new('Segoe UI', 11)
    $SelectedTabFont = [Drawing.Font]::new($TabFont, [Drawing.FontStyle]::Bold)
    $ZoomButtonFont = [Drawing.Font]::new('Segoe UI', 8.5, [Drawing.FontStyle]::Bold)
    $StatusFont = [Drawing.Font]::new('Segoe UI', 8)
    $BannerFont = [Drawing.Font]::new('Segoe UI', 15, [Drawing.FontStyle]::Bold)
    $Zoom = @{ Percent = 100; HeaderFont = $SelectedTabFont; Applying = $False }
    $ZoomFonts = @{}
    try {
        $Form.Text = 'Outlook Calendar Manager'
        $Form.StartPosition = 'CenterScreen'
        $Form.FormBorderStyle = 'Sizable'
        $Form.Font = $StandardFont
        $HighContrast = [Windows.Forms.SystemInformation]::HighContrast
        $ToolTipState = @{ Text = ''; ShowingDisabled = $False }
        $MeasureToolTip = {
            param([string]$Text, [int]$MaxWidth)
            $Lines = @($Text -split '\r?\n')
            $HasHeading = $Lines.Count -gt 0 -and $Lines[0] -eq 'Required Before Continuing:'
            $Width = 0
            for ($Index = 0; $Index -lt $Lines.Count; $Index++) {
                $Font = if ($HasHeading -and $Index -eq 0) { $ToolTipHeadingFont } else { $ToolTipFont }
                $Width = [Math]::Max($Width, [Windows.Forms.TextRenderer]::MeasureText($Lines[$Index], $Font).Width)
            }
            $Width = [Math]::Max(1, [Math]::Min($Width, $MaxWidth))
            $Sizes = [Collections.Generic.List[Drawing.Size]]::new()
            $Height = 0
            for ($Index = 0; $Index -lt $Lines.Count; $Index++) {
                $Font = if ($HasHeading -and $Index -eq 0) { $ToolTipHeadingFont } else { $ToolTipFont }
                $Size = [Windows.Forms.TextRenderer]::MeasureText($Lines[$Index], $Font,
                    [Drawing.Size]::new($Width, [int]::MaxValue), [Windows.Forms.TextFormatFlags]'WordBreak, NoPrefix')
                $Sizes.Add($Size)
                $Height += $Size.Height
            }
            return @{ Width = $Width; Height = $Height; Lines = $Lines; Sizes = $Sizes; HasHeading = $HasHeading }
        }
        $ActionToolTip.OwnerDraw = $True
        $ActionToolTip.Add_Popup({
            param($Sender, $EventArgs)
            $Text = $Sender.GetToolTip($EventArgs.AssociatedControl)
            if (-not $Text) { $Text = $ToolTipState.Text }
            $MaxWidth = [Math]::Max(1, [Windows.Forms.Screen]::FromControl($EventArgs.AssociatedControl).WorkingArea.Width - 40)
            $Measurement = & $MeasureToolTip $Text $MaxWidth
            $EventArgs.ToolTipSize = [Drawing.Size]::new(($Measurement.Width + 20), ($Measurement.Height + 16))
        })
        $ActionToolTip.Add_Draw({
            param($Sender, $EventArgs)
            $BackColor = if ($HighContrast) { [Drawing.SystemColors]::Info } else { [Drawing.Color]::FromArgb(255, 235, 190) }
            $TextColor = if ($HighContrast) { [Drawing.SystemColors]::InfoText } else { [Drawing.Color]::FromArgb(75, 48, 10) }
            $Brush = [Drawing.SolidBrush]::new($BackColor)
            try { $EventArgs.Graphics.FillRectangle($Brush, $EventArgs.Bounds) } finally { $Brush.Dispose() }
            $EventArgs.DrawBorder()
            $Width = [Math]::Max(1, $EventArgs.Bounds.Width - 20)
            $Measurement = & $MeasureToolTip $EventArgs.ToolTipText $Width
            $Top = $EventArgs.Bounds.Top + 8
            for ($Index = 0; $Index -lt $Measurement.Lines.Count; $Index++) {
                $Font = if ($Measurement.HasHeading -and $Index -eq 0) { $ToolTipHeadingFont } else { $ToolTipFont }
                $Bounds = [Drawing.Rectangle]::new(($EventArgs.Bounds.Left + 10), $Top, $Width, $Measurement.Sizes[$Index].Height)
                [Windows.Forms.TextRenderer]::DrawText($EventArgs.Graphics, $Measurement.Lines[$Index], $Font,
                    $Bounds, $TextColor, [Windows.Forms.TextFormatFlags]'WordBreak, NoPrefix')
                $Top += $Measurement.Sizes[$Index].Height
            }
        })
        $Form.BackColor = if ($HighContrast) { [Drawing.SystemColors]::Window } else { [Drawing.Color]::FromArgb(243, 242, 239) }
        $Form.ForeColor = if ($HighContrast) { [Drawing.SystemColors]::WindowText } else { [Drawing.Color]::FromArgb(42, 42, 42) }
        $MinimumWidth = 760
        $Area = [Windows.Forms.Screen]::PrimaryScreen.WorkingArea
        $Form.Size = [Drawing.Size]::new([Math]::Min(980, $Area.Width), [Math]::Min(820, $Area.Height))

        $ScrollHost = [Windows.Forms.Panel]::new()
        $ScrollHost.Dock = 'Fill'
        $ScrollHost.AutoScroll = $True
        $Form.Controls.Add($ScrollHost)

        $Layout = [Windows.Forms.TableLayoutPanel]::new()
        $Layout.Dock = 'Fill'
        $Layout.ColumnCount = 1
        $Layout.RowCount = 9
        $DividerHeight = 16
        [void]$Layout.ColumnStyles.Add([Windows.Forms.ColumnStyle]::new('Percent', 100))
        foreach ($Style in @(
            [Windows.Forms.RowStyle]::new('Absolute', 66),
            [Windows.Forms.RowStyle]::new('AutoSize'),
            [Windows.Forms.RowStyle]::new('Absolute', 300),
            [Windows.Forms.RowStyle]::new('Absolute', $DividerHeight),
            [Windows.Forms.RowStyle]::new('AutoSize'),
            [Windows.Forms.RowStyle]::new('Absolute', 58),
            [Windows.Forms.RowStyle]::new('AutoSize'),
            [Windows.Forms.RowStyle]::new('Percent', 100),
            [Windows.Forms.RowStyle]::new('AutoSize')
        )) { [void]$Layout.RowStyles.Add($Style) }
        $ScrollHost.Controls.Add($Layout)

        $Banner = [Windows.Forms.Label]::new()
        $Banner.Text = 'Outlook Calendar Manager'
        $Banner.Dock = 'Fill'
        $Banner.Padding = [Windows.Forms.Padding]::new(22, 0, 0, 0)
        $Banner.TextAlign = 'MiddleLeft'
        $Banner.BackColor = if ($HighContrast) { [Drawing.SystemColors]::Window } else { [Drawing.Color]::FromArgb(43, 43, 43) }
        $Banner.ForeColor = if ($HighContrast) { [Drawing.SystemColors]::WindowText } else { [Drawing.Color]::White }
        $Banner.Font = $BannerFont
        $Banner.Margin = [Windows.Forms.Padding]::Empty
        $BannerPanel = [Windows.Forms.Panel]::new()
        $BannerPanel.Dock = 'Fill'
        $BannerPanel.Margin = [Windows.Forms.Padding]::new(0, 0, 0, 3)
        $BannerPanel.BackColor = $Banner.BackColor
        # The modules button sits above the zoom row on the right side of the banner.
        $BannerTools = [Windows.Forms.FlowLayoutPanel]::new()
        $BannerTools.Dock = 'Right'
        $BannerTools.AutoSize = $True
        $BannerTools.FlowDirection = 'TopDown'
        $BannerTools.WrapContents = $False
        $BannerTools.Padding = [Windows.Forms.Padding]::new(0, 5, 12, 0)
        $ModulesButton = New-FormButton -Text 'PowerShell modules'
        $ModulesButton.AutoSize = $False
        $ModulesButton.MinimumSize = [Drawing.Size]::new(0, 24)
        $ModulesButton.Size = [Drawing.Size]::new(100, 24)
        $ModulesButton.Font = $ZoomButtonFont
        $ModulesButton.FlatStyle = 'Flat'
        $ModulesButton.UseVisualStyleBackColor = $False
        $ModulesButton.Anchor = 'Left, Right'
        $ModulesButton.Margin = [Windows.Forms.Padding]::new(3, 0, 3, 2)
        $ActionToolTip.SetToolTip($ModulesButton, 'Check, install, or update the PowerShell modules this tool uses.')
        $UpdateModulesButton = {
            $MissingRequired = @($ModuleCatalog | Where-Object { $_.Required -and -not $ModuleState.Installed[$_.Name] })
            $ModulesButton.Text = if ($MissingRequired.Count) { 'PowerShell modules: action needed' } else { 'PowerShell modules' }
            $ModulesButton.AccessibleDescription = if ($MissingRequired.Count) { "Missing required modules: $(($MissingRequired | ForEach-Object { $_.Name }) -join ', ')." } else { '' }
            if ($HighContrast) {
                $ModulesButton.BackColor = [Drawing.SystemColors]::Control
                $ModulesButton.ForeColor = [Drawing.SystemColors]::ControlText
                $ModulesButton.FlatAppearance.BorderColor = [Drawing.SystemColors]::WindowText
            } elseif ($MissingRequired.Count) {
                $ModulesButton.BackColor = [Drawing.Color]::FromArgb(255, 214, 153)
                $ModulesButton.ForeColor = [Drawing.Color]::FromArgb(92, 51, 0)
                $ModulesButton.FlatAppearance.BorderColor = [Drawing.Color]::FromArgb(196, 120, 20)
            } else {
                $ModulesButton.BackColor = [Drawing.Color]::FromArgb(249, 246, 241)
                $ModulesButton.ForeColor = $Form.ForeColor
                $ModulesButton.FlatAppearance.BorderColor = [Drawing.Color]::FromArgb(166, 164, 159)
            }
            $ModulesButton.FlatAppearance.MouseOverBackColor = $ModulesButton.BackColor
            $ModulesButton.FlatAppearance.MouseDownBackColor = $ModulesButton.BackColor
        }
        & $UpdateModulesButton
        $ModulesButton.Add_Click({
            $ModuleResult = Show-ModuleManager
            if ($ModuleResult) { $ModuleState.Installed = $ModuleResult.Installed }
            & $UpdateModulesButton
        })
        $ZoomBar = [Windows.Forms.FlowLayoutPanel]::new()
        $ZoomBar.AutoSize = $True
        $ZoomBar.WrapContents = $False
        $ZoomBar.Margin = [Windows.Forms.Padding]::Empty
        $ZoomCaption = New-FormLabel -Text 'Zoom:'
        $ZoomCaption.ForeColor = $Banner.ForeColor
        $ZoomCaption.Font = $ZoomButtonFont
        $ZoomBar.Controls.Add($ZoomCaption)
        $ZoomButtons = @{}
        foreach ($Percent in @(100, 125, 150)) {
            $Button = New-FormButton -Text "$Percent%"
            $Button.Tag = $Percent
            $Button.AutoSize = $False
            $Button.MinimumSize = [Drawing.Size]::new(56, 24)
            $Button.Size = $Button.MinimumSize
            $Button.Margin = [Windows.Forms.Padding]::new(3, 1, 3, 1)
            $Button.Font = $ZoomButtonFont
            $Button.FlatStyle = 'Flat'
            $Button.UseVisualStyleBackColor = $False
            $Button.AccessibleName = if ($Percent -eq 100) { '100% - Reset zoom' } else { "$Percent% zoom" }
            $ZoomButtons[$Percent] = $Button
            $ZoomBar.Controls.Add($Button)
        }
        $UpdateZoomButtons = {
            foreach ($Button in $ZoomButtons.Values) {
                $Selected = $Button.Tag -eq $Zoom.Percent
                $Button.AccessibleDescription = if ($Selected) { 'Current zoom level.' } else { '' }
                if ($HighContrast) {
                    $Button.BackColor = if ($Selected) { [Drawing.SystemColors]::Highlight } else { [Drawing.SystemColors]::Control }
                    $Button.ForeColor = if ($Selected) { [Drawing.SystemColors]::HighlightText } else { [Drawing.SystemColors]::ControlText }
                    $Button.FlatAppearance.BorderColor = [Drawing.SystemColors]::WindowText
                } else {
                    $Button.BackColor = if ($Selected) { [Drawing.Color]::FromArgb(232, 197, 220) } else { [Drawing.Color]::FromArgb(249, 246, 241) }
                    $Button.ForeColor = if ($Selected) { [Drawing.Color]::FromArgb(75, 35, 64) } else { $Form.ForeColor }
                    $Button.FlatAppearance.BorderColor = if ($Selected) { [Drawing.Color]::FromArgb(100, 53, 86) } else { [Drawing.Color]::FromArgb(166, 164, 159) }
                }
                $Button.FlatAppearance.MouseOverBackColor = $Button.BackColor
                $Button.FlatAppearance.MouseDownBackColor = $Button.BackColor
            }
        }
        & $UpdateZoomButtons
        $BannerTools.Controls.Add($ModulesButton)
        $BannerTools.Controls.Add($ZoomBar)
        $BannerPanel.Controls.Add($Banner)
        $BannerPanel.Controls.Add($BannerTools)
        $Layout.Controls.Add($BannerPanel, 0, 0)

        $InputsPanel = New-FormTable
        $InputsPanel.Dock = 'Fill'
        $InputsPanel.Margin = [Windows.Forms.Padding]::new(10, 4, 10, 0)
        $Layout.Controls.Add($InputsPanel, 0, 1)

        $Tabs = [Windows.Forms.TabControl]::new()
        $Tabs.Dock = 'Fill'
        $Tabs.Margin = [Windows.Forms.Padding]::new(10, 6, 10, 2)
        $Tabs.Font = $TabFont
        $Tabs.SizeMode = 'Fixed'
        $Tabs.DrawMode = 'OwnerDrawFixed'
        $Tabs.ItemSize = [Drawing.Size]::new(0, [Math]::Max(46, $SelectedTabFont.Height + 20))
        $ResizeTabHeaders = {
            param($Sender)
            if (-not $Sender.IsHandleCreated -or $Sender.TabCount -eq 0) { return }
            # Leave room for the native tab strip's inset at both edges.
            $Inset = [Math]::Max(2, $Sender.GetTabRect(0).Left)
            $Width = [Math]::Max(1, [int][Math]::Floor(($Sender.ClientSize.Width - 2 * $Inset) / $Sender.TabCount))
            if ($Sender.ItemSize.Width -ne $Width) {
                $Sender.ItemSize = [Drawing.Size]::new($Width, $Sender.ItemSize.Height)
            }
        }
        $Tabs.Add_DrawItem({
            param($Sender, $EventArgs)
            $Selected = $EventArgs.Index -eq $Sender.SelectedIndex
            $Bounds = $Sender.GetTabRect($EventArgs.Index)
            $Bounds.Inflate(-2, -2)
            if ($HighContrast) {
                $BackColor = if ($Selected) { [Drawing.SystemColors]::Highlight } else { [Drawing.SystemColors]::Control }
                $TextColor = if ($Selected) { [Drawing.SystemColors]::HighlightText }
                    elseif ($Sender.Enabled) { [Drawing.SystemColors]::ControlText } else { [Drawing.SystemColors]::GrayText }
            } else {
                $BackColor = if ($Selected) { [Drawing.Color]::FromArgb(100, 53, 86) } else { [Drawing.Color]::FromArgb(225, 222, 217) }
                $TextColor = if ($Selected) { [Drawing.Color]::White }
                    elseif ($Sender.Enabled) { $Form.ForeColor } else { [Drawing.Color]::FromArgb(105, 101, 96) }
            }
            $Brush = [Drawing.SolidBrush]::new($BackColor)
            try { $EventArgs.Graphics.FillRectangle($Brush, $Bounds) } finally { $Brush.Dispose() }
            $HeaderFont = if ($Selected) { $Zoom.HeaderFont } else { $Sender.Font }
            [Windows.Forms.TextRenderer]::DrawText($EventArgs.Graphics, $Sender.TabPages[$EventArgs.Index].Text, $HeaderFont,
                $Bounds, $TextColor, [Windows.Forms.TextFormatFlags]'HorizontalCenter, VerticalCenter, SingleLine, EndEllipsis')
            if ($Selected -and ($EventArgs.State -band [Windows.Forms.DrawItemState]::Focus) -and
                -not ($EventArgs.State -band [Windows.Forms.DrawItemState]::NoFocusRect)) {
                $Bounds.Inflate(-3, -3)
                [Windows.Forms.ControlPaint]::DrawFocusRectangle($EventArgs.Graphics, $Bounds, $TextColor, $BackColor)
            }
        })
        $Layout.Controls.Add($Tabs, 0, 2)

        $Divider = New-FormButton -Text '- - -'
        $Divider.AutoSize = $False
        $Divider.MinimumSize = [Drawing.Size]::Empty
        $Divider.Dock = 'Fill'
        $Divider.Margin = [Windows.Forms.Padding]::new(10, 0, 10, 1)
        $Divider.Font = $StatusFont
        $Divider.Cursor = [Windows.Forms.Cursors]::SizeNS
        $Divider.AccessibleName = 'Resize tab workspace and log'
        $Divider.AccessibleDescription = 'Drag up or down, or use the Up and Down arrow keys.'
        if (-not $HighContrast) {
            $Divider.FlatStyle = 'Flat'
            $Divider.FlatAppearance.BorderSize = 0
            $Divider.BackColor = [Drawing.Color]::FromArgb(225, 222, 217)
        }
        $Layout.Controls.Add($Divider, 0, 3)

        $ExportPanel = New-FormTable
        $ExportPanel.Dock = 'Fill'
        $ExportPanel.Margin = [Windows.Forms.Padding]::new(10, 0, 10, 0)
        $Layout.Controls.Add($ExportPanel, 0, 4)

        $GuideUrl = 'https://github.com/knail?tab=repositories'
        $ShowTabGuide = {
            param($Guide)
            $Dialog = [Windows.Forms.Form]::new()
            try {
                $Dialog.Text = "$($Guide.Title) - Details"
                $Dialog.StartPosition = 'CenterParent'
                $Dialog.FormBorderStyle = 'Sizable'
                $Dialog.ShowInTaskbar = $False
                $Dialog.MinimizeBox = $False
                $Dialog.MinimumSize = [Drawing.Size]::new(480, 320)
                $Dialog.Size = [Drawing.Size]::new(760, 560)
                $HelpBox = [Windows.Forms.RichTextBox]::new()
                $HelpBox.Dock = 'Fill'
                $HelpBox.ReadOnly = $True
                $HelpBox.DetectUrls = $True
                $HelpBox.ScrollBars = 'Vertical'
                $HelpBox.Font = $TabFont
                $HelpBox.ZoomFactor = $Zoom.Percent / 100
                $HelpBox.BackColor = if ($HighContrast) { [Drawing.SystemColors]::Window } else { [Drawing.Color]::FromArgb(249, 246, 241) }
                $HelpBox.ForeColor = $Form.ForeColor
                $HeadingColor = if ($HighContrast) { $Form.ForeColor } else { [Drawing.Color]::FromArgb(100, 53, 86) }
                $HelpBox.AccessibleName = "$($Guide.Title) administrator guide"
                $HelpBox.Add_LinkClicked({
                    param($Sender, $EventArgs)
                    if ($EventArgs.LinkText -eq $GuideUrl) {
                        try { Start-Process -FilePath $GuideUrl -ErrorAction Stop } catch {
                            [void][Windows.Forms.MessageBox]::Show($Dialog, "Could not open the project link. $($_.Exception.Message)", 'Project Link', 'OK', 'Error')
                        }
                    }
                })
                $HelpBox.AppendText("`n")
                $HelpBox.SelectionFont = $BannerFont
                $HelpBox.SelectionColor = $HeadingColor
                $HelpBox.AppendText("$($Guide.Title) guide`n")
                $HelpBox.SelectionFont = $TabFont
                $HelpBox.SelectionColor = $HelpBox.ForeColor
                $HelpBox.AppendText("Version: $ScriptVersion`nProject repositories: $GuideUrl`n")
                foreach ($Heading in $Guide.Sections.Keys) {
                    $HelpBox.SelectionFont = $TabFont
                    $HelpBox.AppendText("`n")
                    $HelpBox.SelectionFont = $SelectedTabFont
                    $HelpBox.SelectionColor = $HeadingColor
                    $HelpBox.AppendText("$Heading`n")
                    $HelpBox.SelectionFont = $TabFont
                    $HelpBox.SelectionColor = $HelpBox.ForeColor
                    $HelpBox.AppendText("$($Guide.Sections[$Heading])`n")
                }
                $HelpBox.SelectAll()
                $HelpBox.SelectionIndent = 18
                $HelpBox.SelectionRightIndent = 18
                $HelpBox.Select(0, 0)
                $HelpBox.ScrollToCaret()
                $Dialog.Controls.Add($HelpBox)
                [void]$Dialog.ShowDialog($Form)
            } finally { $Dialog.Dispose() }
        }
        $NewTabPage = {
            param([string]$Text, [Collections.Specialized.OrderedDictionary]$HelpSections)
            $Page = [Windows.Forms.TabPage]::new()
            $Page.Text = $Text
            $Page.Font = $StandardFont
            $Page.UseVisualStyleBackColor = $False
            $Page.BackColor = $Form.BackColor
            $Page.Padding = [Windows.Forms.Padding]::new(8, 6, 8, 2)
            $Table = New-FormTable
            $Table.Font = $StandardFont
            $Page.Controls.Add($Table)
            $Page.Tag = $Table
            $GuideLink = [Windows.Forms.LinkLabel]::new()
            $GuideLink.Name = 'TabDetailsLink'
            $GuideLink.Text = 'View details and instructions...'
            $GuideLink.AutoSize = $True
            $GuideLink.Dock = 'Top'
            $GuideLink.Padding = [Windows.Forms.Padding]::new(0, 4, 0, 4)
            $GuideLink.Tag = @{ Title = $Text; Sections = $HelpSections }
            if (-not $HighContrast) { $GuideLink.LinkColor = [Drawing.Color]::DarkGreen }
            $GuideLink.Add_LinkClicked({
                param($Sender, $EventArgs)
                & $ShowTabGuide $Sender.Tag
            })
            $Page.Controls.Add($GuideLink)
            $Tabs.TabPages.Add($Page)
            return $Page
        }
        $NewLink = {
            param([string]$Text)
            $Link = [Windows.Forms.LinkLabel]::new()
            $Link.Text = $Text
            $Link.AutoSize = $True
            $Link.Anchor = 'Left'
            if (-not $HighContrast) { $Link.LinkColor = [Drawing.Color]::DarkGreen }
            return $Link
        }
        $NewFlow = {
            param([object[]]$Items)
            $Flow = [Windows.Forms.FlowLayoutPanel]::new()
            $Flow.AutoSize = $True
            $Flow.AutoSizeMode = 'GrowAndShrink'
            $Flow.WrapContents = $False
            $Flow.Margin = [Windows.Forms.Padding]::new(0)
            foreach ($Item in $Items) { $Flow.Controls.Add($Item) }
            return $Flow
        }
        $NewHint = {
            param([string]$Text)
            $Hint = New-FormLabel -Text $Text
            if (-not $HighContrast) { $Hint.ForeColor = [Drawing.Color]::FromArgb(82, 82, 82) }
            return $Hint
        }
        $FillTimeZones = {
            param($Combo)
            $Combo.DropDownStyle = 'DropDownList'
            $Combo.DisplayMember = 'DisplayName'
            $Combo.DropDownWidth = 415
            foreach ($TimeZone in [TimeZoneInfo]::GetSystemTimeZones()) { [void]$Combo.Items.Add($TimeZone) }
            for ($Index = 0; $Index -lt $Combo.Items.Count; $Index++) {
                if ($Combo.Items[$Index].Id -eq [TimeZoneInfo]::Local.Id) { $Combo.SelectedIndex = $Index; break }
            }
        }
        $SetFixedValueColumn = {
            param($Table, [int]$Width)
            $Table.ColumnStyles[1].SizeType = 'Absolute'
            $Table.ColumnStyles[1].Width = $Width
            $Table.ColumnStyles[2].SizeType = 'Percent'
            $Table.ColumnStyles[2].Width = 100
        }
        $BrowseFile = {
            param([string]$Title, [string]$Filter)
            $Dialog = [Windows.Forms.OpenFileDialog]::new()
            try {
                $Dialog.Filter = $Filter
                $Dialog.Title = $Title
                $Dialog.RestoreDirectory = $True
                if ($Dialog.ShowDialog($Form) -eq 'OK') { return $Dialog.FileName }
            } finally { $Dialog.Dispose() }
        }
        $ImportExcelForRead = {
            param([string]$Path)
            if ([IO.Path]::GetExtension($Path) -eq '.xlsx') {
                if (-not $ExcelImportModule) { throw 'Excel input requires ImportExcel. Select a CSV instead.' }
                Import-Module -Name $ExcelImportModule.Path -ErrorAction Stop
            }
        }
        $InputFilter = if ($ExcelImportModule) { 'CSV or Excel (*.csv;*.xlsx)|*.csv;*.xlsx|CSV (*.csv)|*.csv|Excel (*.xlsx)|*.xlsx' } else { 'CSV (*.csv)|*.csv' }
        $InputFormats = if ($ExcelImportModule) { 'CSV or XLSX' } else { 'CSV (XLSX requires ImportExcel)' }
        # ========================================
        # ^^^^^ Form and Resizable Layout ^^^^^
        # ========================================

        # ========================================
        # MARK: Microsoft Graph Settings
        # ========================================
        $GraphClientLabel = New-FormLabel -Text 'Client:'
        $GraphTenantLabel = New-FormLabel -Text 'Tenant:'
        $GraphClientValue = New-FormLabel -Text $(if ($Script:ClientId) { $Script:ClientId } else { 'Not configured' })
        $GraphTenantValue = New-FormLabel -Text $(if ($Script:TenantId) { $Script:TenantId } else { 'Not configured' })
        foreach ($GraphLabel in @($GraphClientLabel, $GraphTenantLabel)) {
            $GraphLabel.Font = $GraphLabelFont
            $GraphLabel.Margin = [Windows.Forms.Padding]::new(3, 3, 8, 3)
        }
        $GraphClientValue.Margin = [Windows.Forms.Padding]::new(3, 3, 26, 3)
        $GraphTenantValue.Margin = [Windows.Forms.Padding]::new(3, 3, 26, 3)
        $ChangeSettingsLink = & $NewLink 'Change Microsoft Graph settings...'
        $ChangeSettingsLink.Margin = [Windows.Forms.Padding]::new(3, 3, 3, 3)
        $ChangeSettingsLink.Add_LinkClicked({ Show-GraphSettings; & $RefreshState })
        $GraphSummary = & $NewFlow @($GraphClientLabel, $GraphClientValue, $GraphTenantLabel, $GraphTenantValue, $ChangeSettingsLink)
        $GraphSummary.Margin = [Windows.Forms.Padding]::new(0, 6, 0, 4)
        $GraphTable = New-FormTable
        Add-FormRow -Table $GraphTable -Label '' -Field $GraphSummary
        Add-FormSection -Table $InputsPanel -Title 'Microsoft Graph' -Child $GraphTable -TitleFont $SectionTitleFont
        # ========================================
        # ^^^^^ Microsoft Graph Settings ^^^^^
        # ========================================

        # ========================================
        # MARK: Query Calendars Tab
        # ========================================
        # ==============================
        # MARK: Query Users
        # ==============================
        $QueryTab = & $NewTabPage 'Query Calendars' ([ordered]@{
            'What this tab does' = 'Reads calendar entries from the selected users'' default Outlook calendars. It does not add, edit, or remove anything. Use it to verify an import, investigate matching entries, or build a list for a separate removal run.'
            'How to run a query' = 'Type or paste email addresses separated by commas, semicolons, or new lines, or load a users file. Open the user preview to check the combined list. Set the date range and entry type, then narrow the search by subject, category, or region if needed. Choose a Logs / Results folder and click Run Query.'
            'What happens next' = 'The log shows which mailboxes were processed. Open View query results to inspect dates, subjects, and calendar entry IDs, or open the Results export. The Import tab can reuse the queried users; the Remove tab can reuse the matches, but you still choose and approve what to delete.'
        })
        $QueryUserTable = New-FormTable
        $QueryUpnTextBox = [Windows.Forms.TextBox]::new()
        $QueryUpnTextBox.Multiline = $True
        $QueryUpnTextBox.AcceptsReturn = $True
        $QueryUpnTextBox.ScrollBars = 'Vertical'
        $QueryUpnTextBox.MinimumSize = [Drawing.Size]::new(0, 60)
        $QueryFileTextBox = [Windows.Forms.TextBox]::new()
        $QueryFileTextBox.ReadOnly = $True
        $QueryFileBrowse = New-FormButton -Text 'Browse...'
        $QueryUsersLink = & $NewLink 'View users (none entered)'
        $QueryUsersLink.Enabled = $False
        $QueryClearLink = & $NewLink 'Clear users file'
        $QueryClearLink.Enabled = $False
        $QueryClearLink.Margin = [Windows.Forms.Padding]::new(18, 3, 3, 3)
        Add-FormRow -Table $QueryUserTable -Label 'UPN / email:' -Field $QueryUpnTextBox
        Add-FormRow -Table $QueryUserTable -Label 'Users file:' -Field $QueryFileTextBox -Button $QueryFileBrowse
        Add-FormRow -Table $QueryUserTable -Label '' -Field (& $NewFlow @($QueryUsersLink, $QueryClearLink))
        Add-FormRow -Table $QueryUserTable -Label '' -Field (& $NewHint "Use commas, semicolons, or new lines. Users file: $InputFormats with a UPN or UserPrincipalName column.")
        Add-FormSection -Table $QueryTab.Tag -Title '1. Choose users to query' -Child $QueryUserTable -TitleFont $SectionTitleFont

        # Combines typed addresses and the users file into one unique list.
        $GetQueryUsers = {
            $Users = [Collections.Generic.List[string]]::new()
            $Seen = [Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
            if ($QueryUpnTextBox.Text.Trim()) {
                foreach ($User in (ConvertTo-UpnList -Text $QueryUpnTextBox.Text)) { if ($Seen.Add($User)) { $Users.Add($User) } }
            }
            if ($QueryFileTextBox.Text) {
                & $ImportExcelForRead $QueryFileTextBox.Text
                foreach ($User in @(Read-TargetUsers -Path $QueryFileTextBox.Text -PreviewOnly)) { if ($Seen.Add($User)) { $Users.Add($User) } }
            }
            return $Users.ToArray()
        }
        $UpdateQueryUsers = {
            $State.QueryUserPreview = @()
            $State.QueryUserError = ''
            $QueryClearLink.Enabled = [bool]$QueryFileTextBox.Text
            if (-not $QueryUpnTextBox.Text.Trim() -and -not $QueryFileTextBox.Text) {
                $QueryUsersLink.Text = 'View users (none entered)'
                $QueryUsersLink.Enabled = $False
                return
            }
            $QueryUsersLink.Enabled = $True
            try {
                $State.QueryUserPreview = @(& $GetQueryUsers)
                $QueryUsersLink.Text = "View users ($($State.QueryUserPreview.Count) unique)"
            } catch {
                $State.QueryUserError = $_.Exception.Message
                $QueryUsersLink.Text = 'Users need attention - view details'
            }
        }
        $QueryUpnTextBox.Add_Leave($UpdateQueryUsers)
        $QueryFileTextBox.Add_TextChanged($UpdateQueryUsers)
        $QueryFileBrowse.Add_Click({
            $File = & $BrowseFile 'Select Users File to Query' $InputFilter
            if ($File) { $QueryFileTextBox.Text = $File }
        })
        $QueryClearLink.Add_LinkClicked({ $QueryFileTextBox.Text = '' })
        $QueryUsersLink.Add_LinkClicked({
            & $UpdateQueryUsers
            if ($State.QueryUserError) {
                [void][Windows.Forms.MessageBox]::Show($Form, $State.QueryUserError, 'Query Users Preview', 'OK', 'Warning')
                return
            }
            $Rows = @($State.QueryUserPreview | ForEach-Object { [PSCustomObject]@{ 'User Principal Name' = $_ } })
            Show-SourcePreview -Title "Users to Query ($($Rows.Count))" -Columns 'User Principal Name' -Rows $Rows
        })
        # ==============================
        # ^^^^^ Query Users ^^^^^
        # ==============================

        # ==============================
        # MARK: Query Filters
        # ==============================
        $QueryFilterTable = New-FormTable
        & $SetFixedValueColumn $QueryFilterTable 245
        $Year = (Get-Date).Year
        $QueryFromPicker = [Windows.Forms.DateTimePicker]::new()
        $QueryToPicker = [Windows.Forms.DateTimePicker]::new()
        foreach ($Picker in @($QueryFromPicker, $QueryToPicker)) {
            $Picker.Format = 'Custom'
            $Picker.CustomFormat = 'yyyy-MM-dd'
            $Picker.Width = 108
        }
        $QueryFromPicker.Value = [datetime]::new($Year, 1, 1)
        $QueryToPicker.Value = [datetime]::new($Year, 12, 31)
        $DateToLabel = New-FormLabel -Text 'to'
        $DateToLabel.Margin = [Windows.Forms.Padding]::new(6, 6, 6, 3)
        $QueryAllRadio = New-FormRadio -Text 'All events'
        $QueryAllDayRadio = New-FormRadio -Text 'All-day only'
        $QueryTimedRadio = New-FormRadio -Text 'Timed only'
        $QueryAllDayRadio.Checked = $True
        foreach ($Radio in @($QueryAllRadio, $QueryAllDayRadio)) { $Radio.Margin = [Windows.Forms.Padding]::new(3, 3, 18, 3) }
        $QuerySubjectTextBox = [Windows.Forms.TextBox]::new()
        $QueryCategoryTextBox = [Windows.Forms.TextBox]::new()
        $QueryRegionTextBox = [Windows.Forms.TextBox]::new()
        $QueryTzComboBox = [Windows.Forms.ComboBox]::new()
        & $FillTimeZones $QueryTzComboBox
        $QueryResultsLink = & $NewLink 'View query results (no query run yet)'
        $QueryResultsLink.Enabled = $False
        $QueryResultsLink.Font = $GraphLabelFont
        Add-FormRow -Table $QueryFilterTable -Label 'Date range:' -Field (& $NewFlow @($QueryFromPicker, $DateToLabel, $QueryToPicker))
        Add-FormRow -Table $QueryFilterTable -Label 'Entry type:' -Field (& $NewFlow @($QueryAllRadio, $QueryAllDayRadio, $QueryTimedRadio))
        Add-FormRow -Table $QueryFilterTable -Label 'Subject contains:' -Field $QuerySubjectTextBox -HelpText 'Optional. Partial, case-insensitive match.'
        Add-FormRow -Table $QueryFilterTable -Label 'Category contains:' -Field $QueryCategoryTextBox -HelpText 'Optional. For example, the imported region name.'
        Add-FormRow -Table $QueryFilterTable -Label 'Region contains:' -Field $QueryRegionTextBox -HelpText 'Optional. Matches the entry location.'
        Add-FormRow -Table $QueryFilterTable -Label 'Fallback time zone:' -Field $QueryTzComboBox -HelpText 'Used when the mailbox time zone is unavailable.'
        Add-FormRow -Table $QueryFilterTable -Label '' -Field $QueryResultsLink
        $QueryResultsLink.Margin = [Windows.Forms.Padding]::new(3, 8, 3, 3)
        Add-FormSection -Table $QueryTab.Tag -Title '2. Filter calendar entries' -Child $QueryFilterTable -TitleFont $SectionTitleFont
        $QueryResultsLink.Add_LinkClicked({
            $Users = @($State.QueryEntries | ForEach-Object { $_.'Target Username' } | Sort-Object -Unique).Count
            Show-SourcePreview -Title "Query Results ($(@($State.QueryEntries).Count) entries, $Users user(s))" -Columns $EntryColumns -Rows $State.QueryEntries -Size ([Drawing.Size]::new(1040, 520))
        })
        # ==============================
        # ^^^^^ Query Filters ^^^^^
        # ==============================
        # ========================================
        # ^^^^^ Query Calendars Tab ^^^^^
        # ========================================

        # ========================================
        # MARK: Import Calendar Entries Tab
        # ========================================
        # ==============================
        # MARK: Source Files
        # ==============================
        $ImportTab = & $NewTabPage 'Import Calendar Entries' ([ordered]@{
            'What this tab does' = 'Creates all-day Outlook events from a holiday (.HOL) file. The tool creates the chosen Outlook category in a mailbox if it is missing. By default, matching all-day events with the same subject and date are skipped.'
            'How to prepare the import' = 'Choose a user file or reuse users from the Query tab. Open View users and View holidays to verify the recipients and dates. Select the region, category, availability, and fallback time zone, then choose a Logs / Results folder. Keep duplicate checking on unless you intend to allow repeats.'
            'What happens after approval' = 'Click Validate & Continue and review the user and event counts and settings. Click Yes to approve; No makes no calendar changes. The log shows progress and failures, and the Results export lists which events were created or skipped. Query the same users and dates to verify the additions.'
        })
        $SourceTable = New-FormTable
        $ImportFileRadio = New-FormRadio -Text 'Users file'
        $ImportQueryRadio = New-FormRadio -Text 'Query tab users (none queried)'
        $ImportFileRadio.Margin = [Windows.Forms.Padding]::new(3, 3, 18, 3)
        $ImportFileRadio.Checked = $True
        $ImportQueryRadio.Enabled = $False
        $ExcelTextBox = [Windows.Forms.TextBox]::new()
        $ExcelTextBox.ReadOnly = $True
        $ExcelBrowse = New-FormButton -Text 'Browse...'
        $HolTextBox = [Windows.Forms.TextBox]::new()
        $HolTextBox.ReadOnly = $True
        $HolBrowse = New-FormButton -Text 'Browse...'
        $Preview = @{ Users = @(); Holidays = @(); UserError = ''; HolidayError = ''; LoadingRegions = $False; SuggestedCategory = ''; CustomCategory = $False }
        $UsersLink = & $NewLink 'View users (no file selected)'
        $HolidaysLink = & $NewLink 'View holidays (no file selected)'
        $UsersLink.Enabled = $False
        $HolidaysLink.Enabled = $False
        Add-FormRow -Table $SourceTable -Label 'Users from:' -Field (& $NewFlow @($ImportFileRadio, $ImportQueryRadio))
        Add-FormRow -Table $SourceTable -Label 'Target users:' -Field $ExcelTextBox -Button $ExcelBrowse
        Add-FormRow -Table $SourceTable -Label '' -Field $UsersLink
        Add-FormRow -Table $SourceTable -Label 'Holiday file:' -Field $HolTextBox -Button $HolBrowse
        Add-FormRow -Table $SourceTable -Label '' -Field $HolidaysLink
        Add-FormRow -Table $SourceTable -Label '' -Field (& $NewHint "Users file: $InputFormats with a UPN or UserPrincipalName column. Query tab users come from the last query run.")
        Add-FormSection -Table $ImportTab.Tag -Title '1. Select users and holiday file' -Child $SourceTable -TitleFont $SectionTitleFont

        $UpdateImportUsers = {
            $Preview.Users = @()
            $Preview.UserError = ''
            $UseQuery = $ImportQueryRadio.Checked
            $ExcelTextBox.Enabled = -not $UseQuery
            $ExcelBrowse.Enabled = -not $UseQuery
            if ($UseQuery) {
                $Preview.Users = @($State.QueryUsers)
                $UsersLink.Enabled = [bool]$Preview.Users.Count
                $UsersLink.Text = "View users ($($Preview.Users.Count) from the Query tab)"
                return
            }
            $UsersLink.Enabled = [bool]$ExcelTextBox.Text
            if (-not $UsersLink.Enabled) {
                $UsersLink.Text = 'View users (no file selected)'
                return
            }
            try {
                & $ImportExcelForRead $ExcelTextBox.Text
                $Preview.Users = @(Read-TargetUsers -Path $ExcelTextBox.Text -PreviewOnly)
                $UsersLink.Text = "View users ($($Preview.Users.Count) unique)"
            } catch {
                $Preview.UserError = $_.Exception.Message
                $UsersLink.Text = 'User preview unavailable - view details'
            }
        }
        $ExcelTextBox.Add_TextChanged($UpdateImportUsers)
        $ImportFileRadio.Add_CheckedChanged({ & $UpdateImportUsers; & $RefreshState })
        $UsersLink.Add_LinkClicked({
            if ($Preview.UserError) {
                [void][Windows.Forms.MessageBox]::Show($Form, $Preview.UserError, 'Target Users Preview', 'OK', 'Warning')
                return
            }
            $Rows = @($Preview.Users | ForEach-Object { [PSCustomObject]@{ 'User Principal Name' = $_ } })
            Show-SourcePreview -Title "Target Users Preview ($($Rows.Count))" -Columns 'User Principal Name' -Rows $Rows
        })
        $ExcelBrowse.Add_Click({
            $File = & $BrowseFile 'Select Target Users File' $InputFilter
            if ($File) { $ExcelTextBox.Text = $File }
        })
        $HolBrowse.Add_Click({
            $File = & $BrowseFile 'Select Outlook Holiday File' 'Outlook holiday files (*.hol)|*.hol'
            if ($File) { $HolTextBox.Text = $File }
        })
        # ==============================
        # ^^^^^ Source Files ^^^^^
        # ==============================

        # ==============================
        # MARK: Calendar Settings
        # ==============================
        $CalendarTable = New-FormTable
        & $SetFixedValueColumn $CalendarTable 245
        $RegionTextBox = [Windows.Forms.ComboBox]::new()
        $RegionTextBox.DropDownStyle = 'DropDown'
        $RegionTextBox.DropDownWidth = 415
        $CategoryTextBox = [Windows.Forms.TextBox]::new()
        $CategoryTextBox.Add_TextChanged({
            $Preview.CustomCategory = [bool]$CategoryTextBox.Text.Trim() -and $CategoryTextBox.Text -cne $Preview.SuggestedCategory
        })
        $UpdateCategorySuggestion = {
            param([string]$Suggestion)
            $Preview.SuggestedCategory = $Suggestion
            if (-not $Preview.CustomCategory) { $CategoryTextBox.Text = $Suggestion }
        }
        $UpdateHolidayPreview = {
            if ($Preview.LoadingRegions) { return }
            $Preview.Holidays = @()
            $Preview.HolidayError = ''
            $HolidaysLink.Enabled = [bool]$HolTextBox.Text
            if (-not $HolidaysLink.Enabled) {
                $HolidaysLink.Text = 'View holidays (no file selected)'
                & $UpdateCategorySuggestion ''
                return
            }
            $Region = $RegionTextBox.Text.Trim()
            $Suggestion = ''
            try {
                if (-not $Region) {
                   $HolidaysLink.Enabled = $False
                   $HolidaysLink.Text = 'Select a holiday region to preview'
                   return
                }
                $Parsed = Read-HolidayEvents -Path $HolTextBox.Text -Region $Region -PreviewOnly
                $Preview.Holidays = $Parsed.Events
                $Suggestion = $Region
                $HolidaysLink.Text = "View holidays ($($Preview.Holidays.Count) in selected region)"
            } catch {
                $Preview.HolidayError = $_.Exception.Message
                $HolidaysLink.Text = 'Holiday preview unavailable - view details'
            } finally { & $UpdateCategorySuggestion $Suggestion }
        }
        $HolTextBox.Add_TextChanged({
            $PreviousRegion = $RegionTextBox.Text.Trim()
            $Preview.LoadingRegions = $True
            try {
                $RegionTextBox.Items.Clear()
                $RegionTextBox.Text = ''
                if ($HolTextBox.Text) {
                    $Regions = @(Read-HolidayEvents -Path $HolTextBox.Text -ListRegions)
                    if (-not $Regions.Count) { throw 'No holiday region headers were found in the selected .HOL file.' }
                    $RegionTextBox.Items.AddRange($Regions)
                    if ($Regions.Count -eq 1) {
                        $RegionTextBox.SelectedIndex = 0
                    } elseif ($PreviousRegion -in $Regions) {
                        $RegionTextBox.SelectedItem = $Regions | Where-Object { $_ -eq $PreviousRegion } | Select-Object -First 1
                    }
                }
            } catch {
                $Preview.Holidays = @()
                $Preview.HolidayError = $_.Exception.Message
                $HolidaysLink.Text = 'Holiday preview unavailable - view details'
                $HolidaysLink.Enabled = $True
                & $UpdateCategorySuggestion ''
                return
            } finally { $Preview.LoadingRegions = $False }
            & $UpdateHolidayPreview
        })
        $RegionTextBox.Add_TextChanged($UpdateHolidayPreview)
        $HolidaysLink.Add_LinkClicked({
            if ($Preview.HolidayError) {
                [void][Windows.Forms.MessageBox]::Show($Form, $Preview.HolidayError, 'Holiday Preview', 'OK', 'Warning')
                return
            }
            $Rows = @($Preview.Holidays | ForEach-Object {
                [PSCustomObject]@{ Holiday = $_.Subject; Date = $_.Start.ToString('yyyy-MM-dd') }
            })
            Show-SourcePreview -Title "Holiday Preview - $($RegionTextBox.Text.Trim()) ($($Rows.Count))" -Columns 'Holiday', 'Date' -Rows $Rows
        })
        $TzComboBox = [Windows.Forms.ComboBox]::new()
        & $FillTimeZones $TzComboBox
        $StatusComboBox = [Windows.Forms.ComboBox]::new()
        $StatusComboBox.DropDownStyle = 'DropDownList'
        $StatusComboBox.Items.AddRange(@('Free', 'Busy', 'Tentative', 'OOF'))
        $SkipExistingCheckBox = [Windows.Forms.CheckBox]::new()
        $SkipExistingCheckBox.Text = 'Skip holidays that already exist (same subject and date)'
        $SkipExistingCheckBox.AutoSize = $True
        $SkipExistingCheckBox.Checked = $True
        Add-FormRow -Table $CalendarTable -Label 'Holiday region:' -Field $RegionTextBox -HelpText 'Choose a region from the selected .HOL file.'
        Add-FormRow -Table $CalendarTable -Label 'Calendar category:' -Field $CategoryTextBox -HelpText 'Defaults to the selected region. Edit to use a different calendar category.'
        Add-FormRow -Table $CalendarTable -Label 'Fallback time zone:' -Field $TzComboBox -HelpText 'Used when the mailbox time zone is unavailable.'
        Add-FormRow -Table $CalendarTable -Label 'Availability:' -Field $StatusComboBox -HelpText 'How the imported holidays appear on the calendar.'
        Add-FormRow -Table $CalendarTable -Label 'Duplicates:' -Field $SkipExistingCheckBox
        Add-FormSection -Table $ImportTab.Tag -Title '2. Configure calendar entries' -Child $CalendarTable -TitleFont $SectionTitleFont
        # ==============================
        # ^^^^^ Calendar Settings ^^^^^
        # ==============================
        # ========================================
        # ^^^^^ Import Calendar Entries Tab ^^^^^
        # ========================================

        # ========================================
        # MARK: Remove Calendar Entries Tab
        # ========================================
        # ==============================
        # MARK: Removal Source
        # ==============================
        $RemoveTab = & $NewTabPage 'Remove Calendar Entries' ([ordered]@{
            'What this tab does' = 'Deletes only the calendar entries you select. The tool cannot restore deleted items. Removing a meeting organized by the mailbox user can send a cancellation to attendees.'
            'How to build and check the selection' = 'Use the most recent query results or load a Query or Import Results export with calendar entry IDs. Open Select entries, narrow the list by user or text, and apply your selection. Check the preview below the selection controls, or use View selected entries to open it in a separate window.'
            'What happens after approval' = 'Choose a Logs / Results folder and click Review & Remove. Review the counts and click Confirm Deletion. Cancel makes no changes. The Results export distinguishes removed entries, entries already gone, and failures.'
        })
        $RemoveSourceTable = New-FormTable
        $RemoveQueryRadio = New-FormRadio -Text 'Last query results (none queried)'
        $RemoveFileRadio = New-FormRadio -Text 'Results file'
        $RemoveQueryRadio.Margin = [Windows.Forms.Padding]::new(3, 3, 18, 3)
        $RemoveQueryRadio.Checked = $True
        $RemoveFileTextBox = [Windows.Forms.TextBox]::new()
        $RemoveFileTextBox.ReadOnly = $True
        $RemoveFileBrowse = New-FormButton -Text 'Browse...'
        $RemoveFileLink = & $NewLink 'View file entries (no file selected)'
        $RemoveFileLink.Enabled = $False
        Add-FormRow -Table $RemoveSourceTable -Label 'Entries from:' -Field (& $NewFlow @($RemoveQueryRadio, $RemoveFileRadio))
        Add-FormRow -Table $RemoveSourceTable -Label 'Results file:' -Field $RemoveFileTextBox -Button $RemoveFileBrowse
        Add-FormRow -Table $RemoveSourceTable -Label '' -Field $RemoveFileLink
        Add-FormRow -Table $RemoveSourceTable -Label '' -Field (& $NewHint "Use an edited Query or Import Results export ($InputFormats) with Target Username and Calendar Entry ID columns.")
        Add-FormSection -Table $RemoveTab.Tag -Title '1. Choose entries to review' -Child $RemoveSourceTable -TitleFont $SectionTitleFont

        $GetRemoveEntries = { if ($State.RemoveSource -eq 'Query') { , @($State.QueryEntries) } else { , @($State.FileEntries) } }
        $GetSelectedEntries = { , @((& $GetRemoveEntries) | Where-Object { $State.Selected.Contains((Get-CalendarEntryKey -Entry $_)) }) }
        $RemoveFileRadio.Add_CheckedChanged({
            $State.RemoveSource = if ($RemoveFileRadio.Checked) { 'File' } else { 'Query' }
            $State.Selected.Clear()
            & $RefreshState
        })
        $RemoveFileTextBox.Add_TextChanged({
            $State.FileEntries = @()
            $State.FileSkipped = 0
            $State.FileError = ''
            if ($State.RemoveSource -eq 'File') { $State.Selected.Clear() }
            if ($RemoveFileTextBox.Text) {
                try {
                    & $ImportExcelForRead $RemoveFileTextBox.Text
                    $Loaded = Read-RemovalEntries -Path $RemoveFileTextBox.Text
                    $State.FileEntries = @($Loaded.Entries)
                    $State.FileSkipped = $Loaded.Skipped
                } catch { $State.FileError = $_.Exception.Message }
            }
            & $RefreshState
        })
        $RemoveFileBrowse.Add_Click({
            $File = & $BrowseFile 'Select Results File With Entries to Remove' $InputFilter
            if ($File) {
                $RemoveFileTextBox.Text = $File
                $RemoveFileRadio.Checked = $True
            }
        })
        $RemoveFileLink.Add_LinkClicked({
            if ($State.FileError) {
                [void][Windows.Forms.MessageBox]::Show($Form, $State.FileError, 'Results File Preview', 'OK', 'Warning')
                return
            }
            Show-SourcePreview -Title "Results File Entries ($(@($State.FileEntries).Count))" -Columns $EntryColumns -Rows $State.FileEntries -Size ([Drawing.Size]::new(1040, 520))
        })
        # ==============================
        # ^^^^^ Removal Source ^^^^^
        # ==============================

        # ==============================
        # MARK: Removal Selection
        # ==============================
        $RemoveSelectTable = New-FormTable
        $SelectEntriesButton = New-FormButton -Text 'Select entries...'
        $SelectEntriesButton.MinimumSize = [Drawing.Size]::new(130, 29)
        $SelectedCountLabel = New-FormLabel -Text ''
        $SelectedCountLabel.Font = $GraphLabelFont
        $SelectedCountLabel.Margin = [Windows.Forms.Padding]::new(14, 8, 3, 3)
        $SelectedLink = & $NewLink 'View selected entries'
        $SelectedLink.Margin = [Windows.Forms.Padding]::new(14, 8, 3, 3)
        $RemoveWarning = New-FormLabel -Text 'Deleted entries cannot be restored by this tool. Deleting a meeting you organize sends a cancellation to its attendees.'
        if (-not $HighContrast) { $RemoveWarning.ForeColor = [Drawing.Color]::FromArgb(164, 38, 44) }
        $RemoveWarning.Margin = [Windows.Forms.Padding]::new(3, 8, 3, 3)
        Add-FormRow -Table $RemoveSelectTable -Label 'Selection:' -Field (& $NewFlow @($SelectEntriesButton, $SelectedCountLabel, $SelectedLink))
        Add-FormRow -Table $RemoveSelectTable -Label '' -Field $RemoveWarning
        $SelectedPreview = [Windows.Forms.DataGridView]::new()
        $SelectedPreview.AccessibleName = 'Entries selected for removal'
        $SelectedPreview.Dock = 'Fill'
        $SelectedPreview.ReadOnly = $True
        $SelectedPreview.AllowUserToAddRows = $False
        $SelectedPreview.AllowUserToDeleteRows = $False
        $SelectedPreview.RowHeadersVisible = $False
        $SelectedPreview.ScrollBars = 'Both'
        $SelectedPreview.AutoSizeColumnsMode = 'None'
        $SelectedPreview.ClipboardCopyMode = 'EnableAlwaysIncludeHeaderText'
        foreach ($Column in $EntryColumns) {
            $Index = $SelectedPreview.Columns.Add($Column, $Column)
            $SelectedPreview.Columns[$Index].SortMode = 'Automatic'
        }
        Set-PreviewGridStyle -Grid $SelectedPreview -HeaderFont $GraphLabelFont -HighContrast $HighContrast
        Set-RemovalGridColumnWidths -Grid $SelectedPreview
        $PreviewRow = $RemoveSelectTable.RowCount
        $PreviewHeight = 140
        $PreviewRowStyle = [Windows.Forms.RowStyle]::new('Absolute', $PreviewHeight)
        $RemoveSelectTable.RowCount++
        [void]$RemoveSelectTable.RowStyles.Add($PreviewRowStyle)
        $RemoveSelectTable.Controls.Add($SelectedPreview, 0, $PreviewRow)
        $RemoveSelectTable.SetColumnSpan($SelectedPreview, 3)
        Add-FormSection -Table $RemoveTab.Tag -Title '2. Select entries to remove' -Child $RemoveSelectTable -TitleFont $SectionTitleFont
        $SelectEntriesButton.Add_Click({
            $Entries = & $GetRemoveEntries
            $Source = if ($State.RemoveSource -eq 'Query') { 'Last Query Results' } else { 'Results File' }
            $Keys = Show-EntrySelection -Title "Select Entries to Remove - $Source ($($Entries.Count))" -Entries $Entries -Selected @($State.Selected)
            if ($Null -ne $Keys) {
                $State.Selected.Clear()
                foreach ($Key in $Keys) { [void]$State.Selected.Add($Key) }
            }
            & $RefreshState
            if ($Null -ne $Keys) { Set-RemovalGridColumnWidths -Grid $SelectedPreview }
        })
        $SelectedLink.Add_LinkClicked({
            $Rows = & $GetSelectedEntries
            Show-SourcePreview -Title "Entries Selected for Removal ($($Rows.Count))" -Columns $EntryColumns -Rows $Rows -Size ([Drawing.Size]::new(1040, 520))
        })
        # ==============================
        # ^^^^^ Removal Selection ^^^^^
        # ==============================
        # ========================================
        # ^^^^^ Remove Calendar Entries Tab ^^^^^
        # ========================================

        # ========================================
        # MARK: Shared State and Primary Action
        # ========================================
        $ProceedButton = New-FormButton -Text 'Run Query'
        $ProceedButton.MinimumSize = [Drawing.Size]::new(190, 42)
        $ProceedButton.Font = $ProceedButtonFont
        $GetMissingActionInputs = {
            if (-not $Script:ClientId -or -not $Script:TenantId) {
                'Microsoft Graph application and tenant IDs (click Change Microsoft Graph settings...)'
            }
            if (-not $ExportSelection.Folder) {
                'Logs / Results folder (click Folder...)'
            } elseif ([string]::IsNullOrWhiteSpace($LogTextBox.Text)) {
                'Export filename'
            }
            switch ($Tabs.SelectedIndex) {
                1 {
                    if ($ImportQueryRadio.Checked) {
                        if (-not $State.QueryUsers.Count) { 'Users from a completed query' }
                    } elseif (-not $ExcelTextBox.Text) { 'Users file' }
                    if (-not $HolTextBox.Text) { 'Holiday (.HOL) file' }
                    if (-not $RegionTextBox.Text.Trim()) { 'Holiday region' }
                    if (-not $CategoryTextBox.Text.Trim()) { 'Calendar category' }
                    if (-not $StatusComboBox.SelectedItem) { 'Availability' }
                    if (-not $TzComboBox.SelectedItem) { 'Fallback time zone' }
                }
                2 {
                    if (-not $State.Selected.Count) { 'At least one calendar entry to remove' }
                }
                default {
                    if (-not $QueryUpnTextBox.Text.Trim() -and -not $QueryFileTextBox.Text) { 'User addresses or a users file' }
                    if (-not $QueryTzComboBox.SelectedItem) { 'Fallback time zone' }
                }
            }
        }
        $UpdateActionToolTip = {
            $Missing = @(& $GetMissingActionInputs)
            $Hint = if ($Missing.Count) {
                "Required Before Continuing:`n" + (($Missing | ForEach-Object { "$([char]0x2022) $_" }) -join "`n")
            } else {
                switch ($Tabs.SelectedIndex) {
                    1 { 'Validate the import and review it before approving any additions.' }
                    2 { 'Review the selected entries before approving any deletion.' }
                    default { 'Query the selected users without changing their calendars.' }
                }
            }
            $ToolTipState.Text = $Hint
            $ProceedButton.AccessibleDescription = $Hint
            $ActionToolTip.SetToolTip($ProceedButton, $Hint)
        }
        $ProceedButton.Add_MouseEnter($UpdateActionToolTip)
        $PaintPrimary = {
            if ($HighContrast) { return }
            $Danger = $Tabs.SelectedTab -eq $RemoveTab
            $Enabled = $ProceedButton.Enabled
            $Colors = if ($Danger) {
                @((164, 38, 44), (251, 236, 236), (139, 31, 37), (196, 150, 152), (118, 26, 31))
            } else {
                @((41, 110, 71), (237, 247, 239), (35, 97, 63), (152, 178, 157), (29, 82, 54))
            }
            $ToColor = { param($Rgb) [Drawing.Color]::FromArgb($Rgb[0], $Rgb[1], $Rgb[2]) }
            $ProceedButton.FlatStyle = 'Flat'
            $ProceedButton.UseVisualStyleBackColor = $False
            $ProceedButton.BackColor = if ($Enabled) { & $ToColor $Colors[0] } else { & $ToColor $Colors[1] }
            $ProceedButton.ForeColor = if ($Enabled) { [Drawing.Color]::White } else { [Drawing.SystemColors]::ControlText }
            $ProceedButton.FlatAppearance.BorderColor = if ($Enabled) { & $ToColor $Colors[2] } else { & $ToColor $Colors[3] }
            $ProceedButton.FlatAppearance.MouseOverBackColor = & $ToColor $Colors[2]
            $ProceedButton.FlatAppearance.MouseDownBackColor = & $ToColor $Colors[4]
        }
        $RefreshState = {
            $QueryUserCount = @($State.QueryUsers).Count
            $QueryEntryCount = @($State.QueryEntries).Count
            if ($QueryUserCount) {
                $QueryResultsLink.Enabled = $True
                $QueryResultsLink.Text = "View query results ($QueryEntryCount entries, $QueryUserCount user(s) queried)"
            }
            $ImportQueryRadio.Enabled = [bool]$QueryUserCount
            $ImportQueryRadio.Text = if ($QueryUserCount) { "Query tab users ($QueryUserCount)" } else { 'Query tab users (none queried)' }
            if ($ImportQueryRadio.Checked) { & $UpdateImportUsers }
            $RemoveQueryRadio.Text = if ($QueryUserCount) { "Last query results ($QueryEntryCount)" } else { 'Last query results (none queried)' }
            $UseFile = $State.RemoveSource -eq 'File'
            $RemoveFileTextBox.Enabled = $UseFile
            $RemoveFileLink.Enabled = $UseFile -and [bool]$RemoveFileTextBox.Text
            $RemoveFileLink.Text = if (-not $RemoveFileTextBox.Text) { 'View file entries (no file selected)' }
                elseif ($State.FileError) { 'Results file needs attention - view details' }
                else { "View file entries ($(@($State.FileEntries).Count) removable, $($State.FileSkipped) skipped)" }
            $Available = (& $GetRemoveEntries).Count
            $SelectEntriesButton.Enabled = [bool]$Available
            $SelectedCountLabel.Text = "$($State.Selected.Count) of $Available selected"
            $SelectedLink.Enabled = [bool]$State.Selected.Count
            if ($State.Selected.Count -or $SelectedPreview.Rows.Count) {
                $SortColumn = $SelectedPreview.SortedColumn
                $SortOrder = if ($SelectedPreview.SortOrder -eq 'Descending') { 'Descending' } else { 'Ascending' }
                $SelectedPreview.Rows.Clear()
                if ($State.Selected.Count) {
                    Add-PreviewGridRows -Grid $SelectedPreview -Columns $EntryColumns -Rows (& $GetSelectedEntries)
                    if ($SortColumn) { $SelectedPreview.Sort($SortColumn, $SortOrder) }
                }
            }
            $ProceedButton.Text = switch ($Tabs.SelectedIndex) { 1 { 'Validate && Continue' } 2 { 'Review && Remove' } default { 'Run Query' } }
            $ProceedButton.Enabled = -not $Script:Worker -and @(& $GetMissingActionInputs).Count -eq 0
            & $UpdateActionToolTip
            & $PaintPrimary
        }
        $SetRunning = {
            param([bool]$Running)
            foreach ($Control in @($InputsPanel, $Tabs, $ExportPanel)) { $Control.Enabled = -not $Running }
            $CloseButton.Enabled = -not $Running
            if ($Running) {
                $ProceedButton.Enabled = $False
                & $PaintPrimary
            } else { & $RefreshState }
        }
        $Tabs.Add_SelectedIndexChanged({
            $Tabs.Invalidate()
            & $RefreshState
        })
        # ========================================
        # ^^^^^ Shared State and Primary Action ^^^^^
        # ========================================

        # ========================================
        # MARK: Export Folder and Actions
        # ========================================
        $LogTextBox = [Windows.Forms.TextBox]::new()
        $LogTextBox.Enabled = $False
        $LogFolderBrowse = New-FormButton -Text 'Folder...'
        $ExportTable = New-FormTable
        Add-FormRow -Table $ExportTable -Label 'Export path:' -Field $LogTextBox -Button $LogFolderBrowse
        $ExportFormatLink = & $NewLink ''
        $ExportFormatLink.Visible = $False
        $ExportHint = 'Choose a folder, then name the export. Each run creates a Log and Results file.'
        if (-not $ExcelExportModule) { $ExportHint += ' XLSX requires ImportExcel.' }
        $ExportOptions = [Windows.Forms.TableLayoutPanel]::new()
        $ExportOptions.AutoSize = $True
        $ExportOptions.AutoSizeMode = 'GrowAndShrink'
        $ExportOptions.Dock = 'Fill'
        $ExportOptions.Margin = [Windows.Forms.Padding]::new(3, 0, 3, 0)
        $ExportOptions.ColumnCount = 2
        [void]$ExportOptions.ColumnStyles.Add([Windows.Forms.ColumnStyle]::new('Percent', 100))
        [void]$ExportOptions.ColumnStyles.Add([Windows.Forms.ColumnStyle]::new('AutoSize'))
        $ExportHintLabel = & $NewHint $ExportHint
        $ExportHintLabel.Margin = [Windows.Forms.Padding]::new(0, 3, 6, 3)
        $ExportFormatLink.Margin = [Windows.Forms.Padding]::new(0, 3, 0, 3)
        $ExportFormatLink.Anchor = 'Right'
        $ExportOptions.Controls.Add($ExportHintLabel, 0, 0)
        $ExportOptions.Controls.Add($ExportFormatLink, 1, 0)
        $ExportOptionsRow = $ExportTable.RowCount
        $ExportTable.RowCount++
        [void]$ExportTable.RowStyles.Add([Windows.Forms.RowStyle]::new('AutoSize'))
        $ExportTable.Controls.Add($ExportOptions, 1, $ExportOptionsRow)
        $UpdateExportFormatLink = {
            $PathText = $LogTextBox.Text.Trim().Trim('"')
            $AlternateExtension = if ($ExportSelection.Folder -and $PathText) {
                if ($PathText -match '\.xlsx$') { '.csv' }
                elseif ($ExcelExportModule) { '.xlsx' }
            }
            $ExportFormatLink.Tag = $AlternateExtension
            if ($AlternateExtension) { $ExportFormatLink.Text = "Switch to $AlternateExtension" }
            $ExportFormatLink.Visible = [bool]$AlternateExtension
        }
        $LogTextBox.Add_TextChanged($UpdateExportFormatLink)
        $ExportFormatLink.Add_LinkClicked({
            try {
                $LogTextBox.Text = [IO.Path]::ChangeExtension($LogTextBox.Text.Trim().Trim('"'), $ExportFormatLink.Tag)
            } catch {
                [void][Windows.Forms.MessageBox]::Show($Form, "Check the export filename before switching formats. $($_.Exception.Message)", 'Export Format', 'OK', 'Warning')
            }
        })
        Add-FormSection -Table $ExportPanel -Title 'Logs / Results destination' -Child $ExportTable -TitleFont $SectionTitleFont

        $Actions = [Windows.Forms.FlowLayoutPanel]::new()
        $Actions.Dock = 'Fill'
        $Actions.Margin = [Windows.Forms.Padding]::new(10, 3, 10, 3)
        $Actions.FlowDirection = 'RightToLeft'
        $CloseButton = New-FormButton -Text 'Close'
        $CloseButton.Anchor = 'None'
        if (-not $HighContrast) {
            foreach ($Button in @($QueryFileBrowse, $ExcelBrowse, $HolBrowse, $RemoveFileBrowse, $SelectEntriesButton, $LogFolderBrowse, $CloseButton)) {
                $Button.FlatStyle = 'Flat'
                $Button.BackColor = [Drawing.Color]::White
                $Button.FlatAppearance.BorderColor = [Drawing.Color]::FromArgb(166, 164, 159)
            }
        }
        $Actions.Controls.Add($ProceedButton)
        $Actions.Controls.Add($CloseButton)
        $Layout.Controls.Add($Actions, 0, 5)
        $Actions.Add_MouseMove({
            param($Sender, $EventArgs)
            $OverDisabledButton = -not $ProceedButton.Enabled -and -not $Script:Worker -and $ProceedButton.Bounds.Contains($EventArgs.Location)
            if ($OverDisabledButton -and -not $ToolTipState.ShowingDisabled) {
                & $UpdateActionToolTip
                $ToolTipState.ShowingDisabled = $True
                $ActionToolTip.Show($ToolTipState.Text, $Actions,
                    [Drawing.Point]::new($ProceedButton.Left, $ProceedButton.Bottom), 10000)
            } elseif (-not $OverDisabledButton -and $ToolTipState.ShowingDisabled) {
                $ActionToolTip.Hide($Actions)
                $ToolTipState.ShowingDisabled = $False
            }
        })
        $Actions.Add_MouseLeave({
            if ($ToolTipState.ShowingDisabled) {
                $ActionToolTip.Hide($Actions)
                $ToolTipState.ShowingDisabled = $False
            }
        })
        $Form.AcceptButton = $ProceedButton
        $Form.CancelButton = $CloseButton
        $CloseButton.Add_Click({ $Form.Close() })
        $Form.Add_FormClosing({
            param($Sender, $EventArgs)
            if ($Script:Worker) {
                $EventArgs.Cancel = $True
                $StatusLabel.Text = 'A run is in progress. You can move or resize this window; close it when the run finishes.'
            }
        })

        $LogFolderBrowse.Add_Click({
            $Dialog = [Windows.Forms.FolderBrowserDialog]::new()
            try {
                $Dialog.Description = 'Select an existing folder for the log and results files.'
                if ($ExportSelection.Folder) { $Dialog.SelectedPath = $ExportSelection.Folder } elseif ([IO.Directory]::Exists($LogDirectory)) { $Dialog.SelectedPath = $LogDirectory }
                if ($Dialog.ShowDialog($Form) -eq 'OK') {
                    $FileName = if ($LogTextBox.Text) { [IO.Path]::GetFileName($LogTextBox.Text.Trim()) } else { $DefaultExportName }
                    if (-not $FileName) { $FileName = $DefaultExportName }
                    $ExportSelection.Folder = [IO.Path]::GetFullPath($Dialog.SelectedPath)
                    $LogTextBox.Text = Join-Path $ExportSelection.Folder $FileName
                    $LogTextBox.Enabled = $True
                    & $RefreshState
                }
            } catch {
                [void][Windows.Forms.MessageBox]::Show($Form, $_.Exception.Message, 'Export Folder Error', 'OK', 'Error')
            } finally { $Dialog.Dispose() }
        })

        # Pick an ImportExcel version that can do every Excel step the worker needs.
        $SelectExcelModule = {
            param([bool]$NeedImport, [bool]$NeedExport)
            if ($NeedImport -and $NeedExport) {
                if (-not $ExcelBothModule) { throw 'No installed ImportExcel version provides both Import-Excel and Export-Excel. Choose CSV for one side of the run.' }
                return $ExcelBothModule.Path
            }
            if ($NeedImport) {
                if (-not $ExcelImportModule) { throw 'Excel input requires ImportExcel. Select a CSV instead.' }
                return $ExcelImportModule.Path
            }
            if ($NeedExport) { return $ExcelExportModule.Path }
            return ''
        }

        $ProceedButton.Add_Click({
            if ($Script:Worker) { return }
            try {
                $Missing = @(& $GetMissingActionInputs)
                if ($Missing.Count) { throw ("Complete these required items before continuing:`n`n" + ($Missing -join "`n")) }
                $Operation = switch ($Tabs.SelectedIndex) { 1 { 'Import' } 2 { 'Remove' } default { 'Query' } }
                $Exports = Resolve-LogFilePath -Path $LogTextBox.Text -SelectedFolder $ExportSelection.Folder -CanExportExcel ([bool]$ExcelExportModule) -TimeStamp $LogTimeStamp -Operation $Operation
                $Settings = @{
                    Operation = $Operation; ClientId = $Script:ClientId; TenantId = $Script:TenantId; Exports = $Exports
                    LogColumns = $LogColumns; ResultColumns = $ResultColumns
                }
                switch ($Operation) {
                    'Query' {
                        $Users = @(& $GetQueryUsers)
                        if (-not $Users.Count) { throw 'Enter at least one UPN / email address or select a users file.' }
                        if ($QueryFromPicker.Value.Date -gt $QueryToPicker.Value.Date) { throw 'The start date must be on or before the end date.' }
                        if (-not $QueryTzComboBox.SelectedItem) { throw 'Select a fallback time zone.' }
                        $Sources = @()
                        if ($QueryUpnTextBox.Text.Trim()) { $Sources += 'entered addresses' }
                        if ($QueryFileTextBox.Text) { $Sources += "users file '$($QueryFileTextBox.Text)'" }
                        $Settings.Users = $Users
                        $Settings.QuerySource = $Sources -join ' and '
                        $Settings.From = $QueryFromPicker.Value.Date
                        $Settings.To = $QueryToPicker.Value.Date
                        $Settings.EntryType = if ($QueryAllDayRadio.Checked) { 'AllDay' } elseif ($QueryTimedRadio.Checked) { 'Timed' } else { 'All' }
                        $Settings.SubjectFilter = $QuerySubjectTextBox.Text.Trim()
                        $Settings.CategoryFilter = $QueryCategoryTextBox.Text.Trim()
                        $Settings.RegionFilter = $QueryRegionTextBox.Text.Trim()
                        $Settings.TimeZone = $QueryTzComboBox.SelectedItem
                        $Settings.ExcelModulePath = & $SelectExcelModule $False $Exports.IsExcel
                    }
                    'Import' {
                        $UserExtension = ''
                        if ($ImportQueryRadio.Checked) {
                            if (-not @($State.QueryUsers).Count) { throw 'Run a query first, or choose a users file.' }
                            $Settings.Users = @($State.QueryUsers)
                            $Settings.UsersPath = ''
                        } else {
                            $UserExtension = [IO.Path]::GetExtension($ExcelTextBox.Text)
                            if ($UserExtension -notin '.csv', '.xlsx' -or -not [IO.File]::Exists($ExcelTextBox.Text)) { throw 'Select an existing CSV or Excel target users file.' }
                            $Settings.UsersPath = $ExcelTextBox.Text
                        }
                        if ([IO.Path]::GetExtension($HolTextBox.Text) -ne '.hol' -or -not [IO.File]::Exists($HolTextBox.Text)) { throw 'Select an existing Outlook .HOL file.' }
                        if (-not $TzComboBox.SelectedItem -or -not $StatusComboBox.SelectedItem -or -not $RegionTextBox.Text.Trim() -or -not $CategoryTextBox.Text.Trim()) {
                            throw 'Enter the holiday region and category and select availability and a fallback time zone.'
                        }
                        $Settings.HolidayPath = $HolTextBox.Text
                        $Settings.Region = $RegionTextBox.Text.Trim()
                        $Settings.Category = $CategoryTextBox.Text.Trim()
                        $Settings.TimeZone = $TzComboBox.SelectedItem
                        $Settings.Status = $StatusComboBox.SelectedItem
                        $Settings.SkipExisting = $SkipExistingCheckBox.Checked
                        $Settings.ExcelModulePath = & $SelectExcelModule ($UserExtension -eq '.xlsx') $Exports.IsExcel
                    }
                    'Remove' {
                        $Entries = & $GetSelectedEntries
                        if (-not $Entries.Count) { throw 'Select at least one entry to remove.' }
                        $Settings.Entries = $Entries
                        $Settings.Source = if ($State.RemoveSource -eq 'Query') { 'last query results' } else { "results file '$($RemoveFileTextBox.Text)'" }
                        $Settings.ExcelModulePath = & $SelectExcelModule $False $Exports.IsExcel
                    }
                }
                $LogTextBox.Text = $Exports.BasePath
                & $SetRunning $True
                $StatusLabel.Text = "$Operation run started."
                Start-CalendarWorker -Settings $Settings
            } catch {
                & $SetRunning $False
                $StatusLabel.Text = ($_.Exception.Message -split '\r?\n' | Where-Object { $_ }) -join ' '
                [void][Windows.Forms.MessageBox]::Show($Form, $_.Exception.Message, 'Check Your Selections', 'OK', 'Warning')
            }
        })
        # ========================================
        # ^^^^^ Export Folder and Actions ^^^^^
        # ========================================

        # ========================================
        # MARK: Log and Status Pane
        # ========================================
        $LogToggleLink = & $NewLink 'Hide log'
        $LogToggleLink.Margin = [Windows.Forms.Padding]::new(10, 0, 10, 2)
        $Layout.Controls.Add($LogToggleLink, 0, 6)
        $GroupStatusLog = [Windows.Forms.GroupBox]::new()
        $GroupStatusLog.Text = 'Log / Status'
        $GroupStatusLog.Dock = 'Fill'
        $GroupStatusLog.Margin = [Windows.Forms.Padding]::new(10, 3, 10, 3)
        $StatusGrid = [Windows.Forms.DataGridView]::new()
        $StatusGrid.Dock = 'Fill'
        $StatusGrid.ReadOnly = $True
        $StatusGrid.AllowUserToAddRows = $False
        $StatusGrid.AllowUserToDeleteRows = $False
        $StatusGrid.AllowUserToResizeRows = $False
        $StatusGrid.AutoSizeColumnsMode = 'Fill'
        $StatusGrid.ClipboardCopyMode = 'EnableAlwaysIncludeHeaderText'
        $StatusGrid.RowHeadersVisible = $False
        $StatusGrid.BackgroundColor = if ($HighContrast) { [Drawing.SystemColors]::Window } else { [Drawing.Color]::White }
        $StatusGrid.DefaultCellStyle.Font = $StatusFont
        $StatusGrid.ColumnHeadersDefaultCellStyle.Font = $StatusFont
        foreach ($Column in $LogColumns) {
            $ColumnIndex = $StatusGrid.Columns.Add($Column, $Column)
            $StatusGrid.Columns[$ColumnIndex].SortMode = 'NotSortable'
        }
        $StatusGrid.Columns['Message'].FillWeight = 270
        $GroupStatusLog.Controls.Add($StatusGrid)
        $LogRow = 7
        $Layout.Controls.Add($GroupStatusLog, 0, $LogRow)
        $StatusStrip = [Windows.Forms.StatusStrip]::new()
        $StatusLabel = [Windows.Forms.ToolStripStatusLabel]::new('Select a Logs / Results folder, then choose a tab to query, import or remove calendar entries.')
        $StatusLabel.Font = $StatusFont
        $StatusLabel.Spring = $True
        $StatusLabel.TextAlign = 'MiddleLeft'
        [void]$StatusStrip.Items.Add($StatusLabel)
        $ZoomLabel = [Windows.Forms.ToolStripStatusLabel]::new('Zoom: 100%')
        $ZoomLabel.Font = $StatusFont
        $ZoomLabel.ToolTipText = 'Choose a zoom preset in the top banner.'
        $StatusStrip.ShowItemToolTips = $True
        [void]$StatusStrip.Items.Add($ZoomLabel)
        $Layout.Controls.Add($StatusStrip, 0, 8)

        & $ResizeTabHeaders $Tabs
        $Tabs.Add_SizeChanged({
            param($Sender, $EventArgs)
            if (-not $Zoom.Applying) { & $ResizeTabHeaders $Sender }
        })
        $LogHeight = 110
        $FrameWidth = $Form.Width - $Form.ClientSize.Width
        $FrameHeight = $Form.Height - $Form.ClientSize.Height
        $GetPanelHeight = {
            param([int]$Width)
            $InputsPanel.GetPreferredSize([Drawing.Size]::new($Width, 0)).Height + $ExportPanel.GetPreferredSize([Drawing.Size]::new($Width, 0)).Height
        }
        $TabChromePadding = $Tabs.Height - $Tabs.DisplayRectangle.Height - $Tabs.ItemSize.Height
        $MeasureLayout = {
            param([int]$Percent)
            $Scale = $Percent / 100
            $Width = [int]($MinimumWidth * $Scale)
            $TabChrome = $Tabs.ItemSize.Height + $TabChromePadding
            $TabContentHeight = ($Tabs.TabPages | ForEach-Object {
                $NarrowHeight = $_.Tag.GetPreferredSize([Drawing.Size]::new(($Width - [int](60 * $Scale)), 0)).Height
                $CurrentHeight = $_.Tag.GetPreferredSize([Drawing.Size]::new($_.Tag.Width, 0)).Height
                [Math]::Max($NarrowHeight, $CurrentHeight) + $_.Padding.Vertical
            } | Measure-Object -Maximum).Maximum
            $GuideHeight = ($Tabs.TabPages | ForEach-Object {
                $_.Controls['TabDetailsLink'].GetPreferredSize([Drawing.Size]::Empty).Height
            } | Measure-Object -Maximum).Maximum
            $TabHeight = [int]($TabContentHeight + $TabChrome + $Tabs.Margin.Vertical + $GuideHeight + 4 * $Scale)
            $FixedHeight = $Layout.RowStyles[0].Height + $TabHeight + $Layout.RowStyles[3].Height + $Layout.RowStyles[5].Height +
                $InputsPanel.Margin.Vertical + $ExportPanel.Margin.Vertical + $LogToggleLink.GetPreferredSize([Drawing.Size]::Empty).Height +
                $LogToggleLink.Margin.Vertical + $StatusStrip.GetPreferredSize([Drawing.Size]::Empty).Height
            $CollapsedHeight = [int]($FrameHeight + $FixedHeight + (& $GetPanelHeight ($Width - $FrameWidth - $InputsPanel.Margin.Horizontal)))
            $LogMinimum = [int](80 * $Scale)
            return @{ Width = $Width; TabHeight = $TabHeight; FixedHeight = $FixedHeight; LogMinimum = $LogMinimum
                CollapsedHeight = $CollapsedHeight; ExpandedHeight = $CollapsedHeight + $LogMinimum }
        }
        $DefaultMetrics = & $MeasureLayout 100
        $Zoom.Metrics = $DefaultMetrics
        $LogPane = @{ Expanded = ($Zoom.Metrics.ExpandedHeight -le $Area.Height); Height = $LogHeight }
        $TabSplit = @{ Normal = 0; Maximized = $Null; AppliedExtra = 0; DragY = $Null; DragExtra = 0 }
        $SetScrollMetrics = {
            param($Metrics)
            $MinimumHeight = if ($LogPane.Expanded) { $Metrics.ExpandedHeight } else { $Metrics.CollapsedHeight }
            $WorkingArea = [Windows.Forms.Screen]::FromControl($Form).WorkingArea
            $ScrollSize = [Drawing.Size]::new(
                [Math]::Max(0, $Metrics.Width - $FrameWidth),
                [Math]::Max(0, $MinimumHeight - $FrameHeight)
            )
            $MinimumSize = [Drawing.Size]::new(
                [Math]::Min($Metrics.Width, $WorkingArea.Width),
                [Math]::Min([int](400 * $Zoom.Percent / 100), $WorkingArea.Height)
            )
            if ($ScrollHost.AutoScrollMinSize -ne $ScrollSize) { $ScrollHost.AutoScrollMinSize = $ScrollSize }
            if ($Form.MinimumSize -ne $MinimumSize) { $Form.MinimumSize = $MinimumSize }
        }
        $UpdateTabSpace = {
            param([Nullable[int]]$RequestedExtra)
            $Mode = if ($Form.WindowState -eq 'Maximized') { 'Maximized' } else { 'Normal' }
            $Metrics = $Zoom.Metrics
            $InputWidth = $Layout.ClientSize.Width - $InputsPanel.Margin.Horizontal
            $SpareHeight = $Layout.ClientSize.Height - $Metrics.FixedHeight - (& $GetPanelHeight $InputWidth)
            if ($LogPane.Expanded) { $SpareHeight -= $Metrics.LogMinimum }
            $MaxExtra = [Math]::Max(0, $SpareHeight)
            if ($Null -ne $RequestedExtra) {
                $TabSplit[$Mode] = [Math]::Min($MaxExtra, [Math]::Max(0, $RequestedExtra))
            }
            $PreferredExtra = if ($Null -eq $TabSplit[$Mode]) { [Math]::Floor(2 * $MaxExtra / 3) } else { $TabSplit[$Mode] }
            $TabSplit.AppliedExtra = if ($LogPane.Expanded) { [Math]::Min($MaxExtra, $PreferredExtra) } else { 0 }
            $TabHeight = $Metrics.TabHeight + $TabSplit.AppliedExtra
            if ($Layout.RowStyles[2].Height -ne $TabHeight) {
                $Layout.RowStyles[2].Height = $TabHeight
            }
            $Divider.Enabled = $LogPane.Expanded -and $MaxExtra -gt 0
        }
        $Divider.Add_MouseDown({
            param($Sender, $EventArgs)
            if ($EventArgs.Button -eq 'Left') {
                $TabSplit.DragY = $Sender.PointToScreen($EventArgs.Location).Y
                $TabSplit.DragExtra = $TabSplit.AppliedExtra
                $Sender.Capture = $True
            }
        })
        $Divider.Add_MouseMove({
            param($Sender, $EventArgs)
            if ($Sender.Capture -and $Null -ne $TabSplit.DragY) {
                $Delta = $Sender.PointToScreen($EventArgs.Location).Y - $TabSplit.DragY
                & $UpdateTabSpace ($TabSplit.DragExtra + $Delta)
            }
        })
        $Divider.Add_MouseCaptureChanged({ $TabSplit.DragY = $Null })
        $Divider.Add_PreviewKeyDown({
            param($Sender, $EventArgs)
            if ($EventArgs.KeyCode -in 'Up', 'Down') { $EventArgs.IsInputKey = $True }
        })
        $Divider.Add_KeyDown({
            param($Sender, $EventArgs)
            if ($EventArgs.KeyCode -in 'Up', 'Down') {
                $Delta = if ($EventArgs.KeyCode -eq 'Up') { -24 } else { 24 }
                & $UpdateTabSpace ($TabSplit.AppliedExtra + $Delta)
                $EventArgs.Handled = $True
            }
        })
        $Form.Add_Resize({ if (-not $Zoom.Applying -and $Form.WindowState -ne 'Minimized') { & $UpdateTabSpace } })
        $ScrollHost.Add_Resize({ if (-not $Zoom.Applying -and $Form.WindowState -ne 'Minimized') { & $UpdateTabSpace } })
        $UpdateLogPane = {
            $Layout.SuspendLayout()
            try {
                $GroupStatusLog.Visible = $LogPane.Expanded
                $Layout.RowStyles[$LogRow].SizeType = if ($LogPane.Expanded) { 'Percent' } else { 'Absolute' }
                $Layout.RowStyles[$LogRow].Height = if ($LogPane.Expanded) { 100 } else { 0 }
                $Metrics = $Zoom.Metrics
                & $SetScrollMetrics $Metrics
                $InputWidth = $Layout.ClientSize.Width - $InputsPanel.Margin.Horizontal
                $Height = $FrameHeight + $Metrics.FixedHeight + (& $GetPanelHeight $InputWidth)
                if ($LogPane.Expanded) { $Height += $LogPane.Height }
                if ($Form.WindowState -eq 'Normal') {
                    $WorkingHeight = [Windows.Forms.Screen]::FromControl($Form).WorkingArea.Height
                    $Form.Height = [Math]::Min($Height, $WorkingHeight)
                }
                $LogToggleLink.Text = if ($LogPane.Expanded) { 'Hide log' } else { 'Show log' }
                & $UpdateTabSpace
            } finally { $Layout.ResumeLayout($True) }
            if ($StatusGrid.Visible -and $StatusGrid.Rows.Count) {
                $StatusGrid.FirstDisplayedScrollingRowIndex = $StatusGrid.Rows.Count - 1
            }
        }
        $LogToggleLink.Add_LinkClicked({
            if ($LogPane.Expanded -and $Form.WindowState -eq 'Normal') {
                $LogPane.Height = $TabSplit.AppliedExtra + $Layout.GetRowHeights()[$LogRow]
            }
            $LogPane.Expanded = -not $LogPane.Expanded
            & $UpdateLogPane
        })
        & $UpdateLogPane

        # ==============================
        # MARK: Main Window Zoom
        # ==============================
        $GetControlZoomDefaults = {
            param([Windows.Forms.Control]$Control)
            $Columns = if ($Control -is [Windows.Forms.TableLayoutPanel]) {
                foreach ($ColumnStyle in $Control.ColumnStyles) {
                    if ($ColumnStyle.SizeType -eq 'Absolute') { @{ Style = $ColumnStyle; Width = $ColumnStyle.Width } }
                }
            }
            @{
                Control = $Control; Font = $Control.Font; Margin = $Control.Margin; Padding = $Control.Padding
                MinimumSize = $Control.MinimumSize; Width = $Control.Width; Columns = $Columns
                OwnFont = [ComponentModel.TypeDescriptor]::GetProperties($Control)['Font'].ShouldSerializeValue($Control)
                DropDownWidth = if ($Control -is [Windows.Forms.ComboBox]) { $Control.DropDownWidth }
            }
            foreach ($Child in $Control.Controls) { & $GetControlZoomDefaults $Child }
        }
        $ZoomDefaults = @(& $GetControlZoomDefaults $Layout)
        $TabHeaderHeight = $Tabs.ItemSize.Height
        $BannerHeight = $Layout.RowStyles[0].Height
        $ActionRowHeight = $Layout.RowStyles[5].Height
        $GridRowHeight = $StatusGrid.RowTemplate.Height
        $GridHeaderHeight = $StatusGrid.ColumnHeadersHeight
        $PreviewGridRowHeight = $SelectedPreview.RowTemplate.Height
        $PreviewGridHeaderHeight = $SelectedPreview.ColumnHeadersHeight
        $GetZoomFont = {
            param([Drawing.Font]$BaseFont, [int]$Percent)
            if ($Percent -eq 100) { return $BaseFont }
            if (-not $ZoomFonts[$Percent]) { $ZoomFonts[$Percent] = @{} }
            if (-not $ZoomFonts[$Percent].ContainsKey($BaseFont)) {
                $ZoomFonts[$Percent][$BaseFont] = [Drawing.Font]::new($BaseFont.FontFamily, ($BaseFont.SizeInPoints * $Percent / 100), $BaseFont.Style)
            }
            return $ZoomFonts[$Percent][$BaseFont]
        }
        $ApplyZoom = {
            param([int]$Percent)
            $Scale = $Percent / 100
            foreach ($Default in $ZoomDefaults) {
                $Control = $Default.Control
                if ($Control -is [Windows.Forms.RichTextBox]) { $Control.ZoomFactor = $Scale }
                elseif ($Default.OwnFont -or $Control -eq $Layout) { $Control.Font = & $GetZoomFont $Default.Font $Percent }
                $Margin = $Default.Margin
                $Padding = $Default.Padding
                $NewMargin = [Windows.Forms.Padding]::new([int]($Margin.Left * $Scale), [int]($Margin.Top * $Scale), [int]($Margin.Right * $Scale), [int]($Margin.Bottom * $Scale))
                if ($Control.Margin -ne $NewMargin) { $Control.Margin = $NewMargin }
                if ($Control -is [Windows.Forms.TabControl]) {
                    $NewPadding = [Drawing.Point]::new([int]($Padding.X * $Scale), [int]($Padding.Y * $Scale))
                } else {
                    $NewPadding = [Windows.Forms.Padding]::new([int]($Padding.Left * $Scale), [int]($Padding.Top * $Scale), [int]($Padding.Right * $Scale), [int]($Padding.Bottom * $Scale))
                }
                if ($Control.Padding -ne $NewPadding) { $Control.Padding = $NewPadding }
                $NewMinimumSize = [Drawing.Size]::new([int]($Default.MinimumSize.Width * $Scale), [int]($Default.MinimumSize.Height * $Scale))
                if ($Control.MinimumSize -ne $NewMinimumSize) { $Control.MinimumSize = $NewMinimumSize }
                if ($Control -is [Windows.Forms.DateTimePicker]) { $Control.Width = [int]($Default.Width * $Scale) }
                if ($Null -ne $Default.DropDownWidth) { $Control.DropDownWidth = [int]($Default.DropDownWidth * $Scale) }
                foreach ($Column in $Default.Columns) { $Column.Style.Width = [single]($Column.Width * $Scale) }
            }
            $Zoom.HeaderFont = & $GetZoomFont $SelectedTabFont $Percent
            $Tabs.ItemSize = [Drawing.Size]::new($Tabs.ItemSize.Width, [int]($TabHeaderHeight * $Scale))
            $Layout.RowStyles[0].Height = [int]($BannerHeight * $Scale)
            # Banner buttons use fixed heights so they fit the banner row; MinimumSize carries the zoomed size.
            foreach ($Button in $ZoomButtons.Values) { $Button.Size = $Button.MinimumSize }
            $ModulesButton.Height = $ModulesButton.MinimumSize.Height
            $Layout.RowStyles[3].Height = [int]($DividerHeight * $Scale)
            $Layout.RowStyles[5].Height = [int]($ActionRowHeight * $Scale)
            $StatusLabel.Font = $ZoomLabel.Font = & $GetZoomFont $StatusFont $Percent
            $StatusGrid.DefaultCellStyle.Font = $StatusGrid.ColumnHeadersDefaultCellStyle.Font = $StatusLabel.Font
            $StatusGrid.ColumnHeadersHeight = [int]($GridHeaderHeight * $Scale)
            $StatusGrid.RowTemplate.Height = [int]($GridRowHeight * $Scale)
            foreach ($Row in $StatusGrid.Rows) { $Row.Height = $StatusGrid.RowTemplate.Height }
            $PreviewRowStyle.Height = [single]($PreviewHeight * $Scale)
            $SelectedPreview.ColumnHeadersDefaultCellStyle.Font = & $GetZoomFont $GraphLabelFont $Percent
            $SelectedPreview.ColumnHeadersHeight = [int]($PreviewGridHeaderHeight * $Scale)
            $SelectedPreview.RowTemplate.Height = [int]($PreviewGridRowHeight * $Scale)
            foreach ($Column in $SelectedPreview.Columns) {
                $Column.Width = [Math]::Max($Column.MinimumWidth, [int]($Column.Width * $Percent / $Zoom.Percent))
            }
            foreach ($Row in $SelectedPreview.Rows) { $Row.Height = $SelectedPreview.RowTemplate.Height }
        }
        $SetZoom = {
            param([int]$Percent)
            if ($Percent -eq $Zoom.Percent) { return }
            $Zoom.Applying = $True
            try {
                foreach ($Default in $ZoomDefaults) { $Default.Control.SuspendLayout() }
                try {
                    & $ApplyZoom $Percent
                    $Metrics = & $MeasureLayout $Percent
                    $Zoom.Percent = $Percent
                    $Zoom.Metrics = $Metrics
                    $ZoomLabel.Text = "Zoom: $Percent%"
                    & $SetScrollMetrics $Metrics
                } finally {
                    try {
                        for ($Index = $ZoomDefaults.Count - 1; $Index -gt 0; $Index--) {
                            $ZoomDefaults[$Index].Control.ResumeLayout($True)
                        }
                    } finally { $Layout.ResumeLayout($True) }
                }
                # Auto-sized rows can report a larger minimum once their children reflow.
                $Metrics = & $MeasureLayout $Percent
                $Zoom.Metrics = $Metrics
                & $SetScrollMetrics $Metrics
                & $UpdateTabSpace
                & $UpdateZoomButtons
                & $ResizeTabHeaders $Tabs
                $Tabs.Invalidate()
            } finally {
                $Zoom.Applying = $False
            }
        }
        foreach ($Button in $ZoomButtons.Values) {
            $Button.Add_Click({
                param($Sender, $EventArgs)
                & $SetZoom $Sender.Tag
            })
        }
        # ==============================
        # ^^^^^ Main Window Zoom ^^^^^
        # ==============================

        foreach ($Control in @($QueryUpnTextBox, $QueryFileTextBox, $ExcelTextBox, $HolTextBox,
                $RegionTextBox, $CategoryTextBox, $LogTextBox)) {
            $Control.Add_TextChanged({ & $RefreshState })
        }
        foreach ($Control in @($QueryTzComboBox, $TzComboBox, $StatusComboBox)) {
            $Control.Add_SelectedIndexChanged({ & $RefreshState })
        }
        $ImportQueryRadio.Add_CheckedChanged({ & $RefreshState })
        & $RefreshState
        $RunTimer.Interval = 120
        $RunTimer.Add_Tick({ Receive-CalendarWorker })
        [void]$Form.ShowDialog()
        # ========================================
        # ^^^^^ Log and Status Pane ^^^^^
        # ========================================
    } finally {
        # Dispose the session-only client secret so it does not outlive the window.
        if ($GraphSession.ClientSecret) { $GraphSession.ClientSecret.Dispose() }
        $GraphSession.ClientSecret = $Null
        $RunTimer.Dispose()
        $ActionToolTip.Dispose()
        $ToolTipHeadingFont.Dispose()
        $ToolTipFont.Dispose()
        $Form.Dispose()
        foreach ($LevelFonts in $ZoomFonts.Values) {
            foreach ($ZoomFont in $LevelFonts.Values) { $ZoomFont.Dispose() }
        }
        $BannerFont.Dispose()
        $StatusFont.Dispose()
        $SelectedTabFont.Dispose()
        $TabFont.Dispose()
        $ZoomButtonFont.Dispose()
        $SectionTitleFont.Dispose()
        $ProceedButtonFont.Dispose()
        $GraphLabelFont.Dispose()
        $StandardFont.Dispose()
    }
}
# ==================================================
# ^^^^^ Display Main Form ^^^^^
# ==================================================

# ==================================================
# MARK: Single Instance and Startup
# ==================================================
Add-Type -AssemblyName System.Windows.Forms -ErrorAction Stop
if ([Threading.Thread]::CurrentThread.GetApartmentState() -ne 'STA') {
    throw 'Start Outlook Calendar Manager with powershell.exe -STA -File, or pwsh.exe -STA -File.'
}
$Instance = $Null
$OwnsInstance = $False
try {
    $Instance = [Threading.Mutex]::new($False, 'Local\Outlook-Calendar-Manager')
    try { $OwnsInstance = $Instance.WaitOne(0) } catch [Threading.AbandonedMutexException] { $OwnsInstance = $True }
    if (-not $OwnsInstance) {
        [void][Windows.Forms.MessageBox]::Show('Outlook Calendar Manager is already open in this Windows session.', 'Outlook Calendar Manager', 'OK', 'Information')
        return
    }
    [Windows.Forms.Application]::EnableVisualStyles()
    Show-HolidayCalendarForm
} catch {
    if ($StartedFromVSCode) {
        [void][Windows.Forms.MessageBox]::Show("Calendar Manager could not start.`n`n$($_.Exception.Message)", 'Outlook Calendar Manager', 'OK', 'Error')
    }
    throw
} finally {
    if ($OwnsInstance) { $Instance.ReleaseMutex() }
    if ($Instance) { $Instance.Dispose() }
}
# ==================================================
# ^^^^^ Single Instance and Startup ^^^^^
# ==================================================























