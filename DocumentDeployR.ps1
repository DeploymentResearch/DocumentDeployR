<#
.SYNOPSIS
    Documents a 2Pint Software DeployR server and the 2Pint products on it.

.DESCRIPTION
    Run this on the DeployR server. It collects the configuration of DeployR and the other 2Pint products
    on the server (StifleR, 2PXE, iPXE Anywhere, BranchCache), and of the SQL Server and IIS they use, and
    writes it to a report you can use for as-built documentation. The report has one section per area:

      3.1 Servers and infrastructure   FQDN, IP, OS, domain, hardware, volumes
      3.2 Service ports                Listening ports, owning process, matching firewall rules
      3.3 Certificates                 Every thumbprint referenced by the 2Pint products and HTTP.sys,
                                       with subject, SAN, expiry and private key status
      4.1 Roles and features           IIS and BranchCache features, BranchCache status
      4.2 Supporting software          Windows ADK and WinPE add-on versions, ADK folders
      4.3 Runtimes                     PowerShell 7, .NET Framework, .NET / Desktop / ASP.NET Core runtimes
      4.4 Storage layout               Key folders, the volume they are on, and their size
      5   SQL Server                   Instances, edition, patch level, paths, auth mode, ports, startup type,
                                       databases, files, role members, last backups
      6.1 iPXE Anywhere Web Service    Service, version, registry or config file settings
      6.2 2PXE                         Service, version, registry or config file settings, 2Pint root CA
      6.3 IIS                          Sites, bindings, virtual directories, boot file MIME types
      6.4 Boot scripts                 iPXE Anywhere script folder, files that reference this server
      7   StifleR                      Version, services, access groups, database paths, dashboard URLs,
                                       BackConnectionHostNames, infrastructure services (API)
      8   DeployR                      Version, settings, bypass authentication, database connection,
                                       runtime downloads, last sync
      9   Deployment content           Content store folders, image files, logs, database tables, and from
                                       the DeployR database: content items and versions, boot images,
                                       task sequences with their steps, custom step definitions, recent runs
      10  Cloud integration            Entra ID values, and optionally the app registration permissions
      12  Operational procedures       Log locations, event logs, scheduled tasks, patch level

    The report also starts with a summary of checks (items that differ from the recommended build)
    and ends with a list of items that must be completed manually from the dashboard.

    The script is read only. It does not change any setting, service, or file outside the output folder.
    It does open read-only SQL connections, call the StifleR API with the credentials of the account
    running the script, and, only if enabled, sign in to Microsoft Graph.

    Output, in a time stamped folder under $OutputRoot (plus a zip of that folder):
      DeployR_Documentation_<server>.html   The report, in the format in $ReportFormat: HTML (default), Word (.docx,
                                            with cover page, table of contents and page numbers) or PDF (.pdf).
                                            When that format can not be created, the HTML report is written instead
      DeployR_Documentation_<server>.json   The same data, for reuse in other tools ($ExportJson)
      DeployR_Documentation_<server>.log    Log in CMTrace format ($WriteLog)
      Registry_2PintSoftware.csv            All values under HKLM\SOFTWARE\2Pint Software (secrets redacted)
      DeployR_Database_Schema.csv           Tables and columns of the DeployR database ($ExportDeployRSchema)

    Requirements: run as Admin, in 64-bit Windows PowerShell 5.1 or PowerShell 7, on the DeployR server.
    The options window needs the Desktop Experience (WPF). On Server Core, set $ShowUI = $false.
    PDF report: Microsoft Edge or Google Chrome, or Microsoft Word as a fallback. The Word report needs nothing extra.
    Optional: the Graph PowerShell Module (Microsoft.Graph.Applications) to document the Entra ID app permissions.
    Optional: sqlite3.exe to list the DeployR database tables when DeployR uses SQLite.

    Secrets are never exported, and this can not be turned off: infrastructure private keys and
    registration hashes, the DeployR client passcode, the 2PXE, iPXE Anywhere and StifleR license keys,
    passwords (including in connection strings), client secrets, API keys and access tokens are replaced
    by "(redacted)". Binary registry values, certificate private keys, Entra ID client secret values, and
    the task sequence step settings in the DeployR database are not read. The report still contains
    certificate thumbprints, server names and tenant IDs, so share it the same way as the final documentation.

    Usage: .\DocumentDeployR.ps1
    The options window opens with the settings from the top of the script, change them there or in the window.

.LINK
    https://github.com/DeploymentResearch/DRFiles

.LINK
    https://www.linkedin.com/in/jarwidmark

.NOTES
    Author: Johan Arwidmark / deploymentresearch.com

    This script is provided "AS IS" with no warranties, confers no rights and
    is not supported by the author. Licensed under the MIT license.

    Version: 1.7.2.0

    Change history:
    1.0.0.0 - 2026-12-06 - Initial version. Registry locations and checks based on DeployR_Backup.ps1
                           and DeployR-Troubleshooting.ps1.
    1.1.0.0 - 2026-12-09 - 6.3 IIS rewritten (fixes "Argument types do not match" in PowerShell 7).
                           Section 9 now reads content items, versions, boot images, task sequences and
                           their steps, custom step definitions and recent runs from the DeployR database,
                           and exports the database schema. Private keys, passcodes and registration
                           hashes are masked, also in the StifleR API results. Client-side deployment
                           state in the DeployR registry key is left out. 7.1 now finds the Administrators
                           value. Bypass authentication and Entra ID show an explicit value when not set.
                           New checks: SQL Server without a cumulative update, Windows updates older
                           than 45 days ($UpdateAgeWarningDays). Errors include the script line number.
    1.2.0.0 - 2026-12-10 - Log file in CMTrace format in the output folder ($WriteLog), included in the zip.
                           It records the environment and settings, section start, end and duration,
                           every check and issue, and full error details (exception type, inner
                           exceptions, failing statement, script stack trace). $VerboseLogging adds every
                           SQL query with row count and column types, columns left out of section 9,
                           tables added to the report, and .NET stack traces. Every catch block now
                           logs the full error. Unhandled errors are logged before the script stops.
                           Probable fix for "Argument types do not match" in 6.3 (sites and virtual
                           directories) and 9.3 (task sequence steps) in PowerShell 7: @() around a
                           List[object] variable replaced by ToArray().
    1.3.0.0 - 2026-12-10 - Options window (WPF) at start, filled in from the settings ($ShowUI). Word export
                           (.docx written with Open XML, Microsoft Word not needed) with cover page, table of
                           contents, repeating table headers and page numbers. PDF export printed from the
                           HTML report with Microsoft Edge or Google Chrome, with Microsoft Word as a fallback.
                           Landscape print layout ($PaperSize). JSON export optional ($ExportJson). Prepared
                           by on the report cover ($PreparedBy).
    1.4.0.0 - 2026-12-10 - Renamed to DocumentDeployR.ps1. Secrets are always redacted, $MaskSecrets is removed:
                           private keys, registration hashes, the DeployR client passcode, license keys,
                           passwords, client secrets, API keys and access tokens are replaced by "(redacted)"
                           instead of showing the last four characters. Binary registry values are no longer
                           exported. Task sequence step settings, step definition options and validators are
                           no longer read from the DeployR database (they can contain domain join and other
                           passwords).
    1.4.1.0 - 2026-12-10 - Made for the community: references to a specific consulting deliverable removed from
                           the report, the Word document and the comments.
    1.5.0.0 - 2026-12-10 - One report per run, in the format chosen in $ReportFormat (HTML, Word or PDF), HTML is
                           the default. A drop-down in the options window. $ExportWord and $ExportPdf are removed.
                           The HTML report is written instead when the chosen format can not be created.
    1.5.1.0 - 2026-12-10 - The HTML report is only built when it is used (HTML report, PDF printed by a browser,
                           or the fallback), not for the Word report.
    1.6.0.0 - 2026-12-10 - The report is no longer opened when done ($OpenReport removed). The console shows where
                           it is saved, and with the options window, a completion window shows the paths with an
                           Open folder button (Explorer, report selected).
    1.6.1.0 - 2026-12-10 - 9.3: steps in a group are now placed under their task sequence (only the top level
                           steps have the task sequence version ID), and sorted by OrderNum. IIS MIME check warns
                           only for missing types the published Remoteinstall folder has files of. The console
                           lists the warnings, and the console and completion window say where the details are.
    1.7.0.0 - 2026-12-10 - Dark theme for the options and completion windows: cards with rounded corners, rounded
                           text boxes, drop-downs and buttons, blue check boxes and primary button, dark tooltips,
                           and a dark title bar on Windows 11 and Windows Server 2025.
    1.7.1.0 - 2026-12-10 - Collected by in the report, and the author of the Word report, come from the Prepared by
                           field (empty when not filled in) instead of the account running the script.
    1.7.2.0 - 2026-12-10 - The windows, console and report version line use the DocumentDeployR name. Text in the
                           text boxes lines up with the drop-down text.
#>

#--------------------------------
# Settings, edit these to match your environment
#--------------------------------

# Show the options window when the script starts. The window is filled in from the settings below.
# Set to $false to run with these settings only, for example in a remote session or on Server Core
$ShowUI = $true

# Customer name, shown in the report header
$CustomerName = "CUSTOMER"

# Prepared by, shown on the report cover (for example your name and company). Leave empty to leave it out
$PreparedBy = ""

# Report format: HTML, Word or PDF. One report is written, in this format.
# Word: written directly as a .docx file, Microsoft Word is not needed.
# PDF: printed with Microsoft Edge or Google Chrome (headless), or saved with Microsoft Word when no browser is found.
# When the chosen format can not be created, the HTML report is written instead
$ReportFormat = "HTML"

# Also export the collected data as JSON, for use in other tools
$ExportJson = $true

# Paper size for the Word and PDF reports (Letter or A4). The pages are landscape so the wide tables fit
$PaperSize = "Letter"

# Output folder (a time stamped subfolder and a zip file are created per run)
$OutputRoot = "$env:USERPROFILE\Downloads\DeployR_Documentation"

# Measure folder sizes in the storage layout and content sections (can take a few minutes on a large content store)
$MeasureFolderSizes = $true

# List .wim, .esd, .iso and .vhdx files in the DeployR content store (operating system images and generated boot images)
$ListImageFiles = $true

# Query the local SQL Server instances (databases, file locations, role members, last backups)
$QuerySQL = $true

# List the tables and row counts of the DeployR database (helps when documenting content and task sequences)
$ListDeployRDatabaseTables = $true

# Read content items, boot images, task sequences and their steps from the DeployR database (SQL Server only)
$DocumentDeployRObjects = $true

# Include the built-in DeployR objects (IDs starting with 00000000-0000-0000) in section 9. They are the same in every installation
$IncludeBuiltInObjects = $false

# Write the tables and columns of the DeployR database to DeployR_Database_Schema.csv in the output folder
$ExportDeployRSchema = $true

# DeployR database tables documented in section 9
$DeployRObjectTables = @(
    "ContentItems"
    "ContentItemVersions"
    "BootImages"
    "TaskSequences"
    "TaskSequenceVersions"
    "TaskSequenceSteps"
    "StepDefinitions"
    "StepDefinitionVersions"
    "TaskSequenceRuns"
)

# DeployR database columns left out of section 9 (secrets, scripts, large JSON blobs, and step settings and options,
# which can contain domain join and other passwords). Secrets are never read, whatever this pattern says
$DeployRExcludeColumnPattern = '(?i)password|secret|privatekey|passcode|token|hash|script|json|blob|^data$|^content$|^settings$|^options$|^validators$'

# Longest text shown per database column, in characters
$MaxColumnLength = 150

# Most task sequence runs listed (useful evidence of tested deployments)
$MaxTaskSequenceRuns = 25

# sqlite3.exe, only used to list the tables when DeployR uses SQLite (leave as is if not available)
$SQLite3Path = "E:\2Pint_Maintenance\Tools\sqlite3.exe"

# Query the StifleR API for infrastructure services (uses the credentials of the account running the script)
$QueryStifleRApi = $true

# Read the DeployR app registration from Entra ID (requires the Graph PowerShell Module and an interactive sign-in)
$GatherEntraAppPermissions = $false

# DeployR app registration Application (client) ID. Leave empty to read it from the DeployR registry settings
$EntraAppId = ""

# Create a zip of the output folder
$CreateZip = $true

# Write a log file (CMTrace format) to the output folder. It is included in the zip
$WriteLog = $true

# Log extra detail for troubleshooting the script itself: every SQL query with its row count and column types,
# columns left out of section 9, tables added to the report, and .NET stack traces for errors
$VerboseLogging = $false

# Additional folders to document in the storage layout (set to @() for none)
# Folders used on this server for setup media and deployment sources
$AdditionalPaths = @(
    "D:\Setup"
    "D:\Sources"
)

# Registry locations
$TwoPintRegistryRoot = "HKLM:\SOFTWARE\2Pint Software"
$DeployRSettingsKey = "HKLM:\SOFTWARE\2Pint Software\DeployR\GeneralSettings"
$StifleRSettingsKey = "HKLM:\SOFTWARE\2Pint Software\StifleR\Server\GeneralSettings"
$DashboardKey = "HKLM:\SOFTWARE\2Pint Software\StifleR\Dashboard"

# Service names and executables
$DeployRServiceName = "DeployRService" # Display name: 2Pint Software DeployR Service
$StifleRServiceName = "StifleRServer"  # Display name: 2Pint Software StifleR Server
$iPXEWSServiceNames = @("iPXEWS")
$iPXEWSExeNames = @("TwoPint.iPXEAnywhere.Service.exe", "iPXEAnywhere.Service.exe")
$iPXEWSDefaultInstallDir = "C:\Program Files\2Pint Software\iPXE AnywhereWS"
$TwoPXEServiceNames = @("2PXE")
$TwoPXEExeNames = @("TwoPint.TwoPxe.Service.exe", "2Pint.2PXE.Service.exe")
$TwoPXEDefaultInstallDir = "C:\Program Files\2Pint Software\2PXE"
$TwoPXERemoteInstallPath = "$env:ProgramData\2Pint Software\2PXE\Remoteinstall"

# StifleR dashboard configuration file
$DashboardServerJson = "C:\Program Files\2Pint Software\StifleR Dashboards\Dashboard Files\assets\config\server.json"

# StifleR database path values in the StifleR GeneralSettings registry key
$StifleRDatabaseValues = @(
    "MainDatabasePath"
    "HistoryDatabasePath"
    "NewLocationDatabasePath"
    "LocationDatabasePath"
)

# Ports to document (the ports used by the 2Pint products)
# The DeployR port is read from the DeployR registry, and the SQL Server ports from the SQL registry, so they are not listed here
$ServicePorts = @(
    [PSCustomObject]@{ Service = "iPXE Anywhere Web Service"; Port = 8051; Protocol = "TCP"; Purpose = "Referenced by the 2PXE service for automation and device approval" }
    [PSCustomObject]@{ Service = "iPXE Anywhere admin port"; Port = 8052; Protocol = "TCP"; Purpose = "Administrative endpoint, local use" }
    [PSCustomObject]@{ Service = "2PXE HTTPS"; Port = 8050; Protocol = "TCP"; Purpose = "Client to server boot traffic" }
    [PSCustomObject]@{ Service = "2PXE HTTP"; Port = 8049; Protocol = "TCP"; Purpose = "Client to server boot traffic" }
    [PSCustomObject]@{ Service = "2PXE TFTP"; Port = 69; Protocol = "UDP"; Purpose = "Initial network boot file transfer" }
    [PSCustomObject]@{ Service = "2PXE PXE (ProxyDHCP)"; Port = 4011; Protocol = "UDP"; Purpose = "PXE boot requests" }
    [PSCustomObject]@{ Service = "IIS HTTP"; Port = 80; Protocol = "TCP"; Purpose = "Publishes the Remoteinstall boot content" }
    [PSCustomObject]@{ Service = "IIS HTTPS"; Port = 443; Protocol = "TCP"; Purpose = "Publishes the Remoteinstall boot content over HTTPS" }
    [PSCustomObject]@{ Service = "StifleR dashboard and API"; Port = 9000; Protocol = "TCP"; Purpose = "Management interface and StifleR API target" }
    [PSCustomObject]@{ Service = "StifleR client SignalR"; Port = 1414; Protocol = "TCP"; Purpose = "Client to server reporting and remote tools channel" }
    [PSCustomObject]@{ Service = "StifleR client SignalR"; Port = 1414; Protocol = "UDP"; Purpose = "Client to server reporting" }
    [PSCustomObject]@{ Service = "ActionHub"; Port = 1415; Protocol = "TCP"; Purpose = "Remote tools transport" }
    [PSCustomObject]@{ Service = "SQL Server Browser"; Port = 1434; Protocol = "UDP"; Purpose = "Named instance resolution" }
)

# Windows features the DeployR server build uses
$RequiredFeatures = @(
    "BranchCache"
    "Web-Server"
    "Web-Http-Errors"
    "Web-Static-Content"
    "Web-Digest-Auth"
    "Web-Windows-Auth"
    "Web-Mgmt-Console"
)

# File extensions IIS needs a MIME type for to publish the boot files
$BootMimeExtensions = @(".", ".bcd", ".bin", ".com", ".efi", ".img", ".ipxe", ".iso", ".kpxe", ".n12", ".pxe", ".sdi", ".ttf", ".wim")

# Event log name patterns for the 2Pint services
$EventLogPatterns = @("*2Pint*", "*TwoPint*", "*2PXE*", "*iPXE*", "*StifleR*", "*DeployR*")

# Value names that are always redacted (license keys, private keys, registration hashes, passcodes, passwords,
# client secrets, API keys, access tokens and credentials). Add to the pattern if needed, do not remove from it
$SecretValueNamePattern = '(?i)licen[cs]e|password|passwd|pwd|passcode|secret|apikey|api_key|accesskey|token|privatekey|registrationhash|credential'

# Leave out the client-side deployment state DeployR writes when a computer is deployed with DeployR.
# On a DeployR server that was itself deployed with DeployR, these values describe that deployment, not the server
$ExcludeClientStateRegistry = $true
$ClientStateRegistry = @(
    [PSCustomObject]@{ Key = "HKLM\SOFTWARE\2Pint Software\DeployR"; Name = "Progress" }
    [PSCustomObject]@{ Key = "HKLM\SOFTWARE\2Pint Software\DeployR"; Name = "StepResults" }
    [PSCustomObject]@{ Key = "HKLM\SOFTWARE\2Pint Software\DeployR"; Name = "ReturnCode" }
    [PSCustomObject]@{ Key = "HKLM\SOFTWARE\2Pint Software\DeployR\DownloadJobs"; Name = "*" }
)

# Certificate expiry warning, in days
$CertificateWarningDays = 60

# Warning when the newest installed Windows update is older than this, in days
$UpdateAgeWarningDays = 45

#--------------------------------
# Functions
#--------------------------------

function Write-Log {
    # Writes a line to the log file in CMTrace format. Type: 1 = Information, 2 = Warning, 3 = Error
    param(
        [string]$Message,
        [ValidateSet(1, 2, 3)]
        [int]$Type = 1,
        [string]$Component = "",
        [switch]$VerboseOnly
    )
    if (-not $WriteLog -or -not $script:LogFile) { return }
    if ($VerboseOnly -and -not $VerboseLogging) { return }
    if (-not $Component) { $Component = $script:LogComponent }
    if (-not $Component) { $Component = "Main" }
    $Now = Get-Date
    $Time = $Now.ToString("HH:mm:ss.fff") + $script:LogTimeZoneBias
    $Date = $Now.ToString("MM-dd-yyyy")
    $Line = "<![LOG[$Message]LOG]!><time=""$Time"" date=""$Date"" component=""$Component"" context="""" type=""$Type"" thread=""$PID"" file="""">"
    try { [System.IO.File]::AppendAllText($script:LogFile, $Line + [Environment]::NewLine, $script:LogEncoding) }
    catch { Write-Host "  Could not write to the log file $($script:LogFile): $($_.Exception.Message)" -ForegroundColor Yellow }
}

function Write-ErrorLog {
    # Writes the full details of an error record to the log: exception types and messages (including inner
    # exceptions), the failing statement, the command, the target object type and the script stack trace
    param($ErrorRecord)
    if (-not $ErrorRecord) { return }
    $Lines = New-Object System.Collections.Generic.List[string]
    $Lines.Add("Error: $($ErrorRecord.Exception.Message)")
    $Exception = $ErrorRecord.Exception
    $Depth = 0
    while ($Exception -and $Depth -lt 6) {
        $Lines.Add("  Exception: $($Exception.GetType().FullName): $($Exception.Message)")
        $Exception = $Exception.InnerException
        $Depth++
    }
    $Info = $ErrorRecord.InvocationInfo
    if ($Info) {
        $Lines.Add("  Script line $($Info.ScriptLineNumber), column $($Info.OffsetInLine): $("$($Info.Line)".Trim())")
        if ($Info.MyCommand) { $Lines.Add("  Command: $($Info.MyCommand)") }
    }
    $Lines.Add("  Category: $($ErrorRecord.CategoryInfo)")
    $Lines.Add("  FullyQualifiedErrorId: $($ErrorRecord.FullyQualifiedErrorId)")
    if ($null -ne $ErrorRecord.TargetObject) { $Lines.Add("  Target object type: $($ErrorRecord.TargetObject.GetType().FullName)") }
    if ($ErrorRecord.ScriptStackTrace) {
        $Lines.Add("  Script stack trace:")
        foreach ($StackLine in ($ErrorRecord.ScriptStackTrace -split "`r?`n")) { $Lines.Add("    $StackLine") }
    }
    if ($VerboseLogging -and $ErrorRecord.Exception.StackTrace) {
        $Lines.Add("  .NET stack trace:")
        foreach ($StackLine in ($ErrorRecord.Exception.StackTrace -split "`r?`n")) { $Lines.Add("    $($StackLine.Trim())") }
    }
    Write-Log -Message ($Lines -join [Environment]::NewLine) -Type 3
}

function Complete-Step {
    # Logs the duration of the current section
    if ($script:StepTimer) {
        $script:StepTimer.Stop()
        Write-Log "Finished: $($script:CurrentStep) ($([math]::Round($script:StepTimer.Elapsed.TotalSeconds, 1)) seconds)"
        $script:StepTimer = $null
    }
}

function Write-Step {
    # Starts a new section: console header, log component (the section number) and section timer
    param([string]$Message, [string]$Component = "")
    Complete-Step
    if (-not $Component) { $Component = ($Message -split ' ')[0].TrimEnd('.') }
    $script:LogComponent = $Component
    $script:CurrentStep = $Message
    $script:StepTimer = [System.Diagnostics.Stopwatch]::StartNew()
    Write-Host ""
    Write-Host $Message -ForegroundColor Cyan
    Write-Log "Starting: $Message"
}

function Add-Issue {
    # Something that could not be collected, listed at the end of the report
    param([string]$Area, [string]$Message)
    $Issues.Add([PSCustomObject]@{ Area = $Area; Message = $Message })
    Write-Host "  [$Area] $Message" -ForegroundColor Yellow
    Write-Log -Message "Not collected [$Area]: $Message" -Type 2
}

function Add-Finding {
    # A check result, listed in the summary at the start of the report
    param(
        [string]$Area,
        [string]$Check,
        [ValidateSet("OK", "Warning", "Info")]
        [string]$Status,
        [string]$Detail
    )
    $Findings.Add([PSCustomObject]@{ Status = $Status; Area = $Area; Check = $Check; Detail = $Detail })
    $LogType = 1
    if ($Status -eq "Warning") { $LogType = 2 }
    Write-Log -Message "Check [$Area] $($Status): $Check. $Detail" -Type $LogType
}

function Format-Value {
    param($Value)
    if ($null -eq $Value) { return "" }
    if ($Value -is [datetime]) { return $Value.ToString("yyyy-MM-dd HH:mm") }
    if ($Value -is [array]) { return (@($Value | ForEach-Object { "$_" }) -join "; ") }
    return "$Value"
}

function Add-Block {
    # Adds a table to a report section. Data is a list of objects, or an ordered hashtable of Setting = Value
    param([string]$Section, [string]$Title, $Data, [string]$Note = "")
    if ($Data -is [System.Collections.IDictionary]) {
        $Rows = @(foreach ($Key in $Data.Keys) { [PSCustomObject]@{ Setting = $Key; Value = (Format-Value $Data[$Key]) } })
    }
    else {
        $Rows = @($Data | Where-Object { $null -ne $_ })
    }
    $Report[$Section].Add([PSCustomObject]@{ Title = $Title; Note = $Note; Data = $Rows })
    Write-Log -VerboseOnly -Message "Report table added to section $($Section): $Title ($($Rows.Count) row(s))"
}

function Hide-ConnectionStringSecret {
    # Returns a database connection string with the value of Password= / Pwd= replaced by (redacted)
    param([string]$ConnectionString)
    if ([string]::IsNullOrEmpty($ConnectionString)) { return $ConnectionString }
    $QuotedOrPlain = '("[^"]*"|' + "'[^']*'" + '|[^;]*)'
    return [regex]::Replace($ConnectionString, '(?i)(\b(?:password|pwd)\s*=\s*)' + $QuotedOrPlain, '${1}(redacted)')
}

function Protect-Value {
    # Secrets are never exported, and this can not be turned off. A value whose name matches $SecretValueNamePattern
    # is replaced by "(redacted)", and a password in a connection string by (redacted). Empty values stay empty,
    # so the report still shows when a license key or passcode is not set
    param([string]$Name, [string]$Value)
    if ([string]::IsNullOrEmpty($Value)) { return $Value }
    if ($Value -match '(?i)(password|passwd|pwd)\s*=') { return (Hide-ConnectionStringSecret $Value) }
    if ($Name -match $SecretValueNamePattern -and $Name -notmatch '(?i)thumbprint|expir|type|path|url|count|date') { return "(redacted)" }
    return (Protect-Text $Value)
}

function Protect-Text {
    # Free text (command lines, script lines, scheduled task actions, setting values) is redacted completely when
    # it passes a secret, for example PASSWORD=..., -Passcode ..., /p:..., /user:... (net use) or $Token = ...
    param([string]$Text)
    if ([string]::IsNullOrEmpty($Text)) { return $Text }
    $SecretWords = 'licen[cs]e\s*key|password|passwd|pwd|passcode|secret|apikey|api_key|accesskey|token|privatekey|credential'
    if ($Text -match "(?i)($SecretWords)\s*[=:]" -or $Text -match "(?i)(^|\s)[-/]($SecretWords)\b" -or $Text -match '(?i)(^|\s)/(p|user):') {
        return "(redacted, contains a secret)"
    }
    return $Text
}

function ConvertTo-Thumbprint {
    # Returns a normalized 40 character thumbprint, or $null if the value is not a thumbprint
    param([string]$Value)
    if ([string]::IsNullOrWhiteSpace($Value)) { return $null }
    $Thumbprint = ($Value -replace '[^0-9A-Fa-f]', '').ToUpperInvariant()
    if ($Thumbprint.Length -eq 40) { return $Thumbprint }
    return $null
}

function Get-InstalledApps {
    $Paths = @(
        "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\*"
        "HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall\*"
    )
    Get-ItemProperty -Path $Paths -ErrorAction SilentlyContinue |
        Where-Object { $_.DisplayName -and $_.UninstallString } |
        Select-Object DisplayName, DisplayVersion, Publisher, InstallDate, InstallLocation
}

function Get-ExePathFromServicePath {
    param([string]$PathName)
    if ($PathName -match '^\s*"?(?<Path>[^"]+?\.exe)') { return $Matches.Path }
    return $null
}

function Get-FileVersionString {
    param([string]$Path)
    try {
        $VersionInfo = (Get-Item -LiteralPath $Path -ErrorAction Stop).VersionInfo
        return "{0}.{1}.{2}.{3}" -f $VersionInfo.FileMajorPart, $VersionInfo.FileMinorPart, $VersionInfo.FileBuildPart, $VersionInfo.FilePrivatePart
    }
    catch {
        Write-Log -VerboseOnly -Message "Could not read the file version of $($Path): $($_.Exception.Message)" -Type 2
        return ""
    }
}

function ConvertTo-ServiceRow {
    param($Service)
    $Exe = Get-ExePathFromServicePath $Service.PathName
    $StartType = switch ($Service.StartMode) {
        "Auto"     { if ($Service.DelayedAutoStart) { "Automatic (Delayed Start)" } else { "Automatic" } }
        "Manual"   { "Manual" }
        "Disabled" { "Disabled" }
        default    { "$($Service.StartMode)" }
    }
    [PSCustomObject]@{
        Name        = $Service.Name
        DisplayName = $Service.DisplayName
        State       = $Service.State
        StartType   = $StartType
        Account     = $Service.StartName
        Executable  = $Exe
        FileVersion = $(if ($Exe) { Get-FileVersionString $Exe } else { "" })
    }
}

function Find-ProductService {
    # Finds a service by name first, then by the executable it runs
    param([string[]]$ServiceNames, [string[]]$ExeNames)
    foreach ($Name in $ServiceNames) {
        $Service = $AllServices | Where-Object { $_.Name -eq $Name } | Select-Object -First 1
        if ($Service) { return $Service }
    }
    foreach ($ExeName in $ExeNames) {
        $Service = $AllServices | Where-Object { $_.PathName -like "*\$ExeName*" } | Select-Object -First 1
        if ($Service) { return $Service }
    }
    return $null
}

function Get-RegistryTree {
    # Returns every value under a registry key and its subkeys. Secrets are redacted, binary values are not exported
    param([string]$Path)
    $Results = New-Object System.Collections.Generic.List[object]
    if (-not (Test-Path -Path $Path)) { return $Results }
    $Keys = @(Get-Item -Path $Path) + @(Get-ChildItem -Path $Path -Recurse -ErrorAction SilentlyContinue)
    foreach ($Key in $Keys) {
        $KeyName = $Key.Name -replace '^HKEY_LOCAL_MACHINE', 'HKLM'
        foreach ($ValueName in $Key.GetValueNames()) {
            $Kind = $Key.GetValueKind($ValueName)
            $Raw = $Key.GetValue($ValueName, $null, 'DoNotExpandEnvironmentNames')
            switch ($Kind) {
                "MultiString" { $Value = (@($Raw) -join "; ") }
                "Binary" { $Value = "(binary, $($Raw.Length) bytes, not exported)" }
                default { $Value = "$Raw" }
            }
            $Results.Add([PSCustomObject]@{
                Key   = $KeyName
                Name  = $(if ($ValueName) { $ValueName } else { "(Default)" })
                Type  = "$Kind"
                Value = (Protect-Value -Name $ValueName -Value $Value)
            })
        }
    }
    return $Results
}

function Add-RegistryBlocks {
    # Adds one table per registry key that matches the patterns, and marks the keys as covered
    param([string]$Section, [string[]]$KeyPatterns, [string]$Note = "")
    $Matching = @($RegistryDump | Where-Object {
        $Key = $_.Key
        @($KeyPatterns | Where-Object { $Key -like $_ }).Count -gt 0
    })
    if ($Matching.Count -eq 0) {
        Add-Block -Section $Section -Title "Registry values" -Data @() -Note "No registry values found under $($KeyPatterns -join ', ')"
        return
    }
    foreach ($Group in ($Matching | Group-Object -Property Key)) {
        Add-Block -Section $Section -Title "Registry: $($Group.Name)" -Data ($Group.Group | Select-Object Name, Type, Value) -Note $Note
        $Note = ""
    }
    foreach ($Row in $Matching) { [void]$CoveredRegistryKeys.Add($Row.Key) }
}

function Get-AppSettings {
    # Returns the appSettings and connectionStrings of a .NET config file, secrets redacted
    param([string]$ConfigFile)
    $Rows = New-Object System.Collections.Generic.List[object]
    [xml]$Xml = Get-Content -LiteralPath $ConfigFile -Raw -ErrorAction Stop
    foreach ($Add in @($Xml.configuration.appSettings.add)) {
        if ($Add -and $Add.key) {
            $Rows.Add([PSCustomObject]@{ Section = "appSettings"; Setting = $Add.key; Value = (Protect-Value -Name $Add.key -Value $Add.value) })
        }
    }
    foreach ($Add in @($Xml.configuration.connectionStrings.add)) {
        if ($Add -and $Add.name) {
            $Rows.Add([PSCustomObject]@{ Section = "connectionStrings"; Setting = $Add.name; Value = (Protect-Value -Name "ConnectionString" -Value $Add.connectionString) })
        }
    }
    return $Rows
}

function Get-SslCertBindings {
    # Parses netsh http show sslcert (English output)
    $Bindings = New-Object System.Collections.Generic.List[object]
    $Current = $null
    foreach ($Line in @(& netsh.exe http show sslcert)) {
        if ($Line -match '^\s*(IP:port|Hostname:port|Central Certificate Store)\s*:\s*(.+)$') {
            if ($Current) { $Bindings.Add([PSCustomObject]$Current) }
            $Current = [ordered]@{ Binding = $Matches[2].Trim(); BindingType = $Matches[1]; CertificateHash = ""; CertificateStore = ""; ApplicationId = "" }
        }
        elseif ($Current -and $Line -match '^\s*Certificate Hash\s*:\s*(.+)$') { $Current.CertificateHash = $Matches[1].Trim().ToUpperInvariant() }
        elseif ($Current -and $Line -match '^\s*Certificate Store Name\s*:\s*(.+)$') { $Current.CertificateStore = $Matches[1].Trim() }
        elseif ($Current -and $Line -match '^\s*Application ID\s*:\s*(.+)$') { $Current.ApplicationId = $Matches[1].Trim() }
    }
    if ($Current) { $Bindings.Add([PSCustomObject]$Current) }
    return $Bindings
}

function Get-CertificateDetails {
    param([string]$Thumbprint)
    foreach ($Store in @("My", "WebHosting", "Root", "CA")) {
        $Cert = Get-Item -Path "Cert:\LocalMachine\$Store\$Thumbprint" -ErrorAction SilentlyContinue
        if ($Cert) {
            $San = @($Cert.Extensions | Where-Object { $_.Oid.Value -eq "2.5.29.17" } | ForEach-Object { $_.Format($false) }) -join ", "
            $Eku = @($Cert.Extensions | Where-Object { $_.Oid.Value -eq "2.5.29.37" } | ForEach-Object { $_.Format($false) }) -join ", "
            return [PSCustomObject]@{
                Thumbprint              = $Thumbprint
                Store                   = "LocalMachine\$Store"
                Subject                 = $Cert.Subject
                SubjectAlternativeNames = $San
                Issuer                  = $Cert.Issuer
                ValidFrom               = $Cert.NotBefore.ToString("yyyy-MM-dd")
                ValidTo                 = $Cert.NotAfter.ToString("yyyy-MM-dd")
                DaysLeft                = [int][math]::Floor(($Cert.NotAfter - (Get-Date)).TotalDays)
                HasPrivateKey           = $Cert.HasPrivateKey
                EnhancedKeyUsage        = $Eku
            }
        }
    }
    return [PSCustomObject]@{
        Thumbprint = $Thumbprint; Store = "Not found"; Subject = ""; SubjectAlternativeNames = ""; Issuer = ""
        ValidFrom = ""; ValidTo = ""; DaysLeft = ""; HasPrivateKey = ""; EnhancedKeyUsage = ""
    }
}

function Get-FolderStats {
    # Size in GB and file count of a folder, cached per path
    param([string]$Path)
    if ($FolderStatsCache.ContainsKey($Path)) { return $FolderStatsCache[$Path] }
    $Stats = [PSCustomObject]@{ SizeGB = ""; Files = "" }
    if ($MeasureFolderSizes -and (Test-Path -LiteralPath $Path -PathType Container)) {
        $Measure = Get-ChildItem -LiteralPath $Path -Recurse -File -Force -ErrorAction SilentlyContinue | Measure-Object -Property Length -Sum
        $Sum = 0
        if ($Measure.Sum) { $Sum = $Measure.Sum }
        $Stats = [PSCustomObject]@{ SizeGB = [math]::Round($Sum / 1GB, 2); Files = $Measure.Count }
    }
    $FolderStatsCache[$Path] = $Stats
    return $Stats
}

function Test-FirewallPortSpec {
    # True when a firewall rule's port list names the port: alone, in a list or in a range. "Any" does not count
    param($Spec, [int]$Port)
    foreach ($Item in @($Spec)) {
        $Text = "$Item".Trim()
        if ($Text -match '^\d+$' -and [int]$Text -eq $Port) { return $true }
        if ($Text -match '^(\d+)-(\d+)$' -and $Port -ge [int]$Matches[1] -and $Port -le [int]$Matches[2]) { return $true }
    }
    return $false
}

function Get-SqlConnectionString {
    param([string]$Server, [string]$Database = "master")
    return "Server=$Server;Database=$Database;Integrated Security=True;Connection Timeout=10;"
}

function Invoke-SqlQuery {
    # Runs a read-only query and returns the rows as objects
    param([string]$ConnectionString, [string]$Query)
    $Timer = [System.Diagnostics.Stopwatch]::StartNew()
    Write-Log -VerboseOnly -Message "SQL query ($(Hide-ConnectionStringSecret $ConnectionString)):$([Environment]::NewLine)$($Query.Trim())"
    $Connection = New-Object System.Data.SqlClient.SqlConnection($ConnectionString)
    try {
        $Connection.Open()
        $Command = $Connection.CreateCommand()
        $Command.CommandText = $Query
        $Command.CommandTimeout = 120
        $Reader = $Command.ExecuteReader()
        $Table = New-Object System.Data.DataTable
        $Table.Load($Reader)
        $Reader.Close()
        if ($VerboseLogging) {
            $ColumnTypes = New-Object System.Collections.Generic.List[string]
            foreach ($Column in $Table.Columns) { $ColumnTypes.Add("$($Column.ColumnName) ($($Column.DataType.Name))") }
            Write-Log -VerboseOnly -Message "SQL query returned $($Table.Rows.Count) row(s) in $($Timer.ElapsedMilliseconds) ms. Columns: $($ColumnTypes -join ', ')"
        }
        foreach ($Row in $Table.Rows) {
            $Object = [ordered]@{}
            foreach ($Column in $Table.Columns) {
                $Value = $Row[$Column.ColumnName]
                if ($Value -is [System.DBNull]) { $Value = $null }
                elseif ($Value -is [datetime]) { $Value = $Value.ToString("yyyy-MM-dd HH:mm") }
                $Object[$Column.ColumnName] = $Value
            }
            [PSCustomObject]$Object
        }
    }
    finally {
        $Connection.Dispose()
    }
}

function ConvertTo-FlatObject {
    # Keeps only the simple (string, number, bool, date) properties of an object returned by a REST API
    param($InputObject)
    $Object = [ordered]@{}
    foreach ($Property in $InputObject.PSObject.Properties) {
        $Value = $Property.Value
        if ($Value -is [string]) { $Object[$Property.Name] = (Protect-Value -Name $Property.Name -Value $Value) }
        elseif ($null -eq $Value -or $Value -is [ValueType]) { $Object[$Property.Name] = $Value }
    }
    return [PSCustomObject]$Object
}

function Get-ErrorText {
    # Error message with the script line it came from, so a failed section can be traced
    param($ErrorRecord)
    # The full error is written to the log, the report gets the message and line number
    Write-ErrorLog $ErrorRecord
    $Line = $ErrorRecord.InvocationInfo.ScriptLineNumber
    if ($Line) { return "$($ErrorRecord.Exception.Message) (script line $Line)" }
    return "$($ErrorRecord.Exception.Message)"
}

function Test-ClientStateRegistry {
    # True when a registry row is client-side deployment state (see $ClientStateRegistry)
    param($Row)
    foreach ($Entry in $ClientStateRegistry) {
        if ($Row.Key -like $Entry.Key -and $Row.Name -like $Entry.Name) { return $true }
    }
    return $false
}

function Get-IisBindingCertificate {
    # Returns the HTTP.sys certificate hash for an IIS https binding (bindingInformation is IP:port:hostname)
    param([string]$BindingInformation)
    $Parts = "$BindingInformation" -split ':'
    if ($Parts.Count -lt 2) { return "" }
    $Ip = $Parts[0]
    if ($Ip -eq '*' -or $Ip -eq '') { $Ip = "0.0.0.0" }
    $Lookups = New-Object System.Collections.Generic.List[string]
    if ($Parts.Count -ge 3 -and $Parts[2]) { $Lookups.Add("$($Parts[2]):$($Parts[1])") }
    $Lookups.Add("$($Ip):$($Parts[1])")
    foreach ($Lookup in $Lookups) {
        foreach ($SslBinding in $SslBindings) {
            if ($SslBinding.Binding -eq $Lookup) { return $SslBinding.CertificateHash }
        }
    }
    return ""
}

function Find-Column {
    # Returns the first column name from the candidate list that exists (case insensitive), or $null
    param([string[]]$ColumnNames, [string[]]$Candidates)
    foreach ($Candidate in $Candidates) {
        foreach ($Name in $ColumnNames) {
            if ($Name -ieq $Candidate) { return $Name }
        }
    }
    return $null
}

function Read-DeployRTable {
    # Reads a DeployR database table. Binary columns and columns matching $DeployRExcludeColumnPattern are left out,
    # and text is cut at $MaxColumnLength characters. Returns the table name, the column names read, and the rows
    param([string]$ConnectionString, [string]$Schema, [string]$Table, [int]$MaxRows = 2000, [string]$NewestFirstPattern = "")
    $SafeSchema = $Schema.Replace("'", "''")
    $SafeTable = $Table.Replace("'", "''")
    $Columns = @(Invoke-SqlQuery -ConnectionString $ConnectionString -Query "SELECT COLUMN_NAME AS Name, DATA_TYPE AS DataType FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_SCHEMA = N'$SafeSchema' AND TABLE_NAME = N'$SafeTable' ORDER BY ORDINAL_POSITION")
    $SkipTypes = @("varbinary", "binary", "image", "timestamp", "rowversion", "xml", "geography", "geometry", "hierarchyid", "sql_variant")
    $TextTypes = @("nvarchar", "varchar", "nchar", "char", "ntext", "text")
    $SelectParts = New-Object System.Collections.Generic.List[string]
    $ColumnNames = New-Object System.Collections.Generic.List[string]
    $OrderBy = ""
    $Skipped = New-Object System.Collections.Generic.List[string]
    foreach ($Column in $Columns) {
        if ($SkipTypes -contains $Column.DataType) { $Skipped.Add("$($Column.Name) (type $($Column.DataType))"); continue }
        if ($Column.Name -match $DeployRExcludeColumnPattern) { $Skipped.Add("$($Column.Name) (`$DeployRExcludeColumnPattern)"); continue }
        $Quoted = "[" + $Column.Name.Replace("]", "]]") + "]"
        if ($TextTypes -contains $Column.DataType) { $SelectParts.Add("LEFT(CAST($Quoted AS nvarchar(max)), $MaxColumnLength) AS $Quoted") }
        else { $SelectParts.Add($Quoted) }
        $ColumnNames.Add($Column.Name)
        if ($NewestFirstPattern -and -not $OrderBy -and $Column.DataType -like "*date*" -and $Column.Name -match $NewestFirstPattern) { $OrderBy = " ORDER BY $Quoted DESC" }
    }
    if ($Skipped.Count -gt 0) { Write-Log -VerboseOnly -Message "Table $($Schema).$($Table): columns left out: $($Skipped -join ', ')" }
    $Rows = @()
    if ($SelectParts.Count -gt 0) {
        $From = "[" + $Schema.Replace("]", "]]") + "].[" + $Table.Replace("]", "]]") + "]"
        $Rows = @(Invoke-SqlQuery -ConnectionString $ConnectionString -Query "SELECT TOP ($MaxRows) $($SelectParts -join ', ') FROM $From$OrderBy")
    }
    else {
        Write-Log -Message "Table $($Schema).$($Table): no columns left to read after the exclusions" -Type 2
    }
    Write-Log -Message "Table $($Schema).$($Table): $($Rows.Count) row(s), $($ColumnNames.Count) column(s) read"
    return [PSCustomObject]@{ Table = $Table; ColumnNames = $ColumnNames.ToArray(); Rows = $Rows }
}

function Test-BuiltInId {
    # True for the IDs of the objects that ship with DeployR (00000000-0000-0000-...)
    param($Id)
    return ("$Id" -like "00000000-0000-0000-*")
}

function ConvertTo-ResolvedRow {
    # Copies a DeployR database row and adds the name of each referenced object after its ID column,
    # for example ContentItemId is followed by ContentItem. Uses the $NameMaps lookups built in section 9
    param($Row)
    $Object = [ordered]@{}
    foreach ($Property in $Row.PSObject.Properties) {
        # Command lines and other text from the database can pass a password, see Protect-Text
        if ($Property.Value -is [string]) { $Object[$Property.Name] = (Protect-Value -Name $Property.Name -Value $Property.Value) }
        else { $Object[$Property.Name] = $Property.Value }
        if ($Property.Name -match '^(?<Base>.+)Id$') {
            $Base = $Matches.Base
            $Map = $null
            foreach ($Candidate in @("$($Base)s", "$($Base)es", $Base)) {
                if ($null -eq $Map -and $NameMaps.ContainsKey($Candidate)) { $Map = $NameMaps[$Candidate] }
            }
            if ($null -ne $Map -and $null -ne $Property.Value -and -not $Object.Contains($Base)) {
                $Key = "$($Property.Value)"
                if ($Map.ContainsKey($Key)) { $Object[$Base] = $Map[$Key] }
            }
        }
    }
    return [PSCustomObject]$Object
}

function Get-SortedSteps {
    # Returns task sequence step rows sorted by the order column (numeric), or as stored when there is no order column
    param($Rows, [string]$OrderColumn)
    # Copied with foreach and ToArray(). Version 1.1 used @($Rows), which failed in PowerShell 7 with
    # "Argument types do not match" when $Rows is a List[object]
    $List = New-Object System.Collections.Generic.List[object]
    foreach ($Item in $Rows) { $List.Add($Item) }
    $Array = $List.ToArray()
    if (-not $OrderColumn) { return ,$Array }
    $Sorted = @($Array | Sort-Object -Property @{ Expression = {
        $Value = 0.0
        [void][double]::TryParse("$($_.$OrderColumn)", [ref]$Value)
        $Value
    } })
    return ,$Sorted
}

function Get-ThemeResources {
    # Window resources for the dark theme used by the options and completion windows: colors, rounded text boxes,
    # buttons (secondary by default, PrimaryButton for the main action), drop-downs, check boxes, tooltips and cards
    return @'
<Window.Resources>
<SolidColorBrush x:Key="TextBrush" Color="#E8ECF2"/>
<SolidColorBrush x:Key="MutedBrush" Color="#9AA5B5"/>
<SolidColorBrush x:Key="InputBrush" Color="#283244"/>
<SolidColorBrush x:Key="InputBorderBrush" Color="#3A475C"/>
<SolidColorBrush x:Key="AccentBrush" Color="#2C8CF0"/>
<Style TargetType="TextBlock"><Setter Property="Foreground" Value="{StaticResource TextBrush}"/></Style>
<Style x:Key="Label" TargetType="TextBlock"><Setter Property="Foreground" Value="{StaticResource MutedBrush}"/><Setter Property="FontSize" Value="12"/><Setter Property="Margin" Value="2,0,0,5"/></Style>
<Style x:Key="CardHeader" TargetType="TextBlock"><Setter Property="Foreground" Value="{StaticResource TextBrush}"/><Setter Property="FontSize" Value="14"/><Setter Property="FontWeight" Value="SemiBold"/><Setter Property="Margin" Value="0,0,0,12"/></Style>
<Style x:Key="Card" TargetType="Border"><Setter Property="Background" Value="#222B3A"/><Setter Property="BorderBrush" Value="#2F3A4C"/><Setter Property="BorderThickness" Value="1"/><Setter Property="CornerRadius" Value="12"/><Setter Property="Padding" Value="18,16"/></Style>
<Style TargetType="TextBox">
<Setter Property="Foreground" Value="{StaticResource TextBrush}"/><Setter Property="Background" Value="{StaticResource InputBrush}"/><Setter Property="BorderBrush" Value="{StaticResource InputBorderBrush}"/>
<Setter Property="BorderThickness" Value="1"/><Setter Property="Padding" Value="0"/><Setter Property="Height" Value="34"/><Setter Property="VerticalContentAlignment" Value="Center"/>
<Setter Property="CaretBrush" Value="{StaticResource TextBrush}"/><Setter Property="SelectionBrush" Value="{StaticResource AccentBrush}"/>
<Setter Property="Template"><Setter.Value><ControlTemplate TargetType="TextBox">
<Border x:Name="Bd" Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="{TemplateBinding BorderThickness}" CornerRadius="8">
<ScrollViewer x:Name="PART_ContentHost" Margin="{TemplateBinding Padding}" VerticalAlignment="{TemplateBinding VerticalContentAlignment}"/>
</Border>
<ControlTemplate.Triggers>
<Trigger Property="IsMouseOver" Value="True"><Setter TargetName="Bd" Property="BorderBrush" Value="#4A5B75"/></Trigger>
<Trigger Property="IsKeyboardFocused" Value="True"><Setter TargetName="Bd" Property="BorderBrush" Value="{StaticResource AccentBrush}"/></Trigger>
</ControlTemplate.Triggers>
</ControlTemplate></Setter.Value></Setter>
</Style>
<Style TargetType="Button">
<Setter Property="Foreground" Value="{StaticResource TextBrush}"/><Setter Property="Background" Value="#2E384A"/><Setter Property="BorderBrush" Value="{StaticResource InputBorderBrush}"/>
<Setter Property="BorderThickness" Value="1"/><Setter Property="Padding" Value="16,0"/><Setter Property="Height" Value="36"/><Setter Property="MinWidth" Value="96"/><Setter Property="Cursor" Value="Hand"/>
<Setter Property="Template"><Setter.Value><ControlTemplate TargetType="Button">
<Border x:Name="Bd" Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="{TemplateBinding BorderThickness}" CornerRadius="8">
<ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center" Margin="{TemplateBinding Padding}"/>
</Border>
<ControlTemplate.Triggers><Trigger Property="IsEnabled" Value="False"><Setter TargetName="Bd" Property="Opacity" Value="0.45"/></Trigger></ControlTemplate.Triggers>
</ControlTemplate></Setter.Value></Setter>
<Style.Triggers>
<Trigger Property="IsMouseOver" Value="True"><Setter Property="Background" Value="#38445A"/></Trigger>
<Trigger Property="IsPressed" Value="True"><Setter Property="Background" Value="#2A3343"/></Trigger>
</Style.Triggers>
</Style>
<Style x:Key="PrimaryButton" TargetType="Button" BasedOn="{StaticResource {x:Type Button}}">
<Setter Property="Foreground" Value="White"/><Setter Property="Background" Value="#1F80E8"/><Setter Property="BorderBrush" Value="#1F80E8"/>
<Style.Triggers>
<Trigger Property="IsMouseOver" Value="True"><Setter Property="Background" Value="#3990EE"/><Setter Property="BorderBrush" Value="#3990EE"/></Trigger>
<Trigger Property="IsPressed" Value="True"><Setter Property="Background" Value="#176CC7"/><Setter Property="BorderBrush" Value="#176CC7"/></Trigger>
</Style.Triggers>
</Style>
<Style TargetType="CheckBox">
<Setter Property="Foreground" Value="{StaticResource TextBrush}"/><Setter Property="Margin" Value="0,5"/><Setter Property="Cursor" Value="Hand"/>
<Setter Property="Template"><Setter.Value><ControlTemplate TargetType="CheckBox">
<Grid x:Name="Root" Background="Transparent">
<Grid.ColumnDefinitions><ColumnDefinition Width="Auto"/><ColumnDefinition Width="*"/></Grid.ColumnDefinitions>
<Border x:Name="Box" Width="18" Height="18" CornerRadius="5" Background="{StaticResource InputBrush}" BorderBrush="#4A5B75" BorderThickness="1" VerticalAlignment="Center">
<Path x:Name="Mark" Data="M 3.5,8.5 L 7,12 L 13,5" Stroke="White" StrokeThickness="2" StrokeStartLineCap="Round" StrokeEndLineCap="Round" StrokeLineJoin="Round" Visibility="Collapsed"/>
</Border>
<ContentPresenter Grid.Column="1" Margin="10,0,0,0" VerticalAlignment="Center"/>
</Grid>
<ControlTemplate.Triggers>
<Trigger Property="IsMouseOver" Value="True"><Setter TargetName="Box" Property="BorderBrush" Value="#6A7D99"/></Trigger>
<Trigger Property="IsChecked" Value="True"><Setter TargetName="Box" Property="Background" Value="{StaticResource AccentBrush}"/><Setter TargetName="Box" Property="BorderBrush" Value="{StaticResource AccentBrush}"/><Setter TargetName="Mark" Property="Visibility" Value="Visible"/></Trigger>
<Trigger Property="IsEnabled" Value="False"><Setter TargetName="Root" Property="Opacity" Value="0.4"/></Trigger>
</ControlTemplate.Triggers>
</ControlTemplate></Setter.Value></Setter>
</Style>
<Style TargetType="ComboBoxItem">
<Setter Property="Foreground" Value="{StaticResource TextBrush}"/><Setter Property="Padding" Value="10,6"/><Setter Property="Cursor" Value="Hand"/>
<Setter Property="Template"><Setter.Value><ControlTemplate TargetType="ComboBoxItem">
<Border x:Name="Bd" Background="Transparent" CornerRadius="6" Padding="{TemplateBinding Padding}"><ContentPresenter/></Border>
<ControlTemplate.Triggers>
<Trigger Property="IsHighlighted" Value="True"><Setter TargetName="Bd" Property="Background" Value="#34405A"/></Trigger>
<Trigger Property="IsSelected" Value="True"><Setter TargetName="Bd" Property="Background" Value="#2A4E7A"/></Trigger>
</ControlTemplate.Triggers>
</ControlTemplate></Setter.Value></Setter>
</Style>
<Style TargetType="ComboBox">
<Setter Property="Foreground" Value="{StaticResource TextBrush}"/><Setter Property="Height" Value="34"/><Setter Property="Cursor" Value="Hand"/>
<Setter Property="Template"><Setter.Value><ControlTemplate TargetType="ComboBox">
<Grid x:Name="Root">
<ToggleButton Focusable="False" ClickMode="Press" IsChecked="{Binding IsDropDownOpen, Mode=TwoWay, RelativeSource={RelativeSource TemplatedParent}}">
<ToggleButton.Template><ControlTemplate TargetType="ToggleButton">
<Border x:Name="Bd" Background="{StaticResource InputBrush}" BorderBrush="{StaticResource InputBorderBrush}" BorderThickness="1" CornerRadius="8">
<Path HorizontalAlignment="Right" VerticalAlignment="Center" Margin="0,0,14,0" Data="M 0,0 L 4.5,4.5 L 9,0" Stroke="#C3CBD6" StrokeThickness="1.6" StrokeStartLineCap="Round" StrokeEndLineCap="Round"/>
</Border>
<ControlTemplate.Triggers><Trigger Property="IsMouseOver" Value="True"><Setter TargetName="Bd" Property="BorderBrush" Value="#4A5B75"/></Trigger></ControlTemplate.Triggers>
</ControlTemplate></ToggleButton.Template>
</ToggleButton>
<ContentPresenter IsHitTestVisible="False" Margin="12,0,32,0" VerticalAlignment="Center" Content="{TemplateBinding SelectionBoxItem}" ContentTemplate="{TemplateBinding SelectionBoxItemTemplate}"/>
<Popup x:Name="PART_Popup" Placement="Bottom" IsOpen="{TemplateBinding IsDropDownOpen}" AllowsTransparency="True" Focusable="False" PopupAnimation="Fade">
<Border Background="#222B3A" BorderBrush="{StaticResource InputBorderBrush}" BorderThickness="1" CornerRadius="8" Padding="4" Margin="0,4,0,0" MinWidth="{TemplateBinding ActualWidth}">
<ScrollViewer MaxHeight="240" VerticalScrollBarVisibility="Auto"><ItemsPresenter/></ScrollViewer>
</Border>
</Popup>
</Grid>
<ControlTemplate.Triggers><Trigger Property="IsEnabled" Value="False"><Setter TargetName="Root" Property="Opacity" Value="0.4"/></Trigger></ControlTemplate.Triggers>
</ControlTemplate></Setter.Value></Setter>
</Style>
<Style TargetType="ToolTip">
<Setter Property="Foreground" Value="{StaticResource TextBrush}"/><Setter Property="MaxWidth" Value="380"/>
<Setter Property="Template"><Setter.Value><ControlTemplate TargetType="ToolTip">
<Border Background="#2E384A" BorderBrush="{StaticResource InputBorderBrush}" BorderThickness="1" CornerRadius="6" Padding="10,7">
<ContentPresenter><ContentPresenter.Resources><Style TargetType="TextBlock"><Setter Property="TextWrapping" Value="Wrap"/><Setter Property="Foreground" Value="#E8ECF2"/></Style></ContentPresenter.Resources></ContentPresenter>
</Border>
</ControlTemplate></Setter.Value></Setter>
</Style>
</Window.Resources>
'@
}

function Set-DarkTitleBar {
    # Dark title bar (Windows 10 20H1 and later) in the window background color (Windows 11 and Windows Server 2025).
    # Older versions keep the normal title bar
    param($Window)
    try {
        $DwmType = "DeployRDocumentation.Dwm" -as [type]
        if (-not $DwmType) {
            Add-Type -Namespace "DeployRDocumentation" -Name "Dwm" -MemberDefinition '[DllImport("dwmapi.dll")] public static extern int DwmSetWindowAttribute(IntPtr hwnd, int attribute, ref int value, int size);' -ErrorAction Stop
            $DwmType = "DeployRDocumentation.Dwm" -as [type]
        }
        $Handle = (New-Object System.Windows.Interop.WindowInteropHelper($Window)).EnsureHandle()
        $DarkMode = 1
        [void]$DwmType::DwmSetWindowAttribute($Handle, 20, [ref]$DarkMode, 4)   # DWMWA_USE_IMMERSIVE_DARK_MODE
        $CaptionColor = 0x0030221B                                                # #1B2230 as 0x00BBGGRR
        [void]$DwmType::DwmSetWindowAttribute($Handle, 35, [ref]$CaptionColor, 4) # DWMWA_CAPTION_COLOR
    }
    catch { }
}

function Show-OptionsWindow {
    # Shows the options window, filled in from the settings at the top of the script. Returns $true when
    # Start is clicked (the choices are written back to the settings), $false when the window is cancelled.
    # When WPF is not available (Server Core, non-STA thread), the script continues with the settings as they are
    try {
        Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase -ErrorAction Stop
        Add-Type -AssemblyName System.Windows.Forms -ErrorAction Stop
    }
    catch {
        Write-Host "The options window needs the Windows desktop (WPF): $($_.Exception.Message)" -ForegroundColor Yellow
        Write-Host "Continuing with the settings at the top of the script." -ForegroundColor Yellow
        return $true
    }
    if ([System.Threading.Thread]::CurrentThread.GetApartmentState() -ne [System.Threading.ApartmentState]::STA) {
        Write-Host "The options window needs PowerShell in STA mode. Continuing with the settings at the top of the script." -ForegroundColor Yellow
        return $true
    }

    # Check boxes: the setting they change, the group they are shown in, the label and the tooltip
    $Options = @(
        [PSCustomObject]@{ Variable = "ExcludeClientStateRegistry"; Group = "Report"; Label = "Leave out client-side deployment state"; Tip = "Registry values DeployR wrote when this server itself was deployed with DeployR. They describe that deployment, not the server." }
        [PSCustomObject]@{ Variable = "CreateZip"; Group = "Report"; Label = "Create a zip of the output folder"; Tip = "One file to copy from the server or send." }
        [PSCustomObject]@{ Variable = "ExportJson"; Group = "Report"; Label = "Also export the data as JSON"; Tip = "The same data as the report, for use in other tools." }
        [PSCustomObject]@{ Variable = "WriteLog"; Group = "Report"; Label = "Write a log file (CMTrace format)"; Tip = "Section timings, checks, and full details for anything that could not be collected." }
        [PSCustomObject]@{ Variable = "VerboseLogging"; Group = "Report"; Label = "Verbose logging"; Tip = "Adds every SQL query with row count and column types, for troubleshooting the script itself." }
        [PSCustomObject]@{ Variable = "MeasureFolderSizes"; Group = "Collect"; Label = "Measure folder sizes"; Tip = "Size and file count of the content store and other key folders. Can take a few minutes on a large content store." }
        [PSCustomObject]@{ Variable = "ListImageFiles"; Group = "Collect"; Label = "List image files in the content store"; Tip = "Operating system images, driver packs and generated boot images (.wim, .esd, .iso, .vhdx)." }
        [PSCustomObject]@{ Variable = "QuerySQL"; Group = "Collect"; Label = "Query SQL Server"; Tip = "Server properties, databases, files, administrators and last backups of the local SQL Server instances." }
        [PSCustomObject]@{ Variable = "ListDeployRDatabaseTables"; Group = "Collect"; Label = "List DeployR database tables"; Tip = "Tables and row counts, a cross check for the content and task sequence sections." }
        [PSCustomObject]@{ Variable = "DocumentDeployRObjects"; Group = "Collect"; Label = "Content items, boot images and task sequences"; Tip = "Read from the DeployR database (SQL Server only), including the steps of each task sequence." }
        [PSCustomObject]@{ Variable = "IncludeBuiltInObjects"; Group = "Collect"; Label = "Include the built-in DeployR objects"; Tip = "The objects that ship with DeployR. They are the same in every installation." }
        [PSCustomObject]@{ Variable = "ExportDeployRSchema"; Group = "Collect"; Label = "Export the DeployR database schema (CSV)"; Tip = "Tables and columns of the DeployR database, written to DeployR_Database_Schema.csv." }
        [PSCustomObject]@{ Variable = "QueryStifleRApi"; Group = "Collect"; Label = "Query the StifleR API"; Tip = "Infrastructure services and their approval status, with the credentials of the account running the script." }
        [PSCustomObject]@{ Variable = "GatherEntraAppPermissions"; Group = "Collect"; Label = "Entra ID app registration (Graph sign-in)"; Tip = "Documents the DeployR app registration and its API permissions. Needs the Graph PowerShell Module and an interactive sign-in." }
    )
    $Groups = [ordered]@{
        "Report"  = "Report and log"
        "Collect" = "Data collection"
    }

    $Xaml = New-Object System.Text.StringBuilder
    [void]$Xaml.Append('<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml" ')
    [void]$Xaml.Append('Title="DocumentDeployR ' + $ScriptVersion + '" Width="900" SizeToContent="Height" WindowStartupLocation="CenterScreen" ResizeMode="NoResize" FontFamily="Segoe UI" FontSize="13" Background="#1B2230">')
    [void]$Xaml.Append((Get-ThemeResources))
    [void]$Xaml.Append('<StackPanel Margin="24,20,24,20">')
    # Header
    [void]$Xaml.Append('<StackPanel Orientation="Horizontal"><TextBlock FontFamily="Segoe MDL2 Assets" Text="&#xE8A5;" FontSize="20" VerticalAlignment="Center" Margin="0,0,12,0"/>')
    [void]$Xaml.Append('<TextBlock Text="DocumentDeployR" FontSize="20" FontWeight="SemiBold" VerticalAlignment="Center"/>')
    [void]$Xaml.Append('<TextBlock Text="Version ' + $ScriptVersion + '" Style="{StaticResource Label}" VerticalAlignment="Bottom" Margin="12,0,0,3"/></StackPanel>')
    [void]$Xaml.Append('<TextBlock Text="Documents a DeployR server and the 2Pint products on it. Collects the configuration of this server and writes a report for the as-built documentation. Nothing on the server is changed. Hover over an option for details." Style="{StaticResource Label}" TextWrapping="Wrap" Margin="0,6,0,16"/>')
    # Report card: customer, prepared by, output folder, format and paper size
    [void]$Xaml.Append('<Border Style="{StaticResource Card}" Margin="0,0,0,14"><StackPanel><TextBlock Text="Report" Style="{StaticResource CardHeader}"/>')
    [void]$Xaml.Append('<Grid><Grid.ColumnDefinitions><ColumnDefinition Width="*"/><ColumnDefinition Width="16"/><ColumnDefinition Width="*"/></Grid.ColumnDefinitions>')
    [void]$Xaml.Append('<Grid.RowDefinitions><RowDefinition Height="Auto"/><RowDefinition Height="14"/><RowDefinition Height="Auto"/><RowDefinition Height="14"/><RowDefinition Height="Auto"/></Grid.RowDefinitions>')
    [void]$Xaml.Append('<StackPanel Grid.Row="0" Grid.Column="0"><TextBlock Text="Customer name" Style="{StaticResource Label}"/><TextBox x:Name="CustomerName" ToolTip="Shown in the report header and on the cover page"/></StackPanel>')
    [void]$Xaml.Append('<StackPanel Grid.Row="0" Grid.Column="2"><TextBlock Text="Prepared by" Style="{StaticResource Label}"/><TextBox x:Name="PreparedBy" ToolTip="Your name and company, shown on the cover page. Leave empty to leave it out"/></StackPanel>')
    [void]$Xaml.Append('<StackPanel Grid.Row="2" Grid.Column="0" Grid.ColumnSpan="3"><TextBlock Text="Output folder" Style="{StaticResource Label}"/>')
    [void]$Xaml.Append('<Grid><Grid.ColumnDefinitions><ColumnDefinition Width="*"/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions>')
    [void]$Xaml.Append('<TextBox x:Name="OutputRoot" ToolTip="A time stamped folder, and a zip of it, is created here for every run"/>')
    [void]$Xaml.Append('<Button Grid.Column="1" x:Name="Browse" Margin="10,0,0,0" Height="34"><StackPanel Orientation="Horizontal"><TextBlock FontFamily="Segoe MDL2 Assets" Text="&#xE838;" VerticalAlignment="Center" Margin="0,0,8,0"/><TextBlock Text="Browse" VerticalAlignment="Center"/></StackPanel></Button>')
    [void]$Xaml.Append('</Grid></StackPanel>')
    [void]$Xaml.Append('<StackPanel Grid.Row="4" Grid.Column="0"><TextBlock Text="Report format" Style="{StaticResource Label}"/><ComboBox x:Name="ReportFormat" ToolTip="One report is written in this format. Word is written directly, Microsoft Word is not needed. PDF is printed with Microsoft Edge or Google Chrome. When the format can not be created, the HTML report is written instead"><ComboBoxItem Content="HTML"/><ComboBoxItem Content="Word"/><ComboBoxItem Content="PDF"/></ComboBox></StackPanel>')
    [void]$Xaml.Append('<StackPanel Grid.Row="4" Grid.Column="2"><TextBlock Text="Paper size" Style="{StaticResource Label}"/><ComboBox x:Name="PaperSize" ToolTip="For the Word and PDF reports, landscape"><ComboBoxItem Content="Letter"/><ComboBoxItem Content="A4"/></ComboBox></StackPanel>')
    [void]$Xaml.Append('</Grid></StackPanel></Border>')
    # Option cards side by side
    [void]$Xaml.Append('<Grid><Grid.ColumnDefinitions><ColumnDefinition Width="*"/><ColumnDefinition Width="14"/><ColumnDefinition Width="*"/></Grid.ColumnDefinitions>')
    foreach ($Column in @(@{ Index = 0; Group = "Report" }, @{ Index = 2; Group = "Collect" })) {
        [void]$Xaml.Append('<Border Grid.Column="' + $Column.Index + '" Style="{StaticResource Card}"><StackPanel>')
        [void]$Xaml.Append('<TextBlock Text="' + [System.Security.SecurityElement]::Escape($Groups[$Column.Group]) + '" Style="{StaticResource CardHeader}"/>')
        foreach ($Option in @($Options | Where-Object { $_.Group -eq $Column.Group })) {
            [void]$Xaml.Append('<CheckBox x:Name="cb' + $Option.Variable + '" Content="' + [System.Security.SecurityElement]::Escape($Option.Label) + '" ToolTip="' + [System.Security.SecurityElement]::Escape($Option.Tip) + '"/>')
        }
        [void]$Xaml.Append('</StackPanel></Border>')
    }
    [void]$Xaml.Append('</Grid>')
    # Buttons
    [void]$Xaml.Append('<StackPanel Orientation="Horizontal" HorizontalAlignment="Right" Margin="0,18,0,0">')
    [void]$Xaml.Append('<Button x:Name="Cancel" IsCancel="True" Margin="0,0,10,0"><StackPanel Orientation="Horizontal"><TextBlock FontFamily="Segoe MDL2 Assets" Text="&#xE711;" VerticalAlignment="Center" Margin="0,0,8,0"/><TextBlock Text="Cancel" VerticalAlignment="Center"/></StackPanel></Button>')
    [void]$Xaml.Append('<Button x:Name="Start" IsDefault="True" Style="{StaticResource PrimaryButton}"><StackPanel Orientation="Horizontal"><TextBlock FontFamily="Segoe MDL2 Assets" Text="&#xE768;" Foreground="White" VerticalAlignment="Center" Margin="0,0,8,0"/><TextBlock Text="Start" Foreground="White" VerticalAlignment="Center"/></StackPanel></Button>')
    [void]$Xaml.Append('</StackPanel></StackPanel></Window>')

    try {
        $Reader = New-Object System.Xml.XmlNodeReader ([xml]$Xaml.ToString())
        $Window = [System.Windows.Markup.XamlReader]::Load($Reader)
    }
    catch {
        Write-Host "Could not create the options window: $($_.Exception.Message)" -ForegroundColor Yellow
        Write-Host "Continuing with the settings at the top of the script." -ForegroundColor Yellow
        return $true
    }

    # Fill in the window from the settings
    $TextCustomerName = $Window.FindName("CustomerName")
    $TextPreparedBy = $Window.FindName("PreparedBy")
    $TextOutputRoot = $Window.FindName("OutputRoot")
    $ComboPaperSize = $Window.FindName("PaperSize")
    $ComboReportFormat = $Window.FindName("ReportFormat")
    $TextCustomerName.Text = $script:CustomerName
    $TextPreparedBy.Text = $script:PreparedBy
    $TextOutputRoot.Text = $script:OutputRoot
    $ComboPaperSize.SelectedIndex = $(if ($script:PaperSize -eq "A4") { 1 } else { 0 })
    $ComboReportFormat.SelectedIndex = $(switch ($script:ReportFormat) { "Word" { 1 } "PDF" { 2 } default { 0 } })
    # The paper size only applies to the Word and PDF reports
    $UpdatePaperSize = { $ComboPaperSize.IsEnabled = ("$($ComboReportFormat.SelectedItem.Content)" -ne "HTML") }
    $ComboReportFormat.Add_SelectionChanged($UpdatePaperSize)
    & $UpdatePaperSize
    $CheckBoxes = @{}
    foreach ($Option in $Options) {
        $CheckBox = $Window.FindName("cb$($Option.Variable)")
        $CheckBox.IsChecked = [bool](Get-Variable -Name $Option.Variable -Scope Script -ValueOnly)
        $CheckBoxes[$Option.Variable] = $CheckBox
    }

    # Options that only apply when another option is on
    $Dependencies = @{ "IncludeBuiltInObjects" = "DocumentDeployRObjects"; "VerboseLogging" = "WriteLog" }
    $UpdateDependencies = {
        foreach ($Child in $Dependencies.Keys) { $CheckBoxes[$Child].IsEnabled = [bool]$CheckBoxes[$Dependencies[$Child]].IsChecked }
    }
    foreach ($Parent in @($Dependencies.Values | Sort-Object -Unique)) {
        $CheckBoxes[$Parent].Add_Click($UpdateDependencies)
    }
    & $UpdateDependencies

    $Window.FindName("Browse").Add_Click({
        $Dialog = New-Object System.Windows.Forms.FolderBrowserDialog
        $Dialog.Description = "Folder for the DocumentDeployR output"
        if ($TextOutputRoot.Text -and (Test-Path -LiteralPath $TextOutputRoot.Text)) { $Dialog.SelectedPath = $TextOutputRoot.Text }
        if ($Dialog.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) { $TextOutputRoot.Text = $Dialog.SelectedPath }
    })
    $Window.FindName("Start").Add_Click({
        if ([string]::IsNullOrWhiteSpace($TextOutputRoot.Text)) {
            [void][System.Windows.MessageBox]::Show("Enter an output folder.", "DocumentDeployR")
            return
        }
        $Window.DialogResult = $true
    })

    $script:UIAvailable = $true
    Set-DarkTitleBar $Window
    if (-not $Window.ShowDialog()) { return $false }

    # Write the choices back to the settings
    $script:CustomerName = $TextCustomerName.Text.Trim()
    $script:PreparedBy = $TextPreparedBy.Text.Trim()
    $script:OutputRoot = $TextOutputRoot.Text.Trim()
    $script:PaperSize = "$($ComboPaperSize.SelectedItem.Content)"
    $script:ReportFormat = "$($ComboReportFormat.SelectedItem.Content)"
    foreach ($Option in $Options) {
        Set-Variable -Name $Option.Variable -Scope Script -Value ([bool]$CheckBoxes[$Option.Variable].IsChecked)
    }
    return $true
}

function Show-CompletionWindow {
    # Shows where the report and the other files were saved, with a button that opens the output folder in Explorer
    # (report selected). Only used when the options window was shown
    param([string]$Summary, [string]$ReportFile, [string]$OutputFolder, [string]$ZipFile, [string]$LogFile)
    $Rows = New-Object System.Collections.Generic.List[object]
    $Rows.Add(@("Report", $ReportFile))
    $Rows.Add(@("Folder", $OutputFolder))
    if ($ZipFile) { $Rows.Add(@("Zip", $ZipFile)) }
    if ($LogFile) { $Rows.Add(@("Log", $LogFile)) }

    $Xaml = New-Object System.Text.StringBuilder
    [void]$Xaml.Append('<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml" ')
    [void]$Xaml.Append('Title="DocumentDeployR ' + $ScriptVersion + '" Width="800" SizeToContent="Height" WindowStartupLocation="CenterScreen" ResizeMode="NoResize" FontFamily="Segoe UI" FontSize="13" Background="#1B2230">')
    [void]$Xaml.Append((Get-ThemeResources))
    [void]$Xaml.Append('<StackPanel Margin="24,20,24,20">')
    [void]$Xaml.Append('<StackPanel Orientation="Horizontal"><TextBlock FontFamily="Segoe MDL2 Assets" Text="&#xE930;" FontSize="20" Foreground="#3FB950" VerticalAlignment="Center" Margin="0,0,12,0"/>')
    [void]$Xaml.Append('<TextBlock Text="The report is saved" FontSize="20" FontWeight="SemiBold" VerticalAlignment="Center"/></StackPanel>')
    [void]$Xaml.Append('<TextBlock Text="' + [System.Security.SecurityElement]::Escape($Summary) + '" Style="{StaticResource Label}" TextWrapping="Wrap" Margin="0,6,0,16"/>')
    [void]$Xaml.Append('<Border Style="{StaticResource Card}"><Grid><Grid.ColumnDefinitions><ColumnDefinition Width="80"/><ColumnDefinition Width="*"/></Grid.ColumnDefinitions><Grid.RowDefinitions>')
    foreach ($Row in $Rows) { [void]$Xaml.Append('<RowDefinition Height="Auto"/>') }
    [void]$Xaml.Append('</Grid.RowDefinitions>')
    for ($i = 0; $i -lt $Rows.Count; $i++) {
        # Read-only text boxes without a border, so a path can be selected and copied
        [void]$Xaml.Append('<TextBlock Grid.Row="' + $i + '" Text="' + $Rows[$i][0].ToUpper() + '" Style="{StaticResource Label}" FontSize="11" FontWeight="SemiBold" VerticalAlignment="Center" Margin="0"/>')
        [void]$Xaml.Append('<TextBox Grid.Row="' + $i + '" Grid.Column="1" IsReadOnly="True" BorderThickness="0" Background="Transparent" Padding="0" Height="28" Text="' + [System.Security.SecurityElement]::Escape($Rows[$i][1]) + '"/>')
    }
    [void]$Xaml.Append('</Grid></Border>')
    [void]$Xaml.Append('<StackPanel Orientation="Horizontal" HorizontalAlignment="Right" Margin="0,18,0,0">')
    [void]$Xaml.Append('<Button x:Name="Close" IsCancel="True" Margin="0,0,10,0" Content="Close"/>')
    [void]$Xaml.Append('<Button x:Name="OpenFolder" IsDefault="True" Style="{StaticResource PrimaryButton}"><StackPanel Orientation="Horizontal"><TextBlock FontFamily="Segoe MDL2 Assets" Text="&#xE838;" Foreground="White" VerticalAlignment="Center" Margin="0,0,8,0"/><TextBlock Text="Open folder" Foreground="White" VerticalAlignment="Center"/></StackPanel></Button>')
    [void]$Xaml.Append('</StackPanel></StackPanel></Window>')

    try {
        $Reader = New-Object System.Xml.XmlNodeReader ([xml]$Xaml.ToString())
        $Window = [System.Windows.Markup.XamlReader]::Load($Reader)
    }
    catch {
        Write-Log -Message "Could not show the completion window: $($_.Exception.Message)" -Type 2
        return
    }
    $Window.FindName("OpenFolder").Add_Click({
        # Opens the output folder with the report selected
        try { Start-Process -FilePath "explorer.exe" -ArgumentList "/select,""$ReportFile""" -ErrorAction Stop }
        catch { Start-Process -FilePath "explorer.exe" -ArgumentList """$OutputFolder""" -ErrorAction SilentlyContinue }
        $Window.Close()
    })
    Set-DarkTitleBar $Window
    [void]$Window.ShowDialog()
}

function ConvertTo-WordText {
    # Text for a Word run: XML escaped, with the control characters XML does not allow removed
    param($Value)
    $Text = (Format-Value $Value) -replace '[\x00-\x08\x0B\x0C\x0E-\x1F]', ''
    return [System.Security.SecurityElement]::Escape($Text)
}

function New-WordRun {
    # A Word run. Text must already be escaped with ConvertTo-WordText
    param([string]$Text, [switch]$Bold, [switch]$Italic, [string]$Color = "", [int]$Size = 0)
    $Properties = ""
    if ($Bold) { $Properties += '<w:b/>' }
    if ($Italic) { $Properties += '<w:i/>' }
    if ($Color) { $Properties += '<w:color w:val="' + $Color + '"/>' }
    if ($Size -gt 0) { $Properties += '<w:sz w:val="' + $Size + '"/><w:szCs w:val="' + $Size + '"/>' }
    if ($Properties) { $Properties = '<w:rPr>' + $Properties + '</w:rPr>' }
    return '<w:r>' + $Properties + '<w:t xml:space="preserve">' + $Text + '</w:t></w:r>'
}

function New-WordParagraph {
    # A Word paragraph with an optional style
    param([string]$Text, [string]$Style = "", [switch]$Bold, [switch]$PageBreakBefore)
    $Properties = ""
    if ($Style) { $Properties += '<w:pStyle w:val="' + $Style + '"/>' }
    if ($PageBreakBefore) { $Properties += '<w:pageBreakBefore/>' }
    if ($Properties) { $Properties = '<w:pPr>' + $Properties + '</w:pPr>' }
    $Run = ""
    if ($Text) { $Run = New-WordRun -Text (ConvertTo-WordText $Text) -Bold:$Bold }
    return '<w:p>' + $Properties + $Run + '</w:p>'
}

function New-WordCell {
    # A Word table cell. Text must already be escaped with ConvertTo-WordText
    param([string]$Text, [int]$Width, [string]$Fill = "", [switch]$Bold)
    $Shading = ""
    if ($Fill) { $Shading = '<w:shd w:val="clear" w:color="auto" w:fill="' + $Fill + '"/>' }
    $Run = ""
    if ($Text) { $Run = New-WordRun -Text $Text -Bold:$Bold }
    return '<w:tc><w:tcPr><w:tcW w:w="' + $Width + '" w:type="dxa"/>' + $Shading + '</w:tcPr><w:p>' + $Run + '</w:p></w:tc>'
}

function New-WordTable {
    # A Word table with a header row that repeats on every page. Rows are not split across pages.
    # Status cells (Warning, OK, Info) get the same colors as in the HTML report
    param($Rows, [int]$ContentWidth)
    $RowArray = @(foreach ($Row in $Rows) { if ($null -ne $Row) { $Row } })
    if ($RowArray.Count -eq 0) { return "" }
    $Columns = @(foreach ($Property in $RowArray[0].PSObject.Properties) { $Property.Name })

    # Column widths in proportion to the longest text in each column (at most 50 characters), and never narrower
    # than the longest word in the column header (bold) or 8 characters
    $Weights = @(foreach ($Column in $Columns) {
        $Longest = 0
        foreach ($Row in $RowArray) {
            $Length = (Format-Value $Row.$Column).Length
            if ($Length -gt $Longest) { $Longest = $Length }
        }
        $HeaderWord = 0
        foreach ($Word in ($Column -split '\s+')) { if ($Word.Length -gt $HeaderWord) { $HeaderWord = $Word.Length } }
        [math]::Max([math]::Max([math]::Min($Longest, 50) + 2, $HeaderWord + 3), 8)
    })
    $WeightSum = 0
    foreach ($Weight in $Weights) { $WeightSum += $Weight }
    $Widths = @(foreach ($Weight in $Weights) { [int][math]::Floor($ContentWidth * $Weight / $WeightSum) })

    $Sb = New-Object System.Text.StringBuilder
    [void]$Sb.Append('<w:tbl><w:tblPr><w:tblStyle w:val="ReportTable"/><w:tblW w:w="' + $ContentWidth + '" w:type="dxa"/><w:tblLayout w:type="fixed"/>')
    [void]$Sb.Append('<w:tblLook w:val="04A0" w:firstRow="1" w:lastRow="0" w:firstColumn="0" w:lastColumn="0" w:noHBand="1" w:noVBand="1"/></w:tblPr><w:tblGrid>')
    foreach ($Width in $Widths) { [void]$Sb.Append('<w:gridCol w:w="' + $Width + '"/>') }
    [void]$Sb.Append('</w:tblGrid><w:tr><w:trPr><w:cantSplit/><w:tblHeader/></w:trPr>')
    for ($i = 0; $i -lt $Columns.Count; $i++) { [void]$Sb.Append((New-WordCell -Text (ConvertTo-WordText $Columns[$i]) -Width $Widths[$i] -Fill "E8EEF7" -Bold)) }
    [void]$Sb.Append('</w:tr>')
    foreach ($Row in $RowArray) {
        [void]$Sb.Append('<w:tr><w:trPr><w:cantSplit/></w:trPr>')
        for ($i = 0; $i -lt $Columns.Count; $i++) {
            $Column = $Columns[$i]
            $ColumnWidth = $Widths[$i]
            $Value = $Row.$Column
            $Fill = ""
            $IsWarning = $false
            switch -CaseSensitive ("$Value") {
                "Warning" { $Fill = "FDE2B8"; $IsWarning = $true }
                "OK"      { $Fill = "D9F0D9" }
                "Info"    { $Fill = "DFE9F7" }
            }
            [void]$Sb.Append((New-WordCell -Text (ConvertTo-WordText $Value) -Width $ColumnWidth -Fill $Fill -Bold:$IsWarning))
        }
        [void]$Sb.Append('</w:tr>')
    }
    # An empty paragraph after the table keeps two tables in a row from merging
    [void]$Sb.Append('</w:tbl><w:p><w:pPr><w:spacing w:after="120"/></w:pPr></w:p>')
    return $Sb.ToString()
}

function Export-WordReport {
    # Writes the report as a Word document (.docx) with Open XML: cover page, table of contents, one heading per
    # section and table, and page numbers. Microsoft Word is not needed. Landscape, in the paper size from $PaperSize
    param([string]$Path)
    Add-Type -AssemblyName System.IO.Compression -ErrorAction Stop
    if ($PaperSize -eq "A4") { $PageWidth = 16838; $PageHeight = 11906 } else { $PageWidth = 15840; $PageHeight = 12240 }
    $Margin = 720
    $ContentWidth = $PageWidth - (2 * $Margin)
    $Now = Get-Date
    $Collected = $Now.ToString("yyyy-MM-dd HH:mm")

    # Body: cover page, table of contents, sections
    $Body = New-Object System.Text.StringBuilder
    [void]$Body.Append((New-WordParagraph -Text "DeployR Documentation" -Style "Title"))
    [void]$Body.Append((New-WordParagraph -Text "Server configuration report" -Style "Subtitle"))
    $CoverLines = New-Object System.Collections.Generic.List[string]
    $CoverLines.Add("Customer: $CustomerName")
    $CoverLines.Add("Server: $Fqdn")
    $CoverLines.Add("Collected: $Collected")
    if ($PreparedBy) { $CoverLines.Add("Prepared by: $PreparedBy") }
    $CoverLines.Add("DocumentDeployR version: $ScriptVersion")
    foreach ($Line in $CoverLines) { [void]$Body.Append((New-WordParagraph -Text $Line)) }

    [void]$Body.Append((New-WordParagraph -Text "Contents" -Style "TOCHeading" -PageBreakBefore))
    [void]$Body.Append('<w:p><w:r><w:fldChar w:fldCharType="begin" w:dirty="true"/></w:r><w:r><w:instrText xml:space="preserve"> TOC \o "1-2" \h \z \u </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>')
    [void]$Body.Append('<w:r><w:t xml:space="preserve">Right-click here and choose Update Field to build the table of contents.</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>')

    foreach ($Key in $SectionTitles.Keys) {
        if ($Report[$Key].Count -eq 0) { continue }
        [void]$Body.Append((New-WordParagraph -Text $SectionTitles[$Key] -Style "Heading1"))
        foreach ($Block in $Report[$Key]) {
            [void]$Body.Append((New-WordParagraph -Text $Block.Title -Style "Heading2"))
            if ($Block.Note) { [void]$Body.Append((New-WordParagraph -Text $Block.Note -Style "Note")) }
            if ($Block.Data.Count -gt 0) { [void]$Body.Append((New-WordTable -Rows $Block.Data -ContentWidth $ContentWidth)) }
            elseif (-not $Block.Note) { [void]$Body.Append((New-WordParagraph -Text "Nothing found." -Style "Note")) }
        }
    }

    $Document = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><w:body>' +
        $Body.ToString() +
        '<w:sectPr><w:footerReference w:type="default" r:id="rId2"/><w:pgSz w:w="' + $PageWidth + '" w:h="' + $PageHeight + '" w:orient="landscape"/>' +
        '<w:pgMar w:top="' + $Margin + '" w:right="' + $Margin + '" w:bottom="' + $Margin + '" w:left="' + $Margin + '" w:header="360" w:footer="360" w:gutter="0"/></w:sectPr>' +
        '</w:body></w:document>'

    $FooterText = ConvertTo-WordText "$CustomerName, $Fqdn, DeployR documentation, collected $Collected. Page "
    $Footer = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<w:ftr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:p><w:pPr><w:pStyle w:val="Footer"/></w:pPr>' +
        '<w:r><w:t xml:space="preserve">' + $FooterText + '</w:t></w:r>' +
        '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>1</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>' +
        '</w:p></w:ftr>'

    $Styles = @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
<w:docDefaults>
<w:rPrDefault><w:rPr><w:rFonts w:ascii="Segoe UI" w:hAnsi="Segoe UI" w:eastAsia="Segoe UI" w:cs="Segoe UI"/><w:sz w:val="20"/><w:szCs w:val="20"/><w:lang w:val="en-US"/></w:rPr></w:rPrDefault>
<w:pPrDefault><w:pPr><w:spacing w:after="80" w:line="259" w:lineRule="auto"/></w:pPr></w:pPrDefault>
</w:docDefaults>
<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>
<w:style w:type="paragraph" w:styleId="Title"><w:name w:val="Title"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/><w:pPr><w:spacing w:before="2400" w:after="120"/></w:pPr><w:rPr><w:b/><w:color w:val="1F3B63"/><w:sz w:val="56"/><w:szCs w:val="56"/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="Subtitle"><w:name w:val="Subtitle"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/><w:pPr><w:spacing w:after="600"/></w:pPr><w:rPr><w:color w:val="4A6FA5"/><w:sz w:val="32"/><w:szCs w:val="32"/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/><w:pPr><w:keepNext/><w:pageBreakBefore/><w:pBdr><w:bottom w:val="single" w:sz="12" w:space="4" w:color="4A6FA5"/></w:pBdr><w:spacing w:before="0" w:after="200"/><w:outlineLvl w:val="0"/></w:pPr><w:rPr><w:b/><w:color w:val="1F3B63"/><w:sz w:val="32"/><w:szCs w:val="32"/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/><w:pPr><w:keepNext/><w:spacing w:before="240" w:after="60"/><w:outlineLvl w:val="1"/></w:pPr><w:rPr><w:b/><w:color w:val="222222"/><w:sz w:val="24"/><w:szCs w:val="24"/></w:rPr></w:style>
<w:style w:type="paragraph" w:customStyle="1" w:styleId="Note"><w:name w:val="Note"/><w:basedOn w:val="Normal"/><w:qFormat/><w:pPr><w:keepNext/><w:spacing w:after="60"/></w:pPr><w:rPr><w:i/><w:color w:val="555555"/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="TOCHeading"><w:name w:val="TOC Heading"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:pPr><w:spacing w:after="200"/></w:pPr><w:rPr><w:b/><w:color w:val="1F3B63"/><w:sz w:val="32"/><w:szCs w:val="32"/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="Footer"><w:name w:val="footer"/><w:basedOn w:val="Normal"/><w:pPr><w:spacing w:after="0"/></w:pPr><w:rPr><w:color w:val="777777"/><w:sz w:val="16"/><w:szCs w:val="16"/></w:rPr></w:style>
<w:style w:type="table" w:default="1" w:styleId="TableNormal"><w:name w:val="Normal Table"/><w:uiPriority w:val="99"/><w:semiHidden/><w:unhideWhenUsed/><w:tblPr><w:tblInd w:w="0" w:type="dxa"/><w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="108" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr></w:style>
<w:style w:type="table" w:customStyle="1" w:styleId="ReportTable"><w:name w:val="Report Table"/><w:basedOn w:val="TableNormal"/><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr><w:rPr><w:sz w:val="16"/><w:szCs w:val="16"/></w:rPr><w:tblPr><w:tblBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="BBBBBB"/><w:left w:val="single" w:sz="4" w:space="0" w:color="BBBBBB"/><w:bottom w:val="single" w:sz="4" w:space="0" w:color="BBBBBB"/><w:right w:val="single" w:sz="4" w:space="0" w:color="BBBBBB"/><w:insideH w:val="single" w:sz="4" w:space="0" w:color="BBBBBB"/><w:insideV w:val="single" w:sz="4" w:space="0" w:color="BBBBBB"/></w:tblBorders><w:tblCellMar><w:top w:w="20" w:type="dxa"/><w:left w:w="60" w:type="dxa"/><w:bottom w:w="20" w:type="dxa"/><w:right w:w="60" w:type="dxa"/></w:tblCellMar></w:tblPr></w:style>
</w:styles>
'@

    $ContentTypes = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
        '<Default Extension="xml" ContentType="application/xml"/>' +
        '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>' +
        '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>' +
        '<Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>' +
        '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>' +
        '</Types>'
    $PackageRels = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>' +
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>' +
        '</Relationships>'
    $DocumentRels = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>' +
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/>' +
        '</Relationships>'
    $Creator = $PreparedBy
    $Core = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">' +
        '<dc:title>' + (ConvertTo-WordText "DeployR documentation, $Fqdn") + '</dc:title>' +
        '<dc:creator>' + (ConvertTo-WordText $Creator) + '</dc:creator>' +
        '<dcterms:created xsi:type="dcterms:W3CDTF">' + $Now.ToUniversalTime().ToString("yyyy-MM-ddTHH:mm:ssZ") + '</dcterms:created>' +
        '</cp:coreProperties>'

    $Parts = [ordered]@{
        "[Content_Types].xml"          = $ContentTypes
        "_rels/.rels"                  = $PackageRels
        "docProps/core.xml"            = $Core
        "word/document.xml"            = $Document
        "word/styles.xml"              = $Styles
        "word/footer1.xml"             = $Footer
        "word/_rels/document.xml.rels" = $DocumentRels
    }
    $Encoding = New-Object System.Text.UTF8Encoding($false)
    if (Test-Path -LiteralPath $Path) { Remove-Item -LiteralPath $Path -Force }
    $Stream = [System.IO.File]::Open($Path, [System.IO.FileMode]::CreateNew)
    try {
        $Zip = New-Object System.IO.Compression.ZipArchive($Stream, [System.IO.Compression.ZipArchiveMode]::Create)
        try {
            foreach ($PartName in $Parts.Keys) {
                $Entry = $Zip.CreateEntry($PartName)
                $Writer = New-Object System.IO.StreamWriter($Entry.Open(), $Encoding)
                try { $Writer.Write($Parts[$PartName]) }
                finally { $Writer.Dispose() }
            }
        }
        finally { $Zip.Dispose() }
    }
    finally { $Stream.Dispose() }
}

function Find-PdfBrowser {
    # Returns the path of Microsoft Edge or Google Chrome, used to print the HTML report to PDF, or $null
    $Candidates = @(
        "${env:ProgramFiles(x86)}\Microsoft\Edge\Application\msedge.exe"
        "$env:ProgramFiles\Microsoft\Edge\Application\msedge.exe"
        "$env:ProgramFiles\Google\Chrome\Application\chrome.exe"
        "${env:ProgramFiles(x86)}\Google\Chrome\Application\chrome.exe"
    )
    foreach ($Candidate in $Candidates) {
        if ($Candidate -and (Test-Path -LiteralPath $Candidate)) { return $Candidate }
    }
    return $null
}

function Export-PdfReport {
    # Prints the HTML report to PDF with Microsoft Edge or Google Chrome (headless). When no browser is found,
    # or the browser does not create the file, saves the Word document as PDF with Microsoft Word (if installed).
    # Returns how the PDF was created
    param([string]$HtmlFile, [string]$PdfFile, [string]$WordFile)
    $Browser = Find-PdfBrowser
    if ($Browser) {
        # A separate browser profile, so a browser that is already open does not take over the print job
        $ProfileFolder = Join-Path -Path $env:TEMP -ChildPath "DeployR_Documentation_Browser_$PID"
        $Uri = ([System.Uri]$HtmlFile).AbsoluteUri
        $Arguments = @(
            "--headless"
            "--disable-gpu"
            "--no-first-run"
            "--no-default-browser-check"
            "--disable-extensions"
            "--user-data-dir=""$ProfileFolder"""
            "--no-pdf-header-footer"
            "--print-to-pdf=""$PdfFile"""
            """$Uri"""
        )
        Write-Log -Message "Printing the PDF with $($Browser): $($Arguments -join ' ')"
        $Process = Start-Process -FilePath $Browser -ArgumentList $Arguments -PassThru -WindowStyle Hidden
        if (-not $Process.WaitForExit(180000)) {
            try { $Process.Kill() } catch { }
            Write-Log -Message "The browser did not finish printing within 3 minutes" -Type 2
        }
        Start-Sleep -Seconds 1
        Remove-Item -LiteralPath $ProfileFolder -Recurse -Force -ErrorAction SilentlyContinue
        if ((Test-Path -LiteralPath $PdfFile) -and (Get-Item -LiteralPath $PdfFile).Length -gt 0) {
            return "printed from the HTML report with $(Split-Path -Path $Browser -Leaf)"
        }
        Write-Log -Message "$(Split-Path -Path $Browser -Leaf) did not create $PdfFile (exit code $($Process.ExitCode))" -Type 2
    }
    else {
        Write-Log -Message "Microsoft Edge or Google Chrome not found" -Type 2
    }

    if ($WordFile -and (Test-Path -LiteralPath $WordFile)) {
        $Word = $null
        try { $Word = New-Object -ComObject Word.Application -ErrorAction Stop }
        catch { Write-Log -Message "Microsoft Word is not available: $($_.Exception.Message)" -Type 2 }
        if ($Word) {
            try {
                $Word.Visible = $false
                $Word.DisplayAlerts = 0
                $Doc = $Word.Documents.Open($WordFile, $false, $true)
                foreach ($Toc in @($Doc.TablesOfContents)) { [void]$Toc.Update() }
                $Doc.SaveAs2($PdfFile, 17) # 17 = wdFormatPDF
                $Doc.Close($false)
            }
            finally {
                $Word.Quit()
                [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($Word)
            }
            if (Test-Path -LiteralPath $PdfFile) { return "saved from the Word document with Microsoft Word" }
        }
    }
    throw "No PDF created. Install Microsoft Edge or Google Chrome, or export the Word document and save it as PDF on another computer"
}

function ConvertTo-HtmlTable {
    param($Rows)
    $Fragment = (@($Rows) | ConvertTo-Html -Fragment) -join "`n"
    $Fragment = $Fragment -replace '<td>Warning</td>', '<td class="warn">Warning</td>'
    $Fragment = $Fragment -replace '<td>OK</td>', '<td class="ok">OK</td>'
    $Fragment = $Fragment -replace '<td>Info</td>', '<td class="info">Info</td>'
    return $Fragment
}

#--------------------------------
# Prepare
#--------------------------------

$ScriptVersion = "1.7.2.0"

$IsAdmin = ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
if (-not $IsAdmin) {
    Write-Host "The script is not running elevated. Start PowerShell with Run as administrator and try again." -ForegroundColor Red
    Exit 1
}
if (-not [Environment]::Is64BitProcess) {
    Write-Host "Run the script in 64-bit PowerShell, the 2Pint registry settings are in the 64-bit registry view." -ForegroundColor Red
    Exit 1
}

# Options window, filled in from the settings at the top of the script. $UIAvailable is set when it is shown
$UIAvailable = $false
if ($ShowUI) {
    if (-not (Show-OptionsWindow)) {
        Write-Host "Cancelled, nothing was collected." -ForegroundColor Yellow
        Exit 0
    }
}
if ($PaperSize -notin @("Letter", "A4")) { $PaperSize = "Letter" }
$ReportFormat = switch ($ReportFormat) { "Word" { "Word" } "PDF" { "PDF" } default { "HTML" } }

# Allow TLS 1.2 for the REST calls in Windows PowerShell 5.1
[Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12

$ScriptTimer = [System.Diagnostics.Stopwatch]::StartNew()
$ts = Get-Date -Format "yyyyMMdd-HHmmss"
$OutputFolder = Join-Path -Path $OutputRoot -ChildPath "DeployR_Documentation_$($env:COMPUTERNAME)_$ts"
New-Item -ItemType Directory -Path $OutputFolder -Force | Out-Null

# Log file (CMTrace format). The time zone bias is minutes from local time to UTC, as ConfigMgr writes it (UTC-6 = +360)
$LogFile = $null
if ($WriteLog) {
    $LogFile = Join-Path -Path $OutputFolder -ChildPath "DeployR_Documentation_$($env:COMPUTERNAME).log"
    $LogEncoding = New-Object System.Text.UTF8Encoding($false)
    $LogTimeZoneBias = "{0:+0;-0;+0}" -f (-[int][TimeZoneInfo]::Local.GetUtcOffset((Get-Date)).TotalMinutes)
    $LogComponent = "Prepare"
}

# Terminating errors outside the try/catch blocks are logged before the script stops
trap {
    Write-ErrorLog $_
    Write-Log -Message "Unhandled error, the script stopped. See the error above." -Type 3
    break
}

# Environment, so a log from a customer server can be read without asking how the script was run
$FrameworkDescription = ""
try { $FrameworkDescription = [System.Runtime.InteropServices.RuntimeInformation]::FrameworkDescription } catch { $FrameworkDescription = "Unknown" }
$SqlClientAssembly = ""
try { $SqlClientAssembly = [System.Data.SqlClient.SqlConnection].Assembly.FullName } catch { $SqlClientAssembly = "Not available: $($_.Exception.Message)" }
Write-Log -Message "DocumentDeployR $ScriptVersion, started $((Get-Date).ToString('yyyy-MM-dd HH:mm:ss'))"
Write-Log -Message "Script: $PSCommandPath"
Write-Log -Message "Computer: $($env:COMPUTERNAME), user: $($env:USERDOMAIN)\$($env:USERNAME), elevated: $IsAdmin, 64-bit process: $([Environment]::Is64BitProcess)"
Write-Log -Message "Operating system: $([Environment]::OSVersion.VersionString)"
Write-Log -Message "PowerShell: $($PSVersionTable.PSVersion) ($($PSVersionTable.PSEdition)), host: $($Host.Name), runtime: $FrameworkDescription"
Write-Log -Message "Culture: $((Get-Culture).Name), UI culture: $((Get-UICulture).Name) (the HTTP.sys binding parser expects English netsh output)"
Write-Log -Message "SqlClient: $SqlClientAssembly"
Write-Log -Message ("Settings: MeasureFolderSizes=$MeasureFolderSizes, ListImageFiles=$ListImageFiles, QuerySQL=$QuerySQL, " +
    "ListDeployRDatabaseTables=$ListDeployRDatabaseTables, DocumentDeployRObjects=$DocumentDeployRObjects, IncludeBuiltInObjects=$IncludeBuiltInObjects, " +
    "ExportDeployRSchema=$ExportDeployRSchema, QueryStifleRApi=$QueryStifleRApi, GatherEntraAppPermissions=$GatherEntraAppPermissions, " +
    "ExcludeClientStateRegistry=$ExcludeClientStateRegistry, VerboseLogging=$VerboseLogging, ShowUI=$ShowUI, " +
    "ReportFormat=$ReportFormat, ExportJson=$ExportJson, PaperSize=$PaperSize")
Write-Log -Message "Output folder: $OutputFolder"
if ($VerboseLogging) {
    $LoadedModules = New-Object System.Collections.Generic.List[string]
    foreach ($Module in @(Get-Module)) { $LoadedModules.Add("$($Module.Name) $($Module.Version)") }
    Write-Log -VerboseOnly -Message "Loaded modules: $($LoadedModules -join ', ')"
}

$Issues = New-Object System.Collections.Generic.List[object]
$Findings = New-Object System.Collections.Generic.List[object]
$ThumbprintReferences = New-Object System.Collections.Generic.List[object]
$StoragePaths = New-Object System.Collections.Generic.List[object]
$CoveredRegistryKeys = New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::OrdinalIgnoreCase)
$FolderStatsCache = @{}

# Report sections, in the same order as the documentation
$SectionTitles = [ordered]@{
    "Summary"  = "Summary of checks"
    "3.1"      = "3.1 Servers and infrastructure"
    "3.2"      = "3.2 Service ports"
    "3.3"      = "3.3 Certificates"
    "4.1"      = "4.1 Roles and features"
    "4.2"      = "4.2 Supporting software"
    "4.3"      = "4.3 Runtimes"
    "4.4"      = "4.4 Storage layout"
    "5"        = "5. SQL Server configuration"
    "6.1"      = "6.1 iPXE Anywhere Web Service"
    "6.2"      = "6.2 2PXE service"
    "6.3"      = "6.3 IIS publishing"
    "6.4"      = "6.4 Boot script configuration"
    "7"        = "7. StifleR Management Dashboard / Control Plane"
    "8"        = "8. DeployR"
    "9"        = "9. Deployment content"
    "10"       = "10. Cloud integration"
    "12"       = "12. Operational procedures"
    "Services" = "Appendix A: 2Pint, SQL Server and IIS services"
    "Software" = "Appendix B: Installed software"
    "Registry" = "Appendix C: Other 2Pint Software registry keys"
    "Manual"   = "Items to complete manually"
    "Issues"   = "Issues during collection"
}
$Report = [ordered]@{}
foreach ($Key in $SectionTitles.Keys) { $Report[$Key] = New-Object System.Collections.Generic.List[object] }

Write-Host "DocumentDeployR $ScriptVersion" -ForegroundColor Green
Write-Host "Output folder: $OutputFolder"

#--------------------------------
# Base data used by several sections
#--------------------------------

Write-Step "Reading services, installed software, 2Pint registry settings and HTTP.sys bindings" -Component "Base"

$Fqdn = $env:COMPUTERNAME
try { $Fqdn = [System.Net.Dns]::GetHostEntry($env:COMPUTERNAME).HostName }
catch { Add-Issue -Area "3.1" -Message "Could not resolve the FQDN of $($env:COMPUTERNAME): $(Get-ErrorText $_)" }

$AllServices = @(Get-CimInstance -ClassName Win32_Service -ErrorAction SilentlyContinue)
$InstalledApps = @(Get-InstalledApps)
$RegistryDump = @(Get-RegistryTree -Path $TwoPintRegistryRoot)
$SslBindings = @()
try { $SslBindings = @(Get-SslCertBindings) }
catch { Add-Issue -Area "3.3" -Message "Could not read the HTTP.sys bindings: $(Get-ErrorText $_)" }

$DeployRSettings = Get-ItemProperty -Path $DeployRSettingsKey -ErrorAction SilentlyContinue
$StifleRSettings = Get-ItemProperty -Path $StifleRSettingsKey -ErrorAction SilentlyContinue
$DashboardSettings = Get-ItemProperty -Path $DashboardKey -ErrorAction SilentlyContinue
$PSPropertyNames = @("PSPath", "PSParentPath", "PSChildName", "PSDrive", "PSProvider")

if ($RegistryDump.Count -eq 0) {
    Add-Issue -Area "Registry" -Message "No values found under $TwoPintRegistryRoot. Is this the DeployR server?"
}

# Client-side deployment state (written when this server itself was deployed with DeployR) is not server configuration
if ($ExcludeClientStateRegistry) {
    $ClientStateRows = @($RegistryDump | Where-Object { Test-ClientStateRegistry $_ })
    if ($ClientStateRows.Count -gt 0) {
        $RegistryDump = @($RegistryDump | Where-Object { -not (Test-ClientStateRegistry $_) })
        $ClientStateNames = @($ClientStateRows | ForEach-Object { "$($_.Key -replace '^HKLM\\SOFTWARE\\2Pint Software\\', '')\$($_.Name)" } | Select-Object -First 6) -join ", "
        Add-Finding -Area "8" -Check "Client-side deployment state in the registry" -Status "Info" -Detail "$($ClientStateRows.Count) value(s) left out of the report ($ClientStateNames). They were written when this server was deployed with DeployR. Set `$ExcludeClientStateRegistry = `$false to include them"
    }
}

# Every registry value with Thumbprint in the name is a certificate reference
foreach ($Row in $RegistryDump) {
    if ($Row.Name -match '(?i)thumbprint') {
        $Thumbprint = ConvertTo-Thumbprint $Row.Value
        if ($Thumbprint) {
            $ThumbprintReferences.Add([PSCustomObject]@{ Source = "Registry"; Location = "$($Row.Key)\$($Row.Name)"; Thumbprint = $Thumbprint })
        }
    }
}

# DeployR values used by several sections
$DeployRHttpsPort = 7281
$DeployRHttpPort = 0
$DeployRContentPath = $null
if ($DeployRSettings) {
    if ("$($DeployRSettings.HttpsPort)" -match '^\d+$' -and [int]$DeployRSettings.HttpsPort -gt 0) { $DeployRHttpsPort = [int]$DeployRSettings.HttpsPort }
    if ("$($DeployRSettings.HttpPort)" -match '^\d+$') { $DeployRHttpPort = [int]$DeployRSettings.HttpPort }
    if ($DeployRSettings.ContentLocation) { $DeployRContentPath = [Environment]::ExpandEnvironmentVariables($DeployRSettings.ContentLocation).TrimEnd('\') }
}

#--------------------------------
# 3.1 Servers and infrastructure
#--------------------------------

Write-Step "3.1 Servers and infrastructure"
try {
    $Os = Get-CimInstance -ClassName Win32_OperatingSystem
    $Cs = Get-CimInstance -ClassName Win32_ComputerSystem
    $Cpu = @(Get-CimInstance -ClassName Win32_Processor)
    $CurrentVersion = Get-ItemProperty -Path "HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion"
    $IpConfigs = @(Get-NetIPConfiguration -ErrorAction SilentlyContinue | Where-Object { $_.IPv4Address })
    $IPv4 = @($IpConfigs | ForEach-Object { $_.IPv4Address | ForEach-Object { $_.IPAddress } })

    Add-Block -Section "3.1" -Title "Server" -Data ([ordered]@{
        "DeployR server FQDN"     = $Fqdn
        "Computer name"           = $env:COMPUTERNAME
        "IP address"              = ($IPv4 -join ", ")
        "Operating system"        = $Os.Caption
        "OS version"              = "$($CurrentVersion.DisplayVersion) (build $($Os.BuildNumber).$($CurrentVersion.UBR))"
        "Installation type"       = $CurrentVersion.InstallationType
        "Active Directory domain" = $(if ($Cs.PartOfDomain) { $Cs.Domain } else { "Not domain joined (workgroup $($Cs.Workgroup))" })
        "Manufacturer / model"    = "$($Cs.Manufacturer) / $($Cs.Model)"
        "Processors"              = "$($Cpu.Count) x $("$($Cpu[0].Name)".Trim()), $($Cs.NumberOfLogicalProcessors) logical processors"
        "Memory"                  = ("{0:N0} GB" -f ($Cs.TotalPhysicalMemory / 1GB))
        "Time zone"               = (Get-TimeZone).DisplayName
        "Last boot"               = $Os.LastBootUpTime
        "System volume"           = $env:SystemDrive
    })

    $Adapters = foreach ($Config in $IpConfigs) {
        [PSCustomObject]@{
            Interface      = $Config.InterfaceAlias
            IPv4Address    = (@($Config.IPv4Address | ForEach-Object { "$($_.IPAddress)/$($_.PrefixLength)" }) -join ", ")
            DefaultGateway = (@($Config.IPv4DefaultGateway | ForEach-Object { $_.NextHop }) -join ", ")
            DnsServers     = (@($Config.DNSServer | Where-Object { $_.AddressFamily -eq 2 } | ForEach-Object { $_.ServerAddresses }) -join ", ")
            DHCP           = $Config.NetIPv4Interface.Dhcp
        }
    }
    Add-Block -Section "3.1" -Title "Network adapters" -Data $Adapters

    $Volumes = @(Get-Volume -ErrorAction SilentlyContinue | Where-Object { $_.DriveLetter -and "$($_.DriveType)" -eq "Fixed" } | Sort-Object DriveLetter | ForEach-Object {
        [PSCustomObject]@{
            Volume      = "$($_.DriveLetter):"
            Role        = $(if ("$($_.DriveLetter):" -eq $env:SystemDrive) { "System" } else { "Data" })
            Label       = $_.FileSystemLabel
            FileSystem  = $_.FileSystem
            SizeGB      = [math]::Round($_.Size / 1GB, 1)
            FreeGB      = [math]::Round($_.SizeRemaining / 1GB, 1)
            FreePercent = $(if ($_.Size) { [math]::Round(100 * $_.SizeRemaining / $_.Size, 0) } else { 0 })
        }
    })
    Add-Block -Section "3.1" -Title "Volumes" -Data $Volumes
    foreach ($Volume in $Volumes) {
        if ($Volume.FreePercent -lt 15) { Add-Finding -Area "3.1" -Check "Free space on $($Volume.Volume)" -Status "Warning" -Detail "$($Volume.FreeGB) GB free ($($Volume.FreePercent) percent)" }
    }
    if (@($Volumes | Where-Object { $_.Role -eq "Data" }).Count -eq 0) {
        Add-Finding -Area "3.1" -Check "Data volume" -Status "Info" -Detail "No separate data volume found, content and databases share the system volume"
    }
}
catch { Add-Issue -Area "3.1" -Message (Get-ErrorText $_) }

#--------------------------------
# 5. SQL Server configuration (read first, the SQL ports are used in 3.2)
#--------------------------------

Write-Step "5. SQL Server configuration"
$SqlInstances = @()
try {
    $SqlRegRoot = "HKLM:\SOFTWARE\Microsoft\Microsoft SQL Server"
    $InstanceNames = @((Get-ItemProperty -Path $SqlRegRoot -ErrorAction SilentlyContinue).InstalledInstances | Where-Object { $_ })
    foreach ($InstanceName in $InstanceNames) {
        $InstanceId = (Get-ItemProperty -Path "$SqlRegRoot\Instance Names\SQL" -ErrorAction SilentlyContinue).$InstanceName
        if (-not $InstanceId) { continue } # Not a Database Engine instance (for example Reporting Services only)
        $Setup = Get-ItemProperty -Path "$SqlRegRoot\$InstanceId\Setup" -ErrorAction SilentlyContinue
        $ServerKey = Get-ItemProperty -Path "$SqlRegRoot\$InstanceId\MSSQLServer" -ErrorAction SilentlyContinue
        $TcpKey = Get-ItemProperty -Path "$SqlRegRoot\$InstanceId\MSSQLServer\SuperSocketNetLib\Tcp" -ErrorAction SilentlyContinue
        $TcpAll = Get-ItemProperty -Path "$SqlRegRoot\$InstanceId\MSSQLServer\SuperSocketNetLib\Tcp\IPAll" -ErrorAction SilentlyContinue
        $NpKey = Get-ItemProperty -Path "$SqlRegRoot\$InstanceId\MSSQLServer\SuperSocketNetLib\Np" -ErrorAction SilentlyContinue
        $ServiceName = if ($InstanceName -eq "MSSQLSERVER") { "MSSQLSERVER" } else { "MSSQL`$$InstanceName" }
        $Service = $AllServices | Where-Object { $_.Name -eq $ServiceName } | Select-Object -First 1
        $Major = 0
        if ("$($Setup.Version)" -match '^(\d+)\.') { $Major = [int]$Matches[1] }
        $ProductName = switch ($Major) {
            17      { "SQL Server 2025" }
            16      { "SQL Server 2022" }
            15      { "SQL Server 2019" }
            14      { "SQL Server 2017" }
            13      { "SQL Server 2016" }
            default { "SQL Server (version $($Setup.Version))" }
        }
        $SqlInstances += [PSCustomObject]@{
            InstanceName      = $InstanceName
            InstanceId        = $InstanceId
            ConnectTo         = $(if ($InstanceName -eq "MSSQLSERVER") { $env:COMPUTERNAME } else { "$($env:COMPUTERNAME)\$InstanceName" })
            ProductName       = $ProductName
            Edition           = $Setup.Edition
            Version           = $Setup.Version
            PatchLevel        = $Setup.PatchLevel
            InstanceRoot      = $Setup.SQLPath
            DataRoot          = $Setup.SQLDataRoot
            DefaultData       = $ServerKey.DefaultData
            DefaultLog        = $ServerKey.DefaultLog
            LoginMode         = $(switch ($ServerKey.LoginMode) { 1 { "Windows authentication" } 2 { "Mixed mode (SQL Server and Windows authentication)" } default { "Unknown" } })
            TcpEnabled        = $(if ($TcpKey.Enabled -eq 1) { "Yes" } else { "No" })
            TcpDynamicPort    = $TcpAll.TcpDynamicPorts
            TcpStaticPort     = $TcpAll.TcpPort
            NamedPipesEnabled = $(if ($NpKey.Enabled -eq 1) { "Yes" } else { "No" })
            ServiceName       = $ServiceName
            Service           = $Service
        }
    }

    if ($SqlInstances.Count -eq 0) {
        Add-Block -Section "5" -Title "SQL Server" -Data @() -Note "No local SQL Server Database Engine instance found. Normal when DeployR uses SQLite or a remote SQL Server."
    }

    foreach ($Instance in $SqlInstances) {
        $ServiceRow = $null
        if ($Instance.Service) { $ServiceRow = ConvertTo-ServiceRow $Instance.Service }
        Add-Block -Section "5" -Title "Instance $($Instance.InstanceName)" -Data ([ordered]@{
            "Edition"                    = "$($Instance.ProductName) $($Instance.Edition)"
            "Version / patch level"      = "$($Instance.Version) / $($Instance.PatchLevel)"
            "Instance name"              = $Instance.InstanceName
            "Connect using"              = $Instance.ConnectTo
            "Instance root directory"    = $Instance.InstanceRoot
            "Data root directory"        = $Instance.DataRoot
            "Default data folder"        = $Instance.DefaultData
            "Default log folder"         = $Instance.DefaultLog
            "Authentication mode"        = $Instance.LoginMode
            "TCP/IP enabled"             = $Instance.TcpEnabled
            "TCP dynamic port (IPAll)"   = $Instance.TcpDynamicPort
            "TCP static port (IPAll)"    = $Instance.TcpStaticPort
            "Named Pipes enabled"        = $Instance.NamedPipesEnabled
            "SQL Server service"         = $Instance.ServiceName
            "Service state"              = $(if ($ServiceRow) { $ServiceRow.State } else { "Not found" })
            "Service startup type"       = $(if ($ServiceRow) { $ServiceRow.StartType } else { "" })
            "Service account"            = $(if ($ServiceRow) { $ServiceRow.Account } else { "" })
        })

        if ($ServiceRow -and $ServiceRow.StartType -eq "Automatic (Delayed Start)") {
            Add-Finding -Area "5" -Check "SQL Server service startup type ($($Instance.InstanceName))" -Status "Warning" -Detail "Automatic (Delayed Start). Set to Automatic so the database is available before the DeployR service starts"
        }
        elseif ($ServiceRow -and $ServiceRow.StartType -eq "Automatic") {
            Add-Finding -Area "5" -Check "SQL Server service startup type ($($Instance.InstanceName))" -Status "OK" -Detail "Automatic"
        }
        if ("$($Instance.DataRoot)".StartsWith($env:SystemDrive, [StringComparison]::OrdinalIgnoreCase)) {
            Add-Finding -Area "5" -Check "SQL data root ($($Instance.InstanceName))" -Status "Info" -Detail "$($Instance.DataRoot) is on the system volume"
        }

        if ($QuerySQL -and $ServiceRow -and $ServiceRow.State -eq "Running") {
            $Master = Get-SqlConnectionString -Server $Instance.ConnectTo
            try {
                $Properties = @(Invoke-SqlQuery -ConnectionString $Master -Query @"
SELECT CONVERT(nvarchar(128), SERVERPROPERTY('ProductVersion')) AS ProductVersion,
       CONVERT(nvarchar(128), SERVERPROPERTY('ProductLevel')) AS ProductLevel,
       CONVERT(nvarchar(128), SERVERPROPERTY('ProductUpdateLevel')) AS ProductUpdateLevel,
       CONVERT(nvarchar(128), SERVERPROPERTY('Edition')) AS Edition,
       CONVERT(nvarchar(128), SERVERPROPERTY('Collation')) AS Collation,
       CASE CONVERT(int, SERVERPROPERTY('IsIntegratedSecurityOnly')) WHEN 1 THEN 'Windows authentication' ELSE 'Mixed mode' END AS AuthenticationMode,
       (SELECT CONVERT(int, value_in_use) FROM sys.configurations WHERE name = 'max server memory (MB)') AS MaxServerMemoryMB
"@)
                Add-Block -Section "5" -Title "Instance $($Instance.InstanceName): server properties (from SQL)" -Data $Properties
                foreach ($Property in $Properties) {
                    if ("$($Property.ProductLevel)" -eq "RTM" -and [string]::IsNullOrEmpty("$($Property.ProductUpdateLevel)")) {
                        Add-Finding -Area "5" -Check "SQL Server patch level ($($Instance.InstanceName))" -Status "Warning" -Detail "$($Property.ProductVersion) RTM, no cumulative update installed"
                    }
                    elseif ($Property.ProductUpdateLevel) {
                        Add-Finding -Area "5" -Check "SQL Server patch level ($($Instance.InstanceName))" -Status "Info" -Detail "$($Property.ProductVersion) $($Property.ProductLevel) $($Property.ProductUpdateLevel)"
                    }
                }

                $Databases = @(Invoke-SqlQuery -ConnectionString $Master -Query @"
SELECT d.name AS DatabaseName, d.state_desc AS State, d.recovery_model_desc AS RecoveryModel,
       SUSER_SNAME(d.owner_sid) AS Owner, d.create_date AS Created,
       CAST(SUM(CASE WHEN mf.type = 0 THEN CAST(mf.size AS bigint) ELSE 0 END) * 8 / 1024.0 AS decimal(18,1)) AS DataMB,
       CAST(SUM(CASE WHEN mf.type = 1 THEN CAST(mf.size AS bigint) ELSE 0 END) * 8 / 1024.0 AS decimal(18,1)) AS LogMB
FROM sys.databases d
JOIN sys.master_files mf ON mf.database_id = d.database_id
WHERE d.database_id > 4
GROUP BY d.name, d.state_desc, d.recovery_model_desc, d.owner_sid, d.create_date
ORDER BY d.name
"@)
                # Check if NT AUTHORITY\SYSTEM is db_owner in each database (sysadmin members are dbo in every database)
                foreach ($Database in $Databases) {
                    $SystemDbOwner = ""
                    try {
                        $Result = @(Invoke-SqlQuery -ConnectionString (Get-SqlConnectionString -Server $Instance.ConnectTo -Database $Database.DatabaseName) -Query @"
SELECT CASE WHEN EXISTS (
    SELECT 1 FROM sys.database_principals dp
    JOIN sys.database_role_members drm ON dp.principal_id = drm.member_principal_id
    JOIN sys.database_principals r ON drm.role_principal_id = r.principal_id
    WHERE dp.sid = SUSER_SID(N'NT AUTHORITY\SYSTEM') AND r.name = 'db_owner')
  OR EXISTS (SELECT 1 FROM sys.database_principals WHERE name = 'dbo' AND sid = SUSER_SID(N'NT AUTHORITY\SYSTEM'))
  THEN 'Yes' ELSE 'No' END AS SystemIsDbOwner
"@)
                        $SystemDbOwner = $Result[0].SystemIsDbOwner
                    }
                    catch {
                        $SystemDbOwner = "Could not check"
                        Write-Log -Message "Could not check db_owner in $($Database.DatabaseName): $(Get-ErrorText $_)" -Type 2
                    }
                    $Database | Add-Member -NotePropertyName "SystemDbOwner" -NotePropertyValue $SystemDbOwner
                }
                Add-Block -Section "5" -Title "Instance $($Instance.InstanceName): databases" -Data $Databases -Note "SystemDbOwner: NT AUTHORITY\SYSTEM is mapped to db_owner or dbo in the database"

                $Files = @(Invoke-SqlQuery -ConnectionString $Master -Query "SELECT DB_NAME(database_id) AS DatabaseName, type_desc AS FileType, name AS LogicalName, physical_name AS PhysicalPath FROM sys.master_files ORDER BY DB_NAME(database_id), type")
                Add-Block -Section "5" -Title "Instance $($Instance.InstanceName): database files" -Data $Files

                $RoleMembers = @(Invoke-SqlQuery -ConnectionString $Master -Query @"
SELECT r.name AS ServerRole, m.name AS Member, m.type_desc AS MemberType
FROM sys.server_role_members srm
JOIN sys.server_principals r ON r.principal_id = srm.role_principal_id
JOIN sys.server_principals m ON m.principal_id = srm.member_principal_id
WHERE r.name IN ('sysadmin', 'dbcreator', 'securityadmin')
ORDER BY r.name, m.name
"@)
                Add-Block -Section "5" -Title "Instance $($Instance.InstanceName): server role members (SQL administrators)" -Data $RoleMembers
                $SystemRoles = @($RoleMembers | Where-Object { $_.Member -eq "NT AUTHORITY\SYSTEM" } | ForEach-Object { $_.ServerRole })
                if ($SystemRoles.Count -gt 0) {
                    Add-Finding -Area "5" -Check "NT AUTHORITY\SYSTEM server roles ($($Instance.InstanceName))" -Status "OK" -Detail ($SystemRoles -join ", ")
                }
                else {
                    Add-Finding -Area "5" -Check "NT AUTHORITY\SYSTEM server roles ($($Instance.InstanceName))" -Status "Warning" -Detail "Not a member of dbcreator or sysadmin. The product installers create their databases as SYSTEM"
                }

                $Backups = @(Invoke-SqlQuery -ConnectionString $Master -Query @"
SELECT d.name AS DatabaseName,
       MAX(CASE WHEN b.type = 'D' THEN b.backup_finish_date END) AS LastFullBackup,
       MAX(CASE WHEN b.type = 'L' THEN b.backup_finish_date END) AS LastLogBackup
FROM sys.databases d
LEFT JOIN msdb.dbo.backupset b ON b.database_name = d.name
WHERE d.database_id > 4
GROUP BY d.name
ORDER BY d.name
"@)
                Add-Block -Section "5" -Title "Instance $($Instance.InstanceName): last database backups" -Data $Backups -Note "Also used in 12.7 Backup and recovery"
                foreach ($Backup in $Backups) {
                    if (-not $Backup.LastFullBackup) {
                        Add-Finding -Area "12.7" -Check "SQL backup of $($Backup.DatabaseName)" -Status "Warning" -Detail "No full backup recorded in msdb"
                    }
                }
            }
            catch {
                Add-Issue -Area "5" -Message "SQL queries against $($Instance.ConnectTo) failed: $(Get-ErrorText $_)"
            }
        }
        elseif ($QuerySQL) {
            Add-Issue -Area "5" -Message "SQL Server service for $($Instance.InstanceName) is not running, SQL queries skipped"
        }
    }

    # SQL Server Browser
    $Browser = $AllServices | Where-Object { $_.Name -eq "SQLBrowser" } | Select-Object -First 1
    if ($Browser) {
        $BrowserRow = ConvertTo-ServiceRow $Browser
        Add-Block -Section "5" -Title "SQL Server Browser" -Data ([ordered]@{ "State" = $BrowserRow.State; "Startup type" = $BrowserRow.StartType; "Account" = $BrowserRow.Account })
        if (@($SqlInstances | Where-Object { $_.InstanceName -ne "MSSQLSERVER" }).Count -gt 0) {
            if ($BrowserRow.StartType -eq "Automatic" -and $BrowserRow.State -eq "Running") {
                Add-Finding -Area "5" -Check "SQL Server Browser" -Status "OK" -Detail "Automatic and running (required for named instance resolution)"
            }
            else {
                Add-Finding -Area "5" -Check "SQL Server Browser" -Status "Warning" -Detail "$($BrowserRow.StartType), $($BrowserRow.State). Named instances need the Browser service set to Automatic"
            }
        }
    }
}
catch { Add-Issue -Area "5" -Message (Get-ErrorText $_) }

#--------------------------------
# 3.2 Service ports
#--------------------------------

Write-Step "3.2 Service ports"
$PortList = New-Object System.Collections.Generic.List[object]
try {
    $PortList.Add([PSCustomObject]@{ Service = "DeployR client URL"; Port = $DeployRHttpsPort; Protocol = "TCP"; Purpose = "Used by the deployment client in WinPE and full OS" })
    if ($DeployRHttpPort -gt 0) {
        $PortList.Add([PSCustomObject]@{ Service = "DeployR HTTP"; Port = $DeployRHttpPort; Protocol = "TCP"; Purpose = "DeployR HTTP endpoint (HttpPort)" })
    }
    foreach ($Port in $ServicePorts) { $PortList.Add($Port) }
    foreach ($Instance in $SqlInstances) {
        foreach ($PortValue in @("$($Instance.TcpDynamicPort)" -split ',') + @("$($Instance.TcpStaticPort)" -split ',')) {
            if ($PortValue.Trim() -match '^\d+$' -and [int]$PortValue.Trim() -gt 0) {
                $PortList.Add([PSCustomObject]@{ Service = "SQL Server ($($Instance.InstanceName))"; Port = [int]$PortValue.Trim(); Protocol = "TCP"; Purpose = "Database connections" })
            }
        }
    }

    $TcpListeners = @(Get-NetTCPConnection -State Listen -ErrorAction SilentlyContinue)
    $UdpEndpoints = @(Get-NetUDPEndpoint -ErrorAction SilentlyContinue)
    $ProcessNames = @{}
    foreach ($Process in Get-Process) { $ProcessNames[[int]$Process.Id] = $Process.ProcessName }

    $InboundRules = @(Get-NetFirewallRule -PolicyStore ActiveStore -Direction Inbound -Enabled True -Action Allow -ErrorAction SilentlyContinue)
    $PortFilters = @{}
    foreach ($Filter in @($InboundRules | Get-NetFirewallPortFilter -ErrorAction SilentlyContinue)) { $PortFilters[$Filter.InstanceID] = $Filter }
    $FirewallProfiles = @(Get-NetFirewallProfile -ErrorAction SilentlyContinue)
    $FirewallEnabled = @($FirewallProfiles | Where-Object { $_.Enabled }).Count -gt 0

    $PortRows = foreach ($Port in $PortList) {
        if ($Port.Protocol -eq "TCP") { $Listeners = @($TcpListeners | Where-Object { $_.LocalPort -eq $Port.Port }) }
        else { $Listeners = @($UdpEndpoints | Where-Object { $_.LocalPort -eq $Port.Port }) }
        $Processes = @($Listeners | ForEach-Object {
            if ($_.OwningProcess -eq 4) { "System (HTTP.sys)" } else { $ProcessNames[[int]$_.OwningProcess] }
        } | Sort-Object -Unique) -join ", "
        $Addresses = @($Listeners | ForEach-Object { $_.LocalAddress } | Sort-Object -Unique) -join ", "
        $Rules = @($InboundRules | Where-Object {
            $PortFilters.ContainsKey($_.InstanceID) -and
            $PortFilters[$_.InstanceID].Protocol -eq $Port.Protocol -and
            (Test-FirewallPortSpec -Spec $PortFilters[$_.InstanceID].LocalPort -Port $Port.Port)
        } | ForEach-Object { $_.DisplayName } | Sort-Object -Unique)

        if ($Listeners.Count -gt 0 -and $Rules.Count -eq 0 -and $FirewallEnabled -and $Port.Port -notin @(1434)) {
            Add-Finding -Area "3.2" -Check "Firewall rule for $($Port.Service) $($Port.Protocol) $($Port.Port)" -Status "Warning" -Detail "The port is in use, but no enabled inbound allow rule names it (program based rules are not checked)"
        }

        [PSCustomObject]@{
            Service       = $Port.Service
            Port          = $Port.Port
            Protocol      = $Port.Protocol
            Purpose       = $Port.Purpose
            Listening     = $(if ($Listeners.Count -gt 0) { "Yes" } else { "No" })
            ListeningOn   = $Addresses
            Process       = $Processes
            FirewallRules = ($Rules -join "; ")
        }
    }
    Add-Block -Section "3.2" -Title "Service ports" -Data $PortRows -Note "Listening = the port is open on this server now. Ports for products not installed show No. ListeningOn 0.0.0.0 or :: means all interfaces."

    $ProfileRows = foreach ($FirewallProfile in $FirewallProfiles) {
        [PSCustomObject]@{
            Profile               = $FirewallProfile.Name
            Enabled               = $FirewallProfile.Enabled
            DefaultInboundAction  = $FirewallProfile.DefaultInboundAction
            DefaultOutboundAction = $FirewallProfile.DefaultOutboundAction
        }
    }
    Add-Block -Section "3.2" -Title "Windows Firewall profiles" -Data $ProfileRows
    $ActiveProfiles = @(Get-NetConnectionProfile -ErrorAction SilentlyContinue | ForEach-Object {
        [PSCustomObject]@{ Interface = $_.InterfaceAlias; Network = $_.Name; NetworkCategory = $_.NetworkCategory }
    })
    Add-Block -Section "3.2" -Title "Network profile per interface" -Data $ActiveProfiles

    # All other enabled inbound allow rules created by the 2Pint installers
    $TwoPintRules = @($InboundRules | Where-Object { $_.DisplayName -match '2Pint|StifleR|DeployR|iPXE|2PXE|ActionHub' } | ForEach-Object {
        $Filter = $PortFilters[$_.InstanceID]
        [PSCustomObject]@{
            Rule      = $_.DisplayName
            Protocol  = $(if ($Filter) { $Filter.Protocol } else { "" })
            LocalPort = $(if ($Filter) { @($Filter.LocalPort) -join "," } else { "" })
            Profile   = "$($_.Profile)"
            Source    = "$($_.PolicyStoreSourceType)"
        }
    })
    Add-Block -Section "3.2" -Title "Firewall rules with 2Pint product names" -Data $TwoPintRules
}
catch { Add-Issue -Area "3.2" -Message (Get-ErrorText $_) }

#--------------------------------
# 6.3 IIS publishing (read before the network boot services, the vdir paths are used in 4.4)
# Reads applicationHost.config with SelectNodes and GetAttribute only. Version 1.0 used the PowerShell XML
# property adapter, which failed in PowerShell 7 with "Argument types do not match"
#--------------------------------

Write-Step "6.3 IIS publishing"
$IisVirtualDirectories = @()
$AppHostConfig = "$env:windir\System32\inetsrv\config\applicationHost.config"
if (-not (Test-Path -LiteralPath $AppHostConfig)) {
    Add-Block -Section "6.3" -Title "IIS" -Data @() -Note "IIS is not installed on this server."
}
else {
    $AppHost = $null
    try {
        $AppHost = New-Object System.Xml.XmlDocument
        $AppHost.Load($AppHostConfig)
    }
    catch {
        Add-Issue -Area "6.3" -Message "Could not read $($AppHostConfig): $(Get-ErrorText $_)"
        $AppHost = $null
    }

    if ($AppHost) {
        $BindingRows = New-Object System.Collections.Generic.List[object]
        $VdirRows = New-Object System.Collections.Generic.List[object]
        $WebConfigs = New-Object System.Collections.Generic.List[object]

        # Sites, bindings and virtual directories
        try {
            foreach ($Site in @($AppHost.SelectNodes("/configuration/system.applicationHost/sites/site"))) {
                $SiteName = $Site.GetAttribute("name")
                foreach ($Binding in @($Site.SelectNodes("bindings/binding"))) {
                    $Protocol = $Binding.GetAttribute("protocol")
                    $BindingInformation = $Binding.GetAttribute("bindingInformation")
                    $Certificate = ""
                    if ($Protocol -eq "https") { $Certificate = Get-IisBindingCertificate -BindingInformation $BindingInformation }
                    $BindingRows.Add([PSCustomObject]@{
                        Site        = $SiteName
                        Protocol    = $Protocol
                        Binding     = $BindingInformation
                        SslFlags    = $Binding.GetAttribute("sslFlags")
                        Certificate = $Certificate
                    })
                }
                foreach ($Application in @($Site.SelectNodes("application"))) {
                    $ApplicationPath = $Application.GetAttribute("path")
                    foreach ($Vdir in @($Application.SelectNodes("virtualDirectory"))) {
                        $VdirPath = $Vdir.GetAttribute("path")
                        $PhysicalPath = [Environment]::ExpandEnvironmentVariables($Vdir.GetAttribute("physicalPath"))
                        $Exists = $false
                        if ($PhysicalPath) { $Exists = Test-Path -LiteralPath $PhysicalPath }
                        $VdirRows.Add([PSCustomObject]@{
                            Site             = $SiteName
                            Application      = $ApplicationPath
                            VirtualDirectory = $VdirPath
                            PhysicalPath     = $PhysicalPath
                            Exists           = $Exists
                        })
                        if ($Exists) {
                            $WebConfig = Join-Path -Path $PhysicalPath -ChildPath "web.config"
                            if (Test-Path -LiteralPath $WebConfig) {
                                $WebConfigs.Add([PSCustomObject]@{ Source = "web.config ($SiteName$VdirPath)"; Path = $WebConfig })
                            }
                        }
                    }
                }
            }
            # ToArray(), not @($VdirRows). @() around a List[object] failed in PowerShell 7 with "Argument types do not match"
            $IisVirtualDirectories = $VdirRows.ToArray()
            Write-Log -Message "IIS: $($BindingRows.Count) binding(s), $($VdirRows.Count) virtual directories"
            Add-Block -Section "6.3" -Title "Site bindings" -Data $BindingRows -Note "Certificate = the thumbprint bound in HTTP.sys for the https binding"
            Add-Block -Section "6.3" -Title "Virtual directories" -Data $VdirRows

            if (@($BindingRows | Where-Object { $_.Protocol -eq "https" }).Count -eq 0) {
                Add-Finding -Area "6.3" -Check "IIS HTTPS binding" -Status "Info" -Detail "No https binding on any site"
            }
            if (@($VdirRows | Where-Object { $_.VirtualDirectory -match '(?i)remoteinstall' }).Count -eq 0) {
                Add-Finding -Area "6.3" -Check "IIS Remoteinstall virtual directory" -Status "Info" -Detail "No virtual directory named Remoteinstall (only needed when IIS publishes the boot content)"
            }
        }
        catch { Add-Issue -Area "6.3" -Message "IIS sites and virtual directories: $(Get-ErrorText $_)" }

        # MIME types: server level, location tags in applicationHost.config, and web.config files of the sites and virtual directories
        try {
            $MimeMaps = New-Object System.Collections.Generic.List[object]
            foreach ($Map in @($AppHost.SelectNodes("/configuration/system.webServer/staticContent/mimeMap"))) {
                $MimeMaps.Add([PSCustomObject]@{ Extension = $Map.GetAttribute("fileExtension"); MimeType = $Map.GetAttribute("mimeType"); Source = "applicationHost.config (server)" })
            }
            foreach ($Location in @($AppHost.SelectNodes("/configuration/location"))) {
                $LocationPath = $Location.GetAttribute("path")
                foreach ($Map in @($Location.SelectNodes("system.webServer/staticContent/mimeMap"))) {
                    $MimeMaps.Add([PSCustomObject]@{ Extension = $Map.GetAttribute("fileExtension"); MimeType = $Map.GetAttribute("mimeType"); Source = "applicationHost.config ($LocationPath)" })
                }
            }
            foreach ($WebConfig in $WebConfigs) {
                try {
                    $WebConfigXml = New-Object System.Xml.XmlDocument
                    $WebConfigXml.Load($WebConfig.Path)
                    foreach ($Map in @($WebConfigXml.SelectNodes("/configuration/system.webServer/staticContent/mimeMap"))) {
                        $MimeMaps.Add([PSCustomObject]@{ Extension = $Map.GetAttribute("fileExtension"); MimeType = $Map.GetAttribute("mimeType"); Source = $WebConfig.Source })
                    }
                }
                catch { Add-Issue -Area "6.3" -Message "Could not read $($WebConfig.Path): $(Get-ErrorText $_)" }
            }
            $MimeRows = New-Object System.Collections.Generic.List[object]
            foreach ($Extension in $BootMimeExtensions) {
                $Found = @($MimeMaps | Where-Object { $_.Extension -eq $Extension })
                $Configured = "No"
                if ($Found.Count -gt 0) { $Configured = "Yes" }
                $MimeRows.Add([PSCustomObject]@{
                    Extension  = $Extension
                    Configured = $Configured
                    MimeType   = (@($Found | ForEach-Object { $_.MimeType } | Sort-Object -Unique) -join ", ")
                    Source     = (@($Found | ForEach-Object { $_.Source } | Sort-Object -Unique) -join "; ")
                })
            }
            Add-Block -Section "6.3" -Title "MIME types for the boot files" -Data $MimeRows
            $MissingMime = @($MimeRows | Where-Object { $_.Configured -eq "No" } | ForEach-Object { $_.Extension })
            $RemoteinstallFolders = @($IisVirtualDirectories | Where-Object { $_.VirtualDirectory -match '(?i)remoteinstall' -and $_.Exists } | ForEach-Object { $_.PhysicalPath })
            if ($MissingMime.Count -gt 0 -and $RemoteinstallFolders.Count -gt 0) {
                # A missing MIME type only matters for file types IIS actually publishes
                $MissingInUse = New-Object System.Collections.Generic.List[string]
                $MissingNotUsed = New-Object System.Collections.Generic.List[string]
                foreach ($Extension in $MissingMime) {
                    $Found = $false
                    foreach ($Folder in $RemoteinstallFolders) {
                        if (Get-ChildItem -LiteralPath $Folder -Recurse -File -Filter "*$Extension" -ErrorAction SilentlyContinue | Select-Object -First 1) { $Found = $true; break }
                    }
                    if ($Found) { $MissingInUse.Add($Extension) } else { $MissingNotUsed.Add($Extension) }
                }
                if ($MissingInUse.Count -gt 0) {
                    Add-Finding -Area "6.3" -Check "IIS MIME types" -Status "Warning" -Detail "No MIME type for $($MissingInUse -join ' '), and the published Remoteinstall folder has files of that type. IIS does not serve them"
                }
                if ($MissingNotUsed.Count -gt 0) {
                    Add-Finding -Area "6.3" -Check "IIS MIME types" -Status "Info" -Detail "No MIME type for $($MissingNotUsed -join ' '). The published Remoteinstall folder has no files of that type today, add the MIME type if it will"
                }
            }
        }
        catch { Add-Issue -Area "6.3" -Message "IIS MIME types: $(Get-ErrorText $_)" }
    }
}

#--------------------------------
# 6.1 iPXE Anywhere Web Service and 6.2 2PXE service
#--------------------------------

$NetworkBootProducts = @(
    @{ Section = "6.1"; Name = "iPXE Anywhere Web Service"; ServiceNames = $iPXEWSServiceNames; ExeNames = $iPXEWSExeNames; DefaultInstallDir = $iPXEWSDefaultInstallDir; RegistryPatterns = @("HKLM\SOFTWARE\2Pint Software\iPXE*") }
    @{ Section = "6.2"; Name = "2PXE"; ServiceNames = $TwoPXEServiceNames; ExeNames = $TwoPXEExeNames; DefaultInstallDir = $TwoPXEDefaultInstallDir; RegistryPatterns = @("HKLM\SOFTWARE\2Pint Software\2PXE", "HKLM\SOFTWARE\2Pint Software\2PXE\*") }
)
$ProductInstallDirs = @{}
$ProductAppSettings = @{}

foreach ($Product in $NetworkBootProducts) {
    Write-Step "$($Product.Section) $($Product.Name)"
    try {
        $Service = Find-ProductService -ServiceNames $Product.ServiceNames -ExeNames $Product.ExeNames
        $ExePath = $null
        if ($Service) { $ExePath = Get-ExePathFromServicePath $Service.PathName }
        else {
            foreach ($ExeName in $Product.ExeNames) {
                $Candidate = Join-Path -Path $Product.DefaultInstallDir -ChildPath $ExeName
                if (Test-Path -LiteralPath $Candidate) { $ExePath = $Candidate; break }
            }
        }
        if (-not $ExePath) {
            Add-Block -Section $Product.Section -Title $Product.Name -Data @() -Note "$($Product.Name) is not installed on this server."
            continue
        }

        $InstallDir = Split-Path -Path $ExePath -Parent
        $ProductInstallDirs[$Product.Name] = $InstallDir
        $ServiceRow = $null
        if ($Service) { $ServiceRow = ConvertTo-ServiceRow $Service }
        $ConfigFile = "$ExePath.config"
        $HasRegistry = @($RegistryDump | Where-Object { $Key = $_.Key; @($Product.RegistryPatterns | Where-Object { $Key -like $_ }).Count -gt 0 }).Count -gt 0
        $ConfigStorage = @()
        if ($HasRegistry) { $ConfigStorage += "Registry" }
        if (Test-Path -LiteralPath $ConfigFile) { $ConfigStorage += "Config file ($(Split-Path -Path $ConfigFile -Leaf))" }

        Add-Block -Section $Product.Section -Title "$($Product.Name) installation" -Data ([ordered]@{
            "Version"              = (Get-FileVersionString $ExePath)
            "Installation folder"  = $InstallDir
            "Executable"           = (Split-Path -Path $ExePath -Leaf)
            "Service name"         = $(if ($ServiceRow) { $ServiceRow.Name } else { "No service found" })
            "Service display name" = $(if ($ServiceRow) { $ServiceRow.DisplayName } else { "" })
            "Service state"        = $(if ($ServiceRow) { $ServiceRow.State } else { "" })
            "Service startup type" = $(if ($ServiceRow) { $ServiceRow.StartType } else { "" })
            "Service account"      = $(if ($ServiceRow) { $ServiceRow.Account } else { "" })
            "Configuration stored" = ($ConfigStorage -join ", ")
        })
        if ($ServiceRow -and $ServiceRow.State -ne "Running") {
            Add-Finding -Area $Product.Section -Check "$($Product.Name) service" -Status "Warning" -Detail "Service $($ServiceRow.Name) is $($ServiceRow.State)"
        }

        Add-RegistryBlocks -Section $Product.Section -KeyPatterns $Product.RegistryPatterns -Note "Also visible in the 2Pint Config Editor (Show advanced)"

        if (Test-Path -LiteralPath $ConfigFile) {
            try {
                $AppSettings = @(Get-AppSettings -ConfigFile $ConfigFile)
                $ProductAppSettings[$Product.Name] = $AppSettings
                Add-Block -Section $Product.Section -Title "Config file: $ConfigFile" -Data $AppSettings
                foreach ($Setting in $AppSettings) {
                    if ($Setting.Setting -match '(?i)thumbprint') {
                        $Thumbprint = ConvertTo-Thumbprint $Setting.Value
                        if ($Thumbprint) { $ThumbprintReferences.Add([PSCustomObject]@{ Source = "Config file"; Location = "$(Split-Path -Path $ConfigFile -Leaf)\$($Setting.Setting)"; Thumbprint = $Thumbprint }) }
                    }
                }
            }
            catch { Add-Issue -Area $Product.Section -Message "Could not read $($ConfigFile): $(Get-ErrorText $_)" }
        }

        # Device approval settings (the approved device request limit is a security decision)
        $ApprovalRows = @($RegistryDump | Where-Object { $Key = $_.Key; (@($Product.RegistryPatterns | Where-Object { $Key -like $_ }).Count -gt 0) -and $_.Name -match '(?i)approv|pin' } | ForEach-Object {
            [PSCustomObject]@{ Source = "Registry"; Setting = $_.Name; Value = $_.Value }
        })
        if ($ProductAppSettings.ContainsKey($Product.Name)) {
            $ApprovalRows += @($ProductAppSettings[$Product.Name] | Where-Object { $_.Setting -match '(?i)approv|pin' } | ForEach-Object {
                [PSCustomObject]@{ Source = "Config file"; Setting = $_.Setting; Value = $_.Value }
            })
        }
        if ($ApprovalRows.Count -gt 0) {
            Add-Block -Section $Product.Section -Title "Device approval and PIN settings" -Data $ApprovalRows -Note "Time values are normally in seconds (604800 = seven days)"
        }
    }
    catch { Add-Issue -Area $Product.Section -Message (Get-ErrorText $_) }
}

# 2Pint root CA (imported into Trusted Root Certification Authorities, see 6.2)
try {
    $TwoPintRoots = @(Get-ChildItem -Path Cert:\LocalMachine\Root | Where-Object { $_.Subject -match '2Pint' } | ForEach-Object { Get-CertificateDetails $_.Thumbprint })
    Add-Block -Section "6.2" -Title "2Pint root CA in Trusted Root Certification Authorities" -Data $TwoPintRoots -Note "Certificates in LocalMachine\Root with 2Pint in the subject"
}
catch { Add-Issue -Area "6.2" -Message (Get-ErrorText $_) }

#--------------------------------
# 6.4 Boot script configuration
#--------------------------------

Write-Step "6.4 Boot script configuration"
try {
    $ScriptFolders = New-Object System.Collections.Generic.List[string]
    if ($ProductInstallDirs.ContainsKey("iPXE Anywhere Web Service")) {
        $ScriptFolders.Add((Join-Path -Path $ProductInstallDirs["iPXE Anywhere Web Service"] -ChildPath "Scripts"))
    }
    foreach ($Row in @($RegistryDump | Where-Object { $_.Key -like "*iPXE*" -and $_.Name -match '(?i)script' })) {
        $Candidate = [Environment]::ExpandEnvironmentVariables("$($Row.Value)")
        if ($Candidate -match '^[A-Za-z]:\\' -and (Test-Path -LiteralPath $Candidate -PathType Container)) { $ScriptFolders.Add($Candidate.TrimEnd('\')) }
    }
    $ScriptFolders = @($ScriptFolders | Sort-Object -Unique)

    if ($ScriptFolders.Count -eq 0) {
        Add-Block -Section "6.4" -Title "iPXE Anywhere scripts" -Data @() -Note "No iPXE Anywhere Web Service scripts folder found."
    }
    foreach ($Folder in $ScriptFolders) {
        if (-not (Test-Path -LiteralPath $Folder)) {
            Add-Block -Section "6.4" -Title "Scripts folder $Folder" -Data @() -Note "Folder not found."
            continue
        }
        $ScriptFiles = @(Get-ChildItem -LiteralPath $Folder -Recurse -File -ErrorAction SilentlyContinue)
        $FileRows = $ScriptFiles | Sort-Object LastWriteTime -Descending | ForEach-Object {
            [PSCustomObject]@{
                File          = $_.FullName.Substring($Folder.Length).TrimStart('\')
                SizeKB        = [math]::Round($_.Length / 1KB, 1)
                LastWriteTime = $_.LastWriteTime.ToString("yyyy-MM-dd HH:mm")
            }
        }
        Add-Block -Section "6.4" -Title "Scripts folder $Folder" -Data $FileRows -Note "Newest first. Recently changed files are normally the ones edited for DeployR."

        # Lines that point a booting device to this server or to the DeployR port
        $Patterns = @($Fqdn, ":$DeployRHttpsPort") | Where-Object { $_ } | Sort-Object -Unique
        $References = @()
        if ($ScriptFiles.Count -gt 0) {
            $References = @(Select-String -LiteralPath ($ScriptFiles | ForEach-Object { $_.FullName }) -Pattern $Patterns -SimpleMatch -ErrorAction SilentlyContinue | Select-Object -First 100 | ForEach-Object {
                $Text = Protect-Text $_.Line.Trim()
                if ($Text.Length -gt 200) { $Text = $Text.Substring(0, 200) + " ..." }
                [PSCustomObject]@{ File = $_.Path.Substring($Folder.Length).TrimStart('\'); Line = $_.LineNumber; Text = $Text }
            })
        }
        Add-Block -Section "6.4" -Title "Script lines that reference this server or port $DeployRHttpsPort" -Data $References -Note "Searched for: $($Patterns -join ', ')"
        if ($References.Count -eq 0 -and $ScriptFiles.Count -gt 0) {
            Add-Finding -Area "6.4" -Check "DeployR boot script" -Status "Info" -Detail "No script in $Folder references $Fqdn or port $DeployRHttpsPort. Check the DeployR custom script"
        }
    }
}
catch { Add-Issue -Area "6.4" -Message (Get-ErrorText $_) }

#--------------------------------
# 7. StifleR
#--------------------------------

Write-Step "7. StifleR"
$StifleRDatabaseFolders = @()
try {
    $StifleRApps = @($InstalledApps | Where-Object { $_.DisplayName -match 'StifleR' } | Sort-Object DisplayName)
    if (-not $StifleRSettings -and $StifleRApps.Count -eq 0) {
        Add-Block -Section "7" -Title "StifleR" -Data @() -Note "StifleR Server is not installed on this server."
    }
    else {
        $StifleRVersion = ""
        try { $StifleRVersion = (Get-CimInstance -Namespace root\StifleR -ClassName StifleREngine -ErrorAction Stop | Select-Object -First 1).Version }
        catch { Add-Issue -Area "7" -Message "Could not read the StifleR version from WMI (root\StifleR): $(Get-ErrorText $_)" }

        Add-Block -Section "7" -Title "Installed StifleR components" -Data ($StifleRApps | Select-Object DisplayName, DisplayVersion, InstallDate)
        if (@($StifleRApps | Where-Object { $_.DisplayName -match '^2Pint Software StifleR Client' }).Count -gt 0) {
            Add-Finding -Area "7" -Check "StifleR Client on the server" -Status "Warning" -Detail "The StifleR Client is installed on the server and must be uninstalled"
        }

        $StifleRServices = @($AllServices | Where-Object { $_.DisplayName -match 'StifleR|ActionHub' -or $_.PathName -match 'StifleR|ActionHub' } | ForEach-Object { ConvertTo-ServiceRow $_ })
        Add-Block -Section "7" -Title "StifleR services" -Data $StifleRServices
        foreach ($Row in $StifleRServices) {
            if ($Row.StartType -match 'Automatic' -and $Row.State -ne "Running") {
                Add-Finding -Area "7" -Check "Service $($Row.Name)" -Status "Warning" -Detail "Startup type $($Row.StartType), but the service is $($Row.State)"
            }
        }

        # 7.2 StifleR Server
        Add-Block -Section "7" -Title "7.2 StifleR Server" -Data ([ordered]@{
            "Version (WMI)"                          = $StifleRVersion
            "SignalR endpoint certificate thumbprint" = $StifleRSettings.WSCertificateThumbprint
            "License key"                            = (Protect-Value -Name "LicenseKeys" -Value "$($StifleRSettings.LicenseKeys)")
        }) -Note "License type and expiry date: dashboard, Administration, Licenses"

        # 7.1 Directory groups (value names vary between versions, so every value that looks like an access setting is listed)
        $GroupRows = @($RegistryDump | Where-Object { $_.Key -like "*\StifleR*" -and $_.Name -match '(?i)group|admin|reader|access|role' } | Select-Object Key, Name, Value)
        Add-Block -Section "7" -Title "7.1 Directory groups (registry values that look like access settings)" -Data $GroupRows -Note "Confirm the groups and their role (Global Admins, Global Read) in the dashboard"

        # StifleR databases
        $DatabaseRows = foreach ($ValueName in $StifleRDatabaseValues) {
            $Path = $StifleRSettings.$ValueName
            if ([string]::IsNullOrEmpty($Path)) { continue }
            $Path = [Environment]::ExpandEnvironmentVariables($Path).TrimEnd('\')
            $Exists = Test-Path -LiteralPath $Path
            $Stats = Get-FolderStats -Path $Path
            $EdbFiles = ""
            if ($Exists) { $EdbFiles = @(Get-ChildItem -LiteralPath $Path -Filter "*.edb" -File -ErrorAction SilentlyContinue | ForEach-Object { "$($_.Name) ($([math]::Round($_.Length / 1MB, 0)) MB)" }) -join ", " }
            $StifleRDatabaseFolders += [PSCustomObject]@{ Name = $ValueName; Path = $Path }
            [PSCustomObject]@{
                Database     = $ValueName
                Path         = $Path
                Exists       = $Exists
                Volume       = $(if ($Path -match '^[A-Za-z]:') { $Path.Substring(0, 2).ToUpper() } else { "" })
                SizeGB       = $Stats.SizeGB
                DatabaseFile = $EdbFiles
            }
        }
        Add-Block -Section "7" -Title "StifleR databases" -Data $DatabaseRows -Note "LocationDatabasePath is only used when upgrading from earlier StifleR versions"
        if (@($DatabaseRows | Where-Object { $_.Exists -and $_.Volume -eq $env:SystemDrive.ToUpper() }).Count -gt 0) {
            Add-Finding -Area "7.2" -Check "StifleR database location" -Status "Info" -Detail "The StifleR databases are on the system volume. Relocating them to the data volume is a recommended production change"
        }

        # 7.3 Dashboard and ActionHub
        $ServerJson = $null
        if (Test-Path -LiteralPath $DashboardServerJson) {
            try { $ServerJson = Get-Content -LiteralPath $DashboardServerJson -Raw | ConvertFrom-Json }
            catch { Add-Issue -Area "7.3" -Message "Could not read $($DashboardServerJson): $(Get-ErrorText $_)" }
        }
        Add-Block -Section "7" -Title "7.3 Dashboard" -Data ([ordered]@{
            "Dashboard URL (built in, StifleR 3.x)" = "https://$($Fqdn):9000/Dashboard"
            "Dashboard registry: ServiceUrl"         = $DashboardSettings.ServiceUrl
            "Dashboard registry: HubUrl"             = $DashboardSettings.HubUrl
            "server.json: controller"                = $(if ($ServerJson) { $ServerJson.server.controller } else { "server.json not found" })
            "server.json: hub"                       = $(if ($ServerJson) { $ServerJson.server.hub } else { "" })
        })
        foreach ($Url in @($DashboardSettings.ServiceUrl, $DashboardSettings.HubUrl)) {
            if ("$Url" -match 'localhost') { Add-Finding -Area "7.3" -Check "Dashboard URL" -Status "Warning" -Detail "$Url uses localhost, use the server FQDN" }
        }
        if ($ServerJson -and $DashboardSettings) {
            if ("$($DashboardSettings.ServiceUrl)" -ne "$($ServerJson.server.controller)" -or "$($DashboardSettings.HubUrl)" -ne "$($ServerJson.server.hub)") {
                Add-Finding -Area "7.3" -Check "Dashboard URLs" -Status "Warning" -Detail "The registry and server.json URLs are different"
            }
        }

        # BackConnectionHostNames
        $BackConnection = @((Get-ItemProperty -Path "HKLM:\SYSTEM\CurrentControlSet\Control\Lsa\MSV1_0" -Name BackConnectionHostNames -ErrorAction SilentlyContinue).BackConnectionHostNames)
        Add-Block -Section "7" -Title "Back connection host names (LSA)" -Data ([ordered]@{ "BackConnectionHostNames" = ($BackConnection -join ", ") })
        if (@($BackConnection | Where-Object { $_ -ieq $Fqdn -or $_ -ieq $env:COMPUTERNAME }).Count -gt 0) {
            Add-Finding -Area "7.3" -Check "BackConnectionHostNames" -Status "OK" -Detail ($BackConnection -join ", ")
        }
        else {
            Add-Finding -Area "7.3" -Check "BackConnectionHostNames" -Status "Warning" -Detail "$Fqdn is not listed. Opening the dashboard on the server itself can cause an authentication loop"
        }

        # Infrastructure services (DeployR, ActionHub approval) from the StifleR API
        if ($QueryStifleRApi) {
            $StifleRApiUrl = $null
            if ($DeployRSettings -and $DeployRSettings.StifleRServerApiUrl) { $StifleRApiUrl = $DeployRSettings.StifleRServerApiUrl }
            elseif ($DashboardSettings -and $DashboardSettings.ServiceUrl) { $StifleRApiUrl = $DashboardSettings.ServiceUrl }
            else { $StifleRApiUrl = "https://$($Fqdn):9000" }
            $InfraUri = "$("$StifleRApiUrl".TrimEnd('/'))/api/infrastructureService"
            try {
                $InfraResult = Invoke-RestMethod -Uri $InfraUri -UseDefaultCredentials -ErrorAction Stop
                if ($InfraResult -is [string]) {
                    Add-Issue -Area "7" -Message "$InfraUri returned a sign-in page or text instead of data. Run the script as a StifleR administrator."
                }
                else {
                    $InfraRows = @(@($InfraResult) | ForEach-Object { ConvertTo-FlatObject $_ })
                    Add-Block -Section "7" -Title "Infrastructure services (Administration, Infrastructure services)" -Data $InfraRows -Note "From $InfraUri. Type 11 = DeployR. Status 50 = Approved."
                    $DeployRInfra = @($InfraResult) | Where-Object { "$($_.type)" -eq "11" } | Select-Object -First 1
                    if ($DeployRSettings) {
                        if ($DeployRInfra -and "$($DeployRInfra.status)" -eq "50") {
                            Add-Finding -Area "8" -Check "DeployR approved in Infrastructure services" -Status "OK" -Detail "Approved, version $($DeployRInfra.version)"
                        }
                        else {
                            Add-Finding -Area "8" -Check "DeployR approved in Infrastructure services" -Status "Warning" -Detail "DeployR is not registered or not approved"
                        }
                    }
                }
            }
            catch {
                Add-Issue -Area "7" -Message "Could not query $($InfraUri): $(Get-ErrorText $_)"
            }
        }

        Add-RegistryBlocks -Section "7" -KeyPatterns @("HKLM\SOFTWARE\2Pint Software\StifleR", "HKLM\SOFTWARE\2Pint Software\StifleR\*", "HKLM\SOFTWARE\2Pint Software\ActionHub*")
    }
}
catch { Add-Issue -Area "7" -Message (Get-ErrorText $_) }

#--------------------------------
# 8. DeployR
#--------------------------------

Write-Step "8. DeployR"
$DeployRUsesSQLite = $false
$DeployRConnectionString = $null
try {
    $DeployRApps = @($InstalledApps | Where-Object { $_.DisplayName -match 'DeployR' } | Sort-Object DisplayName)
    if (-not $DeployRSettings) {
        Add-Block -Section "8" -Title "DeployR" -Data @() -Note "DeployR is not installed on this server ($DeployRSettingsKey not found)."
    }
    else {
        $DeployRService = $AllServices | Where-Object { $_.Name -eq $DeployRServiceName } | Select-Object -First 1
        $DeployRServiceRow = $null
        $DeployRInstallFolder = ""
        if ($DeployRService) {
            $DeployRServiceRow = ConvertTo-ServiceRow $DeployRService
            if ($DeployRServiceRow.Executable) { $DeployRInstallFolder = Split-Path -Path (Split-Path -Path $DeployRServiceRow.Executable -Parent) -Parent }
            if ($DeployRServiceRow.State -ne "Running") {
                Add-Finding -Area "8" -Check "DeployR service" -Status "Warning" -Detail "Service $DeployRServiceName is $($DeployRServiceRow.State)"
            }
        }
        $Edition = if (@($DeployRApps | Where-Object { $_.DisplayName -match 'Community' }).Count -gt 0) { "Community Edition" } else { "Enterprise" }

        # Database connection (SqlConnectionBy: 1 or SQLite, 2 or ServerInstanceAndDB, 3 or Advanced)
        $ConnectionBy = "$($DeployRSettings.SqlConnectionBy)"
        $ConnectionByText = switch -Regex ($ConnectionBy) {
            '^(1|SQLite)$'              { "SQLite" }
            '^(2|ServerInstanceAndDB)$' { "Server instance and database" }
            '^(3|Advanced)$'            { "Advanced (connection string)" }
            default                     { "Not set ($ConnectionBy)" }
        }
        $DeployRUsesSQLite = $ConnectionBy -match '^(1|SQLite)$'
        $DeployRSqlInstance = if ($DeployRSettings.ConnectionInstance) { $DeployRSettings.ConnectionInstance } else { ".\SQLExpress" }
        $DeployRSqlDatabase = if ($DeployRSettings.ConnectionDB) { $DeployRSettings.ConnectionDB } else { "DeployR" }
        if ($DeployRSettings.ConnectionString) { $DeployRConnectionString = $DeployRSettings.ConnectionString }
        elseif ($ConnectionBy -match '^(2|ServerInstanceAndDB)$') { $DeployRConnectionString = "Server=$DeployRSqlInstance;Database=$DeployRSqlDatabase;Trusted_Connection=True;TrustServerCertificate=True;Connection Timeout=10;" }
        elseif ($ConnectionBy -match '^(3|Advanced)$') { $DeployRConnectionString = $DeployRSettings.AdvancedConnectionString }

        $DeployRMain = [ordered]@{
            "Product"                    = (@($DeployRApps | ForEach-Object { $_.DisplayName }) -join ", ")
            "Version"                    = (@($DeployRApps | ForEach-Object { $_.DisplayVersion } | Sort-Object -Unique) -join ", ")
            "Edition"                    = $Edition
            "Service"                    = $(if ($DeployRServiceRow) { "$($DeployRServiceRow.DisplayName) ($($DeployRServiceRow.State), $($DeployRServiceRow.StartType))" } else { "Not found" })
            "Installation folder"        = $DeployRInstallFolder
            "Certificate thumbprint"     = $DeployRSettings.CertificateThumbprint
            "Certificate locate by"      = $DeployRSettings.CertificateLocateBy
            "Certificate subject name"   = $DeployRSettings.CertificateSubjectName
            "Database connection method" = $ConnectionByText
            "SQL instance and database"  = $(if ($DeployRUsesSQLite) { "Not used (SQLite)" } else { "$DeployRSqlInstance, database $DeployRSqlDatabase" })
            "Connection string"          = (Hide-ConnectionStringSecret $DeployRConnectionString)
            "Content location"           = $DeployRSettings.ContentLocation
            "Client URL"                 = $DeployRSettings.ClientURL
            "StifleR Server API URL"     = $DeployRSettings.StifleRServerApiUrl
            "HTTPS port"                 = $DeployRHttpsPort
            "HTTP port"                  = $(if ($DeployRHttpPort -gt 0) { $DeployRHttpPort } else { "Off (0)" })
            "Disconnected mode"          = $DeployRSettings.DisconnectedMode
        }
        # Values worth recording that do not have a fixed name across versions (authentication bypass, Entra ID)
        foreach ($Property in $DeployRSettings.PSObject.Properties) {
            if ($Property.Name -in $PSPropertyNames) { continue }
            if ($Property.Name -match '(?i)bypass|auth|tenant|entra|azure|aad|application|clientid|graph') {
                $DeployRMain[$Property.Name] = (Protect-Value -Name $Property.Name -Value "$($Property.Value)")
                if ($Property.Name -match '(?i)bypass' -and "$($Property.Value)" -match '^(?i:true|1)$') {
                    Add-Finding -Area "8" -Check "Bypass authentication ($($Property.Name))" -Status "Warning" -Detail "Enabled. Any device reaching the wizard can run any task sequence. Review before production use"
                }
            }
        }
        # Say so explicitly when there is no bypass value, so the documentation row is not left empty by mistake
        if (@($DeployRMain.Keys | Where-Object { $_ -match '(?i)bypass' }).Count -eq 0) {
            $DeployRMain["Bypass authentication"] = "No bypass value in GeneralSettings. Confirm the setting in Configure DeployR"
            Add-Finding -Area "8" -Check "Bypass authentication" -Status "Info" -Detail "No bypass value in $DeployRSettingsKey. Confirm the setting in Configure DeployR before writing section 8"
        }
        Add-Block -Section "8" -Title "DeployR settings" -Data $DeployRMain

        # Database test
        if ($DeployRUsesSQLite) {
            $SQLiteFile = Join-Path -Path $DeployRContentPath -ChildPath "DeployR.db"
            $SQLiteRows = foreach ($Name in @("DeployR.db", "DeployR.db-wal", "DeployR.db-shm")) {
                $File = Get-Item -LiteralPath (Join-Path -Path $DeployRContentPath -ChildPath $Name) -ErrorAction SilentlyContinue
                if ($File) { [PSCustomObject]@{ File = $File.FullName; SizeMB = [math]::Round($File.Length / 1MB, 1); LastWriteTime = $File.LastWriteTime.ToString("yyyy-MM-dd HH:mm") } }
            }
            Add-Block -Section "8" -Title "SQLite database" -Data $SQLiteRows
            if (-not (Test-Path -LiteralPath $SQLiteFile)) { Add-Finding -Area "8" -Check "DeployR database" -Status "Warning" -Detail "$SQLiteFile not found" }
        }
        elseif ($DeployRConnectionString -and $QuerySQL) {
            try {
                $Test = @(Invoke-SqlQuery -ConnectionString $DeployRConnectionString -Query "SELECT DB_NAME() AS DatabaseName, @@SERVERNAME AS ServerName")
                Add-Finding -Area "8" -Check "DeployR database connection" -Status "OK" -Detail "Connected to $($Test[0].ServerName), database $($Test[0].DatabaseName)"
            }
            catch {
                Add-Finding -Area "8" -Check "DeployR database connection" -Status "Warning" -Detail (Get-ErrorText $_)
            }
        }

        # Runtime files the server downloaded for the clients, compared with what this DeployR build expects
        $DownloadScript = if ($DeployRInstallFolder) { Join-Path -Path $DeployRInstallFolder -ChildPath "WebServer\Scripts\Download.ps1" } else { $null }
        $ExpectedDotNet = $null
        $ExpectedPwsh = $null
        if ($DownloadScript -and (Test-Path -LiteralPath $DownloadScript)) {
            $DownloadText = Get-Content -LiteralPath $DownloadScript
            $Line = $DownloadText | Select-String -Pattern '^\s*\$DotNetVersion\s*=\s*"([^"]+)"' | Select-Object -First 1
            if ($Line) { $ExpectedDotNet = $Line.Matches[0].Groups[1].Value }
            $Line = $DownloadText | Select-String -Pattern '^\s*\$PwshVersion\s*=\s*"([^"]+)"' | Select-Object -First 1
            if ($Line) { $ExpectedPwsh = $Line.Matches[0].Groups[1].Value }
        }
        $DownloadInfo = $null
        $DownloadInfoPath = if ($DeployRContentPath) { Join-Path -Path $DeployRContentPath -ChildPath "Downloads\DownloadInfo.json" } else { $null }
        if ($DownloadInfoPath -and (Test-Path -LiteralPath $DownloadInfoPath)) {
            try { $DownloadInfo = Get-Content -LiteralPath $DownloadInfoPath -Raw | ConvertFrom-Json }
            catch { Add-Issue -Area "8" -Message "Could not read $($DownloadInfoPath): $(Get-ErrorText $_)" }
        }
        Add-Block -Section "8" -Title "Client runtime downloads" -Data ([ordered]@{
            "Expected by this DeployR build (.NET / PowerShell)" = "$ExpectedDotNet / $ExpectedPwsh"
            "Downloaded (.NET / PowerShell)"                    = $(if ($DownloadInfo) { "$($DownloadInfo.DotNetVersion) / $($DownloadInfo.PowerShellVersion)" } else { "DownloadInfo.json not found" })
            "Last download"                                     = $(if ($DownloadInfo) { $DownloadInfo.LastDownloaded } else { "" })
        }) -Note "Deployed computers install these runtimes at first logon"
        if ($DownloadInfo -and $ExpectedDotNet -and $ExpectedPwsh) {
            if ("$($DownloadInfo.DotNetVersion)" -eq $ExpectedDotNet -and "$($DownloadInfo.PowerShellVersion)" -eq $ExpectedPwsh) {
                Add-Finding -Area "8" -Check "Client runtime downloads" -Status "OK" -Detail ".NET $ExpectedDotNet, PowerShell $ExpectedPwsh"
            }
            else {
                Add-Finding -Area "8" -Check "Client runtime downloads" -Status "Warning" -Detail "Downloaded .NET $($DownloadInfo.DotNetVersion) / PowerShell $($DownloadInfo.PowerShellVersion), expected .NET $ExpectedDotNet / PowerShell $ExpectedPwsh"
            }
        }

        # Last content sync
        if ($DeployRContentPath) {
            $SyncLog = Join-Path -Path $DeployRContentPath -ChildPath "Logs\Sync.log"
            if (Test-Path -LiteralPath $SyncLog) {
                $SyncItem = Get-Item -LiteralPath $SyncLog
                if (Select-String -LiteralPath $SyncLog -Pattern 'All sync scripts completed' -SimpleMatch -Quiet) {
                    Add-Finding -Area "8" -Check "Last content sync" -Status "OK" -Detail "Completed (Sync.log written $($SyncItem.LastWriteTime.ToString('yyyy-MM-dd HH:mm')))"
                }
                else {
                    Add-Finding -Area "8" -Check "Last content sync" -Status "Warning" -Detail "Sync.log does not contain 'All sync scripts completed' (written $($SyncItem.LastWriteTime.ToString('yyyy-MM-dd HH:mm')))"
                }
            }
        }

        Add-RegistryBlocks -Section "8" -KeyPatterns @("HKLM\SOFTWARE\2Pint Software\DeployR", "HKLM\SOFTWARE\2Pint Software\DeployR\*")
    }
}
catch { Add-Issue -Area "8" -Message (Get-ErrorText $_) }

#--------------------------------
# 9. Deployment content
#--------------------------------

Write-Step "9. Deployment content"
try {
    if (-not $DeployRContentPath -or -not (Test-Path -LiteralPath $DeployRContentPath)) {
        Add-Block -Section "9" -Title "Content store" -Data @() -Note "DeployR content location not found."
    }
    else {
        # Top level folders, with sizes. The total is stored so 4.4 does not measure the content store twice
        $TopFolders = @(Get-ChildItem -LiteralPath $DeployRContentPath -Directory -Force -ErrorAction SilentlyContinue)
        $TotalBytes = 0
        $TotalFiles = 0
        $FolderRows = foreach ($Folder in $TopFolders) {
            $Stats = Get-FolderStats -Path $Folder.FullName
            if ($Stats.SizeGB -ne "") { $TotalBytes += [double]$Stats.SizeGB * 1GB; $TotalFiles += [int]$Stats.Files }
            [PSCustomObject]@{ Folder = $Folder.Name; SizeGB = $Stats.SizeGB; Files = $Stats.Files; LastWriteTime = $Folder.LastWriteTime.ToString("yyyy-MM-dd HH:mm") }
        }
        if ($MeasureFolderSizes) {
            $RootFiles = @(Get-ChildItem -LiteralPath $DeployRContentPath -File -Force -ErrorAction SilentlyContinue)
            $TotalBytes += ($RootFiles | Measure-Object -Property Length -Sum).Sum
            $FolderStatsCache[$DeployRContentPath] = [PSCustomObject]@{ SizeGB = [math]::Round($TotalBytes / 1GB, 2); Files = $TotalFiles + $RootFiles.Count }
        }
        Add-Block -Section "9" -Title "Content store folders ($DeployRContentPath)" -Data $FolderRows

        if ($ListImageFiles) {
            $ImageRows = Get-ChildItem -LiteralPath $DeployRContentPath -Recurse -File -Force -ErrorAction SilentlyContinue |
                Where-Object { $_.Extension -in @(".wim", ".esd", ".iso", ".vhdx") } |
                Sort-Object FullName | ForEach-Object {
                    [PSCustomObject]@{
                        File          = $_.FullName.Substring($DeployRContentPath.Length).TrimStart('\')
                        SizeGB        = [math]::Round($_.Length / 1GB, 2)
                        LastWriteTime = $_.LastWriteTime.ToString("yyyy-MM-dd HH:mm")
                    }
                }
            Add-Block -Section "9" -Title "Image files in the content store (operating system images and boot images)" -Data $ImageRows
        }

        $LogFolder = Join-Path -Path $DeployRContentPath -ChildPath "Logs"
        if (Test-Path -LiteralPath $LogFolder) {
            $LogRows = Get-ChildItem -LiteralPath $LogFolder -File -Recurse -ErrorAction SilentlyContinue | Sort-Object LastWriteTime -Descending | Select-Object -First 25 | ForEach-Object {
                [PSCustomObject]@{ Log = $_.FullName.Substring($LogFolder.Length).TrimStart('\'); SizeKB = [math]::Round($_.Length / 1KB, 0); LastWriteTime = $_.LastWriteTime.ToString("yyyy-MM-dd HH:mm") }
            }
            Add-Block -Section "9" -Title "Most recent logs ($LogFolder)" -Data $LogRows
        }
    }

    # DeployR database tables, a quick way to see how many content items, task sequences and boot images exist
    if ($ListDeployRDatabaseTables -and $DeployRSettings) {
        if ($DeployRUsesSQLite) {
            $SQLiteFile = Join-Path -Path $DeployRContentPath -ChildPath "DeployR.db"
            if ((Test-Path -LiteralPath $SQLite3Path) -and (Test-Path -LiteralPath $SQLiteFile)) {
                $Tables = @(& $SQLite3Path -readonly $SQLiteFile "SELECT name FROM sqlite_master WHERE type='table' AND name NOT LIKE 'sqlite_%' ORDER BY name;" 2>$null)
                $TableRows = foreach ($Table in $Tables) {
                    $Count = (& $SQLite3Path -readonly $SQLiteFile "SELECT COUNT(*) FROM [$Table];" 2>$null) -join ""
                    [PSCustomObject]@{ TableName = $Table; RowCount = $Count }
                }
                Add-Block -Section "9" -Title "DeployR database tables (SQLite)" -Data $TableRows -Note "Use the row counts as a cross check when documenting content items and task sequences"
            }
            else {
                Add-Issue -Area "9" -Message "DeployR uses SQLite and sqlite3.exe was not found at $SQLite3Path, database tables not listed"
            }
        }
        elseif ($DeployRConnectionString) {
            try {
                $TableRows = @(Invoke-SqlQuery -ConnectionString $DeployRConnectionString -Query @"
SELECT s.name + '.' + t.name AS TableName, SUM(p.rows) AS [RowCount]
FROM sys.tables t
JOIN sys.schemas s ON s.schema_id = t.schema_id
JOIN sys.partitions p ON p.object_id = t.object_id AND p.index_id IN (0, 1)
GROUP BY s.name, t.name
ORDER BY s.name, t.name
"@)
                Add-Block -Section "9" -Title "DeployR database tables" -Data $TableRows -Note "Use the row counts as a cross check when documenting content items and task sequences"
            }
            catch { Add-Issue -Area "9" -Message "Could not list the DeployR database tables: $(Get-ErrorText $_)" }
        }
    }
}
catch { Add-Issue -Area "9" -Message (Get-ErrorText $_) }

#--------------------------------
# 9.1 to 9.3 DeployR objects from the DeployR database (content items, boot images, task sequences)
# Table and column names are read from the database rather than assumed. When a column is not recognized,
# the table is listed as stored, and DeployR_Database_Schema.csv shows the actual columns
#--------------------------------

$DeployRObjectsCollected = $false
if ($DocumentDeployRObjects -and $DeployRSettings) {
    Write-Step "9.1 to 9.3 DeployR objects (content items, boot images, task sequences)"
    if ($DeployRUsesSQLite) {
        Add-Issue -Area "9" -Message "DeployR uses SQLite. Content items, boot images and task sequences are only read from SQL Server, document them from the dashboard"
    }
    elseif (-not $DeployRConnectionString -or -not $QuerySQL) {
        Add-Issue -Area "9" -Message "No DeployR SQL connection (or `$QuerySQL is off), content items, boot images and task sequences not read"
    }
    else {
        try {
            $NameCandidates = @("Name", "DisplayName", "Title", "StepName", "FriendlyName")
            $VersionCandidates = @("Version", "VersionNumber", "VersionNo", "Revision")

            $DbTables = @(Invoke-SqlQuery -ConnectionString $DeployRConnectionString -Query "SELECT s.name AS SchemaName, t.name AS TableName FROM sys.tables t JOIN sys.schemas s ON s.schema_id = t.schema_id ORDER BY t.name")

            if ($ExportDeployRSchema) {
                $SchemaRows = @(Invoke-SqlQuery -ConnectionString $DeployRConnectionString -Query "SELECT TABLE_SCHEMA AS SchemaName, TABLE_NAME AS TableName, COLUMN_NAME AS ColumnName, DATA_TYPE AS DataType, CHARACTER_MAXIMUM_LENGTH AS MaxLength, IS_NULLABLE AS Nullable FROM INFORMATION_SCHEMA.COLUMNS ORDER BY TABLE_NAME, ORDINAL_POSITION")
                $SchemaRows | Export-Csv -Path (Join-Path -Path $OutputFolder -ChildPath "DeployR_Database_Schema.csv") -NoTypeInformation -Encoding UTF8
            }

            # Read the tables
            $DeployRTables = @{}
            foreach ($TableName in $DeployRObjectTables) {
                $DbTable = $DbTables | Where-Object { $_.TableName -ieq $TableName } | Select-Object -First 1
                if (-not $DbTable) { continue }
                $MaxRows = 2000
                $NewestFirst = ""
                if ($TableName -ieq "TaskSequenceRuns") {
                    $MaxRows = $MaxTaskSequenceRuns
                    $NewestFirst = '(?i)start|created|date|time'
                }
                try {
                    $DeployRTables[$TableName] = Read-DeployRTable -ConnectionString $DeployRConnectionString -Schema $DbTable.SchemaName -Table $DbTable.TableName -MaxRows $MaxRows -NewestFirstPattern $NewestFirst
                }
                catch { Add-Issue -Area "9" -Message "Could not read table $($TableName): $(Get-ErrorText $_)" }
            }
            if ($DeployRTables.Count -eq 0) {
                Add-Issue -Area "9" -Message "None of the tables in `$DeployRObjectTables were found in the DeployR database. See DeployR_Database_Schema.csv"
            }

            # ID to name lookups, and the IDs of the built-in objects
            $NameMaps = @{}
            $BuiltInIds = New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::OrdinalIgnoreCase)
            foreach ($TableName in @($DeployRTables.Keys)) {
                $Table = $DeployRTables[$TableName]
                $IdColumn = Find-Column -ColumnNames $Table.ColumnNames -Candidates @("Id")
                if (-not $IdColumn) { continue }
                $NameColumn = Find-Column -ColumnNames $Table.ColumnNames -Candidates $NameCandidates
                $Map = @{}
                foreach ($Row in $Table.Rows) {
                    $Id = "$($Row.$IdColumn)"
                    if (Test-BuiltInId $Id) { [void]$BuiltInIds.Add($Id) }
                    if ($NameColumn) { $Map[$Id] = "$($Row.$NameColumn)" }
                }
                if ($NameColumn) { $NameMaps[$TableName] = $Map }
            }

            # Version tables are named after their owner: "Windows 11 Enterprise (version 2)". A version of a built-in object is built-in too
            foreach ($TableName in @($DeployRTables.Keys)) {
                if ($TableName -notmatch 'Versions$') { continue }
                $Table = $DeployRTables[$TableName]
                $OwnerBase = $TableName -replace 'Versions$', ''
                $IdColumn = Find-Column -ColumnNames $Table.ColumnNames -Candidates @("Id")
                $OwnerColumn = Find-Column -ColumnNames $Table.ColumnNames -Candidates @("$($OwnerBase)Id")
                $VersionColumn = Find-Column -ColumnNames $Table.ColumnNames -Candidates $VersionCandidates
                if (-not $IdColumn -or -not $OwnerColumn) { continue }
                $OwnerMap = $NameMaps["$($OwnerBase)s"]
                $Map = @{}
                foreach ($Row in $Table.Rows) {
                    $Id = "$($Row.$IdColumn)"
                    $OwnerId = "$($Row.$OwnerColumn)"
                    if ($BuiltInIds.Contains($OwnerId)) { [void]$BuiltInIds.Add($Id) }
                    if ($null -ne $OwnerMap -and $OwnerMap.ContainsKey($OwnerId)) {
                        $Label = $OwnerMap[$OwnerId]
                        if ($VersionColumn) { $Label = "$Label (version $($Row.$VersionColumn))" }
                        $Map[$Id] = $Label
                    }
                }
                if ($Map.Count -gt 0) { $NameMaps[$TableName] = $Map }
            }

            # 9.1, 9.2 and 9.3 tables
            $ObjectBlocks = @(
                @{ Table = "ContentItems"; Title = "9.1 Content items"; Note = "Numeric columns such as purpose and type are DeployR internal values. Compare a few rows with the dashboard to name them." }
                @{ Table = "ContentItemVersions"; Title = "9.1 Content item versions"; Note = "Driver pack manufacturer and model, and the active version, are normally recorded per version." }
                @{ Table = "BootImages"; Title = "9.2 Boot images"; Note = "Columns that reference a content item are followed by the content item name." }
                @{ Table = "TaskSequences"; Title = "9.3 Task sequences"; Note = "" }
                @{ Table = "StepDefinitions"; Title = "9.3 Custom step definitions"; Note = "" }
            )
            foreach ($ObjectBlock in $ObjectBlocks) {
                if (-not $DeployRTables.ContainsKey($ObjectBlock.Table)) { continue }
                $Table = $DeployRTables[$ObjectBlock.Table]
                $IdColumn = Find-Column -ColumnNames $Table.ColumnNames -Candidates @("Id")
                $Rows = New-Object System.Collections.Generic.List[object]
                $Hidden = 0
                foreach ($Row in $Table.Rows) {
                    if (-not $IncludeBuiltInObjects -and $IdColumn -and $BuiltInIds.Contains("$($Row.$IdColumn)")) {
                        $Hidden++
                        continue
                    }
                    $Rows.Add((ConvertTo-ResolvedRow $Row))
                }
                $Note = $ObjectBlock.Note
                if ($Hidden -gt 0) { $Note = "$Note $Hidden built-in object(s) left out (`$IncludeBuiltInObjects).".Trim() }
                Add-Block -Section "9" -Title $ObjectBlock.Title -Data $Rows -Note $Note
            }

            # 9.3 Task sequence structure, one table per task sequence (version), steps indented under their group
            if ($DeployRTables.ContainsKey("TaskSequenceSteps") -and @($DeployRTables["TaskSequenceSteps"].Rows).Count -gt 0) {
                $Steps = $DeployRTables["TaskSequenceSteps"]
                $StepIdColumn = Find-Column -ColumnNames $Steps.ColumnNames -Candidates @("Id")
                $StepNameColumn = Find-Column -ColumnNames $Steps.ColumnNames -Candidates $NameCandidates
                $StepOwnerColumn = Find-Column -ColumnNames $Steps.ColumnNames -Candidates @("TaskSequenceVersionId", "TaskSequenceId")
                $StepOrderColumn = Find-Column -ColumnNames $Steps.ColumnNames -Candidates @("OrderNum", "Order", "SortOrder", "StepOrder", "Index", "StepIndex", "Position", "Sequence", "SequenceNumber", "Ordinal")
                $StepParentColumn = Find-Column -ColumnNames $Steps.ColumnNames -Candidates @("ParentId", "ParentStepId", "ParentTaskSequenceStepId", "GroupId")
                $StepEnabledColumn = Find-Column -ColumnNames $Steps.ColumnNames -Candidates @("Enabled", "IsEnabled", "Disabled", "IsDisabled")
                $StepDefinitionColumn = Find-Column -ColumnNames $Steps.ColumnNames -Candidates @("StepDefinitionVersionId", "StepDefinitionId")

                if (-not $StepIdColumn -or -not $StepNameColumn -or -not $StepOwnerColumn) {
                    Add-Issue -Area "9.3" -Message "The TaskSequenceSteps columns were not recognized (found: $($Steps.ColumnNames -join ', ')). The steps are listed as stored, see DeployR_Database_Schema.csv"
                    Add-Block -Section "9" -Title "9.3 Task sequence steps (as stored)" -Data @($Steps.Rows | ForEach-Object { ConvertTo-ResolvedRow $_ })
                }
                else {
                    $OwnerTableName = "TaskSequences"
                    if ($StepOwnerColumn -ieq "TaskSequenceVersionId") { $OwnerTableName = "TaskSequenceVersions" }
                    $OwnerNames = $NameMaps[$OwnerTableName]
                    $DefinitionTableName = "StepDefinitions"
                    if ($StepDefinitionColumn -ieq "StepDefinitionVersionId") { $DefinitionTableName = "StepDefinitionVersions" }
                    $DefinitionNames = $NameMaps[$DefinitionTableName]
                    $EmptyGuid = "00000000-0000-0000-0000-000000000000"
                    $Indent = ([string][char]0x00A0) * 4

                    # Only the top level steps have the task sequence (version) ID. Steps in a group point to the group
                    # (GroupId), so the task sequence of a step is the one of its top level ancestor
                    $StepById = @{}
                    foreach ($Row in $Steps.Rows) { $StepById["$($Row.$StepIdColumn)"] = $Row }
                    $StepOwner = @{}
                    foreach ($Row in $Steps.Rows) {
                        $Current = $Row
                        $Owner = "$($Current.$StepOwnerColumn)"
                        $Depth = 0
                        while ((-not $Owner -or $Owner -eq $EmptyGuid) -and $StepParentColumn -and $Depth -lt 50) {
                            $ParentId = "$($Current.$StepParentColumn)"
                            if (-not $ParentId -or -not $StepById.ContainsKey($ParentId)) { break }
                            $Current = $StepById[$ParentId]
                            $Owner = "$($Current.$StepOwnerColumn)"
                            $Depth++
                        }
                        $StepOwner["$($Row.$StepIdColumn)"] = $Owner
                    }
                    $StepGroups = @($Steps.Rows | Group-Object -Property { $StepOwner["$($_.$StepIdColumn)"] })
                    $TaskSequenceBlocks = New-Object System.Collections.Generic.List[object]
                    foreach ($StepGroup in $StepGroups) {
                        $OwnerId = $StepGroup.Name
                        if (-not $IncludeBuiltInObjects -and $BuiltInIds.Contains($OwnerId)) { continue }
                        $OwnerName = $OwnerId
                        if (-not $OwnerId -or $OwnerId -eq $EmptyGuid) { $OwnerName = "(steps not linked to a task sequence)" }
                        elseif ($null -ne $OwnerNames -and $OwnerNames.ContainsKey($OwnerId)) { $OwnerName = $OwnerNames[$OwnerId] }

                        # Parent step ID > child steps. Steps without a (known) parent are top level
                        $StepIds = New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::OrdinalIgnoreCase)
                        foreach ($Row in $StepGroup.Group) { [void]$StepIds.Add("$($Row.$StepIdColumn)") }
                        $Children = @{}
                        foreach ($Row in $StepGroup.Group) {
                            $ParentId = ""
                            if ($StepParentColumn) { $ParentId = "$($Row.$StepParentColumn)" }
                            if ($ParentId -eq $EmptyGuid -or -not $StepIds.Contains($ParentId)) { $ParentId = "" }
                            if (-not $Children.ContainsKey($ParentId)) { $Children[$ParentId] = New-Object System.Collections.Generic.List[object] }
                            $Children[$ParentId].Add($Row)
                        }

                        # Walk the tree depth first, in step order
                        $StepRows = New-Object System.Collections.Generic.List[object]
                        $Visited = New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::OrdinalIgnoreCase)
                        $Stack = New-Object System.Collections.Generic.Stack[object]
                        if ($Children.ContainsKey("")) {
                            $Roots = Get-SortedSteps -Rows $Children[""] -OrderColumn $StepOrderColumn
                            for ($i = $Roots.Count - 1; $i -ge 0; $i--) { $Stack.Push([PSCustomObject]@{ Row = $Roots[$i]; Level = 0 }) }
                        }
                        $Number = 0
                        while ($Stack.Count -gt 0) {
                            $Entry = $Stack.Pop()
                            $Row = $Entry.Row
                            $StepId = "$($Row.$StepIdColumn)"
                            if (-not $Visited.Add($StepId)) { continue }
                            $Number++
                            $StepType = ""
                            if ($StepDefinitionColumn -and $null -ne $DefinitionNames) {
                                $DefinitionId = "$($Row.$StepDefinitionColumn)"
                                if ($DefinitionNames.ContainsKey($DefinitionId)) { $StepType = $DefinitionNames[$DefinitionId] }
                            }
                            $StepRow = [ordered]@{
                                Step     = $Number
                                Name     = ($Indent * $Entry.Level) + "$($Row.$StepNameColumn)"
                                StepType = $StepType
                            }
                            if ($StepEnabledColumn) { $StepRow[$StepEnabledColumn] = $Row.$StepEnabledColumn }
                            $StepRows.Add([PSCustomObject]$StepRow)
                            if ($StepId -and $Children.ContainsKey($StepId)) {
                                $Kids = Get-SortedSteps -Rows $Children[$StepId] -OrderColumn $StepOrderColumn
                                for ($i = $Kids.Count - 1; $i -ge 0; $i--) { $Stack.Push([PSCustomObject]@{ Row = $Kids[$i]; Level = $Entry.Level + 1 }) }
                            }
                        }
                        $Note = "Steps in a group are indented under the group."
                        if (-not $StepOrderColumn) { $Note = "$Note No order column was recognized, so the steps are in database order. Check the order in the dashboard." }
                        if ($StepRows.Count -lt $StepGroup.Count) { $Note = "$Note $($StepGroup.Count - $StepRows.Count) step(s) could not be placed in the tree." }
                        $TaskSequenceBlocks.Add([PSCustomObject]@{ Name = $OwnerName; Rows = $StepRows; Note = $Note })
                    }
                    foreach ($TaskSequenceBlock in ($TaskSequenceBlocks | Sort-Object -Property Name)) {
                        Add-Block -Section "9" -Title "9.3 Task sequence steps: $($TaskSequenceBlock.Name)" -Data $TaskSequenceBlock.Rows -Note $TaskSequenceBlock.Note
                    }
                }
            }

            # Recent runs, useful evidence of tested deployments
            if ($DeployRTables.ContainsKey("TaskSequenceRuns")) {
                Add-Block -Section "9" -Title "Recent task sequence runs" -Data @($DeployRTables["TaskSequenceRuns"].Rows | ForEach-Object { ConvertTo-ResolvedRow $_ }) -Note "Newest first, at most $MaxTaskSequenceRuns runs. Empty when DeployR has cleaned up the run history."
            }

            $DeployRObjectsCollected = ($DeployRTables.Count -gt 0)
        }
        catch { Add-Issue -Area "9" -Message "DeployR objects: $(Get-ErrorText $_)" }
    }
}

#--------------------------------
# 10. Cloud integration
#--------------------------------

Write-Step "10. Cloud integration"
try {
    $EntraRows = @()
    $TenantId = ""
    $AppId = $EntraAppId
    if ($DeployRSettings) {
        foreach ($Property in $DeployRSettings.PSObject.Properties) {
            if ($Property.Name -in $PSPropertyNames) { continue }
            if ($Property.Name -match '(?i)tenant|entra|azure|aad|application|clientid|graph') {
                $EntraRows += [PSCustomObject]@{ Setting = $Property.Name; Value = (Protect-Value -Name $Property.Name -Value "$($Property.Value)") }
                $Guid = [guid]::Empty
                if ([guid]::TryParse("$($Property.Value)", [ref]$Guid)) {
                    if ($Property.Name -match '(?i)tenant') { $TenantId = "$($Property.Value)" }
                    elseif (-not $AppId -and $Property.Name -match '(?i)(application|client|app)id') { $AppId = "$($Property.Value)" }
                }
            }
        }
    }
    if ($EntraRows.Count -gt 0) {
        Add-Block -Section "10" -Title "Entra ID settings in DeployR" -Data $EntraRows -Note "The Entra ID certificate thumbprint is listed with the other certificates in 3.3"
    }
    elseif ($DeployRSettings) {
        Add-Block -Section "10" -Title "Entra ID settings in DeployR" -Data @() -Note "No tenant ID, application ID or other Entra ID value in $DeployRSettingsKey. Entra ID integration looks not configured on this server. Confirm in Configure DeployR, and leave out section 10 if it is not used."
        Add-Finding -Area "10" -Check "Entra ID integration" -Status "Info" -Detail "No Entra ID values in the DeployR settings, integration looks not configured"
    }

    if ($GatherEntraAppPermissions) {
        if (-not $AppId) {
            Add-Issue -Area "10" -Message "No application ID found in the DeployR settings, set `$EntraAppId at the top of the script"
        }
        elseif (-not (Get-Module -ListAvailable -Name Microsoft.Graph.Applications)) {
            Add-Issue -Area "10" -Message "The Graph PowerShell Module (Microsoft.Graph.Applications) is not installed, app registration not documented"
        }
        else {
            Import-Module Microsoft.Graph.Applications -ErrorAction Stop
            $ConnectParams = @{ Scopes = @("Application.Read.All"); NoWelcome = $true; ErrorAction = "Stop" }
            if ($TenantId) { $ConnectParams.TenantId = $TenantId }
            Connect-MgGraph @ConnectParams

            $App = Get-MgApplication -Filter "appId eq '$AppId'" -ErrorAction Stop | Select-Object -First 1
            $Sp = Get-MgServicePrincipal -Filter "appId eq '$AppId'" -ErrorAction Stop | Select-Object -First 1
            if (-not $App) { Add-Issue -Area "10" -Message "No app registration with application ID $AppId found in the tenant" }
            else {
                Add-Block -Section "10" -Title "10.1 App registration" -Data ([ordered]@{
                    "Application name"          = $App.DisplayName
                    "Application (client) ID"   = $App.AppId
                    "Tenant ID"                 = $TenantId
                    "Sign-in audience"          = $App.SignInAudience
                    "Certificates"              = @($App.KeyCredentials).Count
                    "Client secrets"            = @($App.PasswordCredentials).Count
                })
                $KeyRows = foreach ($Key in @($App.KeyCredentials)) {
                    [PSCustomObject]@{
                        DisplayName = $Key.DisplayName
                        Thumbprint  = $(if ($Key.CustomKeyIdentifier) { (@($Key.CustomKeyIdentifier | ForEach-Object { $_.ToString("X2") }) -join "") } else { "" })
                        Type        = $Key.Type
                        Usage       = $Key.Usage
                        ValidFrom   = $(if ($Key.StartDateTime) { $Key.StartDateTime.ToString("yyyy-MM-dd") } else { "" })
                        ValidTo     = $(if ($Key.EndDateTime) { $Key.EndDateTime.ToString("yyyy-MM-dd") } else { "" })
                    }
                }
                Add-Block -Section "10" -Title "App registration certificates" -Data $KeyRows
                foreach ($KeyRow in $KeyRows) {
                    if ($KeyRow.Thumbprint) { $ThumbprintReferences.Add([PSCustomObject]@{ Source = "Entra ID"; Location = "App registration $($App.DisplayName)"; Thumbprint = $KeyRow.Thumbprint }) }
                }
                if (@($App.PasswordCredentials).Count -gt 0) {
                    Add-Finding -Area "10.1" -Check "App registration client secrets" -Status "Info" -Detail "$(@($App.PasswordCredentials).Count) client secret(s) exist. Certificate authentication is recommended over client secrets"
                }

                if ($Sp) {
                    $ResourceCache = @{}
                    $PermissionRows = foreach ($Assignment in @(Get-MgServicePrincipalAppRoleAssignment -ServicePrincipalId $Sp.Id -All -ErrorAction Stop)) {
                        if (-not $ResourceCache.ContainsKey($Assignment.ResourceId)) {
                            $ResourceCache[$Assignment.ResourceId] = Get-MgServicePrincipal -ServicePrincipalId $Assignment.ResourceId -ErrorAction SilentlyContinue
                        }
                        $Role = $ResourceCache[$Assignment.ResourceId].AppRoles | Where-Object { $_.Id -eq $Assignment.AppRoleId } | Select-Object -First 1
                        [PSCustomObject]@{
                            Permission = $(if ($Role) { $Role.Value } else { $Assignment.AppRoleId })
                            Type       = "Application"
                            Resource   = $Assignment.ResourceDisplayName
                            Granted    = $(if ($Assignment.CreatedDateTime) { $Assignment.CreatedDateTime.ToString("yyyy-MM-dd") } else { "" })
                        }
                    }
                    Add-Block -Section "10" -Title "API permissions with admin consent" -Data ($PermissionRows | Sort-Object Resource, Permission)
                }
            }
            Disconnect-MgGraph -ErrorAction SilentlyContinue | Out-Null
        }
    }
}
catch { Add-Issue -Area "10" -Message (Get-ErrorText $_) }

#--------------------------------
# 3.3 Certificates
#--------------------------------

Write-Step "3.3 Certificates"
try {
    foreach ($Binding in $SslBindings) {
        $Thumbprint = ConvertTo-Thumbprint $Binding.CertificateHash
        if ($Thumbprint) { $ThumbprintReferences.Add([PSCustomObject]@{ Source = "HTTP.sys binding"; Location = $Binding.Binding; Thumbprint = $Thumbprint }) }
    }

    # Which service owns an HTTP.sys binding, based on the port
    $BindingRows = foreach ($Binding in $SslBindings) {
        $Owner = ""
        if ($Binding.Binding -match ':(\d+)$') {
            $BindingPort = [int]$Matches[1]
            $Owner = @($PortList | Where-Object { $_.Port -eq $BindingPort -and $_.Protocol -eq "TCP" } | ForEach-Object { $_.Service } | Sort-Object -Unique) -join ", "
        }
        [PSCustomObject]@{
            Binding          = $Binding.Binding
            Service          = $Owner
            CertificateHash  = $Binding.CertificateHash
            CertificateStore = $Binding.CertificateStore
            ApplicationId    = $Binding.ApplicationId
        }
    }
    Add-Block -Section "3.3" -Title "HTTP.sys SSL certificate bindings (netsh http show sslcert)" -Data $BindingRows

    Add-Block -Section "3.3" -Title "Where each certificate is referenced" -Data ($ThumbprintReferences | Sort-Object Thumbprint, Source, Location)

    $UniqueThumbprints = @($ThumbprintReferences | ForEach-Object { $_.Thumbprint } | Sort-Object -Unique)
    $CertificateRows = @(foreach ($Thumbprint in $UniqueThumbprints) { Get-CertificateDetails $Thumbprint })
    Add-Block -Section "3.3" -Title "Certificates" -Data $CertificateRows

    $ServerCertificates = @($CertificateRows | Where-Object { $_.Store -like "*\My" -or $_.Store -like "*\WebHosting" })
    if ($ServerCertificates.Count -eq 1) {
        Add-Finding -Area "3.3" -Check "Certificate used by the services" -Status "OK" -Detail "One certificate ($($ServerCertificates[0].Thumbprint)) is used by all services"
    }
    elseif ($ServerCertificates.Count -gt 1) {
        Add-Finding -Area "3.3" -Check "Certificate used by the services" -Status "Info" -Detail "$($ServerCertificates.Count) different certificates are referenced, see the reference table. Certificate renewal must cover each of them"
    }
    foreach ($Certificate in $CertificateRows) {
        if ($Certificate.Store -eq "Not found") {
            $Where = @($ThumbprintReferences | Where-Object { $_.Thumbprint -eq $Certificate.Thumbprint } | ForEach-Object { $_.Location }) -join ", "
            Add-Finding -Area "3.3" -Check "Certificate $($Certificate.Thumbprint)" -Status "Warning" -Detail "Not found in the local computer certificate stores. Referenced by: $Where"
            continue
        }
        if ($Certificate.DaysLeft -lt 0) {
            Add-Finding -Area "3.3" -Check "Certificate $($Certificate.Thumbprint)" -Status "Warning" -Detail "Expired $($Certificate.ValidTo)"
        }
        elseif ($Certificate.DaysLeft -lt $CertificateWarningDays) {
            Add-Finding -Area "3.3" -Check "Certificate $($Certificate.Thumbprint)" -Status "Warning" -Detail "Expires $($Certificate.ValidTo) ($($Certificate.DaysLeft) days)"
        }
        else {
            Add-Finding -Area "3.3" -Check "Certificate $($Certificate.Thumbprint)" -Status "OK" -Detail "Valid until $($Certificate.ValidTo) ($($Certificate.DaysLeft) days)"
        }
        if (($Certificate.Store -like "*\My" -or $Certificate.Store -like "*\WebHosting") -and -not $Certificate.HasPrivateKey) {
            Add-Finding -Area "3.3" -Check "Certificate $($Certificate.Thumbprint)" -Status "Warning" -Detail "No private key"
        }
    }
}
catch { Add-Issue -Area "3.3" -Message (Get-ErrorText $_) }

#--------------------------------
# 4.1 Roles and features
#--------------------------------

Write-Step "4.1 Roles and features"
try {
    $Features = @(Get-WindowsFeature -ErrorAction Stop -WarningAction SilentlyContinue)
    $InstalledFeatures = @($Features | Where-Object { $_.Installed -and ($_.Name -like "Web-*" -or $_.Name -like "NET-*" -or $_.Name -eq "BranchCache") } | ForEach-Object {
        [PSCustomObject]@{ Feature = $_.Name; DisplayName = $_.DisplayName }
    })
    Add-Block -Section "4.1" -Title "Installed IIS, .NET and BranchCache features" -Data $InstalledFeatures
    $RequiredRows = foreach ($Name in $RequiredFeatures) {
        $Feature = $Features | Where-Object { $_.Name -eq $Name } | Select-Object -First 1
        [PSCustomObject]@{ Feature = $Name; DisplayName = $(if ($Feature) { $Feature.DisplayName } else { "" }); Installed = $(if ($Feature -and $Feature.Installed) { "Yes" } else { "No" }) }
    }
    Add-Block -Section "4.1" -Title "Features used by the DeployR server build" -Data $RequiredRows -Note "IIS is optional when the dashboard is used on port 9000 and IIS does not publish the boot files"
    $MissingFeatures = @($RequiredRows | Where-Object { $_.Installed -eq "No" } | ForEach-Object { $_.Feature })
    if ($MissingFeatures.Count -gt 0) {
        Add-Finding -Area "4.1" -Check "Windows features" -Status "Info" -Detail "Not installed: $($MissingFeatures -join ', ')"
    }
}
catch { Add-Issue -Area "4.1" -Message "Get-WindowsFeature failed: $(Get-ErrorText $_)" }

try {
    $BC = Get-BCStatus -ErrorAction Stop
    Add-Block -Section "4.1" -Title "BranchCache" -Data ([ordered]@{
        "BranchCache enabled"     = $BC.BranchCacheIsEnabled
        "Service status"          = $BC.BranchCacheServiceStatus
        "Service start type"      = $BC.BranchCacheServiceStartType
        "Client mode"             = $BC.ClientConfiguration.CurrentClientMode
        "Cache location"          = $BC.DataCache.CacheFileDirectoryPath
        "Maximum cache size (%)"  = $BC.DataCache.MaxCacheSizeAsPercentageOfDiskVolume
        "Current cache size (MB)" = $(if ($BC.DataCache.CurrentActiveCacheSize) { [math]::Round($BC.DataCache.CurrentActiveCacheSize / 1MB, 0) } else { 0 })
    })
    if ($BC.BranchCacheIsEnabled) { Add-Finding -Area "4.1" -Check "BranchCache" -Status "OK" -Detail "Enabled" }
    else { Add-Finding -Area "4.1" -Check "BranchCache" -Status "Warning" -Detail "Not enabled" }
}
catch { Add-Issue -Area "4.1" -Message "Get-BCStatus failed: $(Get-ErrorText $_)" }

#--------------------------------
# 4.2 Supporting software (Windows ADK)
#--------------------------------

Write-Step "4.2 Supporting software"
try {
    $AdkApp = $InstalledApps | Where-Object { $_.DisplayName -eq "Windows Assessment and Deployment Kit" } | Select-Object -First 1
    $WinPEApp = $InstalledApps | Where-Object { $_.DisplayName -eq "Windows Assessment and Deployment Kit Windows Preinstallation Environment Add-ons" } | Select-Object -First 1
    Add-Block -Section "4.2" -Title "Windows ADK" -Data @(
        [PSCustomObject]@{ Software = "Windows ADK"; Version = $(if ($AdkApp) { $AdkApp.DisplayVersion } else { "Not installed" }); InstallDate = $(if ($AdkApp) { $AdkApp.InstallDate } else { "" }) }
        [PSCustomObject]@{ Software = "Windows PE add-on for the ADK"; Version = $(if ($WinPEApp) { $WinPEApp.DisplayVersion } else { "Not installed" }); InstallDate = $(if ($WinPEApp) { $WinPEApp.InstallDate } else { "" }) }
    )
    if ($AdkApp -and $WinPEApp -and $AdkApp.DisplayVersion -ne $WinPEApp.DisplayVersion) {
        Add-Finding -Area "4.2" -Check "ADK and WinPE add-on versions" -Status "Warning" -Detail "ADK $($AdkApp.DisplayVersion), WinPE add-on $($WinPEApp.DisplayVersion). The versions must match"
    }

    $KitsKey = "HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows Kits\Installed Roots"
    if (-not (Test-Path -Path $KitsKey)) { $KitsKey = "HKLM:\SOFTWARE\Microsoft\Windows Kits\Installed Roots" }
    $KitsRoot = (Get-ItemProperty -Path $KitsKey -Name KitsRoot10 -ErrorAction SilentlyContinue).KitsRoot10
    if ($KitsRoot) {
        $AdkRoot = Join-Path -Path $KitsRoot -ChildPath "Assessment and Deployment Kit"
        $AdkFolders = @(
            @{ Feature = "Deployment Tools"; Path = "Deployment Tools\amd64\DISM" }
            @{ Feature = "Deployment Tools (Oscdimg)"; Path = "Deployment Tools\amd64\Oscdimg" }
            @{ Feature = "Imaging and Configuration Designer"; Path = "Imaging and Configuration Designer" }
            @{ Feature = "User State Migration Tool (amd64)"; Path = "User State Migration Tool\amd64" }
            @{ Feature = "User State Migration Tool (arm64)"; Path = "User State Migration Tool\arm64" }
            @{ Feature = "Windows PE (amd64)"; Path = "Windows Preinstallation Environment\amd64\en-us\winpe.wim" }
            @{ Feature = "Windows PE (arm64)"; Path = "Windows Preinstallation Environment\arm64\en-us\winpe.wim" }
        )
        $AdkRows = foreach ($Item in $AdkFolders) {
            $FullPath = Join-Path -Path $AdkRoot -ChildPath $Item.Path
            [PSCustomObject]@{ Feature = $Item.Feature; Present = $(if (Test-Path -LiteralPath $FullPath) { "Yes" } else { "No" }); Path = $FullPath }
        }
        Add-Block -Section "4.2" -Title "ADK features (folders read by the DeployR server)" -Data $AdkRows
    }
    else {
        Add-Block -Section "4.2" -Title "ADK features" -Data @() -Note "Windows ADK not found (no KitsRoot10 under Windows Kits\Installed Roots)."
    }
}
catch { Add-Issue -Area "4.2" -Message (Get-ErrorText $_) }

#--------------------------------
# 4.3 Runtimes
#--------------------------------

Write-Step "4.3 Runtimes"
try {
    $RuntimeRows = New-Object System.Collections.Generic.List[object]

    $PwshApp = $InstalledApps | Where-Object { $_.DisplayName -match '^PowerShell 7' } | Sort-Object DisplayVersion -Descending | Select-Object -First 1
    $PwshExe = "$env:ProgramFiles\PowerShell\7\pwsh.exe"
    $PwshVersion = if ($PwshApp) { $PwshApp.DisplayVersion } elseif (Test-Path -LiteralPath $PwshExe) { Get-FileVersionString $PwshExe } else { "Not installed" }
    $RuntimeRows.Add([PSCustomObject]@{ Runtime = "PowerShell 7"; Version = $PwshVersion; Notes = "Used by DeployR and injected into the boot image" })

    $Release = (Get-ItemProperty -Path "HKLM:\SOFTWARE\Microsoft\NET Framework Setup\NDP\v4\Full" -Name Release -ErrorAction SilentlyContinue).Release
    $NetFx = switch ($Release) {
        { $_ -ge 533320 } { "4.8.1"; break }
        { $_ -ge 528040 } { "4.8"; break }
        { $_ -ge 461808 } { "4.7.2"; break }
        { $_ -ge 378389 } { "4.5 to 4.7.1"; break }
        default           { "Not found" }
    }
    $RuntimeRows.Add([PSCustomObject]@{ Runtime = ".NET Framework"; Version = "$NetFx (release $Release)"; Notes = "Present by default on current Windows Server releases" })

    $DotNetShared = "$env:ProgramFiles\dotnet\shared"
    $DotNetFrameworks = @(
        @{ Runtime = ".NET Runtime"; Folder = "Microsoft.NETCore.App"; Notes = "Required by the product services" }
        @{ Runtime = ".NET Desktop Runtime"; Folder = "Microsoft.WindowsDesktop.App"; Notes = "Required by the configuration editor and client tooling" }
        @{ Runtime = "ASP.NET Core Runtime"; Folder = "Microsoft.AspNetCore.App"; Notes = "Required by the web endpoints" }
    )
    foreach ($Framework in $DotNetFrameworks) {
        $Path = Join-Path -Path $DotNetShared -ChildPath $Framework.Folder
        $Versions = @()
        if (Test-Path -LiteralPath $Path) {
            $Versions = @(Get-ChildItem -LiteralPath $Path -Directory | ForEach-Object { $_.Name } | Sort-Object {
                $Parsed = $null
                if ([version]::TryParse(($_ -replace '-.*$', ''), [ref]$Parsed)) { $Parsed } else { [version]"0.0" }
            } -Descending)
        }
        $RuntimeRows.Add([PSCustomObject]@{
            Runtime = $Framework.Runtime
            Version = $(if ($Versions.Count -gt 0) { $Versions -join ", " } else { "Not installed" })
            Notes   = $Framework.Notes
        })
    }

    $VCRedist = @($InstalledApps | Where-Object { $_.DisplayName -match 'Visual C\+\+.*Redistributable.*x64' } | ForEach-Object { "$($_.DisplayName) $($_.DisplayVersion)" } | Sort-Object -Unique)
    $RuntimeRows.Add([PSCustomObject]@{ Runtime = "Visual C++ Redistributable (x64)"; Version = $(if ($VCRedist.Count -gt 0) { $VCRedist -join "; " } else { "Not installed" }); Notes = "" })

    Add-Block -Section "4.3" -Title "Runtimes" -Data $RuntimeRows -Note "Newest version first when more than one is installed. A change to PowerShell or .NET reaches WinPE only after a boot image Regenerate."
}
catch { Add-Issue -Area "4.3" -Message (Get-ErrorText $_) }

#--------------------------------
# 4.4 Storage layout
#--------------------------------

Write-Step "4.4 Storage layout"
try {
    if ($DeployRContentPath) { $StoragePaths.Add([PSCustomObject]@{ Path = $DeployRContentPath; Purpose = "DeployR content store: content items, generated boot images, and the Logs folder" }) }
    foreach ($Instance in $SqlInstances) {
        if ($Instance.DataRoot) { $StoragePaths.Add([PSCustomObject]@{ Path = "$($Instance.DataRoot)".TrimEnd('\'); Purpose = "SQL Server instance $($Instance.InstanceName) data root" }) }
        if ($Instance.DefaultData) { $StoragePaths.Add([PSCustomObject]@{ Path = "$($Instance.DefaultData)".TrimEnd('\'); Purpose = "SQL Server instance $($Instance.InstanceName) default database folder" }) }
        if ($Instance.DefaultLog) { $StoragePaths.Add([PSCustomObject]@{ Path = "$($Instance.DefaultLog)".TrimEnd('\'); Purpose = "SQL Server instance $($Instance.InstanceName) default log folder" }) }
    }
    foreach ($Database in $StifleRDatabaseFolders) { $StoragePaths.Add([PSCustomObject]@{ Path = $Database.Path; Purpose = "StifleR database ($($Database.Name))" }) }
    $StoragePaths.Add([PSCustomObject]@{ Path = "$env:ProgramData\2Pint Software"; Purpose = "Service working data" })
    $StoragePaths.Add([PSCustomObject]@{ Path = $TwoPXERemoteInstallPath; Purpose = "2PXE Remoteinstall tree" })
    foreach ($Vdir in $IisVirtualDirectories) {
        if ($Vdir.VirtualDirectory -ne "/") { $StoragePaths.Add([PSCustomObject]@{ Path = $Vdir.PhysicalPath.TrimEnd('\'); Purpose = "IIS virtual directory $($Vdir.Site)$($Vdir.VirtualDirectory)" }) }
    }
    foreach ($Name in $ProductInstallDirs.Keys) { $StoragePaths.Add([PSCustomObject]@{ Path = $ProductInstallDirs[$Name]; Purpose = "$Name installation folder" }) }
    foreach ($Path in $AdditionalPaths) { $StoragePaths.Add([PSCustomObject]@{ Path = $Path.TrimEnd('\'); Purpose = "Additional folder (see `$AdditionalPaths)" }) }

    $StorageRows = foreach ($Group in ($StoragePaths | Group-Object -Property Path)) {
        $Path = $Group.Name
        $Exists = Test-Path -LiteralPath $Path
        $Stats = if ($Exists) { Get-FolderStats -Path $Path } else { [PSCustomObject]@{ SizeGB = ""; Files = "" } }
        [PSCustomObject]@{
            Path     = $Path
            Contents = (@($Group.Group | ForEach-Object { $_.Purpose } | Sort-Object -Unique) -join "; ")
            Exists   = $(if ($Exists) { "Yes" } else { "No" })
            Volume   = $(if ($Path -match '^[A-Za-z]:') { $Path.Substring(0, 2).ToUpper() } else { "" })
            SizeGB   = $Stats.SizeGB
            Files    = $Stats.Files
        }
    }
    Add-Block -Section "4.4" -Title "Storage layout" -Data $StorageRows -Note "Add or remove folders in `$AdditionalPaths at the top of the script"
    if ($DeployRContentPath -and $DeployRContentPath.StartsWith($env:SystemDrive, [StringComparison]::OrdinalIgnoreCase)) {
        Add-Finding -Area "4.4" -Check "DeployR content location" -Status "Info" -Detail "$DeployRContentPath is on the system volume"
    }
}
catch { Add-Issue -Area "4.4" -Message (Get-ErrorText $_) }

#--------------------------------
# 12. Operational procedures
#--------------------------------

Write-Step "12. Operational procedures"
try {
    # 12.1 Where things are
    $Shortcuts = @(Get-ChildItem -Path "$env:ProgramData\Microsoft\Windows\Start Menu\Programs" -Recurse -Filter "*.lnk" -ErrorAction SilentlyContinue | Where-Object { $_.FullName -match '2Pint|StifleR|DeployR|iPXE|2PXE' } | ForEach-Object { $_.BaseName } | Sort-Object -Unique)
    Add-Block -Section "12" -Title "12.1 Where things are" -Data ([ordered]@{
        "Management interface"           = "https://$($Fqdn):9000/Dashboard"
        "Service configuration (Start)"  = ($Shortcuts -join ", ")
        "Service configuration registry" = "HKLM\SOFTWARE\2Pint Software"
        "Deployment and boot image logs" = $(if ($DeployRContentPath) { Join-Path -Path $DeployRContentPath -ChildPath "Logs" } else { "" })
    })

    # Event logs
    $EventLogs = @(foreach ($Pattern in $EventLogPatterns) { Get-WinEvent -ListLog $Pattern -ErrorAction SilentlyContinue }) | Sort-Object LogName -Unique
    $EventRows = foreach ($Log in $EventLogs) {
        $Errors = 0
        try { $Errors = @(Get-WinEvent -FilterHashtable @{ LogName = $Log.LogName; Level = 2; StartTime = (Get-Date).AddDays(-7) } -MaxEvents 1000 -ErrorAction Stop).Count }
        catch {
            # "No events were found" is the normal result for a log without errors in the last 7 days
            $Errors = 0
            if ($_.FullyQualifiedErrorId -notlike "NoMatchingEventsFound*") { Write-Log -Message "Could not count the errors in $($Log.LogName): $(Get-ErrorText $_)" -Type 2 }
        }
        [PSCustomObject]@{
            LogName          = $Log.LogName
            Enabled          = $Log.IsEnabled
            Records          = $Log.RecordCount
            ErrorsLast7Days  = $Errors
            LastWriteTime    = $(if ($Log.LastWriteTime) { $Log.LastWriteTime.ToString("yyyy-MM-dd HH:mm") } else { "" })
        }
    }
    Add-Block -Section "12" -Title "Service event logs (Applications and Services Logs)" -Data $EventRows

    # Scheduled tasks (backup and maintenance)
    $TaskRows = @(Get-ScheduledTask -ErrorAction SilentlyContinue | Where-Object { $_.TaskPath -match '2Pint' -or $_.TaskName -match '2Pint|DeployR|StifleR|iPXE|Backup' } | ForEach-Object {
        $Info = $_ | Get-ScheduledTaskInfo -ErrorAction SilentlyContinue
        [PSCustomObject]@{
            Task       = "$($_.TaskPath)$($_.TaskName)"
            State      = "$($_.State)"
            RunAs      = $_.Principal.UserId
            Action     = (@($_.Actions | ForEach-Object { Protect-Text ("$($_.Execute) $($_.Arguments)".Trim()) }) -join "; ")
            LastRun    = $(if ($Info -and $Info.LastRunTime -and $Info.LastRunTime.Year -gt 2000) { $Info.LastRunTime.ToString("yyyy-MM-dd HH:mm") } else { "" })
            LastResult = $(if ($Info) { "0x{0:X}" -f $Info.LastTaskResult } else { "" })
            NextRun    = $(if ($Info -and $Info.NextRunTime) { $Info.NextRunTime.ToString("yyyy-MM-dd HH:mm") } else { "" })
        }
    })
    Add-Block -Section "12" -Title "12.7 Scheduled tasks (backup and maintenance)" -Data $TaskRows
    if ($TaskRows.Count -eq 0) {
        Add-Finding -Area "12.7" -Check "Scheduled backup" -Status "Info" -Detail "No scheduled task for 2Pint backup or maintenance found"
    }

    # 12.8 Patching
    $HotFixes = @(Get-HotFix -ErrorAction SilentlyContinue | Where-Object { $_.InstalledOn } | Sort-Object InstalledOn -Descending | Select-Object -First 5 | ForEach-Object {
        [PSCustomObject]@{ HotFix = $_.HotFixID; Description = $_.Description; InstalledOn = $_.InstalledOn.ToString("yyyy-MM-dd") }
    })
    Add-Block -Section "12" -Title "12.8 Most recent Windows updates" -Data $HotFixes -Note "From Get-HotFix, which does not list every update type. Confirm in Settings, Windows Update, Update history"
    if ($HotFixes.Count -gt 0) {
        $NewestUpdate = [datetime]::ParseExact($HotFixes[0].InstalledOn, "yyyy-MM-dd", [Globalization.CultureInfo]::InvariantCulture)
        $UpdateAge = [int][math]::Floor(((Get-Date) - $NewestUpdate).TotalDays)
        if ($UpdateAge -gt $UpdateAgeWarningDays) {
            Add-Finding -Area "12.8" -Check "Windows updates" -Status "Warning" -Detail "Newest update ($($HotFixes[0].HotFix)) installed $($HotFixes[0].InstalledOn), $UpdateAge days ago. Confirm in the update history and patch the server"
        }
        else {
            Add-Finding -Area "12.8" -Check "Windows updates" -Status "OK" -Detail "Newest update ($($HotFixes[0].HotFix)) installed $($HotFixes[0].InstalledOn)"
        }
    }
    $RebootPending = (Test-Path -Path "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Component Based Servicing\RebootPending") -or (Test-Path -Path "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\WindowsUpdate\Auto Update\RebootRequired")
    if ($RebootPending) { Add-Finding -Area "12.8" -Check "Pending restart" -Status "Warning" -Detail "A restart is pending. A restart interrupts running task sequences" }
}
catch { Add-Issue -Area "12" -Message (Get-ErrorText $_) }

#--------------------------------
# Appendixes: services, software, other registry keys
#--------------------------------

Write-Step "Appendixes"
try {
    $ServiceRows = @($AllServices | Where-Object {
        $_.PathName -match '2Pint' -or $_.DisplayName -match '2Pint|StifleR|DeployR|iPXE|2PXE|ActionHub' -or $_.Name -match '^(MSSQL|SQLBrowser|SQLAgent|SQLWriter|W3SVC|WAS|PeerDistSvc)'
    } | Sort-Object DisplayName | ForEach-Object { ConvertTo-ServiceRow $_ })
    Add-Block -Section "Services" -Title "Services" -Data $ServiceRows

    $SoftwareRows = @($InstalledApps | Where-Object {
        $_.DisplayName -match '2Pint|Assessment and Deployment Kit|PowerShell 7|\.NET|ASP\.NET|Windows Desktop Runtime|SQL Server|Visual C\+\+' -and
        $_.DisplayName -notmatch 'Shared framework|SDK|AppHost|Targeting Pack|Host FX|Host - |Templates|Toolset|Manifest'
    } | Sort-Object DisplayName, DisplayVersion -Unique | Select-Object DisplayName, DisplayVersion, Publisher, InstallDate)
    Add-Block -Section "Software" -Title "Installed software (2Pint, ADK, runtimes, SQL Server)" -Data $SoftwareRows

    $OtherRegistry = @($RegistryDump | Where-Object { -not $CoveredRegistryKeys.Contains($_.Key) })
    if ($OtherRegistry.Count -gt 0) {
        foreach ($Group in ($OtherRegistry | Group-Object -Property Key)) {
            Add-Block -Section "Registry" -Title "Registry: $($Group.Name)" -Data ($Group.Group | Select-Object Name, Type, Value)
        }
    }
}
catch { Add-Issue -Area "Appendix" -Message (Get-ErrorText $_) }

#--------------------------------
# Items that must be completed manually
#--------------------------------

$ManualItems = @(
    [PSCustomObject]@{ Section = "Design"; Item = "Architecture decisions and recommended next steps"; WhereToFindIt = "Your own design notes" }
    [PSCustomObject]@{ Section = "3.2"; Item = "PXE network support: DHCP scope options or IP helper, and the client subnets"; WhereToFindIt = "DHCP server and network team" }
    [PSCustomObject]@{ Section = "6.1, 7.2"; Item = "License type and expiry date"; WhereToFindIt = "Dashboard: Administration, Licenses" }
    [PSCustomObject]@{ Section = "7.1"; Item = "Directory groups and their roles"; WhereToFindIt = "Dashboard: Administration (and the registry values listed in section 7)" }
    [PSCustomObject]@{ Section = "7.4"; Item = "Remote tools claim rules and roles"; WhereToFindIt = "Dashboard: Administration, Roles and Claim rules" }
    [PSCustomObject]@{ Section = "9.1"; Item = "Content items, purpose, active versions"; WhereToFindIt = "Dashboard: Deployments, DeployR, Content" }
    [PSCustomObject]@{ Section = "9.1"; Item = "Driver packs (catalog and manual), manufacturer and model"; WhereToFindIt = "Dashboard: Deployments, DeployR, Driver packs" }
    [PSCustomObject]@{ Section = "9.2"; Item = "Boot image attached content (drivers, extra files, StifleR client, certificate)"; WhereToFindIt = "Dashboard: Deployments, DeployR, Boot images" }
    [PSCustomObject]@{ Section = "9.3"; Item = "Task sequences and their structure"; WhereToFindIt = "Dashboard: Deployments, DeployR, Task sequences" }
    [PSCustomObject]@{ Section = "10.1"; Item = "App registration API permissions (unless `$GatherEntraAppPermissions was enabled)"; WhereToFindIt = "Entra admin center: App registrations, DeployR, API permissions" }
    [PSCustomObject]@{ Section = "Testing"; Item = "Tested deployment scenarios and results"; WhereToFindIt = "Your own test results (the recent task sequence runs in section 9 help)" }
    [PSCustomObject]@{ Section = "12.7"; Item = "Backup approach, certificate escrow, recovery approach"; WhereToFindIt = "Customer backup team (section 12.7 tables in this report help)" }
)
if ($DeployRObjectsCollected) {
    # Section 9 was read from the DeployR database, so these items only need checking, not collecting
    foreach ($ManualItem in $ManualItems) {
        if ($ManualItem.Section -like "9.*") {
            $ManualItem.WhereToFindIt = "Section 9 of this report (from the DeployR database). Name the purpose and type values, and confirm the active versions, in the dashboard"
        }
    }
}
Add-Block -Section "Manual" -Title "Information this script cannot collect" -Data $ManualItems

#--------------------------------
# Summary
#--------------------------------

$AboutReport = [ordered]@{ "Customer" = $CustomerName }
$AboutReport["Server"] = $Fqdn
$AboutReport["Collected"] = (Get-Date).ToString("yyyy-MM-dd HH:mm")
$AboutReport["Collected by"] = $PreparedBy # The Prepared by field, empty when not filled in
$AboutReport["PowerShell"] = $PSVersionTable.PSVersion.ToString()
$AboutReport["DocumentDeployR version"] = $ScriptVersion
$AboutReport["Secrets"] = "Redacted (always)"
Add-Block -Section "Summary" -Title "About this report" -Data $AboutReport
$StatusOrder = @{ "Warning" = 0; "Info" = 1; "OK" = 2 }
Add-Block -Section "Summary" -Title "Checks" -Data ($Findings | Sort-Object @{ Expression = { $StatusOrder[$_.Status] } }, Area) -Note "Warning = differs from the recommended build or needs attention. Info = worth recording in the documentation."
Add-Block -Section "Issues" -Title "Information that could not be collected" -Data $Issues

#--------------------------------
# Write the report
#--------------------------------

Write-Step "Writing the report" -Component "Report"

$BaseName = "DeployR_Documentation_$($env:COMPUTERNAME)"
$HtmlFile = Join-Path -Path $OutputFolder -ChildPath "$BaseName.html"
$JsonFile = Join-Path -Path $OutputFolder -ChildPath "$BaseName.json"
$RegistryFile = Join-Path -Path $OutputFolder -ChildPath "Registry_2PintSoftware.csv"

# The HTML report is only built when it is used: for the HTML report, to print the PDF report, or as the fallback
function New-HtmlReport {
    $Css = @"
body { font-family: Segoe UI, Arial, sans-serif; font-size: 10pt; color: #222; margin: 24px 32px; }
h1 { font-size: 18pt; margin-bottom: 4px; }
h2 { font-size: 14pt; color: #1f3b63; border-bottom: 2px solid #4a6fa5; padding-bottom: 4px; margin-top: 36px; }
h3 { font-size: 11pt; margin: 18px 0 4px 0; }
p.meta { color: #555; margin-top: 0; }
p.note { color: #555; font-style: italic; margin: 2px 0 6px 0; }
table { border-collapse: collapse; margin-bottom: 10px; }
th, td { border: 1px solid #bbb; padding: 3px 8px; text-align: left; vertical-align: top; }
th { background: #e8eef7; }
td.warn { background: #fde2b8; font-weight: 600; }
td.ok { background: #d9f0d9; }
td.info { background: #dfe9f7; }
ul.toc { columns: 2; }
@page { size: $($PaperSize.ToLower()) landscape; margin: 12mm; }
@media print {
  body { margin: 0; font-size: 8pt; -webkit-print-color-adjust: exact; print-color-adjust: exact; }
  h1 { font-size: 16pt; }
  h2 { font-size: 13pt; page-break-before: always; margin-top: 0; }
  h3 { font-size: 10pt; page-break-after: avoid; }
  p.note { page-break-after: avoid; }
  table { width: 100%; }
  th, td { padding: 2px 4px; overflow-wrap: anywhere; }
  tr { page-break-inside: avoid; }
}
"@

    $Sb = New-Object System.Text.StringBuilder
    [void]$Sb.AppendLine("<!DOCTYPE html><html><head><meta charset=""utf-8""><title>DeployR documentation - $([System.Net.WebUtility]::HtmlEncode($Fqdn))</title><style>$Css</style></head><body>")
    [void]$Sb.AppendLine("<h1>DeployR documentation</h1>")
    $MetaText = "$CustomerName, $Fqdn, collected $((Get-Date).ToString('yyyy-MM-dd HH:mm'))"
    if ($PreparedBy) { $MetaText = "$MetaText, prepared by $PreparedBy" }
    [void]$Sb.AppendLine("<p class=""meta"">$([System.Net.WebUtility]::HtmlEncode($MetaText))</p>")

    [void]$Sb.AppendLine("<ul class=""toc"">")
    $SectionIndex = 0
    foreach ($Key in $SectionTitles.Keys) {
        $SectionIndex++
        if ($Report[$Key].Count -gt 0) { [void]$Sb.AppendLine("<li><a href=""#s$SectionIndex"">$([System.Net.WebUtility]::HtmlEncode($SectionTitles[$Key]))</a></li>") }
    }
    [void]$Sb.AppendLine("</ul>")

    $SectionIndex = 0
    foreach ($Key in $SectionTitles.Keys) {
        $SectionIndex++
        if ($Report[$Key].Count -eq 0) { continue }
        [void]$Sb.AppendLine("<h2 id=""s$SectionIndex"">$([System.Net.WebUtility]::HtmlEncode($SectionTitles[$Key]))</h2>")
        foreach ($Block in $Report[$Key]) {
            [void]$Sb.AppendLine("<h3>$([System.Net.WebUtility]::HtmlEncode($Block.Title))</h3>")
            if ($Block.Note) { [void]$Sb.AppendLine("<p class=""note"">$([System.Net.WebUtility]::HtmlEncode($Block.Note))</p>") }
            if ($Block.Data.Count -gt 0) { [void]$Sb.AppendLine((ConvertTo-HtmlTable $Block.Data)) }
            elseif (-not $Block.Note) { [void]$Sb.AppendLine("<p class=""note"">Nothing found.</p>") }
        }
    }
    [void]$Sb.AppendLine("</body></html>")
    return $Sb.ToString()
}

$Utf8NoBom = New-Object System.Text.UTF8Encoding($false)

# One report, in the chosen format. The HTML (for the PDF) and Word (for the Word fallback of the PDF) files used to
# create a PDF are written to a temporary folder and removed. When the chosen format fails, the HTML report is written
$ReportFile = $null
$WordFile = Join-Path -Path $OutputFolder -ChildPath "$BaseName.docx"
$PdfFile = Join-Path -Path $OutputFolder -ChildPath "$BaseName.pdf"
Write-Host "  Writing the $ReportFormat report"
switch ($ReportFormat) {
    "Word" {
        try {
            Export-WordReport -Path $WordFile
            $ReportFile = $WordFile
        }
        catch { Write-Host "  Could not write the Word report: $(Get-ErrorText $_)" -ForegroundColor Yellow }
    }
    "PDF" {
        $TempFolder = Join-Path -Path $env:TEMP -ChildPath "DocumentDeployR_$ts"
        try {
            New-Item -ItemType Directory -Path $TempFolder -Force | Out-Null
            $TempHtml = Join-Path -Path $TempFolder -ChildPath "$BaseName.html"
            $TempWord = $null
            if (Find-PdfBrowser) {
                # The browser prints the PDF from a temporary HTML report
                [System.IO.File]::WriteAllText($TempHtml, (New-HtmlReport), $Utf8NoBom)
            }
            else {
                # Without a browser, Microsoft Word saves the PDF from a temporary Word report
                $TempWord = Join-Path -Path $TempFolder -ChildPath "$BaseName.docx"
                Export-WordReport -Path $TempWord
            }
            $PdfMethod = Export-PdfReport -HtmlFile $TempHtml -PdfFile $PdfFile -WordFile $TempWord
            $ReportFile = $PdfFile
            Write-Log -Message "PDF $PdfMethod"
        }
        catch { Write-Host "  Could not create the PDF report: $(Get-ErrorText $_)" -ForegroundColor Yellow }
        finally { Remove-Item -LiteralPath $TempFolder -Recurse -Force -ErrorAction SilentlyContinue }
    }
}
if (-not $ReportFile) {
    if ($ReportFormat -ne "HTML") {
        Write-Host "  Writing the HTML report instead" -ForegroundColor Yellow
        Write-Log -Message "The $ReportFormat report could not be created, the HTML report was written instead" -Type 2
    }
    [System.IO.File]::WriteAllText($HtmlFile, (New-HtmlReport), $Utf8NoBom)
    $ReportFile = $HtmlFile
}
Write-Log -Message "Written: $ReportFile"

# JSON copy of the same data
if ($ExportJson) {
    try {
        $Export = [ordered]@{
            Customer      = $CustomerName
            PreparedBy    = $PreparedBy
            Server        = $Fqdn
            Collected     = (Get-Date).ToString("s")
            ScriptVersion = $ScriptVersion
            Sections      = [ordered]@{}
        }
        foreach ($Key in $SectionTitles.Keys) {
            $Export.Sections[$SectionTitles[$Key]] = @($Report[$Key] | ForEach-Object { [ordered]@{ Title = $_.Title; Note = $_.Note; Data = $_.Data } })
        }
        [System.IO.File]::WriteAllText($JsonFile, ($Export | ConvertTo-Json -Depth 8), $Utf8NoBom)
        Write-Log -Message "Written: $JsonFile"
    }
    catch { Write-Host "  Could not write the JSON file: $(Get-ErrorText $_)" -ForegroundColor Yellow }
}

# Full 2Pint registry export (secrets redacted)
$RegistryDump | Export-Csv -Path $RegistryFile -NoTypeInformation -Encoding UTF8
Write-Log -Message "Written: $RegistryFile"

# Summary in the log, written before the zip so the log in the zip is complete
Complete-Step
$WarningCount = @($Findings | Where-Object { $_.Status -eq "Warning" }).Count
$LogComponent = "Summary"
Write-Log -Message "Finished in $([math]::Round($ScriptTimer.Elapsed.TotalMinutes, 1)) minutes. $($Findings.Count) check(s), $WarningCount warning(s), $($Issues.Count) item(s) could not be collected."
foreach ($Issue in $Issues) { Write-Log -Message "Not collected [$($Issue.Area)]: $($Issue.Message)" -Type 2 }

if ($CreateZip) {
    $ZipFile = "$OutputFolder.zip"
    try { Compress-Archive -Path "$OutputFolder\*" -DestinationPath $ZipFile -Force -ErrorAction Stop }
    catch { Write-Host "Could not create $($ZipFile): $(Get-ErrorText $_)" -ForegroundColor Yellow; $ZipFile = $null }
}

#--------------------------------
# Done
#--------------------------------

$DoneText = "Done. $WarningCount warning(s), $($Issues.Count) item(s) could not be collected."
if ($ReportFormat -ne "HTML" -and $ReportFile -eq $HtmlFile) { $DoneText = "$DoneText The $ReportFormat report could not be created, the HTML report was saved instead." }
Write-Host ""
Write-Host $DoneText -ForegroundColor Green
$WarningFindings = @($Findings | Where-Object { $_.Status -eq "Warning" })
foreach ($Finding in $WarningFindings) { Write-Host "  Warning [$($Finding.Area)] $($Finding.Check): $($Finding.Detail)" -ForegroundColor Yellow }
if ($WarningCount -gt 0 -or $Issues.Count -gt 0) {
    Write-Host "Details: Summary of checks and Issues during collection in the report, and the log."
}
Write-Host "The report is saved to: $ReportFile"
Write-Host "Folder: $OutputFolder"
if ($CreateZip -and $ZipFile) { Write-Host "Zip:    $ZipFile" }
if ($LogFile) { Write-Host "Log:    $LogFile" }

# With the options window, a completion window shows the same, with a button that opens the output folder
if ($UIAvailable) {
    $ZipForWindow = $null
    if ($CreateZip -and $ZipFile) { $ZipForWindow = $ZipFile }
    $WindowText = $DoneText
    if ($WarningCount -gt 0 -or $Issues.Count -gt 0) {
        $WindowText = "$WindowText See Summary of checks at the start of the report for the warning details, Issues during collection at the end of the report for anything that could not be collected, and the log for the full details."
    }
    Show-CompletionWindow -Summary $WindowText -ReportFile $ReportFile -OutputFolder $OutputFolder -ZipFile $ZipForWindow -LogFile $LogFile
}
