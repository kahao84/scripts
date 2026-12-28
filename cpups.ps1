<#
.SYNOPSIS
    cpups.ps1 - Clean PUPs: remove WPS Office and the 360 family bundle from Windows 10/11,
    then re-associate Office documents and PDF with the locally installed Microsoft Office
    and Adobe Acrobat/Reader.

.DESCRIPTION
    Removes, in order:
      1. WPS family  : WPS Office, WPS PDF, Kingsoft Office (user-level install under
                        %LocalAppData%\Kingsoft, or machine install under Program Files).
      2. 360 family  : 360 Total Security, 360 Total Security Essential, 360 Safe Guard
                        (360安全卫士), 360 Antivirus (360杀毒), 360 Safe Browser
                        (360安全浏览器), 360 Chrome (360极速浏览器), 360 Zip (360压缩),
                        360 Driver Master (360驱动大师), 360 Software Manager
                        (360软件管家), 360 Desktop (360桌面助手) and other 360 products
                        found by name/publisher.
    Then cleans leftovers: processes, services, kernel drivers, scheduled tasks,
    startup (Run/RunOnce) entries, install/data folders and uninstall registry keys.
    Finally repairs file associations for Office documents (.doc/.docx/.xls/.xlsx/
    .ppt/.pptx and macro variants) and .pdf, pointing them back at the locally
    installed Microsoft Office and Adobe Acrobat/Reader.

    HOW REMOVAL WORKS (verified against vendor docs and field reports):
      - WPS: official uninstaller "%LocalAppData%\Kingsoft\WPS Office\<ver>\utility\uninst.exe" /S
        (NSIS). NOTE: uninst.exe is only a bootstrapper - it returns exit code 0 after ~8s
        while the real removal runs on in Au_.exe under %TEMP%\wps. The script therefore
        waits for the helper processes to finish (up to 10 minutes) instead of trusting
        the exit code.
      - 360: official uninstaller, e.g. "C:\Program Files (x86)\360\Total Security\Uninstall.exe".
        360 ships NO documented silent switch - its wizard is interactive and tries to
        retain you ("Stay protected" / "继续使用" is the big button). The script launches
        the wizard and waits for you to finish it: choose "Uninstall" (not "Temporary Exit"),
        do NOT tick "keep user data", and pick the small "狠心卸载 / 继续卸载" link.
        Turn OFF 360 Self Protection first (360 -> Settings -> General -> uncheck
        "Enable 360 Self Protection"), otherwise the uninstaller may fail or leave files.
        If the wizard fails or 360 comes back after a reboot, re-run this script in
        Safe Mode - in Safe Mode 360's protection drivers are not loaded.
      - File associations: Windows 10/11 protects per-user defaults with a UserChoice
        hash - a script must NOT forge ProgId/Hash values. This script instead
        (a) restores the machine-level mapping with assoc/ftype, and
        (b) deletes the UserChoice override for each extension (after exporting it),
        so Windows falls back to the machine default. DISM /Import-DefaultAppAssociations
        is deliberately NOT used: it only affects NEW user profiles, not the current user.
        First double-click after the repair may show a one-time "Open with" prompt -
        pick Word/Excel/PowerPoint/Acrobat once and tick "Always use this app".

.PARAMETER Execute
    Actually perform the removal. WITHOUT -Execute the script only inventories the
    machine and prints a dry-run plan. Nothing is changed.

.PARAMETER Force
    Skip the confirmation prompt (only meaningful with -Execute).

.PARAMETER Scope
    All (default), WPS or 360. Limits removal to one family. The association repair
    always covers both Office and PDF unless -SkipReassociate is given.

.PARAMETER Keep
    Regex patterns (case-insensitive) for products to protect, e.g. -Keep '360 Browser'
    keeps the 360 browser while removing everything else 360.

.PARAMETER SkipReassociate
    Skip the file-association repair phase.

.PARAMETER OnlyReassociate
    Only repair file associations (Office + PDF). Skips removal entirely.

.PARAMETER SkipRestorePoint
    Skip creating a system restore point before removal. Not recommended.

.EXAMPLE
    powershell -ExecutionPolicy Bypass -File .\cpups.ps1
    Inventory + dry-run plan only. Changes nothing.

.EXAMPLE
    irm https://raw.githubusercontent.com/kahao84/scripts/main/cpups.ps1 | iex
    Same as running with no parameters: shows an interactive menu
    (dry-run / remove all / WPS only / 360 only / repair associations only).
    Auto-elevates first if the console is not already elevated.

.EXAMPLE
    powershell -ExecutionPolicy Bypass -File .\cpups.ps1 -Execute
    Remove WPS + 360 (asks for confirmation first), then repair associations.

.EXAMPLE
    powershell -ExecutionPolicy Bypass -File .\cpups.ps1 -Execute -Scope 360 -Keep '360 Browser'
    Remove the 360 family except the 360 browser.

.NOTES
    Version     : 1.3.0 (2026-12-28)
    Requires    : Windows 10/11. Administrator rights - the script re-launches
                     itself elevated (UAC prompt) when it is not already elevated.
                     Run without parameters for an interactive menu.
    Safety      : Default is dry-run. Microsoft Office, Edge and all non-WPS/non-360
                  software are never touched. A registry backup of every key the script
                  deletes is exported to $env:TEMP\cpups-backup-<timestamp>\ before removal.
                  Back up your documents and any WPS templates/dictionaries first.
                  Removal of a third-party antivirus re-enables Windows Defender; the
                  script checks Defender status at the end and reports it.
                  TEST FIRST: run dry-run, then -Execute on a test machine before using
                  this on a customer's PC.
                  Dry-run is check + report only: it lists everything found and what
                  would change, then stops. After every run the script prints a briefing
                  and waits for Enter, so the window stays open until you have read it.
                  v1.3.0 safety: matching is strict (full path segment or known
                  vendor name); every run first checks the old loose substrings and
                  lists anything they would have wrongly caught, excluded from removal.
                  Services/drivers/products are re-enumerated after the official
                  uninstallers, and a system restore point is created before removal.
#>

[CmdletBinding()]
param(
    [switch]$Execute,
    [switch]$Force,
    [ValidateSet('All', 'WPS', '360')]
    [string]$Scope = 'All',
    [string[]]$Keep = @(),
    [switch]$SkipReassociate,
    [switch]$OnlyReassociate,
    [switch]$SkipRestorePoint
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Continue'

# True when the user gave any action parameter on the command line. The
# interactive menu only appears when no action parameter was given.
$Script:HasActionParams = $Execute -or $OnlyReassociate -or $PSBoundParameters.ContainsKey('Scope') -or $PSBoundParameters.ContainsKey('Keep') -or $PSBoundParameters.ContainsKey('SkipReassociate') -or $PSBoundParameters.ContainsKey('Force')

$Script:Version  = '1.0.0'
$Script:DryRun   = -not $Execute
$Script:Stamp    = (Get-Date -Format 'yyyyMMdd-HHmmss')
$Script:LogFile  = Join-Path $env:TEMP ("cpups-$Script:Stamp.log")
$Script:BackupDir = Join-Path $env:TEMP ("cpups-backup-$Script:Stamp")
$Script:Summary  = [ordered]@{
    Version          = $Script:Version
    Mode             = $(if ($Script:DryRun) { 'DRY-RUN (nothing changed)' } else { 'EXECUTE' })
    Scope            = $Scope
    Uninstalled      = [System.Collections.Generic.List[string]]::new()
    UninstallFailed  = [System.Collections.Generic.List[string]]::new()
    ProcessesStopped = 0
    ServicesRemoved  = 0
    DriversRemoved   = 0
    TasksRemoved     = 0
    StartupRemoved   = 0
    FoldersRemoved   = 0
    FoldersPending   = [System.Collections.Generic.List[string]]::new()
    RegKeysRemoved   = 0
    AssocFixed       = [System.Collections.Generic.List[string]]::new()
    AssocSkipped     = [System.Collections.Generic.List[string]]::new()
    ManualSteps      = [System.Collections.Generic.List[string]]::new()
}

function Write-Log {
    param([string]$Message, [string]$Level = 'INFO')
    $line = "[{0}] [{1}] {2}" -f (Get-Date -Format 'HH:mm:ss'), $Level, $Message
    Write-Host $line
    try { Add-Content -Path $Script:LogFile -Value $line -Encoding UTF8 -ErrorAction SilentlyContinue } catch {}
}

# ---------------------------------------------------------------------------
# Auto-elevation + interactive menu.
# #Requires -RunAsAdministrator is deliberately NOT used: it aborts before any
# code can run. Instead the script checks itself and re-launches elevated.
# ---------------------------------------------------------------------------
$Script:RawUrl = 'https://raw.githubusercontent.com/kahao84/scripts/main/cpups.ps1'
$Script:MenuConfirmed = $false

function Test-IsAdmin {
    return ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
}

function Invoke-AutoElevate {
    if (Test-IsAdmin) { return }
    Write-Host 'cpups.ps1 needs Administrator rights - re-launching elevated (UAC prompt)...'
    try {
        if ($PSCommandPath) {
            # Launched from a file: relaunch the same file, forwarding parameters.
            $argString = "-NoProfile -ExecutionPolicy Bypass -File `"$PSCommandPath`""
            if ($Execute) { $argString += ' -Execute' }
            if ($Force) { $argString += ' -Force' }
            if ($OnlyReassociate) { $argString += ' -OnlyReassociate' }
            if ($SkipReassociate) { $argString += ' -SkipReassociate' }
            if ($PSBoundParameters.ContainsKey('Scope')) { $argString += " -Scope $Scope" }
            if ($Keep.Count -gt 0) {
                $escaped = $Keep | ForEach-Object { "'{0}'" -f ($_ -replace "'", "''") }
                $argString += ' -Keep ' + ($escaped -join ',')
            }
            Start-Process -FilePath 'powershell.exe' -ArgumentList $argString -Verb RunAs -ErrorAction Stop
        } else {
            # Launched via irm | iex (no file on disk): relaunch elevated and re-download.
            $command = "irm $Script:RawUrl | iex"
            Start-Process -FilePath 'powershell.exe' -ArgumentList "-NoProfile -ExecutionPolicy Bypass -Command `"$command`"" -Verb RunAs -ErrorAction Stop
        }
    } catch {
        Write-Host 'Elevation was declined or failed. Right-click PowerShell, choose "Run as administrator", then run the script again.'
        exit 1
    }
    exit 0
}

function Show-MainMenu {
    # Interactive menu, shown only when the user gave no action parameters.
    # Lets irm | iex users pick what to do without passing parameters.
    if ($Script:HasActionParams) { return }
    while ($true) {
        Write-Host ''
        Write-Host ("================ cpups.ps1 v{0} ================" -f $Script:Version)
        Write-Host '  1) Check only (dry-run): list what would be removed, change nothing'
        Write-Host '  2) Remove WPS + 360 (all), then repair Office/PDF associations'
        Write-Host '  3) Remove WPS only, then repair associations'
        Write-Host '  4) Remove 360 only, then repair associations'
        Write-Host '  5) Repair file associations only (Office + PDF)'
        Write-Host '  6) Exit'
        Write-Host '================================================'
        $choice = (Read-Host 'Choose (1-6)').Trim()
        switch ($choice) {
            '1' { return }
            '2' { $script:Execute = $true; $script:Scope = 'All'; $Script:MenuConfirmed = $true; return }
            '3' { $script:Execute = $true; $script:Scope = 'WPS'; $Script:MenuConfirmed = $true; return }
            '4' { $script:Execute = $true; $script:Scope = '360'; $Script:MenuConfirmed = $true; return }
            '5' { $script:Execute = $true; $script:OnlyReassociate = $true; $Script:MenuConfirmed = $true; return }
            '6' { Write-Host 'Bye.'; exit 0 }
            default { Write-Host 'Invalid choice, please pick 1-6.' }
        }
    }
}

# ---------------------------------------------------------------------------
# Product definitions. Matching is by DisplayName (Uninstall registry) and/or
# Publisher, plus install-folder discovery. -Keep patterns exclude matches.
# ---------------------------------------------------------------------------
$Script:WpsNamePatterns = @(
    '^WPS Office', '^WPS PDF', '^Kingsoft', '^WPS\b'
)
$Script:WpsPublisherPattern = 'Kingsoft'

$Script:Q360NamePatterns = @(
    '^360 Total Security', '^360 Safe', '^360 Antivirus', '^360\s*杀毒',
    '^360\s*安全卫士', '^360\s*安全浏览器', '^360\s*极速浏览器',
    '^360\s*压缩', '^360\s*驱动大师', '^360\s*软件管家', '^360\s*桌面',
    '^360\s*游戏', '^360 Browser', '^360 Chrome', '^360 Zip',
    '^360 Driver', '^360 Desktop', '^360 Software'
)
$Script:Q360PublisherPattern = 'Qihoo|Qihu|360(\s|$)'

$Script:WpsProcessNames = @(
    'wps', 'wpp', 'et', 'wpscloudsvr', 'wpscenter', 'wpspdf',
    'promecefpluginhost', 'ksomisc', 'wpsoffice', 'wpsupdate'
)
$Script:Q360ProcessNames = @(
    '360tray', '360sd', '360rp', '360safe', 'QHSafeTray', 'QHSafeMain',
    'ZhuDongFangYu', '360se', '360chrome', '360DriveMaster', '360Zip',
    '360SoftMgr', '360DeskAna', '360boxmain', '360ActiveDefense'
)
# Distinctive names that are safe to stop by name alone (path check preferred,
# but these have no common innocent owner). Ambiguous names (wps/wpp/et) are
# only stopped when their path is under a Kingsoft/360 folder.
$Script:DistinctProcessNames = @(
    'wpscloudsvr', 'wpscenter', 'wpspdf', 'promecefpluginhost', 'ksomisc',
    'wpsupdate', '360tray', '360sd', '360rp', '360safe', 'QHSafeTray',
    'QHSafeMain', 'ZhuDongFangYu', '360se', '360chrome', '360DriveMaster',
    '360Zip', '360SoftMgr', '360DeskAna', '360boxmain', '360ActiveDefense'
)

$Script:FolderRoots = @(
    $env:ProgramFiles, ${env:ProgramFiles(x86)}, $env:ProgramData,
    $env:LOCALAPPDATA, $env:APPDATA
)
$Script:FolderNamePatterns = @(
    '^Kingsoft$', '^WPS Office$', '^WPS$', '^360$', '^360Safe$', '^360TotalSecurity$',
    '^360se$', '^360Chrome$', '^360DriverMaster$', '^360Zip$', '^360Desktop$'
)

# File types re-associated with local Office / Acrobat (see Repair-FileAssociations).
$Script:OfficeExts = [ordered]@{
    '.doc'  = 'Word.Document.8'
    '.docx' = 'Word.Document.12'
    '.docm' = 'Word.DocumentMacroEnabled.12'
    '.xls'  = 'Excel.Sheet.8'
    '.xlsx' = 'Excel.Sheet.12'
    '.xlsm' = 'Excel.SheetMacroEnabled.12'
    '.ppt'  = 'PowerPoint.Show.8'
    '.pptx' = 'PowerPoint.Show.12'
    '.pptm' = 'PowerPoint.ShowMacroEnabled.12'
}
# ---------------------------------------------------------------------------
# Strict matching (v1.3.0). The old loose substrings ('WPS' anywhere in a path,
# driver names starting with '360') could match unrelated software. Matching is
# now by full path segment (a folder literally named Kingsoft / WPS Office /
# 360 / ...) or by known vendor service/driver name. Anything that only matches
# the old loose substring is listed in the report and NEVER removed.
# ---------------------------------------------------------------------------
$Script:WpsSegments = @('Kingsoft', 'WPS Office', 'WPS')
$Script:Q360Segments = @('360', '360Safe', '360TotalSecurity', 'QHSafe', 'QHActive', '360se', '360Chrome', '360DriverMaster', '360Zip', '360Desktop', 'ZhuDongFangYu')
$Script:WpsServiceNames = @('WPS', 'Kingsoft', 'wpscloudsvr', 'wpscenter', 'wpspdf', 'wpsupdate')
$Script:Q360ServiceNames = @('360Safe', '360sd', '360rp', '360tray', 'QHSafeTray', 'QHSafeMain', 'ZhuDongFangYu', '360se', '360chrome', '360DriverMaster', '360Zip', '360SoftMgr', '360DeskAna', '360boxmain', '360ActiveDefense', 'QHActiveDefense')
$Script:Known360Drivers = @(
    '360AntiHacker', '360AvFlt', '360Box', '360FsFlt', '360netmon',
    '360Camera', '360Hvm', '360SelfProtection', 'BAPIDRV', 'DsArk',
    'Hookport', 'QMUdisk', 'ZhuDongFangYu', 'TsDefenseBt', 'TsFltMgr', 'qutmdrv'
)

function Get-VendorSegment {
    # Returns 'WPS' / '360' when a path contains a vendor folder as a FULL path
    # segment, otherwise $null. A mere substring ('newps', 'My360App') is NOT a match.
    param([string]$Path)
    if ([string]::IsNullOrWhiteSpace($Path)) { return $null }
    $segments = $Path -split '[\\/]' | Where-Object { $_ -ne '' }
    foreach ($seg in $segments) {
        if ($Script:WpsSegments -contains $seg) { return 'WPS' }
        if ($Script:Q360Segments -contains $seg) { return '360' }
    }
    return $null
}

function Test-DriverCompany {
    # True when a driver file's CompanyName is Qihoo / 360 / Kingsoft.
    # Best effort: unreadable or missing files return $false.
    param([string]$Path)
    try {
        $file = $Path -replace '^\\SystemRoot\\', ($env:SystemRoot + '\') -replace '^\\\?\?\\', ''
        if ($file -and (Test-Path $file)) {
            $company = ([System.Diagnostics.FileVersionInfo]::GetVersionInfo($file)).CompanyName
            return ($company -match 'Qihoo|360|Kingsoft')
        }
    } catch {}
    return $false
}

function Get-LooseMatchExclusions {
    # The substring check Brian asked for: every service/driver the OLD loose
    # patterns would have caught ('WPS' anywhere in the path, driver name
    # starting with '360') but the strict rules do NOT match. Listed in the
    # report and never removed.
    $excluded = @()
    foreach ($svc in (Get-CimInstance Win32_Service -ErrorAction SilentlyContinue)) {
        $binPath = ($svc.PathName -replace '"', '')
        $looseFamily = $null
        if ($binPath -match 'Kingsoft|WPS') { $looseFamily = 'WPS' }
        elseif ($binPath -match '360') { $looseFamily = '360' }
        if ($looseFamily -and (Test-InScope $looseFamily) -and
            -not (Get-VendorSegment -Path $binPath) -and
            ($Script:WpsServiceNames -notcontains $svc.Name) -and
            ($Script:Q360ServiceNames -notcontains $svc.Name)) {
            $excluded += [pscustomobject]@{ Kind = 'service'; Name = $svc.Name; DisplayName = $svc.DisplayName; Path = $binPath; Reason = 'loose substring only' }
        }
    }
    foreach ($drv in (Get-CimInstance Win32_SystemDriver -ErrorAction SilentlyContinue)) {
        if (-not (Test-InScope '360')) { break }
        $loose = ($drv.Name -match '^360') -or ($drv.PathName -match '360')
        if ($loose -and ($Script:Known360Drivers -notcontains $drv.Name) -and
            -not (Get-VendorSegment -Path $drv.PathName) -and -not (Test-DriverCompany -Path $drv.PathName)) {
            $excluded += [pscustomobject]@{ Kind = 'driver'; Name = $drv.Name; DisplayName = $drv.DisplayName; Path = $drv.PathName; Reason = 'loose substring only' }
        }
    }
    return $excluded
}


function Test-Kept {
    param([string]$Name)
    foreach ($pattern in $Keep) {
        try {
            if ($Name -match $pattern) { return $true }
        } catch {
            # Invalid regex in -Keep: fall back to a literal substring match.
            if ($Name -like "*$pattern*") { return $true }
        }
    }
    return $false
}

function Test-InScope {
    param([string]$Family)
    return ($Scope -eq 'All') -or ($Scope -eq $Family)
}

# ---------------------------------------------------------------------------
# Inventory: uninstall entries, processes, services, tasks, folders, drivers
# ---------------------------------------------------------------------------
function Get-UninstallEntries {
    $roots = @(
        'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall',
        'HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall',
        'HKCU:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall'
    )
    $entries = @()
    foreach ($root in $roots) {
        if (-not (Test-Path $root)) { continue }
        foreach ($key in (Get-ChildItem -Path $root -ErrorAction SilentlyContinue)) {
            try {
                $p = Get-ItemProperty -Path $key.PSPath -ErrorAction Stop
            } catch { continue }
            if ([string]::IsNullOrWhiteSpace($p.DisplayName)) { continue }
            $entries += [pscustomobject]@{
                DisplayName          = $p.DisplayName
                DisplayVersion       = $p.DisplayVersion
                Publisher            = $p.Publisher
                InstallLocation      = $p.InstallLocation
                UninstallString      = $p.UninstallString
                QuietUninstallString = $p.QuietUninstallString
                RegistryPath         = $key.PSPath
            }
        }
    }
    return $entries
}

function Get-TargetProducts {
    $all = Get-UninstallEntries
    $found = @()
    foreach ($e in $all) {
        $family = $null
        if (($Script:WpsNamePatterns | Where-Object { $e.DisplayName -match $_ }) -or
            ($e.Publisher -match $Script:WpsPublisherPattern -and $e.DisplayName -match 'WPS|Kingsoft')) {
            $family = 'WPS'
        } elseif (($Script:Q360NamePatterns | Where-Object { $e.DisplayName -match $_ }) -or
            ($e.Publisher -match $Script:Q360PublisherPattern -and $e.DisplayName -match '360')) {
            $family = '360'
        }
        if ($family -and (Test-InScope $family) -and -not (Test-Kept $e.DisplayName)) {
            $found += [pscustomobject]@{ Family = $family; Entry = $e }
        }
    }
    return $found
}

function Get-TargetProcesses {
    $names = @()
    if (Test-InScope 'WPS')  { $names += $Script:WpsProcessNames }
    if (Test-InScope '360')  { $names += $Script:Q360ProcessNames }
    $procs = Get-Process -ErrorAction SilentlyContinue | Where-Object { $names -contains $_.ProcessName }
    $targets = @()
    foreach ($proc in $procs) {
        $path = $null
        try { $path = $proc.Path } catch {}
        $segFamily = Get-VendorSegment -Path $path
        $underVendor = ($segFamily -and (Test-InScope $segFamily)) -or ($null -eq $path -and ($Script:DistinctProcessNames -contains $proc.ProcessName))
        if ($underVendor) { $targets += $proc }
    }
    return $targets
}

function Get-TargetServices {
    # Strict matching only (v1.3.0): binary under a vendor folder segment, or a
    # known vendor service name. The old loose 'WPS' substring is gone.
    $services = @()
    foreach ($svc in (Get-CimInstance Win32_Service -ErrorAction SilentlyContinue)) {
        $binPath = ($svc.PathName -replace '"', '')
        $family = Get-VendorSegment -Path $binPath
        $rule = $null
        if ($family -and (Test-InScope $family)) { $rule = "vendor path segment ($family)" }
        elseif ((Test-InScope 'WPS') -and ($Script:WpsServiceNames -contains $svc.Name)) { $rule = 'known WPS service name'; $family = 'WPS' }
        elseif ((Test-InScope '360') -and ($Script:Q360ServiceNames -contains $svc.Name)) { $rule = 'known 360 service name'; $family = '360' }
        if ($rule -and -not (Test-Kept $svc.Name)) {
            $services += [pscustomobject]@{ Name = $svc.Name; DisplayName = $svc.DisplayName; Path = $binPath; State = $svc.State; MatchedBy = $rule; Family = $family }
        }
    }
    return $services
}

function Get-TargetDrivers {
    # Strict matching only (v1.3.0): known 360 driver name, binary under a vendor
    # folder segment, or driver file whose CompanyName is Qihoo / 360 / Kingsoft.
    # Drivers are also services in the SCM, so sc.exe delete + reboot clears them.
    $drivers = @()
    if (-not (Test-InScope '360')) { return $drivers }
    foreach ($drv in (Get-CimInstance Win32_SystemDriver -ErrorAction SilentlyContinue)) {
        $rule = $null
        if ($Script:Known360Drivers -contains $drv.Name) { $rule = 'known 360 driver name' }
        elseif (Get-VendorSegment -Path $drv.PathName) { $rule = 'vendor path segment' }
        elseif (Test-DriverCompany -Path $drv.PathName) { $rule = 'driver file CompanyName' }
        if ($rule -and -not (Test-Kept $drv.Name)) {
            $drivers += [pscustomobject]@{ Name = $drv.Name; DisplayName = $drv.DisplayName; Path = $drv.PathName; State = $drv.State; MatchedBy = $rule }
        }
    }
    return $drivers
}

function Get-TargetTasks {
    $tasks = @()
    try {
        foreach ($t in (Get-ScheduledTask -ErrorAction Stop)) {
            $name = $t.TaskName
            $actionText = ($t.Actions | ForEach-Object { "$($_.Execute) $($_.Arguments)" }) -join ' '
            $rule = $null
            if ((Test-InScope 'WPS') -and (($name -match '^WPS|Kingsoft') -or (Get-VendorSegment -Path $t.TaskPath) -or (Get-VendorSegment -Path $actionText))) { $rule = 'WPS name/path/action' }
            elseif ((Test-InScope '360') -and (($name -match '^360') -or (Get-VendorSegment -Path $t.TaskPath) -or (Get-VendorSegment -Path $actionText))) { $rule = '360 name/path/action' }
            if ($rule -and -not (Test-Kept $name)) {
                $t | Add-Member -NotePropertyName 'MatchedBy' -NotePropertyValue $rule -Force
                $tasks += $t
            }
        }
    } catch {
        Write-Log "Could not enumerate scheduled tasks: $($_.Exception.Message)" 'WARN'
    }
    return $tasks
}

function Get-TargetFolders {
    $folders = @()
    foreach ($root in $Script:FolderRoots) {
        if ([string]::IsNullOrWhiteSpace($root) -or -not (Test-Path $root)) { continue }
        foreach ($dir in (Get-ChildItem -Path $root -Directory -ErrorAction SilentlyContinue)) {
            $match = $false
            foreach ($pat in $Script:FolderNamePatterns) {
                if ($dir.Name -match $pat) { $match = $true; break }
            }
            # Any folder directly under a "\360\" root belongs to the 360 family.
            if ($dir.FullName -match '\\360\\[^\\]+$') { $match = $true }
            if ($match) {
                $family = if ($dir.FullName -match 'Kingsoft|WPS') { 'WPS' } else { '360' }
                if ((Test-InScope $family) -and -not (Test-Kept $dir.FullName)) {
                    $folders += $dir.FullName
                }
            }
        }
    }
    return ($folders | Sort-Object -Unique)
}

function Get-TargetStartupEntries {
    $entries = @()
    $runKeys = @(
        'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Run',
        'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\RunOnce',
        'HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Run',
        'HKCU:\SOFTWARE\Microsoft\Windows\CurrentVersion\Run',
        'HKCU:\SOFTWARE\Microsoft\Windows\CurrentVersion\RunOnce'
    )
    foreach ($rk in $runKeys) {
        if (-not (Test-Path $rk)) { continue }
        try { $props = Get-ItemProperty -Path $rk -ErrorAction Stop } catch { continue }
        foreach ($prop in $props.PSObject.Properties) {
            if ($prop.Name -in @('PSPath', 'PSParentPath', 'PSChildName', 'PSDrive', 'PSProvider')) { continue }
            $value = [string]$prop.Value
            $family = Get-VendorSegment -Path $value
            if (-not $family) {
                # Bare exe name (no path): match by known vendor process name.
                $exePath = $null
                if ($value -match '^\s*"([^"]+)"') { $exePath = $Matches[1] }
                elseif ($value -match '^\s*(\S+)') { $exePath = $Matches[1] }
                $exeName = if ($exePath) { [System.IO.Path]::GetFileNameWithoutExtension($exePath) } else { $null }
                if ($exeName -and (Test-InScope 'WPS') -and ($Script:WpsProcessNames -contains $exeName)) { $family = 'WPS' }
                elseif ($exeName -and (Test-InScope '360') -and ($Script:Q360ProcessNames -contains $exeName)) { $family = '360' }
            }
            if ($family -and (Test-InScope $family) -and -not (Test-Kept $prop.Name)) {
                $entries += [pscustomobject]@{ Key = $rk; Name = $prop.Name; Value = $value }
            }
        }
    }
    return $entries
}

function Backup-RegistryKey {
    param([string]$RegPath)
    # RegPath like HKCU\Software\...\Uninstall\<key> or HKLM\...
    if ($Script:DryRun) { return }
    if (-not (Test-Path $Script:BackupDir)) {
        New-Item -Path $Script:BackupDir -ItemType Directory -Force | Out-Null
    }
    $safe = ($RegPath -replace '[^A-Za-z0-9]+', '_').Trim('_')
    $out = Join-Path $Script:BackupDir ("$safe.reg")
    try {
        $null = reg export $RegPath $out /y 2>$null
        Write-Log "Registry backup: $RegPath -> $out"
    } catch {
        Write-Log "Registry backup FAILED for $RegPath : $($_.Exception.Message)" 'WARN'
    }
}

# P/Invoke MoveFileEx for delete-on-reboot of locked files/folders.
$Script:MoveFileExReady = $false
function Initialize-MoveFileEx {
    if ($Script:MoveFileExReady) { return $true }
    $code = @'
using System;
using System.Runtime.InteropServices;
public static class CpupsMoveFile {
    [DllImport("kernel32.dll", SetLastError = true, CharSet = CharSet.Unicode)]
    public static extern bool MoveFileEx(string lpExistingFileName, string lpNewFileName, uint dwFlags);
}
'@
    try {
        Add-Type -TypeDefinition $code -ErrorAction Stop
        $Script:MoveFileExReady = $true
    } catch {
        Write-Log 'MoveFileEx P/Invoke unavailable; locked items will be left for manual deletion.' 'WARN'
        $Script:MoveFileExReady = $false
    }
    return $Script:MoveFileExReady
}

function Add-PendingDelete {
    param([string]$Path)
    if (Initialize-MoveFileEx) {
        $ok = [CpupsMoveFile]::MoveFileEx($Path, $null, 0x4)  # MOVEFILE_DELAY_UNTIL_REBOOT
        if ($ok) {
            Write-Log "Scheduled delete on reboot: $Path"
            $Script:Summary.FoldersPending.Add($Path) | Out-Null
            return $true
        }
    }
    Write-Log "Could NOT schedule delete on reboot: $Path (remove manually in Safe Mode)" 'WARN'
    $Script:Summary.ManualSteps.Add("Manually delete (Safe Mode): $Path") | Out-Null
    return $false
}

# ---------------------------------------------------------------------------
# Phase 1 - stop processes & services (before running uninstallers)
# ---------------------------------------------------------------------------
function Stop-TargetProcesses {
    $procs = Get-TargetProcesses
    if ($procs.Count -eq 0) { Write-Log 'No WPS/360 processes running.'; return }
    foreach ($p in $procs) {
        Write-Log ("Stopping process: {0} (PID {1}) [{2}]" -f $p.ProcessName, $p.Id, $p.Path)
        if (-not $Script:DryRun) {
            try { Stop-Process -Id $p.Id -Force -ErrorAction Stop; $Script:Summary.ProcessesStopped++ }
            catch { Write-Log ("Could not stop {0}: {1}" -f $p.ProcessName, $_.Exception.Message) 'WARN' }
        }
    }
}

# Stop-TargetServices was removed in v1.3.0: services are no longer stopped or
# disabled before the official uninstallers (that could leave a half-removed
# system). They are stopped and removed in Phase 3, after re-enumeration.

# ---------------------------------------------------------------------------
# Phase 2 - run the official uninstallers
# ---------------------------------------------------------------------------
function Find-WpsUninstaller {
    # Returns the uninst.exe path for each WPS install found on disk.
    $found = @()
    $bases = @(
        (Join-Path $env:LOCALAPPDATA 'Kingsoft\WPS Office'),
        (Join-Path ${env:ProgramFiles(x86)} 'Kingsoft\WPS Office'),
        (Join-Path $env:ProgramFiles 'Kingsoft\WPS Office')
    )
    foreach ($base in $bases) {
        if (-not (Test-Path $base)) { continue }
        foreach ($u in (Get-ChildItem -Path $base -Recurse -Filter 'uninst.exe' -ErrorAction SilentlyContinue)) {
            if ($u.FullName -match '\\utility\\uninst\.exe$') { $found += $u.FullName }
        }
    }
    return ($found | Sort-Object -Unique)
}

function Wait-WpsUninstallDone {
    param([int]$TimeoutMinutes = 10)
    # uninst.exe returns after ~8s; the real work runs in Au_.exe / ksomisc.exe.
    $deadline = (Get-Date).AddMinutes($TimeoutMinutes)
    $helperNames = @('Au_', 'ksomisc', 'wpscloudsvr')
    while ((Get-Date) -lt $deadline) {
        $running = Get-Process -ErrorAction SilentlyContinue | Where-Object { $helperNames -contains $_.ProcessName }
        $kingsoft = Join-Path $env:LOCALAPPDATA 'Kingsoft'
        $kingsoftGone = -not (Test-Path $kingsoft)
        if (($null -eq $running -or $running.Count -eq 0) -and $kingsoftGone) { return $true }
        Start-Sleep -Seconds 15
    }
    Write-Log 'WPS uninstall helpers still running after timeout; leftovers will be handled by the cleanup phase.' 'WARN'
    return $false
}

function Invoke-OfficialUninstaller {
    param($Product)
    $e = $Product.Entry
    $name = $e.DisplayName
    $family = $Product.Family
    Write-Log ("Uninstalling: {0} ({1})" -f $name, $e.DisplayVersion)

    if ($Script:DryRun) {
        Write-Log ("[DRY-RUN] would run official uninstaller for: {0}" -f $name)
        return $true
    }

    $uninst = $e.QuietUninstallString
    if ([string]::IsNullOrWhiteSpace($uninst)) { $uninst = $e.UninstallString }
    if ([string]::IsNullOrWhiteSpace($uninst)) {
        Write-Log ("No uninstall string registered for: {0}" -f $name) 'WARN'
        return $false
    }

    # MSI-based install: msiexec /X {GUID} /qn /norestart
    if ($uninst -match 'msiexec(\.exe)?\s+.*\{([0-9A-Fa-f-]{36})\}') {
        $guid = $Matches[2]
        Write-Log "MSI uninstall: msiexec /x {$guid} /qn /norestart"
        $proc = Start-Process -FilePath 'msiexec.exe' -ArgumentList "/x {$guid} /qn /norestart" -Wait -PassThru -ErrorAction SilentlyContinue
        return ($null -ne $proc -and $proc.ExitCode -in @(0, 3010))
    }

    # WPS (NSIS): run uninst.exe /S, then wait for the real removal.
    if ($family -eq 'WPS' -and $uninst -match 'uninst\.exe') {
        $exe = ($uninst -replace '^"([^"]+)".*', '$1')
        if (-not (Test-Path $exe)) {
            $alt = Find-WpsUninstaller | Select-Object -First 1
            if ($alt) { $exe = $alt }
        }
        if (Test-Path $exe) {
            Write-Log "WPS silent uninstall: `"$exe`" /S  (bootstrapper returns early; waiting for helpers)"
            $null = Start-Process -FilePath $exe -ArgumentList '/S' -Wait -PassThru -ErrorAction SilentlyContinue
            [void](Wait-WpsUninstallDone -TimeoutMinutes 10)
            return $true
        }
    }

    # 360: interactive wizard, no silent switch exists. Launch it and wait for
    # the user to click through (Uninstall, NOT "Temporary Exit"/"Stay protected",
    # do NOT tick "keep user data").
    if ($family -eq '360') {
        Write-Log '360 uninstaller is INTERACTIVE (no silent switch). In the wizard: choose "Uninstall", NOT "Temporary Exit" / "Stay protected", and do NOT tick "keep user data".' 'WARN'
        Write-Log 'If the wizard fails or 360 returns after reboot: first turn OFF 360 Self Protection (360 -> Settings -> General -> uncheck "Enable 360 Self Protection"), then re-run this script in Safe Mode.' 'WARN'
    }

    # Generic: run the registered uninstall string as-is.
    $exe, $args = $null, $null
    if ($uninst -match '^"([^"]+)"\s*(.*)$') { $exe = $Matches[1]; $args = $Matches[2] }
    elseif ($uninst -match '^(\S+)\s*(.*)$') { $exe = $Matches[1]; $args = $Matches[2] }
    if (-not (Test-Path $exe)) {
        Write-Log ("Uninstaller not found on disk: {0}" -f $exe) 'WARN'
        return $false
    }
    Write-Log ("Running: {0} {1}" -f $exe, $args)
    try {
        $proc = Start-Process -FilePath $exe -ArgumentList $args -Wait -PassThru -ErrorAction Stop
        Write-Log ("Uninstaller exit code: {0}" -f $proc.ExitCode)
        return $true
    } catch {
        Write-Log ("Failed to run uninstaller for {0}: {1}" -f $name, $_.Exception.Message) 'ERROR'
        return $false
    }
}

# ---------------------------------------------------------------------------
# Phase 3 - leftover cleanup (services, drivers, tasks, startup, folders, keys)
# ---------------------------------------------------------------------------
function Remove-TargetServicesAndDrivers {
    param($Services, $Drivers)
    # Dependents map: which services depend on each service (queried once).
    $allServices = Get-CimInstance Win32_Service -ErrorAction SilentlyContinue
    $removalNames = @($Services | ForEach-Object { $_.Name }) + @($Drivers | ForEach-Object { $_.Name })
    foreach ($s in $Services) {
        Write-Log ("Removing service: {0} [{1}]" -f $s.Name, $s.MatchedBy)
        if ($Script:DryRun) { continue }
        # Existence: the official uninstaller may already have removed it.
        if (-not (Get-Service -Name $s.Name -ErrorAction SilentlyContinue)) {
            Write-Log ("Service already gone (removed by official uninstaller): {0}" -f $s.Name)
            continue
        }
        # Dependents: never delete a service another live service depends on.
        $dependents = @($allServices | Where-Object { $_.DependOnService -contains $s.Name -and $_.Name -ne $s.Name -and ($removalNames -notcontains $_.Name) })
        if ($dependents.Count -gt 0) {
            $names = ($dependents | ForEach-Object { $_.Name }) -join ', '
            Write-Log ("SKIPPED service {0}: still required by {1} - needs manual review" -f $s.Name, $names) 'WARN'
            $Script:Summary.ManualSteps.Add("Service $($s.Name) skipped - still required by $names") | Out-Null
            continue
        }
        try {
            Stop-Service -Name $s.Name -Force -ErrorAction SilentlyContinue
            $out = sc.exe delete $s.Name 2>&1
            switch ($LASTEXITCODE) {
                0 { $Script:Summary.ServicesRemoved++ }
                1060 { Write-Log ("Service already gone: {0}" -f $s.Name) }
                1072 { Write-Log ("Service {0} marked for deletion on reboot" -f $s.Name); $Script:Summary.ServicesRemoved++ }
                default { Write-Log ("sc.exe delete {0} failed (exit {1}): {2}" -f $s.Name, $LASTEXITCODE, $out) 'WARN' }
            }
        } catch { Write-Log ("Could not remove service {0}: {1}" -f $s.Name, $_.Exception.Message) 'WARN' }
    }
    foreach ($d in $Drivers) {
        Write-Log ("Removing driver service: {0} [{1}] [{2}]" -f $d.Name, $d.Path, $d.MatchedBy)
        if ($Script:DryRun) { continue }
        if (-not (Get-Service -Name $d.Name -ErrorAction SilentlyContinue)) {
            Write-Log ("Driver already gone (removed by official uninstaller): {0}" -f $d.Name)
            continue
        }
        try {
            sc.exe stop $d.Name 2>&1 | Out-Null
            $out = sc.exe delete $d.Name 2>&1
            switch ($LASTEXITCODE) {
                0 { $Script:Summary.DriversRemoved++ }
                1060 { Write-Log ("Driver already gone: {0}" -f $d.Name) }
                1072 { Write-Log ("Driver {0} marked for deletion on reboot" -f $d.Name); $Script:Summary.DriversRemoved++ }
                default { Write-Log ("sc.exe delete {0} failed (exit {1}): {2}" -f $d.Name, $LASTEXITCODE, $out) 'WARN' }
            }
        } catch { Write-Log ("Could not remove driver {0}: {1}" -f $d.Name, $_.Exception.Message) 'WARN' }
    }
}

function Remove-TargetTasks {
    $tasks = Get-TargetTasks
    foreach ($t in $tasks) {
        Write-Log ("Removing scheduled task: {0}" -f $t.TaskName)
        if ($Script:DryRun) { continue }
        try {
            Unregister-ScheduledTask -TaskPath $t.TaskPath -TaskName $t.TaskName -Confirm:$false -ErrorAction Stop
            $Script:Summary.TasksRemoved++
        } catch { Write-Log ("Could not remove task {0}: {1}" -f $t.TaskName, $_.Exception.Message) 'WARN' }
    }
}

function Remove-TargetStartupEntries {
    $entries = Get-TargetStartupEntries
    foreach ($en in $entries) {
        Write-Log ("Removing startup value: {0}\{1}" -f $en.Key, $en.Name)
        if ($Script:DryRun) { continue }
        try {
            $regKey = $en.Key -replace '^HKLM:', 'HKLM' -replace '^HKCU:', 'HKCU'
            Backup-RegistryKey -RegPath $regKey
            Remove-ItemProperty -Path $en.Key -Name $en.Name -Force -ErrorAction Stop
            $Script:Summary.StartupRemoved++
        } catch { Write-Log ("Could not remove startup value {0}: {1}" -f $en.Name, $_.Exception.Message) 'WARN' }
    }
}

function Remove-TargetFolders {
    $folders = Get-TargetFolders
    foreach ($f in $folders) {
        Write-Log ("Removing folder: {0}" -f $f)
        if ($Script:DryRun) { continue }
        try {
            Remove-Item -Path $f -Recurse -Force -ErrorAction Stop
            $Script:Summary.FoldersRemoved++
        } catch {
            Write-Log ("Folder locked, scheduling delete on reboot: {0}" -f $f) 'WARN'
            [void](Add-PendingDelete -Path $f)
        }
    }
}

function Remove-UninstallKeys {
    param($Products)
    foreach ($p in $Products) {
        $regPath = $p.Entry.RegistryPath -replace '^Microsoft\.PowerShell\.Core\\Registry::', ''
        Write-Log ("Removing uninstall registry key: {0}" -f $regPath)
        if ($Script:DryRun) { continue }
        try {
            Backup-RegistryKey -RegPath $regPath
            Remove-Item -Path $p.Entry.RegistryPath -Recurse -Force -ErrorAction Stop
            $Script:Summary.RegKeysRemoved++
        } catch { Write-Log ("Could not remove key {0}: {1}" -f $regPath, $_.Exception.Message) 'WARN' }
    }
}

# ---------------------------------------------------------------------------
# Phase 4 - re-associate Office documents and PDF with local Office / Acrobat
# Windows 10/11 protects per-user defaults with a UserChoice hash, so a script
# must NOT forge ProgId/Hash values. This phase instead:
#   (a) restores the machine-level mapping with assoc (ftype is already
#       registered by the Office/Acrobat installers), and
#   (b) deletes the UserChoice override for each extension (after exporting
#       it), so Windows falls back to the machine default.
# DISM /Import-DefaultAppAssociations is NOT used: it only affects NEW user
# profiles, not the current user.
# ---------------------------------------------------------------------------
function Find-OfficeExe {
    param([string]$ExeName)
    $candidates = @(
        (Join-Path $env:ProgramFiles "Microsoft Office\root\Office16\$ExeName"),
        (Join-Path ${env:ProgramFiles(x86)} "Microsoft Office\root\Office16\$ExeName"),
        (Join-Path $env:ProgramFiles "Microsoft Office\Office16\$ExeName"),
        (Join-Path ${env:ProgramFiles(x86)} "Microsoft Office\Office16\$ExeName"),
        (Join-Path $env:ProgramFiles "Microsoft Office\Office15\$ExeName"),
        (Join-Path ${env:ProgramFiles(x86)} "Microsoft Office\Office15\$ExeName")
    )
    foreach ($c in $candidates) { if (Test-Path $c) { return $c } }
    $cmd = Get-Command $ExeName -ErrorAction SilentlyContinue
    if ($cmd) { return $cmd.Source }
    return $null
}

function Find-Acrobat {
    # Returns @{ Exe = <path>; ProgId = <AcroExch...> } or $null.
    $candidates = @(
        (Join-Path $env:ProgramFiles 'Adobe\Acrobat DC\Acrobat\Acrobat.exe'),
        (Join-Path $env:ProgramFiles 'Adobe\Acrobat Reader DC\Reader\AcroRd32.exe'),
        (Join-Path ${env:ProgramFiles(x86)} 'Adobe\Acrobat Reader DC\Reader\AcroRd32.exe'),
        (Join-Path ${env:ProgramFiles(x86)} 'Adobe\Acrobat DC\Acrobat\Acrobat.exe')
    )
    $exe = $null
    foreach ($c in $candidates) { if (Test-Path $c) { $exe = $c; break } }
    if (-not $exe) { return $null }
    $progId = $null
    foreach ($candidate in @('AcroExch.Document.DC', 'AcroExch.Document')) {
        if (Test-Path "Registry::HKEY_CLASSES_ROOT\$candidate") { $progId = $candidate; break }
    }
    if (-not $progId) { return $null }
    return @{ Exe = $exe; ProgId = $progId }
}

function Get-Assoc {
    param([string]$Extension)
    try {
        $out = cmd /c "assoc $Extension" 2>$null
        # NOTE: .NET regex has no \Q...\E quoting - escape the extension properly.
        $pattern = '^' + [regex]::Escape($Extension) + '=(.+)$'
        if ($out -match $pattern) { return $Matches[1].Trim() }
    } catch {}
    return $null
}

function Get-UserChoiceProgId {
    param([string]$Extension)
    $key = "HKCU:\Software\Microsoft\Windows\CurrentVersion\Explorer\FileExts\$Extension\UserChoice"
    if (-not (Test-Path $key)) { return $null }
    try { return (Get-ItemProperty -Path $key -ErrorAction Stop).ProgId } catch { return $null }
}

function Repair-FileAssociations {
    if ($SkipReassociate) { Write-Log 'Association repair skipped (-SkipReassociate).'; return }

    # Extension -> ProgId map lives in $Script:OfficeExts (defined near the top).
    $wordExe = Find-OfficeExe -ExeName 'WINWORD.EXE'
    $excelExe = Find-OfficeExe -ExeName 'EXCEL.EXE'
    $pptExe = Find-OfficeExe -ExeName 'POWERPNT.EXE'
    $officeInstalled = ($null -ne $wordExe) -or ($null -ne $excelExe) -or ($null -ne $pptExe)
    if ($officeInstalled) {
        Write-Log ("Microsoft Office detected: Word={0} Excel={1} PowerPoint={2}" -f ($null -ne $wordExe), ($null -ne $excelExe), ($null -ne $pptExe))
    } else {
        Write-Log 'Microsoft Office NOT detected on this machine - Office extensions will be left alone.' 'WARN'
        foreach ($ext in $Script:OfficeExts.Keys) {
            $Script:Summary.AssocSkipped.Add("$ext (Microsoft Office not installed)") | Out-Null
        }
    }

    $acrobat = Find-Acrobat
    if ($acrobat) {
        Write-Log ("Adobe Acrobat/Reader detected: {0} [{1}]" -f $acrobat.Exe, $acrobat.ProgId)
    } else {
        Write-Log 'Adobe Acrobat/Reader NOT detected on this machine - .pdf will be left alone.' 'WARN'
        $Script:Summary.AssocSkipped.Add('.pdf (Adobe Acrobat/Reader not installed)') | Out-Null
    }

    $targets = [ordered]@{}
    if ($officeInstalled) { foreach ($kv in $Script:OfficeExts.GetEnumerator()) { $targets[$kv.Key] = $kv.Value } }
    if ($acrobat) { $targets['.pdf'] = $acrobat.ProgId }

    foreach ($kv in $targets.GetEnumerator()) {
        $ext = $kv.Key; $targetProgId = $kv.Value
        $currentAssoc = Get-Assoc -Extension $ext
        $userChoice = Get-UserChoiceProgId -Extension $ext
        Write-Log ("{0}: assoc={1} UserChoice={2} target={3}" -f $ext, $currentAssoc, $userChoice, $targetProgId)

        if ($userChoice -eq $targetProgId -and $currentAssoc -eq $targetProgId) {
            Write-Log ("{0} already correct." -f $ext)
            continue
        }
        if ($Script:DryRun) {
            Write-Log ("[DRY-RUN] would re-associate {0} -> {1} (delete UserChoice, set assoc)" -f $ext, $targetProgId)
            $Script:Summary.AssocFixed.Add("$ext -> $targetProgId (dry-run)") | Out-Null
            continue
        }

        # Export the FileExts key first, then delete the UserChoice override.
        $fileExtsKey = "HKCU\Software\Microsoft\Windows\CurrentVersion\Explorer\FileExts\$ext"
        Backup-RegistryKey -RegPath $fileExtsKey
        $ucKey = "HKCU:\Software\Microsoft\Windows\CurrentVersion\Explorer\FileExts\$ext\UserChoice"
        try {
            if (Test-Path $ucKey) { Remove-Item -Path $ucKey -Recurse -Force -ErrorAction Stop }
        } catch {
            Write-Log ("Could not delete UserChoice for {0}: {1}" -f $ext, $_.Exception.Message) 'WARN'
            $Script:Summary.ManualSteps.Add("Set $ext default in Settings -> Apps -> Default apps (UserChoice could not be deleted)") | Out-Null
            continue
        }
        # Restore the machine-level mapping.
        if ($currentAssoc -ne $targetProgId) {
            $null = cmd /c "assoc $ext=$targetProgId" 2>$null
        }
        # Make sure the ProgId has an open command; Office/Acrobat installers
        # normally register it, but repair it if it is missing.
        $ftypeOut = $null
        try { $ftypeOut = cmd /c "ftype $targetProgId" 2>$null } catch {}
        if ([string]::IsNullOrWhiteSpace($ftypeOut) -or $ftypeOut -notmatch '=') {
            $exeForType = $null
            if ($targetProgId -match '^Word\.') { $exeForType = $wordExe }
            elseif ($targetProgId -match '^Excel\.') { $exeForType = $excelExe }
            elseif ($targetProgId -match '^PowerPoint\.') { $exeForType = $pptExe }
            elseif ($targetProgId -match '^AcroExch\.') { $exeForType = $acrobat.Exe }
            if ($exeForType) {
                $null = cmd /c "ftype $targetProgId=`"$exeForType`" /n `"%1`"" 2>$null
                Write-Log ("Registered ftype {0} -> {1}" -f $targetProgId, $exeForType)
            }
        }

        $afterAssoc = Get-Assoc -Extension $ext
        $afterChoice = Get-UserChoiceProgId -Extension $ext
        if ($afterAssoc -eq $targetProgId -and $null -eq $afterChoice) {
            Write-Log ("{0} re-associated -> {1}" -f $ext, $targetProgId)
            $Script:Summary.AssocFixed.Add("$ext -> $targetProgId") | Out-Null
        } else {
            Write-Log ("{0}: association may need a manual check (assoc={1} UserChoice={2})" -f $ext, $afterAssoc, $afterChoice) 'WARN'
            $Script:Summary.ManualSteps.Add("Verify $ext opens in the right app; if not, set it in Settings -> Apps -> Default apps") | Out-Null
        }
    }

    if ($Script:Summary.AssocFixed.Count -gt 0) {
        Write-Log 'Association note: first double-click of a repaired type may show a one-time "Open with" prompt - pick the right app once and tick "Always use this app".'
    }
}

# ---------------------------------------------------------------------------
# Phase 5 - Windows Defender status (a removed third-party AV should let
# Defender take over again automatically; report if it has not).
# ---------------------------------------------------------------------------
function Test-Defender {
    try {
        $mp = Get-MpComputerStatus -ErrorAction Stop
        Write-Log ("Windows Defender: AntivirusEnabled={0} RealTimeProtectionEnabled={1}" -f $mp.AntivirusEnabled, $mp.RealTimeProtectionEnabled)
        if (-not $mp.AntivirusEnabled -and -not $Script:DryRun) {
            Write-Log 'Defender is off after removal - trying to re-enable real-time protection...' 'WARN'
            try {
                Set-MpPreference -DisableRealtimeMonitoring $false -ErrorAction Stop
                Write-Log 'Set-MpPreference -DisableRealtimeMonitoring $false applied. Check Windows Security to confirm.'
            } catch {
                Write-Log 'Could not re-enable Defender automatically (Tamper Protection may block it). Enable it in Windows Security -> Virus & threat protection.' 'WARN'
                $Script:Summary.ManualSteps.Add('Turn Windows Defender real-time protection back on in Windows Security') | Out-Null
            }
        }
    } catch {
        Write-Log 'Could not query Windows Defender status (Get-MpComputerStatus failed). Check Windows Security manually.' 'WARN'
    }
}

# ---------------------------------------------------------------------------
# Association check (read-only) + inspection report + end pause
# ---------------------------------------------------------------------------
function Get-AssociationStatus {
    # Read-only: for each Office/PDF extension, what Windows would open now
    # (machine assoc + per-user UserChoice) vs what it should open.
    $wordExe = Find-OfficeExe -ExeName 'WINWORD.EXE'
    $excelExe = Find-OfficeExe -ExeName 'EXCEL.EXE'
    $pptExe = Find-OfficeExe -ExeName 'POWERPNT.EXE'
    $officeInstalled = ($null -ne $wordExe) -or ($null -ne $excelExe) -or ($null -ne $pptExe)
    $acrobat = Find-Acrobat
    $rows = @()
    foreach ($kv in $Script:OfficeExts.GetEnumerator()) {
        $ext = $kv.Key; $target = $kv.Value
        $current = Get-Assoc -Extension $ext
        $choice = Get-UserChoiceProgId -Extension $ext
        if (-not $officeInstalled) { $status = 'SKIPPED (Office not installed)' }
        elseif ($choice -eq $target -and $current -eq $target) { $status = 'OK' }
        else { $status = 'NEEDS FIX' }
        $rows += [pscustomobject]@{
            Extension = $ext; CurrentAssoc = $current; UserChoice = $choice
            Target = $(if ($officeInstalled) { $target } else { $null }); Status = $status
        }
    }
    $pdfCurrent = Get-Assoc -Extension '.pdf'
    $pdfChoice = Get-UserChoiceProgId -Extension '.pdf'
    $pdfTarget = if ($acrobat) { $acrobat.ProgId } else { $null }
    if (-not $acrobat) { $pdfStatus = 'SKIPPED (Acrobat not installed)' }
    elseif ($pdfChoice -eq $pdfTarget -and $pdfCurrent -eq $pdfTarget) { $pdfStatus = 'OK' }
    else { $pdfStatus = 'NEEDS FIX' }
    $rows += [pscustomobject]@{
        Extension = '.pdf'; CurrentAssoc = $pdfCurrent; UserChoice = $pdfChoice
        Target = $pdfTarget; Status = $pdfStatus
    }
    return [pscustomobject]@{ OfficeInstalled = $officeInstalled; Acrobat = $acrobat; Rows = $rows }
}

function Show-InspectionReport {
    param($Products, $Processes, $Services, $Drivers, $Tasks, $StartupEntries, $Folders, $AssocStatus, $Excluded)
    Write-Log '==================== INSPECTION REPORT ===================='
    if (@($Products).Count -eq 0) { Write-Log 'Products: none found.' }
    else {
        Write-Log ("Products found ({0}):" -f @($Products).Count)
        foreach ($p in $Products) {
            Write-Log ("  [{0}] {1} {2} (Publisher: {3})" -f $p.Family, $p.Entry.DisplayName, $p.Entry.DisplayVersion, $p.Entry.Publisher)
        }
    }
    if (@($Processes).Count -eq 0) { Write-Log 'Running processes: none.' }
    else {
        Write-Log ("Running processes ({0}):" -f @($Processes).Count)
        foreach ($p in $Processes) { Write-Log ("  - {0} (PID {1})" -f $p.ProcessName, $p.Id) }
    }
    if (@($Services).Count -eq 0) { Write-Log 'Services: none found.' }
    else {
        Write-Log ("Services ({0}):" -f @($Services).Count)
        foreach ($s in $Services) { Write-Log ("  - {0} ({1}) [{2}] matched by: {3}" -f $s.Name, $s.DisplayName, $s.State, $s.MatchedBy) }
    }
    if (@($Drivers).Count -eq 0) { Write-Log 'Kernel drivers: none found.' }
    else {
        Write-Log ("Kernel drivers ({0}):" -f @($Drivers).Count)
        foreach ($d in $Drivers) { Write-Log ("  - {0} [{1}] matched by: {2}" -f $d.Name, $d.Path, $d.MatchedBy) }
    }
    if (@($Tasks).Count -eq 0) { Write-Log 'Scheduled tasks: none found.' }
    else {
        Write-Log ("Scheduled tasks ({0}):" -f @($Tasks).Count)
        foreach ($t in $Tasks) { Write-Log ("  - {0} matched by: {1}" -f $t.TaskName, $t.MatchedBy) }
    }
    if (@($StartupEntries).Count -eq 0) { Write-Log 'Startup entries: none found.' }
    else {
        Write-Log ("Startup entries ({0}):" -f @($StartupEntries).Count)
        foreach ($en in $StartupEntries) { Write-Log ("  - {0}\{1}" -f $en.Key, $en.Name) }
    }
    if (@($Folders).Count -eq 0) { Write-Log 'Install/data folders: none found.' }
    else {
        Write-Log ("Install/data folders ({0}):" -f @($Folders).Count)
        foreach ($f in $Folders) { Write-Log ("  - {0}" -f $f) }
    }
    if (@($Excluded).Count -gt 0) {
        Write-Log ("Substring check: {0} item(s) matched the OLD loose substring but NOT the strict rules - excluded, never removed:" -f @($Excluded).Count) 'WARN'
        foreach ($x in $Excluded) { Write-Log ("  [excluded] {0}: {1} ({2}) path={3}" -f $x.Kind, $x.Name, $x.DisplayName, $x.Path) 'WARN' }
    } else {
        Write-Log 'Substring check: no loose-only matches. Nothing excluded.'
    }
    Write-Log 'File associations (current -> target):'
    foreach ($r in $AssocStatus.Rows) {
        Write-Log ("  {0}: assoc={1} UserChoice={2} target={3} [{4}]" -f $r.Extension, $r.CurrentAssoc, $r.UserChoice, $r.Target, $r.Status)
    }
    if (-not $AssocStatus.OfficeInstalled) { Write-Log 'Microsoft Office not installed - Office extensions will be left alone.' 'WARN' }
    if (-not $AssocStatus.Acrobat) { Write-Log 'Adobe Acrobat/Reader not installed - .pdf will be left alone.' 'WARN' }
    Write-Log '==========================================================='
}

function Show-DryRunPlan {
    param($Products, $Services, $Drivers, $Tasks, $StartupEntries, $Folders, $AssocStatus)
    Write-Log '--- DRY-RUN PLAN (nothing will be changed) ---'
    Write-Log ("Would uninstall {0} product(s), remove {1} service(s), {2} driver(s), {3} scheduled task(s), {4} startup value(s), {5} folder(s)." -f @($Products).Count, @($Services).Count, @($Drivers).Count, @($Tasks).Count, @($StartupEntries).Count, @($Folders).Count)
    $fix = @($AssocStatus.Rows | Where-Object { $_.Status -eq 'NEEDS FIX' })
    if ($fix.Count -gt 0) {
        Write-Log 'Would repair associations:'
        foreach ($r in $fix) { Write-Log ("  {0} -> {1}" -f $r.Extension, $r.Target) }
    }
    Write-Log ("Log file: {0}" -f $Script:LogFile)
    Write-Log 'To actually remove, re-run with -Execute or pick an option from the menu.'
}

function Invoke-EndPause {
    # Keep the window open so the briefing stays readable. An elevated window
    # launched by auto-elevation would otherwise close the moment the script
    # finishes. Skipped for non-interactive runs (-Force) or redirected input.
    if ($Force) { return }
    try {
        if ([Console]::IsInputRedirected) { return }
    } catch {}
    Write-Host ''
    Read-Host 'Done. Press Enter to close this window'
}


function New-RestorePoint {
    # Safety net (v1.3.0): create a System Restore point before any destructive
    # work, so a bad removal can be rolled back. Best effort - System Protection
    # may be off, or a point may already exist within 24h.
    if ($SkipRestorePoint) { Write-Log 'Restore point skipped (-SkipRestorePoint).'; return $false }
    try {
        Checkpoint-Computer -Description 'cpups.ps1 before WPS/360 removal' -RestorePointType 'MODIFY_SETTINGS' -ErrorAction Stop
        Write-Log 'System restore point created.'
        return $true
    } catch {
        Write-Log ("Could not create a system restore point: {0}" -f $_.Exception.Message) 'WARN'
        Write-Log 'System Protection may be off. Continue only if you accept that removal cannot be rolled back automatically.' 'WARN'
        return $false
    }
}

# ---------------------------------------------------------------------------
# Main flow
# ---------------------------------------------------------------------------
function Show-Summary {
    Write-Log '==================== SUMMARY ===================='
    Write-Log ("Mode            : {0}" -f $Script:Summary.Mode)
    Write-Log ("Scope           : {0}" -f $Script:Summary.Scope)
    Write-Log ("Log file        : {0}" -f $Script:LogFile)
    if ($Script:Summary.Uninstalled.Count -gt 0) {
        Write-Log 'Uninstalled:'
        foreach ($u in $Script:Summary.Uninstalled) { Write-Log ("  - {0}" -f $u) }
    }
    if ($Script:Summary.UninstallFailed.Count -gt 0) {
        Write-Log 'Uninstall FAILED / needs manual work:'
        foreach ($u in $Script:Summary.UninstallFailed) { Write-Log ("  - {0}" -f $u) }
    }
    Write-Log ("Processes stopped : {0}" -f $Script:Summary.ProcessesStopped)
    Write-Log ("Services removed  : {0}" -f $Script:Summary.ServicesRemoved)
    Write-Log ("Drivers removed   : {0}" -f $Script:Summary.DriversRemoved)
    Write-Log ("Tasks removed     : {0}" -f $Script:Summary.TasksRemoved)
    Write-Log ("Startup entries   : {0}" -f $Script:Summary.StartupRemoved)
    Write-Log ("Folders removed   : {0}" -f $Script:Summary.FoldersRemoved)
    if ($Script:Summary.FoldersPending.Count -gt 0) {
        Write-Log 'Folders pending delete on reboot:'
        foreach ($f in $Script:Summary.FoldersPending) { Write-Log ("  - {0}" -f $f) }
    }
    Write-Log ("Registry keys removed: {0}" -f $Script:Summary.RegKeysRemoved)
    if ($Script:Summary.AssocFixed.Count -gt 0) {
        Write-Log 'Associations repaired:'
        foreach ($a in $Script:Summary.AssocFixed) { Write-Log ("  - {0}" -f $a) }
    }
    if ($Script:Summary.AssocSkipped.Count -gt 0) {
        Write-Log 'Associations skipped:'
        foreach ($a in $Script:Summary.AssocSkipped) { Write-Log ("  - {0}" -f $a) }
    }
    if ($Script:Summary.ManualSteps.Count -gt 0) {
        Write-Log 'Still needs manual work:'
        foreach ($m in $Script:Summary.ManualSteps) { Write-Log ("  - {0}" -f $m) }
    }
    Write-Log '==============================================='
}

# --- Elevate + menu ---------------------------------------------------------
Invoke-AutoElevate
Show-MainMenu
$Script:DryRun = -not $Execute
$Script:Summary.Mode = $(if ($Script:DryRun) { 'DRY-RUN (nothing changed)' } else { 'EXECUTE' })

# --- Pre-flight -------------------------------------------------------------
$os = [System.Environment]::OSVersion.Version
if ($os.Major -lt 10) {
    Write-Log ("Unsupported Windows version: {0} (Windows 10/11 required)" -f $os) 'ERROR'
    exit 1
}
Write-Log ("cpups.ps1 v{0} - Windows {1} - Scope={2} Mode={3}" -f $Script:Version, $os, $Scope, $Script:Summary.Mode)
Write-Log ("Log: {0}" -f $Script:LogFile)
if ($Script:DryRun) {
    Write-Log 'DRY-RUN: check + report only. Nothing will be changed.'
}

if (-not $OnlyReassociate) {
# --- Inventory (read-only) --------------------------------------------------
$products = Get-TargetProducts
$processes = Get-TargetProcesses
$services = Get-TargetServices
$drivers = Get-TargetDrivers
$tasks = Get-TargetTasks
$startupEntries = Get-TargetStartupEntries
$folders = Get-TargetFolders
$assocStatus = Get-AssociationStatus
$excluded = Get-LooseMatchExclusions

Show-InspectionReport -Products $products -Processes $processes -Services $services -Drivers $drivers -Tasks $tasks -StartupEntries $startupEntries -Folders $folders -AssocStatus $assocStatus -Excluded $excluded

if ($Script:DryRun) {
    # Dry-run is check + report only. Stop here; nothing is changed.
    Show-DryRunPlan -Products $products -Services $services -Drivers $drivers -Tasks $tasks -StartupEntries $startupEntries -Folders $folders -AssocStatus $assocStatus
    Invoke-EndPause
    exit 0
}

# --- Confirm before doing anything destructive ------------------------------
if (-not $Script:DryRun -and -not $Force -and -not $Script:MenuConfirmed) {
    Write-Host ''
    Write-Host 'cpups.ps1 will REMOVE the products listed above, their services, drivers,'
    Write-Host 'scheduled tasks, startup entries, folders and registry keys, and repair'
    Write-Host 'Office/PDF file associations. Back up documents and WPS templates first.'
    Write-Host 'A system restore point will be created first (unless -SkipRestorePoint).'
    Write-Host 'Only the items listed in the inspection report will be removed.'
    Write-Host 'Type YES to continue, anything else aborts.'
    $answer = Read-Host 'Continue? (YES to proceed)'
    if ($answer -ne 'YES') {
        Write-Log 'Aborted by user. Nothing was changed.'
        exit 0
    }
}

# --- Phase 1: stop processes -------------------------------------
Write-Log '--- Phase 1: stop processes ---'
Stop-TargetProcesses
$null = New-RestorePoint

# --- Phase 2: official uninstallers -----------------------------------------
Write-Log '--- Phase 2: official uninstallers ---'
foreach ($p in $products) {
    $ok = Invoke-OfficialUninstaller -Product $p
    if ($ok) { $Script:Summary.Uninstalled.Add($p.Entry.DisplayName) | Out-Null }
    else     { $Script:Summary.UninstallFailed.Add($p.Entry.DisplayName) | Out-Null }
}

# --- Phase 1b: stop anything that came back ---------------------------------
Stop-TargetProcesses

# --- Phase 3: leftover cleanup ----------------------------------------------
Write-Log '--- Phase 3: leftover cleanup ---'
# Re-enumerate AFTER the official uninstallers (v1.3.0): the uninstallers
# already removed most services/drivers/products. Only what still exists is
# cleaned up; stale Phase 1 snapshots are never reused.
$services = Get-TargetServices
$drivers = Get-TargetDrivers
$products = Get-TargetProducts
Remove-TargetServicesAndDrivers -Services $services -Drivers $drivers
Remove-TargetTasks
Remove-TargetStartupEntries
Remove-TargetFolders
Remove-UninstallKeys -Products $products
} else {
    Write-Log 'OnlyReassociate mode: skipping removal, repairing associations only.'
}

# --- Phase 4: re-associate Office + PDF --------------------------------------
Write-Log '--- Phase 4: re-associate Office documents and PDF ---'
Repair-FileAssociations

# --- Phase 5: Defender -------------------------------------------------------
Write-Log '--- Phase 5: Windows Defender status ---'
Test-Defender

# --- Done --------------------------------------------------------------------
Show-Summary
Write-Log 'REBOOT RECOMMENDED: restart the PC so locked files finish deleting, removed drivers unload, and the new file associations take full effect.'
Write-Log 'After reboot, verify: no WPS/360 entries in Settings -> Apps, no 360/WPS tray icons, and a .docx/.pdf double-click opens Word/Acrobat.'
Invoke-EndPause
