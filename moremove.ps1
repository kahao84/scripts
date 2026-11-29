# moremove.ps1 - Uninstall OneDrive for all users, disable for future profiles
# Assumes PowerShell is opened as Administrator (like usual).
# If not, it re-launches itself elevated.
# NOTE: does NOT delete any user's OneDrive sync folder (C:\Users\<name>\OneDrive) - files stay.

if (-not ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)) {
    Start-Process powershell.exe -ArgumentList "-NoProfile -ExecutionPolicy Bypass -File `"$PSCommandPath`"" -Verb RunAs
    exit
}

Write-Host 'Stopping OneDrive...'
Get-Process OneDrive -ErrorAction SilentlyContinue | Stop-Process -Force -ErrorAction SilentlyContinue
Start-Sleep -Seconds 2

Write-Host 'Uninstalling OneDrive...'
$setup = "$env:SystemRoot\SysWOW64\OneDriveSetup.exe"
if (-not (Test-Path $setup)) { $setup = "$env:SystemRoot\System32\OneDriveSetup.exe" }
if (Test-Path $setup) { Start-Process $setup '/uninstall' -Wait -NoNewWindow }
Start-Sleep -Seconds 5

Write-Host 'Removing OneDrive app data for all users...'
Get-ChildItem 'C:\Users' -Directory -ErrorAction SilentlyContinue | ForEach-Object {
    $p = "$($_.FullName)\AppData\Local\Microsoft\OneDrive"
    if (Test-Path $p) { Remove-Item $p -Recurse -Force -ErrorAction SilentlyContinue }
}
Remove-Item "$env:ProgramData\Microsoft OneDrive" -Recurse -Force -ErrorAction SilentlyContinue
Remove-Item 'C:\OneDriveTemp' -Recurse -Force -ErrorAction SilentlyContinue

Write-Host 'Removing OneDrive from File Explorer...'
$clsid = '{018D5C66-4533-4307-9B53-224DE2ED1FE6}'
foreach ($key in "Registry::HKEY_CLASSES_ROOT\CLSID\$clsid", "Registry::HKEY_CLASSES_ROOT\Wow6432Node\CLSID\$clsid") {
    if (Test-Path $key) { Set-ItemProperty $key 'System.IsPinnedToNameSpaceTree' 0 -Type DWord -ErrorAction SilentlyContinue }
}

Write-Host 'Blocking OneDrive for all users (current and future)...'
New-Item 'HKLM:\SOFTWARE\Policies\Microsoft\Windows\OneDrive' -Force | Out-Null
Set-ItemProperty 'HKLM:\SOFTWARE\Policies\Microsoft\Windows\OneDrive' 'DisableFileSyncNGSC' 1 -Type DWord

Write-Host 'Removing OneDrive auto-start for all loaded users...'
Get-ChildItem 'Registry::HKEY_USERS' -ErrorAction SilentlyContinue | ForEach-Object {
    $run = "Registry::HKEY_USERS\$($_.PSChildName)\Software\Microsoft\Windows\CurrentVersion\Run"
    if (Test-Path $run) { Remove-ItemProperty $run 'OneDrive' -ErrorAction SilentlyContinue }
}

Write-Host 'Cleaning the Default profile (template for future users)...'
if (Test-Path 'C:\Users\Default\NTUSER.DAT') {
    & reg.exe load 'HKU\DefaultUser' 'C:\Users\Default\NTUSER.DAT' 2>$null | Out-Null
    try {
        $run = 'Registry::HKEY_USERS\DefaultUser\Software\Microsoft\Windows\CurrentVersion\Run'
        if (Test-Path $run) { Remove-ItemProperty $run 'OneDrive' -ErrorAction SilentlyContinue }
    }
    finally {
        [gc]::Collect()
        & reg.exe unload 'HKU\DefaultUser' 2>$null | Out-Null
    }
}

Write-Host 'Removing OneDrive scheduled tasks...'
Get-ScheduledTask '*OneDrive*' -ErrorAction SilentlyContinue | Unregister-ScheduledTask -Confirm:$false -ErrorAction SilentlyContinue

Write-Host 'Done. Please log off or reboot.' -ForegroundColor Green
