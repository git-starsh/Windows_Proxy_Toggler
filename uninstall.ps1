param(
    [string]$InstallDir
)

$ErrorActionPreference = 'SilentlyContinue'

$configDir = Join-Path $env:APPDATA 'Windows_Proxy_Toggler'
$startupShortcut = Join-Path ([Environment]::GetFolderPath('Startup')) 'Windows_Proxy_Toggler.lnk'
$menuShortcut = Join-Path ([Environment]::GetFolderPath('Programs')) 'Aproxy.lnk'

# Use the directory that contains this script when it carries the install
# marker, so the app can be installed to any drive (for example
# D:\Program Files). Without the marker (for example when run from the source
# repository) fall back to the default install location.
$scriptDir = Split-Path -Parent $PSCommandPath
if ([string]::IsNullOrWhiteSpace($InstallDir)) {
    if (Test-Path -LiteralPath (Join-Path $scriptDir '.installed')) {
        $InstallDir = $scriptDir
    } else {
        $InstallDir = 'C:\Program Files\Windows_Proxy_Toggler'
    }
}

# Removing files under a Program Files directory needs administrator rights.
# Re-launch elevated when necessary. A custom install directory (or a test
# directory) is handled without elevation.
$isAdmin = ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
if (-not $isAdmin -and $InstallDir -match '(?i)^[A-Za-z]:\\Program Files') {
    try {
        $arguments = '-NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File "' + $PSCommandPath + '" -InstallDir "' + $InstallDir + '"'
        Start-Process -FilePath 'powershell.exe' -Verb RunAs -ArgumentList $arguments
    } catch {
    }
    exit
}

# 1. Stop the resident tray app. Match only the hidden PowerShell host that
# runs the tray script, and never the current process.
Get-CimInstance Win32_Process -Filter "Name='powershell.exe'" |
    Where-Object {
        $_.ProcessId -ne $PID -and
        $_.CommandLine -like '*-File*tray_proxy_toggler.ps1*' -and
        $_.CommandLine -notlike '*-Command*'
    } |
    ForEach-Object { Stop-Process -Id $_.ProcessId -Force }

# 2. Remove the Start Menu and startup shortcuts.
Remove-Item -LiteralPath $startupShortcut -Force
Remove-Item -LiteralPath $menuShortcut -Force

# 3. Remove the user configuration and log directory.
Remove-Item -LiteralPath $configDir -Recurse -Force

# 4. Remove the install directory. This script may be running from that
# directory, so let a short-lived detached process delete it after we exit.
if (Test-Path -LiteralPath $InstallDir) {
    $command = 'ping 127.0.0.1 -n 3 >nul & rd /s /q "' + $InstallDir + '"'
    Start-Process -FilePath $env:ComSpec -ArgumentList '/c', $command -WindowStyle Hidden
}
