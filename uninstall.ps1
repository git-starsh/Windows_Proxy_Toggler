param(
    [string]$InstallDir = 'C:\Program Files\Windows_Proxy_Toggler'
)

$ErrorActionPreference = 'SilentlyContinue'

$configDir = Join-Path $env:APPDATA 'Windows_Proxy_Toggler'
$startupShortcut = Join-Path ([Environment]::GetFolderPath('Startup')) 'Windows_Proxy_Toggler.lnk'
$menuShortcut = Join-Path ([Environment]::GetFolderPath('Programs')) 'Aproxy.lnk'

# Removing files under Program Files needs administrator rights. Re-launch
# elevated when necessary. A custom install directory outside Program Files
# (or a test directory) is handled without elevation.
$isAdmin = ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
if (-not $isAdmin -and $InstallDir -like 'C:\Program Files*') {
    try {
        $arguments = '-NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File "' + $PSCommandPath + '" -InstallDir "' + $InstallDir + '"'
        Start-Process -FilePath 'powershell.exe' -Verb RunAs -ArgumentList $arguments
    } catch {
    }
    exit
}

# 1. Stop the resident tray app.
Get-CimInstance Win32_Process -Filter "Name='powershell.exe'" |
    Where-Object { $_.CommandLine -like '*tray_proxy_toggler.ps1*' } |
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
