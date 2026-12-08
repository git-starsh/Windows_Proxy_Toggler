param(
    [string]$InstallDir,
    [switch]$Inner,
    [switch]$NoPrompt
)

$ErrorActionPreference = 'Stop'
$script:NoPrompt = [bool]$NoPrompt

$configDir = Join-Path $env:APPDATA 'Windows_Proxy_Toggler'
$startupShortcut = Join-Path ([Environment]::GetFolderPath('Startup')) 'Windows_Proxy_Toggler.lnk'
$menuShortcut = Join-Path ([Environment]::GetFolderPath('Programs')) 'Aproxy.lnk'
$uninstallLog = Join-Path $env:TEMP 'Windows_Proxy_Toggler_uninstall.log'

function Write-UninstallLog([string]$message) {
    try {
        Add-Content -LiteralPath $uninstallLog -Value ('{0}  {1}' -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $message) -Encoding UTF8
    } catch {
    }
}

function Show-UninstallMessage([string]$message, [string]$kind) {
    if ($script:NoPrompt) { return }
    try {
        Add-Type -AssemblyName System.Windows.Forms
        if ($kind -eq 'Warning') {
            $icon = [System.Windows.Forms.MessageBoxIcon]::Warning
        } else {
            $icon = [System.Windows.Forms.MessageBoxIcon]::Information
        }
        [void][System.Windows.Forms.MessageBox]::Show($message, 'Windows_Proxy_Toggler', [System.Windows.Forms.MessageBoxButtons]::OK, $icon)
    } catch {
    }
}

$scriptDir = Split-Path -Parent $PSCommandPath
if ([string]::IsNullOrWhiteSpace($InstallDir)) {
    if (Test-Path -LiteralPath (Join-Path $scriptDir '.installed')) {
        $InstallDir = $scriptDir
    } else {
        $InstallDir = 'C:\Program Files\Windows_Proxy_Toggler'
    }
}
$InstallDir = [System.IO.Path]::GetFullPath($InstallDir).TrimEnd('\')

if (-not $Inner) {
    # Copy this script to %TEMP% and run the copy elevated. Running from
    # outside the install directory lets the copy delete that directory
    # without hitting "file in use" errors.
    $tempScript = Join-Path $env:TEMP ('wpt_uninstall_' + [guid]::NewGuid().ToString('N') + '.ps1')
    try {
        Copy-Item -LiteralPath $PSCommandPath -Destination $tempScript -Force
        Write-UninstallLog ("staged: " + $tempScript)
        Write-UninstallLog ("install dir: " + $InstallDir)

        $argumentLine = '-NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File "' + $tempScript + '" -Inner -InstallDir "' + $InstallDir + '"'
        if ($NoPrompt) { $argumentLine += ' -NoPrompt' }
        $isAdmin = ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)

        # Only request elevation when the install directory cannot be written
        # by the current user (for example under C:\Program Files or a
        # protected D:\Program Files).
        $needElevation = $false
        if (-not $isAdmin -and (Test-Path -LiteralPath $InstallDir)) {
            try {
                $probe = Join-Path $InstallDir ('.wpt_write_probe_' + [guid]::NewGuid().ToString('N'))
                Set-Content -LiteralPath $probe -Value 'x' -ErrorAction Stop
                Remove-Item -LiteralPath $probe -Force -ErrorAction Stop
            } catch {
                $needElevation = $true
            }
        }

        if ($needElevation) {
            Start-Process -FilePath 'powershell.exe' -Verb RunAs -ArgumentList $argumentLine -Wait -WindowStyle Hidden
        } else {
            Start-Process -FilePath 'powershell.exe' -ArgumentList $argumentLine -Wait -WindowStyle Hidden
        }
    } catch {
        Write-UninstallLog ("failed to start elevated uninstall: " + $_.Exception.Message)
        Show-UninstallMessage ("无法启动卸载程序。`r`n`r`n可能取消了 UAC 授权。`r`n`r`n" + $_.Exception.Message) 'Warning'
    }
    exit
}

# ---------------------------------------------------------------------------
# Running from the %TEMP% copy: perform the actual removal.
# ---------------------------------------------------------------------------

Write-UninstallLog '--- uninstall started ---'
$errors = New-Object System.Collections.ArrayList

try {
    $trayNeedle = (Join-Path $InstallDir 'tray_proxy_toggler.ps1')
    Get-CimInstance Win32_Process -Filter "Name='powershell.exe'" |
        Where-Object {
            $_.ProcessId -ne $PID -and
            $_.CommandLine -and
            $_.CommandLine.IndexOf($trayNeedle, [System.StringComparison]::OrdinalIgnoreCase) -ge 0 -and
            $_.CommandLine.IndexOf('-Command', [System.StringComparison]::OrdinalIgnoreCase) -lt 0
        } |
        ForEach-Object {
            Write-UninstallLog ("stopping tray PID " + $_.ProcessId)
            Stop-Process -Id $_.ProcessId -Force
        }
    Start-Sleep -Milliseconds 800
    Write-UninstallLog 'tray stopped'
} catch {
    [void]$errors.Add('停止托盘程序失败: ' + $_.Exception.Message)
    Write-UninstallLog ('stop tray failed: ' + $_.Exception.Message)
}

try {
    if (Test-Path -LiteralPath $startupShortcut) {
        Remove-Item -LiteralPath $startupShortcut -Force
        Write-UninstallLog 'removed startup shortcut'
    }
    if (Test-Path -LiteralPath $menuShortcut) {
        Remove-Item -LiteralPath $menuShortcut -Force
        Write-UninstallLog 'removed start menu shortcut'
    }
} catch {
    [void]$errors.Add('删除快捷方式失败: ' + $_.Exception.Message)
    Write-UninstallLog ('remove shortcuts failed: ' + $_.Exception.Message)
}

try {
    if (Test-Path -LiteralPath $configDir) {
        Remove-Item -LiteralPath $configDir -Recurse -Force
        Write-UninstallLog 'removed config directory'
    }
} catch {
    [void]$errors.Add('删除配置目录失败: ' + $_.Exception.Message)
    Write-UninstallLog ('remove config failed: ' + $_.Exception.Message)
}

try {
    if (Test-Path -LiteralPath $InstallDir) {
        $removed = $false
        for ($i = 0; $i -lt 3; $i++) {
            try {
                Remove-Item -LiteralPath $InstallDir -Recurse -Force -ErrorAction Stop
                $removed = $true
                break
            } catch {
                Start-Sleep -Milliseconds 600
            }
        }
        if (-not $removed) {
            throw "目录仍被占用，无法删除：$InstallDir"
        }
        Write-UninstallLog 'removed install directory'
    }
} catch {
    [void]$errors.Add('删除程序目录失败: ' + $_.Exception.Message)
    Write-UninstallLog ('remove install dir failed: ' + $_.Exception.Message)
}

if ($errors.Count -eq 0) {
    Write-UninstallLog '--- uninstall completed ---'
    Show-UninstallMessage "Windows_Proxy_Toggler 已卸载完成。`r`n`r`nWindows 的系统代理设置未被修改。" 'Information'
} else {
    $detail = ($errors -join "`r`n")
    Write-UninstallLog ('--- uninstall finished with errors ---' + "`r`n" + $detail)
    Show-UninstallMessage ("卸载未完全成功：`r`n`r`n" + $detail + "`r`n`r`n日志：" + $uninstallLog) 'Warning'
}

try {
    Remove-Item -LiteralPath $PSCommandPath -Force -ErrorAction SilentlyContinue
} catch {
}
