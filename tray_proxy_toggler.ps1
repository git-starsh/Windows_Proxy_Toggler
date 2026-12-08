param(
    [switch]$Startup
)

$ErrorActionPreference = 'Stop'

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing

$scriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$regKey = 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Internet Settings'
$regValue = 'ProxyEnable'
$configDir = Join-Path $env:APPDATA 'Windows_Proxy_Toggler'
$configPath = Join-Path $configDir 'config.ini'
$templateConfig = Join-Path $scriptDir 'config.ini'
$trayLog = Join-Path $configDir 'tray.log'
$iconOnPath = Join-Path $scriptDir 'icons\on.ico'
$iconOffPath = Join-Path $scriptDir 'icons\off.ico'
$toggleScript = Join-Path $scriptDir 'toggle_proxy_on_off.vbs'
$trayLauncher = Join-Path $scriptDir 'start_tray.vbs'

# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------

function Write-Log([string]$message) {
    try {
        if (-not (Test-Path $configDir)) {
            New-Item -ItemType Directory -Path $configDir -Force | Out-Null
        }
        $line = '{0}  {1}' -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $message
        Add-Content -Path $trayLog -Value $line -Encoding UTF8
    } catch {
        # Logging must never break the tray app.
    }
}

function Initialize-Config {
    try {
        if (-not (Test-Path $configDir)) {
            New-Item -ItemType Directory -Path $configDir -Force | Out-Null
        }
        if (-not (Test-Path $configPath)) {
            if (Test-Path $templateConfig) {
                Copy-Item -Path $templateConfig -Destination $configPath -Force
            } else {
                @(
                    '[Settings]',
                    'AutoEnableOnStartup=0',
                    'CheckIntervalSeconds=2'
                ) | Set-Content -Path $configPath -Encoding ASCII
            }
        }
    } catch {
        Write-Log "Initialize-Config failed: $_"
    }
}

function Read-Config {
    $cfg = [ordered]@{
        AutoEnableOnStartup = $false
        HideTrayIcon = $false
        CheckIntervalSeconds = 2
        ProxyServer = ''
        ProxyOverride = ''
        BypassLocal = ''
    }

    try {
        if (Test-Path $configPath) {
            foreach ($raw in Get-Content -Path $configPath -Encoding UTF8 -ErrorAction Stop) {
                $line = $raw.Trim()
                if ($line -eq '' -or $line.StartsWith(';') -or $line.StartsWith('#') -or $line.StartsWith('[')) {
                    continue
                }
                $idx = $line.IndexOf('=')
                if ($idx -le 0) { continue }
                $key = $line.Substring(0, $idx).Trim().ToLowerInvariant()
                $value = $line.Substring($idx + 1).Trim()

                if ($key -eq 'autoenableonstartup') {
                    $cfg.AutoEnableOnStartup = ($value -match '^(1|true|yes|on)$')
                } elseif ($key -eq 'hidetrayicon') {
                    $cfg.HideTrayIcon = ($value -match '^(1|true|yes|on)$')
                } elseif ($key -eq 'proxyserver') {
                    $cfg.ProxyServer = $value
                } elseif ($key -eq 'proxyoverride' -or $key -eq 'proxybypass') {
                    $cfg.ProxyOverride = $value
                } elseif ($key -eq 'bypasslocal') {
                    $cfg.BypassLocal = $value
                } elseif ($key -eq 'checkintervalseconds' -or $key -eq 'watcherintervalseconds') {
                    $n = 0
                    if ([int]::TryParse($value, [ref]$n)) {
                        $cfg.CheckIntervalSeconds = $n
                    }
                }
            }
        }
    } catch {
        Write-Log "Read-Config failed: $_"
    }

    if ($cfg.CheckIntervalSeconds -lt 1) { $cfg.CheckIntervalSeconds = 1 }
    if ($cfg.CheckIntervalSeconds -gt 60) { $cfg.CheckIntervalSeconds = 60 }
    return $cfg
}

function Set-ConfigValue([string]$key, [string]$value) {
    try {
        $lines = @()
        if (Test-Path $configPath) {
            $lines = @(Get-Content -Path $configPath -Encoding UTF8 -ErrorAction Stop)
        }

        $pattern = '^\s*' + [regex]::Escape($key) + '\s*='
        $found = $false
        for ($i = 0; $i -lt $lines.Count; $i++) {
            if ($lines[$i] -match $pattern) {
                $lines[$i] = "$key=$value"
                $found = $true
            }
        }
        if (-not $found) { $lines += "$key=$value" }

        Set-Content -Path $configPath -Value $lines -Encoding UTF8 -ErrorAction Stop
        return $true
    } catch {
        Write-Log "Set-ConfigValue failed: $_"
        return $false
    }
}

function Get-ProxyState {
    try {
        $item = Get-ItemProperty -Path $regKey -Name $regValue -ErrorAction Stop
        return ([int]$item.ProxyEnable -ne 0)
    } catch {
        return $false
    }
}

function Set-ProxyState([bool]$enabled) {
    if ($enabled) { $value = 1 } else { $value = 0 }
    # Only create the key when it is missing. Calling New-Item with -Force on an
    # existing key DELETES all of its values, which would wipe the user's proxy
    # server address and bypass list.
    if (-not (Test-Path $regKey)) {
        New-Item -Path $regKey -Force | Out-Null
    }
    Set-ItemProperty -Path $regKey -Name $regValue -Value $value -Type DWord -ErrorAction Stop
    Refresh-WinInet
}

function Refresh-WinInet {
    try {
        if (-not ('WindowsProxyToggler.WinInet' -as [type])) {
            Add-Type -TypeDefinition @'
using System;
using System.Runtime.InteropServices;

namespace WindowsProxyToggler {
    public static class WinInet {
        [DllImport("wininet.dll", SetLastError = true)]
        public static extern bool InternetSetOption(IntPtr hInternet, int dwOption, IntPtr lpBuffer, int dwBufferLength);
    }
}
'@
        }
        # INTERNET_OPTION_SETTINGS_CHANGED = 39, INTERNET_OPTION_REFRESH = 37
        [WindowsProxyToggler.WinInet]::InternetSetOption([IntPtr]::Zero, 39, [IntPtr]::Zero, 0) | Out-Null
        [WindowsProxyToggler.WinInet]::InternetSetOption([IntPtr]::Zero, 37, [IntPtr]::Zero, 0) | Out-Null
    } catch {
        Write-Log "Refresh-WinInet failed: $_"
    }
}

function Apply-ProxyConfig($cfg) {
    if ($null -eq $cfg) { return }

    try {
        $server = ''
        if ($null -ne $cfg.ProxyServer) { $server = ([string]$cfg.ProxyServer).Trim() }
        if ($server -ne '') {
            Set-ItemProperty -Path $regKey -Name 'ProxyServer' -Value $server -Type String -ErrorAction Stop
        }

        $override = ''
        if ($null -ne $cfg.ProxyOverride) { $override = ([string]$cfg.ProxyOverride).Trim() }
        if ($override -ne '') {
            Set-ItemProperty -Path $regKey -Name 'ProxyOverride' -Value $override -Type String -ErrorAction Stop
        }

        $bypassLocal = ''
        if ($null -ne $cfg.BypassLocal) { $bypassLocal = ([string]$cfg.BypassLocal).Trim() }
        if ($bypassLocal -ne '') {
            $zoneMap = $regKey + '\ZoneMap'
            if (-not (Test-Path $zoneMap)) {
                New-Item -Path $zoneMap -Force | Out-Null
            }
            if ($bypassLocal -eq '1' -or $bypassLocal -match '^(true|yes|on)$') {
                $bypassValue = 1
            } else {
                $bypassValue = 0
            }
            Set-ItemProperty -Path $zoneMap -Name 'ProxyBypass' -Value $bypassValue -Type DWord -ErrorAction Stop
        }

        Refresh-WinInet
    } catch {
        Write-Log "Apply-ProxyConfig failed: $_"
        throw
    }
}

function Update-ShortcutIcon([bool]$enabled) {
    try {
        if ($enabled) { $icon = $iconOnPath } else { $icon = $iconOffPath }
        $ws = New-Object -ComObject WScript.Shell
        $programs = [Environment]::GetFolderPath('Programs')
        $shortcut = $ws.CreateShortcut((Join-Path $programs 'Aproxy.lnk'))
        $shortcut.TargetPath = $toggleScript
        $shortcut.WorkingDirectory = $scriptDir
        $shortcut.IconLocation = "$icon,0"
        $shortcut.Save()
    } catch {
        Write-Log "Update-ShortcutIcon failed: $_"
    }
}

function Ensure-StartupShortcut {
    try {
        $ws = New-Object -ComObject WScript.Shell
        $startupDir = [Environment]::GetFolderPath('Startup')
        $shortcut = $ws.CreateShortcut((Join-Path $startupDir 'Windows_Proxy_Toggler.lnk'))
        $shortcut.TargetPath = 'wscript.exe'
        $shortcut.Arguments = '"' + $trayLauncher + '" --startup'
        $shortcut.WorkingDirectory = $scriptDir
        $shortcut.WindowStyle = 7
        $shortcut.Description = 'Windows Proxy Toggler tray icon'
        $shortcut.Save()
    } catch {
        Write-Log "Ensure-StartupShortcut failed: $_"
    }
}

function Set-TrayIcon([bool]$enabled) {
    try {
        if ($enabled) { $iconPath = $iconOnPath } else { $iconPath = $iconOffPath }
        $newIcon = New-Object -TypeName System.Drawing.Icon -ArgumentList $iconPath
        $oldIcon = $script:notifyIcon.Icon
        $script:notifyIcon.Icon = $newIcon
        if ($null -ne $oldIcon) { $oldIcon.Dispose() }

        if ($enabled) {
            $script:notifyIcon.Text = '代理：已开启'
        } else {
            $script:notifyIcon.Text = '代理：已关闭'
        }

        if ($null -ne $script:toggleItem) {
            if ($enabled) {
                $script:toggleItem.Text = '关闭代理'
            } else {
                $script:toggleItem.Text = '打开代理'
            }
        }

        Update-ShortcutIcon $enabled
        $script:lastState = $enabled
    } catch {
        Write-Log "Set-TrayIcon failed: $_"
    }
}

function Invoke-TrayToggle {
    try {
        $newState = -not (Get-ProxyState)
        Write-Log ("Tray toggle requested: newState=$newState")
        if ($newState) {
            Apply-ProxyConfig (Read-Config)
        }
        Set-ProxyState $newState
        Set-TrayIcon $newState
        if ($newState) {
            $message = '代理已开启'
        } else {
            $message = '代理已关闭'
        }
        $script:notifyIcon.ShowBalloonTip(1200, '代理设置', $message, [System.Windows.Forms.ToolTipIcon]::Info)
    } catch {
        Write-Log "Tray toggle failed: $_"
        $script:notifyIcon.ShowBalloonTip(2000, '代理设置', '切换代理失败，请检查权限。', [System.Windows.Forms.ToolTipIcon]::Error)
    }
}

function Refresh-TrayState {
    try {
        $enabled = Get-ProxyState
        if ($script:lastState -ne $enabled) {
            Set-TrayIcon $enabled
        }

        $cfg = Read-Config
        $milliseconds = [int]($cfg.CheckIntervalSeconds * 1000)
        if ($null -ne $script:timer -and $script:timer.Interval -ne $milliseconds) {
            $script:timer.Interval = $milliseconds
        }

        # Show or hide the notification area icon according to HideTrayIcon.
        $wantVisible = -not $cfg.HideTrayIcon
        if ($null -ne $script:notifyIcon -and $script:notifyIcon.Visible -ne $wantVisible) {
            $script:notifyIcon.Visible = $wantVisible
        }
    } catch {
        Write-Log "Refresh-TrayState failed: $_"
    }
}

# ---------------------------------------------------------------------------
# Single instance
# ---------------------------------------------------------------------------

$mutex = New-Object System.Threading.Mutex($false, 'Local\Windows_Proxy_Toggler_Tray')
$hasMutex = $false
try {
    $hasMutex = $mutex.WaitOne(0, $false)
} catch [System.Threading.AbandonedMutexException] {
    $hasMutex = $true
}
if (-not $hasMutex) {
    exit
}

try {
    Initialize-Config
    Ensure-StartupShortcut

    $cfg = Read-Config
    if ($Startup -and $cfg.AutoEnableOnStartup) {
        try {
            Apply-ProxyConfig $cfg
            Set-ProxyState $true
            Write-Log 'Proxy enabled automatically at logon.'
        } catch {
            Write-Log "Auto-enable failed: $_"
        }
    }

    $script:lastState = $null
    $script:timer = $null
    $script:toggleItem = $null

    $script:notifyIcon = New-Object System.Windows.Forms.NotifyIcon
    $script:notifyIcon.Text = '代理'
    $script:notifyIcon.Visible = $false

    $script:toggleItem = New-Object System.Windows.Forms.ToolStripMenuItem
    $script:toggleItem.add_Click({
        Invoke-TrayToggle
    })

    $script:autoItem = New-Object System.Windows.Forms.ToolStripMenuItem
    $script:autoItem.Text = '开机时自动打开代理'
    $script:autoItem.CheckOnClick = $false
    $script:autoItem.add_Click({
        try {
            $current = Read-Config
            $newValue = -not $current.AutoEnableOnStartup
            if ($newValue) { $textValue = '1' } else { $textValue = '0' }
            if (Set-ConfigValue 'AutoEnableOnStartup' $textValue) {
                $script:autoItem.Checked = $newValue
            } else {
                $script:notifyIcon.ShowBalloonTip(2500, '代理设置', '无法保存配置，请检查 config.ini 是否可写。', [System.Windows.Forms.ToolTipIcon]::Warning)
            }
        } catch {
            Write-Log "Auto-start menu failed: $_"
        }
    })

    $applyItem = New-Object System.Windows.Forms.ToolStripMenuItem
    $applyItem.Text = '应用配置并开启代理'
    $applyItem.add_Click({
        try {
            Apply-ProxyConfig (Read-Config)
            Set-ProxyState $true
            Set-TrayIcon $true
            Write-Log 'Applied config and enabled proxy from tray menu.'
            $script:notifyIcon.ShowBalloonTip(1500, '代理设置', '配置已写入并已开启代理。', [System.Windows.Forms.ToolTipIcon]::Info)
        } catch {
            Write-Log "Apply config menu failed: $_"
            $script:notifyIcon.ShowBalloonTip(2500, '代理设置', '写入配置失败，请检查 config.ini。', [System.Windows.Forms.ToolTipIcon]::Warning)
        }
    })

    $configItem = New-Object System.Windows.Forms.ToolStripMenuItem
    $configItem.Text = '打开配置文件'
    $configItem.add_Click({
        try {
            Start-Process -FilePath 'notepad.exe' -ArgumentList $configPath
        } catch {
            Write-Log "Open config failed: $_"
        }
    })

    $refreshItem = New-Object System.Windows.Forms.ToolStripMenuItem
    $refreshItem.Text = '立即刷新状态'
    $refreshItem.add_Click({
        Refresh-TrayState
    })

    $repairItem = New-Object System.Windows.Forms.ToolStripMenuItem
    $repairItem.Text = '重建开始菜单图标和启动项'
    $repairItem.add_Click({
        try {
            Update-ShortcutIcon (Get-ProxyState)
            Ensure-StartupShortcut
            $shortcutPath = Join-Path ([Environment]::GetFolderPath('Programs')) 'Aproxy.lnk'
            if (Test-Path -LiteralPath $shortcutPath) {
                Write-Log 'Shortcuts rebuilt from tray menu.'
                $script:notifyIcon.ShowBalloonTip(1500, '快捷方式', '已重建开始菜单图标和开机启动项。', [System.Windows.Forms.ToolTipIcon]::Info)
            } else {
                Write-Log 'Shortcut rebuild reported missing shortcut.'
                $script:notifyIcon.ShowBalloonTip(2500, '快捷方式', '重建失败，请检查程序目录是否可读。', [System.Windows.Forms.ToolTipIcon]::Warning)
            }
        } catch {
            Write-Log "Repair shortcuts menu failed: $_"
            $script:notifyIcon.ShowBalloonTip(2500, '快捷方式', '重建失败，请查看 tray.log。', [System.Windows.Forms.ToolTipIcon]::Warning)
        }
    })

    $uninstallItem = New-Object System.Windows.Forms.ToolStripMenuItem
    $uninstallItem.Text = '卸载本工具'
    $uninstallItem.add_Click({
        try {
            $answer = [System.Windows.Forms.MessageBox]::Show(
                "确定要卸载 Windows_Proxy_Toggler 吗？`r`n`r`n将删除快捷方式、开机启动项、配置文件和程序目录。`r`nWindows 的系统代理设置不会被修改。",
                '卸载 Windows_Proxy_Toggler',
                [System.Windows.Forms.MessageBoxButtons]::YesNo,
                [System.Windows.Forms.MessageBoxIcon]::Question)
            if ($answer -eq [System.Windows.Forms.DialogResult]::Yes) {
                $uninstallScript = Join-Path $scriptDir 'uninstall.vbs'
                Start-Process -FilePath 'wscript.exe' -ArgumentList ('"' + $uninstallScript + '" quiet')
            }
        } catch {
            Write-Log "Uninstall menu failed: $_"
        }
    })

    $exitItem = New-Object System.Windows.Forms.ToolStripMenuItem
    $exitItem.Text = '退出'
    $exitItem.add_Click({
        try {
            if ($null -ne $script:timer) { $script:timer.Stop() }
            $script:notifyIcon.Visible = $false
            $script:notifyIcon.Dispose()
        } catch {
            Write-Log "Exit cleanup failed: $_"
        }
        [System.Windows.Forms.Application]::Exit()
    })

    $menu = New-Object System.Windows.Forms.ContextMenuStrip
    [void]$menu.Items.Add($script:toggleItem)
    [void]$menu.Items.Add((New-Object System.Windows.Forms.ToolStripSeparator))
    [void]$menu.Items.Add($script:autoItem)
    [void]$menu.Items.Add($applyItem)
    [void]$menu.Items.Add($refreshItem)
    [void]$menu.Items.Add($configItem)
    [void]$menu.Items.Add($repairItem)
    [void]$menu.Items.Add((New-Object System.Windows.Forms.ToolStripSeparator))
    [void]$menu.Items.Add($uninstallItem)
    [void]$menu.Items.Add($exitItem)
    $menu.add_Opening({
        try {
            $current = Read-Config
            $script:autoItem.Checked = $current.AutoEnableOnStartup
            Refresh-TrayState
        } catch {
            Write-Log "Menu opening failed: $_"
        }
    })
    $script:notifyIcon.ContextMenuStrip = $menu

    # Left click on the tray icon toggles the proxy. NotifyIcon reports
    # MouseClick with Clicks = 0 (the count comes from the shell message, not
    # from a real mouse event), so only the button is checked. A short debounce
    # makes a fast double click toggle once instead of twice.
    $script:lastToggleAt = [DateTime]::MinValue
    $script:notifyIcon.add_MouseClick({
        param($sender, $e)
        if ($e.Button -ne [System.Windows.Forms.MouseButtons]::Left) {
            return
        }
        $now = [DateTime]::UtcNow
        if (($now - $script:lastToggleAt).TotalMilliseconds -lt 500) {
            return
        }
        $script:lastToggleAt = $now
        Invoke-TrayToggle
    })

    $script:timer = New-Object System.Windows.Forms.Timer
    $script:timer.Interval = [int]($cfg.CheckIntervalSeconds * 1000)
    $script:timer.add_Tick({
        Refresh-TrayState
    })
    $script:timer.Start()

    Refresh-TrayState
    $script:autoItem.Checked = (Read-Config).AutoEnableOnStartup

    [System.Windows.Forms.Application]::Run()
} catch {
    Write-Log "Fatal tray error: $_"
} finally {
    try {
        if ($null -ne $script:notifyIcon) {
            $script:notifyIcon.Visible = $false
            $script:notifyIcon.Dispose()
        }
    } catch { }
    try { $mutex.ReleaseMutex() } catch { }
}
