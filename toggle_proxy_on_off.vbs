' This file is part of Windows_Proxy_Toggler: https://github.com/ElectricRCAircraftGuy/Windows_Proxy_Toggler
'
' Toggle your Proxy on and off via a clickable desktop shortcut/icon
' By Gabriel Staples, June 2017
' www.ElectricRCAircraftGuy.com
' See the README at the link above.
'
' Usage:
'   wscript toggle_proxy_on_off.vbs             -> toggle the proxy on/off
'   wscript toggle_proxy_on_off.vbs --sync      -> only refresh the icon
'   wscript toggle_proxy_on_off.vbs --startup   -> legacy logon entry
'
' Settings are read from %APPDATA%\Windows_Proxy_Toggler\config.ini.
' A hidden tray app (tray_proxy_toggler.ps1) is kept running to show the
' real proxy state at all times.

Option Explicit

' Variables & Constants:
Const MESSAGE_BOX_TIMEOUT = 1
Const PROXY_OFF = 0
Const PROXY_ON = 1
Const REG_PROXY_KEY = "HKCU\Software\Microsoft\Windows\CurrentVersion\Internet Settings\ProxyEnable"
Const SHORTCUT_NAME = "Aproxy.lnk"
Const STARTUP_SHORTCUT_NAME = "Windows_Proxy_Toggler.lnk"

Dim WSHShell, FSO
Dim scriptPath, installDir, configDir, configPath
Dim cfgAutoEnableOnStartup, cfgProxyServer, cfgProxyOverride, cfgBypassLocal

Set WSHShell = WScript.CreateObject("WScript.Shell")
Set FSO = CreateObject("Scripting.FileSystemObject")

scriptPath = WScript.ScriptFullName
installDir = FSO.GetParentFolderName(scriptPath)
configDir = WSHShell.ExpandEnvironmentStrings("%APPDATA%") & "\Windows_Proxy_Toggler"
configPath = configDir & "\config.ini"

EnsureInstallMarker
EnsureConfig
LoadConfig

Dim arg
arg = ""
If WScript.Arguments.Count > 0 Then
    arg = LCase(Trim(WScript.Arguments(0)))
End If

Select Case arg
    Case "--startup", "/startup"
        RunStartup
    Case "--sync", "/sync", "--watch", "/watch"
        RefreshEverything
    Case Else
        ToggleProxy
End Select

' ---------------------------------------------------------------------------
' Configuration
' ---------------------------------------------------------------------------

' Mark this directory as an installed copy so uninstall.ps1 can tell it apart
' from the source repository.
Sub EnsureInstallMarker
    Dim f

    On Error Resume Next
    If Not FSO.FileExists(installDir & "\.installed") Then
        Set f = FSO.CreateTextFile(installDir & "\.installed", True)
        f.WriteLine "Windows_Proxy_Toggler install marker"
        f.Close
    End If
    Err.Clear
    On Error GoTo 0
End Sub

' Create the per-user config from the shipped template on first run.
Sub EnsureConfig
    On Error Resume Next
    If Not FSO.FolderExists(configDir) Then FSO.CreateFolder configDir
    If Not FSO.FileExists(configPath) Then
        If FSO.FileExists(installDir & "\config.ini") Then
            FSO.CopyFile installDir & "\config.ini", configPath, True
        Else
            Dim f
            Set f = FSO.CreateTextFile(configPath, True)
            f.WriteLine "[Settings]"
            f.WriteLine "AutoEnableOnStartup=0"
            f.WriteLine "CheckIntervalSeconds=2"
            f.Close
        End If
    End If
    If Err.Number <> 0 Then
        ' If %APPDATA% is not writable, fall back to the install folder.
        configPath = installDir & "\config.ini"
    End If
    Err.Clear
    On Error GoTo 0
End Sub

' Read a text file as UTF-8. Falls back to the ANSI reader if ADODB is not
' available. Chinese comments are safe with UTF-8 because ASCII line breaks
' are never swallowed by multi-byte decoding.
Function ReadUtf8Text(path)
    Dim stream, text

    text = ""
    On Error Resume Next
    Set stream = CreateObject("ADODB.Stream")
    If Err.Number = 0 Then
        stream.Type = 2
        stream.Charset = "utf-8"
        stream.Open
        If Err.Number = 0 Then
            stream.LoadFromFile path
            If Err.Number = 0 Then text = stream.ReadText
        End If
        stream.Close
    End If
    Err.Clear
    On Error GoTo 0

    ReadUtf8Text = text
End Function

' Read config.ini. Missing/invalid values fall back to safe defaults.
Sub LoadConfig
    Dim f, text, lines, i, line, pos, key, val

    cfgAutoEnableOnStartup = False
    cfgProxyServer = ""
    cfgProxyOverride = ""
    cfgBypassLocal = ""

    If Not FSO.FileExists(configPath) Then Exit Sub

    text = ReadUtf8Text(configPath)
    If Len(text) = 0 Then
        On Error Resume Next
        Set f = FSO.OpenTextFile(configPath, 1, False)
        If Err.Number = 0 Then
            text = f.ReadAll
            f.Close
        End If
        Err.Clear
        On Error GoTo 0
    End If
    If Len(text) = 0 Then Exit Sub

    text = Replace(text, vbCrLf, vbLf)
    text = Replace(text, vbCr, vbLf)
    lines = Split(text, vbLf)

    For i = 0 To UBound(lines)
        line = Trim(lines(i))
        If line <> "" And Left(line, 1) <> "[" And Left(line, 1) <> ";" And Left(line, 1) <> "'" Then
            pos = InStr(line, "=")
            If pos > 0 Then
                key = LCase(Trim(Left(line, pos - 1)))
                val = Trim(Mid(line, pos + 1))
                If key = "autoenableonstartup" Then
                    cfgAutoEnableOnStartup = ParseBool(val)
                ElseIf key = "proxyserver" Then
                    cfgProxyServer = val
                ElseIf key = "proxyoverride" Or key = "proxybypass" Then
                    cfgProxyOverride = val
                ElseIf key = "bypasslocal" Then
                    cfgBypassLocal = val
                End If
            End If
        End If
    Next
End Sub

Function ParseBool(value)
    Dim v
    v = LCase(Trim(value))
    ParseBool = (v = "1" Or v = "true" Or v = "yes" Or v = "on")
End Function

' ---------------------------------------------------------------------------
' Proxy state helpers
' ---------------------------------------------------------------------------

' Return True when ProxyEnable is set to 1, False otherwise.
Function GetProxyState()
    Dim v, result

    result = False
    On Error Resume Next
    v = WSHShell.RegRead(REG_PROXY_KEY)
    If Err.Number = 0 Then
        If IsNumeric(v) Then
            result = (CLng(v) <> PROXY_OFF)
        End If
    End If
    Err.Clear
    On Error GoTo 0

    GetProxyState = result
End Function

Sub SetProxyState(stateOn)
    Dim v

    If stateOn Then
        v = PROXY_ON
    Else
        v = PROXY_OFF
    End If

    On Error Resume Next
    WSHShell.RegWrite REG_PROXY_KEY, v, "REG_DWORD"
    If Err.Number <> 0 Then
        MsgBox "Unable to change the proxy setting." & vbCrLf & Err.Description, 16, "Proxy Settings"
        Err.Clear
    End If
    On Error GoTo 0
End Sub

' Write the optional proxy server/address/bypass settings from config.ini.
' Empty values are ignored so the current Windows setting is kept.
Sub ApplyProxyConfig
    Dim zoneMapPath, bypassValue, bypassText

    On Error Resume Next
    If Len(Trim(cfgProxyServer)) > 0 Then
        WSHShell.RegWrite "HKCU\Software\Microsoft\Windows\CurrentVersion\Internet Settings\ProxyServer", Trim(cfgProxyServer), "REG_SZ"
    End If
    If Len(Trim(cfgProxyOverride)) > 0 Then
        WSHShell.RegWrite "HKCU\Software\Microsoft\Windows\CurrentVersion\Internet Settings\ProxyOverride", Trim(cfgProxyOverride), "REG_SZ"
    End If
    bypassText = LCase(Trim(cfgBypassLocal))
    If Len(bypassText) > 0 Then
        If bypassText = "1" Or bypassText = "true" Or bypassText = "yes" Or bypassText = "on" Then
            bypassValue = 1
        Else
            bypassValue = 0
        End If
        WSHShell.RegWrite "HKCU\Software\Microsoft\Windows\CurrentVersion\Internet Settings\ZoneMap\ProxyBypass", bypassValue, "REG_DWORD"
    End If
    If Err.Number <> 0 Then Err.Clear
    On Error GoTo 0
End Sub

' Ask WinINet to reload the proxy configuration so Windows Settings and
' running applications see the new values immediately.
Sub RefreshWinInet
    Dim psExe

    On Error Resume Next
    psExe = WSHShell.ExpandEnvironmentStrings("%SystemRoot%") & "\System32\WindowsPowerShell\v1.0\powershell.exe"
    If Not FSO.FileExists(psExe) Then psExe = "powershell.exe"
    WSHShell.Run """" & psExe & """ -NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File """ & installDir & "\refresh_proxy.ps1""", 0, False
    If Err.Number <> 0 Then Err.Clear
    On Error GoTo 0
End Sub

' ---------------------------------------------------------------------------
' Shortcut helpers
' ---------------------------------------------------------------------------

' Make the Start Menu shortcut icon match the real proxy state.
Sub UpdateShortcutIcon(stateOn)
    Dim shortcut, iconStr, startMenuPath

    If stateOn Then
        iconStr = "on.ico"
    Else
        iconStr = "off.ico"
    End If

    On Error Resume Next
    startMenuPath = WSHShell.SpecialFolders("StartMenu") & "\Programs"
    Set shortcut = WSHShell.CreateShortcut(startMenuPath & "\" & SHORTCUT_NAME)
    shortcut.TargetPath = scriptPath
    shortcut.WorkingDirectory = installDir
    shortcut.IconLocation = installDir & "\icons\" & iconStr & ",0"
    shortcut.Save
    If Err.Number <> 0 Then Err.Clear
    On Error GoTo 0
End Sub

' Create the logon entry that starts the tray app. Safe to call on every run.
Sub EnsureStartupShortcut()
    Dim shortcut, startupPath

    On Error Resume Next
    startupPath = WSHShell.SpecialFolders("Startup")
    If startupPath = "" Then
        startupPath = WSHShell.ExpandEnvironmentStrings("%APPDATA%") & _
            "\Microsoft\Windows\Start Menu\Programs\Startup"
    End If

    Set shortcut = WSHShell.CreateShortcut(startupPath & "\" & STARTUP_SHORTCUT_NAME)
    shortcut.TargetPath = "wscript.exe"
    shortcut.Arguments = """" & installDir & "\start_tray.vbs"" --startup"
    shortcut.WorkingDirectory = installDir
    shortcut.WindowStyle = 7
    shortcut.Description = "Windows Proxy Toggler tray icon"
    shortcut.Save
    If Err.Number <> 0 Then Err.Clear
    On Error GoTo 0
End Sub

' ---------------------------------------------------------------------------
' Tray app lifecycle
' ---------------------------------------------------------------------------

' True when the tray PowerShell app for this install is already running.
Function IsTrayRunning()
    Dim wmi, procs, p, cmd, found

    found = False
    On Error Resume Next
    Set wmi = GetObject("winmgmts:\\.\root\cimv2")
    If Err.Number = 0 Then
        Set procs = wmi.ExecQuery("SELECT CommandLine FROM Win32_Process WHERE Name='powershell.exe'")
        If Err.Number = 0 Then
            For Each p In procs
                cmd = ""
                cmd = p.CommandLine
                If InStr(1, cmd, "-File", vbTextCompare) > 0 And _
                   InStr(1, cmd, "tray_proxy_toggler.ps1", vbTextCompare) > 0 And _
                   InStr(1, cmd, "-Command", vbTextCompare) = 0 Then
                    If InStr(1, cmd, installDir, vbTextCompare) > 0 Then
                        found = True
                    End If
                End If
            Next
        End If
    End If
    Err.Clear
    On Error GoTo 0

    IsTrayRunning = found
End Function

Sub EnsureTrayRunning()
    If IsTrayRunning() Then Exit Sub

    On Error Resume Next
    WSHShell.Run "wscript.exe """ & installDir & "\start_tray.vbs""", 0, False
    If Err.Number <> 0 Then Err.Clear
    On Error GoTo 0
End Sub

' ---------------------------------------------------------------------------
' Actions
' ---------------------------------------------------------------------------

' Refresh icon + make sure startup entry and tray app exist.
Sub RefreshEverything
    LoadConfig
    UpdateShortcutIcon GetProxyState()
    EnsureStartupShortcut
    EnsureTrayRunning
End Sub

' Legacy logon entry. New installs start the tray app directly via
' start_tray.vbs, but this keeps old shortcuts working after an upgrade.
Sub RunStartup
    LoadConfig

    ' Auto-enable the proxy if configured. Never force it off, so a manual
    ' setting made by the user is respected when the option is disabled.
    If cfgAutoEnableOnStartup Then
        ApplyProxyConfig
        SetProxyState True
        RefreshWinInet
    End If

    UpdateShortcutIcon GetProxyState()
    EnsureStartupShortcut
    EnsureTrayRunning
End Sub

' Normal click on the Aproxy shortcut: flip the proxy and refresh the icon.
Sub ToggleProxy
    Dim requestedState, actualState

    requestedState = Not GetProxyState()
    If requestedState Then ApplyProxyConfig
    SetProxyState requestedState
    RefreshWinInet

    ' Read back the real value so the icon never lies, even if writing failed.
    actualState = GetProxyState()
    UpdateShortcutIcon actualState

    EnsureStartupShortcut
    EnsureTrayRunning

    If actualState Then
        WSHShell.Popup "Internet proxy is now ON", MESSAGE_BOX_TIMEOUT, "Proxy Settings"
    Else
        WSHShell.Popup "Internet proxy is now OFF", MESSAGE_BOX_TIMEOUT, "Proxy Settings"
    End If
End Sub
