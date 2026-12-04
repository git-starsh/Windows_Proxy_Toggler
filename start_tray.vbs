' Hidden launcher for the Windows Proxy Toggler tray app.
' Starts PowerShell without showing a console window.
Option Explicit

Dim shell, fso, scriptDir, ps1Path, powershellExe, extraArgs, i
Set shell = CreateObject("WScript.Shell")
Set fso = CreateObject("Scripting.FileSystemObject")

scriptDir = fso.GetParentFolderName(WScript.ScriptFullName)
ps1Path = scriptDir & "\tray_proxy_toggler.ps1"

powershellExe = shell.ExpandEnvironmentStrings("%SystemRoot%") & _
    "\System32\WindowsPowerShell\v1.0\powershell.exe"
If Not fso.FileExists(powershellExe) Then powershellExe = "powershell.exe"

extraArgs = ""
For i = 0 To WScript.Arguments.Count - 1
    extraArgs = extraArgs & " " & WScript.Arguments(i)
Next

shell.Run """" & powershellExe & """ -NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File """ & ps1Path & """" & extraArgs, 0, False
