' Songguo Downloader v3 launcher - double-click this file.
' Starts PowerShell fully hidden, so no console window ever appears.
Dim fso, shell, dir, cmd
Set fso = CreateObject("Scripting.FileSystemObject")
Set shell = CreateObject("WScript.Shell")
dir = fso.GetParentFolderName(WScript.ScriptFullName)
cmd = "powershell.exe -WindowStyle Hidden -ExecutionPolicy Bypass -File """ & dir & "\downloader.ps1"""
shell.Run cmd, 0, False
