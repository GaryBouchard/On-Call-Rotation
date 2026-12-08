Option Explicit

Dim shell, fileSystem, scriptFolder, scriptPath, startMenuFolder
Dim shortcutPath, shortcut, arguments

Set shell = CreateObject("WScript.Shell")
Set fileSystem = CreateObject("Scripting.FileSystemObject")

scriptFolder = fileSystem.GetParentFolderName(WScript.ScriptFullName)
scriptPath = fileSystem.BuildPath(scriptFolder, "OnCallRotationManager.ps1")
startMenuFolder = shell.SpecialFolders("Programs")
shortcutPath = fileSystem.BuildPath(startMenuFolder, "On-Call Rotation Manager.lnk")

Set shortcut = shell.CreateShortcut(shortcutPath)
shortcut.TargetPath = shell.ExpandEnvironmentStrings("%SystemRoot%\System32\WindowsPowerShell\v1.0\powershell.exe")
arguments = "-NoProfile -STA -ExecutionPolicy Bypass -File """ & scriptPath & """"
shortcut.Arguments = arguments
shortcut.WorkingDirectory = scriptFolder
shortcut.Description = "Manage the Outlook on-call technician rotation"
shortcut.IconLocation = shell.ExpandEnvironmentStrings("%SystemRoot%\System32\SHELL32.dll,261")
shortcut.Save

MsgBox "The On-Call Rotation Manager shortcut was added to the Windows Start menu.", vbInformation, "Shortcut installed"
