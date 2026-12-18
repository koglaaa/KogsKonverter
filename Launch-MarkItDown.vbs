Set shell = CreateObject("WScript.Shell")
Set fileSystem = CreateObject("Scripting.FileSystemObject")

appFolder = fileSystem.GetParentFolderName(WScript.ScriptFullName)
scriptPath = fileSystem.BuildPath(appFolder, "Convert-ToMarkdown.ps1")
command = "powershell.exe -NoProfile -WindowStyle Hidden -STA -ExecutionPolicy Bypass -File """ & scriptPath & """"

shell.Run command, 0, False
