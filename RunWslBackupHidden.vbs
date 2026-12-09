Set shell = CreateObject("WScript.Shell")
script = shell.ExpandEnvironmentStrings("%USERPROFILE%\coderepo\WSLBackup\WslBackup.ps1")
shell.Run "powershell.exe -NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File """ & script & """", 0, False