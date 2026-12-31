Set WshShell = CreateObject("WScript.Shell")

WshShell.Run "cmd.exe /c ""I:\Trade Dash\start_dashboard.bat""", 0, False

Set WshShell = Nothing