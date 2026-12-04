Option Explicit
Dim ws, folder, scriptPath, ps, args
Set ws = CreateObject("WScript.Shell")
folder = Left(WScript.ScriptFullName, InStrRev(WScript.ScriptFullName, "\"))
scriptPath = folder & "icbc-gold-taskbar.ps1"
ps = ws.ExpandEnvironmentStrings("%WINDIR%") & "\System32\WindowsPowerShell\v1.0\powershell.exe"
args = "-NoProfile -STA -ExecutionPolicy Bypass -WindowStyle Hidden -File """ & scriptPath & """"
ws.Run """" & ps & """ " & args, 0, False
