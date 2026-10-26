@echo off
rem Opens the Windows Media Refresh GUI. Windows will ask for administrator rights (UAC).
rem Keep this file next to WindowsMediaRefresh-GUI.ps1, Update-WindowsMedia.ps1 and Make2023BootableMedia.ps1.
start "" powershell.exe -NoProfile -ExecutionPolicy Bypass -STA -WindowStyle Hidden -File "%~dp0WindowsMediaRefresh-GUI.ps1"
