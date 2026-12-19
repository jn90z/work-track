@echo off
powershell.exe -NoProfile -STA -File "%~dp0Work-Track.ps1" %*
if errorlevel 1 pause
