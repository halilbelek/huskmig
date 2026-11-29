@echo off
rem Fjerner Husk Mig fra autostart (dine data bliver liggende)
chcp 65001 >nul
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0HuskMig.ps1" -Afinstaller
pause
