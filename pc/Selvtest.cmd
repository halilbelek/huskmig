@echo off
rem Kontrollerer appens datalogik (ingen vinduer, roerer ikke dine data)
chcp 65001 >nul
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0HuskMig.ps1" -Test
pause
