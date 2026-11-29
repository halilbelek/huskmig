@echo off
rem Husk Mig starter automatisk, naar du logger paa Windows
chcp 65001 >nul
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0HuskMig.ps1" -Installer
pause
