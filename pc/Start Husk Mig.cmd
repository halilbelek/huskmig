@echo off
rem Starter Husk Mig skjult (ikonet kommer frem nede ved uret)
start "" powershell.exe -NoProfile -STA -ExecutionPolicy Bypass -WindowStyle Hidden -File "%~dp0HuskMig.ps1"
