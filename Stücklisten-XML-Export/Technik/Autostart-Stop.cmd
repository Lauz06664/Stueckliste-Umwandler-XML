@echo off
rem Stuecklisten-XML-Export: Autostart-Stop
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0Skripte\Autostart-Stop.ps1"
echo.
pause
