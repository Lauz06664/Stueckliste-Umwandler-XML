@echo off
rem Stuecklisten-XML-Export: Stopp
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0Skripte\Stopp.ps1"
echo.
pause
