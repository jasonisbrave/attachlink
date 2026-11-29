@echo off
rem AttachLink v1.7.0 test kit: restart the background recorder (it stops by itself after 12 hours). All messages are printed by the PowerShell script.
title AttachLink test recorder - start
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0AttachLinkTestRecorder.ps1" -Mode Start
echo.
pause
