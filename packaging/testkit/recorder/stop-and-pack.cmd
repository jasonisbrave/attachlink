@echo off
rem AttachLink v1.7.1 test kit: stop the recorder and pack everything into one zip. All messages are printed by the PowerShell script.
title AttachLink test recorder - stop and pack
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0AttachLinkTestRecorder.ps1" -Mode Stop
echo.
pause
