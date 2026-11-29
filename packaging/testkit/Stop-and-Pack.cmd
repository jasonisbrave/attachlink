@echo off
rem AttachLink v1.7.0 test kit: stop the recorder and pack everything into one zip.
rem The recorder lives where the installer put it (recorded in %LOCALAPPDATA%\AttachLink\testkit-dir.txt),
rem so this also works after the installer exe has been deleted.
setlocal
set "KITDIR="
set "LOC=%LOCALAPPDATA%\AttachLink\testkit-dir.txt"
if exist "%LOC%" set /p KITDIR=<"%LOC%"
set "KIT="
if defined KITDIR if exist "%KITDIR%\AttachLinkTestRecorder.ps1" set "KIT=%KITDIR%\AttachLinkTestRecorder.ps1"
if not defined KIT if exist "%USERPROFILE%\Desktop\AttachLink_test\AttachLinkTestRecorder.ps1" set "KIT=%USERPROFILE%\Desktop\AttachLink_test\AttachLinkTestRecorder.ps1"
if not defined KIT if exist "%LOCALAPPDATA%\AttachLink\testkit\AttachLinkTestRecorder.ps1" set "KIT=%LOCALAPPDATA%\AttachLink\testkit\AttachLinkTestRecorder.ps1"
if not defined KIT (
    echo The recorder was not found on this computer.
    echo Install AttachLink first - the test installer starts the recorder by itself - then run this again.
    echo.
    pause
    exit /b 1
)
title AttachLink test recorder - stop and pack
powershell -NoProfile -ExecutionPolicy Bypass -File "%KIT%" -Mode Stop
echo.
pause
