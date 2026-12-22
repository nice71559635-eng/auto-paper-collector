@echo off
title Paper Collector - Local Server
cd /d "%~dp0webapp"

rem Check that Python actually works before starting the server.
rem  - `where python` cannot be trusted: Windows 10/11 ships a 0-byte stub
rem    python.exe in %LOCALAPPDATA%\Microsoft\WindowsApps that only opens the
rem    Microsoft Store, and `where` finds it even when Python is not installed.
rem  - Without this check the user only sees a fleeting "Python was not found"
rem    line and cannot tell what went wrong (this actually happened).
rem
rem ASCII ONLY in this file. cmd.exe reads .bat using the console code page,
rem which differs per PC (949 on Korean Windows, 65001 elsewhere). Non-ASCII
rem text gets garbled AND can split commands apart (echo -> 'se' 'ho'),
rem breaking the script. Korean guidance lives in the web page instead.
python --version >nul 2>nul
if errorlevel 1 goto NOPYTHON

echo Starting server... the browser will open automatically in a moment.
echo Close this window to stop the server.
python app.py
pause
exit /b 0

:NOPYTHON
echo.
echo ============================================================
echo   CANNOT START - Python is not installed on this PC.
echo   (Python-i seolchi-doeeo issji anhseubnida)
echo ============================================================
echo.
echo   How to fix:
echo.
echo    1) Install Python 3.10 or newer from python.org
echo       (the download page will open in your browser now)
echo    2) IMPORTANT: check "Add python.exe to PATH" at the
echo       bottom of the Python installer screen
echo    3) Run PaperCollectorSetup.exe once more
echo       (this prepares the required libraries automatically)
echo    4) Then start this shortcut again
echo.
echo ============================================================
echo.
start "" https://www.python.org/downloads/
pause
exit /b 1
