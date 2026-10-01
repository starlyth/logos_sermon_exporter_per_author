@echo off
title Logos Sermon Exporter
cd /d "%~dp0"
set "PY="
py -3 -c "import sys" >nul 2>nul && set "PY=py -3"
if not defined PY python -c "import sys; sys.exit(sys.version_info[0] < 3)" >nul 2>nul && set "PY=python"
if not defined PY python3 -c "import sys" >nul 2>nul && set "PY=python3"
if not defined PY goto :nopython
%PY% logos_sermon_export.py %*
if errorlevel 1 pause
goto :eof

:nopython
echo.
echo Python 3 is not installed on this computer.
echo Download it free from https://www.python.org/downloads/ , run the installer
echo (tick "Add python.exe to PATH"), then double-click this file again.
echo.
start "" "https://www.python.org/downloads/"
pause
