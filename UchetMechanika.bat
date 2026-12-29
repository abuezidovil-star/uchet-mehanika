@echo off
setlocal EnableExtensions
cd /d "%~dp0"
title Uchet Mechanika

set "UCHET_ROOT=%~dp0"
set "UCHET_INSTALL_LOG=%~dp0install.log"

if not exist "runtime\python.exe" goto no_python

"runtime\python.exe" "install_deps.py"
if errorlevel 1 goto deps_failed

start "" "runtime\pythonw.exe" "main.py"
exit /b 0

:no_python
echo Python runtime not found: runtime\python.exe
echo Log: %UCHET_INSTALL_LOG%
pause
exit /b 1

:deps_failed
echo Dependency check failed. See install.log.
echo Log: %UCHET_INSTALL_LOG%
pause
exit /b 1
