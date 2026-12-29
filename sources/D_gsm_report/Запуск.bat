@echo off
setlocal
cd /d "%~dp0"
title GSM Report

echo.
echo  GSM Report
echo  Folder: %CD%
echo.

if not exist "%SystemRoot%\System32\vcruntime140_1.dll" (
  if exist "%~dp0vc_redist.x64.exe" (
    echo Installing Visual C++ ...
    "%~dp0vc_redist.x64.exe" /install /passive /norestart
  )
)

if not exist "%~dp0runtime\pythonw.exe" (
  echo ERROR: runtime\pythonw.exe missing
  echo Copy the FULL GSM_Report folder.
  pause
  exit /b 1
)

set PYTHONHOME=%~dp0runtime
set PYTHONPATH=%~dp0runtime\Lib\site-packages
set TCL_LIBRARY=%~dp0runtime\tcl\tcl8.6
set TK_LIBRARY=%~dp0runtime\tcl\tk8.6
set PATH=%~dp0runtime;%~dp0runtime\DLLs;%PATH%
set PYTHONIOENCODING=utf-8

if not exist "%~dp0start_app.py" (
  echo ERROR: start_app.py missing
  pause
  exit /b 1
)

if not exist "%~dp0??????????" mkdir "%~dp0??????????"

"%~dp0runtime\pythonw.exe" "%~dp0start_app.py"
if errorlevel 1 (
  echo.
  echo Window failed, console mode...
  "%~dp0runtime\python.exe" "%~dp0start_app.py"
  pause
)
endlocal
