@echo off
cd /d "%~dp0"
set PYTHONIOENCODING=utf-8
set TCL_LIBRARY=%~dp0python\tcl\tcl8.6
set TK_LIBRARY=%~dp0python\tcl\tk8.6
if exist "%~dp0python\pythonw.exe" (
  start "" "%~dp0python\pythonw.exe" "%~dp0desktop.py"
  goto end
)
if exist "%~dp0python\python.exe" (
  start "" "%~dp0python\python.exe" "%~dp0desktop.py"
  goto end
)
where py >nul 2>&1
if %errorlevel%==0 (
  start "" py -3 "%~dp0desktop.py"
  goto end
)
where pythonw >nul 2>&1
if %errorlevel%==0 (
  start "" pythonw "%~dp0desktop.py"
  goto end
)
where python >nul 2>&1
if %errorlevel%==0 (
  start "" python "%~dp0desktop.py"
  goto end
)
echo The program folder is incomplete: python\pythonw.exe is missing.
echo Unpack the whole archive and run start.bat. Internet and a browser are not required.
pause
:end
