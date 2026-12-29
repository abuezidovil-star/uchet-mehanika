@echo off
cd /d "%~dp0"
if not exist "%~dp0vc_redist.x64.exe" (
  echo vc_redist.x64.exe ne najden
  pause
  exit /b 1
)
"%~dp0vc_redist.x64.exe" /install /passive /norestart
pause
