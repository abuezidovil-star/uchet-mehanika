@echo off
chcp 65001 >nul
setlocal
cd /d "%~dp0.."
set "UCHET_ROOT=%~dp0.."
if not exist "runtime\python.exe" (
  echo Не найден runtime\python.exe
  pause
  exit /b 1
)
"runtime\python.exe" "agent\vk_agent.py"
if errorlevel 1 pause
