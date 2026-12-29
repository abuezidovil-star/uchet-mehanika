@echo off
ping -n 3 127.0.0.1 >nul
if exist "%ProgramFiles%\Mozilla Firefox\firefox.exe" (
  start "" "%ProgramFiles%\Mozilla Firefox\firefox.exe" http://127.0.0.1:38471/
  goto :eof
)
if exist "%ProgramFiles(x86)%\Mozilla Firefox\firefox.exe" (
  start "" "%ProgramFiles(x86)%\Mozilla Firefox\firefox.exe" http://127.0.0.1:38471/
  goto :eof
)
if exist "%LocalAppData%\Mozilla Firefox\firefox.exe" (
  start "" "%LocalAppData%\Mozilla Firefox\firefox.exe" http://127.0.0.1:38471/
  goto :eof
)
if exist "%ProgramFiles%\Google\Chrome\Application\chrome.exe" (
  start "" "%ProgramFiles%\Google\Chrome\Application\chrome.exe" http://127.0.0.1:38471/
  goto :eof
)
if exist "%ProgramFiles(x86)%\Google\Chrome\Application\chrome.exe" (
  start "" "%ProgramFiles(x86)%\Google\Chrome\Application\chrome.exe" http://127.0.0.1:38471/
  goto :eof
)
if exist "%LocalAppData%\Google\Chrome\Application\chrome.exe" (
  start "" "%LocalAppData%\Google\Chrome\Application\chrome.exe" http://127.0.0.1:38471/
  goto :eof
)
start http://127.0.0.1:38471/
