@echo off
chcp 65001 >nul
cd /d "%~dp0"
echo Сборка UchetAT.exe для проверки на Windows 7.
echo Нужен Python 3.8.10, лучше 32-битный: он работает и на 32-бит, и на 64-бит Windows 7.
echo Python 3.9 на Windows 7 не ставится: установщик требует Windows 8.1.

where py >nul 2>&1
if errorlevel 1 (
  echo Не найден py launcher. Установите Python 3.8.10 с python.org.
  echo https://www.python.org/ftp/python/3.8.10/python-3.8.10.exe
  exit /b 1
)

py -3.8 -c "import sys; raise SystemExit(0 if sys.version_info[:2]==(3, 8) else 1)"
if errorlevel 1 (
  echo Нужен Python 3.8, не 3.9 и не новее.
  exit /b 1
)

if not exist .venv\Scripts\python.exe (
  py -3.8 -m venv .venv
)
.venv\Scripts\python -m pip install --upgrade pip
.venv\Scripts\pip install -r requirements.txt pyinstaller==5.13.2
if errorlevel 1 exit /b 1

.venv\Scripts\pyinstaller --noconfirm --clean --windowed --name UchetAT ^
  --add-data "templates;templates" ^
  --add-data "samples;samples" ^
  --add-data "data/import;data/import" ^
  main.py
if errorlevel 1 exit /b 1

echo Готово: dist\UchetAT\UchetAT.exe
echo Скопируйте на Windows 7 всю папку dist\UchetAT, не один exe.
