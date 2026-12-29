@echo off
chcp 65001 >nul
echo ========================================
echo  Сборка Учёт шин и АКБ для Windows
echo  (совместимо с Windows 7 / 8 / 10 / 11)
echo ========================================
echo.
echo Установка зависимостей...
python -m pip install -r requirements.txt
if errorlevel 1 (
  echo Ошибка: нужен Python 3.8 или newer в PATH
  pause
  exit /b 1
)
echo.
echo Сборка UchetShinAKB.exe ...
python -m PyInstaller tire_accounting.spec --noconfirm
if errorlevel 1 (
  echo Ошибка сборки
  pause
  exit /b 1
)
echo.
echo Готово: dist\UchetShinAKB.exe
echo Скопируйте этот файл на любой компьютер с Windows 7+ x64
pause
