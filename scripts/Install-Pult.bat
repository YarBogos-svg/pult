@echo off
cd /d "%~dp0"
echo Ставлю Пульт и создаю ярлык на рабочем столе.
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0Install-Pult.ps1"
if errorlevel 1 (
  echo.
  echo Установка не удалась.
  pause
)
