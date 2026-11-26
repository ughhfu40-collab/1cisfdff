@echo off
chcp 65001 >nul
rem Двойной щелчок запускает приложение и открывает его в браузере.
cd /d "%~dp0"

where py >nul 2>nul
if errorlevel 1 (
  echo Нужен Python 3.10 или новее. Установите его по инструкции из файла УСТАНОВКА.md.
  pause
  exit /b 1
)

if not exist ".venv\Scripts\python.exe" (
  echo Первый запуск: устанавливаем компоненты приложения ^(нужен интернет, 1-2 минуты^)...
  py -3 -m venv .venv || goto :fail
  ".venv\Scripts\python.exe" -m pip install --disable-pip-version-check -q -r requirements-web.txt || goto :fail
)

".venv\Scripts\python.exe" run_app.py %*
exit /b 0

:fail
echo Не удалось установить компоненты. Проверьте интернет и запустите приложение снова.
pause
exit /b 1
