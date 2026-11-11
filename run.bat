@echo off
cd /d "%~dp0"
call venv\Scripts\activate.bat
echo ========================================
echo   ПКП ИПР ТСО - запуск сервера
echo ========================================
echo.
echo Браузер откроется через 3 секунды.
echo Если не открылся - откройте вручную:
echo   http://127.0.0.1:8000
echo.
echo Для остановки: Ctrl+C или закройте окно.
echo.
start /MIN cmd /C "timeout /t 3 >nul & start http://127.0.0.1:8000"
python manage.py runserver
pause