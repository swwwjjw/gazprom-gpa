@echo off
REM Запуск приложения в Windows из корневого каталога проекта.
REM При первом запуске создаём локальное виртуальное окружение и ставим зависимости.

cd /d "%~dp0"

if not exist ".venv\Scripts\python.exe" (
    echo Создание виртуального окружения Python...
    python -m venv .venv
    if errorlevel 1 goto error
)

echo Установка или проверка зависимостей...
.venv\Scripts\python.exe -m pip install -r requirements.txt
if errorlevel 1 goto error

echo Запуск веб-приложения...
echo Откройте в браузере: http://127.0.0.1:8000
echo Для остановки нажмите Ctrl+C.
.venv\Scripts\python.exe -m uvicorn app.main:app --host 127.0.0.1 --port 8000
if errorlevel 1 goto error
goto end

:error
echo.
echo Произошла ошибка запуска. Проверьте установленный Python и доступность pip.
pause

:end
