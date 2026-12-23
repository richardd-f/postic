@echo off
setlocal
title Postic - Dynamic Email Automation

cd /d "%~dp0"

set "PYTHON_CMD="
if exist ".venv\Scripts\python.exe" goto use_venv
where python >nul 2>&1
if not errorlevel 1 goto use_python
where py >nul 2>&1
if not errorlevel 1 goto use_py

echo [ERROR] Python tidak ditemukan di komputer ini.
echo Silakan install Python 3.10+ terlebih dahulu dari https://www.python.org/
pause
exit /b 1

:use_venv
set "PYTHON_CMD=.venv\Scripts\python.exe"
goto check_deps

:use_python
set "PYTHON_CMD=python"
goto check_deps

:use_py
set "PYTHON_CMD=py -3"
goto check_deps

:check_deps
%PYTHON_CMD% -c "import openpyxl, flask, dotenv, requests, playwright" >nul 2>&1
if not errorlevel 1 goto run_app

echo [INFO] Memasang library yang dibutuhkan dari requirements.txt...
%PYTHON_CMD% -m pip install -r requirements.txt
if errorlevel 1 goto install_error

:run_app
echo.
echo Menjalankan Postic Web UI...
echo Biarkan jendela ini terbuka selama aplikasi digunakan.
echo Tekan Ctrl+C untuk menghentikan server.
echo.
%PYTHON_CMD% main.py --ui
if errorlevel 1 goto app_error
goto end

:install_error
echo.
echo [ERROR] Gagal memasang library dari requirements.txt.
pause
exit /b 1

:app_error
echo.
echo [ERROR] Aplikasi berhenti dengan error.
pause
exit /b 1

:end
endlocal
