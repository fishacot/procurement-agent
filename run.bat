@echo off
cd /d "%~dp0"
set "PY=%~dp0.venv\Scripts\python.exe"
if exist "%PY%" goto run
set "BASE=%USERPROFILE%\AppData\Roaming\uv\python\cpython-3.14-windows-x86_64-none\python.exe"
if exist "%BASE%" (
  "%BASE%" -m venv .venv
) else (
  py -3 -m venv .venv
)
if errorlevel 1 (
  echo Не удалось подготовить Python 3.14.
  exit /b 1
)
"%PY%" -m pip install -r requirements.txt
:run
"%PY%" run.py
