@echo off
setlocal
cd /d "%~dp0"
if not exist data mkdir data

set "PYTHON=C:\Users\alex6\.cache\codex-runtimes\codex-primary-runtime\dependencies\python\python.exe"
set "SOFFICE_PATH=C:\Program Files\LibreOffice\program\soffice.exe"

echo PPT Video Studio is starting...
echo Working directory: %CD%
echo Python: %PYTHON%
echo LibreOffice: %SOFFICE_PATH%
echo.

if not exist "%PYTHON%" (
  echo Python runtime was not found.
  pause
  exit /b 1
)

echo Keep this window open while using the app.
echo When you see "Listening on http://127.0.0.1:8000", the app is ready.
echo.
start "Open PPT Video Studio" powershell -NoProfile -WindowStyle Hidden -Command "Start-Sleep -Seconds 3; Start-Process 'http://127.0.0.1:8000/'"
"%PYTHON%" -W ignore::DeprecationWarning app.py
echo.
echo The server stopped. Copy the error above if it failed.
pause
