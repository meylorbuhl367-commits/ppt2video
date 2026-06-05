@echo off
setlocal
cd /d "%~dp0"
if not exist data mkdir data

:loop
echo [%date% %time%] starting server >> data\server.log
"C:\Users\alex6\.cache\codex-runtimes\codex-primary-runtime\dependencies\python\python.exe" -W ignore::DeprecationWarning app.py >> data\server.log 2>&1
echo [%date% %time%] server exited with %errorlevel% >> data\server.log
timeout /t 3 /nobreak >nul
goto loop
