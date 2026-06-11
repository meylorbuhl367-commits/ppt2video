@echo off
setlocal
cd /d "%~dp0"
set HOST=0.0.0.0
set PORT=8000
"C:\Users\alex6\.cache\codex-runtimes\codex-primary-runtime\dependencies\python\python.exe" -W ignore::DeprecationWarning app.py
