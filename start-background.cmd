@echo off
setlocal
cd /d "%~dp0"
if not exist data mkdir data
start "PPT Video Studio" /min "C:\Users\alex6\.cache\codex-runtimes\codex-primary-runtime\dependencies\python\pythonw.exe" -W ignore::DeprecationWarning app.py
