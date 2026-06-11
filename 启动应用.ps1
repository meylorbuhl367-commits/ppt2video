$ErrorActionPreference = "Stop"

$root = Split-Path -Parent $MyInvocation.MyCommand.Path
$python = "C:\Users\alex6\.cache\codex-runtimes\codex-primary-runtime\dependencies\python\python.exe"
$env:SOFFICE_PATH = "C:\Program Files\LibreOffice\program\soffice.exe"

Set-Location $root
Write-Host "PPT Video Studio is starting..."
Write-Host "URL: http://127.0.0.1:8000/"
Write-Host "Keep this window open while using the app."
Write-Host ""

& $python -W ignore::DeprecationWarning app.py
