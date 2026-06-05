$ErrorActionPreference = "Stop"

$root = Split-Path -Parent $MyInvocation.MyCommand.Path
$python = "C:\Users\alex6\.cache\codex-runtimes\codex-primary-runtime\dependencies\python\python.exe"

Set-Location $root
& $python app.py
