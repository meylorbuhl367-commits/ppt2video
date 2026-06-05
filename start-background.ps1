$root = Split-Path -Parent $MyInvocation.MyCommand.Path
Start-Process -WindowStyle Hidden -FilePath (Join-Path $root "start-background.cmd") -WorkingDirectory $root
