@echo off
setlocal
echo Removing Mendeley Citation Reconciler (MCR) from Microsoft Word...
powershell -NoProfile -ExecutionPolicy Bypass -Command ^
  "$id = 'a8e1c4d7-3f52-49b8-9c14-7e2d5a8b0f61'; " ^
  "$reg = 'HKCU:\Software\Microsoft\Office\16.0\WEF\Developer'; " ^
  "$dir = Join-Path $env:LOCALAPPDATA 'MendeleyCitationReconciler'; " ^
  "if (Test-Path $reg) { Remove-ItemProperty -Path $reg -Name $id -ErrorAction SilentlyContinue }; " ^
  "if (Test-Path $dir) { Remove-Item -Path $dir -Recurse -Force -ErrorAction SilentlyContinue }; " ^
  "Write-Host 'Removed MCR Word Add-in. Restart Microsoft Word to finish.' -ForegroundColor Yellow"
echo.
pause
