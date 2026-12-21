@echo off
setlocal
echo Installing Mendeley Citation Reconciler (MCR) for Microsoft Word...
powershell -NoProfile -ExecutionPolicy Bypass -Command ^
  "$ErrorActionPreference = 'Stop'; " ^
  "$id = 'a8e1c4d7-3f52-49b8-9c14-7e2d5a8b0f61'; " ^
  "$dir = Join-Path $env:LOCALAPPDATA 'MendeleyCitationReconciler'; " ^
  "$dest = Join-Path $dir 'mcr-word-addin-manifest.xml'; " ^
  "$localXml = Join-Path '%~dp0' 'mcr-word-addin-manifest.xml'; " ^
  "New-Item -ItemType Directory -Force -Path $dir | Out-Null; " ^
  "if (Test-Path $localXml) { Copy-Item -Path $localXml -Destination $dest -Force } " ^
  "else { Invoke-WebRequest -Uri 'https://mcr-word-addin.vercel.app/manifest.xml' -UseBasicParsing -OutFile $dest }; " ^
  "$reg = 'HKCU:\Software\Microsoft\Office\16.0\WEF\Developer'; " ^
  "if (-not (Test-Path $reg)) { New-Item -Path $reg -Force | Out-Null }; " ^
  "New-ItemProperty -Path $reg -Name $id -Value $dest -PropertyType String -Force | Out-Null; " ^
  "Write-Host 'Installed successfully!' -ForegroundColor Green; " ^
  "Write-Host 'Please restart Microsoft Word and open the References tab -> Reconcile Citations.'"
echo.
pause
