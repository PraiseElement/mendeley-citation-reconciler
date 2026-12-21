$ErrorActionPreference = 'Stop'

$AddinId = 'a8e1c4d7-3f52-49b8-9c14-7e2d5a8b0f61'
$InstallDir = Join-Path $env:LOCALAPPDATA 'MendeleyCitationReconciler'
$RegKeyPath = 'HKCU:\Software\Microsoft\Office\16.0\WEF\Developer'

if (Test-Path $RegKeyPath) {
  Remove-ItemProperty -Path $RegKeyPath -Name $AddinId -ErrorAction SilentlyContinue
}
if (Test-Path $InstallDir) {
  Remove-Item -Path $InstallDir -Recurse -Force -ErrorAction SilentlyContinue
}

Write-Host 'Mendeley Citation Reconciler Word Add-in has been removed. Restart Microsoft Word to finish.' -ForegroundColor Yellow
