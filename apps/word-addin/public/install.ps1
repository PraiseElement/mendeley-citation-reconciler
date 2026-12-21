$ErrorActionPreference = 'Stop'

$AddinId = 'a8e1c4d7-3f52-49b8-9c14-7e2d5a8b0f61'
$ManifestUrl = 'https://mcr-word-addin.vercel.app/manifest.xml'
$InstallDir = Join-Path $env:LOCALAPPDATA 'MendeleyCitationReconciler'
$ManifestPath = Join-Path $InstallDir 'mcr-word-addin-manifest.xml'
$RegKeyPath = 'HKCU:\Software\Microsoft\Office\16.0\WEF\Developer'

New-Item -ItemType Directory -Force -Path $InstallDir | Out-Null
Invoke-WebRequest -Uri $ManifestUrl -UseBasicParsing -OutFile $ManifestPath

if (-not (Test-Path $RegKeyPath)) {
  New-Item -Path $RegKeyPath -Force | Out-Null
}
New-ItemProperty -Path $RegKeyPath -Name $AddinId -Value $ManifestPath -PropertyType String -Force | Out-Null

Write-Host ''
Write-Host 'Mendeley Citation Reconciler (MCR) Word Add-in installed successfully!' -ForegroundColor Green
Write-Host "Manifest saved to: $ManifestPath"
Write-Host ''
Write-Host 'Next steps:'
Write-Host '  1. Close Microsoft Word completely if it is currently open, then reopen Word.'
Write-Host '  2. Open the References tab on the top ribbon and click "Reconcile Citations" (MCR v2.0).'
Write-Host ''
