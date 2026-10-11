[CmdletBinding()]
param(
    [string]$StartupDir = (Join-Path $env:APPDATA 'Microsoft\Word\STARTUP'),
    [string]$HomeDir = (Join-Path $env:APPDATA 'SkripsiKit'),
    [switch]$Force
)
$ErrorActionPreference = 'Stop'
$here = Split-Path -Parent $MyInvocation.MyCommand.Path
$dotm = Join-Path $here 'SkripsiKit.dotm'
if (-not (Test-Path $dotm)) { $dotm = Join-Path $here '..\dist\SkripsiKit.dotm' }
if (-not (Test-Path $dotm)) { Write-Host 'SkripsiKit.dotm tidak ditemukan.'; exit 1 }

if (-not $Force -and (Get-Process WINWORD -ErrorAction SilentlyContinue)) {
    Write-Host 'Microsoft Word masih terbuka. Simpan pekerjaan Anda, tutup Word, lalu jalankan lagi.'
    exit 2
}
New-Item -ItemType Directory -Force -Path $StartupDir | Out-Null
New-Item -ItemType Directory -Force -Path (Join-Path $HomeDir 'docs') | Out-Null
Copy-Item $dotm (Join-Path $StartupDir 'SkripsiKit.dotm') -Force
$docs = Join-Path $here 'docs'
if (-not (Test-Path $docs)) { $docs = Join-Path $here '..\docs\panduan' }
if (Test-Path $docs) { Copy-Item (Join-Path $docs '*.html') (Join-Path $HomeDir 'docs') -Force }
Write-Host 'SkripsiKit terpasang. Buka Word dan cari tab "SkripsiKit".'
exit 0
