[CmdletBinding()]
param(
    [string]$StartupDir = '',
    [string]$HomeDir = (Join-Path $env:APPDATA 'SkripsiKit'),
    [switch]$Force
)
$ErrorActionPreference = 'Stop'
# M17: Word's own Startup folder (File > Options > Advanced > File Locations) wins over the default.
function Get-WordStartupDir {
    foreach ($v in '16.0', '15.0', '14.0', '12.0') {
        $p = (Get-ItemProperty -Path "HKCU:\Software\Microsoft\Office\$v\Word\Options" -Name 'STARTUP-PATH' -ErrorAction SilentlyContinue).'STARTUP-PATH'
        if ($p) { return [Environment]::ExpandEnvironmentVariables($p).TrimEnd([char]92) }
    }
    return (Join-Path $env:APPDATA 'Microsoft\Word\STARTUP')
}
if ([string]::IsNullOrWhiteSpace($StartupDir)) { $StartupDir = Get-WordStartupDir }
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
# a ZIP from the internet carries the mark of the web, which makes Office block the macros
if (Get-Command Unblock-File -ErrorAction SilentlyContinue) { Unblock-File -LiteralPath (Join-Path $StartupDir 'SkripsiKit.dotm') }
$docs = Join-Path $here 'docs'
if (-not (Test-Path $docs)) { $docs = Join-Path $here '..\docs\panduan' }
if (Test-Path $docs) { Copy-Item (Join-Path $docs '*.html'), (Join-Path $docs '*.pdf') (Join-Path $HomeDir 'docs') -Force -ErrorAction SilentlyContinue }
# EYD data (rules, word lists, licences) goes to <HomeDir>\eyd. The user's own files there
# (kamus-saya.tsv, kandidat.tsv) are never shipped and never overwritten.
$eyd = Join-Path $here 'eyd'
if (-not (Test-Path $eyd)) { $eyd = Join-Path $here '..\data\eyd' }
if (Test-Path $eyd) {
    $eydHome = Join-Path $HomeDir 'eyd'
    New-Item -ItemType Directory -Force -Path $eydHome | Out-Null
    $userFiles = @('kamus-saya.tsv', 'kandidat.tsv')
    Get-ChildItem -LiteralPath $eyd -File | Where-Object { $userFiles -notcontains $_.Name } | ForEach-Object {
        Copy-Item -LiteralPath $_.FullName (Join-Path $eydHome $_.Name) -Force
    }
}
Write-Host 'SkripsiKit terpasang. Buka Word dan cari tab "SkripsiKit".'
exit 0
