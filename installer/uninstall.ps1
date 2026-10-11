[CmdletBinding()]
param(
    [string]$StartupDir = (Join-Path $env:APPDATA 'Microsoft\Word\STARTUP'),
    [string]$HomeDir = (Join-Path $env:APPDATA 'SkripsiKit'),
    [switch]$KeepSettings,
    [switch]$RemoveSettings,
    [switch]$Force
)
$ErrorActionPreference = 'Stop'
if (-not $Force -and (Get-Process WINWORD -ErrorAction SilentlyContinue)) {
    Write-Host 'Microsoft Word masih terbuka. Simpan pekerjaan Anda, tutup Word, lalu jalankan lagi.'
    exit 2
}
$target = Join-Path $StartupDir 'SkripsiKit.dotm'
if (Test-Path $target) { Remove-Item $target -Force }
if (-not $KeepSettings -and -not $RemoveSettings) {
    $answer = Read-Host 'Simpan pengaturan SkripsiKit untuk dipasang lagi nanti? (y/n)'
    $RemoveSettings = ($answer -notmatch '^[yY]')
}
if ($RemoveSettings -and (Test-Path $HomeDir)) { Remove-Item $HomeDir -Recurse -Force }
Write-Host 'SkripsiKit sudah dihapus. Word kembali seperti semula.'
exit 0
