[CmdletBinding()]
param(
    [string]$StartupDir = '',
    [string]$HomeDir = (Join-Path $env:APPDATA 'SkripsiKit'),
    [switch]$KeepSettings,
    [switch]$RemoveSettings,
    [switch]$Force,
    [string]$LexPath = (Join-Path $env:APPDATA 'Microsoft\UProof\ExcludeDictionaryID0421.lex')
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
if (-not $Force -and (Get-Process WINWORD -ErrorAction SilentlyContinue)) {
    Write-Host 'Microsoft Word masih terbuka. Simpan pekerjaan Anda, tutup Word, lalu jalankan lagi.'
    exit 2
}
# Safety: the settings folder is deleted recursively, so only accept a folder named SkripsiKit.
$homeFull = $null
try { if (-not [string]::IsNullOrWhiteSpace($HomeDir)) { $homeFull = [IO.Path]::GetFullPath($HomeDir).TrimEnd([char]92, [char]47) } } catch { $homeFull = $null }
$homeOk = $false
if ($homeFull) {
    $leaf = Split-Path -Leaf $homeFull
    $blocked = @($env:APPDATA, $env:USERPROFILE) | Where-Object { $_ } | ForEach-Object { [IO.Path]::GetFullPath($_).TrimEnd([char]92, [char]47) }
    $isRoot = ($homeFull -match '^[A-Za-z]:$')
    $homeOk = ($leaf -ieq 'SkripsiKit') -and (-not $isRoot) -and ($blocked -notcontains $homeFull)
}
if (-not $homeOk) {
    Write-Host 'Folder pengaturan tidak dikenali sebagai folder SkripsiKit, jadi tidak ada yang dihapus.'
    exit 1
}
# EYD: remove the entries SkripsiKit added to Word's exclusion dictionary before anything else goes,
# because settings.json (eyd.lexOwned) names them. When this fails the settings stay, so running the
# uninstaller again can still clean the .lex.
$here = Split-Path -Parent $MyInvocation.MyCommand.Path
$cleaner = Join-Path $here 'eyd-lex-clean.ps1'
$lexClean = $false
if (Test-Path -LiteralPath $cleaner -PathType Leaf) {
    try {
        $global:LASTEXITCODE = 0
        & $cleaner -LexPath $LexPath -SettingsPath (Join-Path $homeFull 'settings.json')
        $lexClean = ($LASTEXITCODE -eq 0)
    } catch {
        $lexClean = $false
    }
}
$target = Join-Path $StartupDir 'SkripsiKit.dotm'
if (Test-Path -LiteralPath $target) { Remove-Item -LiteralPath $target -Force }
if (-not $lexClean) {
    Write-Host 'Kata dari SkripsiKit di kamus pengecualian Word belum bisa dibersihkan.'
    Write-Host 'Pengaturan SkripsiKit disimpan; jalankan penghapus ini lagi nanti untuk mencoba lagi.'
    $RemoveSettings = $false
    $KeepSettings = $true
}
if (-not $KeepSettings -and -not $RemoveSettings) {
    $answer = $null
    try { $answer = Read-Host 'Hapus juga pengaturan dan profil SkripsiKit Anda? (y/N)' } catch { $answer = $null }
    # Only an explicit yes deletes settings; Enter, anything else or closed input keeps them.
    $RemoveSettings = ("$answer".Trim() -match '^(y|ya)$')
}
if ($RemoveSettings -and (Test-Path -LiteralPath $homeFull)) { Remove-Item -LiteralPath $homeFull -Recurse -Force }
Write-Host 'SkripsiKit sudah dihapus. Word kembali seperti semula.'
exit 0
