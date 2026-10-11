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
$target = Join-Path $StartupDir 'SkripsiKit.dotm'
if (Test-Path -LiteralPath $target) { Remove-Item -LiteralPath $target -Force }
if (-not $KeepSettings -and -not $RemoveSettings) {
    $answer = $null
    try { $answer = Read-Host 'Hapus juga pengaturan dan profil SkripsiKit Anda? (y/N)' } catch { $answer = $null }
    # Only an explicit yes deletes settings; Enter, anything else or closed input keeps them.
    $RemoveSettings = ("$answer".Trim() -match '^(y|ya)$')
}
if ($RemoveSettings -and (Test-Path -LiteralPath $homeFull)) { Remove-Item -LiteralPath $homeFull -Recurse -Force }
Write-Host 'SkripsiKit sudah dihapus. Word kembali seperti semula.'
exit 0
