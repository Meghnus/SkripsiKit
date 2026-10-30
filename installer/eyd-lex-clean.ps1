# SkripsiKit uninstall: removes the entries SkripsiKit added to Word's exclusion dictionary
# (ExcludeDictionaryID0421.lex, UTF-16 LE, one entry per line). Rules (panel batch 4; the VBA
# EydLexRemoveOwned in modEydLex follows the same ones):
# - only the eyd.lexOwned entries of settings.json go, matched as case-sensitive exact lines; an entry
#   the user had before SkripsiKit was never recorded as owned and stays;
# - the UTF-16 LE BOM, the file's own line ending (CRLF or LF) and every other line in order stay;
# - the file is deleted only when eyd.lexCreated is true and nothing but the BOM is left;
# - a file that is not UTF-16 LE (an ANSI or UTF-8 list) is left byte for byte, with a warning;
# - a file without owned entries is not written at all (byte for byte unchanged, F39);
# - the file is read again right before writing; the result goes to a temporary file in the same
#   folder, which then replaces the target in one rename;
# - after a successful clean, eyd.lexOwned in settings.json is emptied (and eyd.lexCreated set to false
#   when the file is gone), so settings kept after an uninstall claim no entry (Task 33 review M2).
# Word does not lock the file and never rewrites it (Spike 3), so this may run while Word is open.
# -BeforeWrite is a test hook: that script runs between the first read and the re-read.
[CmdletBinding()]
param(
    [string]$LexPath = (Join-Path $env:APPDATA 'Microsoft\UProof\ExcludeDictionaryID0421.lex'),
    [string]$SettingsPath = (Join-Path $env:APPDATA 'SkripsiKit\settings.json'),
    [string]$BeforeWrite = ''
)
$ErrorActionPreference = 'Stop'

# A UTF-16 LE BOM, or (no BOM) an even length, no UTF-8 BOM and a zero high byte in at least half of the
# character pairs. An ANSI or UTF-8 file is never rewritten (review I2; modEydLex LooksUtf16 is the same).
function Test-Utf16([byte[]]$Bytes) {
    $n = $Bytes.Length
    if ($n -eq 0) { return $true }
    if ($n -ge 2 -and $Bytes[0] -eq 0xFF -and $Bytes[1] -eq 0xFE) { return $true }
    if ($n % 2 -ne 0) { return $false }
    if ($n -ge 3 -and $Bytes[0] -eq 0xEF -and $Bytes[1] -eq 0xBB -and $Bytes[2] -eq 0xBF) { return $false }
    $zero = 0
    for ($i = 0; $i -lt $n; $i += 2) { if ($Bytes[$i + 1] -eq 0 -and $Bytes[$i] -ne 0) { $zero++ } }
    return ($zero * 2 -ge $n / 2)
}

function Read-Lex([string]$Path) {
    if (-not (Test-Path -LiteralPath $Path -PathType Leaf)) { return $null }
    $bytes = [IO.File]::ReadAllBytes($Path)
    if (-not (Test-Utf16 $bytes)) {
        Write-Warning "the .lex file is not UTF-16 LE; it was left unchanged: $Path"
        exit 0
    }
    $start = 0
    if ($bytes.Length -ge 2 -and $bytes[0] -eq 0xFF -and $bytes[1] -eq 0xFE) { $start = 2 }
    $text = [Text.Encoding]::Unicode.GetString($bytes, $start, $bytes.Length - $start)
    $eol = "`r`n"
    if (-not $text.Contains("`r`n") -and $text.Contains("`n")) { $eol = "`n" }
    $trail = $text.EndsWith($eol)
    if ($trail) { $text = $text.Substring(0, $text.Length - $eol.Length) }
    $lines = @()
    if ($text.Length -gt 0) { $lines = $text.Split([string[]]@($eol), [StringSplitOptions]::None) }
    return @{ Bytes = $bytes; Eol = $eol; Trail = $trail; Lines = $lines }
}

function Remove-Owned($Lex, $Owned) {
    $kept = New-Object System.Collections.Generic.List[string]
    $removed = 0
    foreach ($line in $Lex.Lines) {
        if ($Owned.Contains($line)) { $removed++ } else { $kept.Add($line) }
    }
    return @{ Kept = $kept; Removed = $removed }
}

function Same-Bytes([byte[]]$A, [byte[]]$B) {
    if ($A.Length -ne $B.Length) { return $false }
    for ($i = 0; $i -lt $A.Length; $i++) { if ($A[$i] -ne $B[$i]) { return $false } }
    return $true
}

# After a successful clean no SkripsiKit entry is left in the .lex, so settings.json must not claim any
# (review M2): otherwise a word the user adds by hand later, while the settings are kept, would be taken
# for ours by the next uninstall. Only the "lexOwned" array (and "lexCreated" when the file is gone) is
# edited in the text; every other byte, the encoding and a UTF-8 BOM stay. Same-folder temp + replace.
function Save-Pruned([bool]$FileGone) {
    $raw = [IO.File]::ReadAllBytes($SettingsPath)
    $bom = ($raw.Length -ge 3 -and $raw[0] -eq 0xEF -and $raw[1] -eq 0xBB -and $raw[2] -eq 0xBF)
    $skip = 0
    if ($bom) { $skip = 3 }
    $text = [Text.Encoding]::UTF8.GetString($raw, $skip, $raw.Length - $skip)
    $reOwned = '("lexOwned"\s*:\s*)\[(?:\s*"(?:[^"\\]|\\.)*"\s*,?)*\s*\]'
    if ([regex]::Matches($text, $reOwned).Count -ne 1) { throw 'eyd.lexOwned is not one list of words' }
    $new = [regex]::Replace($text, $reOwned, '$1[]')
    $reCreated = '("lexCreated"\s*:\s*)true\b'
    if ($FileGone -and [regex]::Matches($new, $reCreated).Count -eq 1) { $new = [regex]::Replace($new, $reCreated, '$1false') }
    if ($new -eq $text) { return }
    $check = $new | ConvertFrom-Json
    if (@($check.eyd.lexOwned | Where-Object { $null -ne $_ }).Count -ne 0) { throw 'eyd.lexOwned was not emptied' }
    $body = (New-Object Text.UTF8Encoding($false)).GetBytes($new)
    if ($bom) { $body = [byte[]](0xEF, 0xBB, 0xBF) + $body }
    $tmp = $SettingsPath + '.skclean' + [Guid]::NewGuid().ToString('N') + '.tmp'
    try {
        [IO.File]::WriteAllBytes($tmp, $body)
        if (-not (Same-Bytes $raw ([IO.File]::ReadAllBytes($SettingsPath)))) { throw 'settings.json changed meanwhile' }
        [IO.File]::Replace($tmp, $SettingsPath, [NullString]::Value)
    } finally {
        if (Test-Path -LiteralPath $tmp) { Remove-Item -LiteralPath $tmp -Force -ErrorAction SilentlyContinue }
    }
}

# Every successful end once owned entries were known: prune settings.json, then exit 0. A failed prune
# only warns; the .lex itself is clean.
function Complete-Clean([bool]$FileGone) {
    try { Save-Pruned $FileGone } catch { Write-Warning "settings.json was not updated: $($_.Exception.Message)" }
    exit 0
}

if (-not (Test-Path -LiteralPath $SettingsPath -PathType Leaf)) { exit 0 }
$lexThere = Test-Path -LiteralPath $LexPath -PathType Leaf
try {
    $settings = [IO.File]::ReadAllText($SettingsPath, [Text.Encoding]::UTF8) | ConvertFrom-Json
} catch {
    if (-not $lexThere) { exit 0 }      # nothing to clean anyway
    throw
}
if ($null -eq $settings -or $null -eq $settings.eyd) { exit 0 }
$owned = New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::Ordinal)
foreach ($e in @($settings.eyd.lexOwned)) { if ($null -ne $e) { [void]$owned.Add([string]$e) } }
if ($owned.Count -eq 0) { exit 0 }
$created = $false
if ($null -ne $settings.eyd.lexCreated) { $created = [bool]$settings.eyd.lexCreated }
if (-not $lexThere) { Complete-Clean $true }

$first = Read-Lex $LexPath
if ((Remove-Owned $first $owned).Removed -eq 0) { Complete-Clean $false }   # nothing of ours: .lex not written (F39)
if ($BeforeWrite) { & $BeforeWrite }

for ($attempt = 1; $attempt -le 3; $attempt++) {
    $lex = Read-Lex $LexPath
    if ($null -eq $lex) { Complete-Clean $true }
    $res = Remove-Owned $lex $owned
    if ($res.Removed -eq 0) { Complete-Clean $false }
    $left = @($res.Kept | Where-Object { $_.Length -gt 0 }).Count
    if ($created -and $left -eq 0) {
        $now = [IO.File]::ReadAllBytes($LexPath)
        if (Same-Bytes $lex.Bytes $now) { Remove-Item -LiteralPath $LexPath -Force; Complete-Clean $true }
        continue
    }
    $text = [string]::Join($lex.Eol, $res.Kept.ToArray())
    if ($res.Kept.Count -gt 0 -and $lex.Trail) { $text += $lex.Eol }
    $body = [Text.Encoding]::Unicode.GetBytes($text)
    $out = New-Object byte[] ($body.Length + 2)
    $out[0] = 0xFF
    $out[1] = 0xFE
    [Array]::Copy($body, 0, $out, 2, $body.Length)
    $dir = Split-Path -Parent $LexPath
    $tmp = Join-Path $dir ([IO.Path]::GetFileName($LexPath) + '.skclean' + [Guid]::NewGuid().ToString('N') + '.tmp')
    try {
        [IO.File]::WriteAllBytes($tmp, $out)
        $now = $null
        if (Test-Path -LiteralPath $LexPath -PathType Leaf) { $now = [IO.File]::ReadAllBytes($LexPath) }
        if ($null -eq $now) {
            Move-Item -LiteralPath $tmp -Destination $LexPath -Force
            Complete-Clean $false
        }
        if (Same-Bytes $lex.Bytes $now) {
            [IO.File]::Replace($tmp, $LexPath, [NullString]::Value)
            Complete-Clean $false
        }
    } finally {
        if (Test-Path -LiteralPath $tmp) { Remove-Item -LiteralPath $tmp -Force -ErrorAction SilentlyContinue }
    }
}
Write-Error 'the .lex file kept changing while it was cleaned'
exit 1
