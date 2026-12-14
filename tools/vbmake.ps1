# vbmake.ps1 - compile a VB6 project and turn the terse /make log into an
# actionable error report.
#   1. Normalizes every source file listed in the .vbp (and the .vbp itself)
#      to CRLF + ANSI(1252), no BOM - VB6 rejects anything else with
#      "'X' could not be loaded".
#   2. Runs VB6.EXE /make with /out so errors never pop a modal dialog.
#   3. Maps VB's reported "Line N" to the physical file line and prints context.
# Run from an ELEVATED shell for OCX-referencing projects.
#
#   powershell -ExecutionPolicy Bypass -File vbmake.ps1 <project.vbp> [outdir] [-Define "CONST=1:OTHER=0"] [-NoNormalize]
#
param(
    [Parameter(Mandatory=$true)][string]$Vbp,
    [string]$OutDir = $env:TEMP,
    [string]$Define = "",
    [switch]$NoNormalize
)

$vb6 = "C:\Program Files (x86)\Microsoft Visual Studio\VB98\VB6.EXE"
$Vbp = (Resolve-Path $Vbp).Path
$vbpDir = Split-Path $Vbp -Parent
$log = Join-Path $OutDir "vbmake_err.txt"
if (Test-Path $log) { Remove-Item $log -Force }

$enc1252 = [Text.Encoding]::GetEncoding(1252)

# ---- 1. normalize sources ----------------------------------------------------
function Normalize-File([string]$path) {
    $b = [IO.File]::ReadAllBytes($path)
    $u8 = New-Object Text.UTF8Encoding($false, $true)       # strict: throws on invalid UTF-8
    try {
        $t = $u8.GetString($b)
        if ($t.Length -gt 0 -and $t[0] -eq [char]0xFEFF) { $t = $t.Substring(1) }
    } catch {
        $t = $enc1252.GetString($b)                         # already ANSI - keep as-is
    }
    $t = $t -replace "`r`n", "`n" -replace "`r", "`n" -replace "`n", "`r`n"
    $nb = $enc1252.GetBytes($t)
    if ($nb.Length -ne $b.Length -or [Convert]::ToBase64String($nb) -ne [Convert]::ToBase64String($b)) {
        [IO.File]::WriteAllBytes($path, $nb)
        Write-Host ("normalized: {0}" -f $path)
    }
}

if (-not $NoNormalize) {
    $srcs = @($Vbp)
    foreach ($ln in [IO.File]::ReadAllLines($Vbp, $enc1252)) {
        # Module=Name; path   Class=Name; path   Form=path   UserControl=path   PropertyPage=path   Designer=path
        if ($ln -match '^(Module|Class)=[^;]+;\s*(.+)$') { $p = $matches[2] }
        elseif ($ln -match '^(Form|UserControl|PropertyPage)=(.+)$') { $p = $matches[2] }
        else { continue }
        $p = $p.Trim().Trim('"')
        if (-not [IO.Path]::IsPathRooted($p)) { $p = Join-Path $vbpDir $p }
        if (Test-Path $p) { $srcs += $p } else { Write-Host "missing: $p" -ForegroundColor Yellow }
    }
    foreach ($s in $srcs) { Normalize-File $s }     # .frx/.ctx binaries are never listed, never touched
}

# ---- 2. compile --------------------------------------------------------------
$vbArgs = @('/make', $Vbp, '/out', $log, '/outdir', $OutDir)
if ($Define) { $vbArgs += @("/d", $Define) }
& $vb6 @vbArgs 2>&1 | Out-Null

$errText = if (Test-Path $log) { (Get-Content $log) -join "`n" } else { "" }
if ($errText -match "succeeded") {
    Write-Host "BUILD OK" -ForegroundColor Green
    exit 0
}

Write-Host "BUILD FAILED" -ForegroundColor Red
Write-Host "----- raw /make log -----"
Write-Host $errText

# ---- 3. map VB line -> physical line ----------------------------------------
# VB's "Line N" counts from the first 'Option' statement, and does NOT count
# hidden Attribute lines (VB_VarHelpID after WithEvents, VB_UserMemId,
# VB_Description, ...) that appear later in the code section. So: start at the
# Option line and step forward N lines, skipping any Attribute line.
# Calibrated: .bas/.cls/.frm errors on physical 6/18/21 reported Line 4 with
# first-Option lines 2/14/17.
function Get-PhysicalLine([string[]]$lines, [int]$vbLine) {
    $opt = -1
    for ($i = 0; $i -lt [Math]::Min($lines.Count, 400); $i++) {
        if ($lines[$i] -match '^\s*Option\s') { $opt = $i; break }
    }
    if ($opt -lt 0) {   # no Option statement: anchor after the last header Attribute line
        for ($i = 0; $i -lt [Math]::Min($lines.Count, 60); $i++) {
            if ($lines[$i] -match '^Attribute ') { $opt = $i }
        }
    }
    $i = $opt; $n = 0
    while ($n -lt $vbLine -and $i -lt $lines.Count - 1) {
        $i++
        if ($lines[$i] -notmatch '^\s*Attribute\s') { $n++ }
    }
    return $i + 1   # 1-based
}

# log line: Compile Error in File 'PATH', Line N : MESSAGE
$m = [regex]::Match($errText, "in File '([^']+)',?\s*(?:Line\s*(\d+))?\s*:\s*(.+)")
if (-not $m.Success) { exit 1 }

$file   = $m.Groups[1].Value
$vbLine = if ($m.Groups[2].Success) { [int]$m.Groups[2].Value } else { 0 }
$msg    = $m.Groups[3].Value.Trim()
if (-not [IO.Path]::IsPathRooted($file)) { $file = Join-Path $vbpDir $file }
if (-not (Test-Path $file)) { exit 1 }

$lines = [IO.File]::ReadAllLines($file, $enc1252)
$phys = if ($vbLine -gt 0) { Get-PhysicalLine $lines $vbLine } else { 0 }

Write-Host ""
Write-Host ("----- {0} -----" -f (Split-Path $file -Leaf))
Write-Host ("message : {0}" -f $msg)
Write-Host ("vb line {0}  ->  physical line {1}" -f $vbLine, $phys)
if ($phys -gt 0) {
    $from = [Math]::Max(1, $phys - 4); $to = [Math]::Min($lines.Count, $phys + 3)
    for ($i = $from; $i -le $to; $i++) {
        $mark = if ($i -eq $phys) { ">>" } else { "  " }
        Write-Host ("{0} {1,5}: {2}" -f $mark, $i, $lines[$i - 1])
    }
}
Write-Host ""
Write-Host "(For cross-module resolution errors VB sometimes blames a nearby statement"
Write-Host " or proc header, so glance around >> too. Odd error on valid code: bisect.)"
exit 1
