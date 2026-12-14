# run_all.ps1 - compile the VB6 harness and record every result to expected_output.txt
# Run from an ELEVATED PowerShell if VB6.EXE is flagged "run as administrator" on this machine.
# cdlltest.dll must already be built (build.bat) and sit next to this script.
#
#   powershell -ExecutionPolicy Bypass -File run_all.ps1
#
$ErrorActionPreference = 'Continue'
$here = Split-Path -Parent $MyInvocation.MyCommand.Path
Set-Location $here
$vbmake = Join-Path $here '..\tools\vbmake.ps1'
if (-not (Test-Path $vbmake)) { Write-Host 'tools\vbmake.ps1 not found - run this from inside vbai_compile_help\c_dll_harness'; exit 1 }

if (-not (Test-Path "$here\cdlltest.dll")) { Write-Host 'cdlltest.dll missing - run build.bat first'; exit 1 }
if (Test-Path "$here\dlltest.exe") { Remove-Item "$here\dlltest.exe" -Force }

& powershell -NoProfile -ExecutionPolicy Bypass -File $vbmake "$here\dlltest.vbp" $here
if (-not (Test-Path "$here\dlltest.exe")) { Write-Host 'BUILD FAILED'; exit 1 }

$out = New-Object System.Collections.Generic.List[string]
foreach ($mode in @('', 'leaks', 'cdecl', 'crash')) {
    $out.Add("######## dlltest.exe $mode")
    $res = & "$here\dlltest.exe" $mode 2>&1 | Out-String
    $out.Add($res.TrimEnd())
    $out.Add("(exit code $LASTEXITCODE)")
    $out.Add('')
}
$text = $out -join "`r`n"
[IO.File]::WriteAllText("$here\expected_output.txt", $text, [Text.Encoding]::GetEncoding(1252))
$text
