# clone_exp.ps1 - build TestHost with each FL_CLONE variant (+ FL_PROFILE) and time a broad filter
param([int]$Rows = 20000, [int[]]$Modes = @(0,1,2,3))
$mk = "C:\Users\home\Desktop\vbai_compile_help\tools\vbmake.ps1"
. "$PSScriptRoot\fl.ps1"
foreach ($m in $Modes) {
    Stop-FL
    $b = powershell -ExecutionPolicy Bypass -File $mk "$PSScriptRoot\TestHost.vbp" $PSScriptRoot -Define "FL_PROFILE=1:FL_CLONE=$m" | Select-Object -Last 1
    if ($b -notmatch 'BUILD OK') { "mode $m build failed: $b"; continue }
    Start-FL | Out-Null
    drv Load $Rows | Out-Null; drv Profile | Out-Null; drv SetFilterColumn 1 | Out-Null
    $best = 1e9; $prof = ""
    foreach ($i in 1..3) {
        drv SetFilter "" | Out-Null; drv SetFilter "item" | Out-Null
        $ms = drv LastFilterMs; $p = drv Profile
        if ($ms -lt $best) { $best = $ms; $prof = $p }
    }
    $row = ((drv Dump 1) -split "`r`n")[2]
    "mode {0}: best pass {1:N0} ms | {2} | visible={3} | {4}" -f $m, $best, $prof, (drv VisibleCount), $row
}
Stop-FL
