# ab.ps1 - A/B differential: run the same filters through the old engine (TestHost_old.exe,
# built from commit f0b31dd) and the current one (TestHost.exe) on identical data, diff the
# visible rows. Also checks hand-written expectations for the new ^ anchor.
#   powershell -ExecutionPolicy Bypass -File ab.ps1 [-Rows 1000] [-NewOnly]
param([int]$Rows = 1000, [switch]$NewOnly)

. "$PSScriptRoot\fl.ps1"

# col, filter, note. note "new" = new syntax, old engine expected to differ
$cases = @(
    @(1,"item 0001",""), @(1,"item",""), @(1,"zzz",""), @(1,"ITEM 00012","case"),
    @(1,"item 0001,item 0002",""), @(1,"item 0001&5",""), @(1,"-item 000",""),
    @(1,"-item 0001,item 0002",""),
    @(2,"taco",""), @(2,"taco,red",""), @(2,"taco&red",""), @(2,"-taco",""), @(2,"-taco,red",""),
    @(2,"e",""), @(2,"red lv","space"), @(2,"taco,","trailing comma"),
    @(3,">50000",""), @(3,"<1000",""), @(3,"=7341",""), @(3,"!7341",""), @(3,">abc",""),
    @(4,">0x100",""),
    @(4,">FFFF",""), @(4,"<8000",""),
    @(4,">abc",""),
    @(5,"/d",""), @(5,"bold",""), @(5,"selected",""),
    @(1,">","lone op"), @(1,"-","lone minus"),
    @(1,"^item 0001","new"), @(2,"^taco","new"), @(2,"^taco,^red","new"), @(2,"^taco&red","new"),
    @(2,"-^taco","new"), @(1,"^","new"), @(2,",","new: separators only")
)

function RunAll([string]$exe) {
    $script:FLExe = Join-Path $PSScriptRoot $exe
    Start-FL -Fresh | Out-Null
    drv Load $Rows 7 | Out-Null
    $res = @{}
    foreach ($c in $cases) {
        drv SetFilter "" | Out-Null
        drv SetFilterColumn $c[0] | Out-Null
        $ms = drv SetFilter $c[1]
        $names = drv Column 1
        $res["$($c[0])|$($c[1])"] = [pscustomobject]@{ count = (drv VisibleCount); names = $names; pass = (drv LastFilterMs); total = $ms }
    }
    Stop-FL | Out-Null
    return $res
}

$new = RunAll "TestHost.exe"
if (-not $NewOnly) { $old = RunAll "TestHost_old.exe" }

$bad = 0
"{0,-4} {1,-22} {2,7} {3,7} {4,10} {5,10}  {6}" -f "col","filter","old","new","old ms","new ms","result"
foreach ($c in $cases) {
    $k = "$($c[0])|$($c[1])"; $n = $new[$k]
    if ($NewOnly) { "{0,-4} {1,-22} {2,7} {3,7} {4,10} {5,10:N1}" -f $c[0],$c[1],"",$n.count,"",$n.pass; continue }
    $o = $old[$k]
    $same = ($o.count -eq $n.count) -and ($o.names -eq $n.names)
    $r = if ($same) { "same" } elseif ($c[2]) { "DIFF (expected: $($c[2]))" } else { $bad++; "DIFF  <-- unexpected" }
    "{0,-4} {1,-22} {2,7} {3,7} {4,10:N1} {5,10:N1}  {6}" -f $c[0],$c[1],$o.count,$n.count,$o.pass,$n.pass,$r
}

# hand checks for the anchor, on known rows
$script:FLExe = Join-Path $PSScriptRoot "TestHost.exe"
Start-FL -Fresh | Out-Null
drv SetHeaders "name,desc" | Out-Null
"apple pie,x","pineapple,x","Apple,x","grape apple,x","banana,x" | % { drv AddRow $_ | Out-Null }
$checks = @(
    @("^apple", "apple pie|Apple"), @("apple", "apple pie|pineapple|Apple|grape apple"),
    @("^apple,^ban", "apple pie|Apple|banana"), @("^grape&apple", "grape apple"),
    @("-^apple", "pineapple|grape apple|banana"), @("^", "apple pie|pineapple|Apple|grape apple|banana"),
    @("^pine,ban", "pineapple|banana")
)
foreach ($c in $checks) {
    drv SetFilter "" | Out-Null; drv SetFilter $c[0] | Out-Null
    $got = ((drv Column 1) -split "`r`n" | ? { $_ }) -join "|"
    if ($got -ceq $c[1]) { "PASS  {0,-14} -> {1}" -f $c[0], $got } else { $bad++; "FAIL  {0,-14} got [{1}] want [{2}]" -f $c[0], $got, $c[1] }
}
Stop-FL
""
if ($bad) { "RESULT=FAIL ($bad)" } else { "RESULT=OK" }
