. "$PSScriptRoot\fl.ps1"
Start-FL -Fresh | Out-Null
function WS { [math]::Round((Get-Process TestHost).WorkingSet64/1MB) }
function Step($name, [scriptblock]$sb) {
    $t = [Diagnostics.Stopwatch]::StartNew()
    $r = & $sb
    "{0,-28} call={1,9:N1}ms  pass={2,9:N1}ms  visible={3,6}  WS={4}MB" -f $name, $t.Elapsed.TotalMilliseconds, (drv LastFilterMs), (drv VisibleCount), (WS)
}
$n = [int]$args[0]; if (-not $n) { $n = 10000 }
"rows=$n"
Step "load batched"       { drv Load $n 1 $true }
Step "load unbatched"     { drv Load $n 1 $false }
drv SetFilterColumn 1
Step "narrow 'item 0001'" { drv SetFilter "item 0001" }
Step "clear"              { drv SetFilter "" }
Step "broad 'item'"       { drv SetFilter "item" }
Step "clear"              { drv SetFilter "" }
drv SetFilterColumn 2
Step "csv 'taco,red'"     { drv SetFilter "taco,red" }
Step "clear"              { drv SetFilter "" }
Step "allOf 'taco&red'"   { drv SetFilter "taco&red" }
Step "clear"              { drv SetFilter "" }
drv SetFilterColumn 3
Step "numeric '>50000'"   { drv SetFilter ">50000" }
Step "clear"              { drv SetFilter "" }
drv SetFilterColumn 5
Step "distinct '/d'"      { drv SetFilter "/d" }
Step "clear"              { drv SetFilter "" }
drv SetFilterColumn 2
Step "typed 'taco'"       { drv TypeText "taco" }
Step "sort col2 filtered" { drv Sort 2 }
Step "clear"              { drv SetFilter "" }
Step "sort col2 full"     { drv Sort 2 }
drv SetFilterColumn 1
Step "none 'zzz' (worst)" { drv SetFilter "zzz" }
Stop-FL
