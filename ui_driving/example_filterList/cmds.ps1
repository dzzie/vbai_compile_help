# cmds.ps1 - checks the filter textbox /commands, totals, LoadRecordset, and that Automation
# suppresses popups. powershell -ExecutionPolicy Bypass -File cmds.ps1
. "$PSScriptRoot\fl.ps1"
Start-FL -Fresh | Out-Null
$bad = 0
function Check($name, $got, $want) {
    if ("$got" -ceq "$want") { "PASS  $name" } else { $script:bad++; "FAIL  $name`n      got  [$got]`n      want [$want]" }
}
function Dialogs { @((Get-FLTitles) -split "`r?`n" | ? { $_ -eq "TestHost" }).Count }  # ThunderRT6Main + any MsgBox
$baseDialogs = Dialogs

drv Load 1000 7 | Out-Null
$nums = (drv Column 3) -split "`r`n" | ? { $_ } | % { [double]$_ }
$sum = ($nums | Measure-Object -Sum).Sum
$hx = " (0x{0:X})" -f [int64]$sum
Check "/t num (IncludeHex off by default)" (drv Command "/t num")  "Total for num = $sum"
drv SetIncludeHex $true | Out-Null
Check "/t num IncludeHex"   (drv Command "/t num")  "Total for num = $sum$hx"
Check "/t 3 IncludeHex"     (drv Command "/t 3")    "Total for num = $sum$hx"
$avg = [math]::Round($sum / $nums.Count, 2)
Check "/a num"        (drv Command "/a num")  "Average for num = $avg  ($($nums.Count) values)"
Check "filter cleared after cmd" (drv FilterText) ""
Check "/t name (text col)" (drv Command "/t name") "Total for name = 0 (0x0)`r`n`r`n1000 non numeric value(s) skipped"

drv Command "/c desc" | Out-Null
Check "/c desc -> clipboard" ((Get-Clipboard -Raw).TrimEnd("`r","`n")) ((drv Column 2).TrimEnd("`r","`n"))
Check "/c message"    (drv LastMessage) "Copied column desc"

# empty / junk cells: old code re-added the previous row value for blanks and junk
drv ClearAll | Out-Null
drv SetHeaders "name,x,v" | Out-Null
"a,,5", "b,,", "c,,junk", "d,,7" | % { drv AddRow $_ | Out-Null }
drv SetIncludeHex $false | Out-Null
Check "/t v with blanks+junk" (drv Command "/t v") "Total for v = 12`r`n`r`n1 non numeric value(s) skipped"
Check "/a v"                  (drv Command "/a v") "Average for v = 6  (2 values)`r`n`r`n1 non numeric value(s) skipped"

# column switch fallthrough: /abc used to be parsed as /a + hex 'bc' (=188)
drv ClearAll | Out-Null
drv SetHeaders "name,abc,tail" | Out-Null
drv AddRow "r1,x,1" | Out-Null
$before = drv LastMessage
drv TypeText "/abc" $true | Out-Null
Check "/abc switches filter column" (drv GetFilterColumn) 2
Check "/abc produced no message"    (drv LastMessage) $before
drv TypeText "/3" $true | Out-Null
Check "/3 switches filter column"   (drv GetFilterColumn) 3
drv TypeText "/t 99" $true | Out-Null
Check "/t 99 (bad col) no total"    (drv LastMessage) $before

# LoadRecordset used to loop one past the last field
Check "LoadRecordset rows" (drv LoadRs 3) 3
Check "LoadRecordset headers" (drv Headers) "name *|id|"

# ---- ported from the vbdec fork ----
drv ClearAll | Out-Null
drv SetHeaders "name,val,note" "1000,800,800" | Out-Null
"a,1,x", "b,,y", "c,3,", "d,,z" | % { drv AddRow $_ | Out-Null }
drv SetFilterColumn 2 | Out-Null
drv SetFilter "--" | Out-Null
Check "-- finds empty cells"   ((drv Column 1) -replace "`r`n","|") "b|d"
Check "GetLineContents filtered row" (drv LineContents 2 ",") "d,,z,"
drv SetFilter "" | Out-Null
Check "GetLineContents main row"     (drv LineContents 3) "c`t3`t`t"
Check "GetHeadersText"               (drv HeadersText "|") "name|val *|note|"
Check "SetColumnHeaders stretches last column" ([int](drv LastColWidth) -gt 800) "True"

# ---- ported from the sysanalyzer fork: padded GetAllElements ----
drv ClearAll | Out-Null
drv SetFilterColumn 1 | Out-Null
drv SetHeaders "name,val" | Out-Null
"a,1", "bbbb,22" | % { drv AddRow $_ | Out-Null }
$T = "`t"; $NL = "`r`n"; $dash = "-" * 50
# header "name *" (6) -> col0 width 8, "val" (3) -> col1 width 5
$wantPad = "name *  $T" + "val  $T$NL$dash$NL" + "a       $T" + "1    $T$NL" + "bbbb    $T" + "22   $T"
Check "GetAllElements() pads by default" (drv ElementsDefault) $wantPad
Check "GetAllElements autoPad:=False is plain tsv" (drv Elements $false $true $false) ("name *$T" + "val$T$NL$dash$NL" + "a$T" + "1$T$NL" + "bbbb$T" + "22$T")
Check "GetAllElements incHeader:=False" (drv Elements $false $false $true) ("a     $T" + "1   $T$NL" + "bbbb  $T" + "22  $T")
drv SetMultiSelect $true | Out-Null
drv SelectRows "2" | Out-Null
Check "GetAllElements selectedOnly pads on selection" (drv Elements $true $false $true) ("bbbb  $T" + "22  $T")

Check "no modal dialogs under Automation" (Dialogs) $baseDialogs
Stop-FL
""
if ($bad) { "RESULT=FAIL ($bad)" } else { "RESULT=OK" }
