param([int]$Port=23717,[int]$Year=2025)
$d="C:\ci\dwg2family"; $rt="$env:APPDATA\revit-ballet\runtime"
function Run($dwg,$out){ & powershell -NoProfile -ExecutionPolicy Bypass -File $d\inv.ps1 -Dwg $dwg -Rfa $out -Port $Port -Year $Year | Out-Null; Start-Sleep 8; (Get-Content "$rt\dwg2family.result.txt" -Raw) }
# 71 locked source
Copy-Item $d\syn.dxf $d\locked.dxf -Force
$fs=[IO.File]::Open("$d\locked.dxf",'Open','Read','None')
$r=Run "$d\locked.dxf" "$d\o-locked.rfa"
$fs.Close()
if(($r -match "ERROR") -and -not (Test-Path "$d\o-locked.rfa")){"PASS locked source: clean error, no rfa"}else{"FAIL locked source: " + $r.Substring(0,[Math]::Min(200,$r.Length))}
# 72 long output path
$deep=$d+"\long"; 1..14 | % { $deep += "\segment-number-$_-abcdefghij" }
$r=Run "$d\syn.dxf" "$deep\x.rfa"
"pathlen=$($deep.Length+6)"
if($r -match "ERROR"){ if(@(Get-ChildItem $d -Filter "~dwg2fam-*").Count -eq 0){"PASS long path: clean error, no temp: " + ($r -replace ".*ERROR=","")} else {"FAIL temp left"} } elseif(Test-Path -LiteralPath "\\?\$deep\x.rfa"){"PASS long path: written"} else {"FAIL long path: no error but no file"}
if(@(Get-ChildItem $d -Filter "~dwg2fam-*").Count -eq 0){"PASS no temp files left"}else{"FAIL temp left"}
