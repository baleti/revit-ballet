param([int]$Port=23717,[int]$Year=2025)
$d="C:\ci\dwg2family"; $rt="$env:APPDATA\revit-ballet\runtime"
function Run($dwg,$out){ & powershell -NoProfile -ExecutionPolicy Bypass -File $d\inv.ps1 -Dwg $dwg -Rfa $out -Port $Port -Year $Year | Out-Null; Start-Sleep 7; (Get-Content "$rt\dwg2family.result.txt" -Raw) }
Copy-Item $d\syn.dxf $d\guard-src.dxf -Force
$h0=(Get-FileHash $d\guard-src.dxf).Hash
$r=Run "$d\guard-src.dxf" "$d\guard-src.dxf"; if($r -match "ERROR=output must be a .rfa"){"PASS refuses non-rfa target (same as source)"}else{"FAIL $r"}
if((Get-FileHash $d\guard-src.dxf).Hash -eq $h0){"PASS source byte-identical"}else{"FAIL source changed"}
$r=Run "$d\guard-src.dxf" "$d\guard-src.txt"; if($r -match "ERROR=output must be a .rfa"){"PASS refuses .txt target"}else{"FAIL $r"}
$r=Run "$d\syn.dxf" "Z:\no\such\drive\x.rfa"; if($r -match "ERROR"){"PASS unwritable/missing drive target errors"}else{"FAIL $r"}
$r=Run "$d\syn.dxf" "$d\nonexist-dir-$(Get-Random)\sub\x.rfa"; if($r -notmatch "ERROR"){"PASS missing subdirectory is created"}else{"FAIL $r"}
