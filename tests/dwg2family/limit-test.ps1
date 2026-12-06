param([int]$Port=23717,[int]$Year=2025)
$d="C:\ci\dwg2family"; $rt="$env:APPDATA\revit-ballet\runtime"; $t="$d\limit.rfa"; Remove-Item "$t*" -Force -EA 0
function Run($max){ if($max){ & powershell -NoProfile -ExecutionPolicy Bypass -File $d\inv.ps1 -Dwg "$d\p1000.dxf" -Rfa $t -Port $Port -Year $Year -MaxCurves $max | Out-Null } else { & powershell -NoProfile -ExecutionPolicy Bypass -File $d\inv.ps1 -Dwg "$d\p1000.dxf" -Rfa $t -Port $Port -Year $Year | Out-Null }; for($i=0;$i -lt 60 -and -not (Test-Path "$rt\dwg2family.result.txt");$i++){Start-Sleep 2}; Start-Sleep 1; Get-Content "$rt\dwg2family.result.txt" -Raw -EA 0 }
$r=Run 100; if(($r -match "limit is 100") -and -not (Test-Path $t)){"PASS over-limit drawing refused before any build, no file"}else{"FAIL over-limit: " + $r.Substring(0,[Math]::Min(200,$r.Length))}
$r=Run 0; if(($r -notmatch "ERROR") -and (Test-Path $t)){"PASS under the limit converts (curves=" + ([regex]::Match($r,"curves=(\d+)").Groups[1].Value) + ")"}else{"FAIL under limit: $r"}
# filled-region limit: 300 solid hatches with maxfaces=100 are refused, nothing written
$t2="$d\lim-faces.rfa"; Remove-Item $t2 -EA 0; Remove-Item "$rt\dwg2family.result.$Year.txt" -EA 0
& powershell -NoProfile -ExecutionPolicy Bypass -File $d\inv.ps1 -Dwg "$d\e-hatches300.dxf" -Rfa $t2 -Port $Port -Year $Year -MaxFaces 100 | Out-Null
for($i=0;$i -lt 90 -and -not (Test-Path "$rt\dwg2family.result.$Year.txt");$i++){ Start-Sleep 2 }
$r=Get-Content "$rt\dwg2family.result.$Year.txt" -Raw -EA 0
if(($r -match "filled areas") -and -not (Test-Path $t2)){"PASS filled-region limit refuses and writes nothing"}else{"FAIL filled-region limit: $r"}
