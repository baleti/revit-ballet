# Output on a UNC path (loopback admin share): first write, overwrite with backups, no leftovers.
param([int]$Port=23717,[int]$Year=2025)
$d="C:\ci\dwg2family"; $rt="$env:APPDATA\revit-ballet\runtime"
$unc="\\localhost\c$\ci\unc"; New-Item -ItemType Directory -Force $unc -EA SilentlyContinue | Out-Null
if(-not (Test-Path $unc)){ "SKIP no loopback share"; exit }
Remove-Item "$unc\*" -Force -EA 0
function Run($dxf,$out){ & powershell -NoProfile -ExecutionPolicy Bypass -File $d\inv.ps1 -Dwg "$d\$dxf" -Rfa $out -Port $Port -Year $Year | Out-Null; for($i=0;$i -lt 120 -and -not (Test-Path "$rt\dwg2family.result.txt");$i++){Start-Sleep 2}; Start-Sleep 1; Get-Content "$rt\dwg2family.result.txt" -Raw -EA 0 }
function Hash($f){ (Get-FileHash $f -Algorithm SHA256).Hash }
$t="$unc\u.rfa"
$r=Run "syn.dxf" $t; if(($r -notmatch "ERROR") -and (Test-Path $t)){"PASS first write to UNC"}else{"FAIL first write: $r"}
$h1=Hash $t
$r=Run "syn2.dxf" $t; if(($r -notmatch "ERROR") -and ((Hash $t) -ne $h1)){"PASS overwrite on UNC"}else{"FAIL overwrite: $r"}
if((Test-Path "$t.bak") -and (Hash "$t.bak") -eq $h1){"PASS .bak on UNC equals the previous file"}else{"FAIL .bak on UNC"}
$r=Run "syn.dxf" $t; if((Test-Path "$t.bak.1")){"PASS second backup generation on UNC"}else{"FAIL .bak.1 on UNC"}
if(@(Get-ChildItem $unc -Filter "~dwg2fam-*" -Force).Count -eq 0){"PASS no temp files left on UNC"}else{"FAIL temp left on UNC"}
$r=Run "no-such.dxf" $t; $h3=Hash $t; if($r -match "ERROR"){"PASS bad input on UNC errors"}else{"FAIL bad input accepted"}
