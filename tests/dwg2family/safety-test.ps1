# Guest-side safety checks for the in-place .rfa write. Prints PASS/FAIL lines.
param([int]$Port=23717,[int]$Year=2025)
$d="C:\ci\dwg2family"; $rfa="$d\safe.rfa"; $rt="$env:APPDATA\revit-ballet\runtime"
function Run($dwg,$out){ & powershell -NoProfile -ExecutionPolicy Bypass -File $d\inv.ps1 -Dwg $dwg -Rfa $out -Port $Port -Year $Year | Out-Null; Start-Sleep 9; (Get-Content "$rt\dwg2family.result.txt" -Raw) }
function Hash($f){ (Get-FileHash $f -Algorithm SHA256).Hash }
Remove-Item "$rfa*" -Force -EA 0
$r=Run "$d\syn.dxf" $rfa; if($r -match "ERROR"){"FAIL first write: $r"}else{"PASS first write"}
$h0=Hash $rfa
$r=Run "$d\syn.dxf" $rfa; if($r -match "ERROR"){"FAIL overwrite: $r"}else{"PASS overwrite"}
if((Test-Path "$rfa.bak") -and (Hash "$rfa.bak") -eq $h0){"PASS .bak equals previous bytes"}else{"FAIL .bak missing or differs"}
$h1=Hash $rfa
$r=Run "$d\missing.dxf" $rfa; if($r -match "ERROR"){"PASS bad input reports error"}else{"FAIL bad input accepted: $r"}
if((Hash $rfa) -eq $h1){"PASS target untouched after failed run"}else{"FAIL target changed after failed run"}
Set-ItemProperty $rfa IsReadOnly $true
$r=Run "$d\syn.dxf" $rfa; if($r -match "ERROR"){"PASS read-only target reports error"}else{"FAIL read-only target overwritten silently: $r"}
if((Hash $rfa) -eq $h1){"PASS read-only target untouched"}else{"FAIL read-only target changed"}
Set-ItemProperty $rfa IsReadOnly $false
if(@(Get-ChildItem $d -Filter "~dwg2fam-*").Count -eq 0){"PASS no temp files left"}else{"FAIL temp files left"}
