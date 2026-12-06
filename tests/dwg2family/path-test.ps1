param([int]$Port=23717,[int]$Year=2025)
$d="C:\ci\dwg2family"; $rt="$env:APPDATA\revit-ballet\runtime"
$name="t"+[char]0x00E9+"st-"+[char]0x00E4+[char]0x65E5+[char]0x672C+" family.rfa"
$deep=Join-Path $d ("deep\"+("segment-name-0123456789\"*8)); New-Item -ItemType Directory -Force $deep | Out-Null
$out=Join-Path $deep $name
"pathlen=$($out.Length)"
& powershell -NoProfile -ExecutionPolicy Bypass -File $d\inv.ps1 -Dwg "$d\syn.dxf" -Rfa $out -Port $Port -Year $Year | Out-Null; Start-Sleep 10
$r=Get-Content "$rt\dwg2family.result.txt" -Raw
if($r -notmatch "ERROR" -and (Test-Path -LiteralPath $out)){"PASS unicode+long path"}else{"FAIL unicode+long path: $r"}
