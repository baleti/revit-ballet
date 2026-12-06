param([int]$Port=23717,[int]$Year=2025)
# New ValidateOutput refusals: a reserved device name and an existing folder named like a family are refused, nothing is written
$ErrorActionPreference="Continue"; $inv="C:\ci\dwg2family\inv.ps1"; $d="C:\ci\dwg2family\vt"; Remove-Item $d -Recurse -Force -EA 0; New-Item -ItemType Directory $d | Out-Null
New-Item -ItemType Directory "$d\folder.rfa" | Out-Null
$rt="$env:APPDATA\revit-ballet\runtime"
function Run($rfa){ & powershell -NoProfile -ExecutionPolicy Bypass -File $inv -Dwg C:/ci/dwg2family/syn.dxf -Rfa $rfa -Port $Port -Year $Year | Out-Null
  for($i=0;$i -lt 60;$i++){ Start-Sleep 2; $f="$rt\dwg2family.result.$Year.txt"; if(Test-Path $f){ return (Get-Content $f -Raw) } }; "" }
$r=Run "$d\CON.rfa";    if($r -match "reserved"){"PASS device name refused"}else{"FAIL device name: $r"}
$r=Run "$d\folder.rfa"; if($r -match "existing folder"){"PASS folder refused"}else{"FAIL folder: $r"}
$left=@(Get-ChildItem $d -Force | ? { $_.Name -ne "folder.rfa" }).Count
if($left -eq 0){"PASS nothing written"}else{"FAIL files written: $left"}
