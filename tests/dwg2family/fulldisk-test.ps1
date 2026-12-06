param([int]$Port=23717,[int]$Year=2025)
$d="C:\ci\dwg2family"; $rt="$env:APPDATA\revit-ballet\runtime"
function Run($dwg,$out){ & powershell -NoProfile -ExecutionPolicy Bypass -File $d\inv.ps1 -Dwg $dwg -Rfa $out -Port $Port -Year $Year | Out-Null; for($i=0;$i -lt 120 -and -not (Test-Path "$rt\dwg2family.result.txt");$i++){Start-Sleep 2}; Start-Sleep 1; (Get-Content "$rt\dwg2family.result.txt" -Raw -EA 0) }
if(-not (Test-Path T:\)){ "SKIP no T: volume"; exit }
Remove-Item T:\* -Recurse -Force -EA 0
$r=Run "$d\syn.dxf" "T:\good.rfa"; if(($r -notmatch "ERROR") -and (Test-Path T:\good.rfa)){"PASS write to small volume while space is free"}else{"FAIL baseline write: $r"}
$h0=(Get-FileHash T:\good.rfa).Hash
$free=(Get-PSDrive T).Free; $fill=$free-60KB
$fs=[IO.File]::Create("T:\filler.bin"); $fs.SetLength($fill); $fs.Close()
"free after filler: " + (Get-PSDrive T).Free
$r=Run "$d\syn.dxf" "T:\good.rfa"; if($r -match "ERROR"){"PASS overwrite on full disk errors: " + (($r -replace ".*ERROR=","").Trim())}else{"FAIL overwrite on full disk accepted"}
if((Get-FileHash T:\good.rfa).Hash -eq $h0){"PASS existing target byte-identical after full-disk failure"}else{"FAIL target changed"}
$r=Run "$d\syn.dxf" "T:\new.rfa"; if(($r -match "ERROR") -and -not (Test-Path T:\new.rfa)){"PASS new file on full disk: error, no file"}else{"FAIL new file on full disk"}
if(@(Get-ChildItem T:\ -Filter "~dwg2fam-*" -Force).Count -eq 0){"PASS no temp left on the full disk"}else{"FAIL temp left on full disk"}
