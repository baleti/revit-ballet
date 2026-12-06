param([int]$Port=23717,[int]$Year=2025)
$d="C:\ci\dwg2family"; $t="$d\verify.rfa"; $rt="$env:APPDATA\revit-ballet\runtime"
Remove-Item "$t*" -Force -EA 0
"x" | Set-Content "$rt\dwg2family.testfaults"
& powershell -NoProfile -ExecutionPolicy Bypass -File $d\inv.ps1 -Dwg $d\syn.dxf -Rfa $t -Port $Port -Year $Year | Out-Null; Start-Sleep 8
$h0=(Get-FileHash $t).Hash
& powershell -NoProfile -ExecutionPolicy Bypass -File $d\inv.ps1 -Dwg $d\syn.dxf -Rfa $t -Port $Port -Year $Year -Fault count | Out-Null; Start-Sleep 8
$r=Get-Content "$rt\dwg2family.result.txt" -Raw
if($r -match "does not match the run"){"PASS mismatch refused"}else{"FAIL mismatch accepted: $r"}
if((Get-FileHash $t).Hash -eq $h0){"PASS target untouched"}else{"FAIL target changed"}
if(@(Get-ChildItem $d -Filter "~dwg2fam-*").Count -eq 0 -and -not (Test-Path "$t.bak")){"PASS no temp, no bak"}else{"FAIL leftovers"}

# Revit error inside the build transaction: quiet rollback, file refused, no dialog
$h1=(Get-FileHash $t).Hash
& powershell -NoProfile -ExecutionPolicy Bypass -File $d\inv.ps1 -Dwg $d\syn.dxf -Rfa $t -Port $Port -Year $Year -Fault error | Out-Null; Start-Sleep 9
$r=Get-Content "$rt\dwg2family.result.txt" -Raw
if($r -match "does not match the run|ERROR"){"PASS revit error refused: " + ($r -replace "readback.*","").Substring(0,[Math]::Min(160,$r.Length))}else{"FAIL revit error accepted: $r"}
if((Get-FileHash $t).Hash -eq $h1){"PASS target untouched after revit error"}else{"FAIL target changed after revit error"}

Remove-Item "$rt\dwg2family.testfaults" -Force -EA 0
