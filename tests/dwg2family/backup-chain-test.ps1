param([int]$Port=23717,[int]$Year=2025)
$d="C:\ci\dwg2family"; $rt="$env:APPDATA\revit-ballet\runtime"; $t="$d\chain.rfa"
function Run($dxf){ Remove-Item "$rt\dwg2family.result.txt" -EA 0; & powershell -NoProfile -ExecutionPolicy Bypass -File $d\inv.ps1 -Dwg "$d\$dxf" -Rfa $t -Port $Port -Year $Year | Out-Null; for($i=0;$i -lt 120 -and -not (Test-Path "$rt\dwg2family.result.txt");$i++){Start-Sleep 2}; Start-Sleep 1; Get-Content "$rt\dwg2family.result.txt" -Raw -EA 0 }
function Hash($f){ (Get-FileHash $f -Algorithm SHA256).Hash }
Remove-Item "$t*" -Force -EA 0
$h=@()
foreach($dxf in "syn.dxf","syn2.dxf","e-names.dxf","e-metres.dxf"){ $r=Run $dxf; if($r -match "ERROR"){"FAIL run $dxf : $r"}; $h += (Hash $t) }
# after 4 runs: current = run4, .bak = run3, .bak.1 = run2, .bak.2 = run1
if((Hash $t) -eq $h[3]){"PASS current is the 4th output"}else{"FAIL current"}
if((Test-Path "$t.bak") -and (Hash "$t.bak") -eq $h[2]){"PASS .bak = 3rd output"}else{"FAIL .bak"}
if((Test-Path "$t.bak.1") -and (Hash "$t.bak.1") -eq $h[1]){"PASS .bak.1 = 2nd output"}else{"FAIL .bak.1"}
if((Test-Path "$t.bak.2") -and (Hash "$t.bak.2") -eq $h[0]){"PASS .bak.2 = 1st (original) output"}else{"FAIL .bak.2"}
$r=Run "syn.dxf"   # 5th run drops the oldest
if((Test-Path "$t.bak.2") -and (Hash "$t.bak.2") -eq $h[1] -and -not (Test-Path "$t.bak.3")){"PASS oldest generation dropped, no .bak.3"}else{"FAIL rotation after 5th run"}
