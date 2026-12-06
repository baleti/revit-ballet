$d="C:\ci\dwg2family"; $t="$d\conc.rfa"; Remove-Item "$t*" -Force -EA 0
$a=Start-Process powershell -ArgumentList "-NoProfile -ExecutionPolicy Bypass -File $d\inv.ps1 -Dwg $d\syn2.dxf -Rfa $t -Port 23717 -Year 2025" -PassThru -WindowStyle Hidden
$b=Start-Process powershell -ArgumentList "-NoProfile -ExecutionPolicy Bypass -File $d\inv.ps1 -Dwg $d\syn2.dxf -Rfa $t -Port 23718 -Year 2026" -PassThru -WindowStyle Hidden
Wait-Process -Id $a.Id,$b.Id -Timeout 60; Start-Sleep 15
$rt="$env:APPDATA\revit-ballet\runtime"
"result 2025: " + ((Get-Content "$rt\dwg2family.result.2025.txt" -Raw) -replace "readback.*","").Substring(0,120)
"result 2026: " + ((Get-Content "$rt\dwg2family.result.2026.txt" -Raw) -replace "readback.*","").Substring(0,120)
"target exists: " + (Test-Path $t)
"size: " + (Get-Item $t).Length
"bak exists: " + (Test-Path "$t.bak")
"temp files: " + @(Get-ChildItem $d -Filter "~dwg2fam-*").Count
