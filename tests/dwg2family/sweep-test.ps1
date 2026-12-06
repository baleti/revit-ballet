param([int]$Port=23717,[int]$Year=2025)
$d="C:\ci\dwg2family\sweep"; New-Item -ItemType Directory -Force $d | Out-Null; Remove-Item "$d\*" -Force -EA 0
"x" | Set-Content "$d\~dwg2fam-old00001.rfa"; (Get-Item "$d\~dwg2fam-old00001.rfa").LastWriteTime=(Get-Date).AddDays(-3)
"x" | Set-Content "$d\~dwg2fam-new00002.rfa"
"x" | Set-Content "$d\~other-old.rfa"; (Get-Item "$d\~other-old.rfa").LastWriteTime=(Get-Date).AddDays(-3)
"x" | Set-Content "$d\mine.txt"; (Get-Item "$d\mine.txt").LastWriteTime=(Get-Date).AddDays(-3)
& powershell -NoProfile -ExecutionPolicy Bypass -File C:\ci\dwg2family\inv.ps1 -Dwg C:\ci\dwg2family\syn.dxf -Rfa "$d\s.rfa" -Port $Port -Year $Year | Out-Null; Start-Sleep 8
if(-not (Test-Path "$d\~dwg2fam-old00001.rfa")){"PASS stale temp swept"}else{"FAIL stale temp kept"}
if(Test-Path "$d\~dwg2fam-new00002.rfa"){"PASS fresh temp kept"}else{"FAIL fresh temp deleted"}
if(Test-Path "$d\~other-old.rfa"){"PASS foreign ~ file kept"}else{"FAIL foreign file deleted"}
if(Test-Path "$d\mine.txt"){"PASS unrelated file kept"}else{"FAIL unrelated file deleted"}
if(Test-Path "$d\s.rfa"){"PASS output written"}else{"FAIL no output"}
