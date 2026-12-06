$d="C:\ci\dwg2family"; $t="$d\crash-target.rfa"
Copy-Item $d\out.rfa $t -Force; $h0=(Get-FileHash $t).Hash
& powershell -NoProfile -ExecutionPolicy Bypass -File $d\inv.ps1 -Dwg "$d\p10000.dxf" -Rfa $t | Out-Null
Start-Sleep 60
Get-Process Revit | ? { $_.Path -like "*Revit 2025*" } | Stop-Process -Force
Start-Sleep 3
"target identical: " + ((Get-FileHash $t).Hash -eq $h0)
"temp files: " + (@(Get-ChildItem $d -Filter "~dwg2fam-*").Count)
"bak files: " + (@(Get-ChildItem $d -Filter "crash-target.rfa.bak").Count)
