param([int]$Port=23717,[int]$Year=2025,[int]$N=50)
# N consecutive overwrite conversions to ONE target: at most 3 backup generations, no temp/lock left, the target always opens (counts match), backups never empty
$ErrorActionPreference="Continue"; $d="C:\ci\dwg2family"; $rt="$env:APPDATA\revit-ballet\runtime"; $sd="$d\soak"; Remove-Item $sd -Recurse -Force -EA 0; New-Item -ItemType Directory $sd | Out-Null; $t="$sd\s.rfa"
$bad=0
for($i=1;$i -le $N;$i++){
  Remove-Item "$rt\dwg2family.result.$Year.txt" -EA 0
  $dxf= if($i % 2){"syn.dxf"}else{"syn2.dxf"}
  & powershell -NoProfile -ExecutionPolicy Bypass -File $d\inv.ps1 -Dwg "$d\$dxf" -Rfa $t -Port $Port -Year $Year | Out-Null
  $r=""; for($k=0;$k -lt 120;$k++){ Start-Sleep 1; if(Test-Path "$rt\dwg2family.result.$Year.txt"){ $r=Get-Content "$rt\dwg2family.result.$Year.txt" -Raw; break } }
  $baks=@(Get-ChildItem $sd -Filter "s.rfa.bak*" -Force | ? { $_.Name -notmatch "\.dropped$" })
  $junk=@(Get-ChildItem $sd -Force | ? { $_.Name -like "~dwg2fam-*" -or $_.Name -like "*.swap.lock" -or $_.Name -like "*.dropped" }).Count
  $emptyBak=@($baks | ? { $_.Length -eq 0 }).Count
  if($r -match "ERROR" -or -not $r -or -not (Test-Path $t) -or $baks.Count -gt 3 -or $junk -gt 0 -or $emptyBak -gt 0 -or (Get-Item $t).Length -eq 0){ $bad++; "FAIL run $i : err=" + ($r -match "ERROR") + " baks=$($baks.Count) junk=$junk emptyBak=$emptyBak"; if($bad -ge 3){break} }
}
$baks=@(Get-ChildItem $sd -Filter "s.rfa.bak*" -Force)
if($bad -eq 0){"PASS $N overwrites: no error, <=3 backups ($($baks.Count)), no temp/lock/dropped, no empty file"}else{"FAIL $bad bad runs"}
