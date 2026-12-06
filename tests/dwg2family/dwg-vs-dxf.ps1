param([int]$Port=23717,[int]$Year=2023)
$d="C:\ci\dwg2family"; $rt="$env:APPDATA\revit-ballet\runtime"
function Run($f,$o){ & powershell -NoProfile -ExecutionPolicy Bypass -File $d\inv.ps1 -Dwg "$d\$f" -Rfa "$d\$o" -Port $Port -Year $Year | Out-Null; for($i=0;$i -lt 120 -and -not (Test-Path "$rt\dwg2family.result.txt");$i++){Start-Sleep 2}; Start-Sleep 1; $r=Get-Content "$rt\dwg2family.result.txt" -Raw -EA 0; if($r){ ($r -replace "rfa=\S+","" -replace "timing=.*","" -replace "template=\S+ \S+ \S+","").Trim() } else {"NO RESULT"} }
foreach($n in "e-review","e-override","e-blockhatch2","e-dims","e-attrib","e-blocktext","e-edgehatch","e-mleader","e-layerstate","e-bulgeoverride","e-ellipseoverride","e-lw0","e-cp1252","e-aci"){
  $a=Run "$n.dxf" "cmp-$n-x.rfa"; $b=Run "$n.dwg" "cmp-$n-w.rfa"
  if($a -eq $b -and $a -ne "NO RESULT" -and $a -notmatch "ERROR"){"PASS $n dwg == dxf"}else{"FAIL $n`n dxf: $($a.Substring(0,[Math]::Min(300,$a.Length)))`n dwg: $($b.Substring(0,[Math]::Min(300,$b.Length)))"}
}
