param([int]$Port=23717,[int]$Year=2025)
$d="C:\ci\dwg2family\attr"; $rt="$env:APPDATA\revit-ballet\runtime"; New-Item -ItemType Directory -Force $d | Out-Null; Remove-Item "$d\*" -Force -EA 0
function Run($out){ & powershell -NoProfile -ExecutionPolicy Bypass -File C:\ci\dwg2family\inv.ps1 -Dwg C:\ci\dwg2family\syn.dxf -Rfa $out -Port $Port -Year $Year | Out-Null; for($i=0;$i -lt 100 -and -not (Test-Path "$rt\dwg2family.result.txt");$i++){Start-Sleep 2}; Start-Sleep 1; (Get-Content "$rt\dwg2family.result.txt" -Raw -EA 0) }
function Hash($f){ (Get-FileHash $f -Algorithm SHA256).Hash }
function NoTemp { @(Get-ChildItem $d -Filter "~dwg2fam-*" -Force).Count -eq 0 }
$t="$d\a.rfa"
$r=Run $t; if($r -notmatch "ERROR"){"PASS baseline"}else{"FAIL baseline $r"}
# 1. read-only .bak
$h=Hash $t; Set-Content "$t.bak" "old" ; Set-ItemProperty "$t.bak" IsReadOnly $true
$r=Run $t
if($r -match "ERROR"){ if((Hash $t) -eq $h){"PASS read-only .bak: error, target untouched"}else{"FAIL read-only .bak: target changed"} } else { "INFO read-only .bak: swap succeeded (bak replaced); target hash changed=" + ((Hash $t) -ne $h) }
if(NoTemp){"PASS no temp (ro bak)"}else{"FAIL temp left (ro bak)"}
Set-ItemProperty "$t.bak" IsReadOnly $false -EA 0
# 2. hidden+system target
$h=Hash $t; (Get-Item $t -Force).Attributes = 'Hidden,System,Archive'
$r=Run $t
if($r -match "ERROR"){ if((Hash $t) -eq $h){"PASS hidden/system target: error, untouched"}else{"FAIL hidden/system target changed with error"} } else {
  if(Test-Path $t){"PASS hidden/system target: replaced, file exists, attrs=" + (Get-Item $t -Force).Attributes}else{"FAIL hidden/system target missing"} }
(Get-Item $t -Force).Attributes = 'Archive'
if(NoTemp){"PASS no temp (hidden)"}else{"FAIL temp left (hidden)"}
# 3. target is a symlink to a real file
Remove-Item "$d\real.rfa","$d\link.rfa" -Force -EA 0
Copy-Item $t "$d\real.rfa"; $hr=Hash "$d\real.rfa"
try { New-Item -ItemType SymbolicLink -Path "$d\link.rfa" -Target "$d\real.rfa" -EA Stop | Out-Null; $sym=$true } catch { $sym=$false; "SKIP symlink not allowed: $($_.Exception.Message)" }
if($sym){
  $r=Run "$d\link.rfa"
  $li=Get-Item "$d\link.rfa" -Force
  "INFO symlink target after run: error=" + ($r -match "ERROR") + " linkStillLink=" + [bool]$li.LinkType + " realChanged=" + ((Hash "$d\real.rfa") -ne $hr)
  if(Test-Path "$d\link.rfa"){"PASS symlink target: path still valid"}else{"FAIL symlink path broken"}
  if(NoTemp){"PASS no temp (symlink)"}else{"FAIL temp left (symlink)"}
}
