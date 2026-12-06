param([int]$Port=23717,[int]$Year=2025)
# Non-ASCII, spaces and '&' in the drawing folder, drawing name and output name: conversion and safe save work end to end
$ErrorActionPreference="Continue"; $rt="$env:APPDATA\revit-ballet\runtime"
$u=[string]::Concat([char]0x00FC,[char]0x00E9,[char]0x8A2D,[char]0x8A08)   # u-umlaut, e-acute, two CJK
$d="C:\ci\dwg2family\M$u Caf$u & co"; Remove-Item $d -Recurse -Force -EA 0; New-Item -ItemType Directory $d | Out-Null
Copy-Item C:\ci\dwg2family\syn.dxf "$d\Zeichnung $u.dxf"; Copy-Item C:\ci\dwg2family\syn.dxf "$d\Zeichnung $u.dwg" -EA 0   # a .dwg-named copy: the sibling .dxf is found by name
$rfa="$d\Familie $u.rfa"
function Run($dwg){ Remove-Item "$rt\dwg2family.result.$Year.txt" -EA 0; & powershell -NoProfile -ExecutionPolicy Bypass -File C:\ci\dwg2family\inv.ps1 -Dwg $dwg -Rfa $rfa -Port $Port -Year $Year | Out-Null
  for($i=0;$i -lt 90;$i++){ Start-Sleep 2; $f="$rt\dwg2family.result.$Year.txt"; if(Test-Path $f){ return (Get-Content $f -Raw -Encoding UTF8) } }; "" }
$r=Run "$d\Zeichnung $u.dxf"
if($r -match "curves=11" -and (Test-Path $rfa)){"PASS first write (unicode path)"}else{"FAIL first write: $r"}
$r=Run "$d\Zeichnung $u.dxf"
if((Test-Path "$rfa.bak") -and (Test-Path $rfa)){"PASS overwrite makes .bak (unicode path)"}else{"FAIL no .bak: $r"}
$tmp=@(Get-ChildItem $d -Force | ? { $_.Name -like "~dwg2fam-*" }).Count
if($tmp -eq 0){"PASS no temp left"}else{"FAIL temp files: $tmp"}
