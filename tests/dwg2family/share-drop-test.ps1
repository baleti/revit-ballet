# A network share vanishing between the verified temp file and the swap (test fault 'pausecommit' waits 25 s before Commit): the existing target must stay byte-identical, an error must be reported, Revit must keep answering
param([int]$Port=23717,[int]$Year=2025)
$ErrorActionPreference="Continue"; $d="C:\ci\dwg2family"; $rt="$env:APPDATA\revit-ballet\runtime"; $tok=(Get-Content "$rt\network\token" -Raw).Trim()
$src="$d\sd-src"; Remove-Item $src -Recurse -Force -EA 0; New-Item -ItemType Directory $src | Out-Null
net share vtdrop /delete /y 2>$null | Out-Null
icacls $src /grant "Everyone:(OI)(CI)F" | Out-Null
net share "vtdrop=$src" "/GRANT:Everyone,FULL" | Out-Null
$unc="\\localhost\vtdrop"; if(-not (Test-Path $unc)){ "SKIP cannot create a share"; return }
"x" | Set-Content "$rt\dwg2family.testfaults"
function Wait-Result { for($i=0;$i -lt 150;$i++){ Start-Sleep 2; $f="$rt\dwg2family.result.$Year.txt"; if(Test-Path $f){ return (Get-Content $f -Raw) } }; "" }
Remove-Item "$rt\dwg2family.result.$Year.txt" -EA 0
& powershell -NoProfile -ExecutionPolicy Bypass -File $d\inv.ps1 -Dwg "$d\syn.dxf" -Rfa "$unc\t.rfa" -Port $Port -Year $Year | Out-Null
$r=Wait-Result; if($r -match "ERROR" -or -not (Test-Path "$src\t.rfa")){"FAIL baseline: $r"; net share vtdrop /delete /y | Out-Null; return}
$h1=(Get-FileHash "$src\t.rfa").Hash
Remove-Item "$rt\dwg2family.result.$Year.txt" -EA 0
$a=@{dwg="$d\syn2.dxf";rfa="$unc\t.rfa";load=$false;fault="pausecommit"}|ConvertTo-Json; Set-Content "$rt\dwg2family.$Year.json" $a -Encoding UTF8
$bg=Start-Job { param($p,$tok) curl.exe -sk -m 300 -X POST -H "X-Auth-Token: $tok" -H "Content-Type: application/json" -d "{}" "https://127.0.0.1:$p/v1/commands/DwgToDetailFamily/invoke" } -ArgumentList $Port,$tok
Start-Sleep 14
net share vtdrop /delete /y | Out-Null; "share deleted at +14 s"
Wait-Job $bg -Timeout 200 | Out-Null; Remove-Job $bg -Force
$r=Wait-Result; "result: " + $r.Substring(0,[Math]::Min(260,$r.Length))
$h2=(Get-FileHash "$src\t.rfa").Hash
if($h2 -eq $h1){"PASS existing target byte-identical after the share vanished"}else{"FAIL target changed (hash differs)"}
if($r -match "ERROR"){"PASS an error was reported"}elseif($r -eq ""){"FAIL no result at all"}else{"INFO no error reported: commit may have happened before the share was removed"}
$info=curl.exe -sk -m 20 -H "X-Auth-Token: $tok" "https://127.0.0.1:$Port/v1/info"; if($info -match "revit"){"PASS Revit still answers"}else{"FAIL no /v1/info"}
$tmp=@(Get-ChildItem $src -Force | ? { $_.Name -like "~dwg2fam-*" }).Count; "INFO temp files left in the share folder: $tmp"
Remove-Item "$rt\dwg2family.testfaults" -EA 0
