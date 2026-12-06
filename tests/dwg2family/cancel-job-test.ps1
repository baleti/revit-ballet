param([int]$Port=23717,[int]$Year=2025)
# DELETE /v1/jobs/{id} while a big conversion runs: the target is either untouched or a complete new family, no temp is left, Revit still answers
$ErrorActionPreference="Continue"; $rt="$env:APPDATA\revit-ballet\runtime"; $d="C:\ci\dwg2family"; $tok=(Get-Content "$rt\network\token" -Raw).Trim()
$t="$d\cj\target.rfa"; Remove-Item "$d\cj" -Recurse -Force -EA 0; New-Item -ItemType Directory "$d\cj" | Out-Null
& powershell -NoProfile -ExecutionPolicy Bypass -File $d\inv.ps1 -Dwg "$d\syn.dxf" -Rfa $t -Port $Port -Year $Year | Out-Null
Start-Sleep 3; $h0=(Get-FileHash $t).Hash; if(-not $h0){"FAIL baseline missing"; return}
Remove-Item "$rt\dwg2family.result.$Year.txt" -EA 0
$a=@{dwg="$d\p10000.dxf";rfa=$t;load=$false;maxcurves=30000}|ConvertTo-Json; Set-Content "$rt\dwg2family.$Year.json" $a -Encoding UTF8
$bg=Start-Job { param($p,$tok) curl.exe -sk -m 400 -X POST -H "X-Auth-Token: $tok" -H "Content-Type: application/json" -d "{}" "https://127.0.0.1:$p/v1/commands/DwgToDetailFamily/invoke" } -ArgumentList $Port,$tok
Start-Sleep 10
$jobs=(curl.exe -sk -H "X-Auth-Token: $tok" "https://127.0.0.1:$Port/v1/jobs" | ConvertFrom-Json).jobs
$run=@($jobs | ? { $_.state -in "running","queued" }) | Select-Object -Last 1
if($run){ "cancelling $($run.id) state=$($run.state)"; curl.exe -sk -X DELETE -H "X-Auth-Token: $tok" "https://127.0.0.1:$Port/v1/jobs/$($run.id)" | Out-Null } else { "no running job found (conversion already finished?)" }
Wait-Job $bg -Timeout 420 | Out-Null; $out=Receive-Job $bg; Remove-Job $bg -Force
for($i=0;$i -lt 60 -and -not (Test-Path "$rt\dwg2family.result.$Year.txt");$i++){ Start-Sleep 2 }
$res=if(Test-Path "$rt\dwg2family.result.$Year.txt"){Get-Content "$rt\dwg2family.result.$Year.txt" -Raw}else{""}
"result: " + $res.Substring(0,[Math]::Min(200,$res.Length))
$h1=(Get-FileHash $t).Hash; $new=($res -match "curves=\d{4,}") -and ($res -notmatch "ERROR")
if($h1 -eq $h0 -or $new){"PASS target untouched or a complete new family (unchanged=$($h1 -eq $h0))"}else{"FAIL target changed without a clean report"}
$tmp=@(Get-ChildItem "$d\cj" -Force | ? { $_.Name -like "~dwg2fam-*" }).Count; if($tmp -eq 0){"PASS no temp left"}else{"FAIL temp left: $tmp"}
$info=curl.exe -sk -m 20 -H "X-Auth-Token: $tok" "https://127.0.0.1:$Port/v1/info"; if($info -match "revit"){"PASS Revit still answers"}else{"FAIL no /v1/info"}
