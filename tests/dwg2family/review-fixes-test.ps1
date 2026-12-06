# Tests for the fixes from the high-effort save-path review. Needs the test-fault flag file only for the rollback case.
param([int]$Port=23717,[int]$Year=2025)
$d="C:\ci\dwg2family"; $rt="$env:APPDATA\revit-ballet\runtime"; $diag="$env:APPDATA\revit-ballet\diagnostics"
function Run($dwg,$out,$fault=""){ Remove-Item "$rt\dwg2family.result.txt" -EA 0; if($fault){ & powershell -NoProfile -ExecutionPolicy Bypass -File $d\inv.ps1 -Dwg "$d\$dwg" -Rfa $out -Port $Port -Year $Year -Fault $fault | Out-Null } else { & powershell -NoProfile -ExecutionPolicy Bypass -File $d\inv.ps1 -Dwg "$d\$dwg" -Rfa $out -Port $Port -Year $Year | Out-Null }; for($i=0;$i -lt 120 -and -not (Test-Path "$rt\dwg2family.result.txt");$i++){Start-Sleep 2}; Start-Sleep 1; Get-Content "$rt\dwg2family.result.txt" -Raw -EA 0 }
function Hash($f){ $fs=[IO.File]::Open($f,"Open","Read","ReadWrite"); try { $sha=[Security.Cryptography.SHA256]::Create(); [BitConverter]::ToString($sha.ComputeHash($fs)) } finally { $fs.Close() } } # shared read: Revit may hold the file open
$tok=(Get-Content "$rt\network\token" -Raw).Trim()
$t="$d\rf.rfa"; Remove-Item "$t*" -Force -EA 0
$r=Run "syn.dxf" $t; if($r -notmatch "ERROR"){"PASS baseline"}else{"FAIL baseline $r"}
$h0=Hash $t
# 1. zero-content run must not replace a good target
$r=Run "e-zero-content.dxf" $t
if((($r -match "produced no curves") -or ($r -match "could not import")) -and ((Hash $t) -eq $h0)){"PASS empty result refused, existing target untouched"}else{"FAIL empty result: " + $r.Substring(0,[Math]::Min(200,$r.Length))}
# 2. relative path
$r=Run "syn.dxf" "relative-out.rfa"; if($r -match "must be absolute"){"PASS relative output path refused"}else{"FAIL relative path: $r"}
# 3. target open in Revit
$code="uiapp.Application.OpenDocumentFile(r'$t')`nresult='opened'"
$body=@{engine="ironpython2";code=$code;timeoutMs=60000;wait=60000}|ConvertTo-Json; $f="$env:TEMP\rf-open.json"; [IO.File]::WriteAllText($f,$body,(New-Object Text.UTF8Encoding $false))
curl.exe -sk -m 90 -X POST -H "X-Auth-Token: $tok" -H "Content-Type: application/json" --data-binary "@$f" "https://127.0.0.1:$Port/v1/jobs" | Out-Null
$r=Run "syn.dxf" $t
if(($r -match "open in Revit") -and ((Hash $t) -eq $h0)){"PASS target open in Revit refused, untouched"}else{"FAIL open target: " + $r.Substring(0,[Math]::Min(200,$r.Length))}
$code2="for d in list(uiapp.Application.Documents):`n    if d.PathName.lower().endswith('rf.rfa'): d.Close(False)`nresult='closed'"
$body=@{engine="ironpython2";code=$code2;timeoutMs=60000;wait=60000}|ConvertTo-Json; [IO.File]::WriteAllText($f,$body,(New-Object Text.UTF8Encoding $false))
curl.exe -sk -m 90 -X POST -H "X-Auth-Token: $tok" -H "Content-Type: application/json" --data-binary "@$f" "https://127.0.0.1:$Port/v1/jobs" | Out-Null
# 4. diagnostics file after a failure
$n=@(Get-ChildItem $diag -Filter "DwgToDetailFamily_*.txt" -EA 0).Count
if($n -gt 0){"PASS diagnostics file written on failure ($n files)"}else{"FAIL no diagnostics file"}
# 5. rollback via test fault only with the flag file; without the flag the JSON fault is ignored
$r=Run "syn.dxf" $t "error"; if($r -notmatch "ERROR"){"PASS test fault ignored without the flag file"}else{"FAIL fault honoured without flag: $r"}
"x" | Set-Content "$rt\dwg2family.testfaults"
$h1=Hash $t
$r=Run "syn.dxf" $t "error"
if(($r -match "rolled back|ERROR") -and ((Hash $t) -eq $h1)){"PASS rollback refused and target untouched (flag file present)"}else{"FAIL rollback: " + $r.Substring(0,[Math]::Min(200,$r.Length))}
Remove-Item "$rt\dwg2family.testfaults" -Force -EA 0
