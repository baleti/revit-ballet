# With the noui flag a job without arguments fails fast and opens no dialog; without the flag it would open the file dialog (not tested here: it would block).
param([int]$Port=23717,[int]$Year=2025)
$rt="$env:APPDATA\revit-ballet\runtime"; $tok=(Get-Content "$rt\network\token" -Raw).Trim()
Remove-Item "$rt\dwg2family*.json" -Force -EA 0
"x" | Set-Content "$rt\dwg2family.noui"
$r=curl.exe -sk -m 60 -X POST -H "X-Auth-Token: $tok" -H "Content-Type: application/json" -d "{}" "https://127.0.0.1:$Port/v1/commands/DwgToDetailFamily/invoke"
$id=($r|ConvertFrom-Json).id
$j=$null; for($i=0;$i -lt 100;$i++){ Start-Sleep 1; $j=curl.exe -sk -m 20 -H "X-Auth-Token: $tok" "https://127.0.0.1:$Port/v1/jobs/$id" | ConvertFrom-Json; if($j.state -ne "queued" -and $j.state -ne "running"){break} }
$dlg=curl.exe -sk -m 20 -H "X-Auth-Token: $tok" "https://127.0.0.1:$Port/v1/dialog" | ConvertFrom-Json
if($j.state -eq "failed" -or ($j.output -match "noui")){"PASS job without arguments failed fast (state=$($j.state))"}else{"FAIL state=$($j.state) output=$($j.output)"}
if($dlg.dialog -eq $null){"PASS no dialog opened"}else{"FAIL dialog: $($dlg.dialog.title)"}
Remove-Item "$rt\dwg2family.noui" -Force -EA 0
