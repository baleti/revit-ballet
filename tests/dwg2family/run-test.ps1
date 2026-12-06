# Guest-side: run DwgToDetailFamily.Convert through the agent on the given port. Usage: run-test.ps1 -Port 23717 -Dwg C:\ci\dwg2family\syn.dxf -Rfa C:\ci\dwg2family\out.rfa
param([int]$Port=23717,[string]$Dwg,[string]$Rfa)
$tok=(Get-Content (Join-Path $env:APPDATA "revit-ballet\runtime\network\token") -Raw).Trim()
$code=@"
var o = new DwgToDetailFamily.Options{ DwgPath=@"$Dwg", RfaPath=@"$Rfa" };
return DwgToDetailFamily.Convert(UIApp, o).ToString();
"@
$body=@{engine="roslyn";code=$code;timeoutMs=120000;wait=120000}|ConvertTo-Json
$f=Join-Path $env:TEMP "dwg2fam-job.json"; [IO.File]::WriteAllText($f,$body,(New-Object Text.UTF8Encoding $false))
curl.exe -sk -m 150 -X POST -H "X-Auth-Token: $tok" -H "Content-Type: application/json" --data-binary "@$f" "https://127.0.0.1:$Port/v1/jobs"
