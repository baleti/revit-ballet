param([string]$Rfa="C:\ci\dwg2family\out2m.rfa",[int]$Port=23717)
$tok=(Get-Content "$env:APPDATA\revit-ballet\runtime\network\token" -Raw).Trim()
$code="uiapp.OpenAndActivateDocument(r'$Rfa')`nresult = uiapp.ActiveUIDocument.Document.Title"
$body=@{engine="ironpython2";code=$code;timeoutMs=60000;wait=60000}|ConvertTo-Json
$f="$env:TEMP\open-job.json"; [IO.File]::WriteAllText($f,$body,(New-Object Text.UTF8Encoding $false))
curl.exe -sk -m 90 -X POST -H "X-Auth-Token: $tok" -H "Content-Type: application/json" --data-binary "@$f" "https://127.0.0.1:$Port/v1/jobs"
