param([int]$Port = 23717, [string]$Button = "")
$tok = (Get-Content (Join-Path $env:APPDATA "revit-ballet\runtime\network\token") -Raw).Trim()
if ($Button) { $tmp = Join-Path $env:TEMP "dlg.json"; [IO.File]::WriteAllText($tmp, (@{ button = $Button } | ConvertTo-Json -Compress), (New-Object Text.UTF8Encoding $false)); curl.exe -sk -X POST -H "X-Auth-Token: $tok" -H "Content-Type: application/json" --data-binary "@$tmp" "https://127.0.0.1:$Port/v1/dialog/respond" }
else { curl.exe -sk -H "X-Auth-Token: $tok" "https://127.0.0.1:$Port/v1/dialog" }
