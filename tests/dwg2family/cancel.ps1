param([int]$Port=23717)
$tok=(Get-Content "$env:APPDATA\revit-ballet\runtime\network\token" -Raw).Trim()
$f="$env:TEMP\resp.json"; [IO.File]::WriteAllText($f,'{"button":"Cancel"}',(New-Object Text.UTF8Encoding $false))
curl.exe -sk -X POST -H "X-Auth-Token: $tok" -H "Content-Type: application/json" --data-binary "@$f" "https://127.0.0.1:$Port/v1/dialog/respond"
Start-Sleep 4
curl.exe -sk -H "X-Auth-Token: $tok" "https://127.0.0.1:$Port/v1/info" | Select-String -Pattern '"queue":\{[^}]*\}' | % { $_.Matches.Value }
