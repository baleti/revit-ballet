# Submit a C# (roslyn) job file to the Revit agent on this machine and print the outcome. usage: agent-job.ps1 -File x.cs [-Port 23717] [-Timeout 60000]
param([Parameter(Mandatory)][string]$File, [int]$Port = 23717, [int]$Timeout = 60000)
$tok = (Get-Content (Join-Path $env:APPDATA "revit-ballet\runtime\network\token") -Raw).Trim()
$body = @{ engine = "roslyn"; code = [IO.File]::ReadAllText($File, [Text.Encoding]::UTF8); timeoutMs = $Timeout; wait = $Timeout } | ConvertTo-Json -Compress
$tmp = Join-Path $env:TEMP "agentjob-body.json"; [IO.File]::WriteAllText($tmp, $body, (New-Object Text.UTF8Encoding $false))
$r = curl.exe -sk -m ([int]($Timeout/1000)+20) -H "X-Auth-Token: $tok" -H "Content-Type: application/json" --data-binary "@$tmp" "https://127.0.0.1:$Port/v1/jobs" | ConvertFrom-Json
if (-not $r) { "no response"; exit 1 }
"state=$($r.state)"; if (-not $r.state) { ($r | ConvertTo-Json -Depth 4 -Compress) }; if ($r.output) { "output: " + $r.output.Trim() }; if ($r.value) { "value: " + $r.value.text }; if ($r.error) { "error: " + $r.error.kind + " " + $r.error.message }
if ($r.diagnostics) { $r.diagnostics | ? { $_.severity -eq "error" } | % { "diag: line $($_.line) $($_.message)" } }
