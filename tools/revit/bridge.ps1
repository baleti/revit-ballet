# Runs ON the machine that has Revit (piped over stdin by `revit`). Parameters arrive in $P: { method, path, body (string or null), port (0 = auto), timeoutSec }.
# Prints one JSON line: {"status":<http code>,"port":<n>,"body":<response text>}. Never prints anything else.
$ErrorActionPreference = 'Stop'
function Out-Json($o) { [Console]::Out.WriteLine(($o | ConvertTo-Json -Compress -Depth 6)) }
try {
  $tokFile = Join-Path $env:APPDATA 'revit-ballet\runtime\network\token'
  if (-not (Test-Path $tokFile)) { Out-Json @{ status = 0; error = 'no agent token: is Revit with revit-ballet running in this Windows session?' }; exit 0 }
  $tok = (Get-Content $tokFile -Raw).Trim()
  $port = [int]$P.port
  if (-not $port) {
    $revs = @(Get-Process Revit -ErrorAction SilentlyContinue | ForEach-Object { $_.Id })
    $ports = @(Get-NetTCPConnection -State Listen -ErrorAction SilentlyContinue | Where-Object { $revs -contains $_.OwningProcess -and $_.LocalPort -ge 23717 -and $_.LocalPort -le 23817 } | ForEach-Object { $_.LocalPort } | Sort-Object -Unique)
    if ($ports.Count -eq 0) { Out-Json @{ status = 0; error = 'no running Revit with an agent port (23717-23817)' }; exit 0 }
    if ($ports.Count -gt 1) { Out-Json @{ status = 0; error = ('several Revit sessions, pick one with --port: ' + ($ports -join ', ')) }; exit 0 }
    $port = $ports[0]
  }
  $tmp = Join-Path $env:TEMP ('revit-cli-' + [guid]::NewGuid().ToString('N') + '.json')
  $args2 = @('-sk', '-m', [string]([int]$P.timeoutSec), '-X', $P.method, '-H', "X-Auth-Token: $tok", '-w', "`n%{http_code}")
  if ($null -ne $P.body) {
    [IO.File]::WriteAllText($tmp, [string]$P.body, (New-Object Text.UTF8Encoding($false)))
    $args2 += @('-H', 'Content-Type: application/json', '--data-binary', "@$tmp")
  }
  $args2 += "https://127.0.0.1:$port$($P.path)"
  try { $raw = (& curl.exe @args2) -join "`n" } finally { Remove-Item $tmp -ErrorAction SilentlyContinue }
  $i = $raw.LastIndexOf("`n")
  Out-Json @{ status = [int]$raw.Substring($i + 1); port = $port; body = $raw.Substring(0, [Math]::Max(0, $i)) }
} catch { Out-Json @{ status = 0; error = $_.Exception.Message } }
