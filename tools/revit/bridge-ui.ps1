# Runs on the machine with Revit, NON-interactive (ssh): ships winui.ps1 into the interactive desktop session through a one-shot scheduled task and
# collects the answer. $P = { cmd, ..., waitSec, detach }. winui.ps1 itself must already be on disk (revit writes it first). Prints one JSON line like bridge.ps1.
$ErrorActionPreference = 'Stop'
function Out-Json($o) { [Console]::Out.WriteLine(($o | ConvertTo-Json -Compress -Depth 8)) }
try {
  $dir = Join-Path $env:ProgramData 'revit-cli'; $null = New-Item -ItemType Directory -Force $dir
  $id = [guid]::NewGuid().ToString('N').Substring(0, 8)
  $pf = Join-Path $dir "ui-$id.params.json"; $rf = Join-Path $dir "ui-$id.result.json"; $png = Join-Path $dir "ui-$id.png"
  $h = @{}; $P.PSObject.Properties | ForEach-Object { $h[$_.Name] = $_.Value }
  $h.out = $rf; $h.png = $png; $h.stopFile = Join-Path $dir 'autopilot.stop'; $h.log = Join-Path $dir 'autopilot.log'
  [IO.File]::WriteAllText($pf, ($h | ConvertTo-Json -Depth 8 -Compress), (New-Object Text.UTF8Encoding($false)))
  if ($P.cmd -eq 'autopilot-status') {
    $running = [bool](Get-ScheduledTask -TaskName revit-cli-autopilot -ErrorAction SilentlyContinue | Where-Object State -eq 'Running')
    $tail = if (Test-Path $h.log) { @(Get-Content $h.log -Tail 20 | ForEach-Object { [string]$_ }) } else { @() }
    Out-Json @{ status = 200; body = (@{ ok = $true; running = $running; log = $tail } | ConvertTo-Json -Compress) }; exit 0
  }
  if ($P.cmd -eq 'autopilot-stop') { Set-Content (Join-Path $dir 'autopilot.stop') 'stop'; Out-Json @{ status = 200; body = (@{ ok = $true; did = 'stop requested' } | ConvertTo-Json -Compress) }; exit 0 }
  $task = if ($P.cmd -eq 'autopilot') { 'revit-cli-autopilot' } else { "revit-cli-ui-$id" }
  Unregister-ScheduledTask -TaskName $task -Confirm:$false -ErrorAction SilentlyContinue
  $act = New-ScheduledTaskAction -Execute 'powershell.exe' -Argument "-NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File `"$dir\winui.ps1`" -ParamFile `"$pf`""
  $prin = New-ScheduledTaskPrincipal -UserId "$env:COMPUTERNAME\$env:USERNAME" -LogonType Interactive -RunLevel Highest
  Register-ScheduledTask -TaskName $task -Action $act -Principal $prin -Force | Out-Null
  Start-ScheduledTask -TaskName $task
  if ($P.detach) { Out-Json @{ status = 200; body = (@{ ok = $true; did = 'autopilot started'; log = $h.log } | ConvertTo-Json -Compress) }; exit 0 }
  $t0 = Get-Date
  while (-not (Test-Path $rf) -and ((Get-Date) - $t0).TotalSeconds -lt [int]$P.waitSec) { Start-Sleep -Milliseconds 300 }
  if (-not (Test-Path $rf)) { Out-Json @{ status = 0; error = 'no answer from the interactive session (nobody logged on at the console, or the desktop is locked?)' }; exit 0 }
  Start-Sleep -Milliseconds 200
  $r = Get-Content $rf -Raw | ConvertFrom-Json
  if ($r.png -and (Test-Path $png)) { $r | Add-Member -NotePropertyName png_b64 -NotePropertyValue ([Convert]::ToBase64String([IO.File]::ReadAllBytes($png))) -Force }
  Out-Json @{ status = 200; body = ($r | ConvertTo-Json -Depth 8 -Compress) }
  Remove-Item $pf, $rf, $png -ErrorAction SilentlyContinue
  Unregister-ScheduledTask -TaskName $task -Confirm:$false -ErrorAction SilentlyContinue
} catch { Out-Json @{ status = 0; error = $_.Exception.Message } }
