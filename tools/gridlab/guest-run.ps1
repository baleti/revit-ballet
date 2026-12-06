# Runs every backend on the interactive desktop (scheduled task) and waits for its JSON result.
param([string]$Tfm = "net48", [string]$Backends = "winforms-dgv,winforms-custom,wpf-custom,webview2,skia", [int]$Rows = 50000, [int]$Cols = 20, [int]$TimeoutSec = 240)
$dir = "C:\gridlab\$Tfm"; $out = "C:\gridlab\out"; New-Item -ItemType Directory -Force $out | Out-Null
foreach ($b in $Backends.Split(",")) {
  $res = "$out\$Tfm-$b-$Rows-$Cols.json"; Remove-Item $res -ErrorAction SilentlyContinue
  $argsLine = "--backend $b --rows $Rows --cols $Cols --out $res"
  if (Test-Path "$dir\GridLab.Host.exe") { & C:\ci\it.ps1 -Name "gridlab-$b" -Exe "$dir\GridLab.Host.exe" -Arguments $argsLine }
  else { & C:\ci\it.ps1 -Name "gridlab-$b" -Exe "C:\Program Files\dotnet\dotnet.exe" -Arguments "`"$dir\GridLab.Host.dll`" $argsLine" }
  $t0 = Get-Date
  while (-not (Test-Path $res) -and ((Get-Date) - $t0).TotalSeconds -lt $TimeoutSec) { Start-Sleep 2 }
  Get-Process GridLab.Host,dotnet -ErrorAction SilentlyContinue | Where-Object { $_.Path -like "*dotnet.exe" -or $_.Name -eq "GridLab.Host" } | Stop-Process -Force
  Get-Process msedgewebview2 -ErrorAction SilentlyContinue | Stop-Process -Force
  if (Test-Path $res) { $j = Get-Content $res -Raw | ConvertFrom-Json; if ($j.Error) { "$Tfm $b ERROR: " + ($j.Error -split "`n")[0] } else { "{0} {1}: cold {2:N0} ms warm {3:N0} ms scroll {4} fps p95 {5} ms" -f $Tfm, $b, $j.ColdOpenMs, $j.WarmOpenMs, $j.ScrollFps, $j.ScrollP95Ms } } else { "$Tfm $b TIMEOUT" }
}
