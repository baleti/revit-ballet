param([string]$Tfm = "net8.0-windows", [string]$Backends = "winforms-dgv,winforms-custom,wpf-custom,webview2,skia", [int]$Rows = 400)
$dir = "C:\gridlab\$Tfm"; $out = "C:\gridlab\out"; New-Item -ItemType Directory -Force $out | Out-Null
foreach ($b in $Backends.Split(",")) {
  $argsLine = "--backend $b --rows $Rows --cols 20 --show 30"
  if (Test-Path "$dir\GridLab.Host.exe") { & C:\ci\it.ps1 -Name "gridlab-shot-$b" -Exe "$dir\GridLab.Host.exe" -Arguments $argsLine }
  else { & C:\ci\it.ps1 -Name "gridlab-shot-$b" -Exe "C:\Program Files\dotnet\dotnet.exe" -Arguments "`"$dir\GridLab.Host.dll`" $argsLine" }
  Start-Sleep 14
  & C:\ci\shot.ps1 | Out-Null
  Copy-Item C:\ci\out\desktop.png "$out\shot-$b.png" -Force
  Get-Process GridLab.Host,dotnet -ErrorAction SilentlyContinue | Where-Object { $_.Path -like "*dotnet.exe" -or $_.Name -eq "GridLab.Host" } | Stop-Process -Force
  Get-Process msedgewebview2 -ErrorAction SilentlyContinue | Stop-Process -Force
  Start-Sleep 2
  "shot $b"
}
