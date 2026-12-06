Get-CimInstance Win32_Process -Filter "Name='powershell.exe'" | Where-Object { $_.CommandLine -match 'dwg2family' -and $_.ProcessId -ne $PID } | ForEach-Object {
  "killing $($_.ProcessId): " + $_.CommandLine.Substring(0,[Math]::Min(120,$_.CommandLine.Length))
  Stop-Process -Id $_.ProcessId -Force }
"left: " + @(Get-CimInstance Win32_Process -Filter "Name='powershell.exe'" | Where-Object { $_.CommandLine -match 'dwg2family' -and $_.ProcessId -ne $PID }).Count
