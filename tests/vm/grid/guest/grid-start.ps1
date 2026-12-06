# start grid-steps.ps1 in the interactive session (the quoting-free way), under a task name of its own so a still-finishing previous task cannot swallow the start
param([string]$Steps = "C:\ci\steps.json", [string]$Mode = "wpf")
# an older steps script still waiting for a window (e.g. after a scenario whose job failed to compile) would type into this scenario's grid
Get-CimInstance Win32_Process -Filter "Name = 'powershell.exe'" | Where-Object { $_.CommandLine -like "*grid-steps.ps1*" -and $_.ProcessId -ne $PID } | ForEach-Object { Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue }
Get-ScheduledTask -TaskName "grid-steps-*" -ErrorAction SilentlyContinue | Where-Object { $_.State -ne "Running" } | ForEach-Object { Unregister-ScheduledTask -TaskName $_.TaskName -Confirm:$false -ErrorAction SilentlyContinue }
$name = "grid-steps-" + [guid]::NewGuid().ToString("N").Substring(0, 6)
& C:\ci\it.ps1 -Name $name -Exe powershell.exe -Arguments "-NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File C:\ci\grid-steps.ps1 -Steps $Steps -Mode $Mode"
