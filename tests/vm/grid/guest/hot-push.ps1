# put C:\ci\rb.dll and C:\ci\core.dll into the hot-reload folder of one Revit year
param([Parameter(Mandatory)][int]$Year)
$d = Join-Path $env:APPDATA "revit-ballet\hot-reload\$Year"
New-Item -ItemType Directory -Force $d | Out-Null
Copy-Item C:\ci\rb.dll (Join-Path $d "revit-ballet.dll") -Force
Copy-Item C:\ci\core.dll (Join-Path $d "RevitBallet.Core.dll") -Force
Get-ChildItem $d | ForEach-Object { "hot-reload: " + $_.Name + " " + $_.Length }
