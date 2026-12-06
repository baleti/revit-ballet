# Copy C:\ci\revit-ballet.dll and RevitBallet.Core.dll over the installed add-in of one Revit year (Revit of that year must be stopped).
param([Parameter(Mandatory)][int]$Year)
Remove-Item (Join-Path $env:APPDATA "revit-ballet\hot-reload\$Year") -Recurse -Force -ErrorAction SilentlyContinue
$d = Join-Path $env:APPDATA "Autodesk\Revit\Addins\$Year\revit-ballet"
Copy-Item C:\ci\revit-ballet.dll (Join-Path $d "revit-ballet.dll") -Force
Copy-Item C:\ci\RevitBallet.Core.dll (Join-Path $d "RevitBallet.Core.dll") -Force
"installed build over $d"
