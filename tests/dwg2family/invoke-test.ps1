param([string]$Dwg="C:/ci/dwg2family/syn.dxf",[string]$Rfa="C:/ci/dwg2family/out.rfa",[int]$Port=23717,[switch]$Load,[string]$LayerMap="",[string]$Fault="",[switch]$AllLayers,[int]$MaxCurves=0,[int]$MaxFaces=0,[int]$Year=2025,[string]$Dll="C:\ci\dwg2family\revit-ballet.dll")
$ErrorActionPreference="Continue"
if(-not $PSBoundParameters.ContainsKey("Dll") -and (Test-Path "C:\ci\dwg2family\r$Year.dll")){ $Dll="C:\ci\dwg2family\r$Year.dll" }
$tok=(Get-Content "$env:APPDATA\revit-ballet\runtime\network\token" -Raw).Trim()
"x" | Set-Content "$env:APPDATA\revit-ballet\runtime\dwg2family.noui" # automation lane: a job without arguments must fail, never open the blocking file dialog
if($Year -ge 2025){ # .NET 8 years: hot-reload the dll (+ Core beside it). .NET Framework years use the INSTALLED dlls (fixy.ps1 -Year N copies, signs and restarts): a hot-reloaded dll cannot probe for RevitBallet.Core there
New-Item -ItemType Directory -Force "$env:APPDATA\revit-ballet\hot-reload\$Year" | Out-Null; Copy-Item $Dll "$env:APPDATA\revit-ballet\hot-reload\$Year\revit-ballet.dll" -Force
if(Test-Path "C:\ci\dwg2family\core$Year.dll"){ Copy-Item "C:\ci\dwg2family\core$Year.dll" "$env:APPDATA\revit-ballet\hot-reload\$Year\RevitBallet.Core.dll" -Force -EA SilentlyContinue }
}
curl.exe -sk -m 90 -X POST -H "X-Auth-Token: $tok" "https://127.0.0.1:$Port/v1/admin/reload"; ""
$rt="$env:APPDATA\revit-ballet\runtime"
Remove-Item "$rt\dwg2family.result.txt","$rt\dwg2family.result.$Year.txt" -EA 0
$a=@{dwg=$Dwg;rfa=$Rfa;load=[bool]$Load}; if($Fault){$a.fault=$Fault}; if($AllLayers){$a.visibleonly=$false}; if($MaxCurves -gt 0){$a.maxcurves=$MaxCurves}; if($MaxFaces -gt 0){$a.maxfaces=$MaxFaces}; if($LayerMap){$m=@{}; foreach($kv in $LayerMap.Split(',')){$p=$kv.Split('='); $m[$p[0]]=$p[1]}; $a.layermap=$m}; $a|ConvertTo-Json | Set-Content "$rt\dwg2family.$Year.json" -Encoding UTF8
curl.exe -sk -m 150 -X POST -H "X-Auth-Token: $tok" -H "Content-Type: application/json" -d "{}" "https://127.0.0.1:$Port/v1/commands/DwgToDetailFamily/invoke"; ""
Get-Content "$rt\dwg2family.result.txt" -EA 0
if(Test-Path $Rfa){Get-Item $Rfa | select Length}
