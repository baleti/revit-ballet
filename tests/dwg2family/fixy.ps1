param([int]$Year)
$ErrorActionPreference="Stop"
$cert = New-SelfSignedCertificate -Type CodeSigningCert -Subject "CN=Revit Ballet CI dwgfam$Year" -CertStoreLocation Cert:\CurrentUser\My -NotAfter (Get-Date).AddDays(2)
$cer="C:\ci\out\ci-signer$Year.cer"; Export-Certificate -Cert $cert -FilePath $cer | Out-Null
Import-Certificate -FilePath $cer -CertStoreLocation Cert:\LocalMachine\Root | Out-Null
Import-Certificate -FilePath $cer -CertStoreLocation Cert:\LocalMachine\TrustedPublisher | Out-Null
$u="$env:APPDATA\Autodesk\Revit\Addins\$Year\revit-ballet"
if(-not (Test-Path $u)){ "no addin dir $u"; exit 3 }
Copy-Item C:\ci\dwg2family\r$Year.dll $u\revit-ballet.dll -Force
Copy-Item C:\ci\dwg2family\core$Year.dll $u\RevitBallet.Core.dll -Force
foreach($f in "$u\revit-ballet.dll","$u\RevitBallet.Core.dll"){ (Set-AuthenticodeSignature $f -Certificate $cert -HashAlgorithm SHA256).Status }
$uu="$env:APPDATA\Autodesk\Revit\Addins\$Year\revit-ballet.update"
if(Test-Path $uu){ Get-Process Revit -EA 0 | ? { $_.Path -like "*Revit $Year*" } | Stop-Process -Force; Start-Sleep 2
  Copy-Item C:\ci\dwg2family\r$Year.dll $uu\revit-ballet.dll -Force; Copy-Item C:\ci\dwg2family\core$Year.dll $uu\RevitBallet.Core.dll -Force
  foreach($f in "$uu\revit-ballet.dll","$uu\RevitBallet.Core.dll"){ (Set-AuthenticodeSignature $f -Certificate $cert -HashAlgorithm SHA256).Status } }
& C:\ci\revit-up.ps1 -Year $Year
