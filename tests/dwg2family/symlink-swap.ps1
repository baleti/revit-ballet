# SafeFileSwap.Commit on Windows with a file symlink and a folder junction (no Revit needed)
$ErrorActionPreference="Continue"
Add-Type -Path C:\ci\dwg2family\core2025.dll -EA Stop
$d="C:\ci\dwg2family\sl"; Remove-Item $d -Recurse -Force -EA 0; New-Item -ItemType Directory "$d\real","$d\other" | Out-Null
# 1) file symlink
Set-Content "$d\real\f.rfa" "OLD" -NoNewline; Set-Content "$d\new1.tmp" "NEW" -NoNewline
cmd /c mklink "$d\link.rfa" "$d\real\f.rfa" | Out-Null
if(-not (Test-Path "$d\link.rfa")){ "SKIP file symlink (mklink not permitted)" } else {
  $e=[RevitBallet.Core.Safe.SafeFileSwap]::Commit("$d\new1.tmp","$d\link.rfa")
  "file-symlink: err=[$e] link=" + (Get-Content "$d\link.rfa" -Raw) + " real=" + (Get-Content "$d\real\f.rfa" -Raw) + " files=" + ((Get-ChildItem $d -Force -File | % Name) -join ",")
  $old=(Get-ChildItem $d -Filter "link.rfa.bak*" -Force | % { try { Get-Content $_.FullName -Raw } catch { "unreadable" } }) -join "|"
  if(($e -ne $null -and (Get-Content "$d\real\f.rfa" -Raw) -eq "OLD") -or ((Get-Content "$d\link.rfa" -Raw) -eq "NEW" -and $old -match "OLD")){"PASS file symlink: no data lost"}else{"FAIL file symlink: old bytes unreachable"} }
# 2) folder junction
Set-Content "$d\other\g.rfa" "OLD2" -NoNewline; Set-Content "$d\new2.tmp" "NEW2" -NoNewline
cmd /c mklink /J "$d\junc" "$d\other" | Out-Null
$e=[RevitBallet.Core.Safe.SafeFileSwap]::Commit("$d\new2.tmp","$d\junc\g.rfa")
"junction: err=[$e] g=" + (Get-Content "$d\other\g.rfa" -Raw) + " files=" + ((Get-ChildItem "$d\other" -Force -File | % Name) -join ",")
if((Get-Content "$d\other\g.rfa" -Raw) -eq "NEW2" -and (Test-Path "$d\other\g.rfa.bak")){"PASS junction: new bytes in the real folder with .bak"}else{"FAIL junction"}
