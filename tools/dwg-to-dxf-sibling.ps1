<#
.SYNOPSIS
  Writes a DXF copy with the same name next to a DWG, using the AutoCAD Core Console that comes with every AutoCAD (2018 or newer).
.DESCRIPTION
  The Revit command "Dwg To Detail Family" recreates text, hatch colours and per-entity colours/linetypes/lineweights from a same-name .dxf beside the .dwg
  (Revit's own import drops text and hides those attributes). Run this once per drawing:
      powershell -ExecutionPolicy Bypass -File dwg-to-dxf-sibling.ps1 "C:\path\Sky-Frame head.dwg"
  Nothing is changed in the DWG; an existing .dxf next to it is left alone unless -Force is given.
#>
param([Parameter(Mandatory)][string]$Dwg, [switch]$Force, [string]$AcCoreConsole = "")
$ErrorActionPreference = "Stop"
$Dwg = (Resolve-Path -LiteralPath $Dwg).Path
if ([IO.Path]::GetExtension($Dwg) -ne ".dwg") { throw "not a .dwg file: $Dwg" }
$dxf = [IO.Path]::ChangeExtension($Dwg, ".dxf")
if ((Test-Path -LiteralPath $dxf) -and -not $Force) { "DXF already exists, left alone: $dxf (use -Force to replace)"; exit 0 }
if (-not $AcCoreConsole) {
  $AcCoreConsole = Get-ChildItem "C:\Program Files\Autodesk\AutoCAD *\accoreconsole.exe" -ErrorAction SilentlyContinue | Sort-Object FullName -Descending | Select-Object -First 1 -ExpandProperty FullName
}
if (-not $AcCoreConsole -or -not (Test-Path -LiteralPath $AcCoreConsole)) { throw "accoreconsole.exe not found (AutoCAD 2018 or newer needed); pass -AcCoreConsole <path>" }
# work on a COPY in a temp folder: the original is never opened for writing, and paths with spaces/unicode are safe for the script
$work = Join-Path $env:TEMP ("dwg2dxf-" + [guid]::NewGuid().ToString("N").Substring(0, 8))
New-Item -ItemType Directory -Path $work | Out-Null
try {
  Copy-Item -LiteralPath $Dwg -Destination (Join-Path $work "in.dwg")
  $scr = Join-Path $work "run.scr"
  # DXF version 2018 (UTF-8 text); QUIT discards (nothing to save back)
  "_SAVEAS DXF V 2018 16 `"$work\out.dxf`"`n_QUIT _Y`n" | Set-Content -LiteralPath $scr -Encoding ascii
  & $AcCoreConsole /i "$work\in.dwg" /s $scr /l en-US | Out-Null
  if (-not (Test-Path -LiteralPath "$work\out.dxf")) { throw "AutoCAD did not produce a DXF (open the drawing once in AutoCAD and run DXFOUT by hand)" }
  Copy-Item -LiteralPath "$work\out.dxf" -Destination $dxf -Force
  "DXF written: $dxf  ($((Get-Item -LiteralPath $dxf).Length) bytes)"
} finally { Remove-Item -LiteralPath $work -Recurse -Force -ErrorAction SilentlyContinue }
