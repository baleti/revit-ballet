# While Revit's UI thread is busy for 10 s, type into the open grid and screenshot it: does the grid stay alive? (ambient = Revit's thread, thread = own thread)
param([Parameter(Mandatory)][string]$Backend, [string]$Mode = "ambient", [string]$Tfm = "net8.0-windows", [int]$Port = 23717)
$dll = if ($Tfm -eq "net48") { "C:\gridlab\$Tfm\GridLab.Host.exe" } else { "C:\gridlab\$Tfm\GridLab.Host.dll" }
$tpl = if ($Tfm -eq "net48") { "C:\gridlab\probe-show.net48.cs.tpl" } else { "C:\gridlab\probe-show.cs.tpl" }
function Job($call, $name) { $cs = (Get-Content $tpl -Raw).Replace("__DLL__", $dll).Replace("__CALL__", $call); Set-Content C:\gridlab\job-$name.cs $cs; "[$name] " + ((& C:\gridlab\agent-job.ps1 -File C:\gridlab\job-$name.cs -Port $Port) -join " | ") }
$own = if ($Mode -eq "thread") { "true" } else { "false" }
Job "AppDomain.CurrentDomain.SetData(`"gridlab.asm`", null); res = `"reset`";" "reset" | Out-Null
Job "res = t.GetMethod(`"Show`").Invoke(null, new object[]{ `"$Backend`", 20000, $own, UIApp.MainWindowHandle.ToInt64() });" "show"
Start-Sleep 4; Job "res = t.GetMethod(`"Focus`").Invoke(null, null);" "focus"
Set-Content C:\gridlab\busy.cs 'System.Threading.Thread.Sleep(10000); return "busy done";'
$busy = Start-Process powershell -ArgumentList "-NoProfile -ExecutionPolicy Bypass -File C:\gridlab\agent-job.ps1 -File C:\gridlab\busy.cs -Port $Port -Timeout 60000" -PassThru -WindowStyle Hidden -RedirectStandardOutput C:\gridlab\busy.out
Start-Sleep 2
Set-Content C:\gridlab\sendkeys2.ps1 "Add-Type -AssemblyName System.Windows.Forms; Add-Type -AssemblyName Microsoft.VisualBasic; try { [Microsoft.VisualBasic.Interaction]::AppActivate('$Backend') } catch {}; Start-Sleep 1; [System.Windows.Forms.SendKeys]::SendWait('typed while busy'); Start-Sleep 1"
& C:\ci\it.ps1 -Name "gridlab-keys2" -Exe powershell.exe -Arguments "-NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File C:\gridlab\sendkeys2.ps1"
Start-Sleep 5
& C:\ci\shot.ps1 | Out-Null; Copy-Item C:\ci\out\desktop.png "C:\gridlab\out\busy-$Backend-$Mode.png" -Force
$busy | Wait-Process -Timeout 60
"busy job: " + ((Get-Content C:\gridlab\busy.out) -join " ")
Job "res = t.GetMethod(`"RequestSearchText`").Invoke(null, null);" "text0" | Out-Null; Start-Sleep 2
Job "res = t.GetMethod(`"LastText`").Invoke(null, null);" "text"
Job "res = t.GetMethod(`"Close`").Invoke(null, null);" "close" | Out-Null
