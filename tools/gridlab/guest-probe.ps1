# In-Revit probe of one backend: show modeless, type into its search box with real key events, run a transaction while it is open, close.
param([Parameter(Mandatory)][string]$Backend, [string]$Mode = "ambient", [string]$Tfm = "net8.0-windows", [int]$Port = 23717, [string]$Keys = "wt door")
$live = "C:\gridlab\live\" + [guid]::NewGuid().ToString("N").Substring(0, 8)
New-Item -ItemType Directory -Force $live | Out-Null; Copy-Item "C:\gridlab\$Tfm\*" $live -Recurse -Force   # a fresh copy per run: the previous one may still be loaded in Revit
$dll = if ($Tfm -eq "net48") { "$live\GridLab.Host.exe" } else { "$live\GridLab.Host.dll" }
function Job($call, $name) {
  $cs = (Get-Content $(if ($Tfm -eq "net48") { "C:\gridlab\probe-show.net48.cs.tpl" } else { "C:\gridlab\probe-show.cs.tpl" }) -Raw).Replace("__DLL__", $dll).Replace("__CALL__", $call)
  Set-Content C:\gridlab\job-$name.cs $cs
  "[$name] " + ((& C:\gridlab\agent-job.ps1 -File C:\gridlab\job-$name.cs -Port $Port) -join " | ")
}
Job "AppDomain.CurrentDomain.SetData(`"gridlab.asm`", null); res = `"reset`";" "reset" | Out-Null
$own = if ($Mode -eq "thread") { "true" } else { "false" }
Job "res = t.GetMethod(`"Show`").Invoke(null, new object[]{ `"$Backend`", 20000, $own, UIApp.MainWindowHandle.ToInt64() });" "show"
Start-Sleep 5
Job "res = t.GetMethod(`"Focus`").Invoke(null, null);" "focus"
Start-Sleep 1
$sk = @'
Add-Type -AssemblyName System.Windows.Forms
Add-Type @"
using System; using System.Text; using System.Runtime.InteropServices;
public class Fg { [DllImport("user32.dll")] public static extern IntPtr GetForegroundWindow(); [DllImport("user32.dll")] public static extern int GetWindowText(IntPtr h, StringBuilder s, int n); [DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr h, out uint pid); }
"@
function Fg-Info { $h = [Fg]::GetForegroundWindow(); $sb = New-Object Text.StringBuilder 256; [void][Fg]::GetWindowText($h, $sb, 256); $pid2 = 0; [void][Fg]::GetWindowThreadProcessId($h, [ref]$pid2); "fg='" + $sb.ToString() + "' pid=" + $pid2 + " (" + (Get-Process -Id $pid2 -ErrorAction SilentlyContinue).ProcessName + ")" }
Add-Type -AssemblyName Microsoft.VisualBasic
Start-Sleep 1
try { [Microsoft.VisualBasic.Interaction]::AppActivate('__BACKEND__') } catch { Set-Content C:\\gridlab\\activate.err $_.Exception.Message }
Start-Sleep 1
$before = Fg-Info
[System.Windows.Forms.SendKeys]::SendWait('__KEYS__')
Start-Sleep 1
Set-Content C:\gridlab\keys.log ("before: " + $before + "`n after: " + (Fg-Info))
'@
Set-Content C:\gridlab\sendkeys.ps1 $sk.Replace("__KEYS__", $Keys).Replace("__BACKEND__", $Backend)
& C:\ci\it.ps1 -Name "gridlab-keys" -Exe powershell.exe -Arguments "-NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File C:\gridlab\sendkeys.ps1"
Start-Sleep 6
Job "res = t.GetMethod(`"RequestSearchText`").Invoke(null, null);" "text0" | Out-Null
Start-Sleep 3
Job "res = t.GetMethod(`"LastText`").Invoke(null, null);" "text"
"keys.log: " + ((Get-Content C:\gridlab\keys.log -ErrorAction SilentlyContinue) -join " ; ")
if ($env:GRIDLAB_SHOT) { & C:\ci\shot.ps1 | Out-Null; Copy-Item C:\ci\out\desktop.png "C:\gridlab\out\probe-$Backend-$Mode.png" -Force }
$txn = @'
using (var tx = new Transaction(Doc, "gridlab probe")) { tx.Start(); Doc.ProjectInformation.Name = "gridlab-" + DateTime.Now.ToString("HHmmss"); tx.Commit(); }
res = "transaction ok: " + Doc.ProjectInformation.Name;
'@
Job $txn "txn"
Job "res = t.GetMethod(`"Close`").Invoke(null, null);" "close"
