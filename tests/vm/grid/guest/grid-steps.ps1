# Drives a data grid window in the interactive session with real keyboard and mouse input and checks its title after each step.
# usage (started through C:\ci\it.ps1, because SendKeys and the mouse need the interactive desktop):
#   grid-steps.ps1 -Steps C:\ci\steps.json [-Log C:\ci\out\grid-steps.log]
# A step is an object with one action and optional name/expect:
#   {"waitwin":10000}  {"wait":500}  {"keys":"{DOWN}+{END}"}  {"click":[x,y]}  {"dblclick":[x,y]}  {"rclick":[x,y]}  {"drag":[x1,y1,x2,y2]}  {"wheel":[x,y,notches]}  {"only":"wpf|legacy"} (skip unless the grid under test is that one)  {"closeall":1}  {"clip":"text with `r`n newlines"}
#   {"shot":"name"}  {"mods":"shift|ctrl"} (held during the next click/drag/wheel)  {"move":[x,y]}  {"title":"regex"}  {"sleepafter":ms}
#   x,y are relative to the grid window's top-left corner in pixels. "expect" is a regex the window title must match after the action.
# Output: PASS/FAIL lines, "TITLE" lines, and DONE at the end.
param([Parameter(Mandatory)][string]$Steps, [string]$Log = "C:\ci\out\grid-steps.log", [string]$Mode = "wpf")
$ErrorActionPreference = "Continue"
Add-Type -AssemblyName System.Windows.Forms, System.Drawing, Microsoft.VisualBasic
Add-Type @"
using System; using System.Text; using System.Collections.Generic; using System.Runtime.InteropServices;
public class GW {
  public delegate bool EnumProc(IntPtr h, IntPtr l);
  [DllImport("user32.dll")] static extern bool EnumWindows(EnumProc p, IntPtr l);
  [DllImport("user32.dll")] static extern int GetWindowText(IntPtr h, StringBuilder s, int n);
  [DllImport("user32.dll")] static extern bool IsWindowVisible(IntPtr h);
  [DllImport("user32.dll")] static extern bool GetWindowRect(IntPtr h, out RECT r);
  [DllImport("user32.dll")] static extern bool SetForegroundWindow(IntPtr h);
  [DllImport("user32.dll")] public static extern bool PostMessage(IntPtr h, uint msg, IntPtr w, IntPtr l);
  [DllImport("user32.dll")] public static extern bool SetCursorPos(int x, int y);
  [DllImport("user32.dll")] public static extern void mouse_event(uint f, uint dx, uint dy, int data, UIntPtr extra);
  [DllImport("user32.dll")] public static extern void keybd_event(byte vk, byte scan, uint flags, UIntPtr extra);
  [StructLayout(LayoutKind.Sequential)] public struct RECT { public int L, T, R, B; }
  public static IntPtr Find(string prefix, out string title) {
    IntPtr found = IntPtr.Zero; string t = null;
    EnumWindows((h, l) => { if (!IsWindowVisible(h)) return true; var sb = new StringBuilder(512); GetWindowText(h, sb, 512);
      if (sb.ToString().StartsWith(prefix)) { found = h; t = sb.ToString(); return false; } return true; }, IntPtr.Zero);
    title = t; return found;
  }
  public static int[] Rect(IntPtr h) { RECT r; GetWindowRect(h, out r); return new[] { r.L, r.T, r.R, r.B }; }
  public static void Front(IntPtr h) { SetForegroundWindow(h); }
}
"@
function Log($s) { Add-Content -Path $Log -Value $s; Write-Output $s }
Remove-Item $Log -ErrorAction SilentlyContinue
$plan = Get-Content $Steps -Raw | ConvertFrom-Json
$script:mods = ""
function WinInfo { $t = $null; $h = [GW]::Find("Selected:", [ref]$t); [pscustomobject]@{ H = $h; Title = $t } }
function ModDown { if ($script:mods -match "shift") { [GW]::keybd_event(0x10, 0, 0, [UIntPtr]::Zero) }; if ($script:mods -match "ctrl") { [GW]::keybd_event(0x11, 0, 0, [UIntPtr]::Zero) } }
function ModUp { if ($script:mods -match "shift") { [GW]::keybd_event(0x10, 0, 2, [UIntPtr]::Zero) }; if ($script:mods -match "ctrl") { [GW]::keybd_event(0x11, 0, 2, [UIntPtr]::Zero) }; $script:mods = "" }
function Abs($h, $xy) { $r = [GW]::Rect($h); @(($r[0] + [int]$xy[0]), ($r[1] + [int]$xy[1])) }
function Click($h, $xy, $kind) {
  $p = Abs $h $xy; [GW]::SetCursorPos($p[0], $p[1]); Start-Sleep -Milliseconds 60
  ModDown
  $down = if ($kind -eq "r") { 8 } else { 2 }; $up = if ($kind -eq "r") { 16 } else { 4 }
  [GW]::mouse_event($down, 0, 0, 0, [UIntPtr]::Zero); Start-Sleep -Milliseconds 40; [GW]::mouse_event($up, 0, 0, 0, [UIntPtr]::Zero)
  if ($kind -eq "d") { Start-Sleep -Milliseconds 60; [GW]::mouse_event(2, 0, 0, 0, [UIntPtr]::Zero); Start-Sleep -Milliseconds 40; [GW]::mouse_event(4, 0, 0, 0, [UIntPtr]::Zero) }
  ModUp
}
$i = 0; $fail = 0
foreach ($s in $plan) {
  $i++
  if ($s.only -and $s.only -ne $Mode) { continue }
  $name = if ($s.name) { $s.name } else { "step$i" }
  $w = WinInfo
  try {
    if ($s.waitwin) {
      $t0 = Get-Date
      while (-not $w.H -or $w.H -eq [IntPtr]::Zero) { if (((Get-Date) - $t0).TotalMilliseconds -gt $s.waitwin) { break }; Start-Sleep -Milliseconds 200; $w = WinInfo }
      if (-not $w.H -or $w.H -eq [IntPtr]::Zero) { Log "FAIL $name : grid window did not appear"; $fail++; continue }
      Start-Sleep -Milliseconds 800
      [GW]::Front($w.H); try { [Microsoft.VisualBasic.Interaction]::AppActivate($w.Title) } catch { }
      Start-Sleep -Milliseconds 400
    }
    elseif ($s.closeall) { for ($k = 0; $k -lt 5; $k++) { $x = WinInfo; if ($x.H -ne [IntPtr]::Zero) { [GW]::PostMessage($x.H, 0x10, [IntPtr]::Zero, [IntPtr]::Zero) | Out-Null; Start-Sleep -Milliseconds 600 } } }
    elseif ($s.clip) { [System.Windows.Forms.Clipboard]::SetText([string]$s.clip); Start-Sleep -Milliseconds 200 }
    elseif ($s.wait) { Start-Sleep -Milliseconds $s.wait }
    elseif ($s.keys) { [System.Windows.Forms.SendKeys]::SendWait([string]$s.keys); Start-Sleep -Milliseconds 350 }
    elseif ($s.click) { Click $w.H $s.click "l"; Start-Sleep -Milliseconds 300 }
    elseif ($s.dblclick) { Click $w.H $s.dblclick "d"; Start-Sleep -Milliseconds 300 }
    elseif ($s.rclick) { Click $w.H $s.rclick "r"; Start-Sleep -Milliseconds 300 }
    elseif ($s.mods) { $script:mods = [string]$s.mods }
    elseif ($s.move) { $p = Abs $w.H $s.move; [GW]::SetCursorPos($p[0], $p[1]); Start-Sleep -Milliseconds 200 }
    elseif ($s.drag) {
      $a = Abs $w.H $s.drag[0..1]; $b = Abs $w.H $s.drag[2..3]
      [GW]::SetCursorPos($a[0], $a[1]); Start-Sleep -Milliseconds 80; ModDown
      [GW]::mouse_event(2, 0, 0, 0, [UIntPtr]::Zero)
      for ($k = 1; $k -le 10; $k++) { [GW]::SetCursorPos([int]($a[0] + ($b[0] - $a[0]) * $k / 10), [int]($a[1] + ($b[1] - $a[1]) * $k / 10)); Start-Sleep -Milliseconds 30 }
      Start-Sleep -Milliseconds 100; [GW]::mouse_event(4, 0, 0, 0, [UIntPtr]::Zero); ModUp; Start-Sleep -Milliseconds 300
    }
    elseif ($s.wheel) {
      $p = Abs $w.H $s.wheel[0..1]; [GW]::SetCursorPos($p[0], $p[1]); Start-Sleep -Milliseconds 80; ModDown
      for ($k = 0; $k -lt [math]::Abs($s.wheel[2]); $k++) { [GW]::mouse_event(0x800, 0, 0, [int](120 * [math]::Sign($s.wheel[2])), [UIntPtr]::Zero); Start-Sleep -Milliseconds 40 }
      ModUp; Start-Sleep -Milliseconds 300
    }
    elseif ($s.shot) {
      $b = New-Object System.Drawing.Bitmap ([System.Windows.Forms.SystemInformation]::VirtualScreen.Width), ([System.Windows.Forms.SystemInformation]::VirtualScreen.Height)
      $g = [System.Drawing.Graphics]::FromImage($b); $g.CopyFromScreen(0, 0, 0, 0, $b.Size); $g.Dispose()
      $f = "C:\ci\out\grid-" + $s.shot + ".png"; $b.Save($f, [System.Drawing.Imaging.ImageFormat]::Png); $b.Dispose(); Log "SHOT $name $f"
    }
    $w = WinInfo
    if ($s.expect) {
      if ($w.Title -match [string]$s.expect) { Log "PASS $name | $($w.Title)" } else { Log "FAIL $name | wanted /$($s.expect)/ got '$($w.Title)'"; $fail++ }
    }
    elseif ($s.title) {
      if ($w.Title -match [string]$s.title) { Log "PASS $name | $($w.Title)" } else { Log "FAIL $name | wanted /$($s.title)/ got '$($w.Title)'"; $fail++ }
    }
    elseif ($s.keys -or $s.click -or $s.dblclick) { Log "TITLE $name | $($w.Title)" }
    if ($s.sleepafter) { Start-Sleep -Milliseconds $s.sleepafter }
  } catch { Log "FAIL $name : $($_.Exception.Message)"; $fail++ }
}
Log "DONE fail=$fail"
