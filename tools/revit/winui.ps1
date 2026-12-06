# Runs INSIDE the interactive desktop session (started by bridge-ui.ps1 through a one-shot scheduled task): see and drive the Windows desktop.
# Windows' equivalent of X11 xdotool + accessibility: UI Automation (element tree, names, buttons) + user32 (mouse) + SendKeys (keyboard) + a GDI screenshot.
# Parameters arrive in a JSON file ($ParamFile); the result is written as JSON to $P.out (a PNG goes to $P.png for `shot`).
param([Parameter(Mandatory)][string]$ParamFile)
$ErrorActionPreference = 'Stop'
$P = Get-Content $ParamFile -Raw | ConvertFrom-Json
Add-Type -AssemblyName UIAutomationClient, UIAutomationTypes, System.Windows.Forms, System.Drawing
Add-Type -Namespace W -Name U -MemberDefinition @'
[DllImport("user32.dll")] public static extern bool SetCursorPos(int x, int y);
[DllImport("user32.dll")] public static extern void mouse_event(uint f, uint dx, uint dy, uint d, UIntPtr e);
[DllImport("user32.dll")] public static extern bool SetForegroundWindow(IntPtr h);
[DllImport("user32.dll")] public static extern bool SetProcessDPIAware();
'@
[void][W.U]::SetProcessDPIAware()
$AE = [System.Windows.Automation.AutomationElement]; $TS = [System.Windows.Automation.TreeScope]

function Rect($e) { try { $r = $e.Current.BoundingRectangle; if ($r.IsEmpty -or [double]::IsInfinity($r.X)) { return $null }; return @([int]$r.X, [int]$r.Y, [int]$r.Width, [int]$r.Height) } catch { return $null } }
function Describe($e, $depth) {
  $c = $e.Current; $pats = @()
  try { foreach ($p in $e.GetSupportedPatterns()) { $pats += ($p.ProgrammaticName -replace 'Identifiers\.Pattern$|Pattern$', '') } } catch {}
  $h = @{ depth = $depth; type = ($c.ControlType.ProgrammaticName -replace '^ControlType\.', ''); name = $c.Name; id = $c.AutomationId; cls = $c.ClassName; rect = (Rect $e); enabled = $c.IsEnabled; offscreen = $c.IsOffscreen; patterns = $pats }
  try { $v = $e.GetCurrentPattern([System.Windows.Automation.ValuePattern]::Pattern); $h.value = $v.Current.Value } catch {}
  $h
}
function Win-Row($w, $owner) {
  $c = $w.Current; $pn = ''; try { $pn = (Get-Process -Id $c.ProcessId -ErrorAction Stop).ProcessName } catch {}
  $modal = $false; try { $modal = $w.GetCurrentPattern([System.Windows.Automation.WindowPattern]::Pattern).Current.IsModal } catch {}
  @{ name = $c.Name; cls = $c.ClassName; pid = $c.ProcessId; process = $pn; rect = (Rect $w); enabled = $c.IsEnabled; modal = $modal; offscreen = $c.IsOffscreen; handle = $c.NativeWindowHandle; owner = $owner }
}
function Top-Windows {
  $root = $AE::RootElement; $out = @()
  $isWin = New-Object System.Windows.Automation.PropertyCondition($AE::ControlTypeProperty, [System.Windows.Automation.ControlType]::Window)
  foreach ($w in $root.FindAll($TS::Children, [System.Windows.Automation.Condition]::TrueCondition)) {
    $c = $w.Current; if ($c.IsOffscreen -and -not $c.Name) { continue }
    $out += (Win-Row $w '')
    if ($c.ControlType -eq [System.Windows.Automation.ControlType]::Window) {   # dialogs owned by this window (Revit TaskDialogs, file dialogs, ...)
      foreach ($d in $w.FindAll($TS::Children, $isWin)) { $out += (Win-Row $d $c.Name) }
    }
  }
  $out
}
function Find-Window($pattern) {
  $root = $AE::RootElement
  foreach ($w in $root.FindAll($TS::Children, [System.Windows.Automation.Condition]::TrueCondition)) {
    if ($w.Current.Name -and $w.Current.Name -match $pattern) { return $w }
  }
  # an owned dialog can also sit below a main window
  foreach ($w in $root.FindAll($TS::Children, [System.Windows.Automation.Condition]::TrueCondition)) {
    foreach ($d in $w.FindAll($TS::Children, [System.Windows.Automation.Condition]::TrueCondition)) { if ($d.Current.Name -and $d.Current.Name -match $pattern) { return $d } }
  }
  $null
}
function Find-Element($scope, $name, $type) {
  # $type is a preference: TaskDialog buttons are "Pane"s (DirectUI), so fall back to any control type
  $cond = [System.Windows.Automation.Condition]::TrueCondition
  $exactT = $null; $partT = $null; $exactAny = $null; $partAny = $null
  foreach ($e in $scope.FindAll($TS::Descendants, $cond)) {
    $c = $e.Current; $t = ($c.ControlType.ProgrammaticName -replace '^ControlType\.', '')
    $isExact = ($c.Name -eq $name -or $c.AutomationId -eq $name); $isPart = ($c.Name -and $c.Name -like "*$name*")
    if (-not ($isExact -or $isPart)) { continue }
    if ($type -and $t -eq $type) { if ($isExact) { return $e } elseif (-not $partT) { $partT = $e } }
    else { if ($isExact -and -not $exactAny) { $exactAny = $e } elseif ($isPart -and -not $partAny) { $partAny = $e } }
  }
  if ($partT) { return $partT }; if ($exactAny) { return $exactAny }; $partAny
}
function Mouse-Click($x, $y, $double) {
  [void][W.U]::SetCursorPos($x, $y); Start-Sleep -Milliseconds 80
  $n = if ($double) { 2 } else { 1 }
  for ($i = 0; $i -lt $n; $i++) { [W.U]::mouse_event(0x2, 0, 0, 0, [UIntPtr]::Zero); [W.U]::mouse_event(0x4, 0, 0, 0, [UIntPtr]::Zero); Start-Sleep -Milliseconds 60 }
}
function Click-Element($e, $invoke) {
  if ($invoke) {   # InvokePattern; note a button that opens a modal dialog blocks Invoke until that closes, so the default is a real mouse click
    $e.GetCurrentPattern([System.Windows.Automation.InvokePattern]::Pattern).Invoke(); return 'invoked'
  }
  $r = Rect $e; if (-not $r) { throw 'element has no on-screen rectangle' }
  Mouse-Click ($r[0] + [int]($r[2] / 2)) ($r[1] + [int]($r[3] / 2)) $false; 'clicked'
}
function Shot($path, $rect, $grid) {
  $vs = [System.Windows.Forms.SystemInformation]::VirtualScreen
  if ($rect) { $x = $rect[0]; $y = $rect[1]; $w = $rect[2]; $h = $rect[3] } else { $x = $vs.X; $y = $vs.Y; $w = $vs.Width; $h = $vs.Height }
  $bmp = New-Object System.Drawing.Bitmap $w, $h
  $g = [System.Drawing.Graphics]::FromImage($bmp); $g.CopyFromScreen($x, $y, 0, 0, $bmp.Size)
  if ([int]$grid -gt 0) {   # coordinate grid with ABSOLUTE screen pixels at the crossings, so a reader of the picture can pick x,y for `click --at`
    $n = [int]$grid; $pen = New-Object System.Drawing.Pen ([System.Drawing.Color]::FromArgb(120, 255, 0, 255)), 1
    $font = New-Object System.Drawing.Font 'Consolas', 8; $bg = New-Object System.Drawing.SolidBrush ([System.Drawing.Color]::FromArgb(170, 255, 255, 255))
    for ($gx = 0; $gx -lt $w; $gx += $n) { $g.DrawLine($pen, $gx, 0, $gx, $h) }
    for ($gy = 0; $gy -lt $h; $gy += $n) { $g.DrawLine($pen, 0, $gy, $w, $gy) }
    for ($gx = 0; $gx -lt $w; $gx += $n) { for ($gy = 0; $gy -lt $h; $gy += $n) { $t = "$($x + $gx),$($y + $gy)"; $g.FillRectangle($bg, $gx + 1, $gy + 1, 7 * $t.Length, 12); $g.DrawString($t, $font, [System.Drawing.Brushes]::DarkMagenta, $gx + 1, $gy) } }
  }
  $g.Dispose(); $bmp.Save($path, [System.Drawing.Imaging.ImageFormat]::Png); $bmp.Dispose()
}
function Send-Text($t) { $esc = [regex]::Replace($t, '[+^%~(){}\[\]]', '{$0}'); [System.Windows.Forms.SendKeys]::SendWait($esc) }


# ---- verified actions: do something, then PROVE it worked through channels independent of how we did it; if not proven, try the next actuator ----
# Channels: (1) the dialog window is gone (UI Automation), (2) Revit's own journal (%LOCALAPPDATA%\Autodesk\Revit\<year>\Journals\journal.NNNN.txt, written within seconds)
# shows the expected lines after the action (TaskDialogResult, add-in loaded, ...). Actuators, in order: uia-click (mouse click at the element's rectangle),
# keys (SendKeys), rel-click (click at a position relative to the dialog), each only if the action defines what it needs.
function Journal-File { Get-ChildItem "$env:LOCALAPPDATA\Autodesk\Revit\*\Journals\journal.*.txt" -ErrorAction SilentlyContinue | Sort-Object LastWriteTime -Descending | Select-Object -First 1 }
function Journal-Mark { $f = Journal-File; if ($f) { @{ path = $f.FullName; len = $f.Length } } else { $null } }
function Journal-Read($path, $from) {
  try { $fs = New-Object IO.FileStream($path, 'Open', 'Read', 'ReadWrite'); try { if ($from -gt 0) { [void]$fs.Seek($from, 'Begin') }; $sr = New-Object IO.StreamReader($fs, [Text.Encoding]::Default); $sr.ReadToEnd() } finally { $fs.Dispose() } } catch { '' }
}
function Journal-Since($mark) {
  if (-not $mark) { return '' }
  $f = Journal-File; if (-not $f) { return '' }
  if ($f.FullName -ne $mark.path) { return (Journal-Read $f.FullName 0) }   # Revit restarted meanwhile: new file
  Journal-Read $mark.path $mark.len
}
function Journal-LastDialog {   # the LAST TaskDialog block Revit logged: text, internal id (if it has one) and buttons (exact data for writing rules)
  $f = Journal-File; if (-not $f) { return $null }
  $from = [Math]::Max(0, $f.Length - 60000); $t = Journal-Read $f.FullName $from
  $i = $t.LastIndexOf('< TaskDialog "'); if ($i -lt 0) { return $null }
  $blk = $t.Substring($i); $nl = [regex]::Match($blk, "(?m)\r?\n(?! ?'(?:Id|Custom|Common|Default|\d{4}))"); if ($nl.Success -and $nl.Index -gt 0) { $blk = $blk.Substring(0, $nl.Index) }
  $text = [regex]::Match($blk, '< TaskDialog "([^"\r\n]*)"').Groups[1].Value
  $id = [regex]::Match($blk, "'Id : ([^\r\n]*)").Groups[1].Value.Trim()
  $btn = @([regex]::Matches($blk, "'(\d+) : ([^\r\n]+)") | ForEach-Object { "$($_.Groups[1].Value) $($_.Groups[2].Value.Trim())" })
  $common = [regex]::Match($blk, "'CommonButtons : ([^\r\n]*)").Groups[1].Value.Trim()
  @{ text = $text; id = $id; buttons = $(if ($btn.Count) { $btn } else { @($common) }); default = [regex]::Match($blk, "'DefaultButton : ([^\r\n]*)").Groups[1].Value.Trim() }
}
function Verify-Action($a, $mark, $seconds) {
  $end = (Get-Date).AddSeconds($seconds); $gone = $false; $jtext = ''; $jhit = $null
  while ((Get-Date) -lt $end) {
    $gone = -not (Find-Window $a.window)
    $jtext = Journal-Since $mark
    if ($a.journal) { $jhit = $false; foreach ($rx in $a.journal) { if ($jtext -match $rx) { $jhit = $true } } }
    if ($gone -and ($jhit -or -not $a.journal)) { break }
    Start-Sleep -Milliseconds 400
  }
  $lines = @(); if ($a.journal) { foreach ($l in ($jtext -split "`n")) { foreach ($rx in $a.journal) { if ($l -match $rx) { $lines += $l.Trim().Substring(0, [Math]::Min(160, $l.Trim().Length)); break } } } }
  $strength = if ($gone -and $jhit) { 'strong: dialog gone + journal confirms' } elseif ($gone -and -not $a.journal) { 'ok: dialog gone (this action has no journal check defined)' } elseif ($gone) { 'weak: dialog gone, journal shows nothing yet' } else { 'none: dialog still open' }
  @{ ok = $gone; strength = $strength; gone = $gone; journalConfirmed = $jhit; journalLines = @($lines | Select-Object -First 4) }
}
function Do-Action($a) {
  $mark = Journal-Mark; $w = Find-Window $a.window
  if (-not $w) { return @{ ok = $false; state = 'dialog-not-present'; tried = @() } }
  $jd = Journal-LastDialog; $tried = @(); $acts = if ($a.actuators) { @($a.actuators) } else { @('uia-click', 'keys', 'rel-click') }
  foreach ($act in $acts) {
    $w = Find-Window $a.window; if (-not $w) { break }
    $res = @{ actuator = $act }
    try {
      switch ($act) {
        'uia-click' { $b = Find-Element $w $a.button 'Button'; if (-not $b -or -not $b.Current.IsEnabled) { throw "no enabled control '$($a.button)' in UI Automation" }; [void](Click-Element $b $false); $res.did = 'mouse click at the control rectangle' }
        'keys' { if (-not $a.keys) { throw 'this action defines no keys' }; [void][W.U]::SetForegroundWindow([IntPtr]$w.Current.NativeWindowHandle); Start-Sleep -Milliseconds 250; [System.Windows.Forms.SendKeys]::SendWait($a.keys); $res.did = "keys $($a.keys)" }
        'rel-click' { if (-not $a.rel) { throw 'this action defines no relative position' }; $r = Rect $w; Mouse-Click ($r[0] + [int]($r[2] * $a.rel[0])) ($r[1] + [int]($r[3] * $a.rel[1])) $false; $res.did = "click at $($a.rel -join ',') of the dialog" }
        default { throw "unknown actuator $act" }
      }
    } catch { $res.error = $_.Exception.Message; $tried += $res; continue }
    $v = Verify-Action $a $mark ([int]$(if ($a.verifySeconds) { $a.verifySeconds } else { 8 }))
    $res.verify = $v; $tried += $res
    if ($v.ok) { return @{ ok = $true; actuator = $act; strength = $v.strength; journalLines = $v.journalLines; journalDialog = $jd; tried = $tried } }
  }
  if (-not (Find-Window $a.window)) { $v = Verify-Action $a $mark 2; return @{ ok = $true; actuator = 'dialog closed meanwhile'; strength = $v.strength; journalLines = $v.journalLines; journalDialog = $jd; tried = $tried } }
  @{ ok = $false; state = 'not-verified: no actuator made the dialog go away'; journalDialog = $jd; tried = $tried }
}

# ---- autopilot: press known buttons on known dialogs, for as long as asked (rules: [{window: regex, button: name}]) ----
function Autopilot($rules, $seconds, $stopFile, $logFile) {
  $end = (Get-Date).AddSeconds($seconds); $seen = @{}; $dir = Split-Path $logFile
  "$(Get-Date -f s) autopilot start, $($rules.Count) rules, $seconds s" | Add-Content $logFile
  while ((Get-Date) -lt $end -and -not (Test-Path $stopFile)) {
    foreach ($r in $rules) {
      $w = $null; try { $w = Find-Window $r.window } catch {}
      if (-not $w) { continue }
      $wn = $w.Current.Name
      $key = "act|$wn|$($r.name)"
      $res = Do-Action $r
      $how = ($res.tried | ForEach-Object { if ($_.error) { "$($_.actuator): $($_.error)" } else { "$($_.actuator): $($_.did) -> $($_.verify.strength)" } }) -join ' | '
      if ($res.ok) { "$(Get-Date -f s) ACTION $($r.name) '$wn': OK via $($res.actuator) [$($res.strength)] $how" | Add-Content $logFile; Start-Sleep -Milliseconds 800 }
      elseif (-not $seen[$key]) { $seen[$key] = 1; "$(Get-Date -f s) UNHANDLED '$wn' (action $($r.name)): $($res.state). Tried: $how. Run: revit ui look" | Add-Content $logFile }
    }
    # any other dialog the rules do not know: do not guess, record it with a picture so an agent (or the user) can decide
    foreach ($d in (Top-Windows)) {
      if (($d.owner -eq '' -and -not $d.modal) -or $d.offscreen -or -not $d.rect -or $d.rect[0] -gt 5000) { continue }
      $known = $false; foreach ($r in $rules) { if ($d.name -match $r.window) { $known = $true } }
      if ($known) { continue }
      $k = "$($d.name)|$($d.rect -join ',')"
      if (-not $seen[$k]) { $seen[$k] = 1; $png = Join-Path $dir ("unhandled-" + (Get-Date -f HHmmss) + ".png"); try { Shot $png $d.rect 0 } catch {}
        "$(Get-Date -f s) UNHANDLED dialog '$($d.name)' at $($d.rect -join ',') (x,y,w,h), no rule matches. Run: revit ui look   (picture on the target: $png)" | Add-Content $logFile }
    }
    Start-Sleep -Milliseconds 700
  }
  "$(Get-Date -f s) autopilot end" | Add-Content $logFile
  Remove-Item $stopFile -ErrorAction SilentlyContinue
}

$res = @{ ok = $true }
try {
  switch ($P.cmd) {
    'windows' { $res.windows = @(Top-Windows | Where-Object { -not $_.offscreen -or $_.modal }) }
    'tree' {
      $w = Find-Window $P.window; if (-not $w) { throw "no window matching '$($P.window)'" }
      $rows = New-Object System.Collections.ArrayList; [void]$rows.Add((Describe $w 0))
      $walk = $null
      $walk = { param($el, $d) if ($d -gt [int]$P.depth -or $rows.Count -ge 600) { return }
        foreach ($k in $el.FindAll($TS::Children, [System.Windows.Automation.Condition]::TrueCondition)) { [void]$rows.Add((Describe $k $d)); & $walk $k ($d + 1) } }
      & $walk $w 1; $res.window = $w.Current.Name; $res.elements = @($rows)
    }
    'click' {
      $scope = if ($P.window) { Find-Window $P.window } else { $AE::RootElement }; if (-not $scope) { throw "no window matching '$($P.window)'" }
      if ($P.at) { Mouse-Click ([int]$P.at[0]) ([int]$P.at[1]) ([bool]$P.double); $res.did = "clicked at $($P.at -join ',')" }
      else { $e = Find-Element $scope $P.name $P.type; if (-not $e) { throw "no element named '$($P.name)'" }; $res.did = Click-Element $e ([bool]$P.invoke); $res.element = $e.Current.Name }
    }
    'type' { if ($P.window) { $w = Find-Window $P.window; if ($w) { [void][W.U]::SetForegroundWindow([IntPtr]$w.Current.NativeWindowHandle); Start-Sleep -Milliseconds 200 } }; Send-Text $P.text; $res.did = 'typed' }
    'keys' { if ($P.window) { $w = Find-Window $P.window; if ($w) { [void][W.U]::SetForegroundWindow([IntPtr]$w.Current.NativeWindowHandle); Start-Sleep -Milliseconds 200 } }; [System.Windows.Forms.SendKeys]::SendWait($P.keys); $res.did = 'keys sent' }
    'focus' { $w = Find-Window $P.window; if (-not $w) { throw "no window matching '$($P.window)'" }; [void][W.U]::SetForegroundWindow([IntPtr]$w.Current.NativeWindowHandle); $res.did = 'focused' }
    'shot' {
      $rect = $null; if ($P.window) { $w = Find-Window $P.window; if (-not $w) { throw "no window matching '$($P.window)'" }; $rect = Rect $w }
      Shot $P.png $rect $P.grid; $res.png = $P.png
    }
    'act' { $res = Do-Action $P.action; $res.name = $P.action.name }
    'look' {   # everything an agent needs when automation by name fails: picture (optionally gridded), windows with rectangles, dialogs with their controls
      Shot $P.png $null $P.grid; $res.png = $P.png
      $wins = @(Top-Windows | Where-Object { -not $_.offscreen -and $_.rect }); $res.windows = $wins
      $dlgs = @(); foreach ($d in $wins) { if ($d.owner -or $d.modal) {
        $el = Find-Window ('^' + [regex]::Escape($d.name) + '$'); if (-not $el) { continue }
        $rows = @(); foreach ($k in $el.FindAll($TS::Descendants, [System.Windows.Automation.Condition]::TrueCondition)) { if ($rows.Count -ge 60) { break }; $rows += (Describe $k 1) }
        $dlgs += @{ window = $d.name; rect = $d.rect; modal = $d.modal; controls = $rows } } }
      $res.dialogs = $dlgs
    }
    'autopilot' { Autopilot $P.rules ([int]$P.seconds) $P.stopFile $P.log; $res.did = 'autopilot ended' }
    default { throw "unknown command $($P.cmd)" }
  }
} catch { $res.ok = $false; $res.error = $_.Exception.Message }
[IO.File]::WriteAllText($P.out, ($res | ConvertTo-Json -Depth 8 -Compress), (New-Object Text.UTF8Encoding($false)))
