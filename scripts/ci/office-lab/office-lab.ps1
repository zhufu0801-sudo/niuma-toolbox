# Office lab: opens Word / Excel / PowerPoint and reports, second by second, whether the toolbox tab is at the top.
# Windows PowerShell 5.1, ASCII only (labels are read from the manifest at run time).
# It refuses to start a case while Office is already open, and it only closes the Office processes it started.
# Steps (-Plan, comma separated):
#   env, state            what the machine and the Office registration look like
#   register, unregister  the starter (per-user COM add-in)
#   cfg:key=value         one line of starter.cfg (visible, close, delayMs, holdMs, tries)
#   variant:as|v1|v0|v0h  which helper files the starter opens: as = with the auto-show property, v1 = pane shown,
#                         v0 = pane not shown, v0h = v0 and the Excel helper workbook is a hidden workbook
#   w-/x-/p-plain[-n]     open a plain document;  ...-start[-n]  open the helper file itself;
#   ...-starter[-n]       open a plain document while the starter is registered;  ...-none[-n]  start without a document
#   path:alt, path:orig   run the starter from a folder with Chinese characters and a space, and back
#   click:1, click:0      in the cases that follow, once the tab is there: select it and press its first button (opens the side pane)
#   hklm, clear           test machine only (-AllowKill)
param(
  [string]$AppDir = '',
  [string]$LabDir = $PSScriptRoot,
  [Parameter(Mandatory = $true)][string]$OutDir,
  [string]$Plan = 'env,state',
  [int]$WaitSec = 32,
  [switch]$AllowKill
)
$ErrorActionPreference = 'Continue'
New-Item -ItemType Directory -Force -Path $OutDir | Out-Null
$logPath = Join-Path $OutDir 'lab-log.txt'
$utf8 = New-Object System.Text.UTF8Encoding($false)
$script:shotIndex = 1
function Log([string]$text) {
  $line = (Get-Date).ToString('HH:mm:ss') + ' ' + $text
  [IO.File]::AppendAllText($logPath, $line + "`r`n", $utf8)
}
Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
Add-Type -AssemblyName UIAutomationClient
Add-Type -AssemblyName UIAutomationTypes
Add-Type -TypeDefinition @'
using System; using System.Text; using System.Collections.Generic; using System.Runtime.InteropServices;
public static class LabWin {
  public delegate bool EnumProc(IntPtr h, IntPtr l);
  [DllImport("user32.dll")] static extern bool EnumWindows(EnumProc cb, IntPtr l);
  [DllImport("user32.dll")] static extern uint GetWindowThreadProcessId(IntPtr h, out uint pid);
  [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern int GetClassName(IntPtr h, StringBuilder sb, int n);
  [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern int GetWindowText(IntPtr h, StringBuilder sb, int n);
  [DllImport("user32.dll")] static extern bool IsWindowVisible(IntPtr h);
  [DllImport("user32.dll")] static extern bool GetWindowRect(IntPtr h, out RECT r);
  [DllImport("user32.dll")] public static extern bool PostMessage(IntPtr h, uint msg, IntPtr w, IntPtr l);
  [DllImport("user32.dll")] public static extern bool SetForegroundWindow(IntPtr h);
  [StructLayout(LayoutKind.Sequential)] public struct RECT { public int L, T, R, B; }
  public class Win { public IntPtr H; public uint Pid; public string Cls; public string Title; public bool Visible; public int X, Y, W, Ht; }
  public static List<Win> List() {
    var list = new List<Win>();
    EnumWindows(delegate(IntPtr h, IntPtr l) {
      uint pid; GetWindowThreadProcessId(h, out pid);
      var c = new StringBuilder(256); GetClassName(h, c, 256);
      var t = new StringBuilder(512); GetWindowText(h, t, 512);
      RECT r; GetWindowRect(h, out r);
      list.Add(new Win { H = h, Pid = pid, Cls = c.ToString(), Title = t.ToString(), Visible = IsWindowVisible(h), X = r.L, Y = r.T, W = r.R - r.L, Ht = r.B - r.T });
      return true;
    }, IntPtr.Zero);
    return list;
  }
}
'@
$apps = @{
  word       = @{ exe = 'Winword.exe';  proc = 'WINWORD';  cls = 'OpusApp';       progId = 'Word.Application';       ext = 'docx' }
  excel      = @{ exe = 'excel.exe';    proc = 'EXCEL';    cls = 'XLMAIN';        progId = 'Excel.Application';      ext = 'xlsx' }
  powerpoint = @{ exe = 'powerpnt.exe'; proc = 'POWERPNT'; cls = 'PPTFrameClass'; progId = 'PowerPoint.Application'; ext = 'pptx' }
}
$officeNames = @('WINWORD', 'EXCEL', 'POWERPNT')
# Without -AppDir: find the installed toolbox through its Office registration (the install folder may have a name
# that cannot be typed on a plain command line).
if (-not $AppDir) {
  $dev = Get-ItemProperty -Path 'HKCU:\Software\Microsoft\Office\16.0\WEF\Developer' -ErrorAction SilentlyContinue
  if ($dev) { foreach ($p in $dev.PSObject.Properties) { if ([string]$p.Value -like '*\generated\office-manifest.xml') { $AppDir = Split-Path -Parent (Split-Path -Parent ([string]$p.Value)) } } }
  if (-not $AppDir) { Log 'The toolbox is not registered for Office on this computer.'; [IO.File]::WriteAllText((Join-Path $OutDir 'done.txt'), 'done', $utf8); exit 1 }
}
$generated = Join-Path $AppDir 'generated'
$starterDir = Join-Path $generated 'office-starter'
$script:activeDir = $starterDir   # where the registered starter runs from (path:alt changes it)
$script:dialogLogged = $false
$script:clickOpen = $false
$starterClsid = '{3C0E6B5E-6C1B-4B1E-9C55-0FF1CE7001B1}'
$starterProgId = 'OfficeToolbox.Starter'
function Get-Labels {
  $labels = New-Object System.Collections.Generic.List[string]
  try {
    [xml]$m = Get-Content -LiteralPath (Join-Path $generated 'office-manifest.xml') -Raw -Encoding UTF8
    $labels.Add($m.OfficeApp.DisplayName.DefaultValue)
    foreach ($o in @($m.OfficeApp.DisplayName.Override)) { if ($o -and $o.Value) { $labels.Add($o.Value) } }
    foreach ($s in @($m.OfficeApp.VersionOverrides.Resources.ShortStrings.String)) {
      if ($s.id -eq 'Tab.Label') { $labels.Add($s.DefaultValue); foreach ($o in @($s.Override)) { if ($o -and $o.Value) { $labels.Add($o.Value) } } }
    }
  } catch { Log ('labels: could not read the manifest: ' + $_.Exception.Message) }
  return @($labels | Where-Object { $_ } | Select-Object -Unique)
}
function Get-ButtonLabels {
  $labels = New-Object System.Collections.Generic.List[string]
  try {
    [xml]$m = Get-Content -LiteralPath (Join-Path $generated 'office-manifest.xml') -Raw -Encoding UTF8
    foreach ($s in @($m.OfficeApp.VersionOverrides.Resources.ShortStrings.String)) {
      if ($s.id -eq 'Open.Label') { $labels.Add($s.DefaultValue); foreach ($o in @($s.Override)) { if ($o -and $o.Value) { $labels.Add($o.Value) } } }
    }
  } catch {}
  return @($labels | Where-Object { $_ } | Select-Object -Unique)
}
function Get-OfficeExe([string]$exe) {
  $p = Get-ItemProperty -Path ('HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\' + $exe) -ErrorAction SilentlyContinue
  if ($p -and $p.'(default)') { return $p.'(default)' }
  return $null
}
function Get-OfficeProcs { @(Get-Process -Name $officeNames -ErrorAction SilentlyContinue) }
function Get-Wins([int[]]$procIds) { @([LabWin]::List() | Where-Object { $_.Visible -and $_.W -gt 1 -and $_.Ht -gt 1 -and ($procIds -contains [int]$_.Pid) }) }
function Save-Image($bmp, [string]$name, [long]$quality) {
  $codec = [System.Drawing.Imaging.ImageCodecInfo]::GetImageEncoders() | Where-Object { $_.MimeType -eq 'image/jpeg' }
  $ep = New-Object System.Drawing.Imaging.EncoderParameters(1)
  $ep.Param[0] = New-Object System.Drawing.Imaging.EncoderParameter([System.Drawing.Imaging.Encoder]::Quality, $quality)
  $file = $script:shotIndex.ToString('000') + '-' + $name + '.jpg'; $script:shotIndex++
  $bmp.Save((Join-Path $OutDir $file), $codec, $ep)
  Log ('SHOT ' + $file)
}
function Save-Shot([string]$name) {
  try {
    $vs = [System.Windows.Forms.SystemInformation]::VirtualScreen
    $bmp = New-Object System.Drawing.Bitmap($vs.Width, $vs.Height)
    $g = [System.Drawing.Graphics]::FromImage($bmp); $g.CopyFromScreen($vs.Left, $vs.Top, 0, 0, $bmp.Size); $g.Dispose()
    $maxW = 1280
    if ($bmp.Width -gt $maxW) { $small = New-Object System.Drawing.Bitmap($bmp, $maxW, [int]($bmp.Height * $maxW / $bmp.Width)); $bmp.Dispose(); $bmp = $small }
    Save-Image $bmp $name 55; $bmp.Dispose()
  } catch { Log ('SHOT-FAILED ' + $name + ' ' + $_.Exception.Message) }
}
# The top strip of one window at full size, so the tab names can be read.
function Save-Top([string]$name, $win) {
  try {
    $h = [Math]::Min(230, $win.Ht); if ($win.W -lt 50 -or $h -lt 50) { return }
    $bmp = New-Object System.Drawing.Bitmap($win.W, $h)
    $g = [System.Drawing.Graphics]::FromImage($bmp); $g.CopyFromScreen($win.X, $win.Y, 0, 0, $bmp.Size); $g.Dispose()
    Save-Image $bmp ($name + '-top') 70; $bmp.Dispose()
  } catch { Log ('TOP-FAILED ' + $name + ' ' + $_.Exception.Message) }
}
function Get-Element($hwnd) { try { [System.Windows.Automation.AutomationElement]::FromHandle($hwnd) } catch { $null } }
function Find-Type($el, $type) {
  $c = New-Object System.Windows.Automation.PropertyCondition([System.Windows.Automation.AutomationElement]::ControlTypeProperty, $type)
  try { @($el.FindAll([System.Windows.Automation.TreeScope]::Descendants, $c)) } catch { @() }
}
# The names of the tabs at the top of one window, and which one is selected.
function Get-TabState($hwnd) {
  $names = @(); $selected = ''
  $el = Get-Element $hwnd
  if ($el) {
    foreach ($t in (Find-Type $el ([System.Windows.Automation.ControlType]::TabItem))) {
      try {
        $n = $t.Current.Name; $names += $n
        $p = $null
        if (-not $selected -and $t.TryGetCurrentPattern([System.Windows.Automation.SelectionItemPattern]::Pattern, [ref]$p)) { if ($p.Current.IsSelected) { $selected = $n } }
      } catch {}
    }
  }
  return @{ Names = $names; Selected = $selected }
}
# Select the toolbox tab and press its "open" button, the way a person clicks it.
function Invoke-OpenButton($hwnd, [string[]]$tabLabels, [string[]]$buttonLabels) {
  $el = Get-Element $hwnd; if (-not $el) { return 'click: no window element' }
  $tab = $null
  foreach ($t in (Find-Type $el ([System.Windows.Automation.ControlType]::TabItem))) { try { if ($tabLabels -contains $t.Current.Name) { $tab = $t; break } } catch {} }
  if (-not $tab) { return 'click: tab not found' }
  $p = $null
  try {
    if ($tab.TryGetCurrentPattern([System.Windows.Automation.SelectionItemPattern]::Pattern, [ref]$p)) { $p.Select() }
    elseif ($tab.TryGetCurrentPattern([System.Windows.Automation.InvokePattern]::Pattern, [ref]$p)) { $p.Invoke() }
    else { return 'click: the tab cannot be selected by automation' }
  } catch { return ('click: selecting the tab failed: ' + $_.Exception.Message) }
  Start-Sleep -Milliseconds 1500
  $btn = $null; $names = @()
  foreach ($b in (Find-Type $el ([System.Windows.Automation.ControlType]::Button))) { try { $n = $b.Current.Name; $names += $n; if ($buttonLabels -contains $n) { $btn = $b; break } } catch {} }
  if (-not $btn) { return ('click: tab selected, button not found. Buttons: ' + (($names | Select-Object -First 45) -join ' | ')) }
  try {
    if ($btn.TryGetCurrentPattern([System.Windows.Automation.InvokePattern]::Pattern, [ref]$p)) { $p.Invoke(); return ('click: pressed "' + $btn.Current.Name + '"') }
    return 'click: the button cannot be pressed by automation'
  } catch { return ('click: pressing failed: ' + $_.Exception.Message) }
}
# What a dialog offers: its buttons, links and text. Needed to script the next run.
function Write-Controls($hwnd, [string]$prefix) {
  $el = Get-Element $hwnd; if (-not $el) { Log ($prefix + ' (no automation element)'); return }
  $n = 0
  foreach ($type in @([System.Windows.Automation.ControlType]::Button, [System.Windows.Automation.ControlType]::Hyperlink, [System.Windows.Automation.ControlType]::Text, [System.Windows.Automation.ControlType]::CheckBox)) {
    foreach ($e in (Find-Type $el $type)) {
      if ($n -ge 60) { break }
      try { $c = $e.Current; if ($c.Name) { Log ($prefix + ' ' + $c.ControlType.ProgrammaticName.Replace('ControlType.', '') + ' "' + $c.Name + '" id=' + $c.AutomationId + ' enabled=' + $c.IsEnabled); $n++ } } catch {}
    }
  }
}
function Write-Named($hwnd, [string[]]$labels, [string]$prefix) {
  $el = Get-Element $hwnd; if (-not $el) { return $false }
  $pane = $false
  foreach ($label in $labels) {
    $c = New-Object System.Windows.Automation.PropertyCondition([System.Windows.Automation.AutomationElement]::NameProperty, $label)
    try {
      foreach ($e in @($el.FindAll([System.Windows.Automation.TreeScope]::Descendants, $c))) {
        $cur = $e.Current; $type = $cur.ControlType.ProgrammaticName.Replace('ControlType.', '')
        Log ($prefix + ' element named "' + $label + '": ' + $type + ' class=' + $cur.ClassName)
        if ($cur.ClassName -eq 'NetUInetpane') { $pane = $true }   # the side pane
      }
    } catch {}
  }
  return $pane
}
function Write-ComInfo([string]$progId) {
  $job = Start-Job -ArgumentList $progId -ScriptBlock {
    param($progId)
    try {
      $o = [Runtime.InteropServices.Marshal]::GetActiveObject($progId)
      'caption: ' + $o.Caption
      try { foreach ($a in $o.COMAddIns) { 'com add-in: ' + $a.ProgId + ' connect=' + $a.Connect } } catch { 'COMAddIns failed: ' + $_.Exception.Message }
      foreach ($coll in @('Documents', 'Workbooks', 'Presentations')) {
        try { $c = $o.$coll; $n = $c.Count; if ($null -ne $n) { $names = @(); foreach ($d in $c) { $names += $d.Name }; $coll + ': ' + $n + ' (' + ($names -join ', ') + ')' } } catch {}
      }
    } catch { 'not reachable: ' + $_.Exception.Message }
  }
  if (Wait-Job $job -Timeout 25) { foreach ($l in @(Receive-Job $job)) { Log ('  com ' + $l) } } else { Log '  com: no answer in 25 s'; Stop-Job $job }
  Remove-Job $job -Force -ErrorAction SilentlyContinue
}
function Get-StarterLog {
  $p = Join-Path $script:activeDir 'starter.log'
  if (Test-Path -LiteralPath $p) { return @(Get-Content -LiteralPath $p -Encoding UTF8) }
  return @()
}
function Write-AddinKeys([string]$prefix) {
  foreach ($h in @('Word', 'Excel', 'PowerPoint')) {
    $k = 'HKCU:\Software\Microsoft\Office\' + $h + '\Addins\' + $starterProgId
    $v = Get-ItemProperty -Path $k -ErrorAction SilentlyContinue
    if ($v) { Log ($prefix + $h + ' starter LoadBehavior=' + $v.LoadBehavior) }
  }
}
function Run-Case([string]$name, [string]$appKey, [string]$doc, [int]$wait, [string[]]$labels) {
  $a = $apps[$appKey]
  Log ''
  Log ('=== CASE ' + $name + ' (' + $appKey + ', ' + $(if ($doc) { Split-Path -Leaf $doc } else { 'no document' }) + ') ===')
  if ((Get-OfficeProcs).Count) { Log 'SKIPPED: Office is already running. Close it first; this script never closes windows it did not open.'; return }
  $exe = Get-OfficeExe $a.exe; if (-not $exe) { Log ('SKIPPED: ' + $a.exe + ' is not installed.'); return }
  if ($AllowKill) {
    # A test machine ends Office by force now and then; remove what Office remembers about that, so the next start has no recovery questions.
    foreach ($n in @('Word', 'Excel', 'PowerPoint')) { foreach ($sub in @('StartupItems', 'DocumentRecovery', 'DisabledItems', 'CrashingAddinList')) { Remove-Item -Path ('HKCU:\Software\Microsoft\Office\16.0\' + $n + '\Resiliency\' + $sub) -Recurse -Force -ErrorAction SilentlyContinue } }
  }
  $logBefore = (Get-StarterLog).Count
  $docKey = ''; if ($doc) { $docKey = [IO.Path]::GetFileNameWithoutExtension($doc) } else { $wait = $wait + 10 }
  if ($doc) { Start-Process -FilePath $exe -ArgumentList ('"' + $doc + '"') } else { Start-Process -FilePath $exe }
  $t0 = Get-Date; $open = @{}; $firstTab = $null; $goneAt = $null; $present = $false; $selected = ''; $shots = @(6, 12, 20); $main = $null; $tabs = @(); $escSent = $false; $clicked = $false
  while ($true) {
    Start-Sleep -Seconds 2
    $elapsed = [int]((Get-Date) - $t0).TotalSeconds
    $procIds = @((Get-OfficeProcs) | ForEach-Object { $_.Id })
    $wins = Get-Wins $procIds
    $now = @{}
    foreach ($w in $wins) {
      $k = [string]$w.H; $now[$k] = 1
      if (-not $open.ContainsKey($k)) {
        $open[$k] = $w
        Log ('  +' + $elapsed + 's window class=' + $w.Cls + ' title="' + $w.Title + '" ' + $w.W + 'x' + $w.Ht + ' at ' + $w.X + ',' + $w.Y)
        if ($w.Cls -eq 'NUIDialog') {
          # The sign-in window of an Office that is not activated. Write down once what it offers, then ask it to close (no sign-in).
          if (-not $script:dialogLogged) { Write-Controls $w.H '    offers'; $script:dialogLogged = $true }
          [void][LabWin]::PostMessage($w.H, 0x0010, [IntPtr]::Zero, [IntPtr]::Zero); Log '    asked the sign-in window to close'
        }
      }
    }
    foreach ($k in @($open.Keys)) { if (-not $now.ContainsKey($k)) { Log ('  +' + $elapsed + 's window gone: class=' + $open[$k].Cls + ' title="' + $open[$k].Title + '"'); $open.Remove($k) } }
    # The window to read: the one that shows the document of this case; otherwise the first main window.
    $mains = @($wins | Where-Object { $_.Cls -eq $a.cls })
    $main = $null
    if ($docKey) { $main = $mains | Where-Object { $_.Title -like ($docKey + '*') } | Select-Object -First 1 }
    if (-not $main) { $main = $mains | Select-Object -First 1 }
    if ($main) {
      $ts = Get-TabState $main.H
      $has = @($ts.Names | Where-Object { $labels -contains $_ }).Count -gt 0
      if ($has -and -not $present) { if (-not $firstTab) { $firstTab = $elapsed }; Log ('  +' + $elapsed + 's TOOLBOX TAB IS THERE') }
      if (-not $has -and $present) { $goneAt = $elapsed; Log ('  +' + $elapsed + 's TOOLBOX TAB IS GONE') }
      $present = $has; $tabs = $ts.Names
      if ($ts.Selected -and $ts.Selected -ne $selected) { Log ('  +' + $elapsed + 's selected tab: ' + $ts.Selected); $selected = $ts.Selected }
      if (-not $doc -and -not $escSent -and $elapsed -ge 16) {
        # Started without a document: Office shows its start screen. Esc leaves it for an empty document, as a person would.
        [void][LabWin]::SetForegroundWindow($main.H); Start-Sleep -Milliseconds 400
        try { [System.Windows.Forms.SendKeys]::SendWait('{ESC}') } catch { Log ('  Esc failed: ' + $_.Exception.Message) }
        $escSent = $true; Log ('  +' + $elapsed + 's pressed Esc to leave the start screen')
      }
    }
    if ($script:clickOpen -and -not $clicked -and $present -and $main -and $elapsed -ge 22) {
      $clicked = $true
      Log ('  +' + $elapsed + 's ' + (Invoke-OpenButton $main.H $labels $buttonLabels))
      $wait = [Math]::Max($wait, $elapsed + 16); $shots = @(($elapsed + 6), ($elapsed + 12))
    }
    if ($shots.Count -and $elapsed -ge $shots[0]) { Save-Shot ($name + '-' + $elapsed + 's'); $shots = @($shots | Select-Object -Skip 1) }
    if ($elapsed -ge $wait) { break }
  }
  $pane = $false
  if ($main) {
    Log ('  tabs at the end: ' + ($tabs -join ' | ') + '   selected: ' + $selected)
    $pane = Write-Named $main.H $labels '  '
  } else { Log ('  no main window of class ' + $a.cls) }
  Save-Shot ($name + '-end')
  Write-ComInfo $a.progId
  $hasTab = @($tabs | Where-Object { $labels -contains $_ }).Count -gt 0
  # Close what this case opened.
  foreach ($p in (Get-OfficeProcs)) { try { [void]$p.CloseMainWindow() } catch {} }
  $deadline = (Get-Date).AddSeconds(12)
  while ((Get-OfficeProcs).Count -and (Get-Date) -lt $deadline) { Start-Sleep -Seconds 1 }
  $left = Get-OfficeProcs
  if ($left.Count) {
    foreach ($w in (Get-Wins @($left | ForEach-Object { $_.Id }))) { Log ('  still open: class=' + $w.Cls + ' title="' + $w.Title + '"'); if ($w.Cls -ne $a.cls) { Write-Controls $w.H '    offers' } }
    Save-Shot ($name + '-not-closed')
    # A second request closes the empty document that Esc created, or a window that came to the front late.
    foreach ($p in (Get-OfficeProcs)) { try { [void]$p.CloseMainWindow() } catch {} }
    $deadline = (Get-Date).AddSeconds(8)
    while ((Get-OfficeProcs).Count -and (Get-Date) -lt $deadline) { Start-Sleep -Seconds 1 }
    $left = Get-OfficeProcs
    if ($left.Count) {
      if ($AllowKill) { $left | Stop-Process -Force -ErrorAction SilentlyContinue; Start-Sleep -Seconds 2; Log '  ended the Office processes of this case (test machine only)' }
      else { Log '  Office did not close by itself. Left as it is.' }
    }
  }
  $logNow = Get-StarterLog
  if ($logNow.Count -gt $logBefore) { foreach ($l in @($logNow | Select-Object -Skip $logBefore)) { Log ('  starter.log: ' + $l) } } else { Log '  starter.log: nothing new' }
  Write-AddinKeys '  '
  Log ('RESULT ' + $name + ': tab_at_end=' + $(if ($hasTab) { 'YES' } else { 'no' }) + ' first_seen=' + $(if ($firstTab) { [string]$firstTab + 's' } else { '-' }) + ' gone_at=' + $(if ($goneAt) { [string]$goneAt + 's' } else { '-' }) + ' selected_at_end=' + $selected + ' pane_at_end=' + $(if ($pane) { 'YES' } else { 'no' }))
}
function Write-State([string]$id) {
  Log ''
  Log '=== STATE ==='
  Log 'reg HKCU\Software\Microsoft\Office\16.0\WEF'
  foreach ($l in @(& reg.exe query 'HKCU\Software\Microsoft\Office\16.0\WEF' /s 2>$null | Select-Object -First 80)) { if ($l -and $l.Trim()) { Log ('  ' + $l) } }
  Log 'CustomUIValidationCache entries for this add-in:'
  foreach ($l in @(& reg.exe query 'HKCU\Software\Microsoft\Office\16.0\Common\CustomUIValidationCache' 2>$null | Where-Object { $_ -match [regex]::Escape($id) } | Select-Object -First 20)) { Log ('  ' + $l.Trim()) }
  $wef = Join-Path $env:LOCALAPPDATA 'Microsoft\Office\16.0\Wef'
  Log ('files under ' + $wef)
  foreach ($f in @(Get-ChildItem -LiteralPath $wef -Recurse -File -ErrorAction SilentlyContinue | Select-Object -First 40)) { Log ('  ' + $f.FullName.Substring($wef.Length) + ' ' + $f.Length) }
  $rt = Join-Path $OutDir 'office-runtime.log'
  if (Test-Path -LiteralPath $rt) { Log 'Office runtime log (last 30 lines):'; foreach ($l in @(Get-Content -LiteralPath $rt -Tail 30)) { Log ('  ' + $l) } } else { Log 'Office runtime log: not written' }
  Write-AddinKeys 'starter registration: '
  foreach ($h in @('Word', 'Excel', 'PowerPoint')) {
    foreach ($l in @(& reg.exe query ('HKCU\Software\Microsoft\Office\16.0\' + $h + '\Resiliency') /s 2>$null | Select-Object -First 20)) { if ($l -and $l.Trim()) { Log ('  resiliency ' + $l.Trim()) } }
  }
}
function Test-StarterCom {
  # In a process of its own, so that this script never keeps the starter file open.
  $cmd = 'try { $o = New-Object -ComObject OfficeToolbox.Starter; ''COM object created: '' + $o.GetType().FullName } catch { ''COM object NOT created: '' + $_.Exception.Message }'
  $out = @(& powershell.exe -NoProfile -Command $cmd 2>&1)
  foreach ($l in $out) { Log ('  ' + $l) }
  if (-not (($out -join ' ') -match 'COM object created')) {
    foreach ($l in @(& reg.exe query ('HKCU\Software\Classes\CLSID\' + $starterClsid) /s 2>&1 | Select-Object -First 30)) { if ($l -and ([string]$l).Trim()) { Log ('    ' + ([string]$l).Trim()) } }
    foreach ($l in @(& whoami.exe /groups | Where-Object { $_ -match 'Mandatory' })) { Log ('    ' + $l.Trim()) }
  }
}
function Edit-ZipText([string]$zipPath, [string]$like, [scriptblock]$edit) {
  $zip = [System.IO.Compression.ZipFile]::Open($zipPath, [System.IO.Compression.ZipArchiveMode]::Update)
  try {
    $entry = $zip.Entries | Where-Object { $_.FullName -like $like } | Select-Object -First 1
    if (-not $entry) { return $false }
    $reader = New-Object System.IO.StreamReader($entry.Open(), $utf8); $text = $reader.ReadToEnd(); $reader.Dispose()
    $full = $entry.FullName; $entry.Delete()
    $new = [string](& $edit $text)
    $writer = New-Object System.IO.StreamWriter($zip.CreateEntry($full).Open(), $utf8); $writer.Write($new); $writer.Dispose()
    return ($new -ne $text)
  } finally { $zip.Dispose() }
}
# Which helper files the starter opens. The files made by the installer are kept in "orig" and every variant starts from them.
function Set-Variant([string]$variant) {
  $orig = Join-Path $starterDir 'orig'
  if (-not (Test-Path -LiteralPath $orig)) {
    New-Item -ItemType Directory -Force -Path $orig | Out-Null
    foreach ($e in @('docx', 'xlsx', 'pptx')) { Copy-Item -LiteralPath (Join-Path $starterDir ('start.' + $e)) -Destination (Join-Path $orig ('start.' + $e)) -Force }
  }
  foreach ($e in @('docx', 'xlsx', 'pptx')) {
    $changes = @()
    foreach ($dir in @($starterDir, $script:activeDir) | Select-Object -Unique) {
      $dst = Join-Path $dir ('start.' + $e)
      Copy-Item -LiteralPath (Join-Path $orig ('start.' + $e)) -Destination $dst -Force
      $changes = @()
      if ($variant -ne 'as') { if (Edit-ZipText $dst '*/webextensions/webextension1.xml' { param($t) $t.Replace('<we:property name="Office.AutoShowTaskpaneWithDocument" value="true"/>', '') }) { $changes += 'no auto-show property' } }
      if ($variant -like 'v0*') { if (Edit-ZipText $dst '*/webextensions/taskpanes.xml' { param($t) $t.Replace('visibility="1"', 'visibility="0"') }) { $changes += 'pane not shown' } }
      if ($variant -eq 'v0h' -and $e -eq 'xlsx') { if (Edit-ZipText $dst 'xl/workbook.xml' { param($t) $t.Replace('<workbookView visibility="visible"', '<workbookView visibility="hidden"') }) { $changes += 'hidden workbook' } }
    }
    Log ('helper start.' + $e + ': variant ' + $variant + ' (' + ($changes -join ', ') + ')')
  }
}
function Set-StarterCodeBase([string]$dir) {
  $codeBase = 'file:///' + (Join-Path $dir 'OfficeToolboxStarter.dll').Replace('\', '/')
  $inproc = 'HKCU:\Software\Classes\CLSID\' + $starterClsid + '\InprocServer32'
  foreach ($k in @($inproc, ($inproc + '\1.0.0.0'))) { Set-ItemProperty -Path $k -Name 'CodeBase' -Value $codeBase }
}
try {
  Add-Type -AssemblyName System.IO.Compression
  Add-Type -AssemblyName System.IO.Compression.FileSystem
  $labels = Get-Labels
  $buttonLabels = Get-ButtonLabels
  $id = ''
  try { $id = (Get-Content -LiteralPath (Join-Path $generated 'office-id.txt') -Raw).Trim() } catch {}
  Log ('labels to look for: ' + ($labels -join ' | ') + '   add-in id: ' + $id)
  foreach ($step in @($Plan.Split(',') | ForEach-Object { $_.Trim() } | Where-Object { $_ })) {
    try {
      if ($step -eq 'env') {
        Log '=== ENV ==='
        foreach ($l in @(& whoami.exe /groups | Where-Object { $_ -match 'Mandatory|S-1-5-32-544' })) { Log ('  ' + ($l.Trim() -replace '\s+', ' ')) }
        $sid = [System.Security.Principal.WindowsIdentity]::GetCurrent().User.Value
        Log ('  account ends with -' + $sid.Substring($sid.LastIndexOf('-') + 1) + ' (500 = the built-in administrator)  64-bit process: ' + [Environment]::Is64BitProcess)
        $vs = [System.Windows.Forms.SystemInformation]::VirtualScreen; Log ('  screen: ' + $vs.Width + 'x' + $vs.Height + '  session: ' + [Diagnostics.Process]::GetCurrentProcess().SessionId)
        $c = Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Office\ClickToRun\Configuration' -ErrorAction SilentlyContinue
        if ($c) { Log ('  Office: ' + $c.VersionToReport + ' ' + $c.ProductReleaseIds + ' ' + $c.Platform) } else { Log '  Office: Click-to-Run configuration not found' }
        try { $r = Invoke-WebRequest -Uri 'https://localhost:39128/office/taskpane.html' -UseBasicParsing -TimeoutSec 10; Log ('  toolbox https: ' + $r.StatusCode) } catch { Log ('  toolbox https FAILED: ' + $_.Exception.Message) }
        Save-Shot 'desktop'
      }
      elseif ($step -eq 'state') { Write-State $id }
      elseif ($step -eq 'register') {
        Log ''
        Log '=== REGISTER STARTER ==='
        & powershell.exe -NoProfile -ExecutionPolicy Bypass -File (Join-Path $AppDir 'scripts\package\OfficeStarter.ps1') -AppDirectory $AppDir 2>&1 | ForEach-Object { Log ('  ' + $_) }
        Log ('  exit code ' + $LASTEXITCODE)
        Remove-Item -LiteralPath (Join-Path $starterDir 'orig') -Recurse -Force -ErrorAction SilentlyContinue   # the installer just wrote fresh helper files
        $script:activeDir = $starterDir
        Test-StarterCom
        Write-AddinKeys '  '
      }
      elseif ($step -eq 'unregister') {
        & powershell.exe -NoProfile -ExecutionPolicy Bypass -File (Join-Path $AppDir 'scripts\package\OfficeStarter.ps1') -AppDirectory $AppDir -Uninstall 2>&1 | ForEach-Object { Log ('  ' + $_) }
        Log 'starter unregistered'
      }
      elseif ($step -match '^cfg:([A-Za-z]+)=(.+)$') {
        $cfgPath = Join-Path $script:activeDir 'starter.cfg'; $key = $Matches[1]; $value = $Matches[2]
        $lines = @(Get-Content -LiteralPath $cfgPath | Where-Object { $_ -notmatch ('^' + $key + '=') }) + ($key + '=' + $value)
        [IO.File]::WriteAllText($cfgPath, ($lines -join "`r`n") + "`r`n", $utf8); Log ('starter.cfg: ' + ($lines -join ' '))
      }
      elseif ($step -match '^variant:(as|v1|v0|v0h)$') { Set-Variant $Matches[1] }
      elseif ($step -match '^click:([01])$') { $script:clickOpen = ($Matches[1] -eq '1'); Log ('press the open button in the next cases: ' + $script:clickOpen) }
      elseif ($step -eq 'path:alt') {
        # The same starter, run from a folder whose name has Chinese characters and a space (as real install folders do).
        $cn = [string][char]0x5DE5 + [string][char]0x7A0B
        $alt = Join-Path (Split-Path -Parent $OutDir) ($cn + ' test\office-starter')
        New-Item -ItemType Directory -Force -Path $alt | Out-Null
        foreach ($f in @(Get-ChildItem -LiteralPath $starterDir -File)) { if ($f.Name -ne 'starter.log') { Copy-Item -LiteralPath $f.FullName -Destination (Join-Path $alt $f.Name) -Force } }
        Remove-Item -LiteralPath (Join-Path $alt 'starter.log') -Force -ErrorAction SilentlyContinue
        Set-StarterCodeBase $alt; $script:activeDir = $alt
        Log ('starter now runs from: ' + $alt)
        Test-StarterCom
      }
      elseif ($step -eq 'path:orig') { Set-StarterCodeBase $starterDir; $script:activeDir = $starterDir; Log 'starter runs from the install folder again' }
      elseif ($step -eq 'hklm') {
        # Test machine only. An elevated Office does not see classes registered for the current user, so copy the starter's class to the machine part.
        if (-not $AllowKill) { Log 'hklm: only on a test machine (-AllowKill)' }
        else {
          foreach ($pair in @(@(('HKCU\Software\Classes\' + $starterProgId), ('HKLM\Software\Classes\' + $starterProgId)), @(('HKCU\Software\Classes\CLSID\' + $starterClsid), ('HKLM\Software\Classes\CLSID\' + $starterClsid)))) {
            & reg.exe copy $pair[0] $pair[1] /s /f 2>&1 | Out-Null; Log ('  reg copy to ' + $pair[1] + ': exit ' + $LASTEXITCODE)
          }
          Test-StarterCom
        }
      }
      elseif ($step -eq 'clear') {
        if (-not $AllowKill) { Log 'clear: only on a test machine (-AllowKill)' }
        elseif ((Get-OfficeProcs).Count) { Log 'clear: Office is running, skipped' }
        else {
          $wef = Join-Path $env:LOCALAPPDATA 'Microsoft\Office\16.0\Wef'
          if (Test-Path -LiteralPath $wef) { Get-ChildItem -LiteralPath $wef -Force | Remove-Item -Recurse -Force -ErrorAction SilentlyContinue }
          $cache = 'HKCU:\Software\Microsoft\Office\16.0\Common\CustomUIValidationCache'
          $props = Get-ItemProperty -Path $cache -ErrorAction SilentlyContinue
          if ($props -and $id) { foreach ($n in @($props.PSObject.Properties.Name | Where-Object { $_ -like ($id + '*') })) { Remove-ItemProperty -Path $cache -Name $n -ErrorAction SilentlyContinue } }
          Log 'cleared the add-in cache of Office'
        }
      }
      elseif ($step -match '^([wxp])-(plain|start|starter|none)(-.*)?$') {
        $appKey = @{ w = 'word'; x = 'excel'; p = 'powerpoint' }[$Matches[1]]; $kind = $Matches[2]
        $doc = ''
        if ($kind -eq 'start') { $doc = Join-Path $starterDir ('start.' + $apps[$appKey].ext) }
        elseif ($kind -ne 'none') { $doc = Join-Path $LabDir ('plain.' + $apps[$appKey].ext) }
        Run-Case $step $appKey $doc $WaitSec $labels
      }
      else { Log ('unknown step: ' + $step) }
    } catch { Log ('STEP FAILED ' + $step + ': ' + $_.Exception.Message + ' ' + $_.ScriptStackTrace) }
  }
} finally {
  Log 'LAB DONE'
  [IO.File]::WriteAllText((Join-Path $OutDir 'done.txt'), 'done', $utf8)
}
