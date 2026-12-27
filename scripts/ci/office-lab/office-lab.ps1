# Office lab: opens Word / Excel / PowerPoint and reports, second by second, whether the toolbox tab is at the top.
# Windows PowerShell 5.1, ASCII only (labels are read from the manifest at run time).
# It refuses to start a case while Office is already open, and it only closes the Office processes it started.
# Steps (-Plan, comma separated):
#   env, state            what the machine and the Office registration look like
#   register, unregister  the starter (per-user COM add-in)
#   cfg:key=value         one line of starter.cfg (show, close, delayMs, holdMs, tries, keepBlank)
#   variant:as|v1|v0|v0h  which helper files the starter opens: as = with the auto-show property, v1 = pane shown,
#                         v0 = pane not shown, v0h = v0 and the Excel helper workbook is a hidden workbook
#   w-/x-/p-plain[-n]     open a plain document;  ...-start[-n]  open the helper file itself;
#   ...-starter[-n]       open a plain document while the starter is registered;  ...-none[-n]  start without a document
#   path:alt, path:orig   run the starter from a folder with Chinese characters and a space, and back
#   click:1, click:0      in the cases that follow, once the tab is there: select it and press its first button (opens the side pane)
#   second:1, second:0    in the cases that follow: also open a second document and read the tabs of its window
#   ...-quit[-n]          close the person's document while the starter still has its own file open; Office must end by itself
#   ...-auto[-n]          start the program the way other programs do (automation); the starter must do nothing
#   p-show[-n]            start straight into a slide show; the starter must wait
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
// Looks at the windows of the Office programs about 60 times a second and writes down what a person could see and when.
public static class LabWatch {
  [DllImport("user32.dll")] static extern IntPtr GetForegroundWindow();
  [DllImport("user32.dll")] static extern bool IsIconic(IntPtr h);
  [DllImport("dwmapi.dll")] static extern int DwmGetWindowAttribute(IntPtr h, int a, out int v, int size);
  static System.Threading.Thread thread; static volatile bool run; static readonly List<string> lines = new List<string>();
  static readonly Dictionary<string, long> seen = new Dictionary<string, long>(); static System.Diagnostics.Stopwatch sw;
  static HashSet<uint> pids = new HashSet<uint>();
  public static void Start(string[] names) {
    lines.Clear(); seen.Clear(); sw = System.Diagnostics.Stopwatch.StartNew(); run = true;
    thread = new System.Threading.Thread(delegate() {
      var state = new Dictionary<IntPtr, string>(); IntPtr front = IntPtr.Zero; long pidAt = -1000, last = 0;
      while (run) {
        long now = sw.ElapsedMilliseconds;
        if (now - pidAt > 150) { var set = new HashSet<uint>(); foreach (var n in names) foreach (var p in System.Diagnostics.Process.GetProcessesByName(n)) { set.Add((uint)p.Id); p.Dispose(); } pids = set; pidAt = now; }
        var screen = System.Windows.Forms.SystemInformation.VirtualScreen; IntPtr fg = GetForegroundWindow(); long step = now - last; last = now;
        var alive = new HashSet<IntPtr>();
        foreach (var w in LabWin.List()) {
          if (!pids.Contains(w.Pid) || w.W < 30 || w.Ht < 30) continue;
          int c = 0; DwmGetWindowAttribute(w.H, 14, out c, 4);
          bool on = w.Visible && c == 0 && !IsIconic(w.H) && w.X < screen.Right && w.Y < screen.Bottom && w.X + w.W > screen.Left && w.Y + w.Ht > screen.Top;
          string st = !w.Visible ? "not shown" : c != 0 ? "HIDDEN BY THE STARTER (cloak " + c + ")" : on ? "ON SCREEN" : "off screen / minimized";
          alive.Add(w.H);
          if (on) { string key = w.Cls + " | " + w.Title; long t; seen.TryGetValue(key, out t); seen[key] = t + step; }
          string old; string full = st + " \"" + w.Title + "\"";
          if (!state.TryGetValue(w.H, out old)) { state[w.H] = full; if (w.Visible) Add(now, "new " + w.Cls + " " + full + " " + w.W + "x" + w.Ht + " at " + w.X + "," + w.Y); }
          else if (old != full) { state[w.H] = full; Add(now, w.Cls + " " + full); }
        }
        foreach (var h in new List<IntPtr>(state.Keys)) if (!alive.Contains(h)) { if (!state[h].StartsWith("not shown")) Add(now, "gone " + state[h]); state.Remove(h); }
        if (fg != front) { front = fg; foreach (var w in LabWin.List()) if (w.H == fg) Add(now, "keyboard now goes to " + w.Cls + " \"" + w.Title + "\""); }
        System.Threading.Thread.Sleep(12);
      }
    }); thread.IsBackground = true; thread.Start();
  }
  static void Add(long ms, string text) { lock (lines) if (lines.Count < 400) lines.Add(ms.ToString().PadLeft(6) + " ms " + text); }
  public static string[] Stop() { run = false; if (thread != null) thread.Join(3000); lock (lines) return lines.ToArray(); }
  public static string[] Totals() { var r = new List<string>(); foreach (var k in seen) r.Add(k.Value + " ms on screen: " + k.Key); return r.ToArray(); }
}
'@ -ReferencedAssemblies 'System.Windows.Forms', 'System.Drawing', 'System.Core'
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
$script:openSecond = $false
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
# The web page inside the side pane, as a screen reader sees it.
function Write-PaneContent($hwnd) {
  for ($try = 0; $try -lt 3; $try++) {
    $el = Get-Element $hwnd; if (-not $el) { return }
    $n = 0
    foreach ($d in (Find-Type $el ([System.Windows.Automation.ControlType]::Document))) {
      try {
        if ($d.Current.ClassName -match '^_Ww|^EXCEL|^paneClass') { continue }   # the document itself, not a web page
        Log ('  pane page "' + $d.Current.Name + '" class=' + $d.Current.ClassName)
        foreach ($e in @($d.FindAll([System.Windows.Automation.TreeScope]::Descendants, [System.Windows.Automation.Condition]::TrueCondition))) {
          $c = $e.Current; if (-not $c.Name -or $c.Name.Trim().Length -lt 1) { continue }
          Log ('    ' + $c.ControlType.ProgrammaticName.Replace('ControlType.', '') + ' "' + ($c.Name -replace '\s+', ' ') + '" id=' + $c.AutomationId); $n++
          if ($n -ge 90) { break }
        }
      } catch {}
      if ($n -ge 90) { break }
    }
    if ($n -gt 0) { return }
    Start-Sleep -Seconds 2
  }
  Log '  pane page: nothing readable by automation'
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
  $second = ''; $secondAt = 0
  if ($script:openSecond) { $second = Join-Path $LabDir ('second.' + $a.ext); Copy-Item -LiteralPath (Join-Path $LabDir ('plain.' + $a.ext)) -Destination $second -Force; $wait = $wait + 12 }
  [LabWatch]::Start($officeNames)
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
      $wait = [Math]::Max($wait, $elapsed + $(if ($second) { 28 } else { 16 })); $shots = @(($elapsed + 6), ($elapsed + 12))
    }
    # A second document, after the button (if it is to be pressed) and after the starter is through.
    if ($second -and -not $secondAt -and $elapsed -ge 24 -and (-not $script:clickOpen -or $clicked) -and $elapsed -ge ($wait - 14)) {
      if ($main) { Write-PaneContent $main.H }
      Save-Shot ($name + '-first')
      Start-Process -FilePath $exe -ArgumentList ('"' + $second + '"'); $secondAt = $elapsed; $wait = $elapsed + 14
      Log ('  +' + $elapsed + 's opened a second document')
    }
    if ($shots.Count -and $elapsed -ge $shots[0]) { Save-Shot ($name + '-' + $elapsed + 's'); $shots = @($shots | Select-Object -Skip 1) }
    if ($elapsed -ge $wait) { break }
  }
  $pane = $false
  if ($main) {
    Log ('  tabs at the end: ' + ($tabs -join ' | ') + '   selected: ' + $selected)
    $pane = Write-Named $main.H $labels '  '
    if ($clicked -and -not $second) { Write-PaneContent $main.H }
  } else { Log ('  no main window of class ' + $a.cls) }
  Save-Shot ($name + '-end')
  $secondTab = '-'
  if ($second) {
    $w2 = Get-Wins @((Get-OfficeProcs) | ForEach-Object { $_.Id }) | Where-Object { $_.Cls -eq $a.cls -and $_.Title -like 'second*' } | Select-Object -First 1
    if ($w2) { $t2 = Get-TabState $w2.H; $secondTab = $(if (@($t2.Names | Where-Object { $labels -contains $_ }).Count) { 'YES' } else { 'no' }); Log ('  second document window: ' + ($t2.Names -join ' | ') + '   selected: ' + $t2.Selected) }
    else { $secondTab = 'no window'; Log '  the second document has no window of its own' }
  }
  foreach ($l in [LabWatch]::Stop()) { Log ('  eye ' + $l) }
  foreach ($l in [LabWatch]::Totals()) { Log ('  eye total ' + $l) }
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
  Log ('RESULT ' + $name + ': tab_at_end=' + $(if ($hasTab) { 'YES' } else { 'no' }) + ' first_seen=' + $(if ($firstTab) { [string]$firstTab + 's' } else { '-' }) + ' gone_at=' + $(if ($goneAt) { [string]$goneAt + 's' } else { '-' }) + ' selected_at_end=' + $selected + ' second_tab=' + $secondTab + ' pane_at_end=' + $(if ($pane) { 'YES' } else { 'no' }))
}
function Stop-Office {
  foreach ($p in (Get-OfficeProcs)) { try { [void]$p.CloseMainWindow() } catch {} }
  $deadline = (Get-Date).AddSeconds(8); while ((Get-OfficeProcs).Count -and (Get-Date) -lt $deadline) { Start-Sleep -Seconds 1 }
  if ((Get-OfficeProcs).Count) { if ($AllowKill) { Get-OfficeProcs | Stop-Process -Force -ErrorAction SilentlyContinue; Start-Sleep -Seconds 2; Log '  ended the Office processes of this case (test machine only)' } else { Log '  Office did not close by itself. Left as it is.' } }
}
function Close-SignIn { foreach ($w in (Get-Wins @((Get-OfficeProcs) | ForEach-Object { $_.Id }))) { if ($w.Cls -eq 'NUIDialog') { [void][LabWin]::PostMessage($w.H, 0x0010, [IntPtr]::Zero, [IntPtr]::Zero) } } }
function Write-NewStarterLog([int]$from) { $now = Get-StarterLog; if ($now.Count -gt $from) { foreach ($l in @($now | Select-Object -Skip $from)) { Log ('  starter.log: ' + $l) } } else { Log '  starter.log: nothing new' } }
# The person closes the only document while the starter's own file is still open: the program must not stay behind, invisible.
function Run-Quit([string]$name, [string]$appKey) {
  $a = $apps[$appKey]; Log ''; Log ('=== CASE ' + $name + ' (' + $appKey + ', close the document at once) ===')
  if ((Get-OfficeProcs).Count) { Log 'SKIPPED: Office is already running.'; return }
  $from = (Get-StarterLog).Count; $t0 = Get-Date
  [LabWatch]::Start($officeNames)
  Start-Process -FilePath (Get-OfficeExe $a.exe) -ArgumentList ('"' + (Join-Path $LabDir ('plain.' + $a.ext)) + '"')
  $opened = $false
  while (-not $opened -and ((Get-Date) - $t0).TotalSeconds -lt 40) { Start-Sleep -Milliseconds 500; Close-SignIn; $opened = [bool](@(Get-StarterLog | Select-Object -Skip $from) -match 'opened helper') }
  Log ('  starter opened its file: ' + $opened + ' after ' + [int]((Get-Date) - $t0).TotalSeconds + 's')
  $w = Get-Wins @((Get-OfficeProcs) | ForEach-Object { $_.Id }) | Where-Object { $_.Cls -eq $a.cls -and $_.Title -like 'plain*' } | Select-Object -First 1
  if ($w) { [void][LabWin]::PostMessage($w.H, 0x0010, [IntPtr]::Zero, [IntPtr]::Zero); Log '  asked the window of the document to close' } else { Log '  no window of the document' }
  $t1 = Get-Date; while ((Get-OfficeProcs).Count -and ((Get-Date) - $t1).TotalSeconds -lt 30) { Start-Sleep -Milliseconds 500 }
  $left = (Get-OfficeProcs).Count; $sec = [int]((Get-Date) - $t1).TotalSeconds
  if ($left) { foreach ($x in (Get-Wins @((Get-OfficeProcs) | ForEach-Object { $_.Id }))) { Log ('  still there: class=' + $x.Cls + ' title="' + $x.Title + '"') }; Save-Shot ($name + '-left') }
  foreach ($l in [LabWatch]::Stop()) { Log ('  eye ' + $l) }
  Write-NewStarterLog $from; Stop-Office
  Log ('RESULT ' + $name + ': program_ended_by_itself=' + $(if ($left) { 'NO' } else { 'yes after ' + $sec + 's' }))
}
# Another program starts Office in the background and works with it: the starter must keep out of it.
function Run-Auto([string]$name, [string]$appKey) {
  $a = $apps[$appKey]; Log ''; Log ('=== CASE ' + $name + ' (' + $appKey + ', started by another program) ===')
  if ((Get-OfficeProcs).Count) { Log 'SKIPPED: Office is already running.'; return }
  $from = (Get-StarterLog).Count
  $job = Start-Job -ArgumentList $a.progId, $appKey, (Join-Path $LabDir ('plain.' + $a.ext)) -ScriptBlock {
    param($progId, $appKey, $doc)
    try {
      $o = New-Object -ComObject $progId
      if ($appKey -eq 'word') { $d = $o.Documents.Open($doc, $false, $true) } elseif ($appKey -eq 'excel') { $d = $o.Workbooks.Open($doc, 0, $true) } else { $d = $o.Presentations.Open($doc, -1, 0, 0) }
      Start-Sleep -Seconds 12
      $c = if ($appKey -eq 'word') { $o.Documents } elseif ($appKey -eq 'excel') { $o.Workbooks } else { $o.Presentations }
      $names = @(); foreach ($x in $c) { $names += $x.Name }; 'files open: ' + $c.Count + ' (' + ($names -join ', ') + ')'
      foreach ($x in $o.COMAddIns) { if ($x.ProgId -like 'OfficeToolbox*') { 'starter connect=' + $x.Connect } }
      if ($appKey -eq 'powerpoint') { $d.Close() } elseif ($appKey -eq 'word') { $d.Close(0) } else { $d.Close($false) }
      $o.Quit()
    } catch { 'failed: ' + $_.Exception.Message }
  }
  $t0 = Get-Date; while ($job.State -eq 'Running' -and ((Get-Date) - $t0).TotalSeconds -lt 60) { Start-Sleep -Seconds 1; Close-SignIn }
  $p = Get-CimInstance Win32_Process -Filter ("Name='" + $a.proc + ".EXE'") -ErrorAction SilentlyContinue | Select-Object -First 1
  if ($p) { Log ('  command line: ' + $p.CommandLine) }
  $out = @(Receive-Job $job); foreach ($l in $out) { Log ('  ' + $l) }; Stop-Job $job -ErrorAction SilentlyContinue; Remove-Job $job -Force -ErrorAction SilentlyContinue
  Start-Sleep -Seconds 3; Write-NewStarterLog $from
  $new = @(Get-StarterLog | Select-Object -Skip $from); Stop-Office
  Log ('RESULT ' + $name + ': starter_kept_out=' + $(if ($new -match 'opened helper') { 'NO' } else { 'yes' }) + ' ' + ($out -join '; '))
}
function Run-Show([string]$name) {
  Log ''; Log ('=== CASE ' + $name + ' (powerpoint, slide show from the start) ===')
  if ((Get-OfficeProcs).Count) { Log 'SKIPPED: Office is already running.'; return }
  $from = (Get-StarterLog).Count
  [LabWatch]::Start($officeNames)
  Start-Process -FilePath (Get-OfficeExe 'powerpnt.exe') -ArgumentList ('/s "' + (Join-Path $LabDir 'plain.pptx') + '"')
  for ($i = 0; $i -lt 9; $i++) { Start-Sleep -Seconds 2; Close-SignIn }
  Save-Shot ($name + '-18s')
  $new = @(Get-StarterLog | Select-Object -Skip $from)
  foreach ($l in [LabWatch]::Stop()) { Log ('  eye ' + $l) }
  Write-NewStarterLog $from; Stop-Office
  Log ('RESULT ' + $name + ': starter_waited=' + $(if ($new -match 'opened helper') { 'NO' } else { 'yes' }))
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
  Log 'recently used files that name the helper files:'
  foreach ($h in @('Word', 'Excel', 'PowerPoint')) {
    $all = @(& reg.exe query ('HKCU\Software\Microsoft\Office\16.0\' + $h) /s 2>$null); $mru = @($all | Where-Object { $_ -match 'Item \d+' })
    Log ('  ' + $h + ': ' + $mru.Count + ' entries, of the helper: ' + @($mru | Where-Object { $_ -match 'start\.(docx|xlsx|pptx)' }).Count)
    foreach ($l in @($mru | Where-Object { $_ -match 'start\.(docx|xlsx|pptx)' } | Select-Object -First 3)) { Log ('    ' + $l.Trim()) }
  }
  foreach ($f in @(Get-ChildItem -LiteralPath (Join-Path $env:APPDATA 'Microsoft\Office\Recent'), (Join-Path $env:APPDATA 'Microsoft\Windows\Recent') -Filter 'start*' -ErrorAction SilentlyContinue)) { Log ('  recent link: ' + $f.FullName) }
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
      elseif ($step -match '^second:([01])$') { $script:openSecond = ($Matches[1] -eq '1'); Log ('open a second document in the next cases: ' + $script:openSecond) }
      elseif ($step -match '^([wxp])-(quit|auto|show)(-.*)?$') {
        $appKey = @{ w = 'word'; x = 'excel'; p = 'powerpoint' }[$Matches[1]]
        if ($Matches[2] -eq 'quit') { Run-Quit $step $appKey } elseif ($Matches[2] -eq 'auto') { Run-Auto $step $appKey } else { Run-Show $step }
      }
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
