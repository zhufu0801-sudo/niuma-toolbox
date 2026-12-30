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
#   w-fn, x-fn, p-fn      open a real-looking document, open the side pane from the tab, use functions in it, check the document afterwards
#   w-all, x-all, p-all   every tool of the side pane on a fresh copy of sweep.docx/xlsx/pptx (sweep-plan.json), with what changed;
#                         x-all:1-43 only some of them, x-all:idCheck+rmbUpper only these
#   service:stop, service:start   the local toolbox service off / on
#   uninstall             run the uninstaller the way Uninstall.cmd does
#   again                 run the installer once more while Word is open (an update on a computer in use)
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
  if ($script:dog) { [LabDog]::Beat() }
}
$script:dog = $false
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
  [DllImport("user32.dll")] public static extern bool IsHungAppWindow(IntPtr h);
  [DllImport("user32.dll")] static extern bool SetCursorPos(int x, int y);
  [DllImport("user32.dll")] static extern void mouse_event(uint f, uint x, uint y, uint d, IntPtr e);
  // A real click with the mouse.
  public static void Click(int x, int y) { SetCursorPos(x, y); System.Threading.Thread.Sleep(120); mouse_event(2, 0, 0, 0, IntPtr.Zero); System.Threading.Thread.Sleep(60); mouse_event(4, 0, 0, 0, IntPtr.Zero); }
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
// If the script has been stuck in one call for too long, write down what Office looks like, then end Office (test machine only) so that the lab goes on.
public static class LabDog {
  static long last; static string log, shots; static string[] names; static int fired;
  public static volatile bool Bit;
  public static void Beat() { System.Threading.Interlocked.Exchange(ref last, DateTime.UtcNow.Ticks); }
  // A step that is known to take long (the installer).
  public static void Allow(int seconds) { System.Threading.Interlocked.Exchange(ref last, DateTime.UtcNow.AddSeconds(seconds).Ticks); }
  static void Write(string t) { try { System.IO.File.AppendAllText(log, DateTime.Now.ToString("HH:mm:ss") + " WATCHDOG " + t + "\r\n", new System.Text.UTF8Encoding(false)); } catch {} }
  public static void Start(string logFile, string dir, string[] procs, int seconds, bool kill) {
    log = logFile; shots = dir; names = procs; Beat();
    var th = new System.Threading.Thread(delegate() {
      while (true) {
        System.Threading.Thread.Sleep(2000);
        long idle = (DateTime.UtcNow.Ticks - System.Threading.Interlocked.Read(ref last)) / TimeSpan.TicksPerSecond;
        if (idle < seconds) continue;
        fired++; Bit = true; Write("no progress for " + idle + " s");
        try {
          var pids = new HashSet<uint>(); foreach (var n in names) foreach (var p in System.Diagnostics.Process.GetProcessesByName(n)) { pids.Add((uint)p.Id); Write("process " + n + " responding=" + p.Responding + " cpu=" + (int)p.TotalProcessorTime.TotalSeconds + "s"); }
          foreach (var w in LabWin.List()) if (pids.Contains(w.Pid) && w.Visible) Write("window " + w.Cls + " \"" + w.Title + "\" " + w.W + "x" + w.Ht + " not answering=" + LabWin.IsHungAppWindow(w.H));
          var vs = System.Windows.Forms.SystemInformation.VirtualScreen;
          using (var b = new System.Drawing.Bitmap(vs.Width, vs.Height)) { using (var g = System.Drawing.Graphics.FromImage(b)) g.CopyFromScreen(vs.Left, vs.Top, 0, 0, b.Size); using (var sm = new System.Drawing.Bitmap(b, 1280, b.Height * 1280 / b.Width)) sm.Save(System.IO.Path.Combine(shots, "9" + fired.ToString("00") + "-watchdog.jpg"), System.Drawing.Imaging.ImageFormat.Jpeg); }
        } catch (Exception ex) { Write(ex.Message); }
        if (kill) foreach (var n in names) foreach (var p in System.Diagnostics.Process.GetProcessesByName(n)) { try { p.Kill(); Write("ended " + n); } catch (Exception ex) { Write(ex.Message); } }
        Beat();
      }
    }); th.IsBackground = true; th.Start();
  }
}
// Talks to the web page in the side pane through the remote debugging port of its browser part (WebView2).
public static class LabPane {
  public static string Eval(string ws, string message, int seconds) {
    using (var c = new System.Net.WebSockets.ClientWebSocket()) using (var stop = new System.Threading.CancellationTokenSource(seconds * 1000)) {
      c.ConnectAsync(new Uri(ws), stop.Token).Wait();
      var b = Encoding.UTF8.GetBytes(message); c.SendAsync(new ArraySegment<byte>(b), System.Net.WebSockets.WebSocketMessageType.Text, true, stop.Token).Wait();
      var buf = new byte[65536];
      while (true) {
        var ms = new System.IO.MemoryStream(); System.Net.WebSockets.WebSocketReceiveResult r;
        do { var t = c.ReceiveAsync(new ArraySegment<byte>(buf), stop.Token); t.Wait(); r = t.Result; ms.Write(buf, 0, r.Count); } while (!r.EndOfMessage);
        string text = Encoding.UTF8.GetString(ms.ToArray()); if (text.StartsWith("{\"id\":1")) return text;
      }
    }
  }
}
// Looks at the windows of the Office programs about 60 times a second and writes down what a person could see and when.
public static class LabWatch {
  [DllImport("user32.dll")] static extern IntPtr GetForegroundWindow();
  [DllImport("user32.dll")] static extern bool IsIconic(IntPtr h);
  [DllImport("dwmapi.dll")] static extern int DwmGetWindowAttribute(IntPtr h, int a, out int v, int size);
  [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern int GetWindowText(IntPtr h, StringBuilder s, int n);
  [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern int GetClassName(IntPtr h, StringBuilder s, int n);
  public static string Front() { IntPtr h = GetForegroundWindow(); var c = new StringBuilder(200); var s = new StringBuilder(200); GetClassName(h, c, 200); GetWindowText(h, s, 200); return c + " \"" + s + "\""; }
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
'@ -ReferencedAssemblies 'System', 'System.Windows.Forms', 'System.Drawing', 'System.Core'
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
# Select the toolbox tab and press its "open" button with the mouse, the way a person does.
function Click-Element($e, [string]$what) {
  $r = $e.Current.BoundingRectangle
  if ($r.IsEmpty -or $r.Width -lt 2) { Log ('  click: ' + $what + ' has no place on the screen'); return $false }
  $x = [int]($r.X + $r.Width / 2); $y = [int]($r.Y + $r.Height / 2); Log ('  click: mouse on ' + $what + ' at ' + $x + ',' + $y)
  [LabWin]::Click($x, $y); return $true
}
function Invoke-OpenButton($hwnd, [string[]]$tabLabels, [string[]]$buttonLabels) {
  [void][LabWin]::SetForegroundWindow($hwnd); Start-Sleep -Milliseconds 400
  $el = Get-Element $hwnd; if (-not $el) { return 'click: no window element' }
  $tab = $null
  foreach ($t in (Find-Type $el ([System.Windows.Automation.ControlType]::TabItem))) { try { if ($tabLabels -contains $t.Current.Name) { $tab = $t; break } } catch {} }
  if (-not $tab) { return 'click: tab not found' }
  $p = $null; $isOn = $false
  if ($tab.TryGetCurrentPattern([System.Windows.Automation.SelectionItemPattern]::Pattern, [ref]$p)) { $isOn = $p.Current.IsSelected }
  if (-not $isOn) { [void](Click-Element $tab 'the tab'); Start-Sleep -Milliseconds 1500 }
  $btn = $null
  foreach ($label in $buttonLabels) {
    $c = New-Object System.Windows.Automation.PropertyCondition([System.Windows.Automation.AutomationElement]::NameProperty, $label)
    foreach ($b in @($el.FindAll([System.Windows.Automation.TreeScope]::Descendants, $c))) { try { if ($b.Current.ControlType -eq [System.Windows.Automation.ControlType]::Button -and -not $b.Current.BoundingRectangle.IsEmpty) { $btn = $b } } catch {} }
    if ($btn) { break }
  }
  if (-not $btn) { $on = $false; try { $on = $p.Current.IsSelected } catch {}; return ('click: button not found; tab selected: ' + $on + '; keyboard goes to: ' + [LabWatch]::Front()) }
  if (Click-Element $btn ('"' + $btn.Current.Name + '"')) { return 'click: pressed' } else { return 'click: could not press' }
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
# The web page inside the side pane: run a piece of script in it and return the result.
function Invoke-Pane([string]$js, [int]$sec = 30) {
  $page = $null; $pages = @()
  try { $pages = @(Invoke-RestMethod -Uri 'http://127.0.0.1:9222/json' -TimeoutSec 5) } catch { throw ('the side pane does not answer: ' + $_.Exception.Message) }
  foreach ($x in @($pages | ForEach-Object { $_ })) { if ([string]$x.url -like '*/office/taskpane.html*') { $page = $x } }
  if (-not $page) { throw ('no side pane page. Pages: ' + (@($pages | ForEach-Object { $_ } | ForEach-Object { $_.url }) -join ' ')) }
  $msg = @{ id = 1; method = 'Runtime.evaluate'; params = @{ expression = $js; awaitPromise = $true; returnByValue = $true; userGesture = $true } } | ConvertTo-Json -Depth 6 -Compress
  $r = [LabPane]::Eval($page.webSocketDebuggerUrl, $msg, $sec) | ConvertFrom-Json
  if ($r.result.exceptionDetails) { throw ('script in the side pane: ' + $r.result.exceptionDetails.exception.description) }
  return $r.result.result.value
}
function Get-Js([string]$text) { return (ConvertTo-Json -InputObject $text -Compress) }
# Wait for the page of the side pane, up to two minutes, and say how long it took. A slow test machine and a pane that
# never comes look the same after 25 seconds, so keep looking and take a picture on the way.
function Write-PaneContent($hwnd) {
  $driver = [IO.File]::ReadAllText((Join-Path $LabDir 'pane-driver.js'), $utf8)
  $t0 = Get-Date; $err = ''; $marks = @(20, 45, 90)
  while (((Get-Date) - $t0).TotalSeconds -lt 120) {
    try {
      [void](Invoke-Pane $driver 10); $look = Invoke-Pane 'JSON.stringify(__lab.look())' 10
      Log ('  side pane page: ' + $look); Log ('  PANE READY after ' + [int]((Get-Date) - $t0).TotalSeconds + ' s of waiting'); return $true
    } catch { $err = $_.Exception.Message; Start-Sleep -Seconds 1 }
    $s = ((Get-Date) - $t0).TotalSeconds
    if ($marks.Count -and $s -ge $marks[0]) {
      Log ('  still waiting for the side pane after ' + $marks[0] + ' s: ' + $err); Save-Shot ('pane-wait-' + $marks[0] + 's-' + (Get-Date -Format HHmmss))
      try { $cpu = (Get-CimInstance Win32_Processor | Measure-Object LoadPercentage -Average).Average; $os = Get-CimInstance Win32_OperatingSystem; Log ('  cpu ' + $cpu + '%  free memory ' + [int]($os.FreePhysicalMemory / 1024) + ' MB') } catch {}
      try { Get-Process msedgewebview2 -ErrorAction SilentlyContinue | Group-Object ProcessName | ForEach-Object { Log ('  ' + $_.Name + ' x' + $_.Count) } } catch {}
      try { $r = Invoke-WebRequest -Uri 'https://localhost:39128/office/taskpane.html' -UseBasicParsing -TimeoutSec 8; Log ('  toolbox answers: ' + $r.StatusCode) } catch { Log ('  toolbox does not answer: ' + $_.Exception.Message) }
      $marks = @($marks | Select-Object -Skip 1)
    }
  }
  Log ('  PANE DID NOT COME in 120 s: ' + $err); return $false
}
function Write-Callouts([string]$prefix) {
  $k = Get-Item -LiteralPath 'HKCU:\Software\Microsoft\Office\16.0\Common\TeachingCallouts' -ErrorAction SilentlyContinue
  if ($k) { foreach ($n in $k.GetValueNames()) { if ($n -like '*addIn*') { Log ($prefix + 'bubble remembered: ' + $n + ' = ' + $k.GetValue($n)) } } }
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
    [LabDog]::Beat()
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
      if ($main -and $script:clickOpen) { [void](Write-PaneContent $main.H) }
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
    if ($clicked -and -not $second) { [void](Write-PaneContent $main.H) }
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
    Close-Windows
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
  Write-Callouts '  '
  Log ('RESULT ' + $name + ': tab_at_end=' + $(if ($hasTab) { 'YES' } else { 'no' }) + ' first_seen=' + $(if ($firstTab) { [string]$firstTab + 's' } else { '-' }) + ' gone_at=' + $(if ($goneAt) { [string]$goneAt + 's' } else { '-' }) + ' selected_at_end=' + $selected + ' second_tab=' + $secondTab + ' pane_at_end=' + $(if ($pane) { 'YES' } else { 'no' }))
}
function Close-Windows { foreach ($w in (Get-Wins @((Get-OfficeProcs) | ForEach-Object { $_.Id }))) { if (@('OpusApp', 'XLMAIN', 'PPTFrameClass', 'NUIDialog') -contains $w.Cls) { [void][LabWin]::PostMessage($w.H, 0x0010, [IntPtr]::Zero, [IntPtr]::Zero) } } }
function Stop-Office {
  Close-Windows
  $deadline = (Get-Date).AddSeconds(10); while ((Get-OfficeProcs).Count -and (Get-Date) -lt $deadline) { Start-Sleep -Seconds 1 }
  if ((Get-OfficeProcs).Count) { if ($AllowKill) { Get-OfficeProcs | Stop-Process -Force -ErrorAction SilentlyContinue; Start-Sleep -Seconds 2; $again = (Get-Date).AddSeconds(8); while ((Get-Date) -lt $again) { Start-Sleep -Seconds 1; if ((Get-OfficeProcs).Count) { Get-OfficeProcs | Stop-Process -Force -ErrorAction SilentlyContinue } }; Log '  ended the Office processes of this case (test machine only)' } else { Log '  Office did not close by itself. Left as it is.' } }
}
# GitHub's machine may show its own message about the paging file in the middle of the screen: put it away, it is not part of the test.
function Close-MachineNote { foreach ($p in @(Get-Process | Where-Object { $_.MainWindowTitle -eq 'System Properties' })) { [void][LabWin]::PostMessage($p.MainWindowHandle, 0x0010, [IntPtr]::Zero, [IntPtr]::Zero); Log '  closed the machine''s own paging file message' } }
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
# ---- functions in the side pane, used the way a person uses them ----
function Run-Fn([string]$name, [string]$appKey) {
  $a = $apps[$appKey]; Log ''; Log ('=== CASE ' + $name + ' (' + $appKey + ', functions in the side pane) ===')
  if ((Get-OfficeProcs).Count) { Log 'SKIPPED: Office is already running.'; return }
  $file = Join-Path $OutDir ('work-' + $name + '.' + $a.ext); Copy-Item -LiteralPath (Join-Path $LabDir ('func.' + $a.ext)) -Destination $file -Force
  $from = (Get-StarterLog).Count; $t0 = Get-Date
  Start-Process -FilePath (Get-OfficeExe $a.exe) -ArgumentList ('"' + $file + '"')
  $main = $null; $tab = $false
  while (-not $tab -and ((Get-Date) - $t0).TotalSeconds -lt 60) {
    Start-Sleep -Seconds 1; Close-SignIn
    $main = Get-Wins @((Get-OfficeProcs) | ForEach-Object { $_.Id }) | Where-Object { $_.Cls -eq $a.cls -and $_.Title -like 'work-*' } | Select-Object -First 1
    if ($main) { $tab = [bool](@((Get-TabState $main.H).Names | Where-Object { $labels -contains $_ }).Count) }
  }
  Log ('  tab in the ribbon after ' + [int]((Get-Date) - $t0).TotalSeconds + 's: ' + $tab)
  if (-not $tab) { Save-Shot ($name + '-notab'); Write-NewStarterLog $from; Stop-Office; Log ('RESULT ' + $name + ': no tab'); return }
  Start-Sleep -Seconds 3; Close-SignIn
  # On a slow start the tab may need longer: look again until it is there, as a person would (up to 60 s).
  $since = Get-Date; do { $said = Invoke-OpenButton $main.H $labels $buttonLabels; if ($said -ne 'click: tab not found') { break }; Start-Sleep -Seconds 2 } while (((Get-Date) - $since).TotalSeconds -lt 60)
  Log ('  ' + $said + ' (after ' + [int]((Get-Date) - $since).TotalSeconds + ' s of looking)')
  $ready = Write-PaneContent $main.H; Save-Shot ($name + '-pane')
  if (-not $ready) { Write-NewStarterLog $from; Stop-Office; Log ('RESULT ' + $name + ': the side pane did not open'); return }
  $all = Get-Content -LiteralPath (Join-Path $LabDir 'fn-labels.json') -Raw -Encoding UTF8 | ConvertFrom-Json
  $lang = Invoke-Pane 'document.documentElement.lang'; $L = $(if ([string]$lang -like 'ja*') { $all.ja } elseif ([string]$lang -like 'en*') { $all.en } else { $all.zh }); Log ('  language of the side pane: ' + $lang)
  Log ('  first-run guide closed: ' + (Invoke-Pane ('__lab.press(' + (Get-Js $L.skip) + ',3000)')))
  $app = $null; try { $app = [Runtime.InteropServices.Marshal]::GetActiveObject($a.progId) } catch { Log ('  not reachable: ' + $_.Exception.Message); Stop-Office; return }
  $script:fnOk = 0; $script:fnBad = 0
  function Check([string]$what, $before, $after, [bool]$ok) { if ($ok) { $script:fnOk++ } else { $script:fnBad++ }; Log ('  FN ' + $(if ($ok) { 'ok   ' } else { 'FAIL ' }) + $what + ': ' + $before + '  ->  ' + $after) }
  function Finish-Tool([string]$label, $pressed) { $q = Invoke-Pane '__lab.confirm(4000)'; $st = Invoke-Pane '__lab.idle(25000)' 40; $q2 = Invoke-Pane '__lab.confirm(700)'; if ($q2) { $q = $q + ' // ' + $q2; $st = Invoke-Pane '__lab.idle(25000)' 40 }; Log ('  used "' + $label + '": pressed=' + $pressed + ' question="' + $q + '" message="' + $st + '"'); Start-Sleep -Milliseconds 800 }
  function Use-Tool([string]$label) { Finish-Tool $label (Invoke-Pane ('__lab.tool(' + (Get-Js $label) + ',' + (Get-Js $L.run) + ')')) }
  function Use-Excel([string]$label) { Finish-Tool $label (Invoke-Pane ('__lab.open(' + (Get-Js $label) + ')')) }
  function Use-Form([string]$button) { Finish-Tool $button (Invoke-Pane ('__lab.press(' + (Get-Js $button) + ')')) }
  try {
    if ($appKey -eq 'word') {
      $d = $app.ActiveDocument
      $b = $d.Paragraphs.Item(2).OutlineLevel; $d.Paragraphs.Item(2).Range.Select(); Use-Tool $L.heading1; $n = $d.Paragraphs.Item(2).OutlineLevel
      Check 'heading 1 on the second paragraph (outline level)' $b $n ($n -eq 1 -and $b -ne 1); Save-Shot ($name + '-1')
      $b = $d.Paragraphs.Item(3).Range.Text.Trim(); $d.Paragraphs.Item(3).Range.Select(); Use-Tool $L.addCjkSpace; $n = $d.Paragraphs.Item(3).Range.Text.Trim()
      Check 'spaces between Chinese and Latin' $b $n ($n.Length -gt $b.Length -and $n.Contains(' '))
      $b = $d.Paragraphs.Item(5).Range.Text.Trim(); $d.Paragraphs.Item(5).Range.Select()
      Log ('  form filled: ' + (Invoke-Pane ('__lab.fill("findText",' + (Get-Js $L.findValue) + ')&&__lab.fill("replaceText",' + (Get-Js $L.replaceValue) + ')'))); Use-Form $L.replaceGo
      $n = $d.Paragraphs.Item(5).Range.Text.Trim()
      Check 'find and replace' $b $n ($n.Contains($L.replaceValue) -and -not $n.Contains($L.findValue))
      $t = $d.Tables.Item(1); $look = { '' + $t.Rows.Item(1).Range.Font.Bold + '/' + $t.Cell(1, 1).Shading.BackgroundPatternColor + '/' + $t.Borders.Enable }
      $b = & $look; $t.Cell(1, 1).Range.Select(); Use-Tool $L.tableBeautify; $t = $d.Tables.Item(1); $n = & $look
      Check 'table look (bold header/shading/borders)' $b $n ($n -ne $b); Save-Shot ($name + '-2')
    } elseif ($appKey -eq 'excel') {
      $w = $app.ActiveWorkbook.Worksheets.Item(1)
      $b = $app.WorksheetFunction.CountA($w.Range('A1:A30')); [void]$w.Range('A1:F9').Select(); Use-Excel $L.removeDuplicates; $n = $app.WorksheetFunction.CountA($w.Range('A1:A30'))
      Check 'remove duplicate rows (header and 8 orders, 2 of them twice)' $b $n ($n -eq 7); Save-Shot ($name + '-1')
      $b = '' + $w.Range('A1').Font.Bold + '/' + $w.Range('A1').Interior.Color; [void]$w.Range('A1:F1').Select(); Use-Excel $L.formatHeader; $n = '' + $w.Range('A1').Font.Bold + '/' + $w.Range('A1').Interior.Color
      Check 'format the header row (bold/fill)' $b $n ($n -ne $b)
      $w.Range('B1').ColumnWidth = 3; $b = $w.Range('B1').ColumnWidth; [void]$w.Range('A1:F7').Select(); Use-Excel $L.fitColumns; $n = $w.Range('B1').ColumnWidth
      Check 'fit column widths' $b $n ($n -gt $b); Save-Shot ($name + '-2')
    } else {
      $d = $app.ActivePresentation
      $b = $d.Slides.Count; Use-Tool $L.duplicateSlide; $n = $d.Slides.Count
      Check 'copy the current slide' $b $n ($n -eq $b + 1)
      $font = { $o = @(); foreach ($x in $d.Slides.Item(1).Shapes) { if ($x.HasTextFrame) { $o += $x.TextFrame.TextRange.Font.NameFarEast + '|' + $x.TextFrame.TextRange.Font.Name } }; $o -join ',' }
      $app.ActiveWindow.View.GotoSlide(1); $b = & $font; Use-Tool $L.formatSlide; $n = & $font
      Check 'one font on this slide' $b $n ($n -ne $b); Save-Shot ($name + '-1')
      $b = $d.Slides.Count; Log ('  form filled: ' + (Invoke-Pane '__lab.fill("outlineText","Q4\nPlan A\nPlan B\n\nQ5\nPlan C")')); Use-Form $L.makeSlides; Start-Sleep -Seconds 3; $n = $d.Slides.Count
      Check 'slides from an outline' $b $n ($n -eq $b + 2); Save-Shot ($name + '-2')
    }
  } catch { Log ('  FN error ' + $_.Exception.Message + ' ' + $_.ScriptStackTrace); $script:fnBad++ }
  try { if ($appKey -eq 'word') { $app.ActiveDocument.Save() } elseif ($appKey -eq 'excel') { $app.ActiveWorkbook.Save() } else { $app.ActivePresentation.Save() }; Log '  saved' } catch { Log ('  save failed: ' + $_.Exception.Message) }
  try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($app) } catch {}
  $app = $null; $d = $null; $w = $null; $t = $null; [GC]::Collect(); [GC]::WaitForPendingFinalizers()
  Write-NewStarterLog $from; Stop-Office
  Log ('RESULT ' + $name + ': functions_ok=' + $script:fnOk + ' functions_failed=' + $script:fnBad)
}
# ---- every tool of the Office version, one after another, on a fresh copy of the same document ----
# ---- tidy pictures for the manual and the introduction page: a made-up report, the tab on top, the side pane open, one tool used ----
function Save-Photo([string]$name) {
  $vs = [System.Windows.Forms.SystemInformation]::VirtualScreen
  $bmp = New-Object System.Drawing.Bitmap($vs.Width, $vs.Height)
  $g = [System.Drawing.Graphics]::FromImage($bmp); $g.CopyFromScreen($vs.Left, $vs.Top, 0, 0, $bmp.Size); $g.Dispose()
  Save-Image $bmp $name 93; $bmp.Dispose()
}
function Run-Photo([string]$appKey, [string]$lang) {
  Close-MachineNote
  $a = $apps[$appKey]; $name = 'photo-' + $lang + '-' + $appKey; Log ''; Log ('=== CASE ' + $name + ' ===')
  if ((Get-OfficeProcs).Count) { Log 'SKIPPED: Office is already running.'; return }
  $n = (Get-Content -LiteralPath (Join-Path $LabDir 'photo\names.json') -Raw -Encoding UTF8 | ConvertFrom-Json).$lang; $all = Get-Content -LiteralPath (Join-Path $LabDir 'fn-labels.json') -Raw -Encoding UTF8 | ConvertFrom-Json; $L = $all.$lang
  $title = [string]$n.$appKey; $file = Join-Path $OutDir ($title + '.' + $a.ext); Copy-Item -LiteralPath (Join-Path $LabDir ('photo\' + $lang + '.' + $a.ext)) -Destination $file -Force
  $t0 = Get-Date; Start-Process -FilePath (Get-OfficeExe $a.exe) -ArgumentList ('"' + $file + '"')
  $main = $null; $tab = $false
  while (-not $tab -and ((Get-Date) - $t0).TotalSeconds -lt 60) {
    Start-Sleep -Seconds 1; Close-SignIn
    $main = Get-Wins @((Get-OfficeProcs) | ForEach-Object { $_.Id }) | Where-Object { $_.Cls -eq $a.cls -and $_.Title.StartsWith($title) } | Select-Object -First 1
    if ($main) { $tab = [bool](@((Get-TabState $main.H).Names | Where-Object { $labels -contains $_ }).Count) }
  }
  Log ('  tab in the ribbon after ' + [int]((Get-Date) - $t0).TotalSeconds + 's: ' + $tab)
  if (-not $tab) { Save-Shot ($name + '-notab'); Stop-Office; return }
  Start-Sleep -Seconds 14; Close-SignIn; Save-Photo ($name + '-1-opened')
  $since = Get-Date; do { $said = Invoke-OpenButton $main.H $labels $buttonLabels; if ($said -ne 'click: tab not found') { break }; Start-Sleep -Seconds 2 } while (((Get-Date) - $since).TotalSeconds -lt 60)
  if (-not (Write-PaneContent $main.H)) { Save-Shot ($name + '-nopane'); Stop-Office; return }
  Log ('  guide closed: ' + (Invoke-Pane ('__lab.press(' + (Get-Js $L.skip) + ',4000)'))); Start-Sleep -Seconds 1
  Log ('  news card closed: ' + (Invoke-Pane ('__lab.press(' + (Get-Js $n.hide) + ',4000)'))); Start-Sleep -Seconds 1
  $app = $null; try { $app = [Runtime.InteropServices.Marshal]::GetActiveObject($a.progId) } catch { Log ('  not reachable: ' + $_.Exception.Message); Stop-Office; return }
  try {
    [void](Invoke-Pane 'window.scrollTo(0,0)'); [System.Windows.Forms.Cursor]::Position = New-Object System.Drawing.Point(760, 700); Start-Sleep -Seconds 11; Save-Photo ($name + '-2-pane')
    if ($appKey -eq 'word') {
      $d = $app.ActiveDocument; $d.Tables.Item(1).Cell(1, 1).Range.Select(); $app.Selection.Collapse(1)
      Log ('  tool: ' + (Invoke-Pane ('__lab.tool(' + (Get-Js $L.tableBeautify) + ',' + (Get-Js $L.run) + ')')))
    } else {
      $w = $app.ActiveWorkbook.Worksheets.Item(1); [void]$w.Range('A1:G11').Select()
      Log ('  tool: ' + (Invoke-Pane ('__lab.open(' + (Get-Js $L.formatHeader) + ')')))
    }
    $q = Invoke-Pane '__lab.confirm(4000)'; $st = Invoke-Pane '__lab.idle(25000)' 40; Log ('  question="' + $q + '" message="' + $st + '"'); Start-Sleep -Seconds 2
    if ($appKey -eq 'excel') { [void]$app.ActiveWorkbook.Worksheets.Item(1).Range('A1').Select() }
    [System.Windows.Forms.Cursor]::Position = New-Object System.Drawing.Point(760, 700); Start-Sleep -Seconds 2; Save-Photo ($name + '-3-after')
    [void](Invoke-Pane 'window.scrollTo(0,0)'); Start-Sleep -Seconds 1; Save-Photo ($name + '-4-top')
  } catch { Log ('  FAILED ' + $_.Exception.Message); Save-Shot ($name + '-failed') }
  try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($app) } catch {}
  $app = $null; $d = $null; $w = $null; [GC]::Collect(); [GC]::WaitForPendingFinalizers()
  Stop-Office; Log ('RESULT ' + $name + ': done')
}
function Get-DocProp($d, [string]$name) { try { $props = $d.BuiltInDocumentProperties; $b = [Reflection.BindingFlags]; $item = [System.__ComObject].InvokeMember('Item', $b::GetProperty, $null, $props, @($name)); return [string][System.__ComObject].InvokeMember('Value', $b::GetProperty, $null, $item, $null) } catch { return 'unreadable' } }
# Files the toolbox (or Office) made since a moment, in the places where a person would look and in the toolbox's own folder.
function Write-NewFiles([datetime]$since) {
  foreach ($dir in @((Join-Path $env:USERPROFILE 'Downloads'), [Environment]::GetFolderPath('Desktop'), [Environment]::GetFolderPath('MyDocuments'), $AppDir, $OutDir)) {
    if (-not $dir -or -not (Test-Path -LiteralPath $dir)) { continue }
    Get-ChildItem -LiteralPath $dir -Recurse -File -ErrorAction SilentlyContinue | Where-Object { $_.LastWriteTime -gt $since -and $_.Name -notmatch '^(~\$|sweep-work)' -and $_.Extension -notin '.log', '.jpg', '.txt', '.tmp' } | Select-Object -First 8 | ForEach-Object { Log ('      file: ' + $_.FullName + ' ' + $_.Length) }
  }
}
function Get-WordState($d) {
  $o = New-Object System.Collections.Generic.List[string]
  $i = 0
  foreach ($p in $d.Paragraphs) {
    $i++; if ($i -gt 90) { break }
    $r = $p.Range; $f = $p.Format; $t = ([string]$r.Text) -replace '[\r\n\a]', '' -replace '\f', '[page break]' -replace '\t', '[tab]' -replace '\v', '[line]' ; if ($t.Length -gt 90) { $t = $t.Substring(0, 90) + '..' }
    $o.Add('P|' + $t + '|style ' + $p.Style.NameLocal + '|level ' + $p.OutlineLevel + '|align ' + $p.Alignment + '|size ' + $r.Font.Size + '|bold ' + $r.Font.Bold + '|font ' + $r.Font.NameFarEast + '/' + $r.Font.Name + '|line ' + $f.LineSpacingRule + '/' + [int]$f.LineSpacing + '|indent ' + [int]$f.FirstLineIndent + '/' + [int]$f.LeftIndent + '|flow ' + $f.PageBreakBefore + $f.KeepWithNext + $f.KeepTogether + $f.WordWrap + '|tabs ' + $f.TabStops.Count + $(if ($f.WordWrap -eq 0) { '|may break inside words' }))
  }
  foreach ($t in $d.Tables) { $c = $t.Cell(1, 1); if (-not $t.Uniform) { $o.Add('TABLE|merged cells|head bold ' + $c.Range.Font.Bold + '|head fill ' + $c.Shading.BackgroundPatternColor + '|lines of every cell (top left bottom right): ' + ((@($t.Range.Cells) | ForEach-Object { $y = $_; '' + $y.RowIndex + ',' + $y.ColumnIndex + '=' + ((-1..-4 | ForEach-Object { try { $y.Borders.Item($_).LineStyle } catch { '?' } }) -join '') }) -join ' ')); continue }; $o.Add('TABLE|' + $t.Rows.Count + 'x' + $t.Columns.Count + '|head bold ' + $t.Rows.Item(1).Range.Font.Bold + '|head fill ' + $c.Shading.BackgroundPatternColor + '|borders ' + $t.Borders.Enable + ' (top left bottom right inside-h inside-v: ' + ((-1..-6 | ForEach-Object { try { $t.Borders.Item($_).LineStyle } catch { '?' } }) -join ' ') + ')' + '|head repeats ' + $t.Rows.Item(1).HeadingFormat + '|cell align ' + $c.VerticalAlignment + '|width ' + $t.PreferredWidthType + '/' + [int]$t.PreferredWidth + '|break ' + $t.Rows.AllowBreakAcrossPages) }
  foreach ($x in $d.InlineShapes) { $o.Add('PICTURE|' + [Math]::Round($x.Width, 1) + 'x' + [Math]::Round($x.Height, 1) + '|line ' + $x.Range.ParagraphFormat.LineSpacingRule) }
  foreach ($x in $d.Shapes) { $o.Add('FLOATING|' + $x.Name + '|' + [int]$x.Width + 'x' + [int]$x.Height) }
  foreach ($x in $d.Sections) { $g = $x.PageSetup; $o.Add('SECTION|landscape ' + $g.Orientation + '|margins ' + [Math]::Round($g.TopMargin / 28.35, 2) + ' ' + [Math]::Round($g.BottomMargin / 28.35, 2) + ' ' + [Math]::Round($g.LeftMargin / 28.35, 2) + ' ' + [Math]::Round($g.RightMargin / 28.35, 2) + '|header "' + ([string]$x.Headers.Item(1).Range.Text).Trim() + '" shapes ' + $x.Headers.Item(1).Shapes.Count) }
  foreach ($x in $d.Comments) { $o.Add('COMMENT|' + $x.Scope.Text + '|' + ([string]$x.Range.Text)) }
  $o.Add('COUNT|revisions ' + $d.Revisions.Count + '|tracking ' + $d.TrackRevisions + '|fields ' + $d.Fields.Count + '|pages ' + $d.ComputeStatistics(2) + '|author "' + (Get-DocProp $d 'Author') + '"')
  return ,$o.ToArray()
}
function Get-ExcelState($wb) {
  $o = New-Object System.Collections.Generic.List[string]
  foreach ($w in $wb.Worksheets) {
    $u = $w.UsedRange; $n = 0
    $o.Add('SHEET|' + $w.Name + '|' + $u.Address($false, $false) + '|charts ' + $w.ChartObjects().Count + '|shapes ' + $w.Shapes.Count + '|filter ' + $w.AutoFilterMode + '|rules ' + $w.Cells.FormatConditions.Count)
    try { $g = $w.PageSetup; $o.Add('PRINT|' + $w.Name + '|titles ' + $g.PrintTitleRows + '|area ' + $g.PrintArea + '|zoom ' + $g.Zoom + '|fit ' + $g.FitToPagesWide + '/' + $g.FitToPagesTall + '|footer ' + $g.LeftFooter + $g.CenterFooter + $g.RightFooter + '|grid ' + $g.PrintGridlines) } catch { $o.Add('PRINT|' + $w.Name + '|not readable: ' + $_.Exception.Message) }
    if ($u.Rows.Count * $u.Columns.Count -gt 900) { $u = $w.Range('A1:X24') }
    foreach ($c in $u.Cells) {
      $n++; $x = [string]$c.Formula; $fill = $c.Interior.ColorIndex; if ($x -eq '' -and $fill -lt 0 -and -not $c.MergeCells) { continue }
      $o.Add('C|' + $w.Name + '!' + $c.Address($false, $false) + '|' + $x + '|shows ' + $c.Text + '|' + $c.NumberFormat + '|fill ' + $(if ($fill -lt 0) { '-' } else { ([int]$c.Interior.Color).ToString('X6') }) + '|bold ' + $c.Font.Bold + '|align ' + $c.HorizontalAlignment + '|wrap ' + $c.WrapText + '|shrink ' + $c.ShrinkToFit + $(if ($c.MergeCells) { '|merged ' + $c.MergeArea.Address($false, $false) } else { '' }))
    }
    foreach ($k in 1..8) { $o.Add('WIDTH|' + $w.Name + '|col ' + $k + '|' + $w.Columns.Item($k).ColumnWidth) }
    foreach ($x in $w.Shapes) { $o.Add('SHAPE|' + $w.Name + '|' + $x.Type + '|' + [int]$x.Left + ',' + [int]$x.Top + ' ' + [int]$x.Width + 'x' + [int]$x.Height + '|cell ' + $(try { $x.TopLeftCell.Address($false, $false) } catch { '-' })) }
    foreach ($x in $w.Cells.FormatConditions) { try { $o.Add('RULE|' + $w.Name + '|' + $x.AppliesTo.Address($false, $false) + '|' + $x.Type + '|' + $x.Formula1) } catch { $o.Add('RULE|' + $w.Name + '|' + $x.AppliesTo.Address($false, $false) + '|' + $x.Type) } }
    try { $v = $w.Cells.SpecialCells(-4174); if ($v) { $o.Add('VALIDATION|' + $w.Name + '|' + $v.Address($false, $false) + '|' + $v.Cells.Item(1).Validation.Type + '|' + $v.Cells.Item(1).Validation.Formula1) } } catch {}
  }
  return ,$o.ToArray()
}
function Get-PptState($d) {
  $o = New-Object System.Collections.Generic.List[string]
  foreach ($s in $d.Slides) {
    $n = ''; try { $n = ([string]$s.NotesPage.Shapes.Placeholders.Item(2).TextFrame.TextRange.Text) } catch {}
    $o.Add('SLIDE|' + $s.SlideIndex + '|shapes ' + $s.Shapes.Count + '|animations ' + $s.TimeLine.MainSequence.Count + '|notes ' + $n)
    foreach ($x in $s.Shapes) {
      $t = ''; if ($x.HasTextFrame) { $r = $x.TextFrame.TextRange; $t = '|' + (([string]$r.Text) -replace '[\r\v]', '[line]') + '|font ' + $r.Font.NameFarEast + '/' + $r.Font.Name + ' ' + $r.Font.Size }
      $o.Add('S|' + $s.SlideIndex + '|' + $x.Name + '|' + [int]$x.Left + ',' + [int]$x.Top + ' ' + [int]$x.Width + 'x' + [int]$x.Height + $t)
    }
  }
  return ,$o.ToArray()
}
# What is different now: lines that are gone (-) and lines that are new (+).
function Write-Diff([string[]]$before, [string[]]$after, [int]$max) {
  $d = @(Compare-Object -ReferenceObject $before -DifferenceObject $after)
  $gone = @($d | Where-Object { $_.SideIndicator -eq '<=' } | ForEach-Object { $_.InputObject }); $new = @($d | Where-Object { $_.SideIndicator -eq '=>' } | ForEach-Object { $_.InputObject })
  foreach ($x in @($gone | Select-Object -First $max)) { Log ('      - ' + $x) }
  foreach ($x in @($new | Select-Object -First $max)) { Log ('      + ' + $x) }
  if ($gone.Count -gt $max -or $new.Count -gt $max) { Log ('      (' + $gone.Count + ' lines gone, ' + $new.Count + ' lines new)') }
  return ($gone.Count + $new.Count)
}
function Select-Word($d, [string]$sel) {
  $all = $d.Paragraphs
  if ($sel -match '^p(\d+)(?:-(\d+))?$') { $a = [int]$Matches[1]; $b = $(if ($Matches[2]) { [int]$Matches[2] } else { $a }); $r = $d.Range($all.Item($a).Range.Start, $all.Item($b).Range.End); $r.Select() }
  elseif ($sel -eq 'all') { $d.Content.Select() }
  elseif ($sel -eq 'tail') { $r = $d.Range($all.Item($all.Count - 1).Range.Start, $all.Item($all.Count).Range.End); $r.Select() }
  elseif ($sel -eq 'cell') { $r = $d.Tables.Item(1).Cell(2, 2).Range; $r.Collapse(1); $r.Select() }
  elseif ($sel -eq 'last') { $r = $all.Item($all.Count).Range; $r.MoveEnd(1, -1) | Out-Null; $r.Collapse(0); $r.Select() }
  else { $r = $d.Range(0, 0); $r.Select() }
}
# ---- what the word-wrap switch really does: is a long Latin word cut at the end of a line or moved down whole? ----
function Run-Wrap([string]$name) {
  Log ''; Log ('=== CASE ' + $name + ' (what WordWrap does in real Word) ===')
  if ((Get-OfficeProcs).Count) { Log 'SKIPPED: Office is already running.'; return }
  $app = New-Object -ComObject Word.Application
  try {
    $d = $app.Documents.Add(); $token = 'ABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789'
    $d.Content.Text = ([string][char]0x8BBE) * 32 + $token + ([string][char]0x5907) * 20
    foreach ($v in -1, 0) {
      $p = $d.Paragraphs.Item(1); $p.Format.WordWrap = $v; $d.Repaginate()
      $a = $d.Range(32, 33).Information(10); $b = $d.Range(32 + $token.Length - 1, 32 + $token.Length).Information(10)
      $x = [regex]::Match([string]$p.Range.WordOpenXML, '<w:body>.*?</w:pPr>').Value; $w = [regex]::Match($x, '<w:wordWrap[^>]*>').Value
      Log ('  WordWrap=' + $v + ' reads back ' + $p.Format.WordWrap + ' xml "' + $w + '": first letter on line ' + $a + ', last letter on line ' + $b)
      Log ('RESULT ' + $name + '-' + $v + ': ' + $(if ($a -eq $b) { 'the word stays whole' } else { 'the word is cut' }))
    }
    $d.Saved = $true
  } catch { Log ('  FAILED ' + $_.Exception.Message) }
  $d = $null; $p = $null; try { $app.Quit(0) } catch {}; [void][Runtime.InteropServices.Marshal]::ReleaseComObject($app); $app = $null; [GC]::Collect(); [GC]::WaitForPendingFinalizers(); Start-Sleep -Seconds 3; Stop-Office
}
function Run-Sweep([string]$name, [string]$appKey, [string]$only) {
  Close-MachineNote
  $a = $apps[$appKey]; Log ''; Log ('=== CASE ' + $name + ' (' + $appKey + ', every tool of the side pane) ===')
  if ((Get-OfficeProcs).Count) { Log 'SKIPPED: Office is already running.'; return }
  $file = Join-Path $OutDir ('sweep-work.' + $a.ext); Copy-Item -LiteralPath (Join-Path $LabDir ('sweep.' + $a.ext)) -Destination $file -Force
  $source = Join-Path $LabDir ('sweep.' + $a.ext); $t0 = Get-Date
  Start-Process -FilePath (Get-OfficeExe $a.exe) -ArgumentList ('"' + $file + '"')
  $main = $null; $tab = $false
  while (-not $tab -and ((Get-Date) - $t0).TotalSeconds -lt 60) {
    Start-Sleep -Seconds 1; Close-SignIn
    $main = Get-Wins @((Get-OfficeProcs) | ForEach-Object { $_.Id }) | Where-Object { $_.Cls -eq $a.cls -and $_.Title -like 'sweep-work*' } | Select-Object -First 1
    if ($main) { $tab = [bool](@((Get-TabState $main.H).Names | Where-Object { $labels -contains $_ }).Count) }
  }
  if (-not $tab) { Save-Shot ($name + '-notab'); Stop-Office; Log ('RESULT ' + $name + ': no tab'); return }
  Start-Sleep -Seconds 8; Close-SignIn
  # On a slow start the tab may need longer: look again until it is there, as a person would (up to 60 s).
  $since = Get-Date; do { $said = Invoke-OpenButton $main.H $labels $buttonLabels; if ($said -ne 'click: tab not found') { break }; Start-Sleep -Seconds 2 } while (((Get-Date) - $since).TotalSeconds -lt 60)
  Log ('  ' + $said + ' (after ' + [int]((Get-Date) - $since).TotalSeconds + ' s of looking)')
  if (-not (Write-PaneContent $main.H)) { Save-Shot ($name + '-nopane'); Stop-Office; Log ('RESULT ' + $name + ': the side pane did not open'); return }
  $lang = [string](Invoke-Pane 'document.documentElement.lang'); $all = Get-Content -LiteralPath (Join-Path $LabDir 'fn-labels.json') -Raw -Encoding UTF8 | ConvertFrom-Json
  [void](Invoke-Pane ('__lab.press(' + (Get-Js $(if ($lang -like 'ja*') { $all.ja.skip } elseif ($lang -like 'en*') { $all.en.skip } else { $all.zh.skip })) + ',4000)')); Start-Sleep -Seconds 2
  $app = $null; try { $app = [Runtime.InteropServices.Marshal]::GetActiveObject($a.progId) } catch { Log ('  not reachable: ' + $_.Exception.Message); Stop-Office; return }
  $plan = @((Get-Content -LiteralPath (Join-Path $LabDir 'sweep-plan.json') -Raw -Encoding UTF8 | ConvertFrom-Json).$appKey)
  $ok = 0; $bad = 0; $k = 0; $dirty = $false
  $master = @()
  if ($appKey -eq 'excel') {
    # The untouched sheets come from a second workbook that is open but not shown.
    $wb = $app.ActiveWorkbook; $app.DisplayAlerts = $false; $store = $app.Workbooks.Open($source, 0, $true); $app.Windows.Item($store.Name).Visible = $false; $wb.Activate()
    foreach ($w in @($store.Worksheets)) { $master += [string]$w.Name }
  }
  $orig = $null; if ($appKey -eq 'word') { $app.ActiveDocument.TrackRevisions = $false; $orig = Get-WordState $app.ActiveDocument }
  $seen = @(Get-Wins @((Get-OfficeProcs) | ForEach-Object { $_.Id }) | ForEach-Object { [string]$_.H })
  foreach ($op in $plan) {
    $k++; $id = $(if ($op.id) { [string]$op.id } else { 'quick:' + $op.quick })
    if ($only -match '^(\d+)-(\d+)$') { if ($k -lt [int]$Matches[1] -or $k -gt [int]$Matches[2]) { continue } } elseif ($only -and $only.Split('+') -notcontains $id) { continue }
    Log (''); Log ('TOOL ' + $k + ' ' + $id + $(if ($op.sel) { ' at ' + $op.sel }) + $(if ($op.at) { ' at ' + $op.at }) + $(if ($op.prep) { ' prepared: ' + $op.prep }) + $(if ($op.note) { ' (' + $op.note + ')' }))
    try {
      if ($appKey -eq 'word') {
        $d = $app.ActiveDocument; $d.TrackRevisions = $false
        if ($dirty) {
          # Ctrl+Z was not enough: put the text back by hand.
          while ($d.Comments.Count) { $d.Comments.Item(1).Delete() }; if ($d.Revisions.Count) { $d.Revisions.AcceptAll() }; $d.Content.Delete() | Out-Null
          foreach ($h in 1..3) { $x = $d.Sections.Item(1).Headers.Item($h); $x.Range.Delete() | Out-Null; while ($x.Shapes.Count) { $x.Shapes.Item(1).Delete() } }
          $d.Content.ParagraphFormat.Reset(); $d.Content.Font.Reset(); $d.Range(0, 0).InsertFile($source) | Out-Null; $g = $d.PageSetup; $g.Orientation = 0; $g.TopMargin = 72; $g.BottomMargin = 72; $g.LeftMargin = 90; $g.RightMargin = 90
          $d.UndoClear(); $orig = Get-WordState $d; $dirty = $false
        }
        if ($op.prep -eq 'headings') { foreach ($h in 2, 6, 7) { $d.Paragraphs.Item($h).Style = -2 } }
        if ($op.prep -eq 'wrapon') { foreach ($h in 3, 15) { $d.Paragraphs.Item($h).Format.WordWrap = 0 } }
        if ($op.prep -eq 'oddtables') {
          foreach ($size in @(1, 1), @(1, 3), @(3, 1), @(3, 3)) { $d.Content.InsertParagraphAfter(); $d.Content.InsertParagraphAfter(); $x = $d.Tables.Add($d.Paragraphs.Item($d.Paragraphs.Count).Range, $size[0], $size[1]); $x.Cell(1, 1).Range.Text = 'A' }
          $x.Cell(1, 1).Merge($x.Cell(1, 2)); $x.Cell(2, 3).Merge($x.Cell(3, 3))
        }
        if ($op.prep -eq 'odd') { $x = $d.Paragraphs.Item(7).Range.Font; $x.Name = 'Impact'; $x.NameFarEast = 'KaiTi'; $x.Size = 22 }
        if ($op.prep -eq 'watermark') { $x = $d.Sections.Item(1).Headers.Item(1).Shapes.AddTextEffect(0, 'DRAFT', 'Arial', 60, 0, 0, 100, 100); $x.Name = 'PowerPlusWaterMarkObject1' }
        if ($op.prep -eq 'spaces') { $r = $d.Paragraphs.Item(3).Range; $r.MoveEnd(1, -1) | Out-Null; $r.Text = ($r.Text -replace '([^\x00-\x7f])([A-Za-z0-9])', '$1 $2' -replace '([A-Za-z0-9])([^\x00-\x7f])', '$1 $2') }
        if ($op.prep -eq 'review') { [void]$d.Comments.Add($d.Paragraphs.Item(3).Range, 'please check'); $d.TrackRevisions = $true; $d.Paragraphs.Item(1).Range.InsertBefore('X') }
        $before = Get-WordState $d; Select-Word $d ([string]$op.sel)
      } elseif ($appKey -eq 'excel') {
        $wb.Activate()
        if (-not $op.note) {
          $old = @($wb.Worksheets); $names = @($(if (@('mergeSheets', 'renameSheets', 'sheetIndex', 'exportSheets') -contains $id) { $master[0]; $master[-1] } else { ([string]$op.at).Split('!')[0] })); $made = @()
          foreach ($n in $names) { $store.Worksheets.Item($n).Copy([Type]::Missing, $wb.Worksheets.Item($wb.Worksheets.Count)); $made += $wb.Worksheets.Item($wb.Worksheets.Count) }
          foreach ($x in $old) { $x.Visible = -1; [void]$x.Delete() }
          for ($i = 0; $i -lt $names.Count; $i++) { $made[$i].Name = $names[$i] }
        }
        $w = $wb.Worksheets.Item(([string]$op.at).Split('!')[0]); $w.Activate(); $addr = ([string]$op.at).Split('!')[1]
        if ($op.prep -eq 'title') { $w.Range('A10').Value2 = 'Title of the table' }
        if ($op.prep -eq 'same') { $w.Range('B3').Value2 = $w.Range('B2').Value2 }
        if ($op.prep -eq 'room') { $w.Range('D:D').Clear() | Out-Null; $w.Range('E:F').Clear() | Out-Null }
        if ($op.prep -eq 'picture') { $x = $w.Shapes.AddShape(1, 700, 5, 200, 60); $w.Range('H1').Select() | Out-Null; $x.Left = $w.Range('H1').Left + 4; $x.Top = 3 }
        if ($op.prep -eq 'realpicture') {
          $png = Join-Path $OutDir 'sweep-photo.png'; Add-Type -AssemblyName System.Drawing; $b = New-Object System.Drawing.Bitmap 400, 120; $g = [System.Drawing.Graphics]::FromImage($b); $g.Clear([System.Drawing.Color]::SteelBlue); $g.Dispose(); $b.Save($png); $b.Dispose()
          [void]$w.Shapes.AddPicture($png, 0, -1, $w.Range('H1').Left + 4, 3, 200, 60)
        }
        if ($op.prep -eq 'blankrows') { [void]$w.Rows.Item(3).Insert(); [void]$w.Rows.Item(6).Insert() }
        $before = Get-ExcelState $wb; $w.Range($addr).Select() | Out-Null; if ($op.active) { $w.Range([string]$op.active).Activate() | Out-Null }
      } else {
        $d = $app.ActivePresentation
        if ($k -gt 1) { while ($d.Slides.Count) { $d.Slides.Item(1).Delete() }; $d.Slides.InsertFromFile($source, 0) | Out-Null }
        $before = Get-PptState $d; $app.ActiveWindow.View.GotoSlide([int]$op.slide)
      }
      Start-Sleep -Milliseconds 400; $since = Get-Date
      $o = $(if ($op.opts) { ConvertTo-Json -InputObject $op.opts -Compress } else { '{}' })
      if ($op.quick) { $q = @{}; foreach ($x in 'column', 'value', 'pick', 'options') { if ($op.$x) { $q[$x] = [string]$op.$x } }; $raw = Invoke-Pane ('__lab.quick(' + (Get-Js ([string]$op.quick)) + ',' + (ConvertTo-Json -InputObject $q -Compress) + ')') 80 }
      elseif ($op.call) { $raw = Invoke-Pane ([string]$op.call) 120 }
      else { $raw = Invoke-Pane ('__lab.go(' + (Get-Js $id) + ',' + $o + ')') 100 }
      $r = $raw | ConvertFrom-Json
      foreach ($x in @($r.asked)) { Log ('    asked: ' + ($x -replace '[\r\n]+', ' / ')) }
      Log ('    ' + $(if ($r.busy) { 'STILL BUSY ' } else { '' }) + $(if ($r.error) { 'ERROR ' } else { 'said ' }) + (([string]$r.said) -replace '[\r\n]+', ' / '))
      Start-Sleep -Milliseconds 500
      $after = $(if ($appKey -eq 'word') { Get-WordState $app.ActiveDocument } elseif ($appKey -eq 'excel') { Get-ExcelState $wb } else { Get-PptState $app.ActivePresentation })
      $n = @(Write-Diff $before $after $(if ($op.lines) { [int]$op.lines } else { 26 }))[-1]; if (-not $n) { Log '      document: no difference' }
      if ($appKey -eq 'excel' -and $n -and $id -ne 'spotlight' -and $id -ne 'backupFile') {
        # Can the person take it back? The Undo button of Excel itself, pressed as often as it is offered (30 times at most).
        $z = 0; try { while ($z -lt 30 -and $app.CommandBars.GetEnabledMso('Undo')) { $app.CommandBars.ExecuteMso('Undo'); $z++; Start-Sleep -Milliseconds 250 } } catch { Log ('      Undo: ' + $_.Exception.Message) }
        $back = Get-ExcelState $wb; $left = @(Compare-Object -ReferenceObject $before -DifferenceObject $back)
        Log ('      Undo pressed ' + $z + ' times: ' + $(if ($left.Count) { 'NOT back, ' + $left.Count + ' lines differ' } else { 'everything is back as before' })); if ($left.Count) { [void](Write-Diff $before $back 5) }
      }
      if ($appKey -eq 'powerpoint' -and $n) {
        # The same with PowerPoint: press Undo until the slides are as they were (30 times at most).
        $z = 0; $left = @(1); try { while ($z -lt 30 -and $left.Count -and $app.CommandBars.GetEnabledMso('Undo')) { $app.CommandBars.ExecuteMso('Undo'); $z++; Start-Sleep -Milliseconds 400; $back = Get-PptState $app.ActivePresentation; $left = @(Compare-Object -ReferenceObject $before -DifferenceObject $back) } } catch { Log ('      Undo: ' + $_.Exception.Message) }
        Log ('      Undo pressed ' + $z + ' times: ' + $(if ($left.Count) { 'NOT back, ' + $left.Count + ' lines differ' } else { 'everything is back as before' })); if ($left.Count -and $z) { [void](Write-Diff $before $back 5) }
      }
      if ($id -eq 'spotlight') { [void]$w.Range('E6').Select(); Start-Sleep -Seconds 2; Log '      then the person clicks E6:'; [void](Write-Diff $after (Get-ExcelState $wb) 6) }
      if ($r.error) { $bad++ } else { $ok++ }
      Write-NewFiles $since
      foreach ($x in (Get-Wins @((Get-OfficeProcs) | ForEach-Object { $_.Id }))) { if ($seen -notcontains [string]$x.H -and $x.W -gt 200 -and $x.Ht -gt 100) { Log ('      new window: class=' + $x.Cls + ' "' + $x.Title + '" ' + $x.W + 'x' + $x.Ht); $seen += [string]$x.H } }
      if (@('officialFormatCn', 'businessFormatJa', 'tableBeautify', 'quickChart', 'codesBatch', 'attendanceStats', 'payrollSlips', 'arrangeVisuals', 'formatSlide', 'spotlight', 'alignOptions', 'fitPictures') -contains $id) { Save-Shot ($name + '-' + $k + '-' + $id) }
      if ($appKey -eq 'word') {
        $d = $app.ActiveDocument; $d.TrackRevisions = $false; $z = 0; while ($z -lt 400 -and $d.Undo(1)) { $z++ }
        $back = Get-WordState $d; $dirty = @(Compare-Object -ReferenceObject $orig -DifferenceObject $back).Count -gt 0
        if ($dirty) { Log ('      Ctrl+Z (' + $z + ' steps) does not bring the document back:'); [void](Write-Diff $orig $back 5) }
      }
    } catch { $bad++; $dirty = $true; Log ('    TOOL FAILED ' + $_.Exception.Message + ' ' + (([string]$_.ScriptStackTrace) -replace '[\r\n]+', ' / ')); Save-Shot ($name + '-' + $k + '-failed'); if (-not (Get-OfficeProcs).Count) { Log '    Office is gone, stopping this case'; break } }
  }
  Save-Shot ($name + '-end')
  try { if ($appKey -eq 'word') { $app.ActiveDocument.Saved = $true } elseif ($appKey -eq 'excel') { $wb.Saved = $true; $store.Close($false) } else { $app.ActivePresentation.Saved = -1 } } catch {}
  try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($app) } catch {}
  $app = $null; $d = $null; $w = $null; $wb = $null; $store = $null; $old = $null; $made = $null; $x = $null; $r = $null; [GC]::Collect(); [GC]::WaitForPendingFinalizers()
  Stop-Office
  Log ('RESULT ' + $name + ': tools_ok=' + $ok + ' tools_with_error=' + $bad)
}
# ---- the coloured notice under the tab: does it come back after the person has pressed its button, and where does Office remember it? ----
function Get-RegState {
  $f = Join-Path $OutDir 'office.reg.txt'; & reg.exe export 'HKCU\Software\Microsoft\Office' $f /y 2>&1 | Out-Null
  $o = New-Object System.Collections.Generic.List[string]; $key = ''; $long = ''
  foreach ($l in [IO.File]::ReadAllLines($f)) {
    if ($l -match '^\[(.+)\]$') { $key = $Matches[1] -replace '^HKEY_CURRENT_USER\\Software\\Microsoft\\Office\\', ''; $o.Add('[' + $key + ']') } elseif ($l) { $t = $l; if ($t.Length -gt 160) { $t = $t.Substring(0, 160) + '..' }; $o.Add($key + ' :: ' + $t) }
  }
  Remove-Item -LiteralPath $f -Force -ErrorAction SilentlyContinue
  return ,$o.ToArray()
}
function Write-RegDiff([string]$what, [string[]]$a, [string[]]$b) {
  $skip = 'Roaming|ExperimentConfigs|ExperimentEcs|Resiliency|\\MRU|File MRU|Place MRU|ConfigContextData|Reading Locations|Licensing|FeatureUsage|ULS|DocumentCache|AppLaunch|UserInfo|Identity|ServicesManagerCache|LastRequest|Diagnostics'
  $d = @(Compare-Object -ReferenceObject $a -DifferenceObject $b); $show = @($d | Where-Object { $_.InputObject -notmatch $skip })
  Log ('  registry, ' + $what + ': ' + $d.Count + ' lines differ, ' + $show.Count + ' worth a look')
  foreach ($x in @($show | Select-Object -First 45)) { Log ('    ' + $(if ($x.SideIndicator -eq '=>') { '+ ' } else { '- ' }) + $x.InputObject) }
}
function Run-Callout([string]$name, [string]$appKey) {
  Close-MachineNote
  $a = $apps[$appKey]; Log ''; Log ('=== CASE ' + $name + ' (' + $appKey + ', the notice under the tab) ===')
  foreach ($round in 1..4) {
    if ((Get-OfficeProcs).Count) { Log 'SKIPPED: Office is already running.'; return }
    Log (''); Log ('  -- start ' + $round + $(if ($round -eq 2) { ' (this time the person presses the button of the notice)' }))
    $r0 = Get-RegState; $t0 = Get-Date; $from = (Get-StarterLog).Count; [LabWatch]::Start($officeNames)
    Start-Process -FilePath (Get-OfficeExe $a.exe) -ArgumentList ('"' + (Join-Path $LabDir ('plain.' + $a.ext)) + '"')
    $note = $null; $tabAt = -1; $noteAt = -1
    while (((Get-Date) - $t0).TotalSeconds -lt 24) {
      Start-Sleep -Milliseconds 500; Close-SignIn; $sec = [int]((Get-Date) - $t0).TotalSeconds
      $wins = Get-Wins @((Get-OfficeProcs) | ForEach-Object { $_.Id }); $main = $wins | Where-Object { $_.Cls -eq $a.cls -and $_.Title -match '^(plain|second)' } | Select-Object -First 1
      if ($main -and $tabAt -lt 0) { $st = Get-TabState $main.H; if (@($st.Names | Where-Object { $labels -contains $_ }).Count) { $tabAt = $sec } }
      $w = $wins | Where-Object { $_.Cls -eq 'Net UI Tool Window' -and $_.W -gt 150 -and $_.Ht -gt 80 } | Select-Object -First 1
      if ($w -and -not $note) { $note = $w; $noteAt = $sec }
    }
    $sel = $(if ($main) { (Get-TabState $main.H).Selected } else { '?' })
    Log ('  tab after ' + $tabAt + 's, notice after ' + $noteAt + 's, selected tab: ' + $sel + ', keyboard goes to: ' + [LabWatch]::Front()); Save-Shot ($name + '-' + $round)
    foreach ($l in [LabWatch]::Stop()) { if ($l -match 'Net UI Tool Window|NUIDialog') { Log ('  eye ' + $l) } }
    foreach ($l in [LabWatch]::Totals()) { Log ('  eye total ' + $l) }
    Write-NewStarterLog $from
    $r1 = $r0; if ($round -eq 2 -and $note) { $r1 = Get-RegState }
    if ($round -eq 2 -and $note) {
      Write-Controls $note.H '    notice offers'
      $el = Get-Element $note.H; $b = $null; foreach ($e in (Find-Type $el ([System.Windows.Automation.ControlType]::Button))) { if ($e.Current.Name -and -not $e.Current.BoundingRectangle.IsEmpty) { $b = $e } }
      if ($b) { [void](Click-Element $b ('the button "' + $b.Current.Name + '"')); Start-Sleep -Seconds 3; Log ('  notice gone: ' + (-not (Get-Wins @((Get-OfficeProcs) | ForEach-Object { $_.Id }) | Where-Object { $_.H -eq $note.H }))); Save-Shot ($name + '-' + $round + '-pressed'); $r2 = Get-RegState; Write-RegDiff 'after the button' $r1 $r2 } else { Log '  no button found' }
    }
    Close-Windows; $t1 = Get-Date; while ((Get-OfficeProcs).Count -and ((Get-Date) - $t1).TotalSeconds -lt 40) { Start-Sleep -Milliseconds 500 }
    Log ('  the person closes the window: program ended ' + $(if ((Get-OfficeProcs).Count) { 'NOT within 40 s' } else { 'after ' + [int]((Get-Date) - $t1).TotalSeconds + 's' }))
    Stop-Office
    Log ('RESULT ' + $name + '-' + $round + ': tab=' + $tabAt + 's notice=' + $noteAt + 's selected=' + $sel)
  }
}
function Set-Service([string]$to) {
  if ($to -eq 'stop') {
    $node = Join-Path $AppDir 'runtime\node.exe'
    $own = @(Get-CimInstance Win32_Process -Filter "Name='node.exe'" | Where-Object { $_.ExecutablePath -eq $node })
    foreach ($p in $own) { Stop-Process -Id $p.ProcessId -Force -ErrorAction SilentlyContinue }
    Start-Sleep -Seconds 2; Log ('toolbox service stopped (' + $own.Count + ' process)')
  } else { & powershell.exe -NoProfile -ExecutionPolicy Bypass -File (Join-Path $AppDir 'Launch.ps1') -NoOpen 2>&1 | ForEach-Object { Log ('  ' + $_) }; Log ('toolbox service started, exit code ' + $LASTEXITCODE) }
  $up = $false; try { $up = (Invoke-WebRequest -Uri 'https://localhost:39128/office/taskpane.html' -UseBasicParsing -TimeoutSec 8).StatusCode -eq 200 } catch {}
  Log ('  toolbox https answers: ' + $up)
}
# Runs a package script the way its .cmd does and answers the certificate question of Windows (test machine only).
function Run-Package([string]$script, [string]$arguments) {
  Log ''; Log ('=== ' + $script + ' ' + $arguments + ' ===')
  [LabDog]::Allow(150)
  $file = Join-Path (Split-Path -Parent $AppDir) $script; $log = Join-Path $OutDir ($script + '.txt')
  $p = Start-Process -FilePath (Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe') -ArgumentList ('-NoProfile -ExecutionPolicy Bypass -Command "[Console]::OutputEncoding=[Text.Encoding]::UTF8; & ''' + $file + ''' ' + $arguments + '; exit $LASTEXITCODE"') -PassThru -WindowStyle Hidden -RedirectStandardOutput $log -RedirectStandardError ($log + '.err')
  $null = $p.Handle; $t0 = Get-Date; $asked = 0
  while (-not $p.HasExited -and ((Get-Date) - $t0).TotalSeconds -lt 120) {
    Start-Sleep -Seconds 1
    foreach ($w in @([LabWin]::List() | Where-Object { $_.Visible -and $_.Cls -eq '#32770' })) { Log ('  dialog "' + $w.Title + '"'); Write-Controls $w.H '    '; Save-Shot ('dialog-' + $script); if ($AllowKill) { [void][LabWin]::PostMessage($w.H, 0x0111, [IntPtr]6, [IntPtr]::Zero); $asked++ } }
  }
  if (-not $p.HasExited) { Log '  did not finish in 120 s'; Save-Shot ('stuck-' + $script); Stop-Process -Id $p.Id -Force -ErrorAction SilentlyContinue } else { Log ('  exit code ' + $p.ExitCode + ' after ' + [int]((Get-Date) - $t0).TotalSeconds + 's, questions answered: ' + $asked) }
  foreach ($f in @($log, ($log + '.err'))) { if (Test-Path -LiteralPath $f) { foreach ($l in @(Get-Content -LiteralPath $f -Encoding UTF8)) { if ($l) { Log ('  | ' + $l) } } } }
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
  $dll = @(Get-ChildItem -LiteralPath $dir -Recurse -Filter 'OfficeToolboxStarter.dll')[0].FullName
  $codeBase = 'file:///' + $dll.Replace('\', '/')
  $inproc = 'HKCU:\Software\Classes\CLSID\' + $starterClsid + '\InprocServer32'
  foreach ($k in @($inproc, ($inproc + '\1.0.0.0'))) { Set-ItemProperty -Path $k -Name 'CodeBase' -Value $codeBase }
}
# The browser part of the side pane listens on this port, so that the lab can press the buttons in it.
$env:WEBVIEW2_ADDITIONAL_BROWSER_ARGUMENTS = '--remote-debugging-port=9222'
[LabDog]::Start($logPath, $OutDir, $officeNames, 90, [bool]$AllowKill); $script:dog = $true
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
      elseif ($step -match '^([wxp])-fn(-.*)?$') { Run-Fn $step (@{ w = 'word'; x = 'excel'; p = 'powerpoint' }[$Matches[1]]) }
      elseif ($step -match '^([wx])-photo-(zh|ja)$') { Run-Photo (@{ w = 'word'; x = 'excel' }[$Matches[1]]) $Matches[2] }
      elseif ($step -eq 'w-wrap') { Run-Wrap $step }
      elseif ($step -match '^([wxp])-callout$') { Run-Callout $step (@{ w = 'word'; x = 'excel'; p = 'powerpoint' }[$Matches[1]]) }
      elseif ($step -match '^([wxp])-all(?::(.+))?$') { Run-Sweep ($Matches[1] + '-all') (@{ w = 'word'; x = 'excel'; p = 'powerpoint' }[$Matches[1]]) ([string]$Matches[2]) }
      elseif ($step -match '^service:(stop|start)$') { Set-Service $Matches[1] }
      elseif ($step -eq 'uninstall') { Run-Package 'Uninstall.ps1' ''; Write-AddinKeys '  still registered: '; Log ('  starter folder still there: ' + (Test-Path -LiteralPath $starterDir)); Write-State $id }
      elseif ($step -eq 'again') {
        # An update on a computer in use: the installer runs while Word (with the starter loaded) is open.
        Start-Process -FilePath (Get-OfficeExe 'Winword.exe') -ArgumentList ('"' + (Join-Path $LabDir 'plain.docx') + '"'); Start-Sleep -Seconds 14; Close-SignIn
        # A new version has different source: the DLL that Word holds open must not get in the way.
        Add-Content -LiteralPath (Join-Path $AppDir 'scripts\package\office-starter\OfficeToolboxStarter.cs') -Value '// newer version' -Encoding UTF8
        Run-Package 'Initialize.ps1' '-Targets office -NoShortcut -NoAutoStart -NoContextMenu -NoLaunch'
        Get-ChildItem -LiteralPath $starterDir -Directory -Filter 'bin-*' | ForEach-Object { Log ('  ' + $_.Name) }
        Stop-Office; Set-Service 'start'; Test-StarterCom
      }
      elseif ($step -match '^([wxp])-(quit|auto|show)(-.*)?$') {
        $appKey = @{ w = 'word'; x = 'excel'; p = 'powerpoint' }[$Matches[1]]
        if ($Matches[2] -eq 'quit') { Run-Quit $step $appKey } elseif ($Matches[2] -eq 'auto') { Run-Auto $step $appKey } else { Run-Show $step }
      }
      elseif ($step -eq 'path:alt') {
        # The same starter, run from a folder whose name has Chinese characters and a space (as real install folders do).
        $cn = [string][char]0x5DE5 + [string][char]0x7A0B
        $alt = Join-Path (Split-Path -Parent $OutDir) ($cn + ' test\office-starter')
        New-Item -ItemType Directory -Force -Path $alt | Out-Null
        Copy-Item -Path (Join-Path $starterDir '*') -Destination $alt -Recurse -Force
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
