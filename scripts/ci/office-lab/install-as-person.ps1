# Test machines only. Installs (or removes) the toolbox the way a person does after downloading the zip with a browser:
# the zip carries the "came from the internet" mark, it is unpacked with Explorer's own zip support, and Start.cmd is
# double-clicked. Every window that shows up is written down and photographed; warnings are answered the way the
# instructions tell a person to answer them. Windows PowerShell 5.1.
param(
  [Parameter(Mandatory = $true)][string]$OutDir,
  [string]$Zip = '',
  [Parameter(Mandatory = $true)][string]$Folder,
  [ValidateSet('install', 'uninstall')][string]$Mode = 'install'
)
$ErrorActionPreference = 'Continue'
New-Item -ItemType Directory -Force -Path $OutDir | Out-Null
$logPath = Join-Path $OutDir ('person-' + $Mode + '-log.txt')
$utf8 = New-Object System.Text.UTF8Encoding($false)
function Log([string]$text) { [IO.File]::AppendAllText($logPath, (Get-Date).ToString('HH:mm:ss') + ' ' + $text + "`r`n", $utf8) }
Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
Add-Type -AssemblyName UIAutomationClient
Add-Type -AssemblyName UIAutomationTypes
Add-Type -TypeDefinition @'
using System; using System.Text; using System.Collections.Generic; using System.Runtime.InteropServices;
public static class PWin {
  public delegate bool EnumProc(IntPtr h, IntPtr l);
  [DllImport("user32.dll")] static extern bool EnumWindows(EnumProc cb, IntPtr l);
  [DllImport("user32.dll")] static extern uint GetWindowThreadProcessId(IntPtr h, out uint pid);
  [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern int GetClassName(IntPtr h, StringBuilder sb, int n);
  [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern int GetWindowText(IntPtr h, StringBuilder sb, int n);
  [DllImport("user32.dll")] static extern bool IsWindowVisible(IntPtr h);
  [DllImport("user32.dll")] static extern bool GetWindowRect(IntPtr h, out RECT r);
  [DllImport("user32.dll")] public static extern bool PostMessage(IntPtr h, uint msg, IntPtr w, IntPtr l);
  [DllImport("user32.dll")] public static extern bool SetForegroundWindow(IntPtr h);
  [DllImport("user32.dll")] static extern bool SetCursorPos(int x, int y);
  [DllImport("user32.dll")] static extern void mouse_event(uint f, uint x, uint y, uint d, IntPtr e);
  public static void Click(int x, int y) { SetCursorPos(x, y); System.Threading.Thread.Sleep(150); mouse_event(2, 0, 0, 0, IntPtr.Zero); System.Threading.Thread.Sleep(60); mouse_event(4, 0, 0, 0, IntPtr.Zero); }
  [StructLayout(LayoutKind.Sequential)] public struct RECT { public int L, T, R, B; }
  public class Win { public IntPtr H; public uint Pid; public string Cls; public string Title; public int X, Y, W, Ht; }
  [DllImport("user32.dll")] static extern bool EnumChildWindows(IntPtr p, EnumProc cb, IntPtr l);
  public static List<Win> Kids(IntPtr p) {
    var list = new List<Win>();
    EnumChildWindows(p, delegate(IntPtr h, IntPtr l) {
      if (!IsWindowVisible(h)) return true;
      var c = new StringBuilder(256); GetClassName(h, c, 256);
      var t = new StringBuilder(1024); GetWindowText(h, t, 1024);
      RECT r; GetWindowRect(h, out r);
      if (t.Length > 0) list.Add(new Win { H = h, Pid = 0, Cls = c.ToString(), Title = t.ToString(), X = r.L, Y = r.T, W = r.R - r.L, Ht = r.B - r.T });
      return true;
    }, IntPtr.Zero);
    return list;
  }
  public static List<Win> List() {
    var list = new List<Win>();
    EnumWindows(delegate(IntPtr h, IntPtr l) {
      if (!IsWindowVisible(h)) return true;
      uint pid; GetWindowThreadProcessId(h, out pid);
      var c = new StringBuilder(256); GetClassName(h, c, 256);
      var t = new StringBuilder(512); GetWindowText(h, t, 512);
      RECT r; GetWindowRect(h, out r);
      list.Add(new Win { H = h, Pid = pid, Cls = c.ToString(), Title = t.ToString(), X = r.L, Y = r.T, W = r.R - r.L, Ht = r.B - r.T });
      return true;
    }, IntPtr.Zero);
    return list;
  }
}
'@
$script:shot = 1
function Shot([string]$name) {
  try {
    $vs = [System.Windows.Forms.SystemInformation]::VirtualScreen
    $bmp = New-Object System.Drawing.Bitmap($vs.Width, $vs.Height)
    $g = [System.Drawing.Graphics]::FromImage($bmp); $g.CopyFromScreen($vs.Left, $vs.Top, 0, 0, $bmp.Size); $g.Dispose()
    $codec = [System.Drawing.Imaging.ImageCodecInfo]::GetImageEncoders() | Where-Object { $_.MimeType -eq 'image/jpeg' }
    $ep = New-Object System.Drawing.Imaging.EncoderParameters(1)
    $ep.Param[0] = New-Object System.Drawing.Imaging.EncoderParameter([System.Drawing.Imaging.Encoder]::Quality, [long]72)
    $file = 'person-' + $Mode + '-' + $script:shot.ToString('00') + '-' + $name + '.jpg'; $script:shot++
    $bmp.Save((Join-Path $OutDir $file), $codec, $ep); $bmp.Dispose(); Log ('SHOT ' + $file)
  } catch { Log ('SHOT-FAILED ' + $name + ' ' + $_.Exception.Message) }
}
function ProcName([uint32]$id) { try { (Get-Process -Id $id -ErrorAction Stop).ProcessName } catch { '?' } }
function Wins { @([PWin]::List() | Where-Object { $_.W -gt 80 -and $_.Ht -gt 50 -and $_.X -gt -20000 }) }
function Element($hwnd) { try { [System.Windows.Automation.AutomationElement]::FromHandle($hwnd) } catch { $null } }
function Item([string]$name, [string]$kind, $x, $y, $w, $h, [string]$state) { New-Object PSObject -Property @{ Name = $name; Kind = $kind; X = [int]$x; Y = [int]$y; W = [int]$w; H = [int]$h; State = $state } }
$script:uiaSaid = $false
function Controls($hwnd, [string]$cls) {
  $list = New-Object System.Collections.ArrayList
  # Dialogs of Windows and of the installer are made of real child windows: read those, they need no accessibility layer.
  if ($cls -eq '#32770' -or $cls -like 'WindowsForms*') {
    foreach ($k in [PWin]::Kids($hwnd)) {
      $kind = 'Text'; if ($k.Cls -match 'button') { $kind = 'Button' }
      [void]$list.Add((Item ($k.Title.Replace('&', '')) $kind $k.X $k.Y $k.W $k.Ht ''))
    }
  }
  if (@('CASCADIA_HOSTING_WINDOW_CLASS', 'ConsoleWindowClass', 'Chrome_WidgetWin_1', 'MozillaWindowClass', 'CabinetWClass') -contains $cls) { return $list.ToArray() }
  # Other windows (the certificate question, the blue SmartScreen page) are read through UI Automation.
  try {
    $el = [System.Windows.Automation.AutomationElement]::FromHandle($hwnd)
    foreach ($e in $el.FindAll([System.Windows.Automation.TreeScope]::Descendants, [System.Windows.Automation.Condition]::TrueCondition)) {
      if ($list.Count -ge 80) { break }
      try {
        $c = $e.Current; $kind = $c.ControlType.ProgrammaticName.Replace('ControlType.', '')
        if (-not $c.Name -or @('Button', 'Hyperlink', 'Text', 'CheckBox') -notcontains $kind -or $c.BoundingRectangle.IsEmpty) { continue }
        $state = ''; if ($kind -eq 'CheckBox') { $tp = $null; if ($e.TryGetCurrentPattern([System.Windows.Automation.TogglePattern]::Pattern, [ref]$tp)) { $state = [string]$tp.Current.ToggleState } }
        $r = $c.BoundingRectangle; [void]$list.Add((Item $c.Name $kind $r.X $r.Y $r.Width $r.Height $state))
      } catch {}
    }
  } catch { if (-not $script:uiaSaid) { $script:uiaSaid = $true; Log ('  UI Automation: ' + $_.Exception.Message) } }
  return $list.ToArray()
}
function Press($e, [string]$what) {
  if ($e.W -lt 2) { Log ('  cannot press ' + $what + ': it has no place on the screen'); return $false }
  $x = $e.X + [int]($e.W / 2); $y = $e.Y + [int]($e.H / 2)
  Log ('  mouse click on "' + $e.Name + '" (' + $what + ') at ' + $x + ',' + $y); [PWin]::Click($x, $y); return $true
}
function Health { try { (Invoke-WebRequest 'http://127.0.0.1:39127/api/health' -UseBasicParsing -TimeoutSec 3).Content } catch { '' } }
function Busy([string]$scriptName) { @(Get-CimInstance Win32_Process -Filter "Name='powershell.exe' OR Name='cmd.exe'" -ErrorAction SilentlyContinue | Where-Object { $_.CommandLine -and $_.CommandLine -like ('*' + $scriptName + '*') -and $_.ProcessId -ne $PID }).Count -gt 0 }

$moreInfo = @('More info', '更多信息', '詳細情報')
$runAnyway = @('Run anyway', '仍要运行', '実行')
$run = @('Run', '运行(R)', '実行(R)')
$yes = @('Yes', '是(Y)', 'はい(Y)')
$install = @('安装', 'インストール', 'Install')
$certWords = @('certificate', '证书', '証明書')

Log ('mode ' + $Mode + ' / folder ' + $Folder + ' / zip ' + $Zip)
$os = Get-CimInstance Win32_OperatingSystem; Log ('Windows: ' + $os.Caption + ' ' + $os.Version + ' / language ' + (Get-UICulture).Name)
$ss = (Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Explorer' -ErrorAction SilentlyContinue).SmartScreenEnabled
$sp = (Get-ItemProperty 'HKLM:\SOFTWARE\Policies\Microsoft\Windows\System' -ErrorAction SilentlyContinue).EnableSmartScreen
Log ('SmartScreen for apps and files: Explorer setting = [' + $ss + '], policy = [' + $sp + '], smartscreen.exe present = ' + (Test-Path (Join-Path $env:SystemRoot 'System32\smartscreen.exe')))

if ($Mode -eq 'install') {
  $mark = ''; try { $mark = (Get-Content -LiteralPath $Zip -Stream Zone.Identifier -ErrorAction Stop) -join ' | ' } catch { $mark = 'none' }
  Log ('mark on the zip: ' + $mark)
  $parent = Split-Path -Parent $Folder
  $t = Get-Date
  $shell = New-Object -ComObject Shell.Application
  # 16 = answer "Yes to all"; the progress window stays, as in "Extract all".
  $shell.NameSpace($parent).CopyHere($shell.NameSpace($Zip).Items(), 16)
  $last = -1; $same = 0; $shotDone = $false
  for ($i = 0; $i -lt 900; $i++) {
    Start-Sleep -Seconds 2
    if (-not $shotDone -and $i -ge 3) { Shot 'unpacking'; $shotDone = $true }
    $n = 0; try { $n = @([IO.Directory]::EnumerateFiles($Folder, '*', 'AllDirectories')).Count } catch {}
    if ($n -gt 0 -and $n -eq $last) { $same++ } else { $same = 0 }
    $last = $n
    if ($same -ge 6 -and (Test-Path -LiteralPath (Join-Path $Folder 'Uninstall.cmd'))) { break }
  }
  Log ('unpacked with Explorer: ' + $last + ' files in ' + [int]((Get-Date) - $t).TotalSeconds + ' s')
  foreach ($f in @('Start.cmd', 'Initialize.ps1', 'app\runtime\node.exe')) {
    $p = Join-Path $Folder $f; $m = 'none'
    try { $m = (Get-Content -LiteralPath $p -Stream Zone.Identifier -ErrorAction Stop) -join ' | ' } catch { if (-not (Test-Path -LiteralPath $p)) { $m = 'file is missing' } }
    Log ('mark on ' + $f + ': ' + $m)
  }
}
$target = Join-Path $Folder $(if ($Mode -eq 'install') { 'Start.cmd' } else { 'Uninstall.cmd' })
$scriptName = $(if ($Mode -eq 'install') { 'Initialize.ps1' } else { 'Uninstall.ps1' })
$base = @{}; foreach ($w in (Wins)) { $base[[string]$w.H] = 1 }
Log ('health before: [' + (Health) + ']')
$exp = New-Object -ComObject Shell.Application
$exp.Open($Folder); Start-Sleep -Seconds 5; Shot 'folder'
foreach ($w in (Wins)) { if (-not $base[[string]$w.H] -and $w.Cls -eq 'CabinetWClass') { $base[[string]$w.H] = 1 } }
Log ('double-click ' + $target)
# The warning of Windows is shown from inside the call that opens the file, and that call does not return until it is
# answered. A second PowerShell makes the call and waits there; this one watches the windows.
$opener = Join-Path $OutDir ('person-' + $Mode + '-open.ps1')
[IO.File]::WriteAllText($opener, "`$s = New-Object -ComObject Shell.Application`r`n`$s.ShellExecute('" + $target.Replace("'", "''") + "', '', '" + $Folder.Replace("'", "''") + "', 'open', 1)`r`nStart-Sleep -Seconds 20`r`n", (New-Object System.Text.UTF8Encoding($true)))
Start-Process -FilePath (Join-Path $PSHOME 'powershell.exe') -ArgumentList ('-NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File "' + $opener + '"') -WindowStyle Hidden
$seen = @{}; $done = @{}; $pressedInstall = $false; $sawBusy = $false; $quiet = 0
$deadline = (Get-Date).AddMinutes(9)
while ((Get-Date) -lt $deadline) {
  Start-Sleep -Milliseconds 800
  foreach ($w in (Wins)) {
    $k = [string]$w.H; if ($base[$k]) { continue }
    $proc = ProcName $w.Pid
    $controls = @(Controls $w.H $w.Cls)
    $names = @($controls | ForEach-Object { $_.Name })
    $sig = $w.Title + '|' + ($names -join '|')
    if ($seen[$k] -ne $sig) {
      $seen[$k] = $sig
      Log ('WINDOW [' + $w.Title + '] class ' + $w.Cls + ' program ' + $proc + ' ' + $w.W + 'x' + $w.Ht)
      foreach ($e in $controls) { Log ('   ' + $e.Kind + ' "' + $e.Name.Replace("`r", ' ').Replace("`n", ' ') + '" ' + $e.State) }
      Shot ('window-' + $proc)
    }
    $byName = @{}; foreach ($e in $controls) { if (-not $byName[$e.Name] -or ($byName[$e.Name].Kind -ne 'Button' -and $e.Kind -eq 'Button')) { $byName[$e.Name] = $e } }
    $text = ($names -join ' ')
    $hit = $null; $what = ''
    foreach ($n in $moreInfo) { if ($byName[$n] -and -not $done[$k + 'more']) { $hit = $byName[$n]; $what = 'more'; break } }
    if (-not $hit) { foreach ($n in $runAnyway) { if ($byName[$n] -and $byName[$n].Kind -eq 'Button' -and $done[$k + 'more'] -and -not $done[$k + 'anyway']) { $hit = $byName[$n]; $what = 'anyway'; break } } }
    if (-not $hit -and $w.Cls -eq '#32770') { foreach ($n in $run) { if ($byName[$n] -and -not $done[$k + 'run']) { $hit = $byName[$n]; $what = 'run'; break } } }
    if (-not $hit) { foreach ($n in $install) { if ($byName[$n] -and $byName[$n].Kind -eq 'Button' -and -not $done[$k + 'install']) { $hit = $byName[$n]; $what = 'install'; break } } }
    if (-not $hit -and $w.Cls -eq '#32770') {
      $aboutCert = $false; foreach ($c in $certWords) { if ($text.ToLower().Contains($c)) { $aboutCert = $true } }
      foreach ($n in $yes) { if ($byName[$n] -and -not $done[$k + 'yes']) { if ($aboutCert) { $hit = $byName[$n]; $what = 'yes' } elseif (-not $done[$k + 'left']) { $done[$k + 'left'] = 1; Log '  a Yes/No question that is not about the certificate: left alone' }; break } }
    }
    if ($hit) {
      [void][PWin]::SetForegroundWindow($w.H); Start-Sleep -Milliseconds 400
      if (Press $hit $what) { $done[$k + $what] = 1; if ($what -eq 'install') { $pressedInstall = $true }; Start-Sleep -Seconds 2; Shot ('after-' + $what) }
    }
  }
  $busy = Busy $scriptName; if ($busy) { $sawBusy = $true }
  if ($sawBusy -and -not $busy) { $quiet++ } else { $quiet = 0 }
  if ($quiet -ge 6) { break }
}
Log ('the script has ended: ' + ($sawBusy -and -not (Busy $scriptName)) + ' / it was seen running: ' + $sawBusy + ' / "install" pressed: ' + $pressedInstall)
Start-Sleep -Seconds 6; Shot 'end'
foreach ($w in (Wins)) { if (-not $base[[string]$w.H]) { Log ('still open: [' + $w.Title + '] class ' + $w.Cls + ' program ' + (ProcName $w.Pid)) } }
Log ('health after: [' + (Health) + ']')
$root = @(Get-ChildItem Cert:\CurrentUser\Root | Where-Object { $_.FriendlyName -like 'OfficeToolbox*' })
Log ('toolbox certificate among this user''s trusted roots: ' + $root.Count)
$desk = [Environment]::GetFolderPath('Desktop'); Log ('desktop: ' + ((Get-ChildItem -LiteralPath $desk -ErrorAction SilentlyContinue | ForEach-Object { $_.Name }) -join ', '))
$runKey = Get-ItemProperty 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Run' -ErrorAction SilentlyContinue
if ($runKey) { Log ('starts at sign-in: ' + (($runKey.PSObject.Properties | Where-Object { $_.Name -notlike 'PS*' } | ForEach-Object { $_.Name }) -join ', ')) }
$dev = Get-ItemProperty 'HKCU:\Software\Microsoft\Office\16.0\WEF\Developer' -ErrorAction SilentlyContinue
if ($dev) { Log ('Office developer add-ins: ' + (($dev.PSObject.Properties | Where-Object { $_.Name -notlike 'PS*' } | ForEach-Object { [string]$_.Value }) -join ', ')) } else { Log 'Office developer add-ins: none' }
# The settings page the installer opened in the browser: close those windows again so that the next steps see a clean screen.
foreach ($w in (Wins)) { if (-not $base[[string]$w.H] -and @('msedge', 'chrome', 'firefox') -contains (ProcName $w.Pid)) { [void][PWin]::PostMessage($w.H, 0x0010, [IntPtr]::Zero, [IntPtr]::Zero); Log ('closed the browser window [' + $w.Title + ']') } }
# Uninstall.cmd ends with "press any key": close the console window this script opened.
if ($Mode -eq 'uninstall') { foreach ($w in (Wins)) { if (-not $base[[string]$w.H] -and @('ConsoleWindowClass', 'CASCADIA_HOSTING_WINDOW_CLASS') -contains $w.Cls) { [void][PWin]::PostMessage($w.H, 0x0010, [IntPtr]::Zero, [IntPtr]::Zero); Log ('closed the console window [' + $w.Title + ']') } } }
[IO.File]::WriteAllText((Join-Path $OutDir ('person-' + $Mode + '-done.txt')), 'done', $utf8)
