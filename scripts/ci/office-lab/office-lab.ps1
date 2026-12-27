# Office lab: opens Word / Excel / PowerPoint and reports whether the toolbox tab is at the top.
# Windows PowerShell 5.1, ASCII only (labels are read from the manifest at run time).
# It refuses to start a case while Office is already open, and it only closes the Office processes it started.
param(
  [string]$AppDir = '',
  [string]$LabDir = $PSScriptRoot,
  [Parameter(Mandatory = $true)][string]$OutDir,
  [string]$Plan = 'env,w-plain-1,w-start,w-plain-2,state,x-plain-1,x-start,x-plain-2,p-plain-1,p-start,p-plain-2,state,register,w-starter,x-starter,p-starter,state',
  [int]$WaitSec = 45,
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
function Get-Tabs($hwnd) {
  $el = Get-Element $hwnd; if (-not $el) { return @() }
  $names = @(); foreach ($t in (Find-Type $el ([System.Windows.Automation.ControlType]::TabItem))) { try { $names += $t.Current.Name } catch {} }
  return $names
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
        if ($type -ne 'TabItem') { $pane = $true }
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
      foreach ($coll in @('Documents', 'Workbooks', 'Presentations')) { try { $n = $o.$coll.Count; if ($null -ne $n) { $coll + ': ' + $n } } catch {} }
    } catch { 'not reachable: ' + $_.Exception.Message }
  }
  if (Wait-Job $job -Timeout 25) { foreach ($l in @(Receive-Job $job)) { Log ('  com ' + $l) } } else { Log '  com: no answer in 25 s'; Stop-Job $job }
  Remove-Job $job -Force -ErrorAction SilentlyContinue
}
function Run-Case([string]$name, [string]$appKey, [string]$doc, [int]$wait, [string[]]$labels) {
  $a = $apps[$appKey]
  Log ''
  Log ('=== CASE ' + $name + ' (' + $appKey + ', ' + $(if ($doc) { Split-Path -Leaf $doc } else { 'no document' }) + ') ===')
  if ((Get-OfficeProcs).Count) { Log 'SKIPPED: Office is already running. Close it first; this script never closes windows it did not open.'; return }
  $exe = Get-OfficeExe $a.exe; if (-not $exe) { Log ('SKIPPED: ' + $a.exe + ' is not installed.'); return }
  if ($AllowKill) { foreach ($n in @('Word', 'Excel', 'PowerPoint')) { Remove-Item -Path ('HKCU:\Software\Microsoft\Office\16.0\' + $n + '\Resiliency') -Recurse -Force -ErrorAction SilentlyContinue } }
  if ($doc) { Start-Process -FilePath $exe -ArgumentList ('"' + $doc + '"') } else { Start-Process -FilePath $exe }
  $t0 = Get-Date; $seen = @{}; $firstTab = $null; $shots = @(10, 25); $closed = @{}; $main = $null; $tabs = @()
  while ($true) {
    Start-Sleep -Seconds 3
    $elapsed = [int]((Get-Date) - $t0).TotalSeconds
    $procIds = @((Get-OfficeProcs) | ForEach-Object { $_.Id })
    $wins = Get-Wins $procIds
    foreach ($w in $wins) { $k = [string]$w.H; if (-not $seen.ContainsKey($k)) { $seen[$k] = $elapsed; Log ('  +' + $elapsed + 's window class=' + $w.Cls + ' title="' + $w.Title + '" ' + $w.W + 'x' + $w.Ht + ' at ' + $w.X + ',' + $w.Y) } }
    $main = $wins | Where-Object { $_.Cls -eq $a.cls } | Select-Object -First 1
    if ($main -and -not $firstTab) {
      $tabs = Get-Tabs $main.H
      if (@($tabs | Where-Object { $labels -contains $_ }).Count) { $firstTab = $elapsed; Log ('  +' + $elapsed + 's TOOLBOX TAB IS THERE') }
    }
    if ($shots.Count -and $elapsed -ge $shots[0]) {
      Save-Shot ($name + '-' + $shots[0] + 's'); $shots = @($shots | Select-Object -Skip 1)
      # Other windows of Office (sign-in, notices): write down what they offer, then ask them to close.
      foreach ($w in $wins) {
        if ($w.Cls -eq $a.cls -or $closed.ContainsKey([string]$w.H)) { continue }
        Log ('  extra window class=' + $w.Cls + ' title="' + $w.Title + '"'); Write-Controls $w.H '    offers'
        [void][LabWin]::PostMessage($w.H, 0x0010, [IntPtr]::Zero, [IntPtr]::Zero); $closed[[string]$w.H] = 1; Log '    asked it to close'
      }
    }
    if ($elapsed -ge $wait) { break }
  }
  $pane = $false
  if ($main) {
    $tabs = Get-Tabs $main.H
    Log ('  tabs: ' + ($tabs -join ' | '))
    $pane = Write-Named $main.H $labels '  '
    Save-Top $name $main
  } else { Log ('  no main window of class ' + $a.cls) }
  Save-Shot ($name + '-end')
  Write-ComInfo $a.progId
  $hasTab = @($tabs | Where-Object { $labels -contains $_ }).Count -gt 0
  Log ('RESULT ' + $name + ': tab=' + $(if ($hasTab) { 'YES' } else { 'no' }) + ' first_seen=' + $(if ($firstTab) { [string]$firstTab + 's' } else { '-' }) + ' other_element_with_that_name=' + $(if ($pane) { 'YES' } else { 'no' }))
  # Close what this case opened.
  foreach ($p in (Get-OfficeProcs)) { try { [void]$p.CloseMainWindow() } catch {} }
  $deadline = (Get-Date).AddSeconds(12)
  while ((Get-OfficeProcs).Count -and (Get-Date) -lt $deadline) { Start-Sleep -Seconds 1 }
  $left = Get-OfficeProcs
  if ($left.Count) {
    foreach ($w in (Get-Wins @($left | ForEach-Object { $_.Id }))) { Log ('  still open: class=' + $w.Cls + ' title="' + $w.Title + '"'); if ($w.Cls -ne $a.cls) { Write-Controls $w.H '    offers' } }
    Save-Shot ($name + '-not-closed')
    if ($AllowKill) { $left | Stop-Process -Force -ErrorAction SilentlyContinue; Start-Sleep -Seconds 2; Log '  ended the Office processes of this case (test machine only)' }
    else { Log '  Office did not close by itself. Left as it is.' }
  }
}
function Write-State([string]$id) {
  Log ''
  Log '=== STATE ==='
  foreach ($k in @('HKCU\Software\Microsoft\Office\16.0\WEF', 'HKCU\Software\Microsoft\Office\16.0\Common\Licensing')) {
    Log ('reg ' + $k)
    foreach ($l in @(& reg.exe query $k /s 2>$null | Select-Object -First 120)) { if ($l -and $l.Trim()) { Log ('  ' + $l) } }
  }
  Log 'CustomUIValidationCache entries for this add-in:'
  foreach ($l in @(& reg.exe query 'HKCU\Software\Microsoft\Office\16.0\Common\CustomUIValidationCache' 2>$null | Where-Object { $_ -match [regex]::Escape($id) } | Select-Object -First 20)) { Log ('  ' + $l.Trim()) }
  $wef = Join-Path $env:LOCALAPPDATA 'Microsoft\Office\16.0\Wef'
  Log ('files under ' + $wef)
  foreach ($f in @(Get-ChildItem -LiteralPath $wef -Recurse -File -ErrorAction SilentlyContinue | Select-Object -First 80)) { Log ('  ' + $f.FullName.Substring($wef.Length) + ' ' + $f.Length) }
  $rt = Join-Path $OutDir 'office-runtime.log'
  if (Test-Path -LiteralPath $rt) { Log 'Office runtime log (last 60 lines):'; foreach ($l in @(Get-Content -LiteralPath $rt -Tail 60)) { Log ('  ' + $l) } } else { Log 'Office runtime log: not written' }
  $sl = Join-Path $starterDir 'starter.log'
  if (Test-Path -LiteralPath $sl) { Log 'starter.log:'; foreach ($l in @(Get-Content -LiteralPath $sl -Tail 60)) { Log ('  ' + $l) } }
}
try {
  $labels = Get-Labels
  $id = ''; try { $id = (Get-Content -LiteralPath (Join-Path $generated 'office-id.txt') -Raw).Trim() } catch {}
  Log ('labels to look for: ' + ($labels -join ' | ') + '   add-in id: ' + $id)
  foreach ($step in @($Plan.Split(',') | ForEach-Object { $_.Trim() } | Where-Object { $_ })) {
    try {
      if ($step -eq 'env') {
        Log '=== ENV ==='
        foreach ($l in @(& whoami.exe /groups | Where-Object { $_ -match 'Mandatory' })) { Log ('  integrity: ' + $l.Trim()) }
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
        try { $o = New-Object -ComObject OfficeToolbox.Starter; Log ('  COM object created: ' + $o.GetType().FullName) } catch { Log ('  COM object NOT created: ' + $_.Exception.Message) }
      }
      elseif ($step -eq 'unregister') {
        & powershell.exe -NoProfile -ExecutionPolicy Bypass -File (Join-Path $AppDir 'scripts\package\OfficeStarter.ps1') -AppDirectory $AppDir -Uninstall 2>&1 | ForEach-Object { Log ('  ' + $_) }
        Log 'starter unregistered'
      }
      elseif ($step -match '^cfg:([A-Za-z]+)=(.+)$') {
        $cfgPath = Join-Path $starterDir 'starter.cfg'; $key = $Matches[1]; $value = $Matches[2]
        $lines = @(Get-Content -LiteralPath $cfgPath | Where-Object { $_ -notmatch ('^' + $key + '=') }) + ($key + '=' + $value)
        [IO.File]::WriteAllText($cfgPath, ($lines -join "`r`n") + "`r`n", $utf8); Log ('starter.cfg: ' + ($lines -join ' '))
      }
      elseif ($step -match '^viewer:([01])$') {
        $k = 'HKCU:\Software\Policies\Microsoft\Office\16.0\Common\Licensing'
        if ($Matches[1] -eq '1') { New-Item -Path $k -Force | Out-Null; Set-ItemProperty -Path $k -Name 'ViewerMode' -Value 1 -Type DWord; Log 'viewer mode policy: on' }
        else { Remove-ItemProperty -Path $k -Name 'ViewerMode' -ErrorAction SilentlyContinue; Log 'viewer mode policy: off' }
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
