# 办公工具箱 · Office 启动助手的安装 / 卸载（只写当前用户，不需要管理员）。
# 没有上架的网页加载项，Office 每次启动都不会自己显示。启动助手在 Word / Excel / PowerPoint 启动时替用户载入一次，“办公工具箱”标签就自己出现。
# 安装：把三份带侧栏引用的空白文件填好加载项 ID，用 Windows 自带的编译器把 office-starter\OfficeToolboxStarter.cs 编译成 DLL，登记为三个程序的 COM 加载项。
# 卸载：删除登记和生成的文件。Office 开着时 DLL 删不掉，留下的文件不会再被载入。
# 不想要自动显示：把 app\generated\office-starter\starter.cfg 里的 enabled 改成 0，或者安装时加 -NoOfficeStarter。
param([string]$AppDirectory = (Join-Path $PSScriptRoot '..\..'), [switch]$Uninstall, [switch]$NoRegister)
$ErrorActionPreference = 'Stop'
$appDirectory = (Resolve-Path -LiteralPath $AppDirectory).Path
$generated = Join-Path $appDirectory 'generated'
$source = Join-Path $appDirectory 'scripts\package\office-starter'
$target = Join-Path $generated 'office-starter'
$clsid = '{3C0E6B5E-6C1B-4B1E-9C55-0FF1CE7001B1}'
$progId = 'OfficeToolbox.Starter'
$classes = 'HKCU:\Software\Classes'
# 64 位 Office 读 Classes\CLSID，32 位 Office 读 Classes\Wow6432Node\CLSID：两处都登记，装的是哪一种都能用。
$clsidKeys = @((Join-Path $classes ('CLSID\' + $clsid)), (Join-Path $classes ('Wow6432Node\CLSID\' + $clsid)))
$hosts = @('Word', 'Excel', 'PowerPoint')
# 下面删除的都是启动助手自己的键（名字里带 OfficeToolbox.Starter 或它的 CLSID），不动别的程序的。
# 新建一律走 New-KeyIfMissing：New-Item -Force 遇到已有的键会先整个删掉再建，共用的键被它碰到，别的程序的内容就没了。
function New-KeyIfMissing([string]$path) { if (-not (Test-Path -LiteralPath $path)) { New-Item -Path $path -Force | Out-Null } }
function Remove-Registration {
  foreach ($h in $hosts) {
    Remove-Item -Path ('HKCU:\Software\Microsoft\Office\' + $h + '\Addins\' + $progId) -Recurse -Force -ErrorAction SilentlyContinue
    Remove-ItemProperty -Path ('HKCU:\Software\Microsoft\Office\16.0\' + $h + '\Resiliency\DoNotDisableAddinList') -Name $progId -ErrorAction SilentlyContinue
  }
  Remove-Item -Path (Join-Path $classes $progId) -Recurse -Force -ErrorAction SilentlyContinue
  foreach ($k in $clsidKeys) { Remove-Item -Path $k -Recurse -Force -ErrorAction SilentlyContinue }
}
if ($Uninstall) {
  # 换过安装文件夹的话，登记可能已经指向新的那一份：卸载旧文件夹时不动它。
  $now = Get-ItemProperty -LiteralPath ($clsidKeys[0] + '\InprocServer32') -ErrorAction SilentlyContinue
  $mine = 'file:///' + $target.Replace('\', '/') + '/'
  if (-not $now -or -not $now.CodeBase -or ([string]$now.CodeBase).StartsWith($mine, [StringComparison]::OrdinalIgnoreCase)) { Remove-Registration }
  if (Test-Path -LiteralPath $target) { Remove-Item -LiteralPath $target -Recurse -Force -ErrorAction SilentlyContinue }
  return
}
$id = (Get-Content -LiteralPath (Join-Path $generated 'office-id.txt') -Raw).Trim()
$version = (Get-Content -LiteralPath (Join-Path $appDirectory 'package.json') -Raw -Encoding UTF8 | ConvertFrom-Json).version + '.0'
New-Item -ItemType Directory -Force -Path $target | Out-Null
Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem
$utf8 = New-Object System.Text.UTF8Encoding($false)
foreach ($name in @('start.docx', 'start.xlsx', 'start.pptx')) {
  $final = Join-Path $target $name; $dst = $final + '.new'
  Copy-Item -LiteralPath (Join-Path $source $name) -Destination $dst -Force
  $zip = [System.IO.Compression.ZipFile]::Open($dst, [System.IO.Compression.ZipArchiveMode]::Update)
  try {
    $entry = $zip.Entries | Where-Object { $_.FullName -like '*/webextensions/webextension1.xml' } | Select-Object -First 1
    $reader = New-Object System.IO.StreamReader($entry.Open(), $utf8); $text = $reader.ReadToEnd(); $reader.Dispose()
    $full = $entry.FullName; $entry.Delete()
    $writer = New-Object System.IO.StreamWriter($zip.CreateEntry($full).Open(), $utf8)
    $writer.Write($text.Replace('{{ID}}', $id).Replace('{{VERSION}}', $version)); $writer.Dispose()
  } finally { $zip.Dispose() }
  # 从网上下载的压缩包解压出来的文件带“来自互联网”的记号，Office 会用“受保护的视图”打开，加载项就不会载入：去掉记号。
  Unblock-File -LiteralPath $dst -ErrorAction SilentlyContinue
  # 重装时 Office 可能正开着旧的那份：换不掉就继续用旧的（内容只差版本号）。
  try { Move-Item -LiteralPath $dst -Destination $final -Force } catch { Remove-Item -LiteralPath $dst -Force -ErrorAction SilentlyContinue; if (-not (Test-Path -LiteralPath $final)) { throw } }
}
# DLL 的文件夹名带源码的校验码：Office 开着时旧 DLL 被占用，新版编译到新的文件夹，Office 重开后就用新的。源码没变时不重复编译。
$code = Join-Path $source 'OfficeToolboxStarter.cs'
$bin = Join-Path $target ('bin-' + (Get-FileHash -LiteralPath $code -Algorithm SHA256).Hash.Substring(0, 8).ToLower())
$dll = Join-Path $bin 'OfficeToolboxStarter.dll'
if (-not (Test-Path -LiteralPath $dll)) {
  New-Item -ItemType Directory -Force -Path $bin | Out-Null
  $csc = Join-Path $env:SystemRoot 'Microsoft.NET\Framework64\v4.0.30319\csc.exe'
  if (-not (Test-Path -LiteralPath $csc)) { $csc = Join-Path $env:SystemRoot 'Microsoft.NET\Framework\v4.0.30319\csc.exe' }
  if (-not (Test-Path -LiteralPath $csc)) { throw 'csc.exe not found (.NET Framework 4).' }
  # 界面自动化的几个库在 WPF 子文件夹里，csc 不会自己去找。
  $wpf = Join-Path (Split-Path -Parent $csc) 'WPF'; $refs = @('UIAutomationClient.dll', 'UIAutomationTypes.dll', 'WindowsBase.dll') | ForEach-Object { '/r:' + (Join-Path $wpf $_) }
  & $csc /nologo /codepage:65001 /target:library /platform:anycpu /optimize+ ('/out:' + $dll) /r:System.dll /r:System.Core.dll /r:System.Windows.Forms.dll /r:Microsoft.CSharp.dll $refs $code
  if ($LASTEXITCODE -ne 0 -or -not (Test-Path -LiteralPath $dll)) { throw 'OfficeToolboxStarter.dll build failed.' }
}
foreach ($old in @(Get-ChildItem -LiteralPath $target -Directory -Filter 'bin-*' | Where-Object { $_.FullName -ne $bin })) { Remove-Item -LiteralPath $old.FullName -Recurse -Force -ErrorAction SilentlyContinue }
$cfg = Join-Path $target 'starter.cfg'
# 设置文件只在第一次安装时写；以后重装不覆盖用户改过的。没写的项用启动助手自己的默认值。
if (-not (Test-Path -LiteralPath $cfg)) { [IO.File]::WriteAllText($cfg, "# Office Toolbox starter. enabled=0 turns it off (Word / Excel / PowerPoint must be restarted).`r`nenabled=1`r`n", $utf8) }
if ($NoRegister) { return }
Remove-Registration
$assembly = 'OfficeToolboxStarter, Version=1.0.0.0, Culture=neutral, PublicKeyToken=null'
$codeBase = 'file:///' + $dll.Replace('\', '/')
New-KeyIfMissing (Join-Path $classes ($progId + '\CLSID'))
Set-Item -Path (Join-Path $classes $progId) -Value $progId
Set-Item -Path (Join-Path $classes ($progId + '\CLSID')) -Value $clsid
foreach ($clsidKey in $clsidKeys) {
  $inproc = $clsidKey + '\InprocServer32'
  foreach ($k in @($inproc, ($inproc + '\1.0.0.0'))) {
    New-KeyIfMissing $k
    Set-ItemProperty -Path $k -Name 'Class' -Value 'OfficeToolbox.Starter'
    Set-ItemProperty -Path $k -Name 'Assembly' -Value $assembly
    Set-ItemProperty -Path $k -Name 'RuntimeVersion' -Value 'v4.0.30319'
    Set-ItemProperty -Path $k -Name 'CodeBase' -Value $codeBase
  }
  Set-Item -Path $inproc -Value 'mscoree.dll'
  Set-ItemProperty -Path $inproc -Name 'ThreadingModel' -Value 'Both'
  Set-Item -Path $clsidKey -Value $progId
  New-KeyIfMissing ($clsidKey + '\ProgId')
  Set-Item -Path ($clsidKey + '\ProgId') -Value $progId
}
foreach ($h in $hosts) {
  $k = 'HKCU:\Software\Microsoft\Office\' + $h + '\Addins\' + $progId
  New-KeyIfMissing $k
  Set-ItemProperty -Path $k -Name 'FriendlyName' -Value 'Office Toolbox Starter'
  Set-ItemProperty -Path $k -Name 'Description' -Value 'Shows the Office Toolbox tab when Office starts.'
  Set-ItemProperty -Path $k -Name 'LoadBehavior' -Value 3 -Type DWord
  # 和在 Office 里点“始终启用此加载项”一样：某次启动慢了，Office 也不会自己把启动助手停用。
  $keep = 'HKCU:\Software\Microsoft\Office\16.0\' + $h + '\Resiliency\DoNotDisableAddinList'
  try { New-KeyIfMissing $keep } catch { }
  Set-ItemProperty -Path $keep -Name $progId -Value 1 -Type DWord -ErrorAction SilentlyContinue
}
