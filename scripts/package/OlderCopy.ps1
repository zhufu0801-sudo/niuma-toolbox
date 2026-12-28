# 新版装到另一个文件夹时，接手以前那一份：停掉它的后台服务，把设置、卡片、流程、脱敏记录搬过来，取消它在 Office 里的登记。
# 两份共用同一个端口（39127），不停掉旧的，新装的那份就不会真的用上。旧文件夹里的设置、卡片等文件都不改、不删。
# 由 Initialize.ps1 调用；返回找到的旧文件夹和有没有搬数据，由它去显示。
param([Parameter(Mandatory = $true)][string]$AppDirectory)
$ErrorActionPreference = 'Stop'
$AppDirectory = [IO.Path]::GetFullPath($AppDirectory).TrimEnd('\')
$generated = Join-Path $AppDirectory 'generated'

# 是不是办公工具箱的程序文件夹（看 package.json 里的名字）；是就返回完整路径。
function Get-ToolboxFolder([string]$folder) {
  if (-not $folder) { return $null }
  try {
    $full = [IO.Path]::GetFullPath($folder).TrimEnd('\')
    if ($full -eq $AppDirectory) { return $null }
    if (-not (Test-Path -LiteralPath (Join-Path $full 'server.mjs'))) { return $null }
    $name = (Get-Content -LiteralPath (Join-Path $full 'package.json') -Raw -Encoding UTF8 -ErrorAction Stop | ConvertFrom-Json).name
    if ($name -eq 'wps-ai-coach') { return $full }
  } catch {}
  return $null
}
$nodes = @(Get-CimInstance Win32_Process -Filter "Name='node.exe'" -ErrorAction SilentlyContinue | Where-Object { $_.ExecutablePath -and $_.CommandLine -and $_.CommandLine.Contains('server.mjs') })
$candidates = @()
foreach ($p in $nodes) { $candidates += (Split-Path -Parent (Split-Path -Parent $p.ExecutablePath)) }
$run = Get-ItemProperty -LiteralPath 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Run' -ErrorAction SilentlyContinue
if ($run -and ($run.PSObject.Properties.Name -contains 'OfficeToolbox') -and ([string]$run.OfficeToolbox) -match '-File "([^"]+)"') { $candidates += (Split-Path -Parent $Matches[1]) }
$link = Join-Path ([Environment]::GetFolderPath('Desktop')) 'Office Toolbox.lnk'
if (Test-Path -LiteralPath $link) { try { $candidates += (New-Object -ComObject WScript.Shell).CreateShortcut($link).WorkingDirectory } catch {} }
$older = @()
foreach ($c in $candidates) { $folder = Get-ToolboxFolder $c; if ($folder -and ($older -notcontains $folder)) { $older += $folder } }

$moved = $false
foreach ($old in $older) {
  $oldNode = Join-Path $old 'runtime\node.exe'; $oldServer = Join-Path $old 'server.mjs'; $oldData = Join-Path $old 'generated'
  $nodes | Where-Object { $_.ExecutablePath -eq $oldNode -and $_.CommandLine.Contains($oldServer) } | ForEach-Object { Stop-Process -Id $_.ProcessId -ErrorAction SilentlyContinue }
  # 只在新的这份还没有自己的设置时搬一次；重装、来回切换时不覆盖现在的数据。
  if (-not $moved -and -not (Test-Path -LiteralPath (Join-Path $generated 'settings.json')) -and (Test-Path -LiteralPath $oldData)) {
    New-Item -ItemType Directory -Force -Path $generated | Out-Null
    # 证书和加载项编号也沿用：Windows 不用再问一次，Office 里也不会出现两个同名的加载项。清单、日志、启动助手由新版自己生成。
    foreach ($item in @(Get-ChildItem -LiteralPath $oldData -Force | Where-Object { $_.Name -notin @('office-manifest.xml', 'office-starter', 'targets.json', 'pdf-queue') -and $_.Name -notmatch '\.(log|tmp|reg)$' })) {
      if (-not (Test-Path -LiteralPath (Join-Path $generated $item.Name))) { Copy-Item -LiteralPath $item.FullName -Destination $generated -Recurse -Force }
    }
    $oldPlugins = Join-Path $old 'plugins'; $plugins = Join-Path $AppDirectory 'plugins'
    if (Test-Path -LiteralPath $oldPlugins) { foreach ($f in @(Get-ChildItem -LiteralPath $oldPlugins -Filter '*.mjs' -File)) { if (-not (Test-Path -LiteralPath (Join-Path $plugins $f.Name))) { New-Item -ItemType Directory -Force -Path $plugins | Out-Null; Copy-Item -LiteralPath $f.FullName -Destination $plugins } } }
    $moved = $true
  }
  # 旧的那份在 Office 里的登记：指向旧文件夹的才取消。
  $oldStarter = Join-Path $old 'scripts\package\OfficeStarter.ps1'
  if (Test-Path -LiteralPath $oldStarter) { try { & $oldStarter -AppDirectory $old -Uninstall } catch {} }
  $developer = Get-ItemProperty -LiteralPath 'HKCU:\Software\Microsoft\Office\16.0\WEF\Developer' -ErrorAction SilentlyContinue
  if ($developer) { foreach ($v in @($developer.PSObject.Properties | Where-Object { $_.Name -notlike 'PS*' -and ([string]$_.Value).StartsWith($oldData + '\', [StringComparison]::OrdinalIgnoreCase) })) { Remove-ItemProperty -LiteralPath 'HKCU:\Software\Microsoft\Office\16.0\WEF\Developer' -Name $v.Name -ErrorAction SilentlyContinue } }
}
[pscustomobject]@{ Folders = $older; Moved = $moved }
