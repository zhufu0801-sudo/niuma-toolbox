param([ValidateSet('Install','Uninstall','Startup')][string]$Action='Install', [string]$AppDirectory, [switch]$NoAutoStart, [switch]$NoContextMenu, [switch]$NoShortcut)
$ErrorActionPreference='Stop'
$AppDirectory=[IO.Path]::GetFullPath($AppDirectory)
$powershell=Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe'
$runKey='HKCU:\Software\Microsoft\Windows\CurrentVersion\Run'
$launch='"'+$powershell+'" -NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File "'+(Join-Path $AppDirectory 'Launch.ps1')+'" -NoOpen'
# 读注册表里的一个值，没有就返回空。不用 Get-ItemPropertyValue：值不存在时它在 Windows 自带的 PowerShell 里会直接报错中断（卸载、关掉开机启动都会走到这里）。
function Get-ValueOrNull($key,$name) { $item=Get-ItemProperty -LiteralPath $key -ErrorAction SilentlyContinue; if ($item -and ($item.PSObject.Properties.Name -contains $name)) { return $item.$name }; return $null }
function Remove-OwnedValue($key,$name) {
  $value=Get-ValueOrNull $key $name
  if ($value -and ([string]$value).Contains($AppDirectory)) { Remove-ItemProperty -LiteralPath $key -Name $name }
}
if ($Action -eq 'Uninstall' -or $NoAutoStart) { Remove-OwnedValue $runKey 'OfficeToolbox' }
else {
  # 这个键里是用户所有开机启动项。New-Item -Force 遇到已有的键会先整个删掉再新建，所以只在它不存在时才建。
  if (-not (Test-Path -LiteralPath $runKey)) { New-Item -Path $runKey -Force | Out-Null }
  Set-ItemProperty -LiteralPath $runKey -Name 'OfficeToolbox' -Value $launch
}
if ($Action -eq 'Startup') { return }
# 安装、右键菜单和快捷方式用哪种语言：设置里选过的界面语言 > 日文版安装包 > Windows 的区域语言（和 Launch.ps1 的顺序一样）。
function Test-JapaneseUi([string]$app) {
  try {
    $saved = (Get-Content -LiteralPath (Join-Path $app 'generated\settings.json') -Raw -Encoding UTF8 -ErrorAction Stop | ConvertFrom-Json).settings.ui.language
    if ($saved -eq 'ja' -or $saved -eq 'zh') { return ($saved -eq 'ja') }
  } catch {}
  try { if ((Get-Content -LiteralPath (Join-Path $app 'lib\settings.mjs') -Raw -Encoding UTF8 -ErrorAction Stop) -match "language:'ja'") { return $true } } catch {}
  return ((Get-Culture).Name -like 'ja*')
}
$ja=Test-JapaneseUi $AppDirectory
$entries=@(
 @('.pdf','OfficeToolbox.Open','用 PDF 工具打开','PDF ツールで開く','merge'),
 @('.pdf','OfficeToolbox.Merge','合并这些 PDF','選択した PDF を結合','merge'),
 @('.pdf','OfficeToolbox.Pages','加页码 / 盖章 / 压缩…','ページ番号 / 押印 / 圧縮…','pageNumbers'),
 @('.jpg','OfficeToolbox.Pdf','转成 PDF','PDF に変換','images-to-pdf'),
 @('.jpeg','OfficeToolbox.Pdf','转成 PDF','PDF に変換','images-to-pdf'),
 @('.png','OfficeToolbox.Pdf','转成 PDF','PDF に変換','images-to-pdf'))
foreach ($entry in $entries) {
 $key='HKCU:\Software\Classes\SystemFileAssociations\'+$entry[0]+'\shell\'+$entry[1]
 if ($Action -eq 'Uninstall' -or $NoContextMenu) {
   $cmd=Get-ValueOrNull ($key+'\command') '(default)'
   if ($cmd -and ([string]$cmd).Contains($AppDirectory)) { Remove-Item -LiteralPath $key -Recurse }
 } else {
   New-Item -Path ($key+'\command') -Force | Out-Null
   Set-Item -LiteralPath $key -Value $(if($ja){$entry[3]}else{$entry[2]})
   Set-ItemProperty -LiteralPath $key -Name MultiSelectModel -Value Player
   Set-ItemProperty -LiteralPath $key -Name Icon -Value (Join-Path $AppDirectory 'public\pdf-tools.ico')
   $cmd='"'+$powershell+'" -NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File "'+(Join-Path $AppDirectory 'PdfLaunch.ps1')+'" -Action '+$entry[4]+' -InputPath "%1"'
   Set-Item -LiteralPath ($key+'\command') -Value $cmd
 }
}
$shell=New-Object -ComObject WScript.Shell
# 判断快捷方式是不是本目录建的：复制成英文名再读，原因同下。
function Test-OwnedShortcut($file) {
  $copy=Join-Path $env:TEMP ('OfficeToolbox-'+[Guid]::NewGuid().ToString('N')+'.lnk')
  try { Copy-Item -LiteralPath $file -Destination $copy; $link=$shell.CreateShortcut($copy); return (($link.Arguments+' '+$link.WorkingDirectory).Contains($AppDirectory)) }
  catch { return $false } finally { Remove-Item -LiteralPath $copy -ErrorAction SilentlyContinue }
}
foreach($folder in @([Environment]::GetFolderPath('Desktop'),[Environment]::GetFolderPath('Programs'))) {
 foreach($name in @('PDF 工具.lnk','PDF ツール.lnk')) {
   $file=Join-Path $folder $name
   if ($Action -eq 'Uninstall') { if((Test-Path -LiteralPath $file) -and (Test-OwnedShortcut $file)){Remove-Item -LiteralPath $file} }
   elseif (-not $NoShortcut -and $name -eq $(if($ja){'PDF ツール.lnk'}else{'PDF 工具.lnk'})) {
     # WScript.Shell 存不了系统代码页里没有的文件名（英文 Windows 上的“工具”“ツール”会变成 ?），先用英文名存，再改名。
     $temporary=Join-Path $folder ('OfficeToolbox-'+[Guid]::NewGuid().ToString('N')+'.lnk')
     $link=$shell.CreateShortcut($temporary);$link.TargetPath=$powershell;$link.Arguments='-NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File "'+(Join-Path $AppDirectory 'Launch.ps1')+'" -Page pdf';$link.WorkingDirectory=$AppDirectory;$link.IconLocation=Join-Path $AppDirectory 'public\pdf-tools.ico';$link.Save()
     Move-Item -LiteralPath $temporary -Destination $file -Force
   }
 }
}
