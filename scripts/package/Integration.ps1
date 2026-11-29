param([ValidateSet('Install','Uninstall','Startup')][string]$Action='Install', [string]$AppDirectory, [switch]$NoAutoStart, [switch]$NoContextMenu, [switch]$NoShortcut)
$ErrorActionPreference='Stop'
$AppDirectory=[IO.Path]::GetFullPath($AppDirectory)
$powershell=Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe'
$runKey='HKCU:\Software\Microsoft\Windows\CurrentVersion\Run'
$launch='"'+$powershell+'" -NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File "'+(Join-Path $AppDirectory 'Launch.ps1')+'" -NoOpen'
function Remove-OwnedValue($key,$name) {
  $value=Get-ItemPropertyValue -LiteralPath $key -Name $name -ErrorAction SilentlyContinue
  if ($value -and $value.Contains($AppDirectory)) { Remove-ItemProperty -LiteralPath $key -Name $name }
}
if ($Action -eq 'Uninstall' -or $NoAutoStart) { Remove-OwnedValue $runKey 'OfficeToolbox' }
else { New-Item -Path $runKey -Force | Out-Null; Set-ItemProperty -LiteralPath $runKey -Name 'OfficeToolbox' -Value $launch }
if ($Action -eq 'Startup') { return }
$ja=(Get-Culture).Name -like 'ja*'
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
   $cmd=Get-ItemPropertyValue -LiteralPath ($key+'\command') -Name '(default)' -ErrorAction SilentlyContinue
   if ($cmd -and $cmd.Contains($AppDirectory)) { Remove-Item -LiteralPath $key -Recurse }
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
foreach($folder in @([Environment]::GetFolderPath('Desktop'),[Environment]::GetFolderPath('Programs'))) {
 foreach($name in @('PDF 工具.lnk','PDF ツール.lnk')) {
   $file=Join-Path $folder $name
   if ($Action -eq 'Uninstall') { if(Test-Path -LiteralPath $file){$link=$shell.CreateShortcut($file);if($link.Arguments.Contains($AppDirectory)){Remove-Item -LiteralPath $file}} }
   elseif (-not $NoShortcut -and $name -eq $(if($ja){'PDF ツール.lnk'}else{'PDF 工具.lnk'})) {
     $link=$shell.CreateShortcut($file);$link.TargetPath=$powershell;$link.Arguments='-NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File "'+(Join-Path $AppDirectory 'Launch.ps1')+'" -Page pdf';$link.WorkingDirectory=$AppDirectory;$link.IconLocation=Join-Path $AppDirectory 'public\pdf-tools.ico';$link.Save()
   }
 }
}
