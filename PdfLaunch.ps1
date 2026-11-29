param([ValidateSet('merge','pageNumbers','images-to-pdf')][string]$Action='merge',[string]$InputPath='')
$ErrorActionPreference='Stop'
$appDirectory=$PSScriptRoot
& (Join-Path $appDirectory 'runtime\node.exe') (Join-Path $appDirectory 'lib\pdf-launch.mjs') --root $appDirectory --action $Action --file $InputPath
if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }
