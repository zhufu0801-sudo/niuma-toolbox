param([string]$AppDirectory)
$ErrorActionPreference='Stop'
$generated=Join-Path ([IO.Path]::GetFullPath($AppDirectory)) 'generated'
$thumb=(Get-Content -LiteralPath (Join-Path $generated 'office-cert.thumb') -Raw).Trim()
if($thumb -notmatch '^[A-Fa-f0-9]{40}$'){throw 'Invalid certificate identifier'}
$cert=Get-Item -LiteralPath ('Cert:\CurrentUser\My\'+$thumb)
$cer=Join-Path $generated ('office-trust-'+[Guid]::NewGuid().ToString('N')+'.cer')
try { Export-Certificate -Cert $cert -FilePath $cer | Out-Null; Import-Certificate -FilePath $cer -CertStoreLocation 'Cert:\CurrentUser\Root' | Out-Null }
finally { if(Test-Path -LiteralPath $cer){Remove-Item -LiteralPath $cer} }
