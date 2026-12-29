# Test machines only: start a script in the signed-in desktop session and wait for the file it writes when it is done.
function Start-LabTask([string]$name, [string]$scriptText) {
  $ps = Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe'
  $file = 'C:\lab\' + $name + '.ps1'; [IO.File]::WriteAllText($file, $scriptText)
  $action = New-ScheduledTaskAction -Execute $ps -Argument ('-NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File "' + $file + '"')
  $principal = New-ScheduledTaskPrincipal -UserId ($env:USERDOMAIN + '\' + $env:USERNAME) -LogonType Interactive -RunLevel Limited
  $settings = New-ScheduledTaskSettingsSet -ExecutionTimeLimit (New-TimeSpan -Minutes 60) -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries
  Register-ScheduledTask -TaskName $name -Action $action -Principal $principal -Settings $settings -Force | Out-Null
  Start-ScheduledTask -TaskName $name
}
function Wait-LabFile([string]$file, [int]$minutes) {
  $deadline = (Get-Date).AddMinutes($minutes)
  while (-not (Test-Path $file) -and (Get-Date) -lt $deadline) { Start-Sleep -Seconds 10 }
  return (Test-Path $file)
}
