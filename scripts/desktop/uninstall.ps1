<#
  Removes DATUM Desktop for this Windows user: stops it, removes the add-in
  from PowerPoint and Excel, the certificate and the sign-in entry, then
  deletes %LOCALAPPDATA%\DATUM.
#>
$ErrorActionPreference = 'Continue'
$Dir = Join-Path $env:LOCALAPPDATA 'DATUM'
$Node = Join-Path $Dir 'node\node.exe'
if (Test-Path $Node) { & $Node (Join-Path $Dir 'datum.mjs') uninstall | Out-Null }
Start-Sleep -Seconds 1
Set-Location $env:TEMP
Remove-Item $Dir -Recurse -Force -ErrorAction SilentlyContinue
Write-Host 'DATUM Desktop removed. Restart PowerPoint and Excel.' -ForegroundColor Green
