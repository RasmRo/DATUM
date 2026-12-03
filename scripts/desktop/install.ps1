<#
  DATUM Desktop installer for Windows: per user, no admin rights.

  Run it from the unzipped folder (double-click install.cmd), or online in
  PowerShell:
    irm {BASE}install.ps1 | iex

  It copies DATUM to %LOCALAPPDATA%\DATUM, adds a private copy of Node.js
  (downloaded from nodejs.org and checked against its published SHA-256),
  then runs "datum install": trust the localhost certificate, register the
  add-in with PowerPoint and Excel, and start DATUM Desktop at sign-in.
  Options are passed on, e.g.:  install.cmd --theme C:\path\company-theme.json
#>
# A script block keeps these settings out of the caller's session (irm | iex).
& {
  $ErrorActionPreference = 'Stop'
  $ProgressPreference = 'SilentlyContinue'
  [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12

  $Base = '{BASE}'
  $Dir = Join-Path $env:LOCALAPPDATA 'DATUM'
  Write-Host "Installing DATUM Desktop {VERSION} for $env:USERNAME"
  New-Item -ItemType Directory -Force -Path $Dir | Out-Null

  # 1. Program files: from this folder, or downloaded.
  $Here = $PSScriptRoot
  if (-not ($Here -and (Test-Path (Join-Path $Here 'datum.mjs')))) {
    $Zip = Join-Path $env:TEMP 'datum-desktop.zip'
    Write-Host 'Downloading DATUM...'
    Invoke-WebRequest "${Base}datum-desktop.zip" -OutFile $Zip -UseBasicParsing
    $Here = Join-Path $env:TEMP 'datum-desktop'
    if (Test-Path $Here) { Remove-Item $Here -Recurse -Force }
    Expand-Archive $Zip -DestinationPath $Here -Force
    Remove-Item $Zip -Force
  }
  if ((Resolve-Path $Here).Path -ne (Resolve-Path $Dir).Path) {
    if (Test-Path (Join-Path $Dir 'addin')) { Remove-Item (Join-Path $Dir 'addin') -Recurse -Force }
    Copy-Item (Join-Path $Here 'addin') $Dir -Recurse -Force
    foreach ($f in 'datum.mjs', 'uninstall.cmd', 'uninstall.ps1') { Copy-Item (Join-Path $Here $f) $Dir -Force }
  }

  # 2. Node.js runs DATUM Desktop: a private copy, so it keeps working whatever else is installed.
  $Node = Join-Path $Dir 'node\node.exe'
  $Major = 0
  if (Test-Path $Node) { if ((& $Node --version) -match '^v(\d+)') { $Major = [int]$Matches[1] } }
  if ($Major -lt 20) {
    $Arch = if ($env:PROCESSOR_ARCHITECTURE -eq 'ARM64') { 'arm64' } else { 'x64' }
    $Dist = 'https://nodejs.org/dist/latest-v24.x'
    Write-Host 'Downloading Node.js from nodejs.org...'
    $Sums = (Invoke-WebRequest "$Dist/SHASUMS256.txt" -UseBasicParsing).Content -split "`n"
    $Line = $Sums | Where-Object { $_ -match "node-v[\d.]+-win-$Arch\.zip$" } | Select-Object -First 1
    if (-not $Line) { throw "Node.js for win-$Arch was not found on nodejs.org." }
    $Hash, $File = $Line.Trim() -split '\s+'
    $Zip = Join-Path $env:TEMP $File
    Invoke-WebRequest "$Dist/$File" -OutFile $Zip -UseBasicParsing
    if ((Get-FileHash $Zip -Algorithm SHA256).Hash -ne $Hash.ToUpper()) { throw 'The Node.js download is damaged (checksum mismatch). Please try again.' }
    New-Item -ItemType Directory -Force -Path (Split-Path $Node) | Out-Null
    Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem
    $Archive = [IO.Compression.ZipFile]::OpenRead($Zip)
    try {
      $Entry = $Archive.Entries | Where-Object { $_.FullName -match '^[^/]+/node\.exe$' } | Select-Object -First 1
      if (-not $Entry) { throw 'The Node.js download has no node.exe.' }
      [IO.Compression.ZipFileExtensions]::ExtractToFile($Entry, $Node, $true)
    } finally { $Archive.Dispose() }
    Remove-Item $Zip -Force
  }

  # 3. Certificate, PowerPoint and Excel add-in, start at sign-in. DATUM
  #    prints a checklist of the result. Its output is not piped or
  #    redirected: Windows PowerShell would turn the progress lines on stderr
  #    into errors and, with 'Stop', abort before the add-in is registered.
  Write-Host ''
  $ErrorActionPreference = 'Continue'
  & $Node (Join-Path $Dir 'datum.mjs') install @args
  if ($LASTEXITCODE -ne 0) { throw 'DATUM Desktop could not be set up (see the message above).' }
  Write-Host ''
  Write-Host 'Done. Lines marked FIX need attention; run this installer again to re-check.' -ForegroundColor Green
  Write-Host "To remove DATUM later, run uninstall.cmd in $Dir"
} @args
