# Pushes Code.gs to the Google Apps Script project and updates the live web app (same URL).
$ErrorActionPreference = 'Stop'
$clasp = Join-Path $env:APPDATA 'npm\clasp.cmd'
$deploymentId = 'AKfycby2zsP42IgnqD-mVc5RQ3QBupvbn52DLl2cHbn3by-v-D5OS59VXj1sQExTmG9gXJ4'
$dir = Join-Path $PSScriptRoot 'apps-script'
Set-Location $dir

# The server code file in the project (one .js file besides the manifest)
$target = Get-ChildItem -Filter *.js | Select-Object -First 1
if (-not $target) { $target = Join-Path $dir 'Code.js' } else { $target = $target.FullName }
Copy-Item (Join-Path $PSScriptRoot 'Code.gs') $target -Force

# The old HTML page is no longer used (the app lives on GitHub Pages)
if (Test-Path 'Index.html') { Remove-Item 'Index.html' -Force }

& $clasp push --force
if ($LASTEXITCODE -ne 0) { throw 'push failed' }
& $clasp deploy --deploymentId $deploymentId --description ('auto ' + (Get-Date -Format 'yyyy-MM-dd HH:mm'))
if ($LASTEXITCODE -ne 0) { throw 'deploy failed' }
Write-Host 'SERVER-UPDATED-OK'
