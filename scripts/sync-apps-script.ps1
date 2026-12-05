param([switch]$Push, [string]$ReviewedLiveHash)

$ErrorActionPreference = 'Stop'
$repo = (Resolve-Path (Join-Path $PSScriptRoot '..')).Path
$source = Join-Path $repo 'apps-script'
$tests = Join-Path $source 'tests'
$baseCommit = (Get-Content -LiteralPath (Join-Path $source 'DEPLOYED_BASE') -Raw).Trim()
if ($baseCommit -notmatch '^[0-9a-f]{40}$') { throw 'apps-script/DEPLOYED_BASE must contain a Git commit hash.' }

if (-not (Get-Command node -ErrorAction SilentlyContinue)) { throw 'Node.js is required for the release checks.' }
if (-not (Get-Command npm -ErrorAction SilentlyContinue)) { throw 'npm is required to build the React portal.' }
& npm --prefix (Join-Path $repo 'portal') run check
if ($LASTEXITCODE -ne 0) { throw 'React portal build failed. Nothing was synced.' }
$testFiles = @(Get-ChildItem -LiteralPath $tests -Filter '*.test.cjs' -File | ForEach-Object { $_.FullName })
& node --test @testFiles
if ($LASTEXITCODE -ne 0) { throw 'Local tests failed. Nothing was synced.' }

if (-not $env:START_SCRIPT_ID) { throw 'Set START_SCRIPT_ID to the bound Apps Script project ID before syncing.' }
$claspCommand = Get-Command clasp.cmd -ErrorAction SilentlyContinue
if (-not $claspCommand) { $claspCommand = Get-Command clasp -ErrorAction SilentlyContinue }
if (-not $claspCommand) { throw 'Install and sign in to Google clasp before syncing.' }

$stage = Join-Path ([IO.Path]::GetTempPath()) ('start-apps-script-' + [guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $stage | Out-Null
[IO.File]::WriteAllText((Join-Path $stage '.clasp.json'), (@{ scriptId = $env:START_SCRIPT_ID } | ConvertTo-Json), [Text.UTF8Encoding]::new($false))

Push-Location $stage
try {
  & $claspCommand.Source pull
  if ($LASTEXITCODE -ne 0) { throw 'clasp pull failed. The live project was not changed.' }
  foreach ($required in @('07_Look.gs', 'appsscript.json')) {
    if (-not (Test-Path -LiteralPath (Join-Path $stage $required))) {
      throw "The live project has no $required. The live project was not changed."
    }
  }
  $liveFiles = @(Get-ChildItem -LiteralPath $stage -File | Where-Object { $_.Extension -in @('.gs', '.html', '.json') } | Sort-Object Name)
  $liveManifest = ($liveFiles | ForEach-Object { "$($_.Name)`t$((Get-FileHash -LiteralPath $_.FullName -Algorithm SHA256).Hash)" }) -join "`n"
  $sha = [Security.Cryptography.SHA256]::Create()
  try {
    $liveHash = [BitConverter]::ToString($sha.ComputeHash([Text.Encoding]::UTF8.GetBytes($liveManifest))).Replace('-', '').ToLowerInvariant()
  } finally { $sha.Dispose() }
  Write-Host "Pulled live source SHA256: $liveHash"
  if ($ReviewedLiveHash -and $ReviewedLiveHash -cne $liveHash) {
    throw 'The live project changed since it was reviewed. Nothing was synced.'
  }
  $files = @(Get-ChildItem -LiteralPath $source -File | Where-Object { $_.Extension -in @('.gs', '.html') -and $_.Name -ne '07_Look.gs' })
  if ($files.Count -lt 10) { throw 'The local Apps Script source is incomplete. The live project was not changed.' }
  $trimChars = [char[]]@([char]13, [char]10)
  $drift = @()
  foreach ($file in @($files) + @(Get-Item -LiteralPath (Join-Path $source '07_Look.gs'))) {
    $remotePath = Join-Path $stage $file.Name
    if (-not (Test-Path -LiteralPath $remotePath)) { continue }
    $baselineLines = & git -C $repo show "${baseCommit}:apps-script/$($file.Name)" 2>$null
    if ($LASTEXITCODE -ne 0) { continue }
    $baseline = (($baselineLines -join "`n") -replace "`r`n", "`n").TrimEnd($trimChars)
    $remote = ((Get-Content -LiteralPath $remotePath -Raw -Encoding UTF8) -replace "`r`n", "`n").TrimEnd($trimChars)
    if ($baseline -cne $remote) { $drift += $file.Name }
  }
  if ($drift.Count) {
    $backup = $stage + '.live'
    New-Item -ItemType Directory -Path $backup | Out-Null
    Get-ChildItem -LiteralPath $stage -Force | Copy-Item -Destination $backup -Recurse -Force
    Write-Warning "Live files differ from deployed base ${baseCommit}: $($drift -join ', '). The pulled originals are in $backup"
  }
  foreach ($file in $files) { Copy-Item -LiteralPath $file.FullName -Destination (Join-Path $stage $file.Name) -Force }
  Write-Host "Staged $($files.Count) local files in $stage"
  Write-Host 'Preserved the live 07_Look.gs, appsscript.json, and any other live files.'
  if ($Push) {
    if (-not $ReviewedLiveHash -or $ReviewedLiveHash -notmatch '^[0-9a-f]{64}$') {
      throw 'Pass the reviewed live source SHA256 with -ReviewedLiveHash before pushing. Nothing was synced.'
    }
    & $claspCommand.Source push
    if ($LASTEXITCODE -ne 0) { throw "clasp push failed. Review the staged files in $stage" }
    Write-Host 'Source synced. Update the existing web-app deployment to a new version in Apps Script.'
  } else {
    Write-Host 'Review the staged files, then rerun with -Push to sync.'
  }
} finally {
  Pop-Location
}
