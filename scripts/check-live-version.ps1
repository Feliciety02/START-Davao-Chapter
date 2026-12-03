param([switch]$RecordBase)

$ErrorActionPreference = 'Stop'
$repo = (Resolve-Path (Join-Path $PSScriptRoot '..')).Path
$code = Get-Content -LiteralPath (Join-Path $repo 'apps-script/00_Config.gs') -Raw -Encoding UTF8
$config = Get-Content -LiteralPath (Join-Path $repo 'config.js') -Raw -Encoding UTF8
$version = [regex]::Match($code, "CODE_VERSION\s*=\s*'([^']+)'").Groups[1].Value
$url = [regex]::Match($config, 'https://script\.google\.com/macros/s/[A-Za-z0-9_-]+/exec').Value
if (-not $version -or -not $url) { throw 'Could not find the local code version or region web-app URL.' }
if (-not (Get-Command curl.exe -ErrorAction SilentlyContinue)) { throw 'curl.exe is required to check the public web app.' }
$reply = & curl.exe -L --max-time 30 --silent --show-error "${url}?ping=1"
if ($LASTEXITCODE -ne 0) { throw 'Could not reach the published web app.' }
try { $live = ($reply | ConvertFrom-Json).v } catch { throw 'The published web app did not return a version.' }
Write-Host "Local source: $version"
Write-Host "Published web app: $live"
if ($live -ne $version) { throw 'The published web app is on a different version.' }
Write-Host 'The published version matches the local source.'
if ($RecordBase) {
  $dirty = & git -C $repo status --porcelain
  if ($dirty) { throw 'Commit the released source first, then record the deployed base.' }
  $commit = (& git -C $repo rev-parse HEAD).Trim()
  [IO.File]::WriteAllText((Join-Path $repo 'apps-script/DEPLOYED_BASE'), "$commit`n", [Text.UTF8Encoding]::new($false))
  Write-Host "Recorded deployed base $commit. Commit the updated DEPLOYED_BASE file."
}
