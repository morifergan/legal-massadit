<#
  Publishes a new version of the Legal connector / plugin THROUGH A PULL REQUEST (never a direct push to main):
  sync from the dev folder -> build -> refresh the installable plugin + marketplace version -> branch, commit, push -> PR -> squash merge -> tag -> GitHub release.
      .\Publish-Update.ps1 -Version 1.2.0 -Flavor PROD [-Notes "text"] [-PreRelease] [-NoRelease] [-NoSync] [-DevTools C:\Timin\db-tools] [-AllowCases 514]
  The marketplace version must go up with every publish: the automatic update on the user's computer happens only when it does.
  Needs git and gh (GitHub CLI) signed in. Builds go to dist\ (ignored by git). Databases, backups and settings are never copied (see .gitignore).
#>
param([Parameter(Mandatory)][string]$Version, [ValidateSet('DEV', 'PROD')][string]$Flavor = 'PROD', [string]$Notes = '', [string]$DevTools = 'C:\Timin\db-tools', [string]$AllowCases = '', [switch]$PreRelease, [switch]$NoRelease, [switch]$NoSync)
$ErrorActionPreference = 'Stop'
$here = $PSScriptRoot; $dist = Join-Path $here 'dist'
$gh = $(if (Get-Command gh -ErrorAction SilentlyContinue) { 'gh' } else { 'C:\Program Files\GitHub CLI\gh.exe' })
function Invoke-Git { & git -C $here @args; if ($LASTEXITCODE -ne 0) { throw "git $($args -join ' ') failed" } }
function Invoke-GhCli { & $gh @args; if ($LASTEXITCODE -ne 0) { throw "gh $($args -join ' ') failed" } }
$robot = [char]::ConvertFromUtf32(0x1F916)
# 0. start from an up-to-date main
Invoke-Git checkout main
Invoke-Git pull --ff-only
if ((git -C $here tag -l "v$Version")) { throw "tag v$Version already exists: bump the version" }
$branch = "release/v$Version"
Invoke-Git checkout -b $branch
try {
  # 1. sync the sources from the dev folder
  if (-not $NoSync) {
    foreach ($d in 'plugin-src', 'templates') { if (Test-Path (Join-Path $DevTools $d)) { if (Test-Path (Join-Path $here $d)) { Remove-Item (Join-Path $here $d) -Recurse -Force }; Copy-Item (Join-Path $DevTools $d) (Join-Path $here $d) -Recurse } }
    Copy-Item (Join-Path $DevTools 'tools\*.ps1') (Join-Path $here 'tools\') -Force
    Copy-Item (Join-Path $DevTools 'tests\*') (Join-Path $here 'tests\') -Exclude 'last-run.md' -Force
    foreach ($f in 'Build-Mcpb.ps1', 'Build-Plugin.ps1', 'Build-Plugin-MCP.ps1', 'Build-Plugin-OneFile.ps1', 'Invoke-MasTmd.ps1', 'Invoke-MasTmdWrite.ps1', 'Setup-MasTmd.ps1', 'Verify-Relations.ps1') { Copy-Item (Join-Path $DevTools $f) (Join-Path $here $f) -Force }
  }
  # 2. build
  & (Join-Path $here 'Build-Mcpb.ps1') -Version $Version -Flavor $Flavor -AllowCases $AllowCases
  & (Join-Path $here 'Build-Plugin.ps1') -Version $Version
  & (Join-Path $here 'Build-Plugin-OneFile.ps1') -Version $Version -Flavor $Flavor -AllowCases $AllowCases
  $all = Join-Path $dist "Legal-Massadit-All-$Version.zip"
  if (-not (Test-Path $all)) { throw "missing $all" }
  # 3. the installable plugin that the marketplace serves, and its version
  $dest = Join-Path $here 'plugins\legal-massadit-all'
  if (Test-Path $dest) { Remove-Item $dest -Recurse -Force }
  Add-Type -AssemblyName System.IO.Compression.FileSystem
  [IO.Compression.ZipFile]::ExtractToDirectory($all, $dest)
  $mpath = Join-Path $here '.claude-plugin\marketplace.json'
  $mj = Get-Content $mpath -Raw -Encoding UTF8 | ConvertFrom-Json
  $mj.plugins[0].version = $Version
  [IO.File]::WriteAllText($mpath, ($mj | ConvertTo-Json -Depth 6), (New-Object System.Text.UTF8Encoding($false)))
  # 4. branch, commit, push, PR, merge
  Invoke-Git add -A
  Invoke-Git commit -m "Release $Version ($Flavor)" -m "Co-Authored-By: Claude Sonnet 5.5 <noreply@anthropic.com>"
  Invoke-Git push -u origin $branch
  $body = $(if ($Notes) { $Notes } else { "Version $Version, flavor ${Flavor}: sources synced from the dev folder, packages rebuilt, marketplace version bumped." }) + "`n`n$robot Generated with [Claude Code](https://claude.com/claude-code)"
  Invoke-GhCli pr create --base main --head $branch --title "Release $Version ($Flavor)" --body $body
  Invoke-GhCli pr merge $branch --squash --delete-branch
} catch {
  Write-Host "Publish stopped: $($_.Exception.Message)" -ForegroundColor Red
  Write-Host "The branch $branch was NOT merged; main is unchanged." -ForegroundColor Yellow
  exit 1
}
# 5. back on main, tag, release
Invoke-Git checkout main
Invoke-Git pull --ff-only
Invoke-Git tag "v$Version"
Invoke-Git push origin "v$Version"
if (-not $NoRelease) {
  $assets = @("Legal-Connector-$Version.mcpb", "Legal-Massadit-$Version.zip", "Legal-Massadit-All-$Version.zip", "Legal-Massadit-marketplace-$Version.zip") | ForEach-Object { Join-Path $dist $_ } | Where-Object { Test-Path $_ }
  $a = @('release', 'create', "v$Version", '--title', "Legal-Massadit $Version ($Flavor)", '--notes', $(if ($Notes) { $Notes } else { "Version $Version, flavor $Flavor." })) + $assets
  if ($PreRelease -or $Flavor -eq 'DEV') { $a += '--prerelease' }
  Invoke-GhCli @a
}
Write-Host "Published $Version ($Flavor) through a pull request." -ForegroundColor Green