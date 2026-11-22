# Shared environment resolver for the accounting scripts (Invoke-MasTmdAcc.ps1 = read, Invoke-MasTmdAccWrite.ps1 = write).
# Dot-source it, then:  $e = Get-AccEnv -ScriptDir $PSScriptRoot -ExplicitDb $Db -DevDefaultDb <path in the dev layout>
#
# Two layouts:
#   * dev layout (no flavor.json next to the scripts): db-tools\tools\*.ps1; the database is -Db or $DevDefaultDb (a COPY under work\); backups and logs under work\.
#   * packaged layout (flavor.json next to the scripts, written by the build): tools\*.ps1 inside the connector.
#       flavor DEV  : the database is fixed to the copy named in flavor.json ("db"); the live database is never opened.
#       flavor PROD : the database comes from the user's Legal settings.
# The user's settings are NOT read here: Invoke-MasTmdWrite.ps1 (the one tool that owns them) hands the resolved values over with -Action AccEnv.
# The Legal database password is built in (the same for every installation) and is never printed.
function Get-AccEnv([string]$ScriptDir, [string]$ExplicitDb, [string]$DevDefaultDb) {
  $e = [ordered]@{ Flavor = 'DEV-LOCAL'; Packaged = $false; Db = ''; Live = ''; Password = 'laroche'; User = 'AccTool'; Home = ''; BackupDir = ''; Keep = 10; Vat = 18; SetupRequired = $false; Banner = ''; AllowCases = @() }
  $flavor = $null
  $fl = Join-Path $ScriptDir 'flavor.json'
  if (Test-Path -LiteralPath $fl) { try { $flavor = Get-Content -LiteralPath $fl -Raw -Encoding UTF8 | ConvertFrom-Json } catch { $flavor = $null } }
  if (-not $flavor) {
    $e.Home = Join-Path (Split-Path -Parent $ScriptDir) 'work'
    $e.Db = $(if ($ExplicitDb) { $ExplicitDb } else { $DevDefaultDb })
    $e.BackupDir = Join-Path $e.Home 'backups-acc'
    return [pscustomobject]$e
  }
  $e.Packaged = $true; $e.Flavor = "$($flavor.flavor)".ToUpper(); $e.Home = $ScriptDir
  # test phase: writes are allowed only for these CaseIDs (empty = no restriction)
  if ($flavor.allowCases) { $e.AllowCases = @($flavor.allowCases | ForEach-Object { [int]$_ }) }
  $wr = Join-Path $ScriptDir 'Invoke-MasTmdWrite.ps1'
  if (-not (Test-Path -LiteralPath $wr)) { $wr = Join-Path (Split-Path -Parent $ScriptDir) 'Invoke-MasTmdWrite.ps1' }
  $envJson = $null; $raw = ''
  if (Test-Path -LiteralPath $wr) {
    $ps = Join-Path $env:WINDIR 'System32\WindowsPowerShell\v1.0\powershell.exe'
    $raw = (& $ps -NoProfile -ExecutionPolicy Bypass -File $wr -Action AccEnv 2>&1 | Out-String)
    $m = [regex]::Match($raw, 'ACCENV_JSON=(\{.*\})')
    if ($m.Success) { try { $envJson = $m.Groups[1].Value | ConvertFrom-Json } catch { $envJson = $null } }
  }
  if ($envJson) {
    if ("$($envJson.user)".Trim() -ne '') { $e.User = "$($envJson.user)" }
    if ($envJson.vat) { $e.Vat = [int]$envJson.vat }
    if ($envJson.keep) { $e.Keep = [int]$envJson.keep }
    if ("$($envJson.backupDir)".Trim() -ne '') { $e.BackupDir = "$($envJson.backupDir)" }
    $e.Live = [IO.Path]::GetFullPath("$($envJson.db)")
  } else {
    $e.Live = [IO.Path]::GetFullPath('C:\Timin\MasTmd.mdb')
    if ($raw -match '\[SETUP REQUIRED\]') { $e.SetupRequired = $true }
  }
  if ($e.Flavor -eq 'DEV') {
    $e.Db = "$($flavor.db)"
    $e.Banner = "[DEV] accounting module in sandbox mode: the data is a COPY of the Legal database ($([IO.Path]::GetFileName($e.Db))), not the live database; nothing here is written to Legal."
  } else {
    $e.Db = $e.Live
    if (-not $envJson) { $e.SetupRequired = $true }
    if ($e.AllowCases.Count) { $e.Banner = "[PROD-TEST] accounting module on the LIVE database. Reads cover all cases; drafts and deal accounts may be written only for case(s) $($e.AllowCases -join ', ') (test phase)." }
  }
  if ($e.BackupDir -eq '') { $e.BackupDir = Join-Path $e.Home $(if ($e.Flavor -eq 'PROD') { 'backups' } else { 'backups-acc' }) }
  [pscustomobject]$e
}
