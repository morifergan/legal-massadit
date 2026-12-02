<#
  Test of the NetDocs read action (court documents received from Net HaMishpat: tblCaseNet + acts of kind 57).
  Loads the functions of Invoke-MasTmdWrite.ps1 (no settings file needed) and runs them READ-ONLY on a scratch COPY of
  work\MasTmd-acc-cal-base.mdb. The live database is never opened. Run:  powershell -NoProfile -File tests\Test-NetDocs.ps1
#>
param([string]$Db)
if ([Environment]::Is64BitProcess) { $a = @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', $PSCommandPath); if ($Db) { $a += @('-Db', $Db) }; & (Join-Path $env:WINDIR 'SysWOW64\WindowsPowerShell\v1.0\powershell.exe') @a; exit $LASTEXITCODE }
$ErrorActionPreference = 'Stop'; [Console]::OutputEncoding = [Text.Encoding]::UTF8
$root = Split-Path -Parent $PSScriptRoot
$src = Join-Path $root 'Invoke-MasTmdWrite.ps1'
$tmp = Join-Path ([IO.Path]::GetTempPath()) ('netdocs-test-' + [guid]::NewGuid().ToString('N').Substring(0, 8)); New-Item -ItemType Directory $tmp | Out-Null
$scr = "$tmp\scratch.mdb"; Copy-Item $(if ($Db) { $Db } else { Join-Path $root 'work\MasTmd-acc-cal-base.mdb' }) $scr
$script:Pass = 0; $script:Fail = 0
function T($name, [bool]$ok, $detail = '') { if ($ok) { $script:Pass++; Write-Host "[PASS] $name" } else { $script:Fail++; Write-Host "[FAIL] $name  $detail" } }
function Heb($codes) { -join ($codes | ForEach-Object { [char]$_ }) }
$ast = [System.Management.Automation.Language.Parser]::ParseFile($src, [ref]$null, [ref]$null)
foreach ($f in $ast.FindAll({ $args[0] -is [System.Management.Automation.Language.FunctionDefinitionAst] }, $false)) { . ([scriptblock]::Create($f.Extent.Text)) }
foreach ($st in $ast.EndBlock.Statements) { if ($st.Extent.Text -match '^\$script:(NetCats|Templates) =') { . ([scriptblock]::Create($st.Extent.Text)) } }
$script:Cfg = $null; $script:Root = $tmp; $script:DbPath = $scr; $script:DocBase = "$tmp\tmpDocs"; $script:Quiet = $true; $script:Sim = $false; $script:VF = @{}; $script:VS = @{}; $script:Tx = $null
function Net([int]$c = 0, [string]$f = '', [string]$t = '', [string]$nt = '') {
  $script:Case = $c; $script:From = $f; $script:To = $t; $script:NetType = $nt; $script:MaxRows = 200
  $script:Notes.Clear(); $err = $null; try { Do-NetDocs } catch { $err = $_.Exception.Message }
  [pscustomobject]@{ text = (@($script:Notes) -join "`n"); err = $err }
}
$script:Notes = New-Object System.Collections.ArrayList
$h0 = (Get-FileHash $scr).Hash
Open-Db -ReadOnly
try {
  $hasNet = [int](Q 'SELECT COUNT(*) AS n FROM tblCaseNet').Rows[0].n
  T 'the scratch database has Net HaMishpat rows (tblCaseNet)' ($hasNet -gt 0) "rows: $hasNet"
  $kind57 = Heb 0x05E0, 0x05D8, 0x20, 0x05D4, 0x05DE, 0x05E9, 0x05E4, 0x05D8
  T 'kind 57 is "net hamishpat" in the catalog' ("$((Q 'SELECT ActKindTeur FROM tblBankActKind WHERE ActKindID=57').Rows[0].ActKindTeur)".Trim() -eq $kind57)
  $all = Net
  T 'all cases: runs, has [CASE] groups and a [SUMMARY]' ((-not $all.err) -and ($all.text -match '\[CASE\]') -and ($all.text -match '\[SUMMARY\] \d+ item')) $all.err
  $first = [int](Q 'SELECT TOP 1 CaseID FROM tblCaseNet WHERE ActID>0 ORDER BY NetID').Rows[0].CaseID
  $one = Net $first
  T "one case ($first): only that case is listed" ((-not $one.err) -and (@([regex]::Matches($one.text, '(?m)^\[CASE\]')).Count -eq 1) -and ($one.text -match "\[CASE\] $first ")) $one.err
  $pleading = Heb 0x05DB, 0x05EA, 0x05D1, 0x20, 0x05D8, 0x05E2, 0x05E0, 0x05D5, 0x05EA
  $decision = Heb 0x05D4, 0x05D7, 0x05DC, 0x05D8, 0x05D4
  T 'a statement of claim (NetDocTypeID 4) is classified as a pleading' (($all.text -match [regex]::Escape(" | $pleading | ")))
  T 'a decision (NetType 5) is classified as a decision with its judge' (($all.text -match ([regex]::Escape(" | $decision | ") + '[^|]*\| \S')))
  $dec = Net 0 '' '' 'decision'
  T 'net_type=decision lists decisions only' ((-not $dec.err) -and ($dec.text -notmatch [regex]::Escape(" | $pleading | ")) -and ($dec.text -match [regex]::Escape(" | $decision | "))) $dec.err
  $none = Net 0 '2099-01-01' '' ''
  T 'from date after every document: nothing listed' ((-not $none.err) -and ($none.text -match '\[SUMMARY\] 0 item')) $none.err
  $rng = Net 0 '2024-01-01' '2024-12-31' ''
  T 'from / to are applied (header shows them)' ((-not $rng.err) -and ($rng.text -match 'from 2024-01-01') -and ($rng.text -match 'to 2024-12-31')) $rng.err
  $bad = Net 0 '' '' 'bogus'
  T 'an unknown net_type is an error' ($bad.err -match 'unknown')
  T 'acts whose file is not in the scratch folder are flagged' ($all.text -match 'FILE MISSING')
  T 'Get-NetSide reads the filer from the Net description' ((Get-NetSide ((Heb 0x05D1, 0x05E7, 0x05E9, 0x05D4, 0x20, 0x05E9, 0x05DC, 0x20, 0x05E0, 0x05EA, 0x05D1, 0x05E2) + ' 1') '' 0) -eq ((Heb 0x05E0, 0x05EA, 0x05D1, 0x05E2) + ' 1'))
  T 'Get-NetCategory: doc types 73/71/60/379 = judgment/decision/motion/response' (((Get-NetCategory 73 1 '') -eq 'judgment') -and ((Get-NetCategory 71 1 '') -eq 'decision') -and ((Get-NetCategory 60 1 '') -eq 'motion') -and ((Get-NetCategory 379 1 '') -eq 'response'))
} finally { $script:Conn.Close() }
T 'NetDocs wrote nothing (database file unchanged)' ((Get-FileHash $scr).Hash -eq $h0)
Remove-Item $tmp -Recurse -Force -ErrorAction SilentlyContinue
Write-Host "`nNetDocs test: $script:Pass passed, $script:Fail failed"
exit $(if ($script:Fail -gt 0) { 1 } else { 0 })
