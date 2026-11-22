<#
  Smoke test of the PROD flavor of the built connector against the LIVE database. It is READ ONLY by construction:
  it only calls read actions and legal_preview (dry-run); it never calls legal_apply and never passes -Apply, so nothing is written.
  Build the stage first:  Build-Mcpb.ps1 -Version x -Flavor PROD -AllowCases 514
  Run (Windows PowerShell):  powershell -NoProfile -File tests\Test-AccountingProdSmoke.ps1 [-Stage <folder>] [-Case 514] [-OtherCase 55]
#>
param([string]$Stage, [int]$Case = 514, [int]$OtherCase = 55)
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [Text.Encoding]::UTF8
$root = Split-Path -Parent $PSScriptRoot
if (-not $Stage) { $Stage = Join-Path $root 'dist\legal-connector-mcpb' }
$flv = Get-Content (Join-Path $Stage 'tools\flavor.json') -Raw | ConvertFrom-Json
if ($flv.flavor -ne 'PROD') { throw "the stage is flavor '$($flv.flavor)', not PROD" }
$script:Pass = 0; $script:Fail = 0
function T($name, [bool]$ok, $detail = '') { if ($ok) { $script:Pass++; Write-Host "[PASS] $name" } else { $script:Fail++; Write-Host "[FAIL] $name  $detail" } }
$psi = New-Object System.Diagnostics.ProcessStartInfo
$psi.FileName = Join-Path $env:WINDIR 'System32\WindowsPowerShell\v1.0\powershell.exe'
$psi.Arguments = "-NoProfile -ExecutionPolicy Bypass -File `"$Stage\mcp\legal-mcp.ps1`""
$psi.RedirectStandardInput = $true; $psi.RedirectStandardOutput = $true; $psi.RedirectStandardError = $true; $psi.UseShellExecute = $false
$psi.StandardOutputEncoding = [Text.Encoding]::UTF8
$p = [System.Diagnostics.Process]::Start($psi)
$script:id = 0
function Rpc($method, $params) {
  $script:id++; $m = [ordered]@{ jsonrpc = '2.0'; id = $script:id; method = $method }; if ($params) { $m.params = $params }
  $bytes = (New-Object Text.UTF8Encoding $false).GetBytes((($m | ConvertTo-Json -Depth 10 -Compress)) + "`n")
  $p.StandardInput.BaseStream.Write($bytes, 0, $bytes.Length); $p.StandardInput.BaseStream.Flush()
  $p.StandardOutput.ReadLine() | ConvertFrom-Json
}
function Call($tool, $a) { $r = Rpc 'tools/call' @{ name = $tool; arguments = $a }; [pscustomobject]@{ err = [bool]$r.result.isError; text = "$($r.result.content[0].text)" } }
try {
  [void](Rpc 'initialize' @{ protocolVersion = '2025-06-18'; capabilities = @{}; clientInfo = @{ name = 'smoke'; version = '1' } })
  $r = Call 'legal_read' @{ action = 'AccCase'; case = $Case }
  T "PROD read: AccCase $Case works, carries the [PROD-TEST] banner and not [DEV]" ((-not $r.err) -and ($r.text -match '\[PROD-TEST\]') -and ($r.text -notmatch '\[DEV\]')) ($r.text.Substring(0, [Math]::Min(300, $r.text.Length)))
  T 'PROD read: the database is the live one (not a copy)' ($r.text -match 'MasTmd\.mdb' -and $r.text -notmatch 'acc-cal')
  $r = Call 'legal_read' @{ action = 'AccReport'; report = 'debtors' }
  T 'PROD read: the debtors report runs and its checks match' ((-not $r.err) -and ($r.text -match '\[CHECK\]') -and ($r.text -notmatch 'MISMATCH'))
  $r = Call 'legal_read' @{ action = 'AccCase'; case = $OtherCase }
  T "PROD read: a case outside the test list ($OtherCase) can be read" (-not $r.err)
  $r = Call 'legal_preview' @{ action = 'NewTaxInvoiceDraft'; case = $OtherCase; items = @(@{ desc = 'x'; price = 100 }) }
  T "PROD write: a draft for case $OtherCase is refused at preview time" ($r.err -and ($r.text -match 'not allowed') -and ($r.text -notmatch 'CONFIRMATION TOKEN'))
  $r = Call 'legal_preview' @{ action = 'NewTaxInvoiceDraft'; case = $Case; items = @(@{ desc = 'smoke test'; price = 100 }) }
  T "PROD write: the preview for the test case $Case returns a plan and a token and writes nothing" ((-not $r.err) -and ($r.text -match 'DRY-RUN') -and ($r.text -match 'PRODUCTION') -and ($r.text -match 'CONFIRMATION TOKEN') -and ($r.text -match 'InvoiceNum=-'))
} finally {
  try { $p.StandardInput.Close(); if (-not $p.WaitForExit(5000)) { $p.Kill() } } catch { }
}
Write-Host ("`n{0} passed, {1} failed (nothing was written)" -f $script:Pass, $script:Fail)
if ($script:Fail -gt 0) { exit 1 }
