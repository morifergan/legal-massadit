<#
  End-to-end test of the BUILT connector (dist\legal-connector-mcpb, made by Build-Mcpb.ps1) over the real MCP stdio protocol.
  It never touches the live database: the staged connector is copied to a temp folder and its flavor.json is pointed at a scratch COPY
  of work\MasTmd-acc-cal-base.mdb. Run (Windows PowerShell):  powershell -NoProfile -File tests\Test-AccountingConnector.ps1 [-Stage <folder>]
#>
param([string]$Stage)
$ErrorActionPreference = 'Stop'
# the test reads the scratch database with Jet (32-bit); the connector itself is started as a normal 64-bit process, like Claude Desktop does
if ([Environment]::Is64BitProcess) { $a = @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', $PSCommandPath); if ($Stage) { $a += @('-Stage', $Stage) }; & (Join-Path $env:WINDIR 'SysWOW64\WindowsPowerShell\v1.0\powershell.exe') @a; exit $LASTEXITCODE }
[Console]::OutputEncoding = [Text.Encoding]::UTF8
$root = Split-Path -Parent $PSScriptRoot
if (-not $Stage) { $Stage = Join-Path $root 'dist\legal-connector-mcpb' }
$tmp = Join-Path ([IO.Path]::GetTempPath()) ('acc-conn-test-' + [guid]::NewGuid().ToString('N').Substring(0, 8)); New-Item -ItemType Directory $tmp | Out-Null
Copy-Item $Stage "$tmp\conn" -Recurse
$scr = "$tmp\scratch.mdb"; Copy-Item (Join-Path $root 'work\MasTmd-acc-cal-base.mdb') $scr
[IO.File]::WriteAllText("$tmp\conn\tools\flavor.json", (@{ flavor = 'DEV'; db = $scr; allowCases = @(514) } | ConvertTo-Json), (New-Object Text.UTF8Encoding $false))
$script:Pass = 0; $script:Fail = 0
function T($name, [bool]$ok, $detail = '') { if ($ok) { $script:Pass++; Write-Host "[PASS] $name" } else { $script:Fail++; Write-Host "[FAIL] $name  $detail" } }
$psi = New-Object System.Diagnostics.ProcessStartInfo
$psi.FileName = Join-Path $env:WINDIR 'System32\WindowsPowerShell\v1.0\powershell.exe'
$psi.Arguments = "-NoProfile -ExecutionPolicy Bypass -File `"$tmp\conn\mcp\legal-mcp.ps1`""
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
function Sql($sql) { $cn = New-Object System.Data.OleDb.OleDbConnection("Provider=Microsoft.Jet.OLEDB.4.0;Data Source=$scr;Mode=Read;Jet OLEDB:Database Password=laroche"); $cn.Open(); try { $c = $cn.CreateCommand(); $c.CommandText = $sql; $c.ExecuteScalar() } finally { $cn.Close() } }
function Heb($codes) { -join ($codes | ForEach-Object { [char]$_ }) }
try {
  $i = Rpc 'initialize' @{ protocolVersion = '2025-06-18'; capabilities = @{}; clientInfo = @{ name = 'test'; version = '1' } }
  T 'initialize: server name and a version' (($i.result.serverInfo.name -eq 'Legal-Connector') -and ("$($i.result.serverInfo.version)" -match '^\d+\.\d+\.\d+'))
  T 'initialize: instructions mention accounting' ("$($i.result.instructions)" -match 'ACCOUNTING')
  $tl = Rpc 'tools/list' $null
  $names = @($tl.result.tools | ForEach-Object { $_.name })
  T 'tools/list: the six tools only (no general shell)' ((($names -join ',') -eq 'legal_read,legal_preview,legal_apply,legal_setup_status,legal_list_users,legal_setup_apply'))
  $rd = @($tl.result.tools | Where-Object { $_.name -eq 'legal_read' })[0]; $pv = @($tl.result.tools | Where-Object { $_.name -eq 'legal_preview' })[0]
  $re = @($rd.inputSchema.properties.action.enum); $pe = @($pv.inputSchema.properties.action.enum)
  T 'schema: accounting read actions listed, and the old ones kept' (($re -contains 'AccReport') -and ($re -contains 'AccFind') -and ($re -contains 'Find') -and ($re -contains 'ScanClientFolder'))
  T 'schema: accounting write actions listed, and the old ones kept' (($pe -contains 'NewDealInvoice') -and ($pe -contains 'DeleteDraft') -and ($pe -contains 'AddEvent') -and ($pe -contains 'OrganizeCase'))
  T 'schema: NetDocs (Net HaMishpat documents) is a read action with from / to / net_type' (($re -contains 'NetDocs') -and ($pe -notcontains 'NetDocs') -and ($rd.inputSchema.properties.net_type.type -eq 'string') -and ($rd.inputSchema.properties.from.type -eq 'string') -and ("$($rd.description)" -match 'NetDocs'))
  T 'schema: items and payments are arrays, report is an enum' (($rd.inputSchema.properties.items.type -eq 'array') -and ($rd.inputSchema.properties.payments.type -eq 'array') -and (@($rd.inputSchema.properties.report.enum) -contains 'debtors'))

  $r = Call 'legal_setup_status' @{}
  T 'legal_setup_status shows the connector version, the accounting flavor and the write limit' (($r.text -match 'CONNECTOR: version \d+\.\d+\.\d+') -and ($r.text -match 'flavor: DEV') -and ($r.text -match 'COPY') -and ($r.text -match 'limited to case\(s\): 514'))
  $r = Call 'legal_read' @{ action = 'AccFind'; name = (Heb 0x05DC, 0x05E7, 0x05D5, 0x05D7, 0x20, 0x05D1, 0x05D3, 0x05D9, 0x05E7, 0x05D4) }
  T 'AccFind returns the test client and case 514 with the [DEV] sandbox banner' ((-not $r.err) -and ($r.text -match '\[DEV\]') -and ($r.text -match '514') -and ($r.text -match '289'))
  $r = Call 'legal_read' @{ action = 'AccCase'; case = 514 }
  T 'AccCase works through the connector' ((-not $r.err) -and ($r.text -match '514'))
  $r = Call 'legal_read' @{ action = 'AccReport'; report = 'control' }
  T 'AccReport control runs and ends with [CHECK] lines, none mismatching' ((-not $r.err) -and ($r.text -match '\[CHECK\]') -and ($r.text -notmatch 'MISMATCH'))
  $r = Call 'legal_read' @{ action = 'AccReport'; report = 'nope' }
  T 'a bad report name is an error, not a crash' $r.err
  $r = Call 'legal_read' @{ action = 'AccReport' }
  T 'AccReport without a report name is an error' $r.err

  $n0 = [int](Sql 'SELECT COUNT(*) FROM tblBizInvoice')
  $items = @(@{ desc = 'fee'; price = 100 }); $pays = @(@{ type = 'transfer'; amount = 118; date = '2026-11-23' })
  $r = Call 'legal_preview' @{ action = 'NewTaxReceiptDraft'; case = 514; items = $items; payments = $pays; notes = 'connector test' }
  $tok = [regex]::Match($r.text, 'CONFIRMATION TOKEN: (\w+)').Groups[1].Value
  T 'preview of a draft (arrays as arguments) returns a plan, a summary and a token, and writes nothing' ((-not $r.err) -and $tok -and ($r.text -match 'SUMMARY') -and ($r.text -match 'DRY-RUN') -and ($n0 -eq [int](Sql 'SELECT COUNT(*) FROM tblBizInvoice')))
  $r = Call 'legal_apply' @{ token = $tok }
  $inv = [int](Sql 'SELECT MAX(InvoiceID) FROM tblBizInvoice WHERE InvoiceTypeID=3 AND IsProduced=False')
  T 'apply writes exactly one draft (tax invoice/receipt, 118, not produced, number -8) and one payment' ((-not $r.err) -and ($r.text -match '-> OK') -and ([int](Sql 'SELECT COUNT(*) FROM tblBizInvoice') -eq ($n0 + 1)) -and ([double](Sql "SELECT TotalSub FROM tblBizInvoice WHERE InvoiceID=$inv") -eq 118) -and ([int](Sql "SELECT InvoiceNum FROM tblBizInvoice WHERE InvoiceID=$inv") -eq -8) -and ([int](Sql "SELECT COUNT(*) FROM tblBizPayments WHERE InvoiceID=$inv") -eq 1))
  $r = Call 'legal_apply' @{ token = $tok }
  T 'a token works once only' ($r.err -and ($r.text -match 'already used|Unknown'))
  $r = Call 'legal_apply' @{ token = 'doesnotexist' }
  T 'an unknown token is refused' $r.err

  $r = Call 'legal_preview' @{ action = 'NewTaxReceiptDraft'; case = 514; items = $items; payments = @(@{ type = 'cash'; amount = 50 }) }
  T 'a payments / total mismatch is refused at preview time (no token)' ($r.err -and ($r.text -notmatch 'CONFIRMATION TOKEN'))
  $r = Call 'legal_preview' @{ action = 'NewDealInvoice'; case = 514; items = @(@{ desc = 'a'; qty = 2; price = 50 }, @{ desc = 'b'; price = 100 }) }
  $tok2 = [regex]::Match($r.text, 'CONFIRMATION TOKEN: (\w+)').Groups[1].Value
  $s0 = [int](Sql 'SELECT COUNT(*) FROM tblBizBillSlip')
  $r = Call 'legal_apply' @{ token = $tok2 }
  T 'a deal account is created through the connector (slip 236, charges linked)' ((-not $r.err) -and ([int](Sql 'SELECT COUNT(*) FROM tblBizBillSlip') -eq ($s0 + 1)) -and ([double](Sql 'SELECT SlipTotal FROM tblBizBillSlip WHERE SlipID=(SELECT MAX(SlipID) FROM tblBizBillSlip)') -eq 236))
  $r = Call 'legal_preview' @{ action = 'DeleteDraft'; id = $inv }
  $tok3 = [regex]::Match($r.text, 'CONFIRMATION TOKEN: (\w+)').Groups[1].Value
  $r = Call 'legal_apply' @{ token = $tok3 }
  T 'DeleteDraft removes the draft this connector created' ((-not $r.err) -and ([int](Sql "SELECT COUNT(*) FROM tblBizInvoice WHERE InvoiceID=$inv") -eq 0))
  $r = Call 'legal_preview' @{ action = 'DeleteDraft'; id = 501 }
  T 'DeleteDraft refuses a produced document' ($r.err -and ($r.text -match 'produced'))
  $r = Call 'legal_preview' @{ action = 'NewCreditDraft'; id = 501 }
  T 'a credit draft can be previewed for a produced tax invoice/receipt' ((-not $r.err) -and ($r.text -match 'CONFIRMATION TOKEN'))

  # test-phase restriction (flavor.json allowCases): writes only for the listed case, reads for every case
  $r = Call 'legal_preview' @{ action = 'NewTaxInvoiceDraft'; case = 55; items = @(@{ desc = 'x'; price = 100 }) }
  T 'a write for a case outside allowCases is refused at preview time (no token)' ($r.err -and ($r.text -match 'not allowed') -and ($r.text -notmatch 'CONFIRMATION TOKEN'))
  $r = Call 'legal_preview' @{ action = 'NewDealInvoice'; case = 55; items = @(@{ desc = 'x'; price = 100 }) }
  T 'a deal account for a case outside allowCases is refused' ($r.err -and ($r.text -match 'not allowed'))
  $r = Call 'legal_preview' @{ action = 'DeleteDraft'; id = 85 }
  T 'DeleteDraft of a draft of another case is refused' $r.err
  $r = Call 'legal_read' @{ action = 'AccCase'; case = 55 }
  T 'reads still work for a case outside allowCases' ((-not $r.err) -and ($r.text -match '55'))
  $r = Call 'legal_read' @{ action = 'Query'; sql = 'DELETE FROM tblBizInvoice' }
  T 'the old read-only guard still refuses a write statement' $r.err
  $r = Call 'legal_preview' @{ action = 'AccReport' }
  T 'a read action is not accepted by legal_preview' $r.err
} finally {
  try { $p.StandardInput.Close(); if (-not $p.WaitForExit(5000)) { $p.Kill() } } catch { }
  Remove-Item $tmp -Recurse -Force -ErrorAction SilentlyContinue
}
Write-Host ("`n{0} passed, {1} failed" -f $script:Pass, $script:Fail)
if ($script:Fail -gt 0) { exit 1 }
