<#
  Tests for tools\Invoke-MasTmdAccWrite.ps1 on a SCRATCH copy of work\MasTmd-acc-cal-base.mdb (the original copy is never written).
  Run with 32-bit Windows PowerShell:  & "$env:WINDIR[PASS]ysWOW64\WindowsPowerShell\v1.0\powershell.exe" -NoProfile -File tests\Test-AccountingWrite.ps1
#>
$ErrorActionPreference = 'Stop'
if ([Environment]::Is64BitProcess) { & (Join-Path $env:WINDIR 'SysWOW64\WindowsPowerShell\v1.0\powershell.exe') -NoProfile -File $PSCommandPath; exit $LASTEXITCODE }
[Console]::OutputEncoding = [Text.Encoding]::UTF8
$root = Split-Path -Parent $PSScriptRoot
$tool = Join-Path $root 'tools\Invoke-MasTmdAccWrite.ps1'
$src = Join-Path $root 'work\MasTmd-acc-cal-base.mdb'
$scratchDir = Join-Path $root 'work\scratch'; if (-not (Test-Path $scratchDir)) { New-Item -ItemType Directory $scratchDir | Out-Null }
$db = Join-Path $scratchDir 'write-test.mdb'
Copy-Item -LiteralPath $src -Destination $db -Force
$script:Pass = 0; $script:Fail = 0
function T($name,[bool]$ok,$detail='') { if ($ok) { $script:Pass++; Write-Host "[PASS] $name" } else { $script:Fail++; Write-Host "[FAIL] $name  $detail" } }
# a fresh connection per query: Jet caches pages per connection, so a long-lived reader sees stale data after the tool (another process) wrote
function Q($sql) { $cn = New-Object System.Data.OleDb.OleDbConnection("Provider=Microsoft.Jet.OLEDB.4.0;Data Source=$db;Mode=Read;Jet OLEDB:Database Password=laroche"); $cn.Open(); try { $dt = New-Object System.Data.DataTable; $da = New-Object System.Data.OleDb.OleDbDataAdapter($sql,$cn); [void]$da.Fill($dt); ,$dt } finally { $cn.Close() } }
function One($sql) { $r = (Q $sql).Rows; if ($r.Count) { $r[0][0] } else { $null } }
function B64($o) { [Convert]::ToBase64String([Text.Encoding]::UTF8.GetBytes(($o | ConvertTo-Json -Compress -Depth 5))) }
function Run($action,$extra) {
  $a = @('-NoProfile','-File',$tool,'-Action',$action,'-DbPath',$db) + $extra
  $out = & (Join-Path $env:WINDIR 'SysWOW64\WindowsPowerShell\v1.0\powershell.exe') @a 2>&1 | Out-String
  $out
}
$Case = 514   # "test client" case that exists in the copy
$cnt = { param($t) [int](One "SELECT COUNT(*) FROM $t") }

# 1 draft numbering
$o = Run 'NextDraftNumber' @()
T 'next draft number is -8 (drafts -1..-7 exist)' ($o -match 'next draft number: -8')

# 2 dry-run writes nothing
$before = [int](One 'SELECT COUNT(*) FROM tblBizInvoice')
$o = Run 'NewTaxInvoiceDraft' @('-Case',$Case,'-ItemsB64',(B64 @(@{ desc = 'x'; price = 100 })))
T 'dry-run prints \[PLAN\] and writes nothing' (($o -match '\[PLAN\] INSERT tblBizInvoice') -and ($before -eq [int](One 'SELECT COUNT(*) FROM tblBizInvoice')))

# 3 tax invoice draft, excl VAT
$o = Run 'NewTaxInvoiceDraft' @('-Case',$Case,'-ItemsB64',(B64 @(@{ desc = 'fee'; price = 100 })),'-Apply')
T 'tax invoice draft applied' ($o -match '\[VERIFY\].*-> OK')
$id1 = [int](One "SELECT MAX(InvoiceID) FROM tblBizInvoice WHERE InvoiceTypeID=1 AND IsProduced=False")
$r = (Q "SELECT * FROM tblBizInvoice WHERE InvoiceID=$id1").Rows[0]
T 'tax invoice draft: 100 + 18 = 118, number -8, not produced, no TotalPay' (([double]$r.CostWh -eq 100) -and ([double]$r.TotalIva -eq 18) -and ([double]$r.TotalSub -eq 118) -and ([int]$r.InvoiceNum -eq -8) -and (-not [bool]$r.IsProduced) -and ([double]$r.TotalPay -eq 0))
T 'tax invoice draft: customer/case taken from the case, no journal rows, no payments' (([int]$r.CaseID -eq $Case) -and ([int]$r.CustomerID -eq [int](One "SELECT CustomerID FROM tblCase WHERE CaseID=$Case")) -and ([int](One "SELECT COUNT(*) FROM tblBizFinanceJournal WHERE HeshbonitID=$id1") -eq 0) -and ([int](One "SELECT COUNT(*) FROM tblBizPayments WHERE InvoiceID=$id1") -eq 0))

# 4 VAT-inclusive amount (599 = 507.63 + 91.37, like Legal draft 118)
$o = Run 'NewTaxInvoiceDraft' @('-Case',$Case,'-ItemsB64',(B64 @(@{ desc = 'fee'; price = 599; vat = 'incl' })),'-Apply')
$id2 = [int](One "SELECT MAX(InvoiceID) FROM tblBizInvoice WHERE InvoiceTypeID=1 AND IsProduced=False")
$r = (Q "SELECT * FROM tblBizInvoice WHERE InvoiceID=$id2").Rows[0]
T '599 incl VAT = 507.63 + 91.37, number -9' (([double]$r.CostWh -eq 507.63) -and ([double]$r.TotalIva -eq 91.37) -and ([double]$r.TotalSub -eq 599) -and ([int]$r.InvoiceNum -eq -9))

# 5 tax invoice / receipt draft: payments must equal total
$items = B64 @(@{ desc = 'fee'; price = 100 })
$o = Run 'NewTaxReceiptDraft' @('-Case',$Case,'-ItemsB64',$items,'-PaymentsB64',(B64 @(@{ type = 'cash'; amount = 100 })),'-Apply')
T 'tax receipt draft refused when payments differ from total' (($o -match '\[ERROR\].*must equal') -and ([int](One 'SELECT COUNT(*) FROM tblBizInvoice WHERE InvoiceTypeID=3 AND IsProduced=False') -eq 2))
$o = Run 'NewTaxReceiptDraft' @('-Case',$Case,'-ItemsB64',$items,'-PaymentsB64',(B64 @(@{ type = 'cash'; amount = 60 },@{ type = 'transfer'; amount = 58; date = '2026-11-23' })),'-Apply')
$id3 = [int](One "SELECT MAX(InvoiceID) FROM tblBizInvoice WHERE InvoiceTypeID=3 AND IsProduced=False")
$r = (Q "SELECT * FROM tblBizInvoice WHERE InvoiceID=$id3").Rows[0]
$pp = (Q "SELECT * FROM tblBizPayments WHERE InvoiceID=$id3 ORDER BY PayID").Rows
T 'tax receipt draft: TotalPay 118 and two payment rows (cash 60, transfer 58)' (($o -match '-> OK') -and ([double]$r.TotalPay -eq 118) -and ($pp.Count -eq 2) -and ([int]$pp[0].PayType -eq 1) -and ([int]$pp[1].PayType -eq 6) -and ([int]$pp[0].InOutFlag -eq 1) -and ([double]$pp[0].TotalPay -eq 60))
T 'tax receipt draft: still no journal rows and no signed file row' (([int](One "SELECT COUNT(*) FROM tblBizFinanceJournal WHERE HeshbonitID=$id3 OR RefInvoiceID=$id3") -eq 0) -and ([int](One "SELECT COUNT(*) FROM tblBizInvoiceDigital WHERE InvoiceID=$id3") -eq 0))

# 6 receipt draft (type 4): amounts 0, TotalPay only
$o = Run 'NewReceiptDraft' @('-Case',$Case,'-PaymentsB64',(B64 @(@{ type = 'check'; amount = 500; num = '77'; bank = 12; snif = '620'; account = '1234'; date = '2026-12-01' })),'-Apply')
$id4 = [int](One "SELECT MAX(InvoiceID) FROM tblBizInvoice WHERE InvoiceTypeID=4 AND IsProduced=False")
$r = (Q "SELECT * FROM tblBizInvoice WHERE InvoiceID=$id4").Rows[0]; $p = (Q "SELECT * FROM tblBizPayments WHERE InvoiceID=$id4").Rows[0]
T 'receipt draft: amounts 0, TotalPay 500, check fields stored' (($o -match '-> OK') -and ([double]$r.TotalSub -eq 0) -and ([double]$r.TotalPay -eq 500) -and ([int]$p.PayType -eq 0) -and ("$($p.CheckNum)" -eq '77') -and ([int]$p.CheckBank -eq 12) -and ("$($p.CheckSnif)" -eq '620') -and ("$($p.CheckBankNum)" -eq '1234'))

# 7 deposit receipt draft
$o = Run 'NewDepositReceiptDraft' @('-Case',$Case,'-PaymentsB64',(B64 @(@{ type = 'transfer'; amount = 1000 })),'-Notes','deposit test','-Apply')
$id5 = [int](One "SELECT MAX(InvoiceID) FROM tblBizInvoice WHERE InvoiceTypeID=13 AND IsProduced=False")
$r = (Q "SELECT * FROM tblBizInvoice WHERE InvoiceID=$id5").Rows[0]
T 'deposit receipt draft: IsDep, IvaDep = TotalIvaExempled = TotalSub = TotalPay = 1000, no VAT' (($o -match '-> OK') -and [bool]$r.IsDep -and ([double]$r.IvaDep -eq 1000) -and ([double]$r.TotalIvaExempled -eq 1000) -and ([double]$r.TotalSub -eq 1000) -and ([double]$r.TotalPay -eq 1000) -and ([double]$r.TotalIva -eq 0) -and ("$($r.InvoiceNotes)" -eq 'deposit test'))

# 8 credit draft
$o = Run 'NewCreditDraft' @('-Id',501,'-Apply')
$id6 = [int](One 'SELECT MAX(InvoiceID) FROM tblBizInvoice WHERE InvoiceTypeID=2 AND IsProduced=False')
$r = (Q "SELECT * FROM tblBizInvoice WHERE InvoiceID=$id6").Rows[0]
T 'credit draft for tax receipt 501: parent link, same amounts, no payments, number 0 like Legal, input time of the original' (($o -match '-> OK') -and ([int]$r.InvoiceParentID -eq 501) -and ([double]$r.TotalSub -eq 118) -and ([double]$r.TotalPay -eq 0) -and ([int]$r.InvoiceNum -eq 0) -and ($r.InputDate -eq (One 'SELECT InputDate FROM tblBizInvoice WHERE InvoiceID=501')))
T 'credit draft for a tax invoice/receipt marks the original payment rows deleted (as Legal does on save), the original document itself is untouched' (([int](One 'SELECT COUNT(*) FROM tblBizPayments WHERE InvoiceID=501 AND PayIsDeleted=False') -eq 0) -and (-not [bool](One 'SELECT IsDeleted FROM tblBizInvoice WHERE InvoiceID=501')))
$o = Run 'DeleteDraft' @('-Id',$id6,'-Apply')
T 'DeleteDraft refuses a credit draft (Legal restores the payments of the original)' ($o -match '\[ERROR\].*credit draft')
$o = Run 'NewCreditDraft' @('-Id',501,'-Apply')
T 'second credit for the same document refused' ($o -match '\[ERROR\].*already exists')
$o = Run 'NewCreditDraft' @('-Id',495,'-Apply')
T 'credit for an already cancelled document refused' ($o -match '\[ERROR\].*already cancelled')

# 9 DeleteDraft
$n0 = [int](One 'SELECT COUNT(*) FROM tblBizInvoice')
$o = Run 'DeleteDraft' @('-Id',$id3,'-Apply')
T 'DeleteDraft removes the draft and its 2 payment rows' (($o -match '\[DONE\]') -and ([int](One "SELECT COUNT(*) FROM tblBizInvoice WHERE InvoiceID=$id3") -eq 0) -and ([int](One "SELECT COUNT(*) FROM tblBizPayments WHERE InvoiceID=$id3") -eq 0) -and ([int](One 'SELECT COUNT(*) FROM tblBizInvoice') -eq ($n0 - 1)))
$o = Run 'DeleteDraft' @('-Id',501,'-Apply')
T 'DeleteDraft refuses a produced document' ($o -match '\[ERROR\].*produced')
$o = Run 'DeleteDraft' @('-Id',85,'-Apply')
T 'DeleteDraft refuses a draft the tool did not create (Legal draft 85)' (($o -match '\[ERROR\].*not created by this tool') -and ([int](One 'SELECT COUNT(*) FROM tblBizInvoice WHERE InvoiceID=85') -eq 1))

# 10 deal account
$slips0 = [int](One 'SELECT COUNT(*) FROM tblBizBillSlip'); $acts0 = [int](One 'SELECT COUNT(*) FROM tblCaseAct')
$o = Run 'NewDealInvoice' @('-Case',$Case,'-ItemsB64',(B64 @(@{ desc = 'meeting'; qty = 2; price = 50 },@{ desc = 'fee'; price = 100 })),'-Apply')
$sid = [int](One 'SELECT MAX(SlipID) FROM tblBizBillSlip')
$s = (Q "SELECT * FROM tblBizBillSlip WHERE SlipID=$sid").Rows[0]
$ac = (Q "SELECT * FROM tblCaseAct WHERE BillSlipID=$sid ORDER BY ActID").Rows
T 'deal account: sum 200 + VAT 36 = 236, slip number = max + 1' (($o -match '-> OK') -and ([double]$s.SlipSum -eq 200) -and ([double]$s.SlipIVA -eq 36) -and ([double]$s.SlipTotal -eq 236) -and ([double]$s.SlipTotalWH_BeforeIVA -eq 200) -and ([int]$s.SlipNum -eq 2) -and (-not [bool]$s.IsDeleted) -and ([int]$s.InvoiceID -eq 0))
T 'deal account: 2 charge acts (kind 30) linked to the slip with line amounts' (($ac.Count -eq 2) -and ([int]$ac[0].ActKindID -eq 30) -and ([double]$ac[0].BillCost -eq 100) -and ([double]$ac[0].BillSum -eq 118) -and ([double]$ac[0].BillUnits -eq 2) -and ([double]$ac[1].BillCost -eq 100) -and ([int]$ac[0].BillFlagPayedSlip -eq 2) -and ([int]$ac[0].CaseID -eq $Case) -and ([int]$ac[0].ActProcFlag -eq 7))
T 'deal account: 3 coin rows (shekel 1, USD, EUR) like Legal' (([int](One "SELECT COUNT(*) FROM tblBizBillSlipCoins WHERE SlipId=$sid") -eq 3) -and ([double](One "SELECT CoinValue FROM tblBizBillSlipCoins WHERE SlipId=$sid AND CoinID=1") -eq 1))
T 'deal account: no invoice, payment or journal rows created' (([int](One 'SELECT COUNT(*) FROM tblBizInvoice') -eq ($n0 - 1)) -and ([int](One 'SELECT COUNT(*) FROM tblBizFinanceJournal WHERE FinJournalID>780') -eq 0))

# 11 refusals
$o = & (Join-Path $env:WINDIR 'SysWOW64\WindowsPowerShell\v1.0\powershell.exe') -NoProfile -File $tool -Action NextDraftNumber -DbPath 'C:\Timin\MasTmd.mdb' 2>&1 | Out-String
T 'the live database path is refused' ($o -match 'never opens the live database')
$o = Run 'NewTaxInvoiceDraft' @('-Case',999999,'-ItemsB64',(B64 @(@{ desc = 'x'; price = 100 })),'-Apply')
T 'unknown case refused' ($o -match '\[ERROR\].*not found')
$o = Run 'NewTaxInvoiceDraft' @('-Case',$Case,'-ItemsB64',(B64 @(@{ desc = 'x'; price = 100; product = 3 })),'-Apply')
T 'unsupported product refused' ($o -match '\[ERROR\].*not supported')
$o = Run 'NewDealInvoice' @('-Case',$Case,'-ItemsB64',(B64 @(@{ kind = 'deposit'; amount = 100 })),'-Apply')
T 'a deposit line in a deal account is refused (nothing written)' (($o -match '\[ERROR\]') -and ([int](One 'SELECT COUNT(*) FROM tblBizBillSlip') -eq ($slips0 + 1)))

# 11b linking a tax invoice to a receipt payment (calibrated on invoice 503 / receipt 502: three link fields)
function Exec($sql) { $cn = New-Object System.Data.OleDb.OleDbConnection("Provider=Microsoft.Jet.OLEDB.4.0;Data Source=$db;Jet OLEDB:Database Password=laroche"); $cn.Open(); try { $c = $cn.CreateCommand(); $c.CommandText = $sql; [void]$c.ExecuteNonQuery() } finally { $cn.Close() } }
function MakeReceipt($amount) {
  $o = Run 'NewReceiptDraft' @('-Case',$Case,'-PaymentsB64',(B64 @(@{ type = 'cash'; amount = $amount })),'-Apply')
  $rid = [int](One "SELECT MAX(InvoiceID) FROM tblBizInvoice WHERE InvoiceTypeID=4")
  Exec "UPDATE tblBizInvoice SET IsProduced=True, InvoiceNum=900 WHERE InvoiceID=$rid"
  $rid
}
$rcDraftId = 0
$o = Run 'NewReceiptDraft' @('-Case',$Case,'-PaymentsB64',(B64 @(@{ type = 'cash'; amount = 118 })),'-Apply'); $rcDraftId = [int](One "SELECT MAX(InvoiceID) FROM tblBizInvoice WHERE InvoiceTypeID=4")
$o = Run 'NewTaxInvoiceDraft' @('-Case',$Case,'-ItemsB64',(B64 @(@{ desc = 'fee'; price = 100 })),'-Receipt',$rcDraftId,'-Apply')
T 'from_receipt refused when the receipt is still a draft' ($o -match '\[ERROR\].*not produced')
Exec "DELETE FROM tblBizPayments WHERE InvoiceID=$rcDraftId"; Exec "DELETE FROM tblBizInvoice WHERE InvoiceID=$rcDraftId"
$rc1 = MakeReceipt 118
$pay1 = [int](One "SELECT PayID FROM tblBizPayments WHERE InvoiceID=$rc1")
$o = Run 'NewTaxInvoiceDraft' @('-Case',$Case,'-ItemsB64',(B64 @(@{ desc = 'fee'; price = 100 })),'-Receipt',$rc1,'-Apply')
$inv1 = [int](One "SELECT MAX(InvoiceID) FROM tblBizInvoice WHERE InvoiceTypeID=1")
T 'from_receipt: draft created already linked (parent receipt, parent payment, payment.ParentPayID = invoice), TotalPay 0' (($o -match '\[VERIFY\].*-> OK') -and ([int](One "SELECT InvoiceParentID FROM tblBizInvoice WHERE InvoiceID=$inv1") -eq $rc1) -and ([int](One "SELECT InvoiceParentPayID FROM tblBizInvoice WHERE InvoiceID=$inv1") -eq $pay1) -and ([int](One "SELECT ParentPayID FROM tblBizPayments WHERE PayID=$pay1") -eq $inv1) -and ([double](One "SELECT TotalPay FROM tblBizInvoice WHERE InvoiceID=$inv1") -eq 0))
$o = Run 'NewTaxInvoiceDraft' @('-Case',$Case,'-ItemsB64',(B64 @(@{ desc = 'fee'; price = 100 })),'-Receipt',$rc1,'-Apply')
T 'from_receipt: a payment that is already linked is refused' ($o -match '\[ERROR\].*already linked')
$rc2 = MakeReceipt 50
$o = Run 'NewTaxInvoiceDraft' @('-Case',$Case,'-ItemsB64',(B64 @(@{ desc = 'fee'; price = 100 })),'-Receipt',$rc2,'-Apply')
T 'from_receipt: a payment that differs from the invoice total is refused' ($o -match '\[ERROR\].*must equal')
$rc3 = MakeReceipt 118
$o = Run 'NewTaxInvoiceDraft' @('-Case',$Case,'-ItemsB64',(B64 @(@{ desc = 'fee'; price = 100 })),'-Apply'); $inv3 = [int](One "SELECT MAX(InvoiceID) FROM tblBizInvoice WHERE InvoiceTypeID=1")
$o = Run 'LinkReceipt' @('-Id',$inv3,'-Receipt',$rc3,'-Apply')
T 'LinkReceipt refuses a draft invoice' ($o -match '\[ERROR\].*draft')
Exec "UPDATE tblBizInvoice SET IsProduced=True, InvoiceNum=901 WHERE InvoiceID=$inv3"
$pay3 = [int](One "SELECT PayID FROM tblBizPayments WHERE InvoiceID=$rc3")
$o = Run 'LinkReceipt' @('-Id',$inv3,'-Receipt',$rc3,'-Apply')
T 'LinkReceipt links a produced invoice to the receipt payment (three fields) and verifies' (($o -match '\[VERIFY\].*-> OK') -and ([int](One "SELECT InvoiceParentID FROM tblBizInvoice WHERE InvoiceID=$inv3") -eq $rc3) -and ([int](One "SELECT InvoiceParentPayID FROM tblBizInvoice WHERE InvoiceID=$inv3") -eq $pay3) -and ([int](One "SELECT ParentPayID FROM tblBizPayments WHERE PayID=$pay3") -eq $inv3))
T 'LinkReceipt leaves amounts and journal alone' (([double](One "SELECT TotalSub FROM tblBizInvoice WHERE InvoiceID=$inv3") -eq 118) -and ([double](One "SELECT TotalPay FROM tblBizInvoice WHERE InvoiceID=$inv3") -eq 0) -and ([int](One "SELECT COUNT(*) FROM tblBizFinanceJournal WHERE HeshbonitID=$inv3") -eq 0))
T 'from_receipt: the receipt payment is flagged HideInAlert and the invoice carries the "for payment ... from receipt N" note like Legal' (([bool](One "SELECT HideInAlert FROM tblBizPayments WHERE PayID=$pay1")) -and ([string](One "SELECT InvoiceNotes FROM tblBizInvoice WHERE InvoiceID=$inv1") -like '*900*'))
T 'LinkReceipt flags the payment HideInAlert' ([bool](One "SELECT HideInAlert FROM tblBizPayments WHERE PayID=$pay3"))
Exec "UPDATE tblBizPayments SET HideInAlert=False WHERE PayID=$pay3"
$o = Run 'LinkReceipt' @('-Id',$inv3,'-Receipt',$rc3,'-Apply')
T 'LinkReceipt on an existing link (made without the flag) only sets the alert flag' (($o -match '\[VERIFY\].*-> OK') -and ([bool](One "SELECT HideInAlert FROM tblBizPayments WHERE PayID=$pay3")))
$o = Run 'LinkReceipt' @('-Id',$inv3,'-Receipt',$rc3,'-Apply')
T 'LinkReceipt twice is refused' ($o -match '\[ERROR\].*already linked')

# 11c temporary receipt (type 5) with a check
$o = Run 'NewReceiptDraft' @('-Case',$Case,'-PaymentsB64',(B64 @(@{ type = 'check'; amount = 100; num = '1234'; bank = 12; snif = '620'; account = '12345678'; date = '2026-12-15' })),'-Temporary','-Apply')
$idT = [int](One "SELECT MAX(InvoiceID) FROM tblBizInvoice WHERE InvoiceTypeID=5")
T 'temporary receipt draft: type 5, amounts 0, TotalPay 100, one check payment row, no journal' (($o -match '\[VERIFY\].*-> OK') -and ([double](One "SELECT TotalSub FROM tblBizInvoice WHERE InvoiceID=$idT") -eq 0) -and ([double](One "SELECT TotalPay FROM tblBizInvoice WHERE InvoiceID=$idT") -eq 100) -and ([int](One "SELECT PayType FROM tblBizPayments WHERE InvoiceID=$idT") -eq 0) -and ([string](One "SELECT CheckNum FROM tblBizPayments WHERE InvoiceID=$idT") -eq '1234') -and ([int](One "SELECT COUNT(*) FROM tblBizFinanceJournal WHERE RefInvoiceID=$idT") -eq 0))

# 12 the read-only accounting reports still run on the written copy and see the drafts
$ps = Join-Path $env:WINDIR 'SysWOW64\WindowsPowerShell\v1.0\powershell.exe'
$rep = & $ps -NoProfile -File (Join-Path $root 'tools\Invoke-MasTmdAcc.ps1') -Action AccReport -Report control -Db $db 2>&1 | Out-String
T 'control report runs on the written copy; produced count and draft count agree with SQL' (($rep -match 'drafts \(PowerShell\) vs SQL.*MATCH') -and ($rep -match 'produced docs \(PowerShell\) vs SQL.*MATCH'))
# 13 NewExpense: release of deposit money = act kind 29 + outgoing payment + journal row 3 (calibrated on five real expenses)
$om = (Q "SELECT TOP 1 y.FinBookYear AS yr, m.FinBookMonth AS mo FROM tblBizFinanceBookMonth m INNER JOIN tblBizFinanceBookYear y ON m.FinBookYearID=y.FinBookYearID WHERE m.FinBookCloseFlag=False ORDER BY y.FinBookYear DESC, m.FinBookMonth DESC").Rows
if ($om.Count -eq 0) { Write-Host '[SKIP] NewExpense tests: the scratch copy has no open accounting month' }
else {
  $expDate = ('{0}-{1:00}-15' -f [int]$om[0].yr, [int]$om[0].mo)
  $c0 = @([int](One 'SELECT COUNT(*) FROM tblCaseAct'), [int](One 'SELECT COUNT(*) FROM tblBizPayments'), [int](One 'SELECT COUNT(*) FROM tblBizFinanceJournal'))
  $o = Run 'NewExpense' @('-Case',$Case,'-Amount','1234.50','-Date',$expDate,'-Notes','expense test','-Kupa',8)
  $c1 = @([int](One 'SELECT COUNT(*) FROM tblCaseAct'), [int](One 'SELECT COUNT(*) FROM tblBizPayments'), [int](One 'SELECT COUNT(*) FROM tblBizFinanceJournal'))
  T 'NewExpense dry-run: [PLAN] for the three tables, nothing written' (($o -match '\[PLAN\] INSERT tblCaseAct') -and ($o -match '\[PLAN\] INSERT tblBizPayments') -and ($o -match '\[PLAN\] INSERT tblBizFinanceJournal') -and (($c0 -join ',') -eq ($c1 -join ','))) $o
  $o = Run 'NewExpense' @('-Case',$Case,'-Amount','1234.50','-Date',$expDate,'-Notes','expense test','-Kupa',8,'-Apply')
  $c2 = @([int](One 'SELECT COUNT(*) FROM tblCaseAct'), [int](One 'SELECT COUNT(*) FROM tblBizPayments'), [int](One 'SELECT COUNT(*) FROM tblBizFinanceJournal'))
  T 'NewExpense applied: one row in each of the three tables and the post-write verification passes' (($o -match '\[VERIFY\].*-> OK') -and ($c2[0] -eq $c0[0] + 1) -and ($c2[1] -eq $c0[1] + 1) -and ($c2[2] -eq $c0[2] + 1)) $o
  $ea = [int](One "SELECT MAX(ActID) FROM tblCaseAct WHERE ActKindID=29")
  T 'NewExpense: the same amount in act, payment (out, InvoiceID 0, Kupa 8) and journal row 3 (customer in H, card 1 in Z, deposit column)' (([double](One "SELECT BillSum FROM tblCaseAct WHERE ActID=$ea") -eq 1234.5) -and ([double](One "SELECT TotalPay FROM tblBizPayments WHERE ActID=$ea AND InOutFlag=-1 AND InvoiceID=0 AND KupaID=8") -eq 1234.5) -and ([double](One "SELECT AmountTOTAL_DEPOSIT FROM tblBizFinanceJournal WHERE ActID=$ea AND RowTypeID=3 AND ZcardID=1") -eq 1234.5) -and ((One "SELECT JournamNotes FROM tblBizFinanceJournal WHERE ActID=$ea") -match "$ea"))
  $o = Run 'NewExpense' @('-Case',$Case,'-Amount','-5','-Date',$expDate)
  T 'NewExpense: a negative amount is refused' ($o -match '\[ERROR\].*positive')
  $o = Run 'NewExpense' @('-Case',$Case,'-Amount','100','-Date',$expDate,'-Kupa',8,'-PaymentsB64',(B64 @(@{ type = 'transfer'; amount = 99 })))
  T 'NewExpense: a payment amount that differs from the expense is refused' ($o -match '\[ERROR\].*must equal')
  $cm = (Q "SELECT TOP 1 y.FinBookYear AS yr, m.FinBookMonth AS mo FROM tblBizFinanceBookMonth m INNER JOIN tblBizFinanceBookYear y ON m.FinBookYearID=y.FinBookYearID WHERE m.FinBookCloseFlag=True ORDER BY y.FinBookYear DESC, m.FinBookMonth DESC").Rows
  if ($cm.Count) { $o = Run 'NewExpense' @('-Case',$Case,'-Amount','100','-Kupa',8,'-Date',('{0}-{1:00}-10' -f [int]$cm[0].yr, [int]$cm[0].mo)); T 'NewExpense: a date in a closed accounting month is refused' ($o -match '\[ERROR\].*closed') } else { Write-Host '[SKIP] no closed month in the scratch copy' }
}

Write-Host ("`n{0} passed, {1} failed" -f $script:Pass,$script:Fail)
if ($script:Fail -gt 0) { exit 1 }
