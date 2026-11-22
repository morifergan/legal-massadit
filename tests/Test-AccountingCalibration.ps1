<#
  Tests that the accounting reports understand what the 22.11.2026 calibration found in Legal.
  Runs on work\MasTmd-acc-cal-base.mdb (read only) and, for the deal-account report, on a scratch copy written by Invoke-MasTmdAccWrite.ps1.
  Run: & "$env:WINDIR\SysWOW64\WindowsPowerShell\v1.0\powershell.exe" -NoProfile -File tests\Test-AccountingCalibration.ps1
#>
$ErrorActionPreference = 'Stop'
if ([Environment]::Is64BitProcess) { & (Join-Path $env:WINDIR 'SysWOW64\WindowsPowerShell\v1.0\powershell.exe') -NoProfile -File $PSCommandPath; exit $LASTEXITCODE }
[Console]::OutputEncoding = [Text.Encoding]::UTF8
$root = Split-Path -Parent $PSScriptRoot
$mod = Join-Path $root 'tools\Invoke-MasTmdAcc.ps1'
$wr = Join-Path $root 'tools\Invoke-MasTmdAccWrite.ps1'
$cal = Join-Path $root 'work\MasTmd-acc-cal-base.mdb'
$ps = Join-Path $env:WINDIR 'SysWOW64\WindowsPowerShell\v1.0\powershell.exe'
$script:Pass = 0; $script:Fail = 0
function T($name,[bool]$ok,$detail='') { if ($ok) { $script:Pass++; Write-Host "[PASS] $name" } else { $script:Fail++; Write-Host "[FAIL] $name  $detail" } }
function Rep($db,$report,$extra=@()) { $a = @('-NoProfile','-File',$mod,'-Action','AccReport','-Report',$report,'-Format','json','-Db',$db) + $extra; (& $ps @a 2>&1 | Out-String) | ConvertFrom-Json }
function Sec($o,$name) { @($o.sections | Where-Object { $_.name -eq $name })[0] }
function Sql($db,$sql) { $cn = New-Object System.Data.OleDb.OleDbConnection("Provider=Microsoft.Jet.OLEDB.4.0;Data Source=$db;Mode=Read;Jet OLEDB:Database Password=laroche"); $cn.Open(); try { $c = $cn.CreateCommand(); $c.CommandText = $sql; $c.ExecuteScalar() } finally { $cn.Close() } }
function AllMatch($o) { -not (@($o.checks | Where-Object { -not $_.match })).Count }
function Heb($codes) { -join ($codes | ForEach-Object { [char]$_ }) }

# ---- debtors
$d = Rep $cal 'debtors'
$rows = @((Sec $d 'open').rows)
$ids = @($rows | ForEach-Object { [int]$_.id })
T 'debtors: cancelled tax invoice 7 (id 495, cancelled by credit 6) is not a debt' ($ids -notcontains 495)
T 'debtors: tax invoice 8 (id 503, produced from receipt 3) is closed by that receipt' ($ids -notcontains 503)
$dep = @($rows | Where-Object { [int]$_.id -eq 509 })
T 'debtors: unpaid deposit tax invoice 9 (id 509) is an open debt marked as a deposit demand' (($dep.Count -eq 1) -and ([double]$dep[0].open -eq 2000) -and ("$($dep[0].note)" -match (Heb 0x05E4,0x05E7,0x05D3,0x05D5,0x05DF)))
T 'debtors: all cross-checks match on the calibration copy' (AllMatch $d)
T 'debtors: deal accounts section exists and is empty (slip 2 became invoice 7, slips 3-5 are deleted)' (((Sec $d 'dealAccounts') -ne $null) -and (@((Sec $d 'dealAccounts').rows).Count -eq 0))

# ---- income / VAT: the deposit line is trust money, not income
$inc = Rep $cal 'income' @('-By','year','-AsIssued')
$y26 = @((Sec $inc 'income').rows | Where-Object { "$($_.key)" -eq '2026' })[0]
$sqlGross = [double](Sql $cal "SELECT SUM(IIf(InvoiceTypeID=2,-1,1)*(TotalSub-IIf(IsDep=True,TotalIvaExempled,0))) FROM tblBizInvoice WHERE InvoiceTypeID IN (1,2,3) AND IsProduced=True AND InvoiceDate>=#2026-01-01# AND InvoiceDate<#2027-01-01#")
T 'income 2026 (as issued) equals SQL gross minus the deposit line of deposit documents' ([math]::Abs([double]$y26.gross - $sqlGross) -lt 0.01) "report=$($y26.gross) sql=$sqlGross"
T 'income: cross-checks match (journal as issued, deposit part taken out)' (AllMatch $inc)
$vat = Rep $cal 'vat'
T 'VAT report: cross-checks match' (AllMatch $vat)
$exemptKey = Heb 0x05E2,0x05E1,0x05E7,0x05D0,0x05D5,0x05EA,0x20,0x05E4,0x05D8,0x05D5,0x05E8,0x05D5,0x05EA
$vexempt = [double]($vat.summary.PSObject.Properties | Where-Object { $_.Name -eq $exemptKey }).Value
$sqlEx = [double](Sql $cal "SELECT SUM(IIf(InvoiceTypeID=2,-1,1)*(TotalIvaExempled-IIf(IsDep=True,TotalIvaExempled,0))) FROM tblBizInvoice WHERE InvoiceTypeID IN (1,2,3) AND IsProduced=True")
T 'VAT report: deposit lines are not counted as exempt sales' ([math]::Abs($vexempt - $sqlEx) -lt 0.01) "report=$vexempt sql=$sqlEx"

# ---- trust
$tr = Rep $cal 'trust'
$c514 = @((Sec $tr 'trust').rows | Where-Object { [int]$_.caseId -eq 514 })[0]
$sqlIn = [double](Sql $cal "SELECT SUM(IIf(InvoiceTypeID=13,TotalSub,TotalIvaExempled)) FROM tblBizInvoice WHERE CaseID=514 AND IsProduced=True AND IsDeleted=False AND (InvoiceTypeID=13 OR (InvoiceTypeID=3 AND IsDep=True))")
T 'trust: test case deposit in = deposit receipt (13) + deposit line of tax invoice/receipt (3), not the unpaid deposit invoice' (([double]$c514.depositIn -eq $sqlIn) -and ($sqlIn -eq 2100)) "report=$($c514.depositIn) sql=$sqlIn"
T 'trust: releases out = 1000+100+100, fee from deposit = receipt paid from deposit 1062' (([double]$c514.paidOut -eq 1200) -and ([double]$c514.feeFromDeposit -eq 1062))
$dc = @($tr.checks | Where-Object { $_.name -like 'deposits in*' })
T 'trust: deposits in match the journal (RowType 9 + RowType 2 of deposit documents)' (($dc.Count -eq 1) -and $dc[0].match)

# ---- control
$ct = Rep $cal 'control'
$iss = @((Sec $ct 'issues').rows)
T 'control: receipt (type 4) journalled with amount 0 (id 11) is no longer a finding' (@($iss | Where-Object { [int]$_.id -eq 11 }).Count -eq 0)
$edited = @($iss | Where-Object { "$($_.ref)" -eq 'PayID 502' })
T 'control: the edited release (journal 120, payment 100) is reported with its journal amount' (($edited.Count -eq 1) -and ("$($edited[0].detail)" -match '120') -and ("$($edited[0].category)" -match (Heb 0x05E9,0x05D5,0x05E0,0x05D4)))
$zero = @($iss | Where-Object { "$($_.category)" -match (Heb 0x05D1,0x05E1,0x05DB,0x05D5,0x05DD,0x20,0x30) })
T 'control: releases journalled with 0 are a separate category (about 20 known cases)' ($zero.Count -ge 19) "count=$($zero.Count)"
T 'control: cancelled invoice 7 (id 495) is listed as cancelled by credit 6' (@($iss | Where-Object { [int]$_.id -eq 495 -and "$($_.detail)" -match '6' }).Count -eq 1)
T 'control: cross-checks match' (AllMatch $ct)

# ---- journal
$jr = Rep $cal 'journal'
T 'journal: cross-checks match (RowType 1 incl. deposit documents, RowType 9)' (AllMatch $jr)

# ---- case account and fees-by-case (regression: the deposit line of deposit documents is not a fee, but it is in the journal totals)
$ac = (& $ps -NoProfile -File $mod -Action AccCase -Case 514 -Format json -Db $cal 2>&1 | Out-String) | ConvertFrom-Json
T 'AccCase 514: cross-checks match (fees incl. the deposit line, deposit in = type 13 + deposit line of type 3)' ((@($ac.checks).Count -eq 2) -and (AllMatch $ac)) (($ac.checks | ForEach-Object { "$($_.a) vs $($_.b)" }) -join '; ')
$mvRows = @((Sec $ac 'trust').rows)
$mvIn = 0.0; $mvOut = 0.0; foreach ($m in $mvRows) { $mvIn += [double]$m.inAmt; $mvOut += [double]$m.outAmt }
T 'AccCase 514: the deposit movements include the deposit line of the tax invoice/receipt (in = 2,100) and their last balance is in - out' (($mvRows.Count -ge 5) -and ([math]::Abs($mvIn - 2100) -lt 0.01) -and ([math]::Abs([double]$mvRows[-1].balance - ($mvIn - $mvOut)) -lt 0.01)) "in=$mvIn out=$mvOut last=$($mvRows[-1].balance)"
$fcs = Rep $cal 'fees-by-case'
T 'fees-by-case: cross-checks match' (AllMatch $fcs)
# ---- deal accounts on a scratch copy written by the write tool
$scr = Join-Path $root 'work\scratch\cal-reports.mdb'; if (-not (Test-Path (Split-Path $scr))) { New-Item -ItemType Directory (Split-Path $scr) | Out-Null }
Copy-Item -LiteralPath $cal -Destination $scr -Force
$items = [Convert]::ToBase64String([Text.Encoding]::UTF8.GetBytes('[{"desc":"a","qty":2,"price":50},{"desc":"b","price":100}]'))
$w = & $ps -NoProfile -File $wr -Action NewDealInvoice -Case 514 -ItemsB64 $items -DbPath $scr -Apply 2>&1 | Out-String
T 'write tool created a deal account on the scratch copy' ($w -match '-> OK')
$d2 = Rep $scr 'debtors'
$sl = @((Sec $d2 'dealAccounts').rows)
$totKey = Heb 0x05E1,0x05D4,0x22,0x05DB,0x20,0x05E4,0x05EA,0x05D5,0x05D7
T 'debtors: an open deal account (236) is listed in its own section and is not added to the debts total' (($sl.Count -eq 1) -and ([double]$sl[0].open -eq 236) -and ([double]($d2.summary.PSObject.Properties | Where-Object { $_.Name -eq $totKey }).Value -eq 12692))
T 'debtors: deal account count matches SQL' (AllMatch $d2)
# ---- a tax invoice/receipt credited by Legal's credit route (the original stays "produced", its payment rows are marked deleted, nothing is cancelled)
$cr = Join-Path $root 'work\scratch\cal-credited.mdb'; Copy-Item -LiteralPath $cal -Destination $cr -Force
$w2 = & $ps -NoProfile -File $wr -Action NewCreditDraft -Id 501 -DbPath $cr -Apply 2>&1 | Out-String
$cn = New-Object System.Data.OleDb.OleDbConnection("Provider=Microsoft.Jet.OLEDB.4.0;Data Source=$cr;Mode=Share Deny None;Jet OLEDB:Database Password=laroche"); $cn.Open()
try { $c = $cn.CreateCommand(); $c.CommandText = "UPDATE tblBizInvoice SET IsProduced=True, IsDigital=True, InvoiceNum=99 WHERE InvoiceTypeID=2 AND InvoiceParentID=501 AND IsProduced=False"; [void]$c.ExecuteNonQuery() } finally { $cn.Close() }
$d3 = Rep $cr 'debtors'
$ids3 = @((Sec $d3 'open').rows | ForEach-Object { [int]$_.id })
T 'debtors: a tax invoice/receipt credited by the credit route is not a (negative) debt' (($ids3 -notcontains 501) -and (AllMatch $d3)) ($d3.checks | Where-Object { -not $_.match } | ForEach-Object { "$($_.name): $($_.a) vs $($_.b)" })
$ct3 = Rep $cr 'control'
T 'control: a credited tax invoice/receipt whose payment rows were deleted is not reported as "produced without payment"' (@((Sec $ct3 'issues').rows | Where-Object { [int]$_.id -eq 501 -and "$($_.category)" -match (Heb 0x05D1,0x05DC,0x05D9,0x20,0x05EA,0x05E9,0x05DC,0x05D5,0x05DD) }).Count -eq 0)
$cf3 = Rep $cr 'cashflow'
T 'cashflow: the TotalPay versus payment rows check counts the refunded payment of a credited document' (@($cf3.checks | Where-Object { $_.name -like 'receipt documents in period*' -and $_.match }).Count -eq 1 -or (@($cf3.checks | Where-Object { $_.name -like 'receipt documents in period*' })[0].diff -eq 480))
Remove-Item "$root\work\acc-write-log.jsonl" -ErrorAction SilentlyContinue
Write-Host ("`n{0} passed, {1} failed" -f $script:Pass,$script:Fail)
if ($script:Fail -gt 0) { exit 1 }
