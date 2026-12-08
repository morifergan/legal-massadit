<#
  Accounting WRITE tool for MasTmd.mdb (DEV): creates DRAFT accounting documents exactly like Legal saves them,
  and the deal account (charges + billing slip). Dry-run by default; add -Apply to write.
  The produced / signed document is ALWAYS made in Legal itself (signature, number, tax allocation number, journal rows).

  Actions
    NewDealInvoice          -Case <id> -Items <json>                      deal account (tblBizBillSlip + tblBizBillSlipCoins) + one charge act (kind 30) per item
    NewTaxInvoiceDraft      -Case <id> -Items <json>                      draft tax invoice (type 1), open debt (TotalPay = 0)
    NewTaxReceiptDraft      -Case <id> -Items <json> -Payments <json>     draft tax invoice / receipt (type 3), payments must equal the total
    NewReceiptDraft         -Case <id> -Payments <json> [-Temporary]      draft receipt (type 4; -Temporary = temporary receipt, type 5), amounts 0, TotalPay = payments
    NewDepositReceiptDraft  -Case <id> -Payments <json>                   draft deposit receipt (type 13, IsDep, VAT exempt)
    NewCreditDraft          -Id <produced invoice id>                     draft credit invoice (type 2) for a produced document (full amount)
    DeleteDraft             -Id <draft id>                                deletes a draft created by this tool (never a produced document)
    LinkReceipt             -Id <produced tax invoice> -Receipt <produced receipt> [-PayId n]   link only (InvoiceParentID, InvoiceParentPayID, payment.ParentPayID)
    NextDraftNumber                                                       the next negative draft number
    NewExpense              -Case <id> -Amount <n> [-Date] [-Notes <title>] [-Payments <one payment>] [-To <payee>] [-Kupa <id>]   release of deposit money (act kind 29 + outgoing payment + journal row 3), written like Legal's own screen

  Items   : [{"desc":"text","qty":1,"price":100,"vat":"excl|incl","product":8}]   fees only; a deposit line is {"kind":"deposit","amount":500}
  Payments: [{"type":"cash|transfer|check|credit|standing|postdated|deposit|barter|app|<PayType id>","amount":118,"date":"yyyy-MM-dd","bank":12,"snif":"620","account":"123","num":"1"}]
  The tool never touches the live database: -Db defaults to work\MasTmd-acc-cal.mdb and the live path is refused.
  Every draft written here is recorded in work\acc-write-log.jsonl (DeleteDraft only removes drafts listed there).
#>
[CmdletBinding()]
param(
  [Parameter(Mandatory)][ValidateSet('NewDealInvoice','NewTaxInvoiceDraft','NewTaxReceiptDraft','NewReceiptDraft','NewDepositReceiptDraft','NewCreditDraft','DeleteDraft','LinkReceipt','NextDraftNumber','NewExpense')][string]$Action,
  [int]$Case, [int]$Id, [int]$Receipt, [int]$PayId, [int]$Kupa, [string]$Amount, [switch]$Temporary, [string]$Date, [string]$Notes, [string]$To, [string]$Items, [string]$ItemsB64, [string]$Payments, [string]$PaymentsB64,
  [string]$DbPath, [string]$User = 'AccTool', [switch]$Apply
)
if ([Environment]::Is64BitProcess) {
  $ps32 = Join-Path $env:WINDIR 'SysWOW64\WindowsPowerShell\v1.0\powershell.exe'
  $a = @('-NoProfile','-ExecutionPolicy','Bypass','-File',$PSCommandPath)
  foreach ($k in $PSBoundParameters.Keys) { $v = $PSBoundParameters[$k]; if ($v -is [switch]) { if ($v.IsPresent) { $a += "-$k" } } else { $a += "-$k"; $a += "$v" } }
  & $ps32 @a
  exit $LASTEXITCODE
}
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [Text.Encoding]::UTF8
. (Join-Path $PSScriptRoot 'AccCommon.ps1')
$script:AccEnv = Get-AccEnv -ScriptDir $PSScriptRoot -ExplicitDb $DbPath -DevDefaultDb (Join-Path (Split-Path -Parent $PSScriptRoot) 'work\MasTmd-acc-cal.mdb')
if ($script:AccEnv.SetupRequired) { Write-Output '[SETUP REQUIRED] First-time setup has not been completed on this computer (run the Legal setup: legal_setup_status / legal_setup_apply).'; exit 2 }
$DbPath = $script:AccEnv.Db
if (-not $PSBoundParameters.ContainsKey('User') -and $script:AccEnv.Packaged) { $User = $script:AccEnv.User }
$script:Here = $script:AccEnv.Home
# flavor PROD (the released connector) writes the live database; every other flavor (DEV sandbox, dev layout, tests) refuses to open it
$script:IsProd = ($script:AccEnv.Packaged -and $script:AccEnv.Flavor -eq 'PROD')
$LivePaths = @('C:\Timin\MasTmd.mdb'); if ($script:AccEnv.Live) { $LivePaths += $script:AccEnv.Live }
if (-not $script:IsProd -and (($LivePaths | ForEach-Object { $_.ToLower() }) -contains ([IO.Path]::GetFullPath($DbPath)).ToLower())) { Write-Output '[ERROR] This DEV tool never opens the live database.'; exit 1 }
if (-not (Test-Path -LiteralPath $DbPath)) { Write-Output "[ERROR] Database not found: $DbPath"; exit 1 }
$script:Apply = [bool]$Apply
$script:Out = [ordered]@{}
$script:Conn = $null; $script:Tx = $null
$script:LogFile = $(if ($script:AccEnv.Packaged) { Join-Path $script:AccEnv.Home 'acc-write-log.jsonl' } else { Join-Path $script:Here 'acc-write-log.jsonl' })

function Get-DbPassword { $script:AccEnv.Password }
function Say($m) { Write-Host $m }
function Plan($m) { if ($script:Apply) { Write-Host "[DO]   $m" } else { Write-Host "[PLAN] $m" } }
function Nz($v,$d=$null) { if ($v -is [DBNull] -or $null -eq $v) { $d } else { $v } }
function Open-Db {
  $script:Conn = New-Object System.Data.OleDb.OleDbConnection("Provider=Microsoft.Jet.OLEDB.4.0;Data Source=$DbPath;Mode=Share Deny None;Jet OLEDB:Database Password=$(Get-DbPassword)")
  $script:Conn.Open()
}
function Q($sql) {
  $cmd = $script:Conn.CreateCommand(); $cmd.CommandText = $sql; if ($script:Tx) { $cmd.Transaction = $script:Tx }
  $dt = New-Object System.Data.DataTable; $da = New-Object System.Data.OleDb.OleDbDataAdapter($cmd); [void]$da.Fill($dt); ,$dt
}
function Add-Param($cmd,$name,$v) {
  $p = $cmd.Parameters.Add((New-Object System.Data.OleDb.OleDbParameter($name,$(if ($null -eq $v) { [DBNull]::Value } else { $v }))))
  if ($v -is [datetime]) { $p.OleDbType = [System.Data.OleDb.OleDbType]::Date }
}
$script:Inserted = New-Object System.Collections.ArrayList
function Do-Insert($table,$vals) {
  $c = [ordered]@{}; foreach ($k in $vals.Keys) { if ($null -ne $vals[$k]) { $c[$k] = $vals[$k] } }
  Plan ("INSERT $table : " + (($c.Keys | ForEach-Object { "$_=$($c[$_])" }) -join '; '))
  if (-not $script:Apply) { return -1 }
  $cmd = $script:Conn.CreateCommand(); $cmd.Transaction = $script:Tx
  $cols = @($c.Keys)
  $cmd.CommandText = "INSERT INTO [$table] (" + (($cols | ForEach-Object { "[$_]" }) -join ',') + ") VALUES (" + (($cols | ForEach-Object { '?' }) -join ',') + ")"
  foreach ($k in $cols) { Add-Param $cmd "p_$k" $c[$k] }
  [void]$cmd.ExecuteNonQuery()
  $c2 = $script:Conn.CreateCommand(); $c2.Transaction = $script:Tx; $c2.CommandText = 'SELECT @@IDENTITY'; $id = [int]$c2.ExecuteScalar()
  [void]$script:Inserted.Add([pscustomobject]@{ table = $table; id = $id })
  $id
}
function Do-Update($table,$set,$keyCol,$keyVal) {
  Plan ("UPDATE $table SET " + (($set.Keys | ForEach-Object { "$_=$($set[$_])" }) -join '; ') + " WHERE $keyCol=$keyVal")
  if (-not $script:Apply) { return }
  $cmd = $script:Conn.CreateCommand(); $cmd.Transaction = $script:Tx; $cols = @($set.Keys)
  $cmd.CommandText = "UPDATE [$table] SET " + (($cols | ForEach-Object { "[$_]=?" }) -join ',') + " WHERE [$keyCol]=?"
  foreach ($k in $cols) { Add-Param $cmd "s_$k" $set[$k] }
  Add-Param $cmd 'k' $keyVal
  [void]$cmd.ExecuteNonQuery()
}
function Do-Delete($table,$keyCol,$keyVal) {
  Plan "DELETE FROM $table WHERE $keyCol=$keyVal"
  if (-not $script:Apply) { return }
  $cmd = $script:Conn.CreateCommand(); $cmd.Transaction = $script:Tx
  $cmd.CommandText = "DELETE FROM [$table] WHERE [$keyCol]=?"; Add-Param $cmd 'k' $keyVal
  [void]$cmd.ExecuteNonQuery()
}
function Backup-Db {
  $dir = $script:AccEnv.BackupDir; if (-not (Test-Path $dir)) { New-Item -ItemType Directory $dir | Out-Null }
  $b = Join-Path $dir ("accw-" + (Get-Date -Format 'yyyyMMdd-HHmmss') + ".mdb")
  Copy-Item -LiteralPath $DbPath -Destination $b
  Get-ChildItem $dir -Filter 'accw-*.mdb' | Sort-Object LastWriteTime -Descending | Select-Object -Skip ([int]$script:AccEnv.Keep) | Remove-Item -ErrorAction SilentlyContinue
  Say "[BACKUP] $b"
}
function Decode-Json($plain,$b64) {
  $t = $plain
  if ($b64) { $t = [Text.Encoding]::UTF8.GetString([Convert]::FromBase64String($b64)) }
  if (-not $t) { return @() }
  $o = $t | ConvertFrom-Json
  if ($o -is [System.Array]) { return $o } else { return @($o) }
}
function Rnd2($x) { [math]::Round([double]$x, 2, [MidpointRounding]::AwayFromZero) }
function Parse-Date($s) {
  if (-not $s) { return (Get-Date).Date }
  foreach ($f in 'yyyy-MM-dd','dd/MM/yyyy','d/M/yyyy') { $r = [datetime]::MinValue; if ([datetime]::TryParseExact($s,$f,$null,'None',[ref]$r)) { return $r } }
  throw "Bad date '$s' (use yyyy-MM-dd)"
}
function Assert-CaseAllowed($id) {
  if ($script:AccEnv.AllowCases.Count -gt 0 -and ($script:AccEnv.AllowCases -notcontains [int]$id)) { throw "Case $id is not allowed in this build: writes are limited to case(s) $($script:AccEnv.AllowCases -join ', ') during the test phase." }
}
function Get-CaseInfo($id) {
  Assert-CaseAllowed $id
  $r = (Q "SELECT CaseID,CustomerID,CaseNum,CaseCustName FROM tblCase WHERE CaseID=$id").Rows
  if ($r.Count -eq 0) { throw "Case $id not found" }
  $c = (Q "SELECT Pname,Lname FROM tblCustomer WHERE CustomerID=$([int]$r[0].CustomerID)").Rows
  if ($c.Count -eq 0) { throw "Customer of case $id not found" }
  [pscustomobject]@{ CaseID = [int]$r[0].CaseID; CustomerID = [int]$r[0].CustomerID; CaseNum = "$($r[0].CaseNum)"; Pname = "$(Nz $c[0].Pname '')".Trim(); Lname = "$(Nz $c[0].Lname '')".Trim() }
}
function Get-VatRate {
  $r = (Q "SELECT TOP 1 IvaValue FROM tblBizInvoice WHERE InvoiceTypeID IN (1,3) AND IsProduced=True ORDER BY InvoiceID DESC").Rows
  if ($r.Count -eq 0) { return 0.18 }
  [math]::Round([double]$r[0].IvaValue, 4)
}
function Next-DraftNum {
  $m = (Q "SELECT MIN(InvoiceNum) AS m FROM tblBizInvoice WHERE IsProduced=False").Rows[0].m
  $m = [int](Nz $m 0); if ($m -gt 0) { $m = 0 }
  $m - 1
}
$script:PayTypes = @{ check = 0; cash = 1; credit = 2; standing = 3; postdated = 4; deposit = 5; transfer = 6; post = 7; barter = 8; app = 9 }
function Parse-Payments($arr) {
  $out = @()
  foreach ($p in $arr) {
    $t = "$($p.type)".ToLower().Trim(); $pt = 0
    if ($script:PayTypes.ContainsKey($t)) { $pt = $script:PayTypes[$t] } elseif (-not [int]::TryParse($t,[ref]$pt)) { throw "Unknown payment type '$($p.type)'" }
    $amt = Rnd2 $p.amount; if ($amt -le 0) { throw 'Payment amount must be positive' }
    $out += [pscustomobject]@{ PayType = $pt; Amount = $amt; Date = (Parse-Date $p.date); Bank = $p.bank; Snif = $p.snif; Account = $p.account; Num = $p.num }
  }
  $out
}
# fee lines -> net / VAT / gross (document level rounding, like Legal: 599 incl VAT = 507.63 + 91.37)
function Calc-Fees($items,$rate) {
  $exclNet = 0.0; $inclGross = 0.0; $dep = 0.0; $lines = @()
  foreach ($it in $items) {
    if ("$($it.kind)" -eq 'deposit') { $dep += [double]$it.amount; continue }
    $qty = $(if ($null -ne $it.qty) { [double]$it.qty } else { 1.0 }); $line = $qty * [double]$it.price
    if ($line -le 0) { throw 'Item price and quantity must be positive' }
    $prod = $(if ($it.product) { [int]$it.product } else { 8 })
    if ($prod -ne 8) { throw "Product $prod is not supported yet (fees only: product 8)" }
    if ("$($it.vat)" -eq 'incl') { $inclGross += $line } else { $exclNet += $line }
    $lines += [pscustomobject]@{ Desc = "$($it.desc)"; Qty = $qty; Price = [double]$it.price; Incl = ("$($it.vat)" -eq 'incl'); Product = $prod }
  }
  if ($inclGross -gt 0) { $gross = Rnd2 ($exclNet * (1 + $rate) + $inclGross); $net = Rnd2 ($gross / (1 + $rate)); $iva = Rnd2 ($gross - $net) }
  else { $net = Rnd2 $exclNet; $iva = Rnd2 ($net * $rate); $gross = Rnd2 ($net + $iva) }
  [pscustomobject]@{ Net = $net; Iva = $iva; Gross = $gross; Deposit = (Rnd2 $dep); Lines = $lines }
}
function Insert-Payments($invoiceId,$pays) {
  foreach ($p in $pays) {
    $row = [ordered]@{ InvoiceID = $invoiceId; InOutFlag = 1; PayType = $p.PayType; CheckDate = $p.Date; TotalPay = $p.Amount }
    if ($p.Num) { $row['CheckNum'] = "$($p.Num)" }
    if ($p.Bank) { $row['CheckBank'] = [int]$p.Bank }
    if ($p.Snif) { $row['CheckSnif'] = "$($p.Snif)" }
    if ($p.Account) { $row['CheckBankNum'] = "$($p.Account)" }
    [void](Do-Insert 'tblBizPayments' $row)
  }
}
function New-InvoiceDraft($type,$case,$when,$calc,$pays,$parent,$parentPay = 0) {
  $rate = Get-VatRate; $num = Next-DraftNum
  $to = $(if ($To) { $To } else { "$($case.Lname) $($case.Pname)".Trim() })
  $row = [ordered]@{
    InvoiceTypeID = $type; InvoiceNum = $num; InvoiceDate = $when; InvoiceCoinID = 1; InvoicUseIVA = $true; IvaValue = [single]$rate
    CustomerID = $case.CustomerID; CaseID = $case.CaseID; InputUser = $User; InputDate = (Get-Date); InvoiceTo = $to; InvoiceCaseNum = $case.CaseNum
    IsProduced = $false; IsDigital = $false
  }
  if ($type -eq 2) { $row.Remove('InvoiceNum'); $row['InvoiceDate'] = $when; if ($script:CreditParentInput) { $row['InputDate'] = $script:CreditParentInput } }   # Legal saves a credit draft with number 0, the save time, and the original's input time (calibrated 22.11.2026)
  if ($Notes) { $row['InvoiceNotes'] = $Notes }
  if ($calc -and $calc.Net -gt 0) { $row['CostWh'] = $calc.Net; $row['TotalNoIva'] = $calc.Net; $row['TotalIva'] = $calc.Iva; $row['TotalSub'] = $calc.Gross; $row['TotalNoIvaAfterDiscount'] = $calc.Net }
  if ($calc -and $calc.Deposit -gt 0) { $row['IvaDep'] = $calc.Deposit; $row['TotalIvaExempled'] = $calc.Deposit; $row['TotalSub'] = Rnd2 ($calc.Gross + $calc.Deposit); $row['IsDep'] = $true }
  if ($parent) { $row['InvoiceParentID'] = $parent }
  if ($parentPay) { $row['InvoiceParentPayID'] = $parentPay }
  $paid = 0.0; foreach ($p in @($pays)) { $paid += $p.Amount }
  if ($paid -gt 0) { $row['TotalPay'] = Rnd2 $paid }
  $id = Do-Insert 'tblBizInvoice' $row
  if (@($pays).Count -gt 0) { Insert-Payments $id @($pays) }
  $script:Out['invoiceId'] = $id; $script:Out['draftNum'] = $(if ($type -eq 2) { 0 } else { $num }); $script:Out['type'] = $type
  $script:Out['net'] = $(if ($calc) { $calc.Net } else { 0 }); $script:Out['vat'] = $(if ($calc) { $calc.Iva } else { 0 }); $script:Out['deposit'] = $(if ($calc) { $calc.Deposit } else { 0 }); $script:Out['paid'] = Rnd2 $paid
  $id
}
function Do-NewDealInvoice {
  if (-not $Case) { throw '-Case required' }
  $case = Get-CaseInfo $Case; $rate = Get-VatRate; $now = Get-Date; $day = $now.Date
  $calc = Calc-Fees (Decode-Json $Items $ItemsB64) $rate
  if ($calc.Deposit -gt 0) { throw 'A deal account line cannot be a deposit' }
  if ($calc.Lines.Count -eq 0) { throw 'No items' }
  $ivaPct = [int][math]::Round($rate * 100)
  $coins = (Q 'SELECT CoinID,CoinValue FROM tblBizCoins WHERE CoinID IN (1,2,3) ORDER BY CoinID').Rows
  $rateUsd = [double](Nz ($coins | Where-Object { $_.CoinID -eq 2 }).CoinValue 0); $rateEur = [double](Nz ($coins | Where-Object { $_.CoinID -eq 3 }).CoinValue 0)
  $slipNum = [int](Nz (Q 'SELECT MAX(SlipNum) AS m FROM tblBizBillSlip WHERE IsDeleted=False').Rows[0].m 0) + 1
  $notes = "$([char]0x05E9)$([char]0x05E7)$([char]0x05DC) $([char]0x05D7)$([char]0x05D3)$([char]0x05E9) = 1 `n USD = $rateUsd `n EUR = $rateEur"
  $slip = [ordered]@{
    CustomerID = $case.CustomerID; CaseID = $case.CaseID; SlipDate = $day; InvoiceID = 0; RefSlipID = 0; Total = 0; Payed = 0; PayedForex = 0; SlipNum = $slipNum
    SlipTotal = $calc.Gross; SlipIVA = $calc.Iva; SlipSum = $calc.Net; SlipPrinted = $false; SlipTotalWH = $calc.Gross; SlipTotalExpance = 0; SlipTotalNOTR = 0; SlipTotalDEP = 0; SlipTotalOTHER = 0
    IsDeleted = $false; SlipDiscount = 0; SlipSumBeforeDiscount = $calc.Net; IsRound = $false
    SlipTotalWH_BeforeIVA = $calc.Net; SlipTotalWH_ToIVA = $calc.Net; SlipTotalWH_NoIVA = 0
    SlipTotalWH_BeforeIVAForex = $calc.Net; SlipSumForex = $calc.Net; SlipIVAForex = $calc.Iva; SlipTotalForex = $calc.Gross; SlipCostBeforeDiscountForex = $calc.Net
    SlipHideRows = 1; SlipOnlySecondCoin = $false; SlipCoinRate = 1; SlipIvaValue = 0; IvaValue = 0; SlipForexNotes = $notes
    DateCreated = $day; SlipCoinRate_USD = $rateUsd; SlipCoinRate_EUR = $rateEur; SlipDateVat = $day
  }
  $slipId = Do-Insert 'tblBizBillSlip' $slip
  foreach ($cv in 1,2,3) { $val = $(if ($cv -eq 1) { 1 } elseif ($cv -eq 2) { $rateUsd } else { $rateEur }); [void](Do-Insert 'tblBizBillSlipCoins' ([ordered]@{ SlipId = $slipId; CoinID = $cv; CoinValue = $val })) }
  $client = "$($case.Pname) $($case.Lname)".Trim(); $actIds = @(); $i = 0
  foreach ($ln in $calc.Lines) {
    $i++
    $lineNet = Rnd2 ($ln.Qty * $ln.Price); if ($ln.Incl) { $lineNet = Rnd2 ($lineNet / (1 + $rate)) }
    $lineGross = Rnd2 ($lineNet * (1 + $rate))
    $act = [ordered]@{
      CaseID = $case.CaseID; ActKindID = 30; ActDate = $day; Lsender = $User; LReciver = $client; ActTeur = $ln.Desc; ActDueDate = $day
      ActStartTime = [datetime]::new(1899,12,30,$now.Hour,$now.Minute,$now.Second); InputUser = $User
      BillProductID = $ln.Product; BillUnits = $ln.Qty; BillUnitsWorked = $ln.Qty; BillUnitsPR = 1; BillCostPerUnit = $(if ($ln.Incl) { Rnd2 ($ln.Price / (1 + $rate)) } else { $ln.Price })
      BillCost = $lineNet; BillSum = $lineGross; BillCoinID = 1; BillSlipID = $slipId; BillFlag = $true; BillFinalFlag = $true; BillIvaValue = $ivaPct; ActProcFlag = 7; BillFlagPayedSlip = 2
    }
    $actIds += (Do-Insert 'tblCaseAct' $act)
  }
  $script:Out['slipId'] = $slipId; $script:Out['slipNum'] = $slipNum; $script:Out['net'] = $calc.Net; $script:Out['vat'] = $calc.Iva; $script:Out['gross'] = $calc.Gross; $script:Out['acts'] = $actIds
  Say "[NOTE] deal account: shekel fee lines only; the charges are linked to the slip (BillSlipID) like Legal does. Verified against the 22.11.2026 calibration."
}
# A receipt (type 4) or temporary receipt (5) payment that a tax invoice is settled by. Legal links them with three fields (calibrated 22.11.2026, invoice 503 / receipt 502):
#   invoice.InvoiceParentID = the receipt, invoice.InvoiceParentPayID = the payment row, payment.ParentPayID = the invoice.
function Resolve-ReceiptPayment($receiptId,$case,[double]$gross,$payId) {
  $r = (Q "SELECT * FROM tblBizInvoice WHERE InvoiceID=$receiptId").Rows
  if ($r.Count -eq 0) { throw "Receipt $receiptId not found" }; $rc = $r[0]
  if ([int]$rc.InvoiceTypeID -notin 4,5) { throw "Document $receiptId is not a receipt (type 4) or temporary receipt (5)" }
  if (-not [bool]$rc.IsProduced) { throw "Receipt $receiptId was not produced yet: produce it in Legal first" }
  if ([bool](Nz $rc.IsDeleted $false)) { throw "Receipt $receiptId is cancelled" }
  if ([int]$rc.CaseID -ne [int]$case.CaseID) { throw "Receipt $receiptId belongs to another case" }
  $pays = @((Q "SELECT * FROM tblBizPayments WHERE InvoiceID=$receiptId AND InOutFlag=1 AND PayIsDeleted=False").Rows)
  if ($payId) { $pays = @($pays | Where-Object { [int]$_.PayID -eq $payId }); if ($pays.Count -eq 0) { throw "Payment $payId is not an active payment of receipt $receiptId" } }
  elseif ($pays.Count -ne 1) { throw "Receipt $receiptId has $($pays.Count) payments: pass -PayId (pay_id) to choose one" }
  $pay = $pays[0]
  if ([int](Nz $pay.ParentPayID 0) -gt 0) { throw "Payment $($pay.PayID) is already linked to invoice $($pay.ParentPayID)" }
  if ([int](Nz (Q "SELECT COUNT(*) AS n FROM tblBizInvoice WHERE InvoiceParentID=$receiptId AND InvoiceParentPayID=$($pay.PayID)").Rows[0].n 0) -gt 0) { throw "Payment $($pay.PayID) is already used by another invoice" }
  if ([math]::Abs([double]$pay.TotalPay - $gross) -gt 0.005) { throw "The payment ($($pay.TotalPay)) must equal the invoice total ($gross): partial linking was not calibrated" }
  $pay
}
# Legal's own invoice 503 (issued from the payment of receipt 502) carries the note "<for payment> <method> <from receipt> <num>" (printed on the invoice and copied to the journal) and sets payment.HideInAlert=True (calibrated 22-23.11.2026)
function Get-LinkNote($rc,$pay) {
  $names = @{ 0 = 'שיק'; 1 = 'מזומן'; 2 = 'אשראי'; 3 = 'הוראת קבע'; 4 = 'שיק דחוי'; 5 = 'מפקדון'; 6 = 'העברה בנקאית'; 7 = 'דואר'; 8 = 'סחר חליפין'; 9 = 'אפליקציה' }
  $m = $names[[int]$pay.PayType]; if (-not $m) { $m = '' }
  "עבור תשלום $m  מתוך קבלה $([int]$rc.InvoiceNum)"
}
function Do-LinkReceipt {
  if (-not $Id) { throw '-Id (the produced tax invoice) required' }; if (-not $Receipt) { throw '-Receipt (the produced receipt) required' }
  $r = (Q "SELECT * FROM tblBizInvoice WHERE InvoiceID=$Id").Rows
  if ($r.Count -eq 0) { throw "Invoice $Id not found" }; $inv = $r[0]
  if ([int]$inv.InvoiceTypeID -ne 1) { throw 'Only a tax invoice (type 1) is linked to a receipt (a tax invoice/receipt already carries its own payment)' }
  if (-not [bool]$inv.IsProduced) { throw 'The invoice is a draft: create it with from_receipt instead' }
  if ([bool](Nz $inv.IsDeleted $false)) { throw 'The invoice is cancelled' }
  if ([int](Nz $inv.InvoiceParentID 0) -gt 0) {
    # a link made by an earlier version (without the alert flag): only complete it, nothing else changes
    $pp = @((Q "SELECT PayID,HideInAlert,ParentPayID FROM tblBizPayments WHERE PayID=$([int](Nz $inv.InvoiceParentPayID 0))").Rows)
    if ($inv.InvoiceParentID -eq $Receipt -and $pp.Count -eq 1 -and [int]$pp[0].ParentPayID -eq $Id -and -not [bool]$pp[0].HideInAlert) {
      Do-Update 'tblBizPayments' ([ordered]@{ HideInAlert = $true }) 'PayID' ([int]$pp[0].PayID)
      $script:Out['invoiceId'] = $Id; $script:Out['receiptId'] = $Receipt; $script:Out['payId'] = [int]$pp[0].PayID; $script:Out['amount'] = 0
      Say '[NOTE] the link already existed; only the alert flag of the receipt payment (HideInAlert) was set, like Legal does.'
      return
    }
    throw "The invoice is already linked (parent $($inv.InvoiceParentID))"
  }
  if ([double](Nz $inv.IvaDep 0) -gt 0) { throw 'Linking a deposit document was not calibrated' }
  if ([int](Nz (Q "SELECT COUNT(*) AS n FROM tblBizInvoice WHERE InvoiceParentID=$Id AND InvoiceTypeID=2").Rows[0].n 0) -gt 0) { throw 'The invoice is credited' }
  $case = Get-CaseInfo ([int]$inv.CaseID)
  $pay = Resolve-ReceiptPayment $Receipt $case ([double]$inv.TotalSub) $PayId
  Do-Update 'tblBizPayments' ([ordered]@{ HideInAlert = $true }) 'PayID' ([int]$pay.PayID)
  Do-Update 'tblBizInvoice' ([ordered]@{ InvoiceParentID = $Receipt; InvoiceParentPayID = [int]$pay.PayID }) 'InvoiceID' $Id
  Do-Update 'tblBizPayments' ([ordered]@{ ParentPayID = $Id }) 'PayID' ([int]$pay.PayID)
  $script:Out['invoiceId'] = $Id; $script:Out['receiptId'] = $Receipt; $script:Out['payId'] = [int]$pay.PayID; $script:Out['amount'] = [double]$pay.TotalPay
  Say '[NOTE] link only: three fields (invoice.InvoiceParentID, invoice.InvoiceParentPayID, payment.ParentPayID). Amounts, journal and the signed file are not touched.'
}
function Verify-Link {
  $i = (Q "SELECT InvoiceParentID,InvoiceParentPayID,TotalSub,IsProduced FROM tblBizInvoice WHERE InvoiceID=$($script:Out['invoiceId'])").Rows[0]
  $p = (Q "SELECT ParentPayID,InvoiceID FROM tblBizPayments WHERE PayID=$($script:Out['payId'])").Rows[0]
  $ok = ([int]$i.InvoiceParentID -eq $script:Out['receiptId']) -and ([int]$i.InvoiceParentPayID -eq $script:Out['payId']) -and ([int]$p.ParentPayID -eq $script:Out['invoiceId']) -and ([int]$p.InvoiceID -eq $script:Out['receiptId'])
  Say ("[VERIFY] invoice {0} -> receipt {1} payment {2} | payment.ParentPayID={3} -> {4}" -f $script:Out['invoiceId'],$i.InvoiceParentID,$i.InvoiceParentPayID,$p.ParentPayID,$(if ($ok) { 'OK' } else { 'MISMATCH' }))
  if (-not $ok) { throw 'Post-write verification failed' }
}

# ---- NewExpense: release of deposit money to / for the client (Legal's "שחרור מפקדון"), calibrated on 5 real expenses (PayType 6, KupaID 8):
#   1 tblCaseAct      ActKindID 29 "הוצאות", amount in BillCostPerUnit / BillCost / BillSum, BillProductID 27, OutvoiceZcardID = CustomerID
#   2 tblBizPayments  InOutFlag -1, InvoiceID 0, ActID = the act, TotalPay = amount, KupaID
#   3 tblBizFinanceJournal  RowTypeID 3, HcardID = CustomerID, ZcardID 1, Amount = AmountTOTAL = AmountTOTAL_DEPOSIT = amount, note "שחרור מפקדון <ActID>"
function Get-ExpenseKupa {
  if ($Kupa -gt 0) { return $Kupa }
  $r = (Q "SELECT KupaID, COUNT(*) AS n FROM tblBizPayments WHERE InOutFlag=-1 AND PayIsDeleted=False AND KupaID>0 GROUP BY KupaID ORDER BY COUNT(*) DESC").Rows
  if ($r.Count -eq 0) { throw 'There is no earlier outgoing payment to copy the cash box (KupaID) from: pass kupa' }
  [int]$r[0].KupaID
}
function Get-BookMonthId($d) {
  $y = (Q "SELECT FinBookYearID FROM tblBizFinanceBookYear WHERE FinBookYear=$($d.Year)").Rows
  if ($y.Count -eq 0) { throw "There is no accounting year $($d.Year) in Legal (tblBizFinanceBookYear)" }
  $m = (Q "SELECT FinBookMonthID,FinBookCloseFlag FROM tblBizFinanceBookMonth WHERE FinBookYearID=$([int]$y[0].FinBookYearID) AND FinBookMonth=$($d.Month)").Rows
  if ($m.Count -eq 0) { throw "There is no accounting month $($d.ToString('MM/yyyy')) in Legal" }
  if ([bool](Nz $m[0].FinBookCloseFlag $false)) { throw "The accounting month $($d.ToString('MM/yyyy')) is closed in Legal: use a date in an open month" }
  [int]$m[0].FinBookMonthID
}
function Get-CaseDepositBalance($caseId) {
  $dep = [double](Nz (Q "SELECT SUM(TotalSub) AS s FROM tblBizInvoice WHERE InvoiceTypeID=13 AND IsProduced=True AND IsDeleted=False AND CaseID=$caseId").Rows[0].s 0)
  $out = [double](Nz (Q "SELECT SUM(p.TotalPay) AS s FROM tblBizPayments p INNER JOIN tblCaseAct a ON p.ActID=a.ActID WHERE p.InOutFlag=-1 AND p.PayIsDeleted=False AND a.CaseID=$caseId").Rows[0].s 0)
  $fee = [double](Nz (Q "SELECT SUM(p.TotalPay) AS s FROM tblBizPayments p INNER JOIN tblBizInvoice i ON p.InvoiceID=i.InvoiceID WHERE p.InOutFlag=1 AND p.PayType=5 AND p.PayIsDeleted=False AND i.CaseID=$caseId").Rows[0].s 0)
  [pscustomobject]@{ Deposits = (Rnd2 $dep); PaidOut = (Rnd2 $out); FeeFromDeposit = (Rnd2 $fee); Balance = (Rnd2 ($dep - $out - $fee)) }
}
function Do-NewExpense {
  if (-not $Case) { throw '-Case required' }
  $case = Get-CaseInfo $Case; $when = Parse-Date $Date
  $amt = 0.0; if (-not [double]::TryParse("$Amount", [Globalization.NumberStyles]::Float, [Globalization.CultureInfo]::InvariantCulture, [ref]$amt)) { throw '-Amount required (a number, e.g. 1500 or 1500.50)' }
  $amt = Rnd2 $amt; if ($amt -le 0) { throw 'The amount must be positive' }; if ($amt -gt 10000000) { throw 'The amount is above 10,000,000: refused as a probable typing mistake' }
  $pay = $null; $pl = @(Parse-Payments (Decode-Json $Payments $PaymentsB64 | ForEach-Object { $x = $_; if (-not $x.amount) { $x | Add-Member -NotePropertyName amount -NotePropertyValue $amt -Force }; if (-not $x.date) { $x | Add-Member -NotePropertyName date -NotePropertyValue $when.ToString('yyyy-MM-dd') -Force }; $x }))
  if ($pl.Count -gt 1) { throw 'One expense = one payment: send the payment details once (type, bank, snif, account, num)' }
  if ($pl.Count -eq 1) { $pay = $pl[0] } else { $pay = [pscustomobject]@{ PayType = 6; Amount = $amt; Date = $when; Bank = $null; Snif = $null; Account = $null; Num = $null } }
  if ([math]::Abs($pay.Amount - $amt) -gt 0.004) { throw 'The payment amount must equal the expense amount' }
  $kupa = Get-ExpenseKupa; $bm = Get-BookMonthId $when
  $bal = Get-CaseDepositBalance $case.CaseID
  Say ("[DEPOSIT] case {0}: deposit receipts {1} - paid out {2} - fee taken from the deposit {3} = balance {4}; after this expense {5}" -f $case.CaseID,$bal.Deposits,$bal.PaidOut,$bal.FeeFromDeposit,$bal.Balance,(Rnd2 ($bal.Balance - $amt)))
  if ($bal.Balance - $amt -lt -0.005) { Say '[WARN] this expense is larger than the deposit balance of the case: check the case with AccCase before approving.' }
  if (-not "$Notes".Trim()) { Say '[NOTE] no description (notes): the expense is written without a title, like some of the existing ones.' }
  $to = $(if ($To) { $To } else { "$($case.Pname) $($case.Lname)".Trim() })
  $act = [ordered]@{
    CaseID = $case.CaseID; ActKindID = 29; ActDate = $when; Lsender = $User; LReciver = $to; ActTeur = "$Notes".Trim(); HdocID = 0; ActDueDate = $when
    ActWorkHour = 0; ActReportedWorkHour = 0; ActDoneFlag = $false; ActVisibleTask = $false; InputUser = $User; ContactID = 0
    BillProductID = 27; BillUnits = 1; BillUnitsWorked = 0; BillUnitsPR = 1; BillCostPerUnit = $amt; BillCost = $amt; BillSum = $amt; BillCoinID = 1; BillUnitID = 0; BillSlipID = 0
    BillFlag = $false; BillFinalFlag = $false; BillIvaValue = 0; Bpostponed = $false; FlowID = 0; FlowAlertFlag = $false; FlowAlertBefore = 0; FlowAdvancor = $false; ActAlarm = $false
    LinkActID = 0; ActProcFlag = 7; OutvoiceDate = $when; OutvoiceZcardID = $case.CustomerID; ActENUM = 0; PleaseLevel = 0; CourtID = 0; LocationID = 0; BillFlagPayed = $false
    ActColor = 0; ActFolderID = 0; PreviewUpdate = $false; ActCatalogID = 0; CancelBook = $false; BillPikadonIN = 0; IsPrivate = 0; BillPayID = 0; BillBookmark = $false; CaseIDParent = 0
  }
  $actId = Do-Insert 'tblCaseAct' $act
  $pr = [ordered]@{
    InvoiceID = 0; ActID = $actId; PaySlipID = 0; InOutFlag = -1; PayType = $pay.PayType; CheckDate = $pay.Date; TotalPay = $amt
    msgSentFlag = $false; FirmBankID = 0; PayToCardID = 0; ParentPayID = 0; PayIsDeleted = $false; HideInAlert = $false; HideFuturePay = $false; PayForID = 0; HfkID = 0
    KupaID = $kupa; KupaID_Prev = 0; OtherID = 0; KupaID_DepSrc = 0; KupaID_MoveSrc = 0; IsMultyExpence = $false; IsMultyBookID = 0; TotalPayCoin = 0; CoinID = 0; CoinRate = 0
  }
  if ($pay.Num) { $pr['CheckNum'] = "$($pay.Num)" }
  if ($pay.Bank) { $pr['CheckBank'] = [int]$pay.Bank } else { $pr['CheckBank'] = 0 }
  if ($pay.Snif) { $pr['CheckSnif'] = "$($pay.Snif)" }
  if ($pay.Account) { $pr['CheckBankNum'] = "$($pay.Account)" }
  $payId = Do-Insert 'tblBizPayments' $pr
  $jr = [ordered]@{
    FinBookSubID = 0; FinBookID = 0; FinBookMonthID = $bm; ActID = $actId; HeshbonitID = 0; RefInvoiceID = 0; RowTypeID = 3; ProductID = 27; JournalDate = $when; JournalNum = 1; JournalCode = 0
    HcardID = $case.CustomerID; ZcardID = 1; JournamNotes = "שחרור מפקדון $actId"
    Amount = $amt; AmountIvaExampled = 0; AmountIVA = 0; AmountTOTAL = $amt; PinDate = $when; ValueDate = $when
    Amount_DEPOSIT = 0; AmountIVA_DEPOSIT = 0; AmountTOTAL_DEPOSIT = $amt; Amount_WORK = 0; AmountIVA_WORK = 0; AmountTOTAL_WORK = 0; BankPinNum = 0; BankPinID = 0; Amount_EXPANCE = 0
    JournalIsDeleted = $false; Amount_EXP = 0; AmountIVA_EXP = 0; AmountTOTAL_EXP = 0; Amount_NOTR = 0; AmountIVA_NOTR = 0; AmountTOTAL_NOTR = 0; Amount_OTHER = 0; AmountIVA_OTHER = 0; AmountTOTAL_OTHER = 0; AmountForIva0 = 0
  }
  $jid = Do-Insert 'tblBizFinanceJournal' $jr
  $script:Out['actId'] = $actId; $script:Out['payId'] = $payId; $script:Out['journalId'] = $jid; $script:Out['amount'] = $amt; $script:Out['date'] = $when.ToString('yyyy-MM-dd'); $script:Out['case'] = $case.CaseID
}
function Verify-Expense {
  $a = (Q "SELECT ActKindID,CaseID,BillCost,BillSum,BillCostPerUnit FROM tblCaseAct WHERE ActID=$($script:Out['actId'])").Rows
  $p = (Q "SELECT InOutFlag,TotalPay,ActID,PayIsDeleted FROM tblBizPayments WHERE PayID=$($script:Out['payId'])").Rows
  $j = (Q "SELECT RowTypeID,Amount,AmountTOTAL,AmountTOTAL_DEPOSIT,ActID,HcardID FROM tblBizFinanceJournal WHERE FinJournalID=$($script:Out['journalId'])").Rows
  $amt = [double]$script:Out['amount']
  $ok = ($a.Count -eq 1) -and ($p.Count -eq 1) -and ($j.Count -eq 1) -and [int]$a[0].ActKindID -eq 29 -and [math]::Abs([double]$a[0].BillCost - $amt) -lt 0.005 -and [math]::Abs([double]$a[0].BillSum - $amt) -lt 0.005 -and [int]$p[0].InOutFlag -eq -1 -and [math]::Abs([double]$p[0].TotalPay - $amt) -lt 0.005 -and [int]$p[0].ActID -eq [int]$script:Out['actId'] -and [int]$j[0].RowTypeID -eq 3 -and [math]::Abs([double]$j[0].AmountTOTAL - $amt) -lt 0.005 -and [math]::Abs([double]$j[0].AmountTOTAL_DEPOSIT - $amt) -lt 0.005 -and [int]$j[0].ActID -eq [int]$script:Out['actId']
  Say ("[VERIFY] expense act {0} | payment {1} (out) | journal {2} (row 3) | amount {3} in all three -> {4}" -f $script:Out['actId'],$script:Out['payId'],$script:Out['journalId'],$amt,$(if ($ok) { 'OK' } else { 'MISMATCH' }))
  if (-not $ok) { throw 'Post-write verification failed' }
}
function Do-NewDraft($kind) {
  if (-not $Case) { throw '-Case required' }
  $case = Get-CaseInfo $Case; $rate = Get-VatRate; $when = Parse-Date $Date
  $pays = @(Parse-Payments (Decode-Json $Payments $PaymentsB64))
  switch ($kind) {
    'NewTaxInvoiceDraft' {
      $calc = Calc-Fees (Decode-Json $Items $ItemsB64) $rate
      if ($calc.Net -le 0 -and $calc.Deposit -le 0) { throw 'No items' }
      if ($pays.Count -gt 0) { throw 'A tax invoice draft has no payments (use NewTaxReceiptDraft)' }
      if ($Receipt) {
        $pay = Resolve-ReceiptPayment $Receipt $case $calc.Gross $PayId
        $script:LinkPayId = [int]$pay.PayID
        if (-not $Notes) { $script:Notes = (Get-LinkNote (Q "SELECT InvoiceNum FROM tblBizInvoice WHERE InvoiceID=$Receipt").Rows[0] $pay) }
        $newId = New-InvoiceDraft 1 $case $when $calc @() $Receipt ([int]$pay.PayID)
        Do-Update 'tblBizPayments' ([ordered]@{ ParentPayID = $newId; HideInAlert = $true }) 'PayID' ([int]$pay.PayID)
        $script:Out['linkedReceipt'] = $Receipt; $script:Out['linkedPayId'] = [int]$pay.PayID
        Say '[NOTE] the draft is created already linked to the receipt payment (like Legal issuing an invoice from a receipt payment): the invoice stays unpaid itself (TotalPay 0) and produces as settled by the receipt.'
      } else {
        [void](New-InvoiceDraft 1 $case $when $calc @() 0)
      }
    }
    'NewTaxReceiptDraft' {
      $calc = Calc-Fees (Decode-Json $Items $ItemsB64) $rate
      if ($calc.Net -le 0 -and $calc.Deposit -le 0) { throw 'No items' }
      if ($pays.Count -eq 0) { throw 'Payments required' }
      $paid = 0.0; foreach ($p in $pays) { $paid += $p.Amount }
      $total = Rnd2 ($calc.Gross + $calc.Deposit)
      if ((Rnd2 $paid) -ne $total) { throw "Payments ($(Rnd2 $paid)) must equal the document total ($total)" }
      [void](New-InvoiceDraft 3 $case $when $calc $pays 0)
    }
    'NewReceiptDraft' {
      if ($pays.Count -eq 0) { throw 'Payments required' }
      # temporary receipt (type 5) is the same record as a receipt: amounts 0, TotalPay = payments, no journal row; only the type and its own number series differ (calibrated 23.11.2026, receipt 523 with a check)
      [void](New-InvoiceDraft $(if ($Temporary) { 5 } else { 4 }) $case $when $null $pays 0)
    }
    'NewDepositReceiptDraft' {
      if ($pays.Count -eq 0) { throw 'Payments required' }
      $paid = 0.0; foreach ($p in $pays) { $paid += $p.Amount }
      $calc = [pscustomobject]@{ Net = 0; Iva = 0; Gross = 0; Deposit = (Rnd2 $paid); Lines = @() }
      [void](New-InvoiceDraft 13 $case $when $calc $pays 0)
    }
  }
}
function Do-NewCreditDraft {
  if (-not $Id) { throw '-Id (produced invoice) required' }
  $r = (Q "SELECT * FROM tblBizInvoice WHERE InvoiceID=$Id").Rows
  if ($r.Count -eq 0) { throw "Invoice $Id not found" }; $inv = $r[0]
  if (-not [bool]$inv.IsProduced) { throw 'A credit is issued only for a produced document' }
  if ([bool](Nz $inv.IsDeleted $false)) { throw 'The document is already cancelled' }
  if ([int]$inv.InvoiceTypeID -notin 1,3) { throw 'Credit drafts are supported for tax invoices (1) and tax invoice / receipts (3)' }
  if ([int](Nz (Q "SELECT COUNT(*) AS n FROM tblBizInvoice WHERE InvoiceParentID=$Id AND InvoiceTypeID=2").Rows[0].n 0) -gt 0) { throw 'A credit already exists for this document' }
  if ([double](Nz $inv.IvaDep 0) -gt 0) { throw 'Credit of a deposit document is not supported' }
  $case = Get-CaseInfo ([int]$inv.CaseID)
  if (-not $Notes) { $script:Notes = "$([char]0x05D1)$([char]0x05D9)$([char]0x05D8)$([char]0x05D5)$([char]0x05DC) #$([int]$inv.InvoiceNum)" }
  $calc = [pscustomobject]@{ Net = [double]$inv.CostWh; Iva = [double]$inv.TotalIva; Gross = [double]$inv.TotalSub; Deposit = 0; Lines = @() }
  $script:CreditParentInput = Nz $inv.InputDate $null
  [void](New-InvoiceDraft 2 $case (Get-Date) $calc @() $Id)
  # like Legal's own save of a credit for a tax invoice/receipt: the payment rows of the original are marked deleted (money handed back)
  if ([int]$inv.InvoiceTypeID -eq 3) { foreach ($pr in (Q "SELECT PayID FROM tblBizPayments WHERE InvoiceID=$Id AND PayIsDeleted=False").Rows) { Do-Update 'tblBizPayments' ([ordered]@{ PayIsDeleted = $true }) 'PayID' ([int]$pr.PayID) } }
  Say '[NOTE] credit draft as Legal saves it: number 0, parent link, and (for a tax invoice/receipt) the original payment rows marked deleted. Producing it in Legal writes the negative journal row and the signed file. The original is NOT marked IsDeleted by a credit (only the Legal cancel-invoice button does that).'
}
function Do-DeleteDraft {
  if (-not $Id) { throw '-Id required' }
  $r = (Q "SELECT InvoiceID,IsProduced,InvoiceNum,InvoiceTypeID FROM tblBizInvoice WHERE InvoiceID=$Id").Rows
  if ($r.Count -eq 0) { throw "Invoice $Id not found" }
  if ([bool]$r[0].IsProduced) { throw "Invoice $Id is produced: never deleted (cancel it with a credit in Legal)" }
  if ([int]$r[0].InvoiceTypeID -eq 2) { throw "Invoice $Id is a credit draft: delete it in Legal (saving it also marked the payments of the original document deleted, and only Legal restores them)" }
  $dc = (Q "SELECT CaseID FROM tblBizInvoice WHERE InvoiceID=$Id").Rows; if ($dc.Count) { Assert-CaseAllowed ([int](Nz $dc[0].CaseID 0)) }
  $mine = $false
  if (Test-Path $script:LogFile) { foreach ($ln in (Get-Content $script:LogFile -Encoding UTF8)) { if ($ln) { $o = $ln | ConvertFrom-Json; if ($o.applied -and $o.invoiceId -eq $Id) { $mine = $true } } } }
  if (-not $mine) { throw "Draft $Id was not created by this tool (not in acc-write-log.jsonl); delete it in Legal" }
  $pc = [int](Nz (Q "SELECT COUNT(*) AS n FROM tblBizPayments WHERE InvoiceID=$Id").Rows[0].n 0)
  Do-Delete 'tblBizPayments' 'InvoiceID' $Id
  Do-Delete 'tblBizInvoice' 'InvoiceID' $Id
  $script:Out['deleted'] = $Id; $script:Out['paymentsDeleted'] = $pc
  Say '[NOTE] Legal deletes a draft the same way: the invoice row is removed and nothing else is written (calibrated 23.11.2026, tax invoice draft without payments). Drafts with payment rows: the payment rows are removed with the draft (not compared with Legal).'
}
function Verify-Draft {
  if (-not $script:Out['invoiceId'] -or $script:Out['invoiceId'] -lt 0) { return }
  $r = (Q "SELECT * FROM tblBizInvoice WHERE InvoiceID=$($script:Out['invoiceId'])").Rows[0]
  $pay = [double](Nz (Q "SELECT SUM(TotalPay) AS s FROM tblBizPayments WHERE InvoiceID=$($script:Out['invoiceId']) AND PayIsDeleted=False").Rows[0].s 0)
  $je = [int](Nz (Q "SELECT COUNT(*) AS n FROM tblBizFinanceJournal WHERE HeshbonitID=$($script:Out['invoiceId']) OR RefInvoiceID=$($script:Out['invoiceId'])").Rows[0].n 0)
  $ok = ([bool]$r.IsProduced -eq $false) -and ([int]$r.InvoiceNum -lt 0 -or [int]$r.InvoiceTypeID -eq 2) -and ($je -eq 0) -and ([math]::Abs($pay - [double](Nz $r.TotalPay 0)) -lt 0.005)
  Say ("[VERIFY] invoice {0} | type {1} | draft num {2} | IsProduced={3} | total {4} | TotalPay {5} | payments {6} | journal rows {7} -> {8}" -f $r.InvoiceID,$r.InvoiceTypeID,$r.InvoiceNum,$r.IsProduced,$r.TotalSub,(Nz $r.TotalPay 0),$pay,$je,$(if ($ok) { 'OK' } else { 'MISMATCH' }))
  if (-not $ok) { throw 'Post-write verification failed' }
}
function Verify-Deal {
  if (-not $script:Out['slipId'] -or $script:Out['slipId'] -lt 0) { return }
  $s = (Q "SELECT * FROM tblBizBillSlip WHERE SlipID=$($script:Out['slipId'])").Rows[0]
  $acts = (Q "SELECT BillCost,BillSum FROM tblCaseAct WHERE BillSlipID=$($script:Out['slipId'])").Rows
  $n = 0.0; $g = 0.0; foreach ($a in $acts) { $n += [double]$a.BillCost; $g += [double]$a.BillSum }
  $ok = ($acts.Count -eq @($script:Out['acts']).Count) -and ([math]::Abs($n - [double]$s.SlipSum) -lt 0.05) -and ([math]::Abs($g - [double]$s.SlipTotal) -lt 0.05)
  Say ("[VERIFY] slip {0} | no. {1} | sum {2} + VAT {3} = {4} | charges {5} (net {6}, gross {7}) -> {8}" -f $s.SlipID,$s.SlipNum,$s.SlipSum,$s.SlipIVA,$s.SlipTotal,$acts.Count,(Rnd2 $n),(Rnd2 $g),$(if ($ok) { 'OK' } else { 'MISMATCH' }))
  if (-not $ok) { throw 'Post-write verification failed' }
}
try {
  Open-Db
  if ($script:Apply) { Backup-Db; $script:Tx = $script:Conn.BeginTransaction() } else { Say '[DRY-RUN] nothing will be written. Add -Apply to execute.' }
  Say ("[MODE] accounting write ({0}) | db: {1}" -f $(if ($script:IsProd) { 'PRODUCTION: drafts only; the produced document is made in Legal' } else { 'DEV sandbox' }),$DbPath)
  if ($script:AccEnv.Banner) { Say $script:AccEnv.Banner }
  switch ($Action) {
    'NextDraftNumber' { Say "next draft number: $(Next-DraftNum)" }
    'NewDealInvoice' { Do-NewDealInvoice }
    'NewCreditDraft' { Do-NewCreditDraft }
    'DeleteDraft' { Do-DeleteDraft }
    'LinkReceipt' { Do-LinkReceipt }
    'NewExpense' { Do-NewExpense }
    default { Do-NewDraft $Action }
  }
  if (-not $script:Apply -and $script:Out.Count -gt 0) { Say ("[SUMMARY] $Action : " + (($script:Out.Keys | Where-Object { $_ -notin 'invoiceId','slipId','acts' } | ForEach-Object { "$_=$($script:Out[$_])" }) -join '; ')) }
  if ($script:Apply) {
    if ($Action -eq 'NewDealInvoice') { Verify-Deal } elseif ($Action -eq 'LinkReceipt') { Verify-Link } elseif ($Action -eq 'NewExpense') { Verify-Expense } elseif ($Action -ne 'DeleteDraft' -and $Action -ne 'NextDraftNumber') { Verify-Draft }
    $script:Tx.Commit(); $script:Tx = $null
    $o = [ordered]@{ time = (Get-Date).ToString('s'); action = $Action; applied = $true; db = $DbPath }
    foreach ($k in $script:Out.Keys) { $o[$k] = $script:Out[$k] }
    ($o | ConvertTo-Json -Depth 4 -Compress) | Add-Content -Path $script:LogFile -Encoding UTF8
    Say "[DONE] $Action : $(($script:Out.Keys | ForEach-Object { "$_=$($script:Out[$_])" }) -join '; ')"
  }
  $script:Conn.Close()
} catch {
  if ($script:Tx) { try { $script:Tx.Rollback() } catch {} }
  Write-Output "[ERROR] $($_.Exception.Message)"
  if ($script:Conn) { try { $script:Conn.Close() } catch {} }
  exit 1
}
