<#
  READ-ONLY accounting module for the Legal (ליגל) database (MasTmd.mdb, Jet 4.0 => 32-bit PowerShell; relaunches itself).
  Nothing is ever written: the connection is opened with Mode=Read and only SELECT statements are run.

  Usage (any PowerShell; the script relaunches itself in 32-bit):
    Invoke-MasTmdAcc.ps1 -Action AccCatalogs
    Invoke-MasTmdAcc.ps1 -Action AccDocs [-Type 3|1,3] [-CustomerId n] [-Case id] [-From yyyy-MM-dd] [-To yyyy-MM-dd] [-Status draft|produced|deleted|all] [-Num n] [-Max n]
    Invoke-MasTmdAcc.ps1 -Action AccDoc -Id <InvoiceID>            (or -Type t -Num n)
    Invoke-MasTmdAcc.ps1 -Action AccCustomer -CustomerId <id> [-From -To]
    Invoke-MasTmdAcc.ps1 -Action AccCase -Case <CaseID>
    Invoke-MasTmdAcc.ps1 -Action AccReport -Report <name> [-From -To | -Year y [-Month m]] [-Period monthly|bimonthly] [-AsOf yyyy-MM-dd]
                         [-CustomerId n] [-Case id] [-By month|year|customer|case] [-CardId n] [-AsIssued] [-IncludeSuspicious] [-All] [-HoldDays 90] [-DraftDays 30]
      reports: debtors cashflow income vat trust payments-by-method postdated-cheques fees-by-case journal card control
    Common: -Format text|json   -Db <path to .mdb> (default: ..\work\MasTmd-acc.mdb)

  Conventions (also printed as [NOTE] lines by each report):
    * financial totals use produced documents only; drafts (IsProduced=False) and cancelled documents (IsDeleted=True) are excluded.
      A cancelled tax document is cancelled by a credit note (type 2, InvoiceParentID = it); such credit notes are excluded together
      with it ("net" view). -AsIssued shows the documents as issued (cancelled original in its month, credit note negative in its month) =
      the view of Legal's journal. The vat report always uses the as-issued view.
    * payments: PayIsDeleted rows are ignored (Legal marks the cheques of a converted temporary receipt as deleted and copies them to the
      new document); payments of draft/cancelled documents are ignored; amounts > 10,000,000 are "suspicious" and excluded unless -IncludeSuspicious.
    * sub-folder cases (SueKind=77) are rolled up to their parent case.
#>
param(
  [ValidateSet('AccCatalogs','AccDocs','AccDoc','AccCustomer','AccCase','AccReport','AccFind')][string]$Action = 'AccCatalogs',
  [ValidateSet('','debtors','cashflow','income','vat','trust','payments-by-method','postdated-cheques','fees-by-case','journal','card','control')][string]$Report = '',
  [string]$Db, [string]$Name,
  [ValidateSet('text','json')][string]$Format = 'text',
  [string]$Type, [int]$CustomerId = -1, [int]$Case = -1, [string]$From, [string]$To,
  [ValidateSet('draft','produced','deleted','all')][string]$Status = 'all',
  [int]$Num = [int]::MinValue, [int]$Max = 0, [int]$Id = 0,
  [int]$Year = 0, [int]$Month = 0, [ValidateSet('monthly','bimonthly')][string]$Period = 'monthly',
  [string]$AsOf, [int]$CardId = -1, [ValidateSet('','month','year','customer','case')][string]$By = '',
  [switch]$AsIssued, [switch]$IncludeSuspicious, [switch]$All, [int]$HoldDays = 90, [int]$DraftDays = 30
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
$script:Inv = [Globalization.CultureInfo]::InvariantCulture
$script:SuspLimit = [decimal]10000000
. (Join-Path $PSScriptRoot 'AccCommon.ps1')
$script:AccEnv = Get-AccEnv -ScriptDir $PSScriptRoot -ExplicitDb $Db -DevDefaultDb (Join-Path (Split-Path -Parent $PSScriptRoot) 'work\MasTmd-acc.mdb')
$Db = $script:AccEnv.Db
if ($script:AccEnv.SetupRequired) { Write-Output '[SETUP REQUIRED] First-time setup has not been completed on this computer (run the Legal setup: legal_setup_status / legal_setup_apply).'; exit 2 }

# ---------------- helpers ----------------
function Nz($v,$d=$null) { if ($v -is [DBNull] -or $null -eq $v) { $d } else { $v } }
function D($v) { if ($v -is [DBNull] -or $null -eq $v -or "$v" -eq '') { [decimal]0 } else { [decimal]$v } }
function I($v) { if ($v -is [DBNull] -or $null -eq $v -or "$v" -eq '') { 0 } else { [int]$v } }
function S($v) { if ($v -is [DBNull] -or $null -eq $v) { '' } else { ("$v" -replace '\s+',' ').Trim() } }
function Dt($v) { if ($v -is [DBNull] -or $null -eq $v) { $null } else { [datetime]$v } }
function B($v) { if ($v -is [DBNull] -or $null -eq $v) { $false } else { [bool]$v } }
function R2($v) { [math]::Round([decimal]$v, 2) }
function Ds($d) { if ($null -eq $d) { '' } else { ([datetime]$d).ToString('yyyy-MM-dd') } }
function Ym($d) { ([datetime]$d).ToString('yyyy-MM') }
function ParseDate($s) {
  foreach ($f in 'yyyy-MM-dd','dd/MM/yyyy','d/M/yyyy','yyyy-M-d') { $r = [datetime]::MinValue; if ([datetime]::TryParseExact($s,$f,$script:Inv,'None',[ref]$r)) { return $r } }
  throw "Bad date '$s' (use yyyy-MM-dd)"
}
function SumP($items,$prop) { $s = [decimal]0; foreach ($x in $items) { if ($null -ne $x) { $s += [decimal](Nz $x.$prop 0) } }; $s }
function CountSum($items,$prop) { $n = 0; foreach ($x in $items) { if ($null -ne $x) { $n += [int](Nz $x.$prop 0) } }; $n }

# ---------------- DB (read only) ----------------
# Password: Legal's built-in database password (the same for every installation). Never printed.
# (Reading it from the user's Legal settings is wired by the connector/MCP step, not here.)
function Get-DbPassword { $script:AccEnv.Password }
function Open-Db {
  if (-not (Test-Path -LiteralPath $Db)) { throw "Database not found: $Db" }
  $script:Conn = New-Object System.Data.OleDb.OleDbConnection("Provider=Microsoft.Jet.OLEDB.4.0;Data Source=$Db;Mode=Read;Jet OLEDB:Database Password=$(Get-DbPassword)")
  $script:Conn.Open()
}
# every statement passes the same guard as the Query action: one SELECT, no write keywords
function Q($sql) {
  $s = $sql.Trim(); $chk = [regex]::Replace($s,"'[^']*'","''")
  if ($chk -notmatch '(?i)^select\s' -or $chk.Contains(';') -or $chk -match '(?i)\b(insert|update|delete|drop|alter|create|into|exec|execute|grant|revoke|transform|parameters)\b') { throw 'internal: only single SELECT statements are allowed' }
  $cmd = $script:Conn.CreateCommand(); $cmd.CommandText = $s
  $dt = New-Object System.Data.DataTable; $da = New-Object System.Data.OleDb.OleDbDataAdapter($cmd); [void]$da.Fill($dt); ,$dt
}
function QScalar($sql) { $t = Q $sql; if ($t.Rows.Count -eq 0) { return $null }; Nz $t.Rows[0][0] $null }
function JDate($d) { '#' + ([datetime]$d).ToString('yyyy-MM-dd') + '#' }

# ---------------- result / output ----------------
function New-Result($title) {
  $script:R = [ordered]@{
    action = $Action; report = $Report; title = $title; db = $Db; generated = (Get-Date).ToString('yyyy-MM-dd HH:mm')
    filters = [ordered]@{}; summary = [ordered]@{}
    sections = New-Object System.Collections.ArrayList
    checks = New-Object System.Collections.ArrayList
    notes = New-Object System.Collections.ArrayList
    warnings = New-Object System.Collections.ArrayList
  }
  if ($script:AccEnv.Banner) { [void]$script:R.warnings.Add($script:AccEnv.Banner) }
}
function Add-Filter($k,$v) { if ($null -ne $v -and "$v" -ne '') { $script:R.filters[$k] = $v } }
function Add-Sum($k,$v) { $script:R.summary[$k] = $(if ($v -is [decimal] -or $v -is [double]) { R2 $v } else { $v }) }
function Add-Note($m) { [void]$script:R.notes.Add("$m") }
function Add-Warn($m) { [void]$script:R.warnings.Add("$m") }
# $cols = ordered dict key -> header; $rows = list of ordered dicts / objects; $totals = ordered dict (keys from $cols) or $null
function Add-Section($name,$title,$cols,$rows,$totals=$null) {
  $out = New-Object System.Collections.ArrayList
  foreach ($r in @($rows)) {
    if ($null -eq $r) { continue }
    $o = [ordered]@{}
    foreach ($k in $cols.Keys) {
      $v = $(if ($r -is [System.Collections.IDictionary]) { $r[$k] } else { $r.$k })
      if ($v -is [datetime]) { $v = Ds $v } elseif ($v -is [decimal] -or $v -is [double] -or $v -is [single]) { $v = R2 $v }
      $o[$k] = $v
    }
    [void]$out.Add($o)
  }
  $t = $null
  if ($totals) { $t = [ordered]@{}; foreach ($k in $totals.Keys) { $v = $totals[$k]; if ($v -is [decimal] -or $v -is [double]) { $v = R2 $v }; $t[$k] = $v } }
  [void]$script:R.sections.Add([ordered]@{ name = $name; title = $title; columns = @($cols.Keys | ForEach-Object { [ordered]@{ key = $_; label = $cols[$_] } }); rowCount = $out.Count; rows = $out; totals = $t })
}
function Add-Check($name,$a,$b,$tol = 0.01,$labelA = 'A',$labelB = 'B') {
  $da = [decimal](Nz $a 0); $db2 = [decimal](Nz $b 0); $ok = [math]::Abs($da - $db2) -le [decimal]$tol
  [void]$script:R.checks.Add([ordered]@{ name = $name; a = (R2 $da); b = (R2 $db2); labelA = $labelA; labelB = $labelB; diff = (R2 ($da - $db2)); tolerance = [decimal]$tol; match = $ok })
}
function FV($v) {
  if ($null -eq $v) { return '' }
  if ($v -is [decimal] -or $v -is [double] -or $v -is [single]) { return ([decimal]$v).ToString('#,##0.00',$script:Inv) }
  if ($v -is [bool]) { if ($v) { return 'כן' } else { return '' } }
  $s = "$v"; if ($s.Length -gt 40) { $s = $s.Substring(0,39) + '…' }; $s
}
function Write-Table($sec,$cap) {
  $cols = @($sec.columns); if ($cols.Count -eq 0) { return }
  $rows = @($sec.rows); $shown = $rows; if ($cap -gt 0 -and $rows.Count -gt $cap) { $shown = $rows[0..($cap-1)] }
  $w = @{}; $num = @{}
  foreach ($c in $cols) { $w[$c.key] = ("$($c.label)").Length; $num[$c.key] = $true }
  $all = @($shown); if ($sec.totals) { $all = $all + ,$sec.totals }
  foreach ($r in $all) { foreach ($c in $cols) { $v = $r[$c.key]; $s = FV $v; if ($s.Length -gt $w[$c.key]) { $w[$c.key] = $s.Length }; if ($null -ne $v -and "$v" -ne '' -and -not ($v -is [decimal] -or $v -is [double] -or $v -is [int] -or $v -is [long])) { $num[$c.key] = $false } } }
  $fmt = { param($r) (@($cols | ForEach-Object { $s = FV $r[$_.key]; if ($num[$_.key]) { $s.PadLeft($w[$_.key]) } else { $s.PadRight($w[$_.key]) } }) -join ' | ').TrimEnd() }
  Write-Output ((@($cols | ForEach-Object { ("$($_.label)").PadRight($w[$_.key]) }) -join ' | ').TrimEnd())
  Write-Output ((@($cols | ForEach-Object { '-' * $w[$_.key] }) -join '-+-'))
  foreach ($r in $shown) { Write-Output (& $fmt $r) }
  if ($sec.totals) { Write-Output ((@($cols | ForEach-Object { '=' * $w[$_.key] }) -join '=+=')); Write-Output (& $fmt $sec.totals) }
  if ($shown.Count -lt $rows.Count) { Write-Output "[MORE] $($rows.Count - $shown.Count) more rows not shown (use -Max n or -Format json)" }
}
function Write-Result {
  $R = $script:R
  if ($Format -eq 'json') {
    $R['ok'] = $true
    if ($R.sections.Count -gt 0) { $R['rows'] = $R.sections[0].rows; $R['totals'] = $R.sections[0].totals }
    $R['allChecksMatch'] = -not (@($R.checks | Where-Object { -not $_.match }).Count)
    Write-Output ($R | ConvertTo-Json -Depth 8)
    return
  }
  Write-Output "[REPORT] $($R.title)"
  if ($R.filters.Count) { Write-Output ('[FILTER] ' + (($R.filters.Keys | ForEach-Object { "$_=$($R.filters[$_])" }) -join ' | ')) }
  foreach ($k in $R.summary.Keys) { Write-Output ("  {0}: {1}" -f $k, (FV $R.summary[$k])) }
  $cap = $(if ($Max -gt 0) { $Max } else { 300 })
  foreach ($s in $R.sections) { Write-Output ''; Write-Output "-- $($s.title) ($($s.rowCount))"; Write-Table $s $cap }
  Write-Output ''
  foreach ($n in $R.notes) { Write-Output "[NOTE] $n" }
  foreach ($n in $R.warnings) { Write-Output "[WARN] $n" }
  if ($R.checks.Count -eq 0) { Write-Output '[CHECK] (no cross-check for this action)' }
  foreach ($c in $R.checks) {
    $cf = { param($v) if ($c.tolerance -eq 0 -and $v -eq [math]::Truncate($v)) { ([long]$v).ToString() } else { FV $v } }
    Write-Output ("[CHECK] {0}: {1}={2} | {3}={4} | diff={5} -> {6}" -f $c.name,$c.labelA,(& $cf $c.a),$c.labelB,(& $cf $c.b),(& $cf $c.diff),$(if ($c.match) { 'MATCH' } else { 'MISMATCH' }))
  }
}

# ---------------- data load ----------------
function Load-Data {
  $script:TypeName = @{}; $script:TypeSign = @{}
  foreach ($r in (Q 'SELECT BankID,BankName,BankSign FROM tblBankInvoiceTypes').Rows) { $script:TypeName[[int]$r.BankID] = S $r.BankName; $script:TypeSign[[int]$r.BankID] = I (Nz $r.BankSign 1) }
  $script:PayTypeName = @{}; $script:PayTypeName[-1] = 'לא צוין'
  foreach ($r in (Q 'SELECT BankID,BankName FROM tblBankBillPayType').Rows) { $script:PayTypeName[[int]$r.BankID] = S $r.BankName }
  $script:BankName = @{}; foreach ($r in (Q 'SELECT BankID,BankName FROM tblBankBillBank').Rows) { $script:BankName[[int]$r.BankID] = S $r.BankName }
  $script:JTypeName = @{}; foreach ($r in (Q 'SELECT BankID,BankName FROM tblBankBillJournalType').Rows) { $script:JTypeName[[int]$r.BankID] = S $r.BankName }
  $script:Card = @{}; foreach ($r in (Q 'SELECT CardID,CardName,CardNum,CardGrpNum FROM tblBizFinanceCard').Rows) { $script:Card[[int]$r.CardID] = [pscustomobject]@{ Id = [int]$r.CardID; Name = S $r.CardName; Num = S $r.CardNum; Grp = I $r.CardGrpNum } }
  $script:Cust = @{}; foreach ($r in (Q 'SELECT CustomerID,Pname,Lname FROM tblCustomer').Rows) { $script:Cust[[int]$r.CustomerID] = ("$(S $r.Lname) $(S $r.Pname)").Trim() }
  $script:Cases = @{}
  foreach ($r in (Q 'SELECT CaseID,CaseNum,CaseCustName,CaseStatus,CaseOpenDate,CaseCloseDate,CustomerID,SueKind,CaseParentID FROM tblCase').Rows) {
    $script:Cases[[int]$r.CaseID] = [pscustomobject]@{ Id = [int]$r.CaseID; Num = S $r.CaseNum; Name = S $r.CaseCustName; Status = S $r.CaseStatus; Open = Dt $r.CaseOpenDate; Close = Dt $r.CaseCloseDate; CustomerID = I $r.CustomerID; SueKind = I $r.SueKind; Parent = I $r.CaseParentID }
  }
  $script:BookYear = @{}; foreach ($r in (Q 'SELECT FinBookYearID,FinBookYear FROM tblBizFinanceBookYear').Rows) { $script:BookYear[[int]$r.FinBookYearID] = I $r.FinBookYear }
  $script:BookMonth = @{}
  foreach ($r in (Q 'SELECT FinBookMonthID,FinBookYearID,FinBookMonth,FinBookCloseFlag FROM tblBizFinanceBookMonth').Rows) { $script:BookMonth[[int]$r.FinBookMonthID] = [pscustomobject]@{ Id = [int]$r.FinBookMonthID; Year = $script:BookYear[(I $r.FinBookYearID)]; Month = I $r.FinBookMonth; Closed = B $r.FinBookCloseFlag } }
  $digi = @{}; foreach ($r in (Q 'SELECT InvoiceID,FilePath FROM tblBizInvoiceDigital').Rows) { $digi[(I $r.InvoiceID)] = S $r.FilePath }

  $script:Docs = New-Object System.Collections.ArrayList; $script:DocById = @{}
  $sql = 'SELECT InvoiceID,InvoiceBookID,InvoiceTypeID,InvoiceNum,InvoiceDate,CustomerID,CaseID,InvoiceTo,InvoiceCaseNum,CostWh,CostExp,CostOther,CostNotary,CostDep,TotalNoIva,TotalIva,TotalIvaExempled,TotalSub,TotalPay,IvaValue,InvoiceParentID,InvoiceParentPayID,IsDeleted,IsProduced,IsDep,IsDigital,TaxConfirmNumber FROM tblBizInvoice'
  foreach ($r in (Q $sql).Rows) {
    $t = I $r.InvoiceTypeID; $del = B $r.IsDeleted; $prod = B $r.IsProduced; $cid = I $r.CaseID
    $d = [pscustomobject]@{
      Id = [int]$r.InvoiceID; Book = I $r.InvoiceBookID; Type = $t; TypeName = $(if ($script:TypeName.ContainsKey($t)) { $script:TypeName[$t] } else { "type $t" }); Sign = $(if ($script:TypeSign.ContainsKey($t)) { $script:TypeSign[$t] } else { 1 })
      Num = I $r.InvoiceNum; Date = Dt $r.InvoiceDate; CustomerID = I $r.CustomerID; RawCaseID = $cid; CaseID = (Root-Case $cid)
      To = S $r.InvoiceTo; CaseNumText = S $r.InvoiceCaseNum
      Wh = D $r.CostWh; Exp = D $r.CostExp; Other = D $r.CostOther; Notary = D $r.CostNotary; Dep = D $r.CostDep
      Net = D $r.TotalNoIva; Vat = D $r.TotalIva; Exempt = D $r.TotalIvaExempled; Gross = D $r.TotalSub; Paid = D $r.TotalPay; Rate = [math]::Round([double](Nz $r.IvaValue 0),4)
      ParentID = I $r.InvoiceParentID; ParentPayID = I $r.InvoiceParentPayID; Deleted = $del; Produced = $prod; IsDep = B $r.IsDep; IsDigital = B $r.IsDigital
      Alloc = S $r.TaxConfirmNumber; File = $(if ($digi.ContainsKey([int]$r.InvoiceID)) { $digi[[int]$r.InvoiceID] } else { '' })
      Status = $(if (-not $prod) { 'draft' } elseif ($del) { 'deleted' } else { 'produced' })
    }
    [void]$script:Docs.Add($d); $script:DocById[$d.Id] = $d
  }
  $script:Pays = New-Object System.Collections.ArrayList
  $sql = 'SELECT PayID,InvoiceID,ActID,InOutFlag,PayType,CheckNum,CheckDate,CheckBank,TotalPay,PayIsDeleted,ParentPayID,KupaID,PayForID FROM tblBizPayments'
  foreach ($r in (Q $sql).Rows) {
    $pt = I (Nz $r.PayType -1); $amt = D $r.TotalPay; $bk = I $r.CheckBank
    [void]$script:Pays.Add([pscustomobject]@{
      Id = [int]$r.PayID; InvoiceID = I $r.InvoiceID; ActID = I $r.ActID; Flag = I $r.InOutFlag; PayType = $pt; PayTypeName = $(if ($script:PayTypeName.ContainsKey($pt)) { $script:PayTypeName[$pt] } else { "$pt" })
      CheckNum = S $r.CheckNum; Date = Dt $r.CheckDate; Bank = $bk; BankName = $(if ($script:BankName.ContainsKey($bk)) { $script:BankName[$bk] } else { '' })
      Amount = $amt; Deleted = B $r.PayIsDeleted; ParentPayID = I $r.ParentPayID; KupaID = I $r.KupaID; PayForID = I $r.PayForID
      Suspicious = ([math]::Abs($amt) -gt $script:SuspLimit); CaseID = 0; CustomerID = 0; ActKind = 0; DocStatus = ''
    })
  }
  # deal accounts (tblBizBillSlip) and their link to tax invoices (tblBizInvoiceSlipLink), calibrated 22.11.2026
  $script:Slips = New-Object System.Collections.ArrayList
  foreach ($r in (Q 'SELECT SlipID,CustomerID,CaseID,SlipDate,SlipNum,SlipTotal,SlipSum,SlipIVA,Payed,InvoiceID,IsDeleted FROM tblBizBillSlip').Rows) {
    [void]$script:Slips.Add([pscustomobject]@{ Id = [int]$r.SlipID; CustomerID = I $r.CustomerID; CaseID = (Root-Case (I $r.CaseID)); Date = Dt $r.SlipDate; Num = I $r.SlipNum; Total = D $r.SlipTotal; Net = D $r.SlipSum; Vat = D $r.SlipIVA; Payed = D $r.Payed; InvoiceID = I $r.InvoiceID; Deleted = B $r.IsDeleted })
  }
  $script:SlipLinks = New-Object System.Collections.ArrayList
  foreach ($r in (Q 'SELECT InvoiceID,SlipID,AmountToSlip FROM tblBizInvoiceSlipLink').Rows) { [void]$script:SlipLinks.Add([pscustomobject]@{ InvoiceID = I $r.InvoiceID; SlipID = I $r.SlipID; Amount = D $r.AmountToSlip }) }
  $script:Jour = New-Object System.Collections.ArrayList
  $sql = 'SELECT FinJournalID,FinBookMonthID,ActID,HeshbonitID,RefInvoiceID,RowTypeID,JournalDate,JournalNum,HcardID,ZcardID,Amount,AmountIvaExampled,AmountIVA,AmountTOTAL,JournalIsDeleted FROM tblBizFinanceJournal'
  foreach ($r in (Q $sql).Rows) {
    $rt = I $r.RowTypeID; $h = I $r.HcardID; $z = I $r.ZcardID
    $custSide = $(if ($rt -in 1,9) { 'Z' } else { 'H' })
    $bm = $script:BookMonth[(I $r.FinBookMonthID)]
    [void]$script:Jour.Add([pscustomobject]@{
      Id = [int]$r.FinJournalID; Row = $rt; RowName = $(if ($script:JTypeName.ContainsKey($rt)) { $script:JTypeName[$rt] } else { "$rt" }); Date = Dt $r.JournalDate; Num = I $r.JournalNum
      DocID = $(if ((I $r.HeshbonitID) -gt 0) { I $r.HeshbonitID } else { I $r.RefInvoiceID }); ActID = I $r.ActID
      H = $h; Z = $z; CustSide = $custSide; Customer = $(if ($custSide -eq 'Z') { $z } else { $h }); Other = $(if ($custSide -eq 'Z') { $h } else { $z })
      Net = D $r.Amount; Exempt = D $r.AmountIvaExampled; Vat = D $r.AmountIVA; Total = D $r.AmountTOTAL; Deleted = B $r.JournalIsDeleted
      BookMonth = $(if ($bm) { '{0}-{1:00}' -f $bm.Year,$bm.Month } else { '' }); BookClosed = $(if ($bm) { $bm.Closed } else { $false })
    })
  }
  # acts referenced by payments / journal (out payments are linked to an act, not to a document)
  $ids = @(@($script:Pays | Where-Object { $_.ActID -gt 0 } | ForEach-Object { $_.ActID }) + @($script:Jour | Where-Object { $_.ActID -gt 0 } | ForEach-Object { $_.ActID }) | Sort-Object -Unique)
  $script:Acts = @{}
  for ($i = 0; $i -lt $ids.Count; $i += 200) {
    $chunk = $ids[$i..([math]::Min($i + 199, $ids.Count - 1))]
    foreach ($r in (Q ("SELECT ActID,CaseID,ActKindID,ActDate,CustomerID FROM tblCaseAct WHERE ActID IN (" + ($chunk -join ',') + ")")).Rows) { $script:Acts[[int]$r.ActID] = [pscustomobject]@{ Id = [int]$r.ActID; CaseID = (Root-Case (I $r.CaseID)); Kind = I $r.ActKindID; Date = Dt $r.ActDate; CustomerID = I $r.CustomerID } }
  }
  foreach ($p in $script:Pays) {
    if ($p.InvoiceID -gt 0 -and $script:DocById.ContainsKey($p.InvoiceID)) { $d = $script:DocById[$p.InvoiceID]; $p.CaseID = $d.CaseID; $p.CustomerID = $d.CustomerID; $p.DocStatus = $d.Status }
    elseif ($p.ActID -gt 0 -and $script:Acts.ContainsKey($p.ActID)) { $a = $script:Acts[$p.ActID]; $p.CaseID = $a.CaseID; $p.ActKind = $a.Kind; $p.CustomerID = $(if ($script:Cases.ContainsKey($a.CaseID) -and $script:Cases[$a.CaseID].CustomerID -gt 0) { $script:Cases[$a.CaseID].CustomerID } else { $a.CustomerID }) }
  }
}
function Root-Case($id) {
  $seen = 0
  while ($id -gt 0 -and $script:Cases.ContainsKey($id) -and $script:Cases[$id].SueKind -eq 77 -and $script:Cases[$id].Parent -gt 0 -and $seen -lt 10) { $id = $script:Cases[$id].Parent; $seen++ }
  $id
}
function CustName($id) { if ($script:Cust.ContainsKey([int]$id)) { $script:Cust[[int]$id] } elseif ($id -eq 0) { '(ללא לקוח)' } else { "(לקוח $id חסר)" } }
function DocCust($d) { $n = $(if ($d.CustomerID -gt 0 -and $script:Cust.ContainsKey($d.CustomerID)) { $script:Cust[$d.CustomerID] } else { '' }); if (-not $n) { $n = $d.To }; if (-not $n) { $n = '(ללא לקוח)' }; $n }
function CaseNum($id) { if ($id -gt 0 -and $script:Cases.ContainsKey([int]$id)) { $script:Cases[[int]$id].Num } elseif ($id -gt 0) { "?$id" } else { '' } }
function CaseLabel($id) { if ($id -gt 0 -and $script:Cases.ContainsKey([int]$id)) { $c = $script:Cases[[int]$id]; "$($c.Num) $($c.Name)".Trim() } elseif ($id -gt 0) { "(תיק $id חסר)" } else { '(ללא תיק)' } }
function DocRef($d) { if ($null -eq $d) { '' } else { "$($d.TypeName) $($d.Num)" } }
function CardLabel($id) { if ($script:Card.ContainsKey([int]$id)) { $c = $script:Card[[int]$id]; "$($c.Num) $($c.Name)" } else { "$id" } }

# payment's document existed at -AsOf (a cheque already in hand at that date)
function Doc-Known($p) { -not ($p.InvoiceID -gt 0 -and $script:DocById.ContainsKey($p.InvoiceID) -and $script:DocById[$p.InvoiceID].Date -and $script:DocById[$p.InvoiceID].Date.Date -gt $script:AsOfD) }
# payment counted in money totals?
function Pay-Counts($p) {
  if ($p.Deleted) { return $false }
  if ($p.Suspicious -and -not $IncludeSuspicious) { return $false }
  if ($p.InvoiceID -gt 0 -and $script:DocById.ContainsKey($p.InvoiceID) -and $script:DocById[$p.InvoiceID].Status -ne 'produced') { return $false }
  $true
}
# income lines: tax invoice (1), tax invoice/receipt (3) positive, credit note (2) negative
function Get-IncomeLines([bool]$issued) {
  foreach ($d in $script:Docs) {
    if ($d.Type -notin 1,2,3 -or -not $d.Produced) { continue }
    $sg = $(if ($d.Type -eq 2) { -1 } else { 1 })
    if (-not $issued) {
      if ($d.Deleted) { continue }
      if ($d.Type -eq 2 -and $d.ParentID -gt 0 -and $script:DocById.ContainsKey($d.ParentID) -and $script:DocById[$d.ParentID].Deleted) { continue }
    }
    # a deposit line (IsDep, TotalIvaExempled) in a tax invoice / tax invoice-receipt is trust money, not income (calibrated 22.11.2026)
    $dp = $(if ($d.IsDep) { $d.Exempt } else { [decimal]0 })
    [pscustomobject]@{ Doc = $d; Sign = $sg; Net = $sg * $d.Net; Vat = $sg * $d.Vat; Exempt = $sg * ($d.Exempt - $dp); Gross = $sg * ($d.Gross - $dp); Date = $d.Date; DepPart = $sg * $dp }
  }
}
# ---------------- range ----------------
function Init-Range {
  $script:RFrom = $null; $script:RTo = $null
  if ($Year -gt 0) {
    if ($Month -gt 0) { $script:RFrom = [datetime]::new($Year,$Month,1); $script:RTo = $script:RFrom.AddMonths($(if ($Period -eq 'bimonthly') { 2 } else { 1 })).AddDays(-1) }
    else { $script:RFrom = [datetime]::new($Year,1,1); $script:RTo = [datetime]::new($Year,12,31) }
  }
  if ($From) { $script:RFrom = ParseDate $From }
  if ($To) { $script:RTo = ParseDate $To }
  $script:AsOfD = $(if ($AsOf) { ParseDate $AsOf } else { (Get-Date).Date })
}
function InRange($d) { if ($null -eq $d) { return ($null -eq $script:RFrom -and $null -eq $script:RTo) }; $x = ([datetime]$d).Date; (($null -eq $script:RFrom) -or $x -ge $script:RFrom) -and (($null -eq $script:RTo) -or $x -le $script:RTo) }
function Add-RangeFilters { if ($script:RFrom) { Add-Filter 'from' (Ds $script:RFrom) }; if ($script:RTo) { Add-Filter 'to' (Ds $script:RTo) } }
function JRange($col) { $w = @(); if ($script:RFrom) { $w += "$col>=$(JDate $script:RFrom)" }; if ($script:RTo) { $w += "$col<$(JDate $script:RTo.AddDays(1))" }; ,$w }
function JWhere($col) { $w = JRange $col; if ($w.Count) { ' AND ' + ($w -join ' AND ') } else { '' } }
function Case-Match($cid) { ($Case -lt 0) -or ($cid -eq (Root-Case $Case)) }
function Cust-Match($cid) { ($CustomerId -lt 0) -or ($cid -eq $CustomerId) }
function PeriodKey($d) { $d = [datetime]$d; if ($Period -eq 'bimonthly') { $m1 = [int]([math]::Floor(($d.Month - 1) / 2) * 2 + 1); '{0}-{1:00}/{2:00}' -f $d.Year,$m1,($m1 + 1) } else { Ym $d } }
function Add-CommonFilters { Add-Filter 'customerId' $(if ($CustomerId -ge 0) { $CustomerId }); Add-Filter 'case' $(if ($Case -ge 0) { $Case }); Add-RangeFilters }

# ---------------- open debts (shared by debtors / AccCase / AccCustomer / fees-by-case) ----------------
# open = gross - linked credit notes - paid (TotalPay of a type-3 doc + linked receipts type 4) - unlinked receipts allocated FIFO
function Get-OpenDebts([switch]$IncludeSettled) {
  if (-not $script:OpenCache) {
    $open = @{}; $script:Unapplied = [decimal]0; $script:UnappliedList = @(); $script:RcUsed = @{}
    # linked credit notes / receipts indexed by parent once (the per-document scans were quadratic)
    $credBy = @{}; $recBy = @{}
    foreach ($x in $script:Docs) {
      if ($x.Status -ne 'produced' -or $x.ParentID -le 0 -or $x.Date.Date -gt $script:AsOfD) { continue }
      if ($x.Type -eq 2) { $credBy[$x.ParentID] = [decimal](Nz $credBy[$x.ParentID] 0) + $x.Gross }
      elseif ($x.Type -eq 4) { $recBy[$x.ParentID] = [decimal](Nz $recBy[$x.ParentID] 0) + $x.Paid }
    }
    foreach ($d in @($script:Docs | Where-Object { $_.Status -eq 'produced' -and $_.Type -in 1,3 } | Sort-Object Date)) {
      $cr = [decimal](Nz $credBy[$d.Id] 0)
      $pl = [decimal](Nz $recBy[$d.Id] 0)
      # Legal links a receipt to a tax invoice from the invoice side: invoice.InvoiceParentID = receipt (type 4 / temp receipt 5), InvoiceParentPayID = its payment row (calibrated 22.11.2026)
      $viaRc = [decimal]0; $howRc = ''
      if ($d.Type -eq 1 -and $d.ParentID -gt 0 -and $script:DocById.ContainsKey($d.ParentID)) {
        $rc0 = $script:DocById[$d.ParentID]
        if ($rc0.Type -in 4,5 -and $rc0.Status -eq 'produced' -and $rc0.Date.Date -le $script:AsOfD) {
          $pp = $(if ($d.ParentPayID -gt 0) { @($script:Pays | Where-Object { $_.Id -eq $d.ParentPayID -and -not $_.Deleted }) } else { @() })
          $viaRc = $(if ($pp.Count) { SumP $pp 'Amount' } else { $rc0.Paid })
          if (-not $script:RcUsed.ContainsKey($rc0.Id)) { $script:RcUsed[$rc0.Id] = [decimal]0 }; $script:RcUsed[$rc0.Id] += $viaRc
          $howRc = "שולם בקבלה $($rc0.Num) (מקושרת מצד החשבונית)"
        }
      }
      $paid = $pl + $viaRc + $(if ($d.Type -eq 3) { $d.Paid - (Get-RefundedPaid $d) } else { [decimal]0 })
      $open[$d.Id] = [pscustomobject]@{ Doc = $d; Gross = $d.Gross; Credited = $cr; CreditFifo = [decimal]0; Paid = $paid; Allocated = [decimal]0; Open = ($d.Gross - $cr - $paid); How = (@($(if ($pl -gt 0) { 'קבלה מקושרת' } else { '' }), $howRc, $(if ($d.IsDep) { 'חיוב פקדון (לא הכנסה)' } else { '' })) | Where-Object { $_ }) -join '; ' }
    }
    # unlinked credit notes (type 2 without InvoiceParentID) and unlinked receipts (type 4): FIFO against the same customer's open tax invoices (type 1)
    $script:UnappliedCredit = [decimal]0
    foreach ($rc in @($script:Docs | Where-Object { $_.Type -in 2,4 -and $_.Status -eq 'produced' -and $_.Date.Date -le $script:AsOfD -and ($_.ParentID -le 0 -or -not $script:DocById.ContainsKey($_.ParentID)) -and $(if ($_.Type -eq 2) { $_.Gross } else { $_.Paid }) -gt 0 } | Sort-Object Date)) {
      $left = $(if ($rc.Type -eq 2) { $rc.Gross } else { $rc.Paid - $(if ($script:RcUsed.ContainsKey($rc.Id)) { $script:RcUsed[$rc.Id] } else { [decimal]0 }) })
      if ($left -le 0) { continue }
      # a receipt (type 4) that no invoice points to is NOT guessed onto the oldest invoice: Legal itself leaves the invoice open until it is linked
      # (invoice side InvoiceParentID/InvoiceParentPayID: "הפק חשבונית" from the payment, or "חן תואם"). It is listed as unapplied instead.
      if ($rc.Type -eq 4) { $script:Unapplied += $left; $script:UnappliedList += [pscustomobject]@{ CaseID = $rc.CaseID; CustomerID = $rc.CustomerID; Text = ("קבלה $($rc.Num) ({0})" -f (FV $left)) }; continue }
      foreach ($o in @($open.Values | Where-Object { $_.Doc.Type -eq 1 -and $_.Doc.CustomerID -eq $rc.CustomerID -and $_.Open -gt 0.009 } | Sort-Object { $_.Doc.Date })) {
        if ($left -le 0) { break }
        $x = [math]::Min($left, $o.Open); $o.Open -= $x; $left -= $x
        if ($rc.Type -eq 2) { $o.Credited += $x; $o.CreditFifo += $x } else { $o.Allocated += $x }
        $o.How = (@($o.How, "$(if ($rc.Type -eq 2) { 'זיכוי' } else { 'קבלה' }) $($rc.Num) לא מקושר/ת, הוקצה FIFO") | Where-Object { $_ }) -join '; '
      }
      if ($rc.Type -eq 2) { $script:UnappliedCredit += $left } else { $script:Unapplied += $left }
    }
    $script:OpenCache = @($open.Values | Sort-Object { $_.Doc.Date })
  }
  if ($IncludeSettled) { return ,$script:OpenCache }
  ,@($script:OpenCache | Where-Object { [math]::Abs($_.Open) -gt 0.009 })
}

# a produced document that a produced credit note points to (InvoiceParentID). In Legal a credit saved for a tax invoice/receipt marks the payment rows of the original deleted (calibrated 22.11.2026)
function Test-Credited($d) {
  if (-not $script:CreditedIds) { $script:CreditedIds = @{}; foreach ($x in $script:Docs) { if ($x.Type -eq 2 -and $x.Status -eq 'produced' -and $x.ParentID -gt 0) { $script:CreditedIds[$x.ParentID] = 1 } } }
  $script:CreditedIds.ContainsKey($d.Id)
}
# payments of a credited document that were marked deleted = money handed back by the credit: they count as paid-and-refunded
function Get-RefundedPaid($d) { if (Test-Credited $d) { SumP @($script:Pays | Where-Object { $_.InvoiceID -eq $d.Id -and $_.Deleted }) 'Amount' } else { [decimal]0 } }
# produced receipt documents whose TotalPay differs from their active payment rows
function Get-PayMismatch {
  foreach ($d in ($script:Docs | Where-Object { $_.Status -eq 'produced' -and $_.Type -in 3,4,13 })) {
    $s = (SumP @($script:Pays | Where-Object { $_.InvoiceID -eq $d.Id -and -not $_.Deleted }) 'Amount') + (Get-RefundedPaid $d)
    if ([math]::Abs($s - $d.Paid) -gt 0.01) { $d | Select-Object *, @{ n = 'PayRows'; e = { $s } } }
  }
}
# out payments (InOutFlag=-1) vs journal RowType 3 rows of the same act
function Get-OutJournalDiffs {
  $j3 = @{}; foreach ($j in ($script:Jour | Where-Object { $_.Row -eq 3 -and -not $_.Deleted })) { if (-not $j3.ContainsKey($j.ActID)) { $j3[$j.ActID] = [decimal]0 }; $j3[$j.ActID] += $j.Total }
  foreach ($g in ($script:Pays | Where-Object { $_.Flag -eq -1 -and -not $_.Deleted } | Group-Object ActID)) {
    $a = [int]$g.Name; $paid = SumP $g.Group 'Amount'; $has = $j3.ContainsKey($a); $jt = $(if ($has) { $j3[$a] } else { [decimal]0 })
    if ([math]::Abs($paid - $jt) -gt 0.01) { [pscustomobject]@{ ActID = $a; PayIds = (($g.Group | ForEach-Object { $_.Id }) -join ','); Date = ($g.Group | Sort-Object Date | Select-Object -First 1).Date; CaseID = $g.Group[0].CaseID; Paid = $paid; Journal = $jt; HasJournal = $has; Suspicious = [bool](@($g.Group | Where-Object Suspicious).Count) } }
  }
}
# produced documents (incl. cancelled: the journal keeps them) whose journal amount differs from the document
function Get-DocJournalDiffs {
  $byDoc = @{}; foreach ($j in ($script:Jour | Where-Object { -not $_.Deleted -and $_.DocID -gt 0 })) { $k = "$($j.DocID)|$($j.Row)"; if (-not $byDoc.ContainsKey($k)) { $byDoc[$k] = [decimal]0 }; $byDoc[$k] += $j.Total }
  foreach ($d in ($script:Docs | Where-Object { $_.Produced })) {
    $tests = @()
    if ($d.Type -in 1,2,3) { $tests += ,@(1, ($d.Sign * $d.Gross), 'חשבונית (1)') }
    if ($d.Type -eq 3) { $tests += ,@(2, $d.Paid, 'קבלה (2)') }
    if ($d.Type -eq 4) { $tests += ,@(2, [decimal]0, 'קבלה (2)') }   # a receipt (type 4) is journalled with amount 0 by Legal (calibrated 22.11.2026): normal, not a finding
    if ($d.Type -eq 13) { $tests += ,@(9, $d.Gross, 'קבלת פקדון (9)') }
    foreach ($t in $tests) { $k = "$($d.Id)|$($t[0])"; $has = $byDoc.ContainsKey($k); $jv = $(if ($has) { $byDoc[$k] } else { [decimal]0 }); if ($has -and [math]::Abs($jv - [decimal]$t[1]) -gt 0.01) { [pscustomobject]@{ Doc = $d; Kind = $t[2]; DocAmt = [decimal]$t[1]; Journal = $jv } } }
  }
}

# ================= actions =================
function Do-Catalogs {
  New-Result 'קטלוגים - הנהלת חשבונות'
  $used = @{}; foreach ($d in $script:Docs) { $used[$d.Type] = 1 + [int]$used[$d.Type] }
  $rows = foreach ($k in ($script:TypeName.Keys | Sort-Object)) { [ordered]@{ id = $k; name = $script:TypeName[$k]; sign = $script:TypeSign[$k]; docs = [int]$used[$k] } }
  Add-Section 'docTypes' 'סוגי מסמכים (tblBankInvoiceTypes)' ([ordered]@{ id = 'קוד'; name = 'שם'; sign = 'סימן'; docs = 'מסמכים' }) $rows
  $pu = @{}; foreach ($p in $script:Pays) { $pu[$p.PayType] = 1 + [int]$pu[$p.PayType] }
  $rows = foreach ($k in ($script:PayTypeName.Keys | Sort-Object)) { [ordered]@{ id = $k; name = $script:PayTypeName[$k]; payments = [int]$pu[$k] } }
  Add-Section 'payTypes' 'אמצעי תשלום (tblBankBillPayType)' ([ordered]@{ id = 'קוד'; name = 'שם'; payments = 'תשלומים' }) $rows
  $rows = foreach ($k in ($script:JTypeName.Keys | Sort-Object)) { [ordered]@{ id = $k; name = $script:JTypeName[$k]; rows = @($script:Jour | Where-Object { $_.Row -eq $k }).Count } }
  Add-Section 'journalTypes' 'סוגי שורות יומן (tblBankBillJournalType)' ([ordered]@{ id = 'קוד'; name = 'שם'; rows = 'שורות' }) $rows
  $rows = foreach ($c in ($script:Card.Values | Sort-Object Id)) { [ordered]@{ id = $c.Id; num = $c.Num; name = $c.Name; group = $c.Grp; journalRows = @($script:Jour | Where-Object { $_.Other -eq $c.Id }).Count } }
  Add-Section 'cards' 'כרטיסי הנהלת חשבונות (tblBizFinanceCard)' ([ordered]@{ id = 'CardID'; num = 'מספר'; name = 'שם'; group = 'קבוצה'; journalRows = 'שורות יומן' }) $rows
  $rows = foreach ($r in (Q 'SELECT ProductID,ProductName,ProductNum,DefPriceMain,ProductToIva FROM tblBizProducts ORDER BY ProductID').Rows) { [ordered]@{ id = [int]$r.ProductID; name = S $r.ProductName; num = S $r.ProductNum; price = D $r.DefPriceMain; vat = B $r.ProductToIva } }
  Add-Section 'products' 'פריטים (tblBizProducts)' ([ordered]@{ id = 'קוד'; name = 'שם'; num = 'מק"ט'; price = 'מחיר'; vat = 'חייב מע"מ' }) $rows
  $rows = foreach ($r in (Q 'SELECT PayForID,PayForName FROM tblBankBillPayFor ORDER BY PayForID').Rows) { [ordered]@{ id = [int]$r.PayForID; name = S $r.PayForName } }
  Add-Section 'payFor' 'עבור (tblBankBillPayFor)' ([ordered]@{ id = 'קוד'; name = 'שם' }) $rows
  $rows = foreach ($r in (Q 'SELECT BookID,BookName,BookDefault,BookIsDisabled FROM tblBankBillBooks ORDER BY BookID').Rows) { [ordered]@{ id = [int]$r.BookID; name = S $r.BookName; isDefault = B $r.BookDefault; disabled = B $r.BookIsDisabled } }
  Add-Section 'books' 'פנקסים (tblBankBillBooks)' ([ordered]@{ id = 'קוד'; name = 'שם'; isDefault = 'ברירת מחדל'; disabled = 'מושבת' }) $rows
  $rows = foreach ($r in (Q 'SELECT CoinID,CoinName,CoinSign,CoinValue FROM tblBizCoins ORDER BY CoinID').Rows) { [ordered]@{ id = [int]$r.CoinID; name = S $r.CoinName; sign = S $r.CoinSign; value = D $r.CoinValue } }
  Add-Section 'coins' 'מטבעות (tblBizCoins)' ([ordered]@{ id = 'קוד'; name = 'שם'; sign = 'סימן'; value = 'שער' }) $rows
  $rows = foreach ($r in (Q 'SELECT BankID,BankName FROM tblBankBillCredit ORDER BY BankID').Rows) { [ordered]@{ id = [int]$r.BankID; name = S $r.BankName } }
  Add-Section 'creditCards' 'חברות אשראי (tblBankBillCredit)' ([ordered]@{ id = 'קוד'; name = 'שם' }) $rows
  $rows = foreach ($k in ($script:BankName.Keys | Sort-Object)) { [ordered]@{ id = $k; name = $script:BankName[$k] } }
  Add-Section 'banks' 'בנקים (tblBankBillBank)' ([ordered]@{ id = 'קוד'; name = 'שם' }) $rows
  $usedM = @{}; foreach ($j in $script:Jour) { $usedM[$j.BookMonth] = 1 + [int]$usedM[$j.BookMonth] }
  $rows = foreach ($g in ($script:BookMonth.Values | Where-Object { $_.Year -ge 2020 } | Group-Object Year | Sort-Object { [int]$_.Name })) {
    $ms = @($g.Group | Sort-Object Month); $jr = 0; foreach ($m in $ms) { $jr += [int]$usedM[('{0}-{1:00}' -f $m.Year,$m.Month)] }
    [ordered]@{ year = [int]$g.Name; closed = (@($ms | Where-Object Closed | ForEach-Object { $_.Month }) -join ','); open = (@($ms | Where-Object { -not $_.Closed } | ForEach-Object { $_.Month }) -join ','); journalRows = $jr }
  }
  Add-Section 'bookMonths' 'חודשי ספרים (tblBizFinanceBookMonth; 2020 ואילך)' ([ordered]@{ year = 'שנה'; closed = 'חודשים נעולים'; open = 'חודשים פתוחים'; journalRows = 'שורות יומן' }) $rows
  $older = @($script:BookMonth.Values | Where-Object { $_.Year -lt 2020 }); Add-Note "חודשי ספרים לפני 2020: $($older.Count) (נעולים $(@($older | Where-Object Closed).Count))"
  Add-Check 'documents by type (catalog usage) vs SQL COUNT(tblBizInvoice)' (CountSum @($script:R.sections[0].rows) 'docs') (QScalar 'SELECT COUNT(*) FROM tblBizInvoice') 0 'catalog' 'SQL'
  Add-Check 'payments by method (catalog usage) vs SQL COUNT(tblBizPayments)' (CountSum @($script:R.sections[1].rows) 'payments') (QScalar 'SELECT COUNT(*) FROM tblBizPayments') 0 'catalog' 'SQL'
}

function Doc-Row($d) {
  [ordered]@{ id = $d.Id; type = $d.TypeName; num = $d.Num; date = $d.Date; status = $d.Status; customer = (DocCust $d); customerId = $d.CustomerID; caseId = $d.CaseID; caseNum = (CaseNum $d.CaseID)
    net = ($d.Sign * $d.Net); vat = ($d.Sign * $d.Vat); exempt = ($d.Sign * $d.Exempt); gross = ($d.Sign * $d.Gross); paid = $d.Paid; parent = $(if ($d.ParentID -gt 0) { $d.ParentID } else { $null }); alloc = $d.Alloc; signed = [bool]$d.File }
}
$script:DocCols = [ordered]@{ id = 'ID'; type = 'סוג'; num = 'מספר'; date = 'תאריך'; status = 'מצב'; customer = 'לקוח'; customerId = 'מס׳ לקוח'; caseId = 'CaseID'; caseNum = 'תיק'; net = 'נטו'; vat = 'מע"מ'; exempt = 'פטור'; gross = 'ברוטו'; paid = 'שולם'; parent = 'אב'; alloc = 'הקצאה'; signed = 'חתום' }

function Do-Docs {
  New-Result 'מסמכים (tblBizInvoice)'
  $types = @(); if ($Type) { $types = @($Type -split '[,; ]+' | Where-Object { $_ } | ForEach-Object { [int]$_ }) }
  Add-Filter 'type' $Type; Add-Filter 'status' $Status; Add-Filter 'num' $(if ($Num -ne [int]::MinValue) { $Num }); Add-CommonFilters
  $sel = @($script:Docs | Where-Object { ($types.Count -eq 0 -or $types -contains $_.Type) -and (Cust-Match $_.CustomerID) -and (Case-Match $_.CaseID) -and ($Status -eq 'all' -or $_.Status -eq $Status) -and ($Num -eq [int]::MinValue -or $_.Num -eq $Num) -and (InRange $_.Date) } | Sort-Object Date, Id -Descending)
  $total = $sel.Count
  if ($Max -gt 0 -and $sel.Count -gt $Max) { $sel = $sel[0..($Max-1)] }
  $rows = foreach ($d in $sel) { Doc-Row $d }
  $tot = [ordered]@{ id = 'סה"כ מופקים'; net = [decimal]0; vat = [decimal]0; exempt = [decimal]0; gross = [decimal]0; paid = [decimal]0 }
  foreach ($d in @($sel | Where-Object Status -eq 'produced')) { $tot.net += $d.Sign * $d.Net; $tot.vat += $d.Sign * $d.Vat; $tot.exempt += $d.Sign * $d.Exempt; $tot.gross += $d.Sign * $d.Gross; $tot.paid += $d.Paid }
  Add-Section 'docs' 'מסמכים' $script:DocCols $rows $tot
  Add-Sum 'נמצאו' $total; Add-Sum 'מוצגים' @($sel).Count
  foreach ($g in ($sel | Group-Object Status)) { Add-Sum "מצב $($g.Name)" $g.Count }
  Add-Note 'שורת הסיכום כוללת רק מסמכים מופקים ולא מבוטלים (טיוטות ומבוטלים מוצגים ברשימה בלבד). זיכוי מוצג בסימן שלילי.'
  if ($Case -lt 0) {
    $w = @(); if ($types.Count) { $w += "InvoiceTypeID IN ($($types -join ','))" }; if ($CustomerId -ge 0) { $w += "CustomerID=$CustomerId" }; if ($Num -ne [int]::MinValue) { $w += "InvoiceNum=$Num" }
    switch ($Status) { 'draft' { $w += 'IsProduced=False' } 'produced' { $w += 'IsProduced=True AND IsDeleted=False' } 'deleted' { $w += 'IsProduced=True AND IsDeleted=True' } }
    $w += JRange 'InvoiceDate'
    Add-Check 'document count (PowerShell filter vs SQL COUNT)' $total (QScalar ("SELECT COUNT(*) FROM tblBizInvoice" + $(if ($w.Count) { ' WHERE ' + ($w -join ' AND ') } else { '' }))) 0 'list' 'SQL'
  } else {
    $cids = @($script:Cases.Values | Where-Object { (Root-Case $_.Id) -eq (Root-Case $Case) } | ForEach-Object { $_.Id })
    $w = @("CaseID IN ($($cids -join ','))"); if ($types.Count) { $w += "InvoiceTypeID IN ($($types -join ','))" }; if ($CustomerId -ge 0) { $w += "CustomerID=$CustomerId" }; if ($Num -ne [int]::MinValue) { $w += "InvoiceNum=$Num" }
    switch ($Status) { 'draft' { $w += 'IsProduced=False' } 'produced' { $w += 'IsProduced=True AND IsDeleted=False' } 'deleted' { $w += 'IsProduced=True AND IsDeleted=True' } }
    $w += JRange 'InvoiceDate'
    Add-Check 'document count incl. sub-folders (PowerShell vs SQL COUNT)' $total (QScalar ("SELECT COUNT(*) FROM tblBizInvoice WHERE " + ($w -join ' AND '))) 0 'list' 'SQL'
  }
}

function Do-Doc {
  $d = $null
  if ($Id -gt 0) { $d = $script:DocById[$Id] }
  elseif ($Type -and $Num -ne [int]::MinValue) { $d = @($script:Docs | Where-Object { $_.Type -eq [int]$Type -and $_.Num -eq $Num }) | Select-Object -First 1 }
  if (-not $d) { throw "Document not found (give -Id <InvoiceID>, or -Type <type id> -Num <number>)" }
  New-Result ("מסמך: {0} {1} (InvoiceID {2})" -f $d.TypeName,$d.Num,$d.Id)
  $S = $script:R.summary
  $S['id'] = $d.Id; $S['type'] = "$($d.Type) $($d.TypeName)"; $S['num'] = $d.Num; $S['date'] = Ds $d.Date; $S['status'] = $d.Status
  $S['customer'] = "$($d.CustomerID) $(DocCust $d)"; $S['invoiceTo'] = $d.To; $S['case'] = "$($d.CaseID) $(CaseLabel $d.CaseID)"; if ($d.RawCaseID -ne $d.CaseID) { $S['subFolderCaseId'] = $d.RawCaseID }
  $S['fee net (CostWh)'] = R2 $d.Wh; if ($d.Exp) { $S['expenses (CostExp)'] = R2 $d.Exp }; if ($d.Other) { $S['other (CostOther)'] = R2 $d.Other }; if ($d.Notary) { $S['notary (CostNotary)'] = R2 $d.Notary }
  $S['net (TotalNoIva)'] = R2 $d.Net; $S['VAT (TotalIva)'] = R2 $d.Vat; $S['VAT rate (IvaValue)'] = $d.Rate; $S['exempt (TotalIvaExempled)'] = R2 $d.Exempt; $S['gross (TotalSub)'] = R2 $d.Gross; $S['paid (TotalPay)'] = R2 $d.Paid; $S['sign'] = $d.Sign
  $S['allocation no. (TaxConfirmNumber)'] = $d.Alloc; $S['signed file'] = $d.File
  if ($d.File) { $full = $d.File; if (-not [IO.Path]::IsPathRooted($full)) { $full = Join-Path 'C:\Timin' $full }; $S['signed file exists'] = [bool](Test-Path -LiteralPath $full) }
  $pays = @($script:Pays | Where-Object { $_.InvoiceID -eq $d.Id } | Sort-Object Date, Id)
  $rows = foreach ($p in $pays) { [ordered]@{ payId = $p.Id; dir = $p.Flag; method = $p.PayTypeName; date = $p.Date; checkNum = $p.CheckNum; bank = $p.BankName; amount = $p.Amount; deleted = $p.Deleted; parentPay = $(if ($p.ParentPayID) { $p.ParentPayID }); future = [bool]($p.Date -and $p.Date.Date -gt $script:AsOfD); suspicious = $p.Suspicious } }
  $live = @($pays | Where-Object { -not $_.Deleted })
  Add-Section 'payments' 'תשלומים (tblBizPayments)' ([ordered]@{ payId = 'PayID'; dir = 'כיוון'; method = 'אמצעי'; date = 'תאריך/פירעון'; checkNum = 'מס׳ שיק'; bank = 'בנק'; amount = 'סכום'; deleted = 'מחוק'; parentPay = 'הועבר ל'; future = 'עתידי'; suspicious = 'חשוד' }) $rows ([ordered]@{ payId = 'סה"כ פעילים'; amount = (SumP $live 'Amount') })
  $js = @($script:Jour | Where-Object { $_.DocID -eq $d.Id } | Sort-Object Id)
  $rows = foreach ($j in $js) { [ordered]@{ jid = $j.Id; row = $j.RowName; date = $j.Date; bookMonth = $j.BookMonth; debit = $(if ($j.CustSide -eq 'H') { "לקוח $($j.H)" } else { CardLabel $j.H }); credit = $(if ($j.CustSide -eq 'Z') { "לקוח $($j.Z)" } else { CardLabel $j.Z }); net = $j.Net; vat = $j.Vat; total = $j.Total } }
  Add-Section 'journal' 'שורות יומן (tblBizFinanceJournal)' ([ordered]@{ jid = 'ID'; row = 'סוג'; date = 'תאריך'; bookMonth = 'חודש ספרים'; debit = 'חובה (H)'; credit = 'זכות (Z)'; net = 'סכום'; vat = 'מע"מ'; total = 'סה"כ' }) $rows
  $links = New-Object System.Collections.ArrayList
  if ($d.ParentID -gt 0) { $pd = $script:DocById[$d.ParentID]; [void]$links.Add([ordered]@{ rel = 'מסמך אב'; id = $d.ParentID; doc = (DocRef $pd); date = $(if ($pd) { $pd.Date }); status = $(if ($pd) { $pd.Status }); gross = $(if ($pd) { $pd.Gross }); payId = $(if ($d.ParentPayID) { $d.ParentPayID }) }) }
  foreach ($c in ($script:Docs | Where-Object { $_.ParentID -eq $d.Id } | Sort-Object Date)) { [void]$links.Add([ordered]@{ rel = 'מסמך בן'; id = $c.Id; doc = (DocRef $c); date = $c.Date; status = $c.Status; gross = $c.Gross; payId = $(if ($c.ParentPayID) { $c.ParentPayID }) }) }
  Add-Section 'links' 'קשרים (InvoiceParentID / InvoiceParentPayID)' ([ordered]@{ rel = 'קשר'; id = 'ID'; doc = 'מסמך'; date = 'תאריך'; status = 'מצב'; gross = 'ברוטו'; payId = 'תשלום' }) $links
  if ($d.Status -eq 'draft') { Add-Note 'טיוטה: לא נכללת בסיכומים כספיים (מספר שלילי/0 עד ההפקה בליגל).' }
  if ($d.Status -eq 'deleted') { Add-Note 'מסמך מבוטל: לא נכלל בסיכומים כספיים (ברירת מחדל). בדוח מע"מ / -AsIssued הוא נכלל יחד עם הזיכוי שביטל אותו.' }
  if ($d.Type -in 3,4,13) { Add-Check 'TotalPay vs sum of active payment rows' $d.Paid (SumP $live 'Amount') 0.01 'TotalPay' 'payments' }
  if ($d.Type -in 1,2,3 -and $d.Produced) { Add-Check 'signed gross vs journal row type 1 (חשבונית)' ($d.Sign * $d.Gross) (SumP @($js | Where-Object { $_.Row -eq 1 }) 'Total') 0.01 'doc' 'journal' }
  if ($d.Type -eq 13 -and $d.Produced) { Add-Check 'gross vs journal row type 9 (קבלת פקדון)' $d.Gross (SumP @($js | Where-Object { $_.Row -eq 9 }) 'Total') 0.01 'doc' 'journal' }
  Add-Check 'net + VAT + exempt = gross' ($d.Net + $d.Vat + $d.Exempt) $d.Gross 0.02 'net+vat+exempt' 'gross'
}

# deposit received: a deposit receipt (13) or a tax invoice/receipt (3) with a deposit line (IsDep); an unpaid deposit tax invoice (1) is only a demand
function Is-DepIn($d) { $d.Status -eq 'produced' -and ($d.Type -eq 13 -or ($d.Type -eq 3 -and $d.IsDep)) }
function Dep-Amount($d) { if ($d.Type -eq 13) { $d.Gross } else { $d.Exempt } }
function Trust-ForCase($cid) {
  $in = [decimal]0; $out = [decimal]0; $fee = [decimal]0; $last = $null
  foreach ($d in ($script:Docs | Where-Object { (Is-DepIn $_) -and $_.CaseID -eq $cid })) { $in += (Dep-Amount $d); if (-not $last -or $d.Date -gt $last) { $last = $d.Date } }
  foreach ($p in ($script:Pays | Where-Object { $_.CaseID -eq $cid -and ($_.Flag -eq -1 -or ($_.Flag -eq 1 -and $_.PayType -eq 5)) -and (Pay-Counts $_) })) {
    if ($p.Flag -eq -1) { $out += $p.Amount } else { $fee += $p.Amount }
    if ($p.Date -and (-not $last -or $p.Date -gt $last)) { $last = $p.Date }
  }
  [pscustomobject]@{ In = $in; Out = $out; FeeFromDep = $fee; Balance = ($in - $out - $fee); Last = $last }
}

function Do-Customer {
  if ($CustomerId -lt 0) { throw '-CustomerId required' }
  $cid = $CustomerId
  if (-not $script:Cust.ContainsKey($cid)) { Add-Warn "CustomerID $cid not in tblCustomer" }
  New-Result ("כרטסת לקוח {0}: {1}" -f $cid,(CustName $cid))
  Add-RangeFilters
  # customer side of a journal row: Z for rows 1 (invoice) / 9 (deposit receipt), H for rows 2 (receipt) / 3 (expense = trust paid out)
  $js = @($script:Jour | Where-Object { $_.Customer -eq $cid -and -not $_.Deleted } | Sort-Object Date, Id)
  $bal = [decimal]0; $before = [decimal]0
  $rows = New-Object System.Collections.ArrayList
  foreach ($j in $js) {
    $dr = $(if ($j.Row -in 1,3) { $j.Total } else { [decimal]0 }); $cr = $(if ($j.Row -in 2,9) { $j.Total } else { [decimal]0 })
    if ($script:RFrom -and $j.Date.Date -lt $script:RFrom) { $before += $dr - $cr; $bal += $dr - $cr; continue }
    if (-not (InRange $j.Date)) { continue }
    $bal += $dr - $cr
    $d = $script:DocById[$j.DocID]
    [void]$rows.Add([ordered]@{ jid = $j.Id; date = $j.Date; row = $j.RowName; doc = $(if ($d) { DocRef $d } elseif ($j.ActID) { "פעולה $($j.ActID)" } else { '' }); caseNum = $(if ($d) { CaseNum $d.CaseID } elseif ($j.ActID -and $script:Acts.ContainsKey($j.ActID)) { CaseNum $script:Acts[$j.ActID].CaseID } else { '' }); debit = $dr; credit = $cr; balance = $bal })
  }
  if ($script:RFrom) { Add-Sum 'יתרת פתיחה' $before }
  Add-Section 'ledger' 'כרטסת מהיומן (חובה = חשבוניות + העברות מפקדון ללקוח; זכות = קבלות + קבלות פקדון)' ([ordered]@{ jid = 'ID'; date = 'תאריך'; row = 'סוג'; doc = 'מסמך'; caseNum = 'תיק'; debit = 'חובה'; credit = 'זכות'; balance = 'יתרה' }) $rows ([ordered]@{ jid = 'סה"כ'; debit = (SumP $rows 'debit'); credit = (SumP $rows 'credit'); balance = $bal })
  $docs = @($script:Docs | Where-Object { $_.CustomerID -eq $cid -and (InRange $_.Date) } | Sort-Object Date, Id)
  Add-Section 'docs' 'מסמכים של הלקוח' $script:DocCols @($docs | ForEach-Object { Doc-Row $_ })
  $inc = @(Get-IncomeLines $false | Where-Object { $_.Doc.CustomerID -eq $cid })
  $feesPaid = SumP @($script:Pays | Where-Object { $_.Flag -eq 1 -and $_.CustomerID -eq $cid -and (Pay-Counts $_) -and $_.InvoiceID -gt 0 -and $script:DocById.ContainsKey($_.InvoiceID) -and $script:DocById[$_.InvoiceID].Type -in 3,4 }) 'Amount'
  $openD = @((Get-OpenDebts) | Where-Object { $_.Doc.CustomerID -eq $cid })
  $trIn = [decimal]0; $trOut = [decimal]0; $trFee = [decimal]0
  $custCases = @(@($script:Docs | Where-Object { $_.CustomerID -eq $cid } | ForEach-Object { $_.CaseID }) + @($script:Cases.Values | Where-Object { $_.CustomerID -eq $cid } | ForEach-Object { Root-Case $_.Id }) | Where-Object { $_ -gt 0 } | Sort-Object -Unique)
  foreach ($c in $custCases) { $t = Trust-ForCase $c; $trIn += $t.In; $trOut += $t.Out; $trFee += $t.FeeFromDep }
  Add-Sum 'שכ"ט ברוטו (מסמכי מס, נטו מזיכויים)' (SumP $inc 'Gross'); Add-Sum 'נגבה על מסמכי שכ"ט' $feesPaid; Add-Sum 'חוב פתוח' (SumP $openD 'Open')
  Add-Sum 'תיקי הלקוח' $custCases.Count; Add-Sum 'פקדון נכנס (בתיקי הלקוח)' $trIn; Add-Sum 'פקדון יצא ללקוח' $trOut; Add-Sum 'שכ"ט ששולם מפקדון' $trFee; Add-Sum 'יתרת פקדון' ($trIn - $trOut - $trFee)
  Add-Sum 'יתרת כרטסת (יומן)' $bal
  foreach ($x in @(Get-DocJournalDiffs | Where-Object { $_.Doc.CustomerID -eq $cid })) { Add-Warn ("{0} (InvoiceID {1}): שורת {2} ביומן {3} מול {4} במסמך - יתרת הכרטסת מושפעת" -f (DocRef $x.Doc),$x.Doc.Id,$x.Kind,(FV $x.Journal),(FV $x.DocAmt)) }
  Add-Note 'ביומן של ליגל הלקוח רשום בצד זכות (Z) של שורות חשבונית/קבלת פקדון ובצד חובה (H) של שורות קבלה/הוצאה; הצד השני הוא תמיד כרטיס 1. כאן הכיוון מנקודת מבט הלקוח: יתרה חיובית = הלקוח חייב, שלילית = המשרד מחזיק כסף של הלקוח (פקדון) או זיכוי.'
  Add-Note 'תשלום "מפקדון" (סוג 5) רשום ביומן כקבלה רגילה ולכן יתרת הכרטסת לא מקזזת אותו מהפקדון; יתרת הפקדון בסיכום כן מקזזת. זיכוי שביטל חשבונית מס/קבלה שכבר שולמה מופיע ביומן כזכות ללקוח.'
  $jw = JWhere 'JournalDate'
  Add-Check 'ledger debit vs SQL SUM (row 1 Z=customer + row 3 H=customer)' (SumP $rows 'debit') (QScalar ("SELECT SUM(AmountTOTAL) FROM tblBizFinanceJournal WHERE JournalIsDeleted=False AND ((RowTypeID=1 AND ZcardID=$cid) OR (RowTypeID=3 AND HcardID=$cid))" + $jw)) 0.01 'report' 'SQL'
  Add-Check 'ledger credit vs SQL SUM (row 9 Z=customer + row 2 H=customer)' (SumP $rows 'credit') (QScalar ("SELECT SUM(AmountTOTAL) FROM tblBizFinanceJournal WHERE JournalIsDeleted=False AND ((RowTypeID=9 AND ZcardID=$cid) OR (RowTypeID=2 AND HcardID=$cid))" + $jw)) 0.01 'report' 'SQL'
}

function Do-Case {
  if ($Case -lt 0) { throw '-Case <CaseID> required' }
  $cid = Root-Case $Case
  if (-not $script:Cases.ContainsKey($cid)) { throw "Case $Case not found" }
  $c = $script:Cases[$cid]
  New-Result ("מצב חשבון תיק {0} (מס׳ {1}): {2}" -f $cid,$c.Num,$c.Name)
  if ($cid -ne $Case) { Add-Note "תיק $Case הוא תת-תיקיה; מוצג תיק האב $cid." }
  $subs = @($script:Cases.Values | Where-Object { $_.SueKind -eq 77 -and $_.Id -ne $cid -and (Root-Case $_.Id) -eq $cid } | ForEach-Object { $_.Id })
  Add-Sum 'לקוח' "$($c.CustomerID) $(CustName $c.CustomerID)"; Add-Sum 'סטטוס' $c.Status; Add-Sum 'נפתח' (Ds $c.Open); Add-Sum 'נסגר' (Ds $c.Close); Add-Sum 'תתי-תיקיות' $subs.Count
  $inc = @(Get-IncomeLines $false | Where-Object { $_.Doc.CaseID -eq $cid })
  Add-Sum 'שכ"ט נטו (חשבוניות פחות זיכויים)' (SumP $inc 'Net'); Add-Sum 'מע"מ' (SumP $inc 'Vat'); Add-Sum 'שכ"ט ברוטו' (SumP $inc 'Gross')
  # a payment of a pure deposit document (IsDep, no fees) is trust money, not a collected fee; the deposit part of a mixed document is subtracted from the total
  $pays = @($script:Pays | Where-Object { $_.CaseID -eq $cid -and $_.Flag -eq 1 -and (Pay-Counts $_) -and $_.InvoiceID -gt 0 -and $script:DocById.ContainsKey($_.InvoiceID) -and $script:DocById[$_.InvoiceID].Type -in 3,4 -and -not ($script:DocById[$_.InvoiceID].Type -eq 3 -and $script:DocById[$_.InvoiceID].IsDep -and $script:DocById[$_.InvoiceID].Net -eq 0) })
  $mixedDep = SumP @($script:Docs | Where-Object { $_.CaseID -eq $cid -and $_.Status -eq 'produced' -and $_.Type -eq 3 -and $_.IsDep -and $_.Net -gt 0 }) 'Exempt'
  Add-Sum 'שכ"ט שנגבה' ((SumP $pays 'Amount') - $mixedDep)
  foreach ($g in ($pays | Group-Object PayTypeName)) { Add-Sum "  נגבה: $($g.Name)" (SumP $g.Group 'Amount') }
  $tr = Trust-ForCase $cid
  Add-Sum 'פקדון נכנס' $tr.In; Add-Sum 'פקדון יצא ללקוח' $tr.Out; Add-Sum 'שכ"ט ששולם מהפקדון' $tr.FeeFromDep; Add-Sum 'יתרת פקדון' $tr.Balance
  $openD = @((Get-OpenDebts) | Where-Object { $_.Doc.CaseID -eq $cid })
  Add-Sum 'חוב פתוח' (SumP $openD 'Open')
  $unRc = @($script:UnappliedList | Where-Object { $_.CaseID -eq $cid })
  if ($unRc.Count) { Add-Warn ("קבלות שאינן מקושרות לאף חשבונית מס ולכן לא נוכו מהחוב הפתוח: {0}. בליגל החשבונית נשארת פתוחה עד שמקשרים (הפק חשבונית מהתשלום, או חן תואם)" -f ((@($unRc | ForEach-Object { $_.Text })) -join ', ')) }
  $rows = foreach ($o in $openD) { [ordered]@{ id = $o.Doc.Id; doc = (DocRef $o.Doc); date = $o.Doc.Date; gross = $o.Gross; credited = $o.Credited; paid = ($o.Paid + $o.Allocated); open = $o.Open; days = [int]($script:AsOfD - $o.Doc.Date.Date).TotalDays } }
  Add-Section 'open' 'חובות פתוחים' ([ordered]@{ id = 'ID'; doc = 'מסמך'; date = 'תאריך'; gross = 'ברוטו'; credited = 'זוכה'; paid = 'שולם'; open = 'פתוח'; days = 'ימים' }) $rows
  $docs = @($script:Docs | Where-Object { $_.CaseID -eq $cid } | Sort-Object Date, Id)
  Add-Section 'docs' 'מסמכי התיק' $script:DocCols @($docs | ForEach-Object { Doc-Row $_ })
  $mv = New-Object System.Collections.ArrayList
  foreach ($d in ($docs | Where-Object { Is-DepIn $_ })) { [void]$mv.Add([pscustomobject]@{ date = $d.Date; kind = $(if ($d.Type -eq 13) { 'קבלת פקדון' } else { 'פקדון בחשבונית מס/קבלה' }); ref = (DocRef $d); method = ''; inAmt = (Dep-Amount $d); outAmt = [decimal]0; ord = 0 }) }
  foreach ($p in ($script:Pays | Where-Object { $_.CaseID -eq $cid -and (Pay-Counts $_) -and ($_.Flag -eq -1 -or ($_.Flag -eq 1 -and $_.PayType -eq 5)) })) { [void]$mv.Add([pscustomobject]@{ date = $p.Date; kind = $(if ($p.Flag -eq -1) { 'העברה ללקוח' } else { 'שכ"ט מפקדון' }); ref = $(if ($p.InvoiceID) { DocRef $script:DocById[$p.InvoiceID] } else { "פעולה $($p.ActID)" }); method = $p.PayTypeName; inAmt = [decimal]0; outAmt = $p.Amount; ord = 1 }) }
  $bal = [decimal]0; $rows = foreach ($m in ($mv | Sort-Object @{ e = { ([datetime]$_.date).Date } }, ord)) { $bal += $m.inAmt - $m.outAmt; [ordered]@{ date = $m.date; kind = $m.kind; ref = $m.ref; method = $m.method; inAmt = $m.inAmt; outAmt = $m.outAmt; balance = $bal } }
  Add-Section 'trust' 'תנועות פקדון' ([ordered]@{ date = 'תאריך'; kind = 'תנועה'; ref = 'אסמכתא'; method = 'אמצעי'; inAmt = 'נכנס'; outAmt = 'יצא'; balance = 'יתרה' }) $rows
  foreach ($p in @($script:Pays | Where-Object { $_.CaseID -eq $cid -and $_.Suspicious -and -not $_.Deleted })) { Add-Warn ("תשלום חשוד PayID {0}: {1} {2} (מעל 10,000,000; {3})" -f $p.Id,(FV $p.Amount),$p.PayTypeName,$(if ($IncludeSuspicious) { 'נכלל' } else { 'לא נכלל בסכומים; -IncludeSuspicious לכלול' })) }
  $jt = SumP @($script:Jour | Where-Object { $_.Row -eq 1 -and $script:DocById.ContainsKey($_.DocID) -and $script:DocById[$_.DocID].CaseID -eq $cid }) 'Total'
  # the journal rows of deposit documents (IsDep) carry the exempt deposit part in the same totals; the income lines exclude it, so it is added back here
  $incAll = @(Get-IncomeLines $true | Where-Object { $_.Doc.CaseID -eq $cid })
  Add-Check 'case fees as issued (tblBizInvoice, incl. the deposit line of deposit documents) vs journal RowType 1 of the case documents' ((SumP $incAll 'Gross') + (SumP $incAll 'DepPart')) $jt 0.01 'invoices' 'journal'
  $j2d = SumP @($script:Jour | Where-Object { $_.Row -eq 2 -and -not $_.Deleted -and $script:DocById.ContainsKey($_.DocID) -and $script:DocById[$_.DocID].CaseID -eq $cid -and $script:DocById[$_.DocID].Type -eq 3 -and $script:DocById[$_.DocID].IsDep -and $script:DocById[$_.DocID].Status -eq 'produced' }) 'Total'
  Add-Check 'deposit in (tblBizInvoice type 13 + deposit line of type 3) vs journal RowType 9 + RowType 2 of deposit tax invoice/receipts' $tr.In ((SumP @($script:Jour | Where-Object { $_.Row -eq 9 -and $script:DocById.ContainsKey($_.DocID) -and $script:DocById[$_.DocID].CaseID -eq $cid -and $script:DocById[$_.DocID].Status -eq 'produced' }) 'Total') + $j2d) 0.01 'invoices' 'journal'
}

# ---------------- reports ----------------
function Rep-Debtors {
  New-Result ("חייבים - חובות פתוחים נכון ל-{0}" -f (Ds $script:AsOfD))
  Add-Filter 'asOf' (Ds $script:AsOfD); Add-CommonFilters
  $flt = { param($d) $d.Date.Date -le $script:AsOfD -and (InRange $d.Date) -and (Cust-Match $d.CustomerID) -and (Case-Match $d.CaseID) }
  $sel = @((Get-OpenDebts) | Where-Object { & $flt $_.Doc })
  $b = [ordered]@{ '0-30' = [decimal]0; '31-60' = [decimal]0; '61-90' = [decimal]0; '90+' = [decimal]0 }
  $rows = foreach ($o in $sel) {
    $days = [int]($script:AsOfD - $o.Doc.Date.Date).TotalDays
    $bk = $(if ($days -le 30) { '0-30' } elseif ($days -le 60) { '31-60' } elseif ($days -le 90) { '61-90' } else { '90+' }); $b[$bk] += $o.Open
    [ordered]@{ customer = (DocCust $o.Doc); customerId = $o.Doc.CustomerID; caseNum = (CaseNum $o.Doc.CaseID); id = $o.Doc.Id; doc = (DocRef $o.Doc); date = $o.Doc.Date; gross = $o.Gross; credited = $o.Credited; paid = ($o.Paid + $o.Allocated); open = $o.Open; days = $days; bucket = $bk; note = $o.How }
  }
  $rows = @($rows | Sort-Object { $_.customer }, { $_.date })
  Add-Section 'open' 'מסמכים פתוחים' ([ordered]@{ customer = 'לקוח'; customerId = 'מס׳ לקוח'; caseNum = 'תיק'; id = 'ID'; doc = 'מסמך'; date = 'תאריך'; gross = 'ברוטו'; credited = 'זוכה'; paid = 'שולם'; open = 'פתוח'; days = 'ימים'; bucket = 'גיול'; note = 'הערה' }) $rows ([ordered]@{ customer = 'סה"כ'; gross = (SumP $rows 'gross'); credited = (SumP $rows 'credited'); paid = (SumP $rows 'paid'); open = (SumP $rows 'open') })
  $cr = foreach ($g in ($rows | Group-Object { $_.customerId })) { $x = [ordered]@{ customer = $g.Group[0].customer; customerId = [int]$g.Name; docs = $g.Count; '0-30' = [decimal]0; '31-60' = [decimal]0; '61-90' = [decimal]0; '90+' = [decimal]0; total = [decimal]0 }; foreach ($r in $g.Group) { $x[$r.bucket] += $r.open; $x.total += $r.open }; $x }
  Add-Section 'byCustomer' 'לפי לקוח וגיול' ([ordered]@{ customer = 'לקוח'; customerId = 'מס׳ לקוח'; docs = 'מסמכים'; '0-30' = '0-30'; '31-60' = '31-60'; '61-90' = '61-90'; '90+' = '90+'; total = 'סה"כ' }) @($cr | Sort-Object { -$_.total }) ([ordered]@{ customer = 'סה"כ'; docs = @($rows).Count; '0-30' = $b['0-30']; '31-60' = $b['31-60']; '61-90' = $b['61-90']; '90+' = $b['90+']; total = (SumP $rows 'open') })
  foreach ($k in $b.Keys) { Add-Sum "גיול $k" $b[$k] }; Add-Sum 'סה"כ פתוח' (SumP $rows 'open'); Add-Sum 'מסמכים פתוחים' @($rows).Count
  if ($script:Unapplied -gt 0) { Add-Warn ("קבלות (סוג 4) שאינן מקושרות לאף חשבונית מס, ולכן לא נוכו מהחוב הפתוח: {0} ({1}). בליגל החשבונית נשארת פתוחה עד שמקשרים (הפק חשבונית מהתשלום, או חן תואם)" -f (FV $script:Unapplied), (@($script:UnappliedList | ForEach-Object { $_.Text }) -join ', ')) }
  if ($script:UnappliedCredit -gt 0) { Add-Warn ("זיכויים (סוג 2) לא מקושרים שלא נמצאה להם חשבונית מס פתוחה של אותו לקוח (כנראה זיכוי לחשבונית מס/קבלה ששולמה): {0}" -f (FV $script:UnappliedCredit)) }
  Add-Note 'פתוח = ברוטו פחות זיכויים מקושרים (סוג 2, InvoiceParentID) פחות תקבולים (TotalPay של חשבונית מס/קבלה, קבלות מקושרות). זיכויים בלי InvoiceParentID מוקצים FIFO (קבלות לא מקושרות לא מנוכות, אלא מדווחות באזהרה) לחשבוניות המס הפתוחות של אותו לקוח (מסומן בעמודת הערה). גיול לפי תאריך המסמך.'
  # deal accounts (tblBizBillSlip): a demand for payment, not a tax document; open until a tax invoice is produced from it (tblBizInvoiceSlipLink, Payed)
  $slipsOpen = @($script:Slips | Where-Object { -not $_.Deleted -and $_.Total -gt 0 -and $_.Date -and $_.Date.Date -le $script:AsOfD -and (InRange $_.Date) -and (Cust-Match $_.CustomerID) -and (Case-Match $_.CaseID) -and ($_.Total - $_.Payed) -gt 0.009 })
  $srows = foreach ($s in ($slipsOpen | Sort-Object Date)) {
    $days = [int]($script:AsOfD - $s.Date.Date).TotalDays
    [ordered]@{ customer = (CustName $s.CustomerID); customerId = $s.CustomerID; caseNum = (CaseNum $s.CaseID); id = $s.Id; slip = $s.Num; date = $s.Date; total = $s.Total; payed = $s.Payed; open = ($s.Total - $s.Payed); days = $days }
  }
  Add-Section 'dealAccounts' 'חשבונות עסקה פתוחים (דרישת תשלום, לא מסמך מס; לא נכללים בסה"כ החובות)' ([ordered]@{ customer = 'לקוח'; customerId = 'מס׳ לקוח'; caseNum = 'תיק'; id = 'SlipID'; slip = 'ח.עסקה'; date = 'תאריך'; total = 'סכום'; payed = 'הותאם'; open = 'פתוח'; days = 'ימים' }) @($srows) ([ordered]@{ customer = 'סה"כ'; total = (SumP @($srows) 'total'); payed = (SumP @($srows) 'payed'); open = (SumP @($srows) 'open') })
  Add-Sum 'חשבונות עסקה פתוחים' @($srows).Count; Add-Sum 'סכום חשבונות עסקה פתוחים' (SumP @($srows) 'open')
  if ($CustomerId -lt 0 -and $Case -lt 0) {
    Add-Check 'open deal accounts (report) vs SQL COUNT(tblBizBillSlip not deleted, SlipTotal>Payed)' @($srows).Count (QScalar ("SELECT COUNT(*) FROM tblBizBillSlip WHERE IsDeleted=False AND SlipTotal>0 AND SlipTotal-Payed>0.009 AND SlipDate<$(JDate $script:AsOfD.AddDays(1))" + (JWhere 'SlipDate'))) 0 'report' 'SQL'
  }
  Add-Note 'חשבון עסקה (tblBizBillSlip, נוצר מחיובים שהוגשו בתיק) מתגלגל לחשבונית מס דרך tblBizInvoiceSlipLink ו-Payed; אין לו שורת יומן ולא מספר מס. מוצג בנפרד ולא נספר כחוב.'
  Add-Note 'קבלה (סוג 4) וקבלה זמנית (5) סוגרות חוב רק כשחשבונית מס הופקה ממנה (InvoiceParentID של החשבונית = הקבלה, InvoiceParentPayID = התשלום). קבלה שאין חשבונית שהופקה ממנה אינה מנוכה מהחוב ומופיעה באזהרה (ליגל לא מקצה אותה לחשבונית). חשבונית מס שבוטלה בזיכוי (IsDeleted) לא נחשבת חוב.'
  # check 1 (journal): tax invoices type 1 incl. linked credit notes, taken from the journal, minus FIFO credits and receipts applied = open of type 1
  $all = @((Get-OpenDebts -IncludeSettled) | Where-Object { $_.Doc.Type -eq 1 -and (& $flt $_.Doc) })
  $ids1 = @{}; foreach ($o in $all) { $ids1[$o.Doc.Id] = 1 }
  $jb = [decimal]0
  foreach ($j in ($script:Jour | Where-Object { $_.Row -eq 1 -and -not $_.Deleted -and $script:DocById.ContainsKey($_.DocID) })) { $d = $script:DocById[$j.DocID]; if ($ids1.ContainsKey($d.Id) -or ($d.Type -eq 2 -and $d.Status -eq 'produced' -and $ids1.ContainsKey($d.ParentID))) { $jb += $j.Total } }
  $rcp = [decimal]0; foreach ($o in $all) { $rcp += $o.Paid + $o.Allocated + $o.CreditFifo }
  Add-Check 'tax invoices (type 1): journal RowType 1 incl. linked credits - FIFO credits - receipts = open (type 1)' ($jb - $rcp) (SumP @($sel | Where-Object { $_.Doc.Type -eq 1 }) 'Open') 0.01 'journal-receipts' 'report'
  # check 2 (SQL): tax invoice/receipt type 3: TotalSub - TotalPay over produced docs (no credit note is linked to a live type-3 doc in this data)
  if ($CustomerId -lt 0 -and $Case -lt 0) {
    $w = @('InvoiceTypeID=3','IsProduced=True','IsDeleted=False',"InvoiceDate<$(JDate $script:AsOfD.AddDays(1))") + (JRange 'InvoiceDate')
    $c3 = SumP @((Get-OpenDebts -IncludeSettled) | Where-Object { $_.Doc.Type -eq 3 -and (& $flt $_.Doc) }) 'Credited'
    Add-Check 'tax invoice/receipts (type 3): open vs SQL SUM(TotalSub-TotalPay) - linked credits' (SumP @($sel | Where-Object { $_.Doc.Type -eq 3 }) 'Open') ((D (QScalar ("SELECT SUM(TotalSub-TotalPay) FROM tblBizInvoice WHERE " + ($w -join ' AND ')))) - $c3 + (D (QScalar ("SELECT SUM(p.TotalPay) FROM tblBizPayments p INNER JOIN tblBizInvoice i ON p.InvoiceID=i.InvoiceID WHERE p.PayIsDeleted=True AND i.InvoiceTypeID=3 AND i.IsProduced=True AND i.IsDeleted=False AND i.InvoiceDate<$(JDate $script:AsOfD.AddDays(1)) AND i.InvoiceID IN (SELECT InvoiceParentID FROM tblBizInvoice WHERE InvoiceTypeID=2 AND IsProduced=True)")))) 0.01 'report' 'SQL'
  }
}

function Rep-Cashflow {
  New-Result 'תזרים מזומנים לפי חודש (לפי CheckDate)'
  Add-Filter 'asOf' (Ds $script:AsOfD); Add-Filter 'includeSuspicious' $(if ($IncludeSuspicious) { 'yes' }); Add-CommonFilters
  $ps = @($script:Pays | Where-Object { (Pay-Counts $_) -and $_.Date -and (InRange $_.Date) -and (Cust-Match $_.CustomerID) -and (Case-Match $_.CaseID) })
  $m = @{}
  foreach ($p in $ps) {
    $k = Ym $p.Date; if (-not $m.ContainsKey($k)) { $m[$k] = [ordered]@{ month = $k; inFees = [decimal]0; inTrust = [decimal]0; inActual = [decimal]0; inFuture = [decimal]0; outActual = [decimal]0; outFuture = [decimal]0; net = [decimal]0 } }
    $x = $m[$k]; $fut = $p.Date.Date -gt $script:AsOfD
    if ($p.Flag -eq 1) {
      if ($p.InvoiceID -gt 0 -and $script:DocById.ContainsKey($p.InvoiceID) -and $script:DocById[$p.InvoiceID].Type -eq 13) { $x.inTrust += $p.Amount } else { $x.inFees += $p.Amount }
      if ($fut) { $x.inFuture += $p.Amount } else { $x.inActual += $p.Amount }; $x.net += $p.Amount
    } else { if ($fut) { $x.outFuture += $p.Amount } else { $x.outActual += $p.Amount }; $x.net -= $p.Amount }
  }
  $rows = @($m.Keys | Sort-Object | ForEach-Object { $m[$_] })
  $tot = [ordered]@{ month = 'סה"כ' }; foreach ($k in 'inFees','inTrust','inActual','inFuture','outActual','outFuture','net') { $tot[$k] = SumP $rows $k }
  Add-Section 'months' 'תזרים חודשי' ([ordered]@{ month = 'חודש'; inFees = 'נכנס שכ"ט/אחר'; inTrust = 'נכנס פקדון'; inActual = 'נכנס בפועל'; inFuture = 'נכנס עתידי'; outActual = 'יצא בפועל'; outFuture = 'יצא עתידי'; net = 'נטו' }) $rows $tot
  Add-Sum 'נכנס בפועל' $tot.inActual; Add-Sum 'נכנס עתידי (תאריך פירעון אחרי AsOf)' $tot.inFuture; Add-Sum 'יצא בפועל' $tot.outActual; Add-Sum 'יצא עתידי' $tot.outFuture; Add-Sum 'נטו' $tot.net
  foreach ($p in @($script:Pays | Where-Object { $_.Suspicious -and -not $_.Deleted })) { Add-Warn ("תשלום חשוד PayID {0} ({1}, {2}): {3} - {4}" -f $p.Id,$(if ($p.Flag -eq 1) { 'נכנס' } else { 'יצא' }),(Ds $p.Date),(FV $p.Amount),$(if ($IncludeSuspicious) { 'נכלל' } else { 'לא נכלל' })) }
  $nd = @($script:Pays | Where-Object { (Pay-Counts $_) -and -not $_.Date }).Count; if ($nd) { Add-Warn "$nd תשלומים בלי CheckDate לא נכללו" }
  Add-Note '"נכנס שכ"ט/אחר" כולל גם "תשלום מפקדון" (PayType 5), שהוא קיזוז מכספי פקדון ולא כסף חדש. "יצא" = תשלומים יוצאים (InOutFlag=-1), בעיקר העברות פיצוי ללקוח מהפקדון.'
  Add-Note 'תשלומים מחוקים (PayIsDeleted), תשלומים של טיוטות ושל מסמכים מבוטלים לא נכללים. שיקים של קבלה זמנית שהומרו לחשבונית מס/קבלה מסומנים מחוקים בליגל ונספרים פעם אחת דרך המסמך החדש.'
  if ($CustomerId -lt 0 -and $Case -lt 0) {
    $w = @('p.PayIsDeleted=False', '(i.InvoiceID IS NULL OR (i.IsProduced=True AND i.IsDeleted=False))', 'p.CheckDate IS NOT NULL'); if (-not $IncludeSuspicious) { $w += '(p.TotalPay IS NULL OR Abs(p.TotalPay)<=10000000)' }; $w += JRange 'p.CheckDate'
    Add-Check 'money in (report) vs SQL SUM over tblBizPayments' ($tot.inActual + $tot.inFuture) (QScalar ("SELECT SUM(p.TotalPay) FROM tblBizPayments p LEFT JOIN tblBizInvoice i ON p.InvoiceID=i.InvoiceID WHERE p.InOutFlag=1 AND " + ($w -join ' AND '))) 0.01 'report' 'SQL'
    Add-Check 'money out (report) vs SQL SUM over tblBizPayments' ($tot.outActual + $tot.outFuture) (QScalar ("SELECT SUM(p.TotalPay) FROM tblBizPayments p LEFT JOIN tblBizInvoice i ON p.InvoiceID=i.InvoiceID WHERE p.InOutFlag=-1 AND " + ($w -join ' AND '))) 0.01 'report' 'SQL'
  }
  $docPaid = [decimal]0; $payRows = [decimal]0
  foreach ($d in ($script:Docs | Where-Object { $_.Status -eq 'produced' -and $_.Type -in 3,4,13 -and (InRange $_.Date) -and (Cust-Match $_.CustomerID) -and (Case-Match $_.CaseID) })) { $docPaid += $d.Paid; $payRows += (SumP @($script:Pays | Where-Object { $_.InvoiceID -eq $d.Id -and -not $_.Deleted }) 'Amount') + (Get-RefundedPaid $d) }
  Add-Check 'receipt documents in period (types 3,4,13 by InvoiceDate): TotalPay (tblBizInvoice) vs their payment rows' $docPaid $payRows 0.01 'documents' 'payments'
  if ([math]::Abs($docPaid - $payRows) -gt 0.01) { Add-Warn ('הפרש TotalPay מול שורות תשלום נובע מ: ' + ((Get-PayMismatch | Where-Object { (InRange $_.Date) -and (Cust-Match $_.CustomerID) -and (Case-Match $_.CaseID) } | ForEach-Object { "{0} (InvoiceID {1}): TotalPay {2}, תשלומים {3}" -f (DocRef $_),$_.Id,(FV $_.Paid),(FV $_.PayRows) }) -join '; ')) }
}

function Rep-Income {
  $by = $(if ($By) { $By } else { 'month' })
  New-Result ("הכנסות לפי {0}{1}" -f $by,$(if ($AsIssued) { ' (כפי שהופקו)' } else { '' }))
  Add-Filter 'by' $by; Add-Filter 'asIssued' $(if ($AsIssued) { 'yes' }); Add-CommonFilters
  $ls = @(Get-IncomeLines ([bool]$AsIssued) | Where-Object { (InRange $_.Date) -and (Cust-Match $_.Doc.CustomerID) -and (Case-Match $_.Doc.CaseID) })
  $g = @{}
  foreach ($l in $ls) {
    $k = switch ($by) { 'month' { Ym $l.Date } 'year' { "$($l.Date.Year)" } 'customer' { "$($l.Doc.CustomerID)" } 'case' { "$($l.Doc.CaseID)" } }
    if (-not $g.ContainsKey($k)) { $lab = switch ($by) { 'customer' { DocCust $l.Doc } 'case' { CaseLabel $l.Doc.CaseID } default { '' } }; $g[$k] = [ordered]@{ key = $k; label = $lab; docs = 0; credits = 0; net = [decimal]0; vat = [decimal]0; exempt = [decimal]0; gross = [decimal]0; creditGross = [decimal]0 } }
    $x = $g[$k]; if ($l.Sign -lt 0) { $x.credits++; $x.creditGross += $l.Gross } else { $x.docs++ }
    $x.net += $l.Net; $x.vat += $l.Vat; $x.exempt += $l.Exempt; $x.gross += $l.Gross
  }
  $rows = @($g.Values); if ($by -in 'month','year') { $rows = @($rows | Sort-Object { $_.key }) } else { $rows = @($rows | Sort-Object { -$_.gross }) }
  $tot = [ordered]@{ key = 'סה"כ'; docs = (CountSum $rows 'docs'); credits = (CountSum $rows 'credits') }; foreach ($k in 'net','vat','exempt','gross','creditGross') { $tot[$k] = SumP $rows $k }
  $cols = [ordered]@{ key = $by }; if ($by -in 'customer','case') { $cols['label'] = 'שם' }; foreach ($k in 'docs','credits','net','vat','exempt','gross','creditGross') { $cols[$k] = @{ docs = 'מסמכים'; credits = 'זיכויים'; net = 'נטו'; vat = 'מע"מ'; exempt = 'פטור'; gross = 'ברוטו'; creditGross = 'מתוכו זיכויים' }[$k] }
  Add-Section 'income' 'הכנסות (חשבונית מס + חשבונית מס/קבלה, פחות זיכויים)' $cols $rows $tot
  Add-Sum 'נטו' $tot.net; Add-Sum 'מע"מ' $tot.vat; Add-Sum 'ברוטו' $tot.gross
  $yr = foreach ($y in ($ls | Group-Object { $_.Date.Year } | Sort-Object Name)) { [ordered]@{ year = [int]$y.Name; type3docs = @($y.Group | Where-Object { $_.Doc.Type -eq 3 }).Count; type3gross = (SumP @($y.Group | Where-Object { $_.Doc.Type -eq 3 }) 'Gross'); type1docs = @($y.Group | Where-Object { $_.Doc.Type -eq 1 }).Count; type1gross = (SumP @($y.Group | Where-Object { $_.Doc.Type -eq 1 }) 'Gross'); credits = (SumP @($y.Group | Where-Object { $_.Doc.Type -eq 2 }) 'Gross'); net = (SumP $y.Group 'Net'); vat = (SumP $y.Group 'Vat'); gross = (SumP $y.Group 'Gross') } }
  Add-Section 'byYear' 'סיכום שנתי לפי סוג מסמך' ([ordered]@{ year = 'שנה'; type3docs = 'מס/קבלה'; type3gross = 'ברוטו מס/קבלה'; type1docs = 'חשב׳ מס'; type1gross = 'ברוטו חשב׳ מס'; credits = 'זיכויים'; net = 'נטו'; vat = 'מע"מ'; gross = 'סה"כ ברוטו' }) @($yr)
  if (-not $AsIssued) { Add-Note 'מסמכים מבוטלים והזיכויים שביטלו אותם לא נכללים (תצוגה נטו). -AsIssued מציג כפי שהופקו, כמו היומן.' }
  Add-Note 'קבלות פקדון (סוג 13) אינן הכנסה ולא נכללות (דוח trust). קבלות (4) וקבלות זמניות (5) אינן מסמכי הכנסה (סכומי חשבונית 0). שורת פקדון בחשבונית מס או מס/קבלה (IsDep, TotalIvaExempled) היא כספי נאמנות ומנוכה מההכנסה; פקדון בטור החייב (CostDep) נחשב הכנסה עם מע"מ, כמו שליגל רושם.'
  $ai = @(Get-IncomeLines $true | Where-Object { (InRange $_.Date) -and (Cust-Match $_.Doc.CustomerID) -and (Case-Match $_.Doc.CaseID) })
  $jr = @($script:Jour | Where-Object { $_.Row -eq 1 -and -not $_.Deleted -and (InRange $_.Date) -and $script:DocById.ContainsKey($_.DocID) -and (Cust-Match $script:DocById[$_.DocID].CustomerID) -and (Case-Match $script:DocById[$_.DocID].CaseID) })
  # journal rows of deposit documents (IsDep): the exempt deposit part is trust money and is taken out of the income comparison
  $jsum = $(if ($CustomerId -lt 0 -and $Case -lt 0) { (D (QScalar ("SELECT SUM(AmountTOTAL) FROM tblBizFinanceJournal WHERE RowTypeID=1 AND JournalIsDeleted=False" + (JWhere 'JournalDate')))) - (D (QScalar ("SELECT SUM(j.AmountIvaExampled) FROM tblBizFinanceJournal AS j INNER JOIN tblBizInvoice AS i ON j.HeshbonitID=i.InvoiceID WHERE j.RowTypeID=1 AND j.JournalIsDeleted=False AND i.IsDep=True" + (JWhere 'j.JournalDate')))) } else { (SumP $jr 'Total') - (SumP @($jr | Where-Object { $script:DocById[$_.DocID].IsDep }) 'Exempt') })
  Add-Check 'gross as issued (tblBizInvoice) vs journal RowType 1 SUM(AmountTOTAL)' (SumP $ai 'Gross') $jsum 0.01 'invoices' 'journal'
  Add-Check 'VAT as issued (tblBizInvoice) vs journal RowType 1 AmountIVA' (SumP $ai 'Vat') (SumP $jr 'Vat') 0.01 'invoices' 'journal'
  if (-not $AsIssued) { Add-Sum 'הפרש מול כפי-שהופקו (ביטול וזיכוי בתקופות שונות)' ((SumP $ls 'Gross') - (SumP $ai 'Gross')) }
}

function Rep-Vat {
  New-Result ("דוח מע""מ {0} (כפי שהופקו)" -f $(if ($Period -eq 'bimonthly') { 'דו-חודשי' } else { 'חודשי' }))
  Add-Filter 'period' $Period; Add-RangeFilters
  $ls = @(Get-IncomeLines $true | Where-Object { (InRange $_.Date) })
  $g = @{}
  foreach ($l in $ls) {
    $k = PeriodKey $l.Date
    if (-not $g.ContainsKey($k)) { $g[$k] = [ordered]@{ period = $k; docs = 0; credits = 0; taxable = [decimal]0; exempt = [decimal]0; vat = [decimal]0; gross = [decimal]0; vatCalc = [decimal]0; rates = '' } }
    $x = $g[$k]; if ($l.Sign -lt 0) { $x.credits++ } else { $x.docs++ }
    $x.taxable += $l.Net; $x.exempt += $l.Exempt; $x.vat += $l.Vat; $x.gross += $l.Gross; $x.vatCalc += [math]::Round($l.Net * [decimal]$l.Doc.Rate, 2)
    $rs = @($x.rates -split ',' | Where-Object { $_ }); if ($rs -notcontains "$($l.Doc.Rate)") { $x.rates = (@($rs) + "$($l.Doc.Rate)") -join ',' }
  }
  $rows = @($g.Keys | Sort-Object | ForEach-Object { $g[$_] })
  $tot = [ordered]@{ period = 'סה"כ'; docs = (CountSum $rows 'docs'); credits = (CountSum $rows 'credits') }; foreach ($k in 'taxable','exempt','vat','gross','vatCalc') { $tot[$k] = SumP $rows $k }
  Add-Section 'vat' 'עסקאות ומע"מ עסקאות' ([ordered]@{ period = 'תקופה'; docs = 'מסמכים'; credits = 'זיכויים'; taxable = 'עסקאות חייבות'; exempt = 'עסקאות פטורות'; vat = 'מע"מ עסקאות'; gross = 'ברוטו'; vatCalc = 'מע"מ מחושב'; rates = 'שיעור' }) $rows $tot
  $dep = @($script:Docs | Where-Object { $_.Type -eq 13 -and $_.Status -eq 'produced' -and (InRange $_.Date) })
  $depInv = @($script:Docs | Where-Object { $_.IsDep -and $_.Type -in 1,3 -and $_.Status -eq 'produced' -and (InRange $_.Date) })
  Add-Sum 'עסקאות חייבות' $tot.taxable; Add-Sum 'עסקאות פטורות' $tot.exempt; Add-Sum 'מע"מ עסקאות' $tot.vat; Add-Sum 'קבלות פקדון בתקופה (לא עסקה, לידיעה)' ((SumP $dep 'Gross') + (SumP $depInv 'Exempt'))
  Add-Note 'הדוח לפי מסמכים כפי שהופקו ולפי תאריך המסמך: חשבונית שבוטלה נשארת בחודש הפקתה, והזיכוי שביטל אותה נרשם בשלילה בחודש שלו (כמו ביומן). טיוטות לא נכללות. מסמכים: חשבונית מס (1), חשבונית מס/קבלה (3), זיכוי (2, שלילי).'
  Add-Note 'קבלות פקדון (13) הן כספי נאמנות (TotalIvaExempled) ואינן עסקה פטורה; מוצגות לידיעה בלבד. "מע"מ מחושב" = נטו × IvaValue של כל מסמך (בדיקת עיגול).'
  $jr = @($script:Jour | Where-Object { $_.Row -eq 1 -and -not $_.Deleted -and (InRange $_.Date) })
  Add-Check 'output VAT (tblBizInvoice) vs journal RowType 1 AmountIVA' $tot.vat (SumP $jr 'Vat') 0.01 'invoices' 'journal'
  Add-Check 'taxable sales (tblBizInvoice TotalNoIva) vs journal RowType 1 Amount' $tot.taxable (SumP $jr 'Net') 0.01 'invoices' 'journal'
  Add-Check 'VAT vs net x IvaValue (rounding; tolerance 0.01 per document)' $tot.vat $tot.vatCalc ([math]::Max(0.05, 0.01 * @($ls).Count)) 'VAT' 'calculated'
}

function Rep-Trust {
  New-Result ("פקדונות / כספי נאמנות לפי תיק (נכון ל-{0})" -f (Ds $script:AsOfD))
  Add-Filter 'asOf' (Ds $script:AsOfD); Add-Filter 'holdDays' $HoldDays; Add-Filter 'includeSuspicious' $(if ($IncludeSuspicious) { 'yes' }); Add-CommonFilters
  $cases = @(@($script:Docs | Where-Object { Is-DepIn $_ } | ForEach-Object { $_.CaseID }) + @($script:Pays | Where-Object { -not $_.Deleted -and ($_.Flag -eq -1 -or ($_.Flag -eq 1 -and $_.PayType -eq 5)) } | ForEach-Object { $_.CaseID }) | Sort-Object -Unique)
  $rows = New-Object System.Collections.ArrayList
  foreach ($cid in $cases) {
    if (-not (Case-Match $cid)) { continue }
    $cust = $(if ($script:Cases.ContainsKey($cid)) { $script:Cases[$cid].CustomerID } else { 0 })
    if (-not (Cust-Match $cust)) { continue }
    $in = [decimal]0; $out = [decimal]0; $fee = [decimal]0; $last = $null; $susp = $false
    foreach ($d in ($script:Docs | Where-Object { (Is-DepIn $_) -and $_.CaseID -eq $cid -and (InRange $_.Date) -and $_.Date.Date -le $script:AsOfD })) { $in += (Dep-Amount $d); if (-not $last -or $d.Date -gt $last) { $last = $d.Date } }
    foreach ($p in ($script:Pays | Where-Object { $_.CaseID -eq $cid -and -not $_.Deleted -and ($_.Flag -eq -1 -or ($_.Flag -eq 1 -and $_.PayType -eq 5)) })) {
      if ($p.Suspicious) { $susp = $true }
      if (-not (Pay-Counts $p) -or -not $p.Date -or -not (InRange $p.Date) -or $p.Date.Date -gt $script:AsOfD) { continue }
      if ($p.Flag -eq -1) { $out += $p.Amount } else { $fee += $p.Amount }
      if (-not $last -or $p.Date -gt $last) { $last = $p.Date }
    }
    if ($in -eq 0 -and $out -eq 0 -and $fee -eq 0 -and -not $susp) { continue }
    $bal = $in - $out - $fee; $flags = @()
    if ($bal -lt -1) { $flags += 'שלילי' }
    if ($bal -gt 100 -and $last -and ($script:AsOfD - $last.Date).TotalDays -gt $HoldDays) { $flags += "מוחזק מעל $HoldDays יום" }
    if ($susp) { $flags += 'סכום חשוד' }
    if ($cid -le 0) { $flags += 'ללא תיק' }
    [void]$rows.Add([ordered]@{ caseId = $cid; caseNum = (CaseNum $cid); name = (CaseLabel $cid); depositIn = $in; paidOut = $out; feeFromDeposit = $fee; balance = $bal; lastMove = $last; days = $(if ($last) { [int]($script:AsOfD - $last.Date).TotalDays }); flags = ($flags -join ', ') })
  }
  $rows = @($rows | Sort-Object { -[math]::Abs($_.balance) })
  $tot = [ordered]@{ caseNum = 'סה"כ' }; foreach ($k in 'depositIn','paidOut','feeFromDeposit','balance') { $tot[$k] = SumP $rows $k }
  Add-Section 'trust' 'פקדון לפי תיק' ([ordered]@{ caseId = 'CaseID'; caseNum = 'תיק'; name = 'שם'; depositIn = 'פקדון נכנס'; paidOut = 'הועבר ללקוח'; feeFromDeposit = 'שכ"ט מפקדון'; balance = 'יתרה'; lastMove = 'תנועה אחרונה'; days = 'ימים'; flags = 'סימון' }) $rows $tot
  Add-Sum 'תיקים' @($rows).Count; Add-Sum 'פקדון נכנס' $tot.depositIn; Add-Sum 'הועבר ללקוחות' $tot.paidOut; Add-Sum 'שכ"ט ששולם מפקדון' $tot.feeFromDeposit; Add-Sum 'יתרה כוללת' $tot.balance
  Add-Sum 'תיקים ביתרה שלילית' @($rows | Where-Object { $_.flags -match 'שלילי' }).Count; Add-Sum "תיקים עם יתרה מוחזקת מעל $HoldDays יום" @($rows | Where-Object { $_.flags -match 'מוחזק' }).Count
  Add-Note 'פקדון נכנס = קבלות פקדון (סוג 13) + שורת פקדון בחשבונית מס/קבלה (סוג 3, IsDep, TotalIvaExempled). חשבונית מס (סוג 1) על פקדון שלא שולם היא דרישה בלבד ולא נספרת. שחרור מפקדון = פעולה 29 + תשלום יוצא. הסכום ביומן של שחרור שנערך אחרי השמירה עשוי להיות שונה מהתשלום (עריכה לא מעדכנת את שורת התשלום).'
  Add-Note 'יתרה = קבלות פקדון (סוג 13) - תשלומים יוצאים (InOutFlag=-1, לתיק של הפעולה ActID) - שכ"ט ששולם "מפקדון" (PayType 5). יתרה שלילית יכולה לנבוע מתשלום יוצא בלי קבלת פקדון בתיק, משכ"ט מפקדון שנרשם בתיק אחר, או מרישום הפוך.'
  foreach ($p in @($script:Pays | Where-Object { $_.Suspicious -and -not $_.Deleted })) { Add-Warn ("תשלום חשוד PayID {0} בתיק {1}: {2} ({3})" -f $p.Id,(CaseNum $p.CaseID),(FV $p.Amount),$(if ($IncludeSuspicious) { 'נכלל' } else { 'לא נכלל' })) }
  $noCase = @($script:Pays | Where-Object { $_.Flag -eq -1 -and (Pay-Counts $_) -and $_.CaseID -le 0 }); if ($noCase.Count) { Add-Warn ("{0} תשלומים יוצאים ללא תיק, סה""כ {1} (מופיעים בשורה 'ללא תיק')" -f $noCase.Count,(FV (SumP $noCase 'Amount'))) }
  if ($CustomerId -lt 0 -and $Case -lt 0) {
    $j9 = SumP @($script:Jour | Where-Object { $_.Row -eq 9 -and -not $_.Deleted -and (InRange $_.Date) -and $_.Date.Date -le $script:AsOfD }) 'Total'
    $j2d = SumP @($script:Jour | Where-Object { $_.Row -eq 2 -and -not $_.Deleted -and (InRange $_.Date) -and $_.Date.Date -le $script:AsOfD -and $script:DocById.ContainsKey($_.DocID) -and $script:DocById[$_.DocID].Type -eq 3 -and $script:DocById[$_.DocID].IsDep }) 'Total'
    Add-Check 'deposits in (tblBizInvoice type 13 + deposit line of type 3) vs journal RowType 9 + RowType 2 of deposit tax invoice/receipts' $tot.depositIn ($j9 + $j2d) 0.01 'invoices' 'journal'
    $j3 = @($script:Jour | Where-Object { $_.Row -eq 3 -and -not $_.Deleted -and (InRange $_.Date) -and $_.Date.Date -le $script:AsOfD })
    Add-Check 'paid out (tblBizPayments InOutFlag=-1) vs journal RowType 3 (הוצאה)' $tot.paidOut (SumP $j3 'Total') 0.01 'payments' 'journal'
    $od = @(Get-OutJournalDiffs | Where-Object { (InRange $_.Date) -and $_.Date.Date -le $script:AsOfD -and ($IncludeSuspicious -or -not $_.Suspicious) })
    if ($od.Count) {
      $z = @($od | Where-Object { $_.Journal -eq 0 -and $_.HasJournal }); $nj = @($od | Where-Object { -not $_.HasJournal }); $ot = @($od | Where-Object { $_.HasJournal -and $_.Journal -ne 0 })
      Add-Warn ("הפרש מול היומן: {0} תשלומים יוצאים ששורת ההוצאה שלהם ביומן בסכום 0 (סה""כ {1}); {2} תשלומים בלי שורת יומן (סה""כ {3}); {4} בסכום אחר (הפרש {5}). פירוט בדוח control." -f $z.Count,(FV (SumP $z 'Paid')),$nj.Count,(FV (SumP $nj 'Paid')),$ot.Count,(FV ((SumP $ot 'Paid') - (SumP $ot 'Journal'))))
    }
    $s191 = @(Get-OutJournalDiffs | Where-Object { $_.Suspicious -and $_.HasJournal -and $_.Journal -ne 0 })
    foreach ($x in $s191) { Add-Note ("לתשלום החשוד PayID {0} ביומן רשום {1} (כנראה הסכום הנכון)." -f $x.PayIds,(FV $x.Journal)) }
  }
}

function Rep-PayMethods {
  New-Result 'תקבולים לפי אמצעי תשלום'
  Add-Filter 'asOf' (Ds $script:AsOfD); Add-Filter 'includeSuspicious' $(if ($IncludeSuspicious) { 'yes' }); Add-CommonFilters
  $ps = @($script:Pays | Where-Object { (Pay-Counts $_) -and $_.Date -and (InRange $_.Date) -and (Cust-Match $_.CustomerID) -and (Case-Match $_.CaseID) })
  $rows = foreach ($g in ($ps | Group-Object { '{0}|{1:000}' -f (1 - $_.Flag),($_.PayType + 1) } | Sort-Object Name)) {
    $f = $g.Group[0]
    $fees = @($g.Group | Where-Object { -not ($_.InvoiceID -gt 0 -and $script:DocById.ContainsKey($_.InvoiceID) -and $script:DocById[$_.InvoiceID].Type -eq 13) })
    [ordered]@{ dir = $(if ($f.Flag -eq 1) { 'נכנס' } else { 'יצא' }); payType = $f.PayType; method = $f.PayTypeName; count = $g.Count; actual = (SumP @($g.Group | Where-Object { $_.Date.Date -le $script:AsOfD }) 'Amount'); future = (SumP @($g.Group | Where-Object { $_.Date.Date -gt $script:AsOfD }) 'Amount'); fees = (SumP $fees 'Amount'); trust = ((SumP $g.Group 'Amount') - (SumP $fees 'Amount')); total = (SumP $g.Group 'Amount') }
  }
  $rows = @($rows)
  $in = @($rows | Where-Object { $_.dir -eq 'נכנס' })
  Add-Section 'methods' 'לפי אמצעי תשלום' ([ordered]@{ dir = 'כיוון'; payType = 'קוד'; method = 'אמצעי'; count = 'תשלומים'; actual = 'בפועל'; future = 'עתידי'; fees = 'שכ"ט/אחר'; trust = 'פקדון'; total = 'סה"כ' }) $rows ([ordered]@{ dir = 'סה"כ נכנס'; count = (CountSum $in 'count'); actual = (SumP $in 'actual'); future = (SumP $in 'future'); fees = (SumP $in 'fees'); trust = (SumP $in 'trust'); total = (SumP $in 'total') })
  $ptIn = @($ps | Where-Object { $_.Flag -eq 1 } | ForEach-Object { $_.PayType } | Sort-Object -Unique)
  $ym = foreach ($g in ($ps | Where-Object { $_.Flag -eq 1 } | Group-Object { Ym $_.Date } | Sort-Object Name)) { $x = [ordered]@{ month = $g.Name }; foreach ($t in $ptIn) { $x["pt$t"] = SumP @($g.Group | Where-Object { $_.PayType -eq $t }) 'Amount' }; $x['total'] = SumP $g.Group 'Amount'; $x }
  $cols = [ordered]@{ month = 'חודש' }; foreach ($t in $ptIn) { $cols["pt$t"] = $script:PayTypeName[$t] }; $cols['total'] = 'סה"כ'
  Add-Section 'byMonth' 'תקבולים לפי חודש ואמצעי' $cols @($ym)
  Add-Sum 'סה"כ נכנס' (SumP $in 'total'); Add-Sum 'סה"כ יצא' (SumP @($rows | Where-Object { $_.dir -eq 'יצא' }) 'total')
  Add-Note 'לפי CheckDate. "תשלום מפקדון" (5) הוא קיזוז שכ"ט מכספי פקדון ולא כסף חדש. במסד אין תשלומים מסוג 4 (שיק דחוי); שיקים דחויים מזוהים לפי תאריך פירעון עתידי (דוח postdated-cheques). PayType -1 = לא צוין (רק בתשלומים יוצאים).'
  if ($CustomerId -lt 0 -and $Case -lt 0) {
    $w = @('p.PayIsDeleted=False','p.InOutFlag=1','(i.InvoiceID IS NULL OR (i.IsProduced=True AND i.IsDeleted=False))','p.CheckDate IS NOT NULL'); if (-not $IncludeSuspicious) { $w += '(p.TotalPay IS NULL OR Abs(p.TotalPay)<=10000000)' }; $w += JRange 'p.CheckDate'
    $t = Q ("SELECT p.PayType, COUNT(*) AS n, SUM(p.TotalPay) AS s FROM tblBizPayments p LEFT JOIN tblBizInvoice i ON p.InvoiceID=i.InvoiceID WHERE " + ($w -join ' AND ') + " GROUP BY p.PayType")
    $ss = [decimal]0; $nn = 0; foreach ($r in $t.Rows) { $ss += D $r.s; $nn += I $r.n }
    Add-Check 'money in by method vs SQL GROUP BY PayType (sum)' (SumP $in 'total') $ss 0.01 'report' 'SQL'
    Add-Check 'money in by method vs SQL GROUP BY PayType (count)' (CountSum $in 'count') $nn 0 'report' 'SQL'
  }
}

function Rep-Postdated {
  New-Result ("שיקים דחויים / תקבולים עתידיים (פירעון אחרי {0})" -f (Ds $script:AsOfD))
  Add-Filter 'asOf' (Ds $script:AsOfD); Add-CommonFilters
  $ps = @($script:Pays | Where-Object { $_.Flag -eq 1 -and (Pay-Counts $_) -and $_.Date -and $_.Date.Date -gt $script:AsOfD -and (Doc-Known $_) -and (InRange $_.Date) -and (Cust-Match $_.CustomerID) -and (Case-Match $_.CaseID) } | Sort-Object Date, Id)
  $rows = foreach ($p in $ps) { $d = $script:DocById[$p.InvoiceID]; [ordered]@{ due = $p.Date; payId = $p.Id; method = $p.PayTypeName; checkNum = $p.CheckNum; bank = $p.BankName; amount = $p.Amount; doc = (DocRef $d); customer = $(if ($d) { DocCust $d } else { CustName $p.CustomerID }); caseNum = (CaseNum $p.CaseID) } }
  $rows = @($rows)
  Add-Section 'cheques' 'לפי תאריך פירעון' ([ordered]@{ due = 'פירעון'; payId = 'PayID'; method = 'אמצעי'; checkNum = 'מס׳ שיק'; bank = 'בנק'; amount = 'סכום'; doc = 'מסמך'; customer = 'לקוח'; caseNum = 'תיק' }) $rows ([ordered]@{ due = 'סה"כ'; amount = (SumP $rows 'amount') })
  $bm = foreach ($g in ($ps | Group-Object { Ym $_.Date } | Sort-Object Name)) { [ordered]@{ month = $g.Name; count = $g.Count; amount = (SumP $g.Group 'Amount') } }
  Add-Section 'byMonth' 'לפי חודש פירעון' ([ordered]@{ month = 'חודש'; count = 'תשלומים'; amount = 'סכום' }) @($bm)
  $pastTemp = @($script:Pays | Where-Object { (Pay-Counts $_) -and $_.InvoiceID -gt 0 -and $script:DocById.ContainsKey($_.InvoiceID) -and $script:DocById[$_.InvoiceID].Type -eq 5 -and $_.Date -and $_.Date.Date -le $script:AsOfD })
  if ($pastTemp.Count) { Add-Warn ("{0} שיקים בקבלה זמנית שמועד פירעונם עבר ועדיין לא הומרו לחשבונית מס/קבלה (סה""כ {1}; PayID {2})" -f $pastTemp.Count,(FV (SumP $pastTemp 'Amount')),(($pastTemp | ForEach-Object { $_.Id }) -join ',')) }
  Add-Sum 'תשלומים עתידיים' @($rows).Count; Add-Sum 'סכום' (SumP $rows 'amount')
  Add-Note 'כל תשלום נכנס פעיל שתאריך הפירעון (CheckDate) שלו אחרי -AsOf, בכל אמצעי תשלום. קבלה זמנית (5) שהומרה: השיקים שלה מחוקים בליגל ומופיעים במסמך החדש.'
  if ($script:AsOfD -lt (Get-Date).Date) { Add-Note '-AsOf בעבר הוא קירוב: שיקים שהיו אז בקבלה זמנית והומרו מאוחר יותר מסומנים היום כמחוקים, ולכן לא ניתן לשחזר אותם; נספרים רק תשלומים שהמסמך שלהם כבר היה קיים ב-AsOf.' }
  if ($CustomerId -lt 0 -and $Case -lt 0) {
    $w = @('p.PayIsDeleted=False','p.InOutFlag=1','(i.InvoiceID IS NULL OR (i.IsProduced=True AND i.IsDeleted=False))',"p.CheckDate>=$(JDate $script:AsOfD.AddDays(1))", "(i.InvoiceID IS NULL OR i.InvoiceDate<$(JDate $script:AsOfD.AddDays(1)))"); if (-not $IncludeSuspicious) { $w += '(p.TotalPay IS NULL OR Abs(p.TotalPay)<=10000000)' }; $w += JRange 'p.CheckDate'
    Add-Check 'future payments vs SQL SUM' (SumP $rows 'amount') (QScalar ("SELECT SUM(p.TotalPay) FROM tblBizPayments p LEFT JOIN tblBizInvoice i ON p.InvoiceID=i.InvoiceID WHERE " + ($w -join ' AND '))) 0.01 'report' 'SQL'
  }
}

function Rep-FeesByCase {
  New-Result 'שכר טרחה לפי תיק'
  Add-Filter 'all' $(if ($All) { 'yes' }); Add-CommonFilters
  $ls = @(Get-IncomeLines $false | Where-Object { (InRange $_.Date) })
  $openD = Get-OpenDebts
  $ids = @(@($script:Cases.Values | Where-Object { $_.SueKind -ne 77 -or $_.Parent -le 0 } | ForEach-Object { $_.Id }) + @($ls | ForEach-Object { $_.Doc.CaseID }) | Sort-Object -Unique)
  $rows = New-Object System.Collections.ArrayList
  foreach ($cid in $ids) {
    if (-not (Case-Match $cid)) { continue }
    $c = $script:Cases[$cid]
    $cl = @($ls | Where-Object { $_.Doc.CaseID -eq $cid })
    if ($CustomerId -ge 0) { $cl = @($cl | Where-Object { $_.Doc.CustomerID -eq $CustomerId }); if (-not $cl.Count -and -not ($c -and $c.CustomerID -eq $CustomerId)) { continue } }
    $col = SumP @($script:Pays | Where-Object { $_.CaseID -eq $cid -and $_.Flag -eq 1 -and (Pay-Counts $_) -and $_.Date -and (InRange $_.Date) -and $_.InvoiceID -gt 0 -and $script:DocById.ContainsKey($_.InvoiceID) -and $script:DocById[$_.InvoiceID].Type -in 3,4 }) 'Amount'
    $dep = SumP @($script:Docs | Where-Object { $_.Type -eq 13 -and $_.Status -eq 'produced' -and $_.CaseID -eq $cid -and (InRange $_.Date) }) 'Gross'
    $op = SumP @($openD | Where-Object { $_.Doc.CaseID -eq $cid }) 'Open'
    $closed = [bool]($c -and $null -ne $c.Close)
    $fl = @()
    if (@($cl | Where-Object { $_.Sign -gt 0 }).Count -eq 0) { if ($closed) { $fl += 'סגור ללא חשבונית שכ"ט' }; if ($dep -gt 0) { $fl += 'פקדון ללא חשבונית שכ"ט' } }
    if ($cid -le 0) { $fl += 'ללא תיק' } elseif (-not $c) { $fl += 'תיק לא קיים' }
    if (-not $All -and $cl.Count -eq 0 -and $dep -eq 0 -and -not $closed -and $op -eq 0) { continue }
    [void]$rows.Add([ordered]@{ caseId = $cid; caseNum = (CaseNum $cid); name = (CaseLabel $cid); status = $(if ($c) { $c.Status }); closed = $(if ($c) { $c.Close }); docs = @($cl | Where-Object { $_.Sign -gt 0 }).Count; net = (SumP $cl 'Net'); vat = (SumP $cl 'Vat'); gross = (SumP $cl 'Gross'); collected = $col; open = $op; depositIn = $dep; flags = ($fl -join ', ') })
  }
  $rows = @($rows | Sort-Object { -$_.gross })
  $tot = [ordered]@{ caseNum = 'סה"כ'; docs = (CountSum $rows 'docs') }; foreach ($k in 'net','vat','gross','collected','open','depositIn') { $tot[$k] = SumP $rows $k }
  Add-Section 'cases' 'שכ"ט לפי תיק' ([ordered]@{ caseId = 'CaseID'; caseNum = 'תיק'; name = 'שם'; status = 'סטטוס'; closed = 'נסגר'; docs = 'חשבוניות'; net = 'נטו'; vat = 'מע"מ'; gross = 'ברוטו'; collected = 'נגבה'; open = 'פתוח'; depositIn = 'פקדון נכנס'; flags = 'סימון' }) $rows $tot
  Add-Sum 'תיקים מוצגים' @($rows).Count; Add-Sum 'תיקים סגורים ללא חשבונית שכ"ט' @($rows | Where-Object { $_.flags -match 'סגור ללא' }).Count; Add-Sum 'תיקים עם פקדון וללא חשבונית שכ"ט' @($rows | Where-Object { $_.flags -match 'פקדון ללא' }).Count
  Add-Note 'מוצגים תיקים עם מסמכי שכ"ט, פקדון, חוב פתוח או תאריך סגירה (-All = כל התיקים). תתי-תיקיות (SueKind=77) מצורפות לתיק האב. "פתוח" = חוב פתוח כיום (לא מוגבל לתקופה). "נגבה" לפי CheckDate בתקופה.'
  if ($CustomerId -lt 0 -and $Case -lt 0) { Add-Check 'sum of fees over cases vs income total (same period, net view)' $tot.gross (SumP $ls 'Gross') 0.01 'cases' 'income' }
  $cset = @{}; foreach ($r in $rows) { $cset[[int]$r.caseId] = 1 }
  $jt = SumP @($script:Jour | Where-Object { $_.Row -eq 1 -and -not $_.Deleted -and (InRange $_.Date) -and $script:DocById.ContainsKey($_.DocID) -and $cset.ContainsKey($script:DocById[$_.DocID].CaseID) -and (Cust-Match $script:DocById[$_.DocID].CustomerID) }) 'Total'
  $incF = @(Get-IncomeLines $true | Where-Object { (InRange $_.Date) -and $cset.ContainsKey($_.Doc.CaseID) -and (Cust-Match $_.Doc.CustomerID) })
  Add-Check 'fees as issued over the listed cases (tblBizInvoice, incl. the deposit line of deposit documents) vs journal RowType 1' ((SumP $incF 'Gross') + (SumP $incF 'DepPart')) $jt 0.01 'invoices' 'journal'
}

function Rep-Journal {
  New-Result 'יומן הנהלת חשבונות (tblBizFinanceJournal)'
  Add-RangeFilters; Add-Filter 'customerId' $(if ($CustomerId -ge 0) { $CustomerId })
  $js = @($script:Jour | Where-Object { -not $_.Deleted -and (InRange $_.Date) -and (Cust-Match $_.Customer) } | Sort-Object Date, Id)
  $rows = foreach ($j in $js) {
    $d = $script:DocById[$j.DocID]
    [ordered]@{ jid = $j.Id; date = $j.Date; bookMonth = $j.BookMonth; row = $j.RowName; num = $j.Num; doc = $(if ($d) { DocRef $d } elseif ($j.ActID) { "פעולה $($j.ActID)" } else { '' }); docStatus = $(if ($d) { $d.Status }); debit = $(if ($j.CustSide -eq 'H') { "לקוח $($j.H)" } else { CardLabel $j.H }); credit = $(if ($j.CustSide -eq 'Z') { "לקוח $($j.Z)" } else { CardLabel $j.Z }); customer = (CustName $j.Customer); net = $j.Net; vat = $j.Vat; total = $j.Total }
  }
  $rows = @($rows)
  Add-Section 'journal' 'שורות יומן' ([ordered]@{ jid = 'ID'; date = 'תאריך'; bookMonth = 'חודש ספרים'; row = 'סוג'; num = 'מס׳'; doc = 'מסמך'; docStatus = 'מצב'; debit = 'חובה (H)'; credit = 'זכות (Z)'; customer = 'לקוח'; net = 'סכום'; vat = 'מע"מ'; total = 'סה"כ' }) $rows ([ordered]@{ jid = 'סה"כ'; net = (SumP $rows 'net'); vat = (SumP $rows 'vat'); total = (SumP $rows 'total') })
  $bt = foreach ($g in ($js | Group-Object Row | Sort-Object { [int]$_.Name })) { [ordered]@{ row = [int]$g.Name; name = $g.Group[0].RowName; count = $g.Count; net = (SumP $g.Group 'Net'); vat = (SumP $g.Group 'Vat'); total = (SumP $g.Group 'Total') } }
  Add-Section 'byType' 'סיכום לפי סוג שורה' ([ordered]@{ row = 'קוד'; name = 'סוג'; count = 'שורות'; net = 'סכום'; vat = 'מע"מ'; total = 'סה"כ' }) @($bt)
  $cl = @($js | Where-Object BookClosed); if ($cl.Count) { Add-Note "$($cl.Count) שורות בחודשי ספרים נעולים" }
  Add-Sum 'שורות' @($js).Count; Add-Sum 'חודשי ספרים' (@($js | ForEach-Object { $_.BookMonth } | Sort-Object -Unique).Count)
  Add-Note 'כיוון ליגל: בשורת חשבונית (1) ובקבלת פקדון (9) הלקוח בצד זכות (Z) וכרטיס 1 בצד חובה (H); בקבלה (2) ובהוצאה (3) הפוך. מסמכים מבוטלים והזיכויים שלהם נשארים ביומן (כפי שהופקו).'
  if ($CustomerId -lt 0) { Add-Check 'journal total (PowerShell) vs SQL SUM(AmountTOTAL)' (SumP $rows 'total') (QScalar ("SELECT SUM(AmountTOTAL) FROM tblBizFinanceJournal WHERE JournalIsDeleted=False" + (JWhere 'JournalDate'))) 0.01 'report' 'SQL' }
  $incL = @(Get-IncomeLines $true | Where-Object { (InRange $_.Date) -and (Cust-Match $_.Doc.CustomerID) })
  Add-Check 'journal RowType 1 vs tax documents as issued (tblBizInvoice, incl. the deposit line of deposit documents)' (SumP @($js | Where-Object { $_.Row -eq 1 }) 'Total') ((SumP $incL 'Gross') + (SumP $incL 'DepPart')) 0.01 'journal' 'invoices'
  Add-Check 'journal RowType 9 vs deposit receipts type 13 (tblBizInvoice)' (SumP @($js | Where-Object { $_.Row -eq 9 }) 'Total') (SumP @($script:Docs | Where-Object { $_.Type -eq 13 -and $_.Produced -and (InRange $_.Date) -and (Cust-Match $_.CustomerID) }) 'Gross') 0.01 'journal' 'invoices'
}

function Rep-Card {
  if ($CardId -lt 0 -and $CustomerId -lt 0) { throw '-CardId <tblBizFinanceCard.CardID> or -CustomerId <customer card> required' }
  $isCust = ($CustomerId -ge 0); $cid = $(if ($isCust) { $CustomerId } else { $CardId })
  New-Result ("כרטסת {0}" -f $(if ($isCust) { "לקוח $cid $(CustName $cid)" } else { "כרטיס $cid $(CardLabel $cid)" }))
  Add-RangeFilters
  if (-not $isCust -and $script:Cust.ContainsKey($cid)) { Add-Note "המספר $cid קיים גם כ-CustomerID; כאן מוצג כרטיס הנהלת החשבונות. לכרטיס הלקוח: -CustomerId $cid." }
  $js = @($script:Jour | Where-Object { -not $_.Deleted -and $(if ($isCust) { $_.Customer -eq $cid } else { $_.Other -eq $cid }) } | Sort-Object Date, Id)
  $bal = [decimal]0; $open = [decimal]0
  $rows = New-Object System.Collections.ArrayList
  foreach ($j in $js) {
    $side = $(if ($isCust) { $j.CustSide } elseif ($j.CustSide -eq 'Z') { 'H' } else { 'Z' })
    $dr = $(if ($side -eq 'H') { $j.Total } else { [decimal]0 }); $cr = $(if ($side -eq 'Z') { $j.Total } else { [decimal]0 })
    if ($script:RFrom -and $j.Date.Date -lt $script:RFrom) { $open += $dr - $cr; $bal += $dr - $cr; continue }
    if (-not (InRange $j.Date)) { continue }
    $bal += $dr - $cr; $d = $script:DocById[$j.DocID]
    [void]$rows.Add([ordered]@{ jid = $j.Id; date = $j.Date; row = $j.RowName; doc = $(if ($d) { DocRef $d } elseif ($j.ActID) { "פעולה $($j.ActID)" } else { '' }); counter = $(if ($isCust) { CardLabel $j.Other } else { "לקוח $($j.Customer) $(CustName $j.Customer)" }); debit = $dr; credit = $cr; balance = $bal })
  }
  if ($script:RFrom) { Add-Sum 'יתרת פתיחה' $open }
  Add-Section 'card' 'תנועות (כיוון ליגל: חובה = H, זכות = Z)' ([ordered]@{ jid = 'ID'; date = 'תאריך'; row = 'סוג'; doc = 'מסמך'; counter = 'כרטיס נגדי'; debit = 'חובה'; credit = 'זכות'; balance = 'יתרה' }) $rows ([ordered]@{ jid = 'סה"כ'; debit = (SumP $rows 'debit'); credit = (SumP $rows 'credit'); balance = $bal })
  Add-Sum 'תנועות' $rows.Count; Add-Sum 'יתרת סגירה' $bal
  $used = @($script:Jour | ForEach-Object { $_.Other } | Sort-Object -Unique)
  Add-Note ("כרטיסים נגדיים בשימוש ביומן (הצד שאינו הלקוח): {0}. שאר כרטיסי tblBizFinanceCard (7001-9006, 2000) לא מופיעים בשורות היומן." -f (($used | ForEach-Object { "$_=$(CardLabel $_)" }) -join ', '))
  $jw = JWhere 'JournalDate'
  if ($isCust) { $dSql = "RowTypeID IN (2,3) AND HcardID=$cid"; $cSql = "RowTypeID IN (1,9) AND ZcardID=$cid" } else { $dSql = "RowTypeID IN (1,9) AND HcardID=$cid"; $cSql = "RowTypeID IN (2,3) AND ZcardID=$cid" }
  Add-Check 'debit total vs SQL SUM' (SumP $rows 'debit') (QScalar ("SELECT SUM(AmountTOTAL) FROM tblBizFinanceJournal WHERE JournalIsDeleted=False AND $dSql" + $jw)) 0.01 'report' 'SQL'
  Add-Check 'credit total vs SQL SUM' (SumP $rows 'credit') (QScalar ("SELECT SUM(AmountTOTAL) FROM tblBizFinanceJournal WHERE JournalIsDeleted=False AND $cSql" + $jw)) 0.01 'report' 'SQL'
}

function Rep-Control {
  New-Result ("דוח בקרה (נכון ל-{0})" -f (Ds $script:AsOfD))
  Add-Filter 'asOf' (Ds $script:AsOfD); Add-Filter 'draftDays' $DraftDays; Add-RangeFilters
  $script:Iss = New-Object System.Collections.ArrayList
  $docsR = @($script:Docs | Where-Object { InRange $_.Date })
  # 1. numbering among produced docs (cancelled ones keep their number), per type and book
  foreach ($g in ($script:Docs | Where-Object { $_.Produced -and $_.Num -gt 0 } | Group-Object { "$($_.Type)|$($_.Book)" })) {
    $t = $g.Group[0]; $nums = @($g.Group | ForEach-Object { $_.Num } | Sort-Object)
    foreach ($dg in ($g.Group | Group-Object Num | Where-Object Count -gt 1)) { Add-Issue 'מספר כפול' "$($t.TypeName) $($dg.Name)" $null $null ("{0} מסמכים עם אותו מספר (IDs {1})" -f $dg.Count,(($dg.Group | ForEach-Object { $_.Id }) -join ',')) }
    $set = @{}; foreach ($n in $nums) { $set[$n] = 1 }
    $missing = @(); for ($n = $nums[0]; $n -le $nums[-1]; $n++) { if (-not $set.ContainsKey($n)) { $missing += $n } }
    if ($missing.Count) { Add-Issue 'מספור חסר' "$($t.TypeName) (פנקס $($t.Book))" $null $null ("טווח {0}-{1}; חסרים ({2}): {3}" -f $nums[0],$nums[-1],$missing.Count,(($missing | Select-Object -First 30) -join ',')) }
  }
  # 2. produced docs without payment / TotalPay mismatch
  foreach ($d in ($docsR | Where-Object { $_.Status -eq 'produced' -and $_.Type -in 3,4,5,13 })) {
    $ps = @($script:Pays | Where-Object { $_.InvoiceID -eq $d.Id -and -not $_.Deleted })
    if ($d.Type -eq 5 -and $ps.Count -eq 0 -and @($script:Pays | Where-Object { $_.InvoiceID -eq $d.Id -and $_.Deleted -and $_.ParentPayID -gt 0 }).Count) { continue }   # temporary receipt fully converted
    if ($ps.Count -eq 0 -and (Test-Credited $d)) { continue }   # cancelled by a credit: its payment rows were deleted by Legal
    if ($ps.Count -eq 0) { Add-Issue 'מסמך מופק בלי תשלום' (DocRef $d) $d.Date $d.Gross ("TotalPay {0}; {1}" -f (FV $d.Paid),(CaseLabel $d.CaseID)) $d.Id }
    elseif ($d.Type -ne 5 -and [math]::Abs((SumP $ps 'Amount') - $d.Paid) -gt 0.01) { Add-Issue 'TotalPay שונה מסכום התשלומים' (DocRef $d) $d.Date $d.Paid ("תשלומים {0}" -f (FV (SumP $ps 'Amount'))) $d.Id }
  }
  # 3. payments without document / act
  foreach ($p in ($script:Pays | Where-Object { -not $_.Deleted -and (InRange $_.Date) })) {
    if ($p.Flag -eq 1 -and ($p.InvoiceID -le 0 -or -not $script:DocById.ContainsKey($p.InvoiceID))) { Add-Issue 'תשלום נכנס בלי מסמך' "PayID $($p.Id)" $p.Date $p.Amount "InvoiceID $($p.InvoiceID)" }
    if ($p.Flag -eq -1) {
      if ($p.ActID -le 0 -or -not $script:Acts.ContainsKey($p.ActID)) { Add-Issue 'תשלום יוצא בלי פעולה' "PayID $($p.Id)" $p.Date $p.Amount "ActID $($p.ActID)" }
      elseif ($script:Acts[$p.ActID].Kind -ne 29) { Add-Issue 'תשלום יוצא - פעולה שאינה "הוצאות" (29)' "PayID $($p.Id)" $p.Date $p.Amount "ActKindID $($script:Acts[$p.ActID].Kind)" }
      if ($p.CaseID -le 0) { Add-Issue 'תשלום יוצא בלי תיק' "PayID $($p.Id)" $p.Date $p.Amount "ActID $($p.ActID)" }
    }
    if ($p.Flag -eq 1 -and $p.InvoiceID -gt 0 -and $script:DocById.ContainsKey($p.InvoiceID) -and $script:DocById[$p.InvoiceID].Status -ne 'produced') { Add-Issue 'תשלום פעיל במסמך טיוטה/מבוטל (לא נספר)' "PayID $($p.Id)" $p.Date $p.Amount ("{0} ({1})" -f (DocRef $script:DocById[$p.InvoiceID]),$script:DocById[$p.InvoiceID].Status) $p.InvoiceID }
  }
  # 4. suspicious amounts
  foreach ($p in ($script:Pays | Where-Object { $_.Suspicious })) { Add-Issue 'סכום חשוד (> 10,000,000)' "PayID $($p.Id)" $p.Date $p.Amount ("{0}, {1}, תיק {2}{3}" -f $(if ($p.Flag -eq 1) { 'נכנס' } else { 'יצא' }),$p.PayTypeName,(CaseNum $p.CaseID),$(if ($p.Deleted) { ', מחוק' } else { '' })) }
  foreach ($d in ($script:Docs | Where-Object { [math]::Abs($_.Gross) -gt $script:SuspLimit -or [math]::Abs($_.Paid) -gt $script:SuspLimit })) { Add-Issue 'סכום חשוד (> 10,000,000)' (DocRef $d) $d.Date $d.Gross 'מסמך' $d.Id }
  foreach ($j in ($script:Jour | Where-Object { [math]::Abs($_.Total) -gt $script:SuspLimit })) { Add-Issue 'סכום חשוד (> 10,000,000)' "Journal $($j.Id)" $j.Date $j.Total $j.RowName }
  # 5. drafts (old) and cancelled docs
  foreach ($d in ($docsR | Where-Object { $_.Status -eq 'draft' })) { $age = [int]($script:AsOfD - $d.Date.Date).TotalDays; Add-Issue $(if ($age -gt $DraftDays) { "טיוטה ישנה (מעל $DraftDays יום)" } else { 'טיוטה' }) (DocRef $d) $d.Date $d.Gross ("{0} יום; {1}" -f $age,(CaseLabel $d.CaseID)) $d.Id }
  foreach ($d in ($docsR | Where-Object { $_.Status -eq 'deleted' })) { $cr = @($script:Docs | Where-Object { $_.ParentID -eq $d.Id -and $_.Type -eq 2 }); Add-Issue 'מסמך מבוטל' (DocRef $d) $d.Date $d.Gross $(if ($cr.Count) { "בוטל בזיכוי $(($cr | ForEach-Object { $_.Num }) -join ',')" } elseif ($d.Type -eq 5) { 'קבלה זמנית מבוטלת' } else { 'ללא זיכוי מקושר' }) $d.Id }
  # 6. docs without case / unknown customer
  foreach ($d in ($docsR | Where-Object { $_.Status -eq 'produced' -and ($_.CaseID -le 0 -or -not $script:Cases.ContainsKey($_.CaseID)) })) { Add-Issue 'מסמך בלי תיק' (DocRef $d) $d.Date ($d.Sign * $d.Gross) $(if ($d.CaseID -gt 0) { "CaseID $($d.CaseID) לא קיים" } else { "תיק בטקסט: $($d.CaseNumText)" }) $d.Id }
  foreach ($d in ($docsR | Where-Object { $_.Status -eq 'produced' -and $_.CustomerID -gt 0 -and -not $script:Cust.ContainsKey($_.CustomerID) })) { Add-Issue 'מסמך עם לקוח שלא קיים' (DocRef $d) $d.Date $d.Gross "CustomerID $($d.CustomerID)" $d.Id }
  # 7. journal integrity
  $jByDoc = @{}; foreach ($j in $script:Jour) { if ($j.DocID -gt 0) { $jByDoc[$j.DocID] = 1 + [int]$jByDoc[$j.DocID] } }
  foreach ($d in ($docsR | Where-Object { $_.Produced -and $_.Type -in 1,2,3,13 -and -not $jByDoc.ContainsKey($_.Id) })) { Add-Issue 'מסמך מופק בלי שורת יומן' (DocRef $d) $d.Date $d.Gross $d.Status $d.Id }
  $badSide = 0; $badCust = 0; $jn = 0
  foreach ($j in ($script:Jour | Where-Object { InRange $_.Date })) {
    $jn++
    if ($j.DocID -gt 0 -and -not $script:DocById.ContainsKey($j.DocID)) { Add-Issue 'שורת יומן למסמך שלא קיים' "Journal $($j.Id)" $j.Date $j.Total "InvoiceID $($j.DocID)" }
    if ($j.Other -ne 1) { $badSide++ }
    if ($j.DocID -gt 0 -and $script:DocById.ContainsKey($j.DocID) -and $script:DocById[$j.DocID].CustomerID -ne $j.Customer) { $badCust++; Add-Issue 'שורת יומן: כרטיס לקוח שונה מלקוח המסמך' "Journal $($j.Id)" $j.Date $j.Total ("כרטיס {0}, לקוח המסמך {1}" -f $j.Customer,$script:DocById[$j.DocID].CustomerID) }
    if ($j.Row -eq 3 -and $j.ActID -gt 0 -and $script:Acts.ContainsKey($j.ActID) -and $script:Acts[$j.ActID].Kind -ne 29) { Add-Issue 'שורת הוצאה ביומן - פעולה שאינה "הוצאות" (29)' "Journal $($j.Id)" $j.Date $j.Total "ActKindID $($script:Acts[$j.ActID].Kind)" }
  }
  foreach ($x in (Get-DocJournalDiffs | Where-Object { InRange $_.Doc.Date })) { Add-Issue 'סכום ביומן שונה מהמסמך' (DocRef $x.Doc) $x.Doc.Date $x.DocAmt ("שורת {0}: ביומן {1}" -f $x.Kind,(FV $x.Journal)) $x.Doc.Id }
  foreach ($x in (Get-OutJournalDiffs | Where-Object { InRange $_.Date })) { Add-Issue $(if ($x.HasJournal -and $x.Journal -eq 0) { 'תשלום יוצא: שורת ההוצאה ביומן בסכום 0 (התנהגות ליגל לא מוסברת)' } elseif ($x.HasJournal) { 'תשלום יוצא: סכום ביומן שונה מהתשלום (שחרור שנערך?)' } else { 'תשלום יוצא בלי שורת הוצאה ביומן' }) "PayID $($x.PayIds)" $x.Date $x.Paid ("ActID {0}; ביומן {1}; תיק {2}" -f $x.ActID,(FV $x.Journal),(CaseNum $x.CaseID)) }
  $rows = @($script:Iss | Sort-Object { $_.category }, { $_.date })
  Add-Section 'issues' 'ממצאים' ([ordered]@{ category = 'קטגוריה'; id = 'InvoiceID'; ref = 'אסמכתא'; date = 'תאריך'; amount = 'סכום'; detail = 'פירוט' }) $rows
  $cnt = foreach ($g in ($rows | Group-Object { $_.category } | Sort-Object Name)) { [ordered]@{ category = $g.Name; count = $g.Count; amount = (SumP $g.Group 'amount') } }
  Add-Section 'summary' 'סיכום לפי קטגוריה' ([ordered]@{ category = 'קטגוריה'; count = 'ממצאים'; amount = 'סכום' }) @($cnt)
  Add-Sum 'ממצאים' @($rows).Count; Add-Sum 'שורות יומן שנבדקו' $jn; Add-Sum 'שורות יומן שהצד הנגדי שלהן אינו כרטיס 1' $badSide; Add-Sum 'שורות יומן שכרטיס הלקוח שלהן שונה מלקוח המסמך' $badCust
  Add-Note 'מספור: לפי סוג ופנקס, בין המסמכים המופקים (כולל מבוטלים, כי המספר נוצל). טיוטות (מספר <= 0) לא נבדקות. הסכום בסיכום הוא סכום עמודת "סכום" של הממצאים (לא סכום כספי מצטבר).'
  Add-Note 'כרטיסי היומן: צד הלקוח נקבע לפי סוג השורה (1,9 = Z; 2,3 = H) ומושווה ל-CustomerID של המסמך; הצד השני צפוי להיות כרטיס 1.'
  $w = JWhere 'InvoiceDate'
  Add-Check 'produced docs (PowerShell) vs SQL COUNT(IsProduced=True)' @($docsR | Where-Object Produced).Count (QScalar ("SELECT COUNT(*) FROM tblBizInvoice WHERE IsProduced=True" + $w)) 0 'report' 'SQL'
  Add-Check 'drafts (PowerShell) vs SQL COUNT(IsProduced=False)' @($docsR | Where-Object { -not $_.Produced }).Count (QScalar ("SELECT COUNT(*) FROM tblBizInvoice WHERE IsProduced=False" + $w)) 0 'report' 'SQL'
  Add-Check 'suspicious payments (PowerShell) vs SQL COUNT(Abs(TotalPay)>10,000,000)' @($script:Pays | Where-Object Suspicious).Count (QScalar 'SELECT COUNT(*) FROM tblBizPayments WHERE Abs(TotalPay)>10000000') 0 'report' 'SQL'
}
function Add-Issue($cat,$ref,$date,$amt,$det,$id = $null) { [void]$script:Iss.Add([ordered]@{ category = $cat; id = $id; ref = $ref; date = $date; amount = $amt; detail = $det }) }

# AccFind: find the customer / case ids that the other accounting actions need (read only)
function Do-AccFind {
  if (-not $Name) { throw '-Name required (client name, case number, ID number or phone)' }
  New-Result ("חיפוש לקוח / תיק: $Name")
  $toks = @($Name -split '\s+' | Where-Object { $_ } | Select-Object -First 4)
  $cw = @(); $kw = @()
  foreach ($t in $toks) { $x = $t.Replace("'","''"); $cw += "(Pname LIKE '%$x%' OR Lname LIKE '%$x%' OR IDnum LIKE '%$x%' OR Phone1 LIKE '%$x%' OR CellPhone LIKE '%$x%')"; $kw += "(CaseCustName LIKE '%$x%' OR CaseNum LIKE '%$x%')" }
  $cust = @((Q ("SELECT TOP 40 CustomerID,Pname,Lname,IDnum,Phone1,CellPhone,City FROM tblCustomer WHERE " + ($cw -join ' AND '))).Rows)
  $cases = @((Q ("SELECT TOP 60 CaseID,CaseNum,CaseCustName,CustomerID,CaseStatus,SueKind FROM tblCase WHERE SueKind<>77 AND " + ($kw -join ' AND '))).Rows)
  $crow = foreach ($c in $cust) { [ordered]@{ customerId = [int]$c.CustomerID; name = ("$(S $c.Lname) $(S $c.Pname)").Trim(); idNum = (S $c.IDnum); phone = (@((S $c.Phone1),(S $c.CellPhone)) | Where-Object { $_ }) -join ' / '; city = (S $c.City) } }
  $krow = foreach ($c in $cases) { [ordered]@{ caseId = [int]$c.CaseID; caseNum = (S $c.CaseNum); name = (S $c.CaseCustName); customerId = (I $c.CustomerID); status = (S $c.CaseStatus) } }
  Add-Section 'customers' 'לקוחות' ([ordered]@{ customerId = 'מס׳ לקוח'; name = 'שם'; idNum = 'ת.ז.'; phone = 'טלפון'; city = 'עיר' }) @($crow)
  Add-Section 'cases' 'תיקים (CaseID הוא מזהה פנימי; מס׳ התיק המוצג בליגל הוא caseNum)' ([ordered]@{ caseId = 'CaseID'; caseNum = 'מס׳ תיק'; name = 'שם'; customerId = 'מס׳ לקוח'; status = 'סטטוס' }) @($krow)
  Add-Sum 'לקוחות שנמצאו' @($crow).Count; Add-Sum 'תיקים שנמצאו' @($krow).Count
  Add-Note 'המזהים (CustomerID, CaseID) משמשים את AccCustomer, AccCase ואת דוחות הנהלת החשבונות (-Case, -CustomerId).'
}
# ================= main =================
try {
  Init-Range
  Open-Db
  try {
    if ($Format -ne 'json') { Write-Output ("[MODE] READ-ONLY accounting (Mode=Read, SELECT only) | db: {0}" -f $Db); if ($script:AccEnv.Banner) { Write-Output $script:AccEnv.Banner } }
    Load-Data
    switch ($Action) {
      'AccFind'     { Do-AccFind }
      'AccCatalogs' { Do-Catalogs }
      'AccDocs'     { Do-Docs }
      'AccDoc'      { Do-Doc }
      'AccCustomer' { Do-Customer }
      'AccCase'     { Do-Case }
      'AccReport'   {
        if (-not $Report) { throw '-Report required: debtors cashflow income vat trust payments-by-method postdated-cheques fees-by-case journal card control' }
        switch ($Report) {
          'debtors' { Rep-Debtors } 'cashflow' { Rep-Cashflow } 'income' { Rep-Income } 'vat' { Rep-Vat } 'trust' { Rep-Trust }
          'payments-by-method' { Rep-PayMethods } 'postdated-cheques' { Rep-Postdated } 'fees-by-case' { Rep-FeesByCase }
          'journal' { Rep-Journal } 'card' { Rep-Card } 'control' { Rep-Control }
        }
      }
    }
    Write-Result
  } finally { $script:Conn.Close() }
  exit 0
} catch {
  if ($Format -eq 'json') { Write-Output (([ordered]@{ ok = $false; action = $Action; report = $Report; error = $_.Exception.Message }) | ConvertTo-Json) }
  else { Write-Output "[ERROR] $($_.Exception.Message)" }
  exit 1
}
