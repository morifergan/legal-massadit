# Restricted MCP server (stdio) for the Legal tools. It exposes THREE tools only - not a general shell:
#   legal_read     read-only actions (find / info / lists)
#   legal_preview  dry-run of a write action; returns a one-time confirmation token
#   legal_apply    executes exactly the previewed action (arguments are fixed by the token, cannot be changed)
# It never exposes the settings file, the setup wizard, MASTMD_CONFIG, -Test or -DbOverride.
$ErrorActionPreference = 'Stop'
$enc = New-Object System.Text.UTF8Encoding($false)
[Console]::OutputEncoding = $enc
$script:reader = New-Object System.IO.StreamReader([Console]::OpenStandardInput(), $enc)
$script:writer = New-Object System.IO.StreamWriter([Console]::OpenStandardOutput(), $enc); $script:writer.AutoFlush = $true
$root = Split-Path $PSScriptRoot -Parent
$tool = Join-Path $root 'tools\Invoke-MasTmdWrite.ps1'
$psExe = Join-Path $env:WINDIR 'System32\WindowsPowerShell\v1.0\powershell.exe'
$serverVersion = '1.5.0'
$accReadScript  = Join-Path $root 'tools\Invoke-MasTmdAcc.ps1'
$accWriteScript = Join-Path $root 'tools\Invoke-MasTmdAccWrite.ps1'
$pending = @{}      # token -> @{ argv; summary; expires; planFile; planHash }
$plansDir = Join-Path $root 'tools\plans'
# plan files of earlier runs (a plan lives only between preview and apply)
if (Test-Path -LiteralPath $plansDir) { Get-ChildItem -LiteralPath $plansDir -Filter 'plan-*.json' -ErrorAction SilentlyContinue | Where-Object { $_.LastWriteTime -lt (Get-Date).AddHours(-2) } | Remove-Item -Force -ErrorAction SilentlyContinue }

$readActions  = @('NetDocs', 'Find', 'Info', 'ListKinds', 'ListAllKinds', 'Query', 'FindCustomer', 'GetCustomer', 'ListStatuses', 'FindStatus', 'ListStages', 'ShowPaths', 'ScanClientFolder')
$writeActions = @('AddEvent', 'AddDocument', 'Rename', 'Move', 'Delete', 'NewCase', 'NewSubfolder', 'RenameFolder', 'SetStatus', 'CloseCase', 'ReopenCase', 'AddStatus', 'RemoveStatus', 'SetKind', 'NewVersion', 'LinkVersion', 'SetCustomer', 'NewCustomer', 'OrganizeCase', 'SetCase', 'AddSide', 'SetSide', 'AddCaseContact', 'SetCaseContact')
# accounting (הנהלת חשבונות): read actions run Invoke-MasTmdAcc.ps1 (SELECT only), write actions run Invoke-MasTmdAccWrite.ps1 (drafts and deal accounts only; the produced / signed document is made in Legal)
$accReadActions  = @('AccFind', 'AccCatalogs', 'AccDocs', 'AccDoc', 'AccCustomer', 'AccCase', 'AccReport')
$accWriteActions = @('NewDealInvoice', 'NewTaxInvoiceDraft', 'NewTaxReceiptDraft', 'NewReceiptDraft', 'NewDepositReceiptDraft', 'NewCreditDraft', 'DeleteDraft', 'LinkReceipt', 'NewExpense')
$accReadMap = [ordered]@{
  report = @('Report', 'str'); type = @('Type', 'str'); from = @('From', 'str'); to = @('To', 'str'); status = @('Status', 'str'); num = @('Num', 'int'); limit = @('Max', 'int'); id = @('Id', 'int')
  year = @('Year', 'int'); month = @('Month', 'int'); period = @('Period', 'str'); as_of = @('AsOf', 'str'); card_id = @('CardId', 'int'); by = @('By', 'str')
  as_issued = @('AsIssued', 'switch'); include_suspicious = @('IncludeSuspicious', 'switch'); hold_days = @('HoldDays', 'int'); draft_days = @('DraftDays', 'int')
  case = @('Case', 'int'); customer_id = @('CustomerId', 'int'); name = @('Name', 'str')
}
$accWriteMap = [ordered]@{
  case = @('Case', 'int'); id = @('Id', 'int'); date = @('Date', 'str'); notes = @('Notes', 'str'); to_party = @('To', 'str'); items = @('ItemsB64', 'b64json'); payments = @('PaymentsB64', 'b64json'); from_receipt = @('Receipt', 'int'); pay_id = @('PayId', 'int'); temporary = @('Temporary', 'switch'); amount = @('Amount', 'str'); kupa = @('Kupa', 'int')
}
# argument name (as sent by the client) -> @(tool parameter, type)
$argMap = [ordered]@{
  case = @('Case', 'int'); act = @('Act', 'int'); to_case = @('ToCase', 'int'); customer_id = @('CustomerId', 'int'); sue_kind = @('SueKind', 'int'); color = @('Color', 'int')
  name = @('Name', 'str'); kind = @('Kind', 'str'); text = @('Text', 'str'); new_text = @('NewText', 'str'); date = @('Date', 'str'); start = @('Start', 'str'); end = @('End', 'str')
  amount = @('Amount', 'str'); file = @('File', 'str'); first = @('First', 'str'); last = @('Last', 'str'); phone = @('Phone', 'str')
  fields = @('Fields', 'json'); child = @('Child', 'int'); sql = @('Sql', 'str'); max_rows = @('MaxRows', 'int'); source = @('Source', 'str'); side = @('Side', 'int'); contact_id = @('Contact', 'int')
  from = @('From', 'str'); to = @('To', 'str'); net_type = @('NetType', 'str'); as_plan = @('AsPlan', 'switch')
  allow_name_change = @('AllowRename', 'switch'); move = @('Move', 'switch'); no_alarm = @('NoAlarm', 'switch'); not_similar = @('NotSimilar', 'switch')
}
function Send($obj) { $script:writer.WriteLine((ConvertTo-Json -InputObject $obj -Depth 12 -Compress)) }
function Reply($id, $result) { Send ([ordered]@{ jsonrpc = '2.0'; id = $id; result = $result }) }
function Fail($id, $code, $msg) { Send ([ordered]@{ jsonrpc = '2.0'; id = $id; error = [ordered]@{ code = $code; message = $msg } }) }
function TextResult($text, [bool]$isError = $false) { [ordered]@{ content = @([ordered]@{ type = 'text'; text = $text }); isError = $isError } }
function Prop($type, $desc) { [ordered]@{ type = $type; description = $desc } }
function ArgSchema {
  [ordered]@{
    case = Prop 'integer' 'CaseID (internal id; Find/Info show it) - not the displayed case number'
    act = Prop 'integer' 'ActID of a document or event'
    to_case = Prop 'integer' 'target CaseID (sub-folder case) for Move'
    customer_id = Prop 'integer' 'CustomerID: existing customer for NewCase, GetCustomer, SetCustomer (FindCustomer/GetCustomer/Find show it)'
    sue_kind = Prop 'integer' 'case type for NewCase: 24 general, 22/98/20/102 torts'
    color = Prop 'integer' 'calendar colour override (1 red, 4 blue, 7 green, 16 purple)'
    name = Prop 'string' 'client or folder name'
    kind = Prop 'string' 'event kind id or name (14 meeting, 3 pre-trial, 4 hearing, 11 reminder, 7 task, 15 call, 39 event, 66 internal note, 52 damage assessment) or a document kind (1 outgoing letter, 2 incoming letter, 57 and others: see ListAllKinds); SetKind takes the new kind id or exact name'
    text = Prop 'string' 'description / status text / title'
    new_text = Prop 'string' 'new title (Rename, RenameFolder)'
    date = Prop 'string' 'date yyyy-MM-dd'
    start = Prop 'string' 'start time HH:mm'
    end = Prop 'string' 'end time HH:mm'
    amount = Prop 'string' 'amount for damage assessment; for NewExpense the expense amount in shekels (e.g. 1500 or 1500.50)'
    kupa = Prop 'integer' 'NewExpense only: cash box id (KupaID) of the outgoing payment; default = the one earlier expenses use'
    file = Prop 'string' 'path of an existing file to import (AddDocument)'
    first = Prop 'string' 'client first name (NewCase)'
    last = Prop 'string' 'client family name (NewCase)'
    phone = Prop 'string' 'client phone (NewCase)'
    fields = [ordered]@{ type = 'object'; description = 'SetCase: JSON object of case-screen columns -> values (null or empty clears), e.g. {"CourtName":"...","CivilCaseNum":"12345-01-26","SueTeur":"...","CaseDueDate":"2026-01-31","CaseNotes":"...","CaseHashTags":"..."}; columns: CaseSubject, CaseParentID, CaseOpenDate, CaseDueDate, CaseOwner, CaseOwnerMaster, CaseHeldBy, CaseHeldFor, CaseFilePath, BarCode, CaseIsScaned, CaseNotes, SueDate, SueTeur, CourtName, CourtCity, CourtJudge, CivilCaseNum, CivilCaseNum2, CourtName2, CourtCity2, OtherLawID (opposing lawyer = customer/contact id), LeasCustID (opposing party = customer/contact id), OtherLawCaseNum, OtherCaseNum0-3, InsureName, InsureNum, InsureMan, InsureManCustID, CaseMesiraDate, CaseMasterID, CaseHashTags. AddSide / SetSide: {"TypeID":2,"Pname":"...","Lname":"...","Notes":"...","CustomerID_Link":123}. SetCustomer / NewCustomer: JSON object of customer columns -> values, e.g. {"Phone1":"050-1234567","City":"Haifa","ManEmail":"a@b.co","BirthDate":"1980-02-03"}. null or empty clears a field (SetCustomer). Fields: CkindID (1 client, 2 lawyer, 3 contact, 4 insurer, 5 other, 6 expert, 7 bank, 8 investigations, 9 hospital, 10 government, 11 services, 12 mailing list), IDnum, Pname (family name), Lname (first name), LnameENG, OTLName, Prefix, City, Address, HouseNum, ZipCode, Lbox, CityArea, ManEmail, Phone1, Phone2, Fax, Phone1W, Phone2W, FaxW, CellPhone, CellPhone2, ManHomePage, Notes, CustNoteJump, Opinion, Pdetail0, Pdetail1, Pdetail2, BirthDate, BirthState, Msex, FamStatus, Spouse, Anniversary, CustProf, ArmyNum, FatherName, FatherTz, MotherName, MotherTz, CustIDGroup, CustIsGroup, HozPowerDocNum. Dates yyyy-MM-dd.'; additionalProperties = $true }
    allow_name_change = Prop 'boolean' 'SetCustomer: required (with explicit user approval) to change Pname/Lname; existing case names, folders and act receiver names are NOT updated'
    child = Prop 'integer' 'LinkVersion only: ActID of the NEWER document (act is the older one that becomes kind 54)'
    sql = Prop 'string' 'Query only: ONE read-only SELECT statement (no write keywords, no password-like columns; list columns instead of * for tables that hold secrets)'
    max_rows = Prop 'integer' 'Query only: maximum rows to return (default 200, max 1000)'
    contact_id = Prop 'integer' 'SetCaseContact only: ccID of the link between a case and a contact (Info of the case lists them). AddCaseContact: case + customer_id + text (the role of the contact, tblCaseCust.ccNotes)'
    side = Prop 'integer' 'SetSide only: CaseSideID of the side to edit (a side = "צד שכנגד / צד נוסף" of a case, table tblCaseSides; the main opposing party and opposing lawyer are SetCase fields LeasCustID / OtherLawID)'
    source = Prop 'string' 'ScanClientFolder only: full path of the local client folder (must be under an allowed source folder, the folder set with source_root); case = the root CaseID of the client'
    plan = [ordered]@{ type = 'array'; description = 'OrganizeCase only (with case = the root CaseID): up to 200 steps run in order with ONE backup, stopping at the first failure; already-satisfied steps are skipped. Step objects: {op:"NewSubfolder",name,ref?} | {op:"SetKind",act,kind} | {op:"Rename",act,text} | {op:"Move",act,to} | {op:"AddDocument",to?,file,kind?,text?,date?,ref?} | {op:"LinkVersion",act,child}. act/child/to are numbers or "@ref" of an earlier step (NewSubfolder ref = a sub-folder, AddDocument ref = the new act; "@case" = the root case). file must be under an allowed source folder. kind 54 and Delete are not allowed. date yyyy-MM-dd (default: the file date).'; items = [ordered]@{ type = 'object'; additionalProperties = $true } }
    report = [ordered]@{ type = 'string'; enum = @('debtors', 'cashflow', 'income', 'vat', 'trust', 'payments-by-method', 'postdated-cheques', 'fees-by-case', 'journal', 'card', 'control'); description = 'AccReport only: debtors (open debts + open deal accounts), cashflow (incl. future cashflow of post-dated cheques), income, vat, trust (deposits per case), payments-by-method, postdated-cheques, fees-by-case, journal, card (with card_id), control (numbering, drafts, mismatches)' }
    type = Prop 'string' 'AccDocs only: document type id(s), e.g. 3 or 1,3 (1 tax invoice, 2 credit, 3 tax invoice/receipt, 4 receipt, 5 temporary receipt, 13 deposit receipt)'
    from = Prop 'string' 'from date yyyy-MM-dd (accounting reports; NetDocs: court date)'
    to = Prop 'string' 'to date yyyy-MM-dd (accounting reports; NetDocs: court date)'
    net_type = Prop 'string' 'NetDocs only: filter by type, comma-separated: decision (includes judgment), judgment, motion, response, pleading, protocol, notice, mail, other'
    as_plan = Prop 'boolean' 'NetDocs only (with case): also return [PLAN-JSON], a ready array of OrganizeCase steps (Rename for generic/missing titles, LinkVersion for exact duplicates, Move into the pleadings folder). NetDocs writes nothing: show the plan to the user, then pass it to legal_preview action=OrganizeCase'
    status = [ordered]@{ type = 'string'; enum = @('draft', 'produced', 'deleted', 'all'); description = 'AccDocs only: draft, produced, deleted (cancelled by a credit) or all' }
    num = Prop 'integer' 'AccDocs / AccDoc: document number'
    limit = Prop 'integer' 'AccDocs: maximum number of documents'
    id = Prop 'integer' 'accounting: InvoiceID of a document (AccDoc, NewCreditDraft = the produced document to cancel, DeleteDraft = a draft created by this tool, LinkReceipt = the produced tax invoice to link)'
    from_receipt = Prop 'integer' 'accounting: InvoiceID of a PRODUCED receipt (type 4/5). NewTaxInvoiceDraft: the draft is created already linked to that receipt payment (invoice total must equal the payment). LinkReceipt: the receipt to link to the produced tax invoice given in id'
    temporary = [ordered]@{ type = 'boolean'; description = 'NewReceiptDraft only: true creates a TEMPORARY receipt (type 5, e.g. for a postdated check) instead of a receipt (type 4)' }
    pay_id = Prop 'integer' 'accounting: PayID of the receipt payment to link (only when the receipt has more than one active payment)'
    year = Prop 'integer' 'AccReport: calendar year'
    month = Prop 'integer' 'AccReport: month 1-12 (with year)'
    period = [ordered]@{ type = 'string'; enum = @('monthly', 'bimonthly'); description = 'AccReport vat: reporting period' }
    as_of = Prop 'string' 'AccReport: as-of date yyyy-MM-dd (default today)'
    card_id = Prop 'integer' 'AccReport card: journal card id'
    by = [ordered]@{ type = 'string'; enum = @('month', 'year', 'customer', 'case'); description = 'AccReport income: grouping' }
    as_issued = Prop 'boolean' 'AccReport income: show documents as issued (cancelled originals and their credits shown separately, like the journal)'
    include_suspicious = Prop 'boolean' 'AccReport: include amounts above 10,000,000 (normally excluded as typing errors)'
    hold_days = Prop 'integer' 'AccReport trust: days after which a held deposit is flagged (default 90)'
    draft_days = Prop 'integer' 'AccReport control: days after which a draft is flagged old (default 30)'
    notes = Prop 'string' 'accounting write: the document notes text (InvoiceNotes)'
    to_party = Prop 'string' 'accounting write: the payer / addressee when it is not the client (for example an insurer); default = the client'
    items = [ordered]@{ type = 'array'; description = 'NewDealInvoice / NewTaxInvoiceDraft / NewTaxReceiptDraft: fee lines {"desc":"text","qty":1,"price":100,"vat":"excl"|"incl"} (VAT 18%: excl = price before VAT, incl = price including VAT; shekels, fees only); a deposit line is {"kind":"deposit","amount":500} (VAT exempt, trust money; not in NewDealInvoice).'; items = [ordered]@{ type = 'object'; additionalProperties = $true } }
    payments = [ordered]@{ type = 'array'; description = 'NewTaxReceiptDraft / NewReceiptDraft / NewDepositReceiptDraft: payment lines {"type":"cash|transfer|check|credit|standing|postdated|deposit|barter|app","amount":118,"date":"yyyy-MM-dd","bank":12,"snif":"620","account":"123456","num":"check number"}. Their sum must equal the document total (NewTaxReceiptDraft).'; items = [ordered]@{ type = 'object'; additionalProperties = $true } }
    move = Prop 'boolean' 'move the file instead of copying (AddDocument)'
    no_alarm = Prop 'boolean' 'no alarm (AddEvent)'
    not_similar = Prop 'boolean' 'user rejected the similar statuses (AddStatus)'
  }
}
function Tools-Core {
  $actionRead = [ordered]@{ type = 'string'; enum = @($readActions + $accReadActions); description = 'read-only action' }
  $actionWrite = [ordered]@{ type = 'string'; enum = @($writeActions + $accWriteActions); description = 'write action to preview' }
  $rs = ArgSchema; $ws = ArgSchema
  $rs = [ordered]@{ action = $actionRead } + $rs
  $ws = [ordered]@{ action = $actionWrite } + $ws
  @(
    [ordered]@{ name = 'legal_read'; title = 'Legal: read'; description = 'Read data from the Legal case-management software: Find (clients/cases by name), Info (case summary, folder, acts), NetDocs (court documents received from Net HaMishpat / נט המשפט - decisions, judgments, motions, responses, pleadings - of one case with case = CaseID (root or sub-folder) or of every case without it, optional from / to court dates and net_type filter; each line: date, type, filing side, judge, motion no., ActID, title in Legal, Net description, flags NO TITLE / GENERIC TITLE / NOT IN LEGAL / FILE MISSING and a suggested title), ListKinds, ListAllKinds (the full kinds catalog), Query (one read-only SELECT on the database), FindCustomer (customers/contacts by name, ID, phone, e-mail, city), GetCustomer (every field of a customer + the empty ones + the cases of the customer), ListStatuses, FindStatus, ListStages, ShowPaths, ScanClientFolder (compare a local client folder with the case in Legal in one compact answer: acts, local files, MATCH / LOCAL_ONLY / LEGAL_ONLY, same-basename and same-size groups). ACCOUNTING (הנהלת חשבונות), read only: AccFind (customer / case ids by name), AccCatalogs (document types, payment methods, books), AccDocs / AccDoc (documents with VAT, payments, journal rows, parent / credit links, signed file), AccCustomer (customer ledger), AccCase (case account: fees, deposit in / out / balance, open debts), AccReport with report = debtors, cashflow, income, vat, trust, payments-by-method, postdated-cheques, fees-by-case, journal, card, control (every report ends with [CHECK] lines that compare it with the database or the journal). Never writes.'
      inputSchema = [ordered]@{ type = 'object'; properties = $rs; required = @('action') }; annotations = [ordered]@{ readOnlyHint = $true; destructiveHint = $false; idempotentHint = $true; openWorldHint = $false } },
    [ordered]@{ name = 'legal_preview'; title = 'Legal: preview a change'; description = 'Dry-run of a change in Legal (edit or add customer details with SetCustomer, create a customer or contact with NewCustomer, new document version with NewVersion/LinkVersion, change a document kind with SetKind; edit the case-screen fields with SetCase; add or edit an additional side with AddSide / SetSide; link a customer or contact to the case with a role (AddCaseContact / SetCaseContact); OrganizeCase runs a whole plan of steps - sub-folders, kinds, titles, moves, imports, versions - as ONE preview and ONE apply; ACCOUNTING: NewDealInvoice (deal account: the charges + a billing slip, not a tax document), NewTaxInvoiceDraft, NewTaxReceiptDraft (tax invoice / receipt with its payments), NewReceiptDraft, NewDepositReceiptDraft, NewCreditDraft (credit for a produced invoice), DeleteDraft (only a draft this tool created), NewExpense (records a release of deposit money: case, amount, date, notes, optional payments / to_party / kupa; writes the real act kind 29 + outgoing payment + journal row 3, like the Legal release-from-deposit screen) and LinkReceipt (links a produced tax invoice to a produced receipt payment by three link fields only; NewTaxInvoiceDraft with from_receipt creates the draft already linked) - these create DRAFTS exactly like Legal saves them (negative number, no journal rows, no signed file); the user produces the document in Legal, which numbers, signs and journals it; nothing is written). Returns exactly what would be written and a one-time confirmation token. Get the user''s explicit yes before calling legal_apply, unless the user has already given standing permission for this kind of task (for example in their own skill or instructions).'
      inputSchema = [ordered]@{ type = 'object'; properties = $ws; required = @('action') }; annotations = [ordered]@{ readOnlyHint = $true; destructiveHint = $false; idempotentHint = $true; openWorldHint = $false } },
    [ordered]@{ name = 'legal_apply'; title = 'Legal: apply the previewed change'; description = 'Writes to Legal exactly the change that legal_preview showed (identified by its token; arguments cannot be changed). Only after the user explicitly approved that preview. The database is backed up automatically first.'
      inputSchema = [ordered]@{ type = 'object'; properties = [ordered]@{ token = Prop 'string' 'confirmation token returned by legal_preview' }; required = @('token') }; annotations = [ordered]@{ readOnlyHint = $false; destructiveHint = $true; idempotentHint = $false; openWorldHint = $false } }
  )
}
function Setup-Tools {
  $sp = [ordered]@{
    mode = [ordered]@{ type = 'string'; enum = @('production', 'test'); description = 'work mode: production (real data only, default) or test (test computer only)' }
    confirm_test = Prop 'string' 'must be exactly TEST, typed or explicitly confirmed by the user, to enable test mode'
    legal_root = Prop 'string' 'folder that contains the Legal database and the documents folder (default C:\Timin)'
    user_name = Prop 'string' 'Legal user name (written as creator/sender of items)'
    vat_percent = Prop 'integer' 'VAT percent 0-30 (default 18)'
    event_location = Prop 'string' 'default location number for calendar events, or empty for none'
    keep = Prop 'integer' 'number of automatic backups to keep (default 15)'
    backup_folder = Prop 'string' 'backup folder (default: the tool folder)'
    source_root = Prop 'string' 'local folder(s) the tools may import client files from (ScanClientFolder / OrganizeCase), several separated by ; (no default: set it in the setup)'
  }
  @(
    [ordered]@{ name = 'legal_setup_status'; title = 'Legal: setup status'; description = 'Shows whether the first-time setup was completed, the work mode and the Legal folder. If setup is not complete, run the interactive setup: ask the user the questions in the chat (AskUserQuestion), then call legal_setup_apply.'
      inputSchema = [ordered]@{ type = 'object'; properties = [ordered]@{} }; annotations = [ordered]@{ readOnlyHint = $true; destructiveHint = $false; idempotentHint = $true; openWorldHint = $false } },
    [ordered]@{ name = 'legal_list_users'; title = 'Legal: list users'; description = 'Read-only: lists the Legal users found in the database (active rows of the users table), so the user can pick the user name during setup. Optional legal_root when the Legal folder is not the default C:\Timin.'
      inputSchema = [ordered]@{ type = 'object'; properties = [ordered]@{ legal_root = Prop 'string' 'Legal folder (default: current settings or C:\Timin)' } }; annotations = [ordered]@{ readOnlyHint = $true; destructiveHint = $false; idempotentHint = $true; openWorldHint = $false } },
    [ordered]@{ name = 'legal_setup_apply'; title = 'Legal: save settings'; description = 'Saves the settings the user chose in the chat (first-time setup or a later change). Pass only the values the user answered or changed. The database password is built in - never ask for it. Test mode needs confirm_test = TEST and only if the user explicitly chose it.'
      inputSchema = [ordered]@{ type = 'object'; properties = $sp }; annotations = [ordered]@{ readOnlyHint = $false; destructiveHint = $false; idempotentHint = $true; openWorldHint = $false } }
  )
}
function Tools { @(Tools-Core) + @(Setup-Tools) }
function Run-Setup($a) {
  Remove-Item Env:MASTMD_CONFIG -ErrorAction SilentlyContinue
  $wiz = Join-Path $root 'tools\Setup-MasTmd.ps1'
  if (-not (Test-Path -LiteralPath $wiz)) { return @{ out = "Setup wizard not found: $wiz"; code = 1 } }
  $argv = New-Object System.Collections.ArrayList; [void]$argv.Add('-Auto')
  $map = [ordered]@{ mode = '-Mode'; confirm_test = '-ConfirmTest'; legal_root = '-LegalRoot'; user_name = '-UserName'; vat_percent = '-VatPercent'; event_location = '-EventLocation'; keep = '-Keep'; backup_folder = '-BackupFolder'; source_root = '-SourceRoot' }
  foreach ($k in $map.Keys) {
    $v = $a.$k; if ($null -eq $v) { continue }
    if ($k -eq 'source_root') { [void]$argv.Add('-SourceRoot'); [void]$argv.Add("$v"); continue }
    if ($k -eq 'event_location' -or $k -eq 'backup_folder') {
      if ("$v" -eq '') { [void]$argv.Add($(if ($k -eq 'event_location') { '-ClearEventLocation' } else { '-ClearBackupFolder' })) } else { [void]$argv.Add($map[$k]); [void]$argv.Add("$v") }
      continue
    }
    if ("$v" -eq '') { continue }
    if ($k -in 'vat_percent', 'keep') { $n = 0; if (-not [int]::TryParse("$v", [ref]$n)) { throw "Argument '$k' must be an integer." }; [void]$argv.Add($map[$k]); [void]$argv.Add("$n"); continue }
    [void]$argv.Add($map[$k]); [void]$argv.Add("$v")
  }
  $out = (& $psExe -NoProfile -ExecutionPolicy Bypass -File $wiz @($argv) 2>&1 | Out-String); $code = $LASTEXITCODE
  @{ out = $out.TrimEnd(); code = $code }
}function Build-Argv($a) {
  $act = "$($a.action)"
  $argv = New-Object System.Collections.ArrayList; [void]$argv.Add('-Action'); [void]$argv.Add($act)
  $summary = New-Object System.Collections.ArrayList; [void]$summary.Add("action=$act")
  foreach ($k in $argMap.Keys) {
    $v = $a.$k; if ($null -eq $v -or "$v" -eq '') { continue }
    $p = $argMap[$k][0]; $t = $argMap[$k][1]
    if ($t -eq 'int') { $n = 0; if (-not [int]::TryParse("$v", [ref]$n)) { throw "Argument '$k' must be an integer." }; [void]$argv.Add("-$p"); [void]$argv.Add("$n"); [void]$summary.Add("$k=$n") }
    elseif ($t -eq 'json') {
      $js = $(if ($v -is [string]) { $v } else { ($v | ConvertTo-Json -Compress -Depth 5) })
      $b64 = [Convert]::ToBase64String([Text.Encoding]::UTF8.GetBytes($js))   # quotes do not survive Windows PowerShell 5.1 argument passing
      [void]$argv.Add('-FieldsB64'); [void]$argv.Add($b64); [void]$summary.Add("$k=$js")
    }
    elseif ($t -eq 'switch') { if ($v -eq $true -or "$v" -eq 'true') { [void]$argv.Add("-$p"); [void]$summary.Add($k) } }
    else {
      $s = "$v"
      if ($k -eq 'file') {
        if (-not (Test-Path -LiteralPath $s -PathType Leaf)) { throw "File not found: $s" }
        if ($s -match '(?i)MasTmd[\\/]+config\.json') { throw 'This file cannot be imported.' }
      }
      [void]$argv.Add("-$p"); [void]$argv.Add($s); [void]$summary.Add("$k=$s")
    }
  }
  $planFile = ''
  if ($act -eq 'OrganizeCase') {
    if ($null -eq $a.plan) { throw "Argument 'plan' (array of steps) is required for OrganizeCase." }
    $steps = $a.plan
    if ($steps -is [string]) { try { $steps = $steps | ConvertFrom-Json } catch { throw "Argument 'plan' is not valid JSON: $($_.Exception.Message)" } }
    $steps = @($steps)
    if ($steps.Count -eq 0) { throw 'The plan is empty.' }
    if ($steps.Count -gt 200) { throw "A plan can have at most 200 steps (got $($steps.Count))." }
    if (-not (Test-Path -LiteralPath $plansDir)) { New-Item -ItemType Directory -Force $plansDir | Out-Null }
    $planFile = Join-Path $plansDir ('plan-' + [guid]::NewGuid().ToString('N') + '.json')
    [IO.File]::WriteAllText($planFile, (ConvertTo-Json -InputObject $steps -Depth 8 -Compress), $enc)
    [void]$argv.Add('-PlanFile'); [void]$argv.Add($planFile); [void]$summary.Add("plan=$($steps.Count) steps")
  }
  @{ argv = @($argv); summary = ($summary -join '; '); planFile = $planFile }
}
function Build-AccArgv($a, $map) {
  $argv = New-Object System.Collections.ArrayList; [void]$argv.Add('-Action'); [void]$argv.Add("$($a.action)")
  $summary = New-Object System.Collections.ArrayList; [void]$summary.Add("action=$($a.action)")
  foreach ($k in $map.Keys) {
    $v = $a.$k; if ($null -eq $v -or ($v -is [string] -and $v -eq '')) { continue }   # arrays of objects stringify to empty text, so only a real empty string counts as empty
    $p = $map[$k][0]; $t = $map[$k][1]
    if ($t -eq 'int') { $n = 0; if (-not [int]::TryParse("$v", [ref]$n)) { throw "Argument '$k' must be an integer." }; [void]$argv.Add("-$p"); [void]$argv.Add("$n"); [void]$summary.Add("$k=$n") }
    elseif ($t -eq 'switch') { if ($v -eq $true -or "$v" -eq 'true') { [void]$argv.Add("-$p"); [void]$summary.Add($k) } }
    elseif ($t -eq 'b64json') {
      $js = $(if ($v -is [string]) { $v } else { (ConvertTo-Json -InputObject @($v) -Compress -Depth 6) })
      [void]$argv.Add("-$p"); [void]$argv.Add([Convert]::ToBase64String([Text.Encoding]::UTF8.GetBytes($js))); [void]$summary.Add("$k=$js")
    }
    else { [void]$argv.Add("-$p"); [void]$argv.Add("$v"); [void]$summary.Add("$k=$v") }
  }
  @{ argv = @($argv); summary = ($summary -join '; ') }
}
function Run-Acc([string]$script, [string[]]$argv) {
  if (-not (Test-Path -LiteralPath $script)) { return @{ out = "Accounting tool not found: $script"; code = 1 } }
  $out = (& $psExe -NoProfile -ExecutionPolicy Bypass -File $script @argv 2>&1 | Out-String); $code = $LASTEXITCODE
  if ($out.Length -gt 60000) { $out = $out.Substring(0, 60000) + "`n[output truncated]" }
  if ($out -match '\[SETUP REQUIRED\]') { $out += "`n`nStart the interactive first-time setup now: ask the user the setup questions in the chat (AskUserQuestion), then call legal_setup_apply with the answers." }
  @{ out = $out.TrimEnd(); code = $code }
}
# what is actually running: connector version and flavor (DEV = accounting on a copy of the database, PROD = the live database), so a wrong or stale install is visible at once
function Get-ConnectorLine {
  $fl = Join-Path $root 'tools\flavor.json'; $x = $null
  if (Test-Path -LiteralPath $fl) { try { $x = Get-Content -LiteralPath $fl -Raw -Encoding UTF8 | ConvertFrom-Json } catch { } }
  if (-not $x) { return "CONNECTOR: version $serverVersion | accounting flavor: not set (development layout)" }
  $s = "CONNECTOR: version $serverVersion | accounting flavor: $($x.flavor)"
  if ("$($x.flavor)" -eq 'DEV') { $s += " | accounting database: a COPY ($([IO.Path]::GetFileName("$($x.db)")))" } else { $s += ' | accounting database: the LIVE database' }
  if ($x.allowCases) { $s += " | accounting writes limited to case(s): $(@($x.allowCases) -join ', ')" }
  $s
}function Hash-File($f) { $sha = [Security.Cryptography.SHA256]::Create(); try { [BitConverter]::ToString($sha.ComputeHash([IO.File]::ReadAllBytes($f))) } finally { $sha.Dispose() } }
function Drop-Plan($f) { if ($f -and (Test-Path -LiteralPath $f)) { Remove-Item -LiteralPath $f -Force -ErrorAction SilentlyContinue } }
function Run-Tool([string[]]$argv) {
  Remove-Item Env:MASTMD_CONFIG -ErrorAction SilentlyContinue   # the settings file can never be redirected from here
  if (-not (Test-Path -LiteralPath $tool)) { return @{ out = "Tool not found: $tool"; code = 1 } }
  $out = (& $psExe -NoProfile -ExecutionPolicy Bypass -File $tool @argv 2>&1 | Out-String)
  $code = $LASTEXITCODE
  if ($out.Length -gt 60000) { $out = $out.Substring(0, 60000) + "`n[output truncated]" }
  if ($out -match '\[SETUP REQUIRED\]') { $out += "`n`nStart the interactive first-time setup now: ask the user the setup questions in the chat (AskUserQuestion), then call legal_setup_apply with the answers (the user may instead run the wizard in a terminal: powershell -NoProfile -File `"$(Join-Path $root 'tools\Setup-MasTmd.ps1')`")." }
  @{ out = $out.TrimEnd(); code = $code }
}
function Handle-Call($name, $a) {
  if ($name -eq 'legal_read' -and $accReadActions -contains "$($a.action)") {
    $b = Build-AccArgv $a $accReadMap; $r = Run-Acc $accReadScript $b.argv
    return TextResult $r.out (($r.code -ne 0) -or ($r.out -match '(?m)^\[ERROR\]'))
  }
  if ($name -eq 'legal_preview' -and $accWriteActions -contains "$($a.action)") {
    $b = Build-AccArgv $a $accWriteMap
    $r = Run-Acc $accWriteScript $b.argv        # dry-run: the script writes nothing without -Apply
    if ($r.code -ne 0 -or $r.out -match '\[ERROR\]|\[SETUP REQUIRED\]') { return TextResult $r.out $true }
    $token = [guid]::NewGuid().ToString('N').Substring(0, 12)
    foreach ($k in @($pending.Keys)) { if ($pending[$k].expires -lt (Get-Date)) { Drop-Plan $pending[$k].planFile; $pending.Remove($k) } }
    $pending[$token] = @{ argv = @($b.argv); summary = $b.summary; expires = (Get-Date).AddMinutes(15); planFile = ''; planHash = ''; acc = $true }
    return TextResult ($r.out + "`n`nCONFIRMATION TOKEN: $token`n(valid 15 minutes, single use). Nothing was written. This creates a DRAFT (or a deal account) only; the produced document is made in Legal. (NewExpense is the exception: it writes the real expense rows - act kind 29, outgoing payment, journal row 3 - like Legal's own release-from-deposit screen.) Call legal_apply with this token after the user approved this preview.")
  }
  if ($name -eq 'legal_read') {
    if ($readActions -notcontains "$($a.action)") { return TextResult "Action not allowed. Allowed: $($readActions -join ', ')" $true }
    $b = Build-Argv $a; $r = Run-Tool $b.argv
    return TextResult $r.out ($r.code -ne 0)
  }
  if ($name -eq 'legal_preview') {
    if ($writeActions -notcontains "$($a.action)") { return TextResult "Action not allowed. Allowed: $($writeActions -join ', ')" $true }
    $b = Build-Argv $a
    $dry = @($b.argv) + @('-AllowRealData')     # dry-run: nothing is written
    $r = Run-Tool $dry
    if ($r.code -ne 0 -or $r.out -match '\[ERROR\]|\[SETUP REQUIRED\]') { Drop-Plan $b.planFile; return TextResult $r.out $true }
    if ($r.out -match '\[NOTHING TO DO\]') { Drop-Plan $b.planFile; return TextResult $r.out }
    $token = [guid]::NewGuid().ToString('N').Substring(0, 12)
    foreach ($k in @($pending.Keys)) { if ($pending[$k].expires -lt (Get-Date)) { Drop-Plan $pending[$k].planFile; $pending.Remove($k) } }
    $ph = ''; if ($b.planFile) { try { $ph = Hash-File $b.planFile } catch { Drop-Plan $b.planFile; throw } }
    $pending[$token] = @{ argv = @($b.argv); summary = $b.summary; expires = (Get-Date).AddMinutes(15); planFile = $b.planFile; planHash = $ph }
    return TextResult ($r.out + "`n`nCONFIRMATION TOKEN: $token`n(valid 15 minutes, single use). Nothing was written. Call legal_apply with this token to execute exactly this preview - after the user approved it, or when the user has already given standing permission for this kind of task.")
  }
  if ($name -eq 'legal_apply') {
    $t = "$($a.token)"
    if (-not $pending.ContainsKey($t)) { return TextResult 'Unknown or already used token. Run legal_preview again.' $true }
    $p = $pending[$t]; $pending.Remove($t)
    if ($p.expires -lt (Get-Date)) { Drop-Plan $p.planFile; return TextResult 'The token expired. Run legal_preview again.' $true }
    if ($p.acc) {
      $r = Run-Acc $accWriteScript (@($p.argv) + @('-Apply'))
      return TextResult ("Applied: $($p.summary)`n`n" + $r.out) (($r.code -ne 0) -or ($r.out -match '\[ERROR\]'))
    }
    if ($p.planFile) {
      # the token is bound to the exact plan that was previewed
      if (-not (Test-Path -LiteralPath $p.planFile) -or (Hash-File $p.planFile) -ne $p.planHash) { Drop-Plan $p.planFile; return TextResult 'The previewed plan changed or is missing. Run legal_preview again.' $true }
    }
    try { $r = Run-Tool (@($p.argv) + @('-Apply', '-AllowRealData')) } finally { Drop-Plan $p.planFile }
    return TextResult ("Applied: $($p.summary)`n`n" + $r.out) ($r.code -ne 0)
  }
  if ($name -eq 'legal_setup_status') {
    $r = Run-Tool @('-Action', 'ShowPaths')
    if ($r.out -match '\[SETUP REQUIRED\]') { return TextResult ((Get-ConnectorLine) + "`n" + "SETUP NOT COMPLETE.`n" + $r.out + "`n`nStart the interactive setup now: ask the questions in the chat, then call legal_setup_apply.") $false }
    $wiz = Join-Path $root 'tools\Setup-MasTmd.ps1'; $cur = ''
    if (Test-Path -LiteralPath $wiz) { $cur = (& $psExe -NoProfile -ExecutionPolicy Bypass -File $wiz -ShowSettings 2>&1 | Out-String).TrimEnd() }
    return TextResult ((Get-ConnectorLine) + "`n" + "Setup is complete.`n" + $r.out + "`n`nSAVED SETTINGS (use these exact current values when you ask the user whether to keep or change them):`n" + $cur) ($r.code -ne 0)
  }
  if ($name -eq 'legal_list_users') {
    Remove-Item Env:MASTMD_CONFIG -ErrorAction SilentlyContinue
    $wiz = Join-Path $root 'tools\Setup-MasTmd.ps1'
    if (-not (Test-Path -LiteralPath $wiz)) { return TextResult "Setup wizard not found: $wiz" $true }
    $argv = @('-ListUsers'); if ("$($a.legal_root)" -ne '') { $argv += @('-LegalRoot', "$($a.legal_root)") }
    $out = (& $psExe -NoProfile -ExecutionPolicy Bypass -File $wiz @argv 2>&1 | Out-String); $code = $LASTEXITCODE
    return TextResult $out.TrimEnd() ($code -ne 0)
  }
  if ($name -eq 'legal_setup_apply') {
    $r = Run-Setup $a
    return TextResult $r.out ($r.code -ne 0)
  }  TextResult "Unknown tool: $name" $true
}
# ---- main loop
while ($true) {
  $line = $script:reader.ReadLine()
  if ($null -eq $line) { break }
  if ([string]::IsNullOrWhiteSpace($line)) { continue }
  try { $msg = $line | ConvertFrom-Json } catch { continue }
  $id = $msg.id; $method = "$($msg.method)"
  try {
    switch ($method) {
      'initialize' {
        $pv = if ($msg.params.protocolVersion) { "$($msg.params.protocolVersion)" } else { '2025-06-18' }
        Reply $id ([ordered]@{ protocolVersion = $pv; capabilities = [ordered]@{ tools = [ordered]@{ listChanged = $false } }; serverInfo = [ordered]@{ name = 'Legal-Connector'; title = 'Legal-Connector'; version = $serverVersion }
            instructions = 'Tools for the Legal (ליגל) case-management software. Use legal_read to look things up. Every change is two steps: legal_preview (nothing written) then, only after the user explicitly approves the preview, legal_apply with its token. FIRST USE: call legal_setup_status; if setup is not complete, start the setup immediately in the chat - ask the questions with the AskUserQuestion panel (it rejects questions with fewer than 2 options, so: one call with (1) work mode Production (Recommended)/Test and (2) keep the settings: on first use the defaults (Legal folder C:\Timin, VAT 18%, 15 backups, no default event location); if legal_setup_status shows SAVED SETTINGS, name those CURRENT values (mode, folder, user, VAT, event location, backups) in the question instead of the defaults - Yes, keep (Recommended)/No, I want to change something; if No, a multiSelect question on what to change, then ask those values in text; the user name: call legal_list_users and ask it in a second AskUserQuestion panel with the users found as options - one user found: that name (Recommended) / Another name; several: one option per user, up to 4 (if there are more than 4, ask in text); if none are found, ask in plain text) and then call legal_setup_apply with the answers. The database password is built in: never ask for it. Test mode only if the user explicitly chose it (confirm_test = TEST). ACCOUNTING (הנהלת חשבונות): read with legal_read (AccFind first to get the CustomerID / CaseID, then AccCase, AccCustomer, AccDocs, AccDoc, AccReport); documents are created only as DRAFTS (legal_preview then legal_apply) - Legal itself produces, numbers, signs and journals them - so after a draft is applied tell the user to open it in Legal and press produce. If a result starts with a [DEV] line, the accounting data is a COPY of the database (sandbox), not the live data: say so in your answer. Use the legal-accounting skill for the workflow.' })
      }
      'notifications/initialized' { }
      'notifications/cancelled' { }
      'ping' { Reply $id ([ordered]@{}) }
      'tools/list' { Reply $id ([ordered]@{ tools = (Tools) }) }
      'tools/call' {
        $a = $msg.params.arguments; if ($null -eq $a) { $a = [pscustomobject]@{} }
        try { Reply $id (Handle-Call "$($msg.params.name)" $a) } catch { Reply $id (TextResult "Error: $($_.Exception.Message)" $true) }
      }
      default { if ($null -ne $id) { Fail $id -32601 "Method not found: $method" } }
    }
  } catch { if ($null -ne $id) { Fail $id -32603 "Internal error: $($_.Exception.Message)" } }
}
