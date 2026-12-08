<#
  Write tool for MasTmd.mdb (documents + calendar events). Dry-run by default; add -Apply to write.
  Runs only in 32-bit Windows PowerShell (relaunches itself if started in 64-bit / PowerShell 7).

  Actions:
    ListKinds                                   supported event kinds and what they create
    Find   -Name <text>                         find cases by client name
    Info   -Case <CaseID>                       case summary, folder, acts
    AddEvent -Case <id> -Kind <id|name> -Text <t> [-Date yyyy-MM-dd] [-Start HH:mm] [-End HH:mm] [-Color n] [-Amount n] [-NoAlarm]
    AddDocument -Case <id> -File <path> [-Kind 1|2] [-Text <title>] [-Date yyyy-MM-dd] [-Move]
    Rename -Act <id> -NewText <title>           renames description + file name (ActTeur + DocPath + file)
    Move   -Act <id> -ToCase <id>               moves a document to another case / sub-folder case
    Delete -Act <id>                            deletes like the app (row + tblBankDeletes + file -> DeletedFiles [+ Outlook bin])
    NewCase -First <first name> -Last <family name> [-SueKind 24|22|98|20|102] [-Phone n] [-CustomerId id] (-Test | -AllowRealData)
                                                creates customer (unless -CustomerId) + case + stage + details (+4 value rows for torts)
    SetStatus -Case <id> -Text <status>         changes ONLY the status text (CaseStatus). Refuses "סגור", closed cases and statuses that do not exist yet
    CloseCase -Case <id> [-Date yyyy-MM-dd]     closing = status "סגור" AND CaseCloseDate (default today) together
    ReopenCase -Case <id> [-Text <new status>]  opens a case: clears CaseCloseDate; status becomes empty (or -Text, which must exist)
    ListStages -Case <id>                       stages of the case's process model, current stage marked
    SetStage -Case <id> -Text <stage name|NodeID>   moves the case to a stage like Legal does: new tblCaseNodeFlow row + tblCase.CurrentFlowID + NodeCaption
    RemoveStatus -Text <status>                 removes a catalog status that no case uses (never 9999); needs -AllowRealData
    DeleteFlow -Case <id> -Flow <FlowID>        deletes a stage-history row of the case (never the current stage, never one referenced by acts)
    ListStatuses                                statuses that exist (catalog tblBankStatusText + values already used in cases)
    FindStatus -Text <status>                   exact match or similar existing statuses (use BEFORE creating a new one)
    AddStatus -Text <status> [-NotSimilar]      adds a status to the catalog; refuses if a similar one exists unless the user rejected the similar ones (-NotSimilar). Needs -AllowRealData
    NewSubfolder -Case <parent case or sub-folder id> -Name <folder name>   creates a sub-folder (case type 77) + empty directory
    RenameFolder -Case <sub-folder case id> -NewText <name>                 renames sub-folder (CaseSubject, directory, DocPath of everything inside)
    Query -Sql <SELECT ...> [-MaxRows n]        READ-ONLY: runs one SELECT (read-only connection; no write keywords, no password-like columns, whitelisted functions)
    ListAllKinds                                the full kinds catalog (tblBankActKind): id | name | group | app type | colour | what the tool can do with it
    SetKind -Act <id> -Kind <id|name>           changes the kind (ActKindID) of an existing document (not calendar events); nothing else is touched
    NewVersion -Act <doc> [-File <new file>]    creates a new version of a document like Legal's version dialog: new act (same kind/title), old act becomes kind 54, tblCaseActVer link, old file copied to VerFiles
    LinkVersion -Act <old doc> -Child <newer doc>   makes an existing document the newer version of another (old one becomes kind 54 + tblCaseActVer row + copy in VerFiles); nothing is deleted
    ScanClientFolder -Case <root case> -Source <local client folder>   READ-ONLY: compares the local client folder with the case in Legal (compact: acts, local files, MATCH / LOCAL_ONLY / LEGAL_ONLY, same-basename and same-size groups). -Source must be under an allowed source folder (setting SourceRoots, set with the setup: source_root)
    OrganizeCase -Case <root case> -PlanFile <json in the tool's plans folder>   one plan = many steps (NewSubfolder, SetKind, Rename, Move, AddDocument, LinkVersion; never Delete), ONE backup, steps run in order, stops at the first failure. Dry-run = full simulation on a scratch copy of the database (nothing is written, no file is touched). Idempotent: steps that are already satisfied are SKIPped.
    SetCase -Case <root case or sub-folder> -Fields <json>   edits the fields of the case screen (פרטי תיק): column -> value (null/empty clears); shows old -> new; unverified screen mappings are flagged [WARN]; also tblCaseDetail.CaseHashTags. Not editable here (with the reason in the error): customer link, case number, case type, status/close date, stage, creator
    AddSide -Case <id> -Fields <json>           adds an additional side of the case (tblCaseSides: TypeID from tblBankCaseSides, Lname, Pname, Notes, CustomerID_Link). The main opposing party / opposing lawyer of the case screen are SetCase fields LeasCustID / OtherLawID
    SetSide -Side <CaseSideID> -Fields <json>   edits a side of a case
    AddCaseContact -Case <id> -CustomerId <id> [-Text <role>]   links a customer/contact to the case with a role note (tblCaseCust: ccCustomerID + ccNotes = "תפקיד") = the contacts / additional parties of the case screen
    SetCaseContact -Contact <ccID> [-CustomerId <id>] [-Text <role>]   changes the customer or the role note of such a link (empty -Text clears the note)
    NetDocs [-Case <id>] [-From yyyy-MM-dd] [-To yyyy-MM-dd] [-NetType decision,judgment,motion,response,pleading,protocol,notice,mail,other]   READ-ONLY: court documents received from Net HaMishpat (tblCaseNet + acts of kind 57), classified, with filing side, judge, motion no., and flags for acts without a title (with a suggested title); without -Case: every case
    FindCustomer -Name <text>                   READ-ONLY: finds customers/contacts by name, ID number, phone, e-mail or city
    GetCustomer (-CustomerId <id> | -Case <id>) READ-ONLY: every field of the customer (tblCustomer), the empty ones listed, and the customer's cases
    SetCustomer -CustomerId <id> -Fields <json>  edits / adds / clears customer details (JSON object column -> value; null or empty clears); shows old -> new; ChangeDate is updated; name changes need -AllowRename
    NewCustomer -Fields <json>                  creates a customer/contact without a case (kind via CkindID: 1 client, 2 lawyer, 3 contact, 4 insurer ...)
    (-FieldsB64 <base64 of the UTF-8 JSON> is the same as -Fields and is what the MCP server uses, because quotes do not survive Windows PowerShell 5.1 argument passing)
  Safety: dry-run unless -Apply; DB backup before every -Apply; only cases listed in mastmd.config.json
  (TestCaseIds) unless -AllowRealData; every run is logged to write-log.jsonl.
#>
[CmdletBinding()]
param(
  [Parameter(Mandatory)][ValidateSet('ListKinds','ListAllKinds','Query','SetKind','NewVersion','LinkVersion','GetCustomer','FindCustomer','SetCustomer','NewCustomer','Find','Info','AddEvent','AddDocument','Rename','Move','Delete','NewCase','NewSubfolder','RenameFolder','SetStatus','CloseCase','ReopenCase','ListStatuses','FindStatus','AddStatus','RemoveStatus','ListStages','SetStage','DeleteFlow','ShowPaths','SetRoot','ScanClientFolder','OrganizeCase','SetCase','AddSide','SetSide','AddCaseContact','SetCaseContact','AccEnv','NetDocs')][string]$Action,
  [string]$Source, [string]$PlanFile, [string]$From, [string]$To, [string]$NetType, [int]$Side, [int]$Contact,
  [int]$Case, [int]$Act, [int]$ToCase, [string]$Name, [string]$Sql, [int]$MaxRows = 200, [int]$Child, [string]$Fields, [string]$FieldsB64, [switch]$AllowRename,
  [string]$Kind, [string]$Text, [string]$NewText, [string]$Date, [string]$Start, [string]$End,
  [string]$File, [string]$Amount, [int]$Color,
  [string]$First, [string]$Last, [string]$Phone, [int]$CustomerId, [int]$SueKind,
  [string]$DbOverride, [string]$LegalRoot, [string]$Path, [int]$Flow, [switch]$NotSimilar,
  [switch]$Test, [switch]$AsPlan, [switch]$Move, [switch]$NoAlarm, [switch]$Apply, [switch]$AllowRealData
)
if ([Environment]::Is64BitProcess) {
  $ps32 = Join-Path $env:WINDIR 'SysWOW64\WindowsPowerShell\v1.0\powershell.exe'
  $a = @('-NoProfile','-File',$PSCommandPath)
  foreach ($k in $PSBoundParameters.Keys) { $v = $PSBoundParameters[$k]; if ($v -is [switch]) { if ($v.IsPresent) { $a += "-$k" } } else { $a += "-$k"; $a += "$v" } }
  & $ps32 @a
  exit $LASTEXITCODE
}
$script:BoundParams = @{}; foreach ($bk in $PSBoundParameters.Keys) { $script:BoundParams[$bk] = $true }
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [Text.Encoding]::UTF8
$script:Here = $PSScriptRoot
$cfgFile = $(if ($env:MASTMD_CONFIG) { $env:MASTMD_CONFIG } else { Join-Path $env:APPDATA 'MasTmd\config.json' })
$script:CfgFile = $cfgFile
$script:Cfg = $null
if (Test-Path -LiteralPath $cfgFile) { try { $script:Cfg = Get-Content -LiteralPath $cfgFile -Raw -Encoding UTF8 | ConvertFrom-Json } catch { $script:CfgFile = $cfgFile
$script:Cfg = $null } }
if ($null -eq $script:Cfg -or $script:Cfg.SetupComplete -ne $true) {
  Write-Output '[SETUP REQUIRED] First-time setup has not been completed on this computer. Run the Legal setup (/legal-massadit:legal-setup): ask the user the setup questions in the chat, then run Setup-MasTmd.ps1 -Auto with the user''s answers (the user may also run Setup-MasTmd.ps1 in a terminal). Settings are saved in %APPDATA%\MasTmd\config.json. Never edit that file directly.'
  exit 2
}
function Get-DbPassword {
  if ($script:Cfg.PasswordProtected) { $ss = ConvertTo-SecureString "$($script:Cfg.PasswordProtected)"; return [Runtime.InteropServices.Marshal]::PtrToStringAuto([Runtime.InteropServices.Marshal]::SecureStringToBSTR($ss)) }
  if ("$($script:Cfg.Password)" -ne '') { return "$($script:Cfg.Password)" }
  'laroche'   # built-in: the Legal database password is the same for every installation
}
function Cfg($n,$d) { $v = $script:Cfg.$n; if ($null -ne $v -and "$v".Trim() -ne '') { "$v" } else { $d } }
# Legal partition root: -LegalRoot parameter > LegalRoot in mastmd.config.json > default C:\Timin
$script:RootSource = 'default C:\Timin'
$script:Root = 'C:\Timin'
if ($LegalRoot) { $script:Root = $LegalRoot; $script:RootSource = '-LegalRoot parameter' }
elseif (Cfg 'LegalRoot' '') { $script:Root = Cfg 'LegalRoot' ''; $script:RootSource = 'LegalRoot in the settings file' }
$script:DbPath = $(if ($DbOverride) { $DbOverride } else { Join-Path $script:Root (Cfg 'DbFileName' 'MasTmd.mdb') })
$script:DocBase = Join-Path $script:Root (Cfg 'DocsFolder' 'tmpDocs')
$script:DelDir  = Join-Path $script:Root (Cfg 'DeletedFolder' 'DeletedFiles')
$script:User = $script:Cfg.User
$script:Vat  = [int]$script:Cfg.Vat
# TestMode (mastmd.config.json): true = test shortcuts allowed; false/missing = PRODUCTION, real data only.
# Only the user edits this flag; the tool has no action that changes it.
$script:TestMode = ((Cfg 'TestMode' 'false') -in 'true','True','TRUE','1')
function Get-TestIds { if ($script:TestMode) { @($script:Cfg.TestCaseIds) } else { @() } }
if (-not $script:TestMode -and ($Test -or $DbOverride)) {
  Write-Output '[ERROR] TEST MODE IS OFF (TestMode=false in mastmd.config.json): -Test and -DbOverride are not allowed. This installation works with real data only.'
  exit 1
}
$script:Apply = [bool]$Apply
$script:Undo = New-Object System.Collections.ArrayList
$script:Results = New-Object System.Collections.ArrayList

# Quiet = used by OrganizeCase (compact output): messages are collected in Notes instead of printed.
# Sim   = OrganizeCase dry-run: the database is a scratch copy (writes are real there) and file operations are virtual (VF = exists/removed overlay, VS = sizes).
$script:Quiet = $false; $script:Sim = $false; $script:SimTmp = $null
$script:Notes = New-Object System.Collections.ArrayList
$script:VF = @{}; $script:VS = @{}
function Say($m)  { if ($script:Quiet) { [void]$script:Notes.Add("$m") } else { Write-Host $m } }
function Plan($m) { if ($script:Quiet) { return }; if ($script:Apply) { Write-Host "[DO]   $m" } else { Write-Host "[PLAN] $m" } }
function FExists($p) { $k = "$p".ToLower(); if ($script:Sim -and $script:VF.ContainsKey($k)) { return [bool]$script:VF[$k] }; Test-Path -LiteralPath $p }
function FSize($p) { $k = "$p".ToLower(); if ($script:Sim -and $script:VS.ContainsKey($k)) { return [long]$script:VS[$k] }; if (Test-Path -LiteralPath $p -PathType Leaf) { return [long](Get-Item -LiteralPath $p).Length }; [long]-1 }
function Nz($v,$d=$null) { if ($v -is [DBNull] -or $null -eq $v) { $d } else { $v } }
function Tm($h,$m) { [datetime]::new(1899,12,30,$h,$m,0) }
function Sanitize($s) { $t = ("$s" -replace '"',[string][char]0x05F4); $t = ($t -replace '[\\/:*?<>|\r\n]+',' ').Trim(); $t = $t -replace '\s{2,}',' '; if ($t.Length -gt 99) { $t = $t.Substring(0,99).Trim() }; $t }
function ParseDate($s) {
  if (-not $s) { return (Get-Date).Date }
  foreach ($f in 'yyyy-MM-dd','dd/MM/yyyy','d/M/yyyy') { $r = [datetime]::MinValue; if ([datetime]::TryParseExact($s,$f,$null,'None',[ref]$r)) { return $r } }
  throw "Bad date '$s' (use yyyy-MM-dd)"
}
function ParseTime($s,$def) {
  if (-not $s) { return $def }
  $r = [datetime]::MinValue; if ([datetime]::TryParseExact($s,'H:mm',$null,'None',[ref]$r)) { return (Tm $r.Hour $r.Minute) }
  throw "Bad time '$s' (use HH:mm)"
}

# ---------------- DB ----------------
$script:Conn = $null; $script:Tx = $null
function Open-Db([switch]$ReadOnly) {
  $script:Conn = New-Object System.Data.OleDb.OleDbConnection("Provider=Microsoft.Jet.OLEDB.4.0;Data Source=$($script:DbPath);Mode=$(if ($ReadOnly) { 'Read' } else { 'Share Deny None' });Jet OLEDB:Database Password=$(Get-DbPassword)")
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
function Do-Insert($table,$vals,[switch]$Identity) {
  $c = [ordered]@{}; foreach ($k in $vals.Keys) { if ($null -ne $vals[$k]) { $c[$k] = $vals[$k] } }
  Plan ("INSERT $table : " + (($c.Keys | ForEach-Object { "$_=$($c[$_])" }) -join '; '))
  if (-not $script:Apply) { return -1 }
  $cmd = $script:Conn.CreateCommand(); $cmd.Transaction = $script:Tx
  $cols = @($c.Keys)
  $cmd.CommandText = "INSERT INTO [$table] (" + (($cols | ForEach-Object { "[$_]" }) -join ',') + ") VALUES (" + (($cols | ForEach-Object { '?' }) -join ',') + ")"
  foreach ($k in $cols) { Add-Param $cmd "p_$k" $c[$k] }
  [void]$cmd.ExecuteNonQuery()
  $id = $null
  if ($Identity) { $c2 = $script:Conn.CreateCommand(); $c2.Transaction = $script:Tx; $c2.CommandText = 'SELECT @@IDENTITY'; $id = [int]$c2.ExecuteScalar() }
  [void]$script:Results.Add([pscustomobject]@{ op = 'insert'; table = $table; id = $id })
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
  [void]$script:Results.Add([pscustomobject]@{ op = 'update'; table = $table; key = $keyVal })
}
function Do-Delete($table,$keyCol,$keyVal) {
  Plan "DELETE FROM $table WHERE $keyCol=$keyVal"
  if (-not $script:Apply) { return }
  $cmd = $script:Conn.CreateCommand(); $cmd.Transaction = $script:Tx
  $cmd.CommandText = "DELETE FROM [$table] WHERE [$keyCol]=?"; Add-Param $cmd 'k' $keyVal
  [void]$cmd.ExecuteNonQuery()
  [void]$script:Results.Add([pscustomobject]@{ op = 'delete'; table = $table; key = $keyVal })
}
# ---------------- files ----------------
function Do-FileMove($from,$to,[switch]$Copy) {
  Plan ("FILE " + $(if ($Copy) { 'copy' } else { 'move' }) + " : $from -> $to")
  if (-not $script:Apply) { return }
  if ($script:Sim) {
    if (-not (FExists $from)) { throw "File missing on disk: $from" }
    if (FExists $to) { throw "Target file already exists: $to" }
    $script:VS["$to".ToLower()] = (FSize $from); $script:VF["$to".ToLower()] = $true
    if (-not $Copy) { $script:VF["$from".ToLower()] = $false }
    return
  }
  $dir = Split-Path $to -Parent; if (-not (Test-Path -LiteralPath $dir)) { New-Item -ItemType Directory -Force $dir | Out-Null }
  if (Test-Path -LiteralPath $to) { throw "Target file already exists: $to" }
  if ($Copy) { Copy-Item -LiteralPath $from -Destination $to; $script:UndoArgs += ,$to }
  else { Move-Item -LiteralPath $from -Destination $to; $script:UndoMoves += ,@($to,$from) }
}
$script:UndoArgs = @(); $script:UndoMoves = @()
function Undo-Files {
  foreach ($t in $script:UndoArgs) { Remove-Item -LiteralPath $t -ErrorAction SilentlyContinue }
  foreach ($m in $script:UndoMoves) { if (Test-Path -LiteralPath $m[0]) { Move-Item -LiteralPath $m[0] -Destination $m[1] -ErrorAction SilentlyContinue } }
}
function Backup-Db {
  $dir = $(if (Cfg 'BackupDir' '') { Cfg 'BackupDir' '' } else { Join-Path $script:Here 'backups' }); if (-not (Test-Path $dir)) { New-Item -ItemType Directory $dir | Out-Null }
  $b = Join-Path $dir ("auto-" + (Get-Date -Format 'yyyyMMdd-HHmmss') + ".mdb")
  Copy-Item -LiteralPath $script:DbPath -Destination $b
  Get-ChildItem $dir -Filter 'auto-*.mdb' | Sort-Object LastWriteTime -Descending | Select-Object -Skip ([int]$script:Cfg.BackupsToKeep) | Remove-Item -ErrorAction SilentlyContinue
  Say "[BACKUP] $b"; $b
}
# ---------------- domain helpers ----------------
function Get-CaseRow($id) { $r = (Q "SELECT * FROM tblCase WHERE CaseID=$id").Rows; if ($r.Count -eq 0) { throw "Case $id not found" }; $r[0] }
function Get-Chain($id) {
  $subs = New-Object System.Collections.ArrayList; $row = Get-CaseRow $id; $n = 0
  while ((Nz $row.SueKind 0) -eq 77 -and (Nz $row.CaseParentID 0) -gt 0 -and $n -lt 12) { [void]$subs.Insert(0, "$($row.CaseSubject)"); $row = Get-CaseRow $row.CaseParentID; $n++ }
  [pscustomobject]@{ Root = $row; Subs = @($subs) }
}
function Get-DocDir($id) {
  $ch = Get-Chain $id
  $p = Join-Path $script:DocBase ("$($ch.Root.CaseCustName) $($ch.Root.CaseNum)")
  foreach ($s in $ch.Subs) { $p = Join-Path $p $s }
  $p
}
function Get-Client($id) {
  $ch = Get-Chain $id; $c = (Q "SELECT Pname,Lname FROM tblCustomer WHERE CustomerID=$($ch.Root.CustomerID)").Rows
  if ($c.Count -eq 0) { return '' }
  (("$(Nz $c[0].Pname '') $(Nz $c[0].Lname '')").Trim())
}
function Get-Pname($id) { $ch = Get-Chain $id; $c = (Q "SELECT Pname FROM tblCustomer WHERE CustomerID=$($ch.Root.CustomerID)").Rows; if ($c.Count) { "$(Nz $c[0].Pname '')" } else { '' } }
function Assert-Allowed($caseId) {
  if ($AllowRealData) { return }
  $rootId = [int]((Get-Chain $caseId).Root.CaseID)
  if (@(Get-TestIds) -notcontains [int]$caseId -and @(Get-TestIds) -notcontains $rootId) { throw "Case $caseId is not in TestCaseIds (mastmd.config.json). Use -AllowRealData only with explicit user approval for real data." }
}
function Get-ActRow($id) { $r = (Q "SELECT * FROM tblCaseAct WHERE ActID=$id").Rows; if ($r.Count -eq 0) { throw "Act $id not found" }; $r[0] }
function Get-KindName($k) { $r = (Q "SELECT ActKindTeur,ActKindSugID FROM tblBankActKind WHERE ActKindID=$k").Rows; if ($r.Count) { @{ Name = "$($r[0].ActKindTeur)"; Sug = [int](Nz $r[0].ActKindSugID 0) } } else { @{ Name = ''; Sug = 0 } } }
$script:Templates = @{
  14 = @{ Type = 'cal';  Prod = 3; Color = 7;  Alarm = 30; Loc = $true  }
  3  = @{ Type = 'cal';  Prod = 4; Color = 16; Alarm = 0;  Loc = $false }
  4  = @{ Type = 'cal';  Prod = 3; Color = 4;  Alarm = 30; Loc = $true  }
  11 = @{ Type = 'cal';  Prod = 3; Color = 1;  Alarm = 0;  Loc = $true  }
  7  = @{ Type = 'task'; Prod = 2 }
  15 = @{ Type = 'call'; Prod = 5 }
  39 = @{ Type = 'note' }
  66 = @{ Type = 'note' }
  52 = @{ Type = 'damage'; Prod = 8 }
}
function Resolve-Kind($s) {
  if (-not $s) { throw 'Kind required (see ListKinds)' }
  $id = 0; if ([int]::TryParse($s,[ref]$id)) { return $id }
  $r = (Q "SELECT ActKindID,ActKindTeur FROM tblBankActKind").Rows | Where-Object { "$($_.ActKindTeur)".Trim() -eq $s.Trim() }
  $r = @($r)
  if ($r.Count -ne 1) { throw "Kind '$s' not found / ambiguous (use the numeric id; see ListKinds)" }
  [int]$r[0].ActKindID
}
function Log-Run($extra) {
  $o = [ordered]@{ time = (Get-Date).ToString('s'); action = $Action; applied = $script:Apply; user = $script:User; results = @($script:Results) }
  foreach ($k in $extra.Keys) { $o[$k] = $extra[$k] }
  ($o | ConvertTo-Json -Depth 5 -Compress) | Add-Content -Path (Join-Path $script:Here 'write-log.jsonl') -Encoding UTF8
}
function Is-Calendar($kindId) { $t = $script:Templates[[int]$kindId]; if ($t) { return $t.Type -eq 'cal' }; $s = (Get-KindName $kindId).Sug; return ($s -eq 2 -or $s -eq 5) }

# ---------------- actions ----------------
function Do-ListKinds {
  Say 'Event kinds with a verified template (ActKindID | name | creates):'
  foreach ($k in ($script:Templates.Keys | Sort-Object)) { $t = $script:Templates[$k]; Say ("  {0,-3} | {1,-14} | {2}{3}" -f $k,(Get-KindName $k).Name,$t.Type,$(if ($t.Type -eq 'cal') { " (+tblBasket, color $($t.Color), product $($t.Prod))" } else { " (product $($t.Prod))" })) }
  Say 'Other kinds in group 2 (court hearings) use the "hearing" template (untested); group 5 (meetings) use the "meeting" template (untested).'
  Say 'Document kinds: 1 outgoing letter, 2 incoming letter (AddDocument).'
}
function Do-Find {
  if (-not $Name) { throw '-Name required' }
  $n = $Name.Replace("'","''")
  (Q "SELECT CaseID,CaseNum,CaseCustName,SueKind,CaseParentID FROM tblCase WHERE CaseCustName LIKE '%$n%' OR CaseSubject LIKE '%$n%'").Rows | ForEach-Object { Say ("case {0} | num {1} | {2} | sueKind {3} | parent {4}" -f $_.CaseID,$_.CaseNum,$_.CaseCustName,$_.SueKind,(Nz $_.CaseParentID '')) }
}
function Do-Info {
  if (-not $Case) { throw '-Case required' }
  $r = Get-CaseRow $Case; $ch = Get-Chain $Case
  Say ("Case {0} | num {1} | {2} | sueKind {3} | parent {4}" -f $r.CaseID,$r.CaseNum,$r.CaseCustName,$r.SueKind,(Nz $r.CaseParentID ''))
  Say "Folder: $(Get-DocDir $Case)  (exists: $(Test-Path -LiteralPath (Get-DocDir $Case)))"
  Say "Client (LReciver format): $(Get-Client $Case) | allowed for writes: $([bool]($AllowRealData -or (@(Get-TestIds) -contains $Case) -or (@(Get-TestIds) -contains [int]$ch.Root.CaseID)))"
  $kids = (Q "SELECT CaseID,CaseSubject FROM tblCase WHERE CaseParentID=$Case AND SueKind=77").Rows
  foreach ($k in $kids) { Say ("  sub-folder case {0}: {1}" -f $k.CaseID,$k.CaseSubject) }
  $cts = @(Get-CaseContacts $Case)
  if ($cts.Count -gt 0) { Say 'Contacts / additional parties (tblCaseCust: row | customer | name | role note):'; foreach ($ct in $cts) { $cn = (Q "SELECT Pname,Lname FROM tblCustomer WHERE CustomerID=$([int]$ct.ccCustomerID)").Rows; Say ("  {0} | {1} | {2} | {3}" -f $ct.ccID,$ct.ccCustomerID,$(if ($cn.Count) { (("$(Nz $cn[0].Lname '') $(Nz $cn[0].Pname '')").Trim()) } else { 'MISSING CUSTOMER' }),(Fmt-CustVal $ct.ccNotes)) } }
  Say 'Acts (ActID | kind | due | text | file):'
  $vermap = @{}; foreach ($vr in (Q 'SELECT ActID,ActIDChild FROM tblCaseActVer').Rows) { $vermap[[int]$vr.ActID] = [int]$vr.ActIDChild }
  $verparent = @{}; foreach ($k in $vermap.Keys) { $verparent[$vermap[$k]] = $k }
  (Q "SELECT ActID,ActKindID,ActDueDate,ActTeur,DocPath,ActDocNum FROM tblCaseAct WHERE CaseID=$Case ORDER BY ActID").Rows | ForEach-Object {
    $f = ''; if ($_.DocPath -isnot [DBNull] -and $_.DocPath) { $f = $(if (Test-Path -LiteralPath (Resolve-DocPath $_.DocPath)) { 'file OK' } else { 'FILE MISSING' }) }
    $vm = ''; $aid = [int]$_.ActID; if ($vermap.ContainsKey($aid)) { $vm += " [old version -> newer act $($vermap[$aid])]" }; if ($verparent.ContainsKey($aid)) { $vm += " [newer version of act $($verparent[$aid])]" }; if ("$(Nz $_.ActDocNum '')") { $vm += " [doc no. $($_.ActDocNum)]" }
    Say ("  {0} | {1} {2} | {3:yyyy-MM-dd} | {4} | {5}{6}" -f $_.ActID,$_.ActKindID,(Get-KindName $_.ActKindID).Name,(Nz $_.ActDueDate (Get-Date '2000-01-01')),(("$($_.ActTeur)" -replace "\r?\n",' ⏎ ')),$f,$vm)
  }
  $nn = [int](Q "SELECT COUNT(*) AS n FROM tblCaseAct WHERE CaseID=$Case AND (ActKindID=57 OR InputUser='נטהמשפט')").Rows[0].n
  if ($nn -gt 0) { Say "Net HaMishpat (נט המשפט): $nn act(s) of kind 57 in this folder; NetDocs -Case $($ch.Root.CaseID) lists every court document of the case classified (decision / judgment / motion / response / pleading), with the filing side, the judge and the acts without a title." }
}

# ---------------- Net HaMishpat (נט המשפט) ----------------
# Legal downloads the court documents of a case from Net HaMishpat into tblCaseNet (one row per court item) and saves each file as an act
# of kind 57 "נט המשפט" (InputUser 'נטהמשפט', Lsender = the filing side, ActDueDate = the court date), whose title (ActTeur) is often empty.
# tblCaseNet: CaseID = the ROOT case; ActID = the act (0 = no file in Legal); NetDate = court date; NetNotes = the Net description
# ("בקשה של תובע 1 ...", "החלטה על בקשה של נתבע 1 ...", "פסק דין שניתנה ע'י ..."); NetType (tblBankCaseNet) 1 motion/decision, 4 pleading, 5 decision;
# NetDocTypeID 60 motion, 71 decision on a motion, 73 judgment, 379 response, 4 statement of claim, 27 statement of defence, 103 pleading attachment;
# NetNum = motion number in the case; DecSigner = the judge; DocStatus -1 = not downloaded / cancelled. The same decision can appear twice (NetType 1 and 5, same NetDocID).
$script:NetCats = [ordered]@{ judgment = 'פסק דין'; decision = 'החלטה'; motion = 'בקשה'; response = 'תגובה/תשובה'; pleading = 'כתב טענות'; protocol = 'פרוטוקול'; notice = 'הודעת מזכירות'; mail = 'הודעת דוא"ל מנט המשפט'; other = 'מסמך בית משפט (לא מסווג)' }
function Get-NetCategory([int]$dt, [int]$nt, [string]$text) {
  switch ($dt) { 73 { return 'judgment' } 71 { return 'decision' } 60 { return 'motion' } 379 { return 'response' } 4 { return 'pleading' } 27 { return 'pleading' } 103 { return 'pleading' } }
  $t = "$text".Trim()
  if ($t -match '^פסק\s*דין') { return 'judgment' }
  if ($nt -eq 5) { return 'decision' }
  if ($nt -eq 4) { return 'pleading' }
  if ($t -match 'Net_hamishpat|^מייל') { if ($t -match 'פסק\s*דין') { return 'judgment' }; if ($t -match 'החלטה') { return 'decision' }; return 'mail' }
  if ($t -match 'פרוטוקול') { return 'protocol' }
  if ($t -match 'הודעת\s*מזכירות') { return 'notice' }
  if ($t -match '^החלטה|שניתנה\s+ע') { return 'decision' }
  if ($t -match 'כתב\s*(תביעה|הגנה|תשובה|בי-דין)|תצהיר\s*עדות') { return 'pleading' }
  if ($t -match '^(תגובה|תשובה)') { return 'response' }
  if ($t -match '^(בקשה|הודעה)') { return 'motion' }
  'other'
}
function Get-NetSide([string]$text, [string]$lsender, [int]$dt) {
  $m = [regex]::Match("$text", '(?:של|מטעם)\s+ה?((?:תובע|נתבע|מבקש|משיב|צד\s*ג)(?:ת|ים|ות)?)\s*(\d*)')
  if ($m.Success) { return ("$($m.Groups[1].Value) $($m.Groups[2].Value)").Trim() }
  if ($dt -eq 4) { return 'תובע' }; if ($dt -eq 27) { return 'נתבע' }
  "$lsender".Trim()
}
function Get-NetJudge([string]$signer, [string]$text) {
  if ("$signer".Trim()) { return "$signer".Trim() }
  $m = [regex]::Match("$text", "ע['׳`"״]?י\s+([^\(\)–\-\d]+)")
  if ($m.Success) { return ($m.Groups[1].Value -replace '\s{2,}', ' ').Trim() }
  ''
}
function Get-NetScope($id) {
  $ids = New-Object System.Collections.ArrayList; [void]$ids.Add([int]$id); $front = @([int]$id); $n = 0
  while ($front.Count -gt 0 -and $n -lt 12) {
    $rows = (Q ("SELECT CaseID FROM tblCase WHERE SueKind=77 AND CaseParentID IN (" + ($front -join ',') + ")")).Rows
    $front = @(); foreach ($r in $rows) { $c = [int]$r.CaseID; if (-not $ids.Contains($c)) { [void]$ids.Add($c); $front += $c } }; $n++
  }
  @($ids)
}
function Get-FileMd5([string]$p) {   # .NET only (no Get-FileHash): works even when the PowerShell utility module is not loaded
  $md5 = [Security.Cryptography.MD5]::Create(); $fs = $null
  try { $fs = [IO.File]::Open($p, [IO.FileMode]::Open, [IO.FileAccess]::Read, [IO.FileShare]::ReadWrite); [BitConverter]::ToString($md5.ComputeHash($fs)) } finally { if ($fs) { $fs.Dispose() }; $md5.Dispose() }
}
function Do-NetDocs {
  $dFrom = $null; $dTo = $null   # (PowerShell names are case-insensitive: $from would be the -From parameter itself)
  if ($From) { $dFrom = ParseDate $From }; if ($To) { $dTo = ParseDate $To }
  $want = @(); if ($NetType) { $want = @("$NetType".ToLower() -split '[,\s]+' | Where-Object { $_ }); foreach ($w in $want) { if (-not $script:NetCats.Contains($w)) { throw "NetType '$w' unknown. Use: $(@($script:NetCats.Keys) -join ', ') (comma-separated)" } } }
  $rootCache = @{}
  function RootOf([int]$cid) { if (-not $rootCache.ContainsKey($cid)) { try { $rootCache[$cid] = (Get-Chain $cid).Root } catch { $rootCache[$cid] = $null } }; $rootCache[$cid] }
  $scopeTxt = 'all cases'
  if ($Case) {
    $ch = Get-Chain $Case; $rid = [int]$ch.Root.CaseID; $scope = @(Get-NetScope $rid)
    $scopeTxt = "case $rid $("$($ch.Root.CaseCustName)".Trim()) (root + $($scope.Count - 1) sub-folder(s))"
    $inList = $scope -join ','
    $netRows = (Q "SELECT * FROM tblCaseNet WHERE CaseID IN ($inList)").Rows
    $actWhere = "CaseID IN ($inList)"
  } else {
    $netRows = (Q 'SELECT * FROM tblCaseNet').Rows
    $actWhere = '1=1'
  }
  # 1. court items from tblCaseNet, merged by NetDocID
  $items = [ordered]@{}
  foreach ($r in $netRows) {
    $key = "$(Nz $r.NetDocID '')"; if (-not $key -or $key -eq '0') { $key = "net$($r.NetID)" }
    $notes = ("$(Nz $r.NetNotes '')" -replace '\s{2,}', ' ').Trim()
    if (-not $items.Contains($key)) { $items[$key] = [pscustomobject]@{ Root = [int](Nz $r.CaseID 0); Date = (Nz $r.NetDate $null); Notes = ''; Dt = 0; Nt = [int](Nz $r.NetType 0); Num = 0; Signer = ''; ActID = 0; Status = -1; Net = $true } }
    $it = $items[$key]
    if (-not $it.Notes -and $notes) { $it.Notes = $notes }
    $dt = [int](Nz $r.NetDocTypeID 0); if ($dt -gt 1 -and $it.Dt -le 1) { $it.Dt = $dt } elseif ($it.Dt -eq 0) { $it.Dt = $dt }
    if ([int](Nz $r.NetType 0) -ne 5) { $it.Nt = [int](Nz $r.NetType 0) }
    $nu = [int](Nz $r.NetNum 0); if ($nu -gt 0) { $it.Num = $nu }
    if ("$(Nz $r.DecSigner '')".Trim()) { $it.Signer = "$($r.DecSigner)".Trim() }
    if ([int](Nz $r.ActID 0) -gt 0) { $it.ActID = [int]$r.ActID }
    if ([int](Nz $r.DocStatus -1) -gt $it.Status) { $it.Status = [int](Nz $r.DocStatus -1) }
  }
  # 2. the acts: kind 57, created by the Net import, or linked from tblCaseNet (even if their kind was changed since)
  $linked = @($items.Values | Where-Object { $_.ActID -gt 0 } | ForEach-Object { $_.ActID })
  $aw = "(ActKindID=57 OR InputUser='נטהמשפט'" + $(if ($linked.Count) { " OR ActID IN (" + ($linked -join ',') + ")" } else { '' }) + ")"
  $acts = @{}
  foreach ($a in (Q "SELECT ActID,CaseID,ActKindID,ActTeur,DocPath,Lsender,InputUser,ActDate,ActDueDate FROM tblCaseAct WHERE $actWhere AND $aw").Rows) { $acts[[int]$a.ActID] = $a }
  $byAct = @{}; foreach ($k in $items.Keys) { if ($items[$k].ActID -gt 0) { $byAct[$items[$k].ActID] = $k } }
  foreach ($aid in @($acts.Keys)) {
    if ($byAct.ContainsKey($aid)) { continue }
    $a = $acts[$aid]; $rt = RootOf ([int]$a.CaseID)
    $items["act$aid"] = [pscustomobject]@{ Root = $(if ($rt) { [int]$rt.CaseID } else { [int]$a.CaseID }); Date = (Nz $a.ActDueDate (Nz $a.ActDate $null)); Notes = ''; Dt = 0; Nt = 0; Num = 0; Signer = ''; ActID = $aid; Status = 1; Net = $false }
  }
  # 3. classify, flag, filter
  $list = New-Object System.Collections.ArrayList
  foreach ($it in $items.Values) {
    $a = $null; if ($it.ActID -gt 0 -and $acts.ContainsKey($it.ActID)) { $a = $acts[$it.ActID] }
    elseif ($it.ActID -gt 0) { $ar = (Q "SELECT ActID,CaseID,ActKindID,ActTeur,DocPath,Lsender,InputUser,ActDate,ActDueDate FROM tblCaseAct WHERE ActID=$($it.ActID)").Rows; if ($ar.Count) { $a = $ar[0] } }
    if ($Case -and $a -and -not ($scope -contains [int]$a.CaseID) -and -not ($scope -contains $it.Root)) { continue }
    $title = $(if ($a) { ("$(Nz $a.ActTeur '')" -replace '\s{2,}', ' ').Trim() } else { '' })
    $basis = $(if ($it.Notes) { $it.Notes } else { $title })
    $cat = Get-NetCategory $it.Dt $it.Nt $basis
    if ($cat -eq 'other' -and $title -and $it.Notes) { $cat = Get-NetCategory 0 0 $title }
    if ($want.Count -and -not ($want -contains $cat -or ($cat -eq 'judgment' -and $want -contains 'decision'))) { continue }
    $d = $it.Date; if ($null -eq $d -and $a) { $d = Nz $a.ActDueDate (Nz $a.ActDate $null) }
    if ($dFrom -and $d -and ([datetime]$d).Date -lt $dFrom) { continue }; if ($dTo -and $d -and ([datetime]$d).Date -gt $dTo) { continue }
    $side = Get-NetSide $basis $(if ($a) { "$(Nz $a.Lsender '')" } else { '' }) $it.Dt
    if ($cat -in 'decision', 'judgment' -and -not ($it.Notes -match 'על\s+בקשה\s+של')) { $side = '' }   # whose motion: only from the Net description, never from a typed title
    $judge = $(if ($cat -in 'decision', 'judgment') { Get-NetJudge $it.Signer $basis } else { '' })
    $flags = @()
    if (-not $a) { $flags += $(if ($it.Status -lt 0) { 'NOT IN LEGAL (not downloaded / cancelled in Net)' } else { 'NOT IN LEGAL (no act)' }) }
    else {
      if (-not $title) { $flags += 'NO TITLE' } elseif ($title -match '^(מסמך|\d+$)') { $flags += 'GENERIC TITLE' }
      elseif ($it.Net) {
        # the title was typed by hand (or by OCR): say so when it names another type than the Net record
        $tc = Get-NetCategory 0 0 $title; $ok = @{ decision = @('decision', 'notice', 'protocol', 'mail', 'other'); judgment = @('judgment', 'mail', 'other'); motion = @('motion', 'response', 'notice', 'other'); response = @('response', 'motion', 'other'); pleading = @('pleading', 'other') }
        if ($ok.ContainsKey($cat) -and -not ($ok[$cat] -contains $tc)) { $flags += "TYPE CHECK: title looks like $($script:NetCats[$tc]), Net says $($script:NetCats[$cat])" }
      }
      $dp = "$(Nz $a.DocPath '')"; if (-not $dp) { $flags += 'NO FILE' } elseif (-not (FExists (Resolve-DocPath $dp))) { $flags += 'FILE MISSING' }
      if ([int]$a.ActKindID -ne 57) { $flags += "kind $($a.ActKindID) (changed from 57)" }
      if ($it.Net -and $it.Status -lt 0) { $flags += 'cancelled/inactive in Net' }
      if (-not $it.Net) { $flags += 'no Net record (kind 57 only)' }
    }
    $sugg = ''; $cand = ''   # $cand = the title the Net record suggests (also for acts with a title: used to repair a cut or doubled title)
    if ($a) {
      $s = $(if ($it.Notes) { $it.Notes } else { $script:NetCats[$cat] + $(if ($judge) { " שניתנה ע״י $judge" } else { '' }) })
      if ($judge -and $s -notmatch [regex]::Escape($judge)) { $s += " – $judge" }
      $s = ($s -replace "ע'י", 'ע״י' -replace "'", '׳' -replace 'פסק דין שניתנה', 'פסק דין שניתן').Trim()
      if ($d) { $s += " " + ([datetime]$d).ToString('dd.MM.yyyy') }
      $cand = $s
      if ($flags -contains 'NO TITLE' -or $flags -contains 'GENERIC TITLE' -or @($flags | Where-Object { "$_" -like 'TYPE CHECK*' }).Count) { $sugg = $s }
    }
    [void]$list.Add([pscustomobject]@{ Root = $it.Root; Date = $d; Cat = $cat; Side = $side; Judge = $judge; Num = $it.Num; Act = $a; Title = $title; Notes = $it.Notes; Flags = $flags; Sugg = $sugg; Cand = $cand; Net = $it.Net; DupOf = 0 })
  }
  # 3b. exact duplicates among the court documents of the scope: same size first, then the same MD5 (the hash is computed only when the sizes match)
  $dupOf = @{}; $dupErr = New-Object System.Collections.ArrayList
  $sized = New-Object System.Collections.ArrayList
  foreach ($x in @($list | Where-Object { $_.Act -and [int]$_.Act.ActKindID -ne 54 -and "$(Nz $_.Act.DocPath '')" })) {
    try { $fp = Resolve-DocPath "$($x.Act.DocPath)"; if (FExists $fp) { $len = ([IO.FileInfo]$fp).Length; if ($len -gt 0) { [void]$sized.Add([pscustomobject]@{ X = $x; Path = $fp; Len = $len }) } } } catch { [void]$dupErr.Add("act $($x.Act.ActID): $($_.Exception.Message)") }
  }
  foreach ($sg in @($sized | Group-Object Len | Where-Object { $_.Count -gt 1 })) {
    $byHash = @{}
    foreach ($m in $sg.Group) { try { $hh = Get-FileMd5 $m.Path } catch { [void]$dupErr.Add("act $($m.X.Act.ActID): $($_.Exception.Message)"); continue }; if (-not $byHash.ContainsKey($hh)) { $byHash[$hh] = New-Object System.Collections.ArrayList }; [void]$byHash[$hh].Add($m) }
    foreach ($grp in $byHash.Values) {
      if (@($grp | ForEach-Object { "$($_.Path)".ToLower() } | Select-Object -Unique).Count -lt 2) { continue }   # two acts pointing at one file are not copies
      # the original: the act that has a Net record; if both or neither have one, the lower ActID
      $orig = @($grp | Sort-Object @{ e = { if ($_.X.Net) { 0 } else { 1 } } }, @{ e = { [int]$_.X.Act.ActID } })[0]
      foreach ($m in $grp) { if ([int]$m.X.Act.ActID -ne [int]$orig.X.Act.ActID -and "$($m.Path)".ToLower() -ne "$($orig.Path)".ToLower()) { $dupOf[[int]$m.X.Act.ActID] = [int]$orig.X.Act.ActID } }
    }
  }
  foreach ($x in $list) { if ($x.Act -and $dupOf.ContainsKey([int]$x.Act.ActID)) { $x.DupOf = $dupOf[[int]$x.Act.ActID]; $x.Flags += "DUPLICATE OF act $($x.DupOf)"; $x.Sugg = '' } }
  Say "Net HaMishpat documents (נט המשפט) | $scopeTxt$(if ($dFrom) { " | from $($dFrom.ToString('yyyy-MM-dd'))" })$(if ($dTo) { " | to $($dTo.ToString('yyyy-MM-dd'))" })$(if ($want.Count) { " | type: $($want -join ',')" })"
  Say 'Source: tblCaseNet (Legal''s Net HaMishpat download: date, description, motion no., judge) + the acts of kind 57 "נט המשפט". Date = court date.'
  Say 'Line: date | type | side (filer; for a decision: whose motion) | judge | motion no. | ActID (folder case) | title in Legal | Net description | flags'
  $shown = 0; $cap = [math]::Min([math]::Max($MaxRows, 1), 1000)
  foreach ($g in ($list | Group-Object Root | Sort-Object { [int]$_.Name })) {
    $rt = RootOf ([int]$g.Name); $cnt = $g.Group | Group-Object Cat
    Say ("[CASE] {0} | num {1} | {2} | {3} item(s): {4}" -f $g.Name, $(if ($rt) { $rt.CaseNum } else { '' }), $(if ($rt) { "$($rt.CaseCustName)".Trim() } else { '' }), $g.Count, (($cnt | ForEach-Object { "$($script:NetCats[$_.Name]) $($_.Count)" }) -join ', '))
    foreach ($x in ($g.Group | Sort-Object @{ e = { if ($_.Date) { [datetime]$_.Date } else { [datetime]::MaxValue } } }, @{ e = { if ($_.Act) { [int]$_.Act.ActID } else { 0 } } })) {
      if ($shown -ge $cap) { break }
      $side = $x.Side; if ($side -and $x.Cat -in 'decision', 'judgment') { $side = "על בקשת $side" }
      $where = $(if ($x.Act) { "act $($x.Act.ActID)$(if ([int]$x.Act.CaseID -ne [int]$g.Name) { " (folder case $($x.Act.CaseID))" })" } else { 'no act' })
      Say ("  {0} | {1} | {2} | {3} | {4} | {5} | {6} | {7}{8}" -f $(if ($x.Date) { ([datetime]$x.Date).ToString('yyyy-MM-dd') } else { '----------' }), $script:NetCats[$x.Cat], $side, $x.Judge, $(if ($x.Num -gt 0) { "בקשה $($x.Num)" } else { '' }), $where, $(if ($x.Title) { $x.Title } else { '(none)' }), $x.Notes, $(if ($x.Flags.Count) { ' | [' + ($x.Flags -join '; ') + ']' } else { '' }))
      if ($x.Sugg) { Say "      suggested title: $($x.Sugg)" }
      if ($x.DupOf) { Say "      exact copy of act $($x.DupOf): suggested LinkVersion act=$($x.Act.ActID) child=$($x.DupOf) (the copy becomes an old version, nothing is deleted)" }
      $shown++
    }
  }
  if ($list.Count -gt $shown) { Say "[MORE] $($list.Count - $shown) item(s) not shown (max_rows $cap): narrow with case / from / to / net_type" }
  $tot = $list | Group-Object Cat
  Say ("[SUMMARY] {0} item(s){1} | no title {2} | generic title {3} | type check {6} | not in Legal {4} | file missing {5} | duplicates {7}" -f $list.Count, $(if ($tot) { ' | ' + (($tot | ForEach-Object { "$($script:NetCats[$_.Name]) $($_.Count)" }) -join ', ') } else { '' }), @($list | Where-Object { $_.Flags -contains 'NO TITLE' }).Count, @($list | Where-Object { $_.Flags -contains 'GENERIC TITLE' }).Count, @($list | Where-Object { -not $_.Act }).Count, @($list | Where-Object { $_.Flags -contains 'FILE MISSING' -or $_.Flags -contains 'NO FILE' }).Count, @($list | Where-Object { @($_.Flags | Where-Object { "$_" -like 'TYPE CHECK*' }).Count }).Count, $dupOf.Count)
  if (@($list | Where-Object { $_.Sugg }).Count) { Say '[HINT] acts without a title, with a generic one or with a TYPE CHECK show a suggested title from the Net record (check the PDF before renaming a TYPE CHECK act); rename them with Rename / OrganizeCase (SetKind is not needed: kind 57 is the right kind for court documents).' }
  if ($dupErr.Count) { Say "[NOTE] the duplicate check could not read $($dupErr.Count) file(s); first error: $($dupErr[0])" }
  if ($dupOf.Count) { Say '[HINT] "DUPLICATE OF act N" = the same file (size and MD5) as another court document: connect the copy with LinkVersion (never delete it), or use as_plan=true for a ready OrganizeCase plan.' }
  if ($AsPlan) {
    if (-not $Case) { throw '-AsPlan needs -Case (one case at a time)' }
    $steps = New-Object System.Collections.ArrayList
    # client name for the title suffix: the one the case's EXISTING titles already end with ("<text> – <name>"; the name order differs between cases, so it is read from the titles),
    # falling back to "<Pname> <Lname>" when fewer than two titles agree
    $suf = @{}
    foreach ($x in $list) { if ($x.Act -and "$($x.Title)") { $mm = [regex]::Match("$($x.Title)", '\s[–-]\s([^–]+?)\s*$'); if ($mm.Success) { $k = ($mm.Groups[1].Value -replace '\s{2,}', ' ').Trim(); if ($k.Length -ge 3 -and $k -notmatch '\d{1,2}[./-]\d{1,2}[./-]\d{2,4}') { $suf[$k] = 1 + [int]$suf[$k] } } } }
    $cust = ''; $best = @($suf.GetEnumerator() | Sort-Object { $_.Value } -Descending | Select-Object -First 1)
    if ($best.Count -and [int]$best[0].Value -ge 2) { $cust = "$($best[0].Key)" }
    else { try { $cr = (Q "SELECT Pname,Lname FROM tblCustomer WHERE CustomerID=$($ch.Root.CustomerID)").Rows; if ($cr.Count) { $cust = (("$(Nz $cr[0].Pname '') $(Nz $cr[0].Lname '')") -replace '\s{2,}', ' ').Trim() } } catch { } }
    $w = @($cust -split '\s+' | Where-Object { $_ }); [array]::Reverse($w); $custRev = $w -join ' '
    $pleadFolder = 0; try { $pf = @((Q ("SELECT CaseID,CaseSubject FROM tblCase WHERE SueKind=77 AND CaseID IN ($inList)")).Rows | Where-Object { "$($_.CaseSubject)".Trim() -eq 'כתבי טענות והליכים' }); if ($pf.Count -eq 1) { $pleadFolder = [int]$pf[0].CaseID } } catch { }
    foreach ($x in ($list | Sort-Object { if ($_.Act) { [int]$_.Act.ActID } else { 0 } })) {
      if (-not $x.Act) { continue }                                   # NOT IN LEGAL: nothing to write
      $aid = [int]$x.Act.ActID
      if ($x.DupOf) { [void]$steps.Add([ordered]@{ op = 'LinkVersion'; act = $aid; child = [int]$x.DupOf }); continue }
      if (-not $x.Net -or $x.Cat -eq 'other') { continue }            # no Net record / unclassified: no safe title
      if (@($x.Flags | Where-Object { "$_" -like 'TYPE CHECK*' }).Count -and -not ($x.Flags -contains 'NO TITLE' -or $x.Flags -contains 'GENERIC TITLE')) { continue }   # TYPE CHECK needs a look at the PDF
      $base = ''
      if (($x.Flags -contains 'NO TITLE' -or $x.Flags -contains 'GENERIC TITLE') -and $x.Sugg) { $base = "$($x.Sugg)" }
      elseif ($cust -and $x.Cand -and "$($x.Title)") {
        # repair a title Legal cut at 99 characters (the client suffix is lost) or one that carries the client name twice
        $ttl = "$($x.Title)"; $twice = ([regex]::Matches($ttl, [regex]::Escape($cust))).Count -ge 2
        if (($ttl.Length -ge 90 -and -not $ttl.EndsWith($cust)) -or $twice) { $base = "$($x.Cand)" }
      }
      if ($base) {
        $t = $base
        if ($cust) {   # the Net text may already carry the client name (either order): remove it, then add the suffix once
          foreach ($nm in @($cust, $custRev)) { if ($nm) { $t = $t -replace [regex]::Escape($nm), '' } }
          $t = ($t -replace '\s*[–-]\s*[–-]\s*', ' – ' -replace '\s*[–-]\s*$', '' -replace '\s{2,}', ' ').Trim()
          # Legal keeps 99 characters of a title: shorten the description (the part before the first " – "), never the client suffix
          $tail = " – $cust"; $limit = 99 - $tail.Length
          if ($t.Length -gt $limit) {
            $i = $t.IndexOf(' – ')
            if ($i -gt 0) { $head = $t.Substring(0, $i); $rest = $t.Substring($i); $room = $limit - $rest.Length; if ($room -ge 20) { $head = $head.Substring(0, [math]::Min($head.Length, $room)); $head = ($head -replace '\s+\S*$', '').Trim(); $t = $head + $rest } }
            if ($t.Length -gt $limit) { $t = $t.Substring(0, $limit).Trim() }
          }
          $t = "$t$tail"
        } else { $t = ($t -replace '\s{2,}', ' ').Trim() }
        [void]$steps.Add([ordered]@{ op = 'Rename'; act = $aid; text = $t })
      }
      if ($pleadFolder -and [int]$x.Act.CaseID -ne $pleadFolder) { [void]$steps.Add([ordered]@{ op = 'Move'; act = $aid; to = $pleadFolder }) }
    }
    Say "[PLAN] $($steps.Count) step(s): pass this array as the plan of legal_preview action=OrganizeCase case=$($ch.Root.CaseID) (show it to the user first; NetDocs itself writes nothing)"
    Say ('[PLAN-JSON] ' + (ConvertTo-Json -InputObject @($steps) -Compress -Depth 5))
  }
}
function Do-AddEvent {
  if (-not $Case) { throw '-Case required' }; if (-not $Text) { throw '-Text required' }
  Assert-Allowed $Case; [void](Get-CaseRow $Case)
  $k = Resolve-Kind $Kind; $kn = Get-KindName $k; $t = $script:Templates[$k]
  if (-not $t) {
    if ($kn.Sug -eq 2) { $t = @{ Type = 'cal'; Prod = 3; Color = 4; Alarm = 30; Loc = $true }; Say "[NOTE] kind $k ($($kn.Name)) uses the generic hearing template (untested in the app)" }
    elseif ($kn.Sug -eq 5) { $t = @{ Type = 'cal'; Prod = 3; Color = 7; Alarm = 30; Loc = $true }; Say "[NOTE] kind $k ($($kn.Name)) uses the generic meeting template (untested in the app)" }
    else { throw "Kind $k ($($kn.Name)) has no template. Supported: see ListKinds" }
  }
  $now = Get-Date; $today = $now.Date; $d = ParseDate $Date; $client = Get-Client $Case; $u = $script:User
  $row = [ordered]@{ CaseID = $Case; ActKindID = $k; ActDate = $today; Lsender = $u; ActTeur = $Text; InputUser = $u }
  switch ($t.Type) {
    'cal' {
      $s = ParseTime $Start (Tm 9 0); $e = ParseTime $End $s.AddMinutes(30)
      $row['LReciver'] = $client; $row['ActDueDate'] = $d; $row['ActDueEndDate'] = $d; $row['ActStartTime'] = $s; $row['ActEndTime'] = $e
      $row['BillProductID'] = $t.Prod; $row['BillIvaValue'] = $script:Vat; $row['ActChange'] = $now; $row['SlipRegMail'] = $u
      $row['ActColor'] = $(if ($Color) { $Color } else { $t.Color })
      if ($t.Alarm -gt 0 -and -not $NoAlarm) { $row['ActAlarm'] = $true; $row['ActAlarmTime'] = $s.AddMinutes(-$t.Alarm); $row['ActAlarmDate'] = $d }
      if ($t.Loc -and (Cfg 'EventLocationId' '') -ne '') { $row['LocationID'] = [int](Cfg 'EventLocationId' '') }
    }
    'task' {
      $s = ParseTime $Start (Tm 8 0)
      $row['LReciver'] = $u; $row['ActDueDate'] = $d; $row['ActStartTime'] = $s; $row['BillProductID'] = $t.Prod; $row['BillIvaValue'] = $script:Vat
      if (-not $NoAlarm) { $row['ActAlarm'] = $true; $row['ActAlarmTime'] = $s.AddMinutes(-10); $row['ActAlarmDate'] = $d }
    }
    'call' {
      $s = ParseTime $Start (Tm $now.Hour $now.Minute)
      $row['LReciver'] = $client; $row['ActDueDate'] = $d; $row['ActStartTime'] = $s; $row['BillProductID'] = $t.Prod; $row['BillIvaValue'] = $script:Vat
      if (-not $NoAlarm) { $row['ActAlarm'] = $true; $row['ActAlarmTime'] = $s.AddMinutes(-10); $row['ActAlarmDate'] = $d }
    }
    'note' {
      $ch = Get-Chain $Case; $row['ActDueDate'] = $d; $row['ActDueEndDate'] = $d
      $row['FlowID'] = $(if ((Nz $ch.Root.CurrentFlowID 0) -ne 0) { [int]$ch.Root.CurrentFlowID } else { $null })
    }
    'damage' {
      $amt = $(if ($Amount) { [double]$Amount } else { 250.0 })
      $row['ActDueDate'] = $d; $row['ActStartTime'] = (Tm $now.Hour $now.Minute); $row['BillProductID'] = $t.Prod; $row['BillUnits'] = 1
      $row['BillCostPerUnit'] = $amt; $row['BillCost'] = $amt; $row['BillSum'] = [math]::Round($amt * (1 + $script:Vat / 100.0),2); $row['BillCoinID'] = 1; $row['BillIvaValue'] = $script:Vat
    }
  }
  $id = Do-Insert 'tblCaseAct' $row -Identity
  if ($t.Type -eq 'cal') { [void](Do-Insert 'tblBasket' ([ordered]@{ CaseID = $Case; BasketDate = $d; BasketOwner = $u; BasketTeur = $kn.Name })) }
  $script:Out = @{ actId = $id; kind = $k; case = $Case }
}
function Do-AddDocument {
  if (-not $Case) { throw '-Case required' }; if (-not $File) { throw '-File required' }
  Assert-Allowed $Case; [void](Get-CaseRow $Case)
  if (-not (Test-Path -LiteralPath $File)) { throw "File not found: $File" }
  $kd = $(if ($Kind) { Resolve-Kind $Kind } else { 1 })
  if ($kd -ne 1 -and $kd -ne 2) {
    $dk = Get-KindName $kd
    if (-not $dk.Name) { throw "Kind $kd does not exist (see ListAllKinds)" }
    if (Is-Calendar $kd) { throw "Kind $kd ($($dk.Name)) is a calendar/event kind - use AddEvent" }
    if ($kd -eq 54) { throw 'Kind 54 (document version) needs the link to its parent document, which this tool does not create yet (the link field is not known). Add it as kind 1/2, or ask for the version link to be researched.' }
    Say "[NOTE] document kind $kd ($($dk.Name)) is written like an outgoing letter (untested in the app for this kind)"
  }
  $ext = [IO.Path]::GetExtension($File); $title = Sanitize $(if ($Text) { $Text } else { [IO.Path]::GetFileNameWithoutExtension($File) })
  if (-not $title) { throw 'Empty title' }
  $now = Get-Date; $d = ParseDate $Date; $u = $script:User
  $row = [ordered]@{ CaseID = $Case; ActKindID = $kd; ActDate = $d; ActTeur = $title; ActDueDate = $d; ActStartTime = (Tm $now.Hour $now.Minute); InputUser = $u }
  if ($kd -eq 1) { $row['Lsender'] = $u }
  $id = Do-Insert 'tblCaseAct' $row -Identity
  $dest = Join-Path (Get-DocDir $Case) ("$(if ($id -gt 0) { $id } else { '<ActID>' })$title$ext")
  Do-FileMove $File $dest -Copy:(-not $Move)
  Do-Update 'tblCaseAct' ([ordered]@{ DocPath = $dest }) 'ActID' $id
  $script:Out = @{ actId = $id; docPath = $dest; case = $Case }
}
# DocPath values stored in the database may carry an old prefix (e.g. C:\Timin\tmpDocs\...). Map-DocPath rewrites the part after the
# docs folder name onto the current root; Resolve-DocPath returns the real file when it exists there.
function Map-DocPath($p) {
  if (-not $p) { return $p }
  $m = [regex]::Match($p, '(?i)[\\/]' + [regex]::Escape((Cfg 'DocsFolder' 'tmpDocs')) + '[\\/](.*)$')
  if ($m.Success) { Join-Path $script:DocBase $m.Groups[1].Value } else { $p }
}
function Resolve-DocPath($p) {
  if (-not $p) { return $p }
  # prefer the path rebuilt on the current Legal root (C:\Timin by default); an old prefix from another drive is only a fallback
  $c = Map-DocPath $p; if (FExists $c) { return $c }
  if (FExists $p) { return $p }
  $p
}
function Do-Paths {
  function Line($label,$p,$ex) { Say ("  {0,-22} {1}  [{2}]" -f $label,$p,$(if ($ex) { 'exists' } else { 'MISSING' })) }
  Say "Legal partition root: $($script:Root)   (source: $($script:RootSource))"
  Line 'database' $script:DbPath (Test-Path -LiteralPath $script:DbPath)
  Line 'documents folder' $script:DocBase (Test-Path -LiteralPath $script:DocBase)
  Line 'deleted-files folder' $script:DelDir (Test-Path -LiteralPath $script:DelDir)
  Say "  tool folder            $($script:Here)   (backups and log live here)"
  Say "  settings file          $($script:CfgFile)$(if ($env:MASTMD_CONFIG) { '   [OVERRIDDEN by MASTMD_CONFIG]' })"
  if ($Action -eq 'ShowPaths') { return }
  if (-not $Path) { throw '-Path required (the folder that contains the Legal database and the documents folder)' }
  $p = $Path.TrimEnd('\')
  if (-not (Test-Path -LiteralPath (Join-Path $p (Cfg 'DbFileName' 'MasTmd.mdb')))) { throw "Database '$(Cfg 'DbFileName' 'MasTmd.mdb')' not found in $p" }
  if (-not (Test-Path -LiteralPath (Join-Path $p (Cfg 'DocsFolder' 'tmpDocs')))) { throw "Documents folder '$(Cfg 'DocsFolder' 'tmpDocs')' not found in $p" }
  Plan "CONFIG LegalRoot = $p  ($($script:Here)\mastmd.config.json)"
  if (-not $script:Apply) { Say '[DRY-RUN] config not changed. Add -Apply to save.'; return }
  $cp = $script:CfgFile
  $c = Get-Content $cp -Raw -Encoding UTF8 | ConvertFrom-Json
  if ($null -ne $c.PSObject.Properties['LegalRoot']) { $c.LegalRoot = $p } else { Add-Member -InputObject $c -NotePropertyName LegalRoot -NotePropertyValue $p }
  [IO.File]::WriteAllText($cp, ($c | ConvertTo-Json -Depth 5), (New-Object System.Text.UTF8Encoding($true)))
  Say "[OK] LegalRoot saved. All actions now use: $p"
}function Do-Rename {
  if (-not $Act) { throw '-Act required' }; $new = Sanitize $NewText; if (-not $new) { throw '-NewText required' }
  $a = Get-ActRow $Act; Assert-Allowed $a.CaseID
  $set = [ordered]@{ ActTeur = $new }
  if ($a.DocPath -isnot [DBNull] -and $a.DocPath) {
    $cur = Resolve-DocPath $a.DocPath
    $ext = [IO.Path]::GetExtension($cur); $np = Join-Path (Split-Path $cur -Parent) ("$Act$new$ext")
    if (-not (FExists $cur)) { throw "File missing on disk: $($a.DocPath)" }
    if ($np -ne $cur) { Do-FileMove $cur $np }
    $set['DocPath'] = $np
  }
  Do-Update 'tblCaseAct' $set 'ActID' $Act
  $script:Out = @{ actId = $Act; newText = $new; docPath = $set['DocPath'] }
}
function Do-MoveDoc {
  if (-not $Act -or -not $ToCase) { throw '-Act and -ToCase required' }
  $a = Get-ActRow $Act; Assert-Allowed $a.CaseID; Assert-Allowed $ToCase; [void](Get-CaseRow $ToCase)
  if (-not ($a.DocPath -isnot [DBNull] -and $a.DocPath)) { throw 'Act has no file' }
  $cur = Resolve-DocPath $a.DocPath
  if (-not (FExists $cur)) { throw "File missing on disk: $($a.DocPath)" }
  $np = Join-Path (Get-DocDir $ToCase) (Split-Path $cur -Leaf)
  if ($np -ne $cur) { Do-FileMove $cur $np }
  Do-Update 'tblCaseAct' ([ordered]@{ CaseID = $ToCase; DocPath = $np }) 'ActID' $Act
  $script:Out = @{ actId = $Act; toCase = $ToCase; docPath = $np }
}
$script:Rnd = New-Object System.Random
function RandId { $script:Rnd.Next(-2000000000,2000000000) }
function Do-MkDir($p) {
  Plan "DIR create : $p"
  if (-not $script:Apply -or $script:Sim) { return }
  if (-not (Test-Path -LiteralPath $p)) { New-Item -ItemType Directory -Force $p | Out-Null; $script:UndoDirs += ,$p }
}
function Do-DirMove($from,$to) {
  Plan "DIR rename : $from -> $to"
  if (-not $script:Apply) { return }
  if (Test-Path -LiteralPath $to) { throw "Target folder already exists: $to" }
  Move-Item -LiteralPath $from -Destination $to; $script:UndoMoves += ,@($to,$from)
}
$script:UndoDirs = @()
function Do-NewCase {
  $sk = $(if ($SueKind) { $SueKind } else { 24 })
  $map = @{ 22 = @{ Node = 38; Cap = 'פתיחת תיק'; Vals = $true }; 20 = @{ Node = 38; Cap = 'פתיחת תיק'; Vals = $true }; 98 = @{ Node = 38; Cap = 'פתיחת תיק'; Vals = $true }; 102 = @{ Node = 38; Cap = 'פתיחת תיק'; Vals = $true }; 24 = @{ Node = 57; Cap = 'כללי'; Vals = $false } }
  if (-not $map.ContainsKey($sk)) { throw "SueKind $sk is not supported yet (supported: 24 general, 22/98/20/102 torts)" }
  if (-not $Test -and -not $AllowRealData) { throw 'Creating a real client/case needs -AllowRealData after explicit user approval (client name + case type). For dummy data use -Test.' }
  $m = $map[$sk]; $now = Get-Date; $today = $now.Date; $u = $script:User
  if ($CustomerId) {
    $cr = (Q "SELECT Pname,Lname FROM tblCustomer WHERE CustomerID=$CustomerId").Rows; if ($cr.Count -eq 0) { throw "Customer $CustomerId not found" }
    $cid = $CustomerId; $full = ("$(Nz $cr[0].Lname '') $(Nz $cr[0].Pname '')").Trim()
  } else {
    if (-not $First -or -not $Last) { throw '-First (first name) and -Last (family name) required, or -CustomerId' }
    $dup = (Q ("SELECT CustomerID FROM tblCustomer WHERE Pname='" + $Last.Replace("'","''") + "' AND Lname='" + $First.Replace("'","''") + "'")).Rows
    if ($dup.Count -gt 0) { throw "A customer with this name already exists (CustomerID $($dup[0].CustomerID)); use -CustomerId" }
    $cid = Do-Insert 'tblCustomer' ([ordered]@{ CkindID = 1; Pname = $Last; Lname = $First; CellPhone = $Phone; InputUsr = $u; InputDate = $today; ChangeDate = $now }) -Identity
    $full = "$First $Last"
  }
  $full = (($full -replace '"','') -replace '[\\/:*?<>|]',' ' -replace '\s{2,}',' ').Trim()
  $max = 0; foreach ($r in (Q 'SELECT CaseNum FROM tblCase').Rows) { $n = 0; if ([int]::TryParse("$($r.CaseNum)",[ref]$n) -and $n -gt $max) { $max = $n } }
  $num = $max + 1; $flow = RandId; $det = RandId; while ($det -eq $flow) { $det = RandId }
  $caseId = Do-Insert 'tblCase' ([ordered]@{ CustomerID = $cid; CaseNum = "$num"; CaseOpenDate = $today; SueKind = $sk; CurrentFlowID = $flow; NodeCaption = $m.Cap; InputUsr = $u; CaseOwnerMaster = $u; CaseNumSort = ('{0:D8}' -f $num); CaseCustName = $full }) -Identity
  Do-Insert 'tblCaseNodeFlow' ([ordered]@{ FlowID = $flow; CaseID = $caseId; NodeID = $m.Node; ChangeDate = $now }) | Out-Null
  Do-Insert 'tblCaseDetail' ([ordered]@{ CaseDetID = $det; CaseID = $caseId }) | Out-Null
  if ($m.Vals) { foreach ($it in 'nzSueTotal','nzSueReal','nzSueOutcome','nzRisk') { Do-Insert 'tblCaseValues' ([ordered]@{ CaseID = $caseId; ValueItem = $it; ValueDate = $today }) | Out-Null } }
  if ($Test -and $script:Apply) {
    $cfgPath = $script:CfgFile
    $c = Get-Content $cfgPath -Raw -Encoding UTF8 | ConvertFrom-Json; $c.TestCaseIds = @($c.TestCaseIds) + [int]$caseId
    ($c | ConvertTo-Json -Depth 5) | Set-Content $cfgPath -Encoding UTF8
    Say "[NOTE] case $caseId added to TestCaseIds"
  }
  $script:Out = @{ customerId = $cid; caseId = $caseId; caseNum = $num; folder = (Join-Path $script:DocBase "$full $num") }
  Say "[NOTE] case folder '$full $num' is created by the app/tool on the first document import"
}
function Do-NewSubfolder {
  if (-not $Case) { throw '-Case required' }; $n = Sanitize $Name; if (-not $n) { throw '-Name required' }
  Assert-Allowed $Case; [void](Get-CaseRow $Case)
  $sib = (Q "SELECT CaseSubject FROM tblCase WHERE CaseParentID=$Case AND SueKind=77").Rows | Where-Object { "$($_.CaseSubject)".Trim() -eq $n }
  if (@($sib).Count -gt 0) { throw "A sub-folder named '$n' already exists under case $Case" }
  $id = Do-Insert 'tblCase' ([ordered]@{ SueKind = 77; CaseParentID = $Case; CaseSubject = $n; CaseNumSort = $n }) -Identity
  Do-MkDir (Join-Path (Get-DocDir $Case) $n)
  $script:Out = @{ caseId = $id; parent = $Case; name = $n }
}
function Do-RenameFolder {
  if (-not $Case) { throw '-Case required' }; $n = Sanitize $NewText; if (-not $n) { throw '-NewText required' }
  $r = Get-CaseRow $Case; if ((Nz $r.SueKind 0) -ne 77) { throw "Case $Case is not a sub-folder (SueKind 77)" }
  Assert-Allowed $Case
  $old = Get-DocDir $Case; $new = Join-Path (Split-Path $old -Parent) $n
  $sib = (Q "SELECT CaseID,CaseSubject FROM tblCase WHERE CaseParentID=$($r.CaseParentID) AND SueKind=77").Rows | Where-Object { $_.CaseID -ne $Case -and "$($_.CaseSubject)".Trim() -eq $n }
  if (@($sib).Count -gt 0) { throw "A sibling sub-folder named '$n' already exists" }
  Do-Update 'tblCase' ([ordered]@{ CaseSubject = $n; CaseNumSort = $n }) 'CaseID' $Case
  if (Test-Path -LiteralPath $old) { Do-DirMove $old $new } else { Say "[NOTE] directory '$old' does not exist yet - only the database name is changed" }
  foreach ($a in (Q 'SELECT ActID,DocPath FROM tblCaseAct WHERE DocPath IS NOT NULL').Rows) {
    $p = Map-DocPath "$($a.DocPath)"; if ($p -and $p.StartsWith($old + '\',[StringComparison]::OrdinalIgnoreCase)) { Do-Update 'tblCaseAct' ([ordered]@{ DocPath = ($new + $p.Substring($old.Length)) }) 'ActID' $a.ActID }
  }
  $script:Out = @{ caseId = $Case; newName = $n }
}
function Norm($s) { (("$s".ToLower() -replace '[^\p{L}\p{N}\s]',' ') -replace '\s+',' ').Trim() }
function Stem($w) { if ($w.Length -gt 3 -and $w -match '^[הבלמכוש]') { $w.Substring(1) } else { $w } }
function Lev($a,$b) {
  $n = $a.Length; $m = $b.Length; if ($n -eq 0) { return $m }; if ($m -eq 0) { return $n }
  $d = New-Object 'int[,]' ($n+1),($m+1)
  for ($i = 0; $i -le $n; $i++) { $d[$i,0] = $i }; for ($j = 0; $j -le $m; $j++) { $d[0,$j] = $j }
  for ($i = 1; $i -le $n; $i++) {
    $im = $i - 1
    for ($j = 1; $j -le $m; $j++) {
      $jm = $j - 1
      $cost = 1; if ($a[$im] -eq $b[$jm]) { $cost = 0 }
      $v1 = $d[$im,$j] + 1; $v2 = $d[$i,$jm] + 1; $v3 = $d[$im,$jm] + $cost
      $d[$i,$j] = [math]::Min([math]::Min($v1,$v2),$v3)
    }
  }
  $d[$n,$m]
}
function Sim($a,$b) {
  $x = Norm $a; $y = Norm $b; if ($x -eq $y) { return 1.0 }; if (-not $x -or -not $y) { return 0.0 }
  $tx = @($x -split ' ' | ForEach-Object { Stem $_ } | Where-Object { $_ }); $ty = @($y -split ' ' | ForEach-Object { Stem $_ } | Where-Object { $_ })
  $inter = @($tx | Where-Object { $ty -contains $_ }).Count; $union = @($tx + $ty | Sort-Object -Unique).Count
  $jac = $(if ($union) { $inter / $union } else { 0 })
  $cont = 0.0; if ($x.Contains($y) -or $y.Contains($x)) { $cont = [math]::Min(1.0, [math]::Min($x.Length,$y.Length) / [double][math]::Max($x.Length,$y.Length) + 0.3) }
  $ed = 1 - (Lev $x $y) / [double][math]::Max($x.Length,$y.Length)
  [math]::Round([math]::Min(1.0, [math]::Max($jac, [math]::Max($cont, $ed))),2)
}
function Get-StatusList {
  $list = New-Object System.Collections.ArrayList
  foreach ($r in (Q 'SELECT BankID,BankName FROM tblBankStatusText').Rows) { $n = "$($r.BankName)".Trim(); if ($n) { [void]$list.Add([pscustomobject]@{ Name = $n; Source = "catalog#$($r.BankID)"; Uses = 0 }) } }
  $used = @{}; foreach ($r in (Q 'SELECT CaseStatus FROM tblCase WHERE CaseStatus IS NOT NULL').Rows) { $s = "$($r.CaseStatus)".Trim(); if ($s) { $used[$s] = 1 + [int]$used[$s] } }
  foreach ($e in $list) { if ($used.ContainsKey($e.Name)) { $e.Uses = $used[$e.Name]; $used.Remove($e.Name) } }
  foreach ($k in $used.Keys) { [void]$list.Add([pscustomobject]@{ Name = $k; Source = 'used-in-cases'; Uses = $used[$k] }) }
  $list.ToArray()
}
function Get-SimilarStatuses($t,$min=0.5) {
  @(Get-StatusList | ForEach-Object { [pscustomobject]@{ Score = (Sim $t $_.Name); Name = $_.Name; Source = $_.Source; Uses = $_.Uses } } | Where-Object { $_.Score -ge $min } | Sort-Object Score -Descending | Select-Object -First 5)
}
function Show-Similar($t,$sim) {
  $sim = @($sim | Where-Object { $_ })
  if ($sim.Count -eq 0) { Say "No similar status found for '$t'."; return }
  Say "Similar existing statuses for '$t' (score 0-1):"
  foreach ($s in $sim) { Say ("  {0} | {1} | {2} | used by {3} case(s)" -f $s.Score,$s.Name,$s.Source,$s.Uses) }
}
function Assert-StatusKnown($t) {
  $ex = @(Get-StatusList | Where-Object { (Norm $_.Name) -eq (Norm $t) })
  if ($ex.Count -gt 0) { return }
  Show-Similar $t (Get-SimilarStatuses $t)
  throw "STATUS_UNKNOWN: '$t' does not exist yet. Offer the user a similar status (or a better wording) first; only if the user rejects them, run AddStatus -Text '$t' -NotSimilar -AllowRealData, then retry."
}
function Do-ListStatuses { foreach ($s in (Get-StatusList | Sort-Object Source,Name)) { Say ("{0} | {1} | used by {2}" -f $s.Name,$s.Source,$s.Uses) } }
function Do-FindStatus {
  $t = "$Text".Trim(); if (-not $t) { throw '-Text required' }
  $ex = @(Get-StatusList | Where-Object { (Norm $_.Name) -eq (Norm $t) })
  if ($ex.Count -gt 0) { Say "EXISTS: '$($ex[0].Name)' ($($ex[0].Source), used by $($ex[0].Uses) case(s))" } else { Say "NOT FOUND: '$t'" }
  Show-Similar $t (@(Get-SimilarStatuses $t) | Where-Object { (Norm $_.Name) -ne (Norm $t) })
}
function Do-AddStatus {
  $t = "$Text".Trim(); if (-not $t) { throw '-Text required' }
  if (-not $AllowRealData) { throw 'AddStatus changes a shared catalog: needs -AllowRealData after the user approved the exact status name' }
  if (@(Get-StatusList | Where-Object { (Norm $_.Name) -eq (Norm $t) }).Count -gt 0) { throw "Status '$t' already exists" }
  $sim = @(Get-SimilarStatuses $t 0.6)
  if ($sim.Count -gt 0 -and -not $NotSimilar) { Show-Similar $t $sim; throw 'Similar statuses exist. Propose them to the user first; if the user says none fits, run again with -NotSimilar.' }
  $dt = New-Object System.Data.DataTable; $da = New-Object System.Data.OleDb.OleDbDataAdapter('SELECT * FROM tblBankStatusText WHERE 1=0',$script:Conn)
  if ($script:Tx) { $da.SelectCommand.Transaction = $script:Tx }
  [void]$da.FillSchema($dt,'Source')
  $row = [ordered]@{ BankName = $t }
  if (-not @($dt.Columns | Where-Object { $_.ColumnName -eq 'BankID' -and $_.AutoIncrement }).Count) {
    $mx = 0; foreach ($r in (Q 'SELECT BankID FROM tblBankStatusText WHERE BankID<9999').Rows) { if ([int]$r.BankID -gt $mx) { $mx = [int]$r.BankID } }
    $row = [ordered]@{ BankID = $mx + 1; BankName = $t }
  }
  Do-Insert 'tblBankStatusText' $row | Out-Null
  $script:Out = @{ status = $t }
}
function Get-ModelStages($caseRow) {
  $mid = (Q "SELECT ModelID FROM tblBankSueKind WHERE SueID=$([int](Nz $caseRow.SueKind 0))").Rows
  if ($mid.Count -eq 0 -or (Nz $mid[0].ModelID 0) -eq 0) { throw "Case type $($caseRow.SueKind) has no process model" }
  $m = [int]$mid[0].ModelID
  [pscustomobject]@{ ModelID = $m; Nodes = @((Q "SELECT NodeID,NodeCaption,NodeKey FROM tblNodes WHERE ModelID=$m").Rows | Where-Object { $_.NodeKey -isnot [DBNull] -and "$($_.NodeKey)" -notin '','0' } | ForEach-Object { [pscustomobject]@{ NodeID = [int]$_.NodeID; Caption = "$($_.NodeCaption)" } }) }
}
function Do-ListStages {
  if (-not $Case) { throw '-Case required' }
  $r = Get-CaseRow $Case; $ms = Get-ModelStages $r
  $cur = (Q "SELECT NodeID FROM tblCaseNodeFlow WHERE FlowID=$([int](Nz $r.CurrentFlowID 0))").Rows
  $curNode = $(if ($cur.Count) { [int]$cur[0].NodeID } else { 0 })
  Say "Process model $($ms.ModelID) stages (current marked *):"
  foreach ($n in $ms.Nodes) { Say ("  {0} {1} | {2}" -f $(if ($n.NodeID -eq $curNode) { '*' } else { ' ' }),$n.NodeID,$n.Caption) }
  Say "NOTE: Legal's own list may offer only the stages connected to the current one in tblNodeChilds; not verified"
}
function Do-SetStage {
  if (-not $Case) { throw '-Case required' }; $t = "$Text".Trim(); if (-not $t) { throw '-Text required (stage name or NodeID)' }
  $r = Get-StatusCase; $ms = Get-ModelStages $r
  $node = @($ms.Nodes | Where-Object { "$($_.NodeID)" -eq $t -or (Norm $_.Caption) -eq (Norm $t) })
  if ($node.Count -ne 1) { throw "Stage '$t' not found (or ambiguous) in process model $($ms.ModelID). Use ListStages." }
  $n = $node[0]; $now = Get-Date
  $flow = RandId
  Do-Insert 'tblCaseNodeFlow' ([ordered]@{ FlowID = $flow; CaseID = $Case; NodeID = $n.NodeID; ChangeDate = $now }) | Out-Null
  Do-Update 'tblCase' ([ordered]@{ CurrentFlowID = $flow; NodeCaption = $n.Caption }) 'CaseID' $Case
  $script:Out = @{ caseId = $Case; stage = $n.Caption; nodeId = $n.NodeID; flowId = $flow }
  Say '[NOTE] if this case is open in a Legal card, close and reopen the card before saving there (stale row -> "Row cannot be located for updating")'
}
function Do-RemoveStatus {
  $t = "$Text".Trim(); if (-not $t) { throw '-Text required' }
  if (-not $AllowRealData) { throw 'RemoveStatus changes a shared catalog: needs -AllowRealData after the user approved' }
  $rows = @((Q 'SELECT BankID,BankName FROM tblBankStatusText').Rows | Where-Object { (Norm $_.BankName) -eq (Norm $t) })
  if ($rows.Count -ne 1) { throw "Status '$t' not found in the catalog (statuses that only exist as text in cases cannot be removed here)" }
  $id = [int]$rows[0].BankID; if ($id -eq 9999) { throw 'The "סגור" status (9999) is a system status and cannot be removed' }
  $n = [int](Q ("SELECT COUNT(*) AS n FROM tblCase WHERE CaseStatus='" + $t.Replace("'","''") + "'")).Rows[0].n
  if ($n -gt 0) { throw "Status '$t' is used by $n case(s); change those cases first" }
  Do-Delete 'tblBankStatusText' 'BankID' $id
  $script:Out = @{ removedStatus = $t; bankId = $id }
}function Do-DeleteFlow {
  if (-not $Case -or -not $Flow) { throw '-Case and -Flow (FlowID) required' }
  $r = Get-StatusCase
  $f = (Q "SELECT FlowID,CaseID,NodeID,ChangeDate FROM tblCaseNodeFlow WHERE FlowID=$Flow").Rows
  if ($f.Count -ne 1) { throw "Flow row $Flow not found" }
  if ([int]$f[0].CaseID -ne $Case) { throw "Flow row $Flow belongs to case $($f[0].CaseID), not $Case" }
  if ([int](Nz $r.CurrentFlowID 0) -eq $Flow) { throw 'This is the case''s current stage row and cannot be deleted' }
  $used = [int](Q "SELECT COUNT(*) AS n FROM tblCaseAct WHERE FlowID=$Flow").Rows[0].n
  if ($used -gt 0) { throw "Flow row $Flow is referenced by $used act(s)" }
  Say "[NOTE] deleting stage-history row: node $($f[0].NodeID) at $($f[0].ChangeDate)"
  Do-Delete 'tblCaseNodeFlow' 'FlowID' $Flow
  $script:Out = @{ caseId = $Case; deletedFlow = $Flow }
}function Get-StatusCase {
  if (-not $Case) { throw '-Case required' }
  $r = Get-CaseRow $Case; Assert-Allowed $Case
  if ((Nz $r.SueKind 0) -eq 77) { throw 'Sub-folders have no status' }
  $r
}
function Do-SetStatus {
  $t = "$Text".Trim(); if (-not $t) { throw '-Text required (the new status)' }
  $r = Get-StatusCase
  if ($t -eq 'סגור') { throw 'To close a case use CloseCase (sets the status "סגור" AND CaseCloseDate together)' }
  if ($null -ne (Nz $r.CaseCloseDate $null)) { throw 'This case has a close date (closed). Use ReopenCase to change its status and clear the date' }
  Assert-StatusKnown $t
  Do-Update 'tblCase' ([ordered]@{ CaseStatus = $t }) 'CaseID' $Case
  $script:Out = @{ caseId = $Case; status = $t }
}
function Do-CloseCase {
  [void](Get-StatusCase); $d = ParseDate $Date
  Do-Update 'tblCase' ([ordered]@{ CaseStatus = 'סגור'; CaseCloseDate = $d }) 'CaseID' $Case
  $script:Out = @{ caseId = $Case; status = 'סגור'; closeDate = $d.ToString('yyyy-MM-dd') }
  Say '[NOTE] a closed case is hidden from the case tree/search for users with HideCloseCaseInTreeSearchResults_<user>=1 (tblBankReg)'
}
function Do-ReopenCase {
  [void](Get-StatusCase); $t = "$Text".Trim()
  if ($t -eq 'סגור') { throw 'Reopen with a status other than "סגור" (or leave -Text empty)' }
  if ($t) { Assert-StatusKnown $t }
  Do-Update 'tblCase' ([ordered]@{ CaseStatus = $t; CaseCloseDate = $null }) 'CaseID' $Case
  $script:Out = @{ caseId = $Case; status = $t; closeDate = '' }
}
function Do-DeleteAct {
  if (-not $Act) { throw '-Act required' }
  $a = Get-ActRow $Act; Assert-Allowed $a.CaseID
  if ([int](Q "SELECT COUNT(*) AS n FROM tblCaseActVer WHERE ActID=$Act OR ActIDChild=$Act").Rows[0].n -gt 0) { throw "Act $Act belongs to a document-version chain (tblCaseActVer); deleting it is not supported yet - delete it in Legal" }
  $kn = Get-KindName $a.ActKindID; $now = Get-Date
  $recv = "$(Nz $a.LReciver '')"; if (-not $recv) { $recv = Get-Pname $a.CaseID }
  $due = Nz $a.ActDueDate (Nz $a.ActDate $now)
  $notes = "$($a.ActTeur), $(([datetime]$due).ToString('dd/MM/yyyy')), $(Nz $a.Lsender ''), $recv"
  Do-Insert 'tblBankDeletes' ([ordered]@{ DelDate = $now; DelType = $kn.Name; DelNotes = $notes; DelUser = $script:User }) | Out-Null
  Do-Delete 'tblCaseAct' 'ActID' $Act
  if (Is-Calendar $a.ActKindID) { Do-Insert 'tblBankOutlookBIN' ([ordered]@{ ActID = $Act }) | Out-Null; Say '[NOTE] tblBasket row is left in place, as the app does' }
  $cur = $(if ($a.DocPath -isnot [DBNull] -and $a.DocPath) { Resolve-DocPath $a.DocPath } else { '' })
  if ($cur -and (Test-Path -LiteralPath $cur)) {
    $to = Join-Path $script:DelDir (Split-Path $cur -Leaf)
    Do-FileMove $cur $to
  }
  $script:Out = @{ actId = $Act; deletedKind = $kn.Name }
}

function Do-ListAllKinds {
  Say 'All kinds in the catalog (ActKindID | name | group | app type | colour | tool support):'
  foreach ($r in (Q 'SELECT ActKindID,ActKindTeur,ActKindSugID,AppTypeID,ActKindColor FROM tblBankActKind ORDER BY ActKindSugID, ActKindID').Rows) {
    $id = [int]$r.ActKindID; $sup = ''
    if ($script:Templates.ContainsKey($id)) { $sup = "AddEvent ($($script:Templates[$id].Type))" }
    elseif ($id -eq 1 -or $id -eq 2) { $sup = 'AddDocument' }
    elseif ($id -eq 54) { $sup = 'document version (parent link not supported yet)' }
    elseif ($id -eq 57) { $sup = 'court document from Net HaMishpat: list and classify with NetDocs; Rename / Move / SetKind' }
    elseif ((Is-Calendar $id)) { $sup = 'AddEvent (generic template, untested)' }
    else { $sup = 'AddDocument (like an outgoing letter, untested) / SetKind' }
    Say ("  {0,-3} | {1,-22} | group {2,-3} | app {3,-3} | colour {4} | {5}" -f $id,("$($r.ActKindTeur)".Trim()),(Nz $r.ActKindSugID ''),(Nz $r.AppTypeID ''),(Nz $r.ActKindColor ''),$sup)
  }
}
function Do-Query {
  if (-not $Sql) { throw '-Sql required (one SELECT statement)' }
  $s = $Sql.Trim().TrimEnd(';').Trim()
  $chk = [regex]::Replace($s, "'[^']*'", "''")
  if ($chk -notmatch '(?i)^select\s') { throw 'Only a single SELECT statement is allowed' }
  if ($chk.Contains(';')) { throw 'Only one statement is allowed' }
  if ($chk -match '(?i)\b(insert|update|delete|drop|alter|create|into|exec|execute|grant|revoke|transform|pivot|parameters|union\s+all\s+select\s+\*)\b') { throw 'Only SELECT is allowed (a write keyword was found)' }
  if ($chk -match '(?i)(pass|pwd|secret|token)') { throw 'Columns that can hold passwords or secrets cannot be queried' }
  $okFn = @('count','sum','min','max','avg','left','right','mid','len','trim','ltrim','rtrim','ucase','lcase','instr','iif','nz','isnull','format','year','month','day','date','now','datediff','dateadd','datepart','cstr','cint','clng','cdbl','abs','round','int','val','in','exists','not','and','or','on','where','from','join','select','between','like','union','all','distinct','top','by','having','as','set','when','then','else','case','end','desc','asc','is','null')
  foreach ($m in [regex]::Matches($chk, '([A-Za-z_][A-Za-z0-9_]*)\s*\(')) { if ($okFn -notcontains $m.Groups[1].Value.ToLower()) { throw "Function '$($m.Groups[1].Value)' is not allowed in queries" } }
  $cap = [math]::Min([math]::Max($MaxRows, 1), 1000)
  $dt = Q $s
  foreach ($c in $dt.Columns) { if ($c.ColumnName -match '(?i)(pass|pwd|secret|token)') { throw "Column '$($c.ColumnName)' can hold secrets and cannot be returned; list the columns you need instead of *" } }
  Say (($dt.Columns | ForEach-Object { $_.ColumnName }) -join ' | ')
  $n = 0
  foreach ($r in $dt.Rows) {
    if ($n -ge $cap) { break }
    $vals = foreach ($c in $dt.Columns) { $v = $r[$c]; if ($v -is [DBNull]) { '' } elseif ($v -is [datetime]) { $v.ToString('yyyy-MM-dd HH:mm') } else { ("$v" -replace "\r?\n",' ⏎ ') } }
    Say ($vals -join ' | '); $n++
  }
  Say "[ROWS] $n of $($dt.Rows.Count) shown (limit $cap)"
}
function Do-SetKind {
  if (-not $Act) { throw '-Act required' }; if (-not $Kind) { throw '-Kind required (id or exact name; see ListAllKinds)' }
  $a = Get-ActRow $Act; Assert-Allowed $a.CaseID
  $new = Resolve-Kind $Kind; $kn = Get-KindName $new; if (-not $kn.Name) { throw "Kind $new does not exist (see ListAllKinds)" }
  $old = [int]$a.ActKindID
  if ($old -eq $new) { throw "Act $Act is already kind $new ($($kn.Name))" }
  if ((Is-Calendar $old) -or (Is-Calendar $new)) { throw 'Changing the kind of calendar events (meetings, hearings, reminders) is not supported: they also own a calendar row and colour. Only document kinds can be changed.' }
  if ($new -eq 54) { throw 'Kind 54 (document version) needs the link to a parent document, which is not supported yet.' }
  Say "[NOTE] act ${Act}: kind $old ($((Get-KindName $old).Name)) -> $new ($($kn.Name)); only ActKindID changes (title, file and other fields stay)"
  Do-Update 'tblCaseAct' ([ordered]@{ ActKindID = $new }) 'ActID' $Act
  $script:Out = @{ actId = $Act; oldKind = $old; newKind = $new }
}
# ---- document versions (verified by comparing the database before/after creating versions in Legal itself: 4488 -> 6185 -> 6186)
# Legal's "new version": a NEW act (same kind and title) becomes the current document; the previous act becomes kind 54 (document version);
# tblCaseActVer gets (ActID = old act, ActIDChild = new act, DocPathVer = <VerFiles>\<old file name>, DocCreator = short user name, DocVerDate = now);
# the old file is copied to VerFiles and also stays where it was.
function Get-ShortUser { $u = "$($script:User)"; $r = (Q ("SELECT UserName FROM tblBankOwner WHERE OwenrName='" + $u.Replace("'","''") + "'")).Rows; if ($r.Count -and "$($r[0].UserName)".Trim()) { "$($r[0].UserName)".Trim() } else { ($u -split '\s+')[0] } }
function Assert-VersionHead($a) {
  if (Is-Calendar $a.ActKindID) { throw "Act $($a.ActID) is a calendar event; only documents have versions" }
  if ([int]$a.ActKindID -eq 54) { throw "Act $($a.ActID) is already an old version (kind 54); use the newest version of the document" }
  if (-not ($a.DocPath -isnot [DBNull] -and $a.DocPath)) { throw "Act $($a.ActID) has no file" }
  $n = [int](Q "SELECT COUNT(*) AS n FROM tblCaseActVer WHERE ActID=$($a.ActID)").Rows[0].n
  if ($n -gt 0) { throw "Act $($a.ActID) already has a newer version" }
}
function Do-VerCopy($a) {
  $cur = Resolve-DocPath $a.DocPath
  if (-not (FExists $cur)) { throw "File missing on disk: $($a.DocPath)" }
  $vf = Join-Path (Join-Path $script:Root 'VerFiles') (Split-Path $cur -Leaf)
  if (FExists $vf) { throw "Version file already exists: $vf" }
  Do-FileMove $cur $vf -Copy
  @{ cur = $cur; vf = $vf }
}
function Do-NewVersion {
  if (-not $Act) { throw '-Act required (the document to create a new version of)' }
  $a = Get-ActRow $Act; Assert-Allowed $a.CaseID; Assert-VersionHead $a
  if ($File -and -not (Test-Path -LiteralPath $File)) { throw "File not found: $File" }
  $now = Get-Date; $u = $script:User; $ch = Get-Chain $a.CaseID; $title = "$($a.ActTeur)"
  $dn = "$(Nz $a.ActDocNum '')"; $en = [int](Nz $a.ActENUM 0)
  if (-not $dn) {
    $num = "$($ch.Root.CaseNum)"; $mx = 0
    foreach ($r in (Q ("SELECT ActDocNum FROM tblCaseAct WHERE ActDocNum LIKE '" + $num.Replace("'","''") + "-%'")).Rows) { $p = "$($r.ActDocNum)" -split '-'; $k = 0; if ($p.Count -eq 2 -and [int]::TryParse($p[1],[ref]$k) -and $k -gt $mx) { $mx = $k } }
    $en = $mx + 1; $dn = "$num-$en"
  }
  $recv = "$(Nz $a.LReciver '')"; if (-not $recv -and [int]$a.ActKindID -eq 1) { $recv = Get-Client $a.CaseID }
  $row = [ordered]@{ CaseID = $a.CaseID; ActKindID = [int]$a.ActKindID; ActDate = $now.Date; ActTeur = $title; ActDueDate = $now.Date; ActStartTime = (Tm $now.Hour $now.Minute); InputUser = $u
    Lsender = (Nz $a.Lsender $u); LReciver = $recv; ActDocNum = $dn; ActENUM = $en; ActVisibleTask = $true; BillUnitsPR = (Nz $a.BillUnitsPR 1); ActProcFlag = (Nz $a.ActProcFlag 0) }
  $vc = Do-VerCopy $a                      # old file -> VerFiles (the original stays in place)
  $src = $(if ($File) { $File } else { $vc.cur })
  $bid = Do-Insert 'tblCaseAct' $row -Identity
  $ext = [IO.Path]::GetExtension($src)
  $dest = Join-Path (Get-DocDir $a.CaseID) ("$(if ($bid -gt 0) { $bid } else { '<ActID>' })$title$ext")
  Do-FileMove $src $dest -Copy
  Do-Update 'tblCaseAct' ([ordered]@{ DocPath = $dest }) 'ActID' $bid
  Do-Update 'tblCaseAct' ([ordered]@{ ActKindID = 54 }) 'ActID' $Act
  Do-Insert 'tblCaseActVer' ([ordered]@{ ActID = $Act; ActIDChild = $bid; DocPathVer = $vc.vf; DocCreator = (Get-ShortUser); DocVerDate = $now }) | Out-Null
  $script:Out = @{ actId = $bid; previousAct = $Act; docPath = $dest; versionFile = $vc.vf }
}
function Do-LinkVersion {
  if (-not $Act -or -not $Child) { throw '-Act (the older document) and -Child (the newer document) required' }
  if ($Act -eq $Child) { throw 'A document cannot be a version of itself' }
  $a = Get-ActRow $Act; $b = Get-ActRow $Child
  Assert-Allowed $a.CaseID; Assert-Allowed $b.CaseID
  if ($a.CaseID -ne $b.CaseID) { throw 'Both documents must be in the same case/folder' }
  Assert-VersionHead $a
  if (Is-Calendar $b.ActKindID) { throw "Act $Child is a calendar event" }
  if ([int]$b.ActKindID -eq 54) { throw "Act $Child is itself an old version (kind 54); give the newest version as -Child" }
  $isChild = [int](Q "SELECT COUNT(*) AS n FROM tblCaseActVer WHERE ActIDChild=$Child").Rows[0].n
  if ($isChild -gt 0) { throw "Act $Child is already the newer version of another document" }
  Say '[NOTE] LinkVersion applies the same changes Legal makes for a new version, to two documents that already exist (not an action of the Legal screens; check the result in the app)'
  $vc = Do-VerCopy $a
  Do-Update 'tblCaseAct' ([ordered]@{ ActKindID = 54 }) 'ActID' $Act
  Do-Insert 'tblCaseActVer' ([ordered]@{ ActID = $Act; ActIDChild = $Child; DocPathVer = $vc.vf; DocCreator = (Get-ShortUser); DocVerDate = (Get-Date) }) | Out-Null
  $script:Out = @{ actId = $Child; previousAct = $Act; versionFile = $vc.vf }
}
# ---------------- customers (tblCustomer) ----------------
# Pname = family name, Lname = first name (as Legal stores them). Field list, types and lengths come from the database schema.
$script:CustSpec = [ordered]@{
  CkindID = @{ T='i' }; IDnum = @{ T='s'; L=150 }; Pname = @{ T='s'; L=255 }; Lname = @{ T='s'; L=255 }; LnameENG = @{ T='s'; L=125 }; OTLName = @{ T='s'; L=75 }; Prefix = @{ T='s'; L=50 }
  City = @{ T='s'; L=20 }; Address = @{ T='s'; L=255 }; HouseNum = @{ T='s'; L=50 }; ZipCode = @{ T='s'; L=25 }; Lbox = @{ T='s'; L=50 }; CityArea = @{ T='s'; L=50 }
  ManEmail = @{ T='s'; L=75 }; Phone1 = @{ T='s'; L=50 }; Phone2 = @{ T='s'; L=50 }; Fax = @{ T='s'; L=50 }; Phone1W = @{ T='s'; L=50 }; Phone2W = @{ T='s'; L=50 }; FaxW = @{ T='s'; L=50 }
  CellPhone = @{ T='s'; L=50 }; CellPhone2 = @{ T='s'; L=50 }; ManHomePage = @{ T='s'; L=50 }
  Notes = @{ T='s'; L=255 }; CustNoteJump = @{ T='s'; L=75 }; Opinion = @{ T='s'; L=255 }; Pdetail0 = @{ T='s'; L=250 }; Pdetail1 = @{ T='s'; L=250 }; Pdetail2 = @{ T='s'; L=250 }
  BirthDate = @{ T='d' }; BirthState = @{ T='s'; L=20 }; Msex = @{ T='i' }; FamStatus = @{ T='s'; L=4 }; Spouse = @{ T='s'; L=50 }; Anniversary = @{ T='d' }; CustProf = @{ T='s'; L=50 }; ArmyNum = @{ T='s'; L=30 }
  FatherName = @{ T='s'; L=50 }; FatherTz = @{ T='s'; L=9 }; MotherName = @{ T='s'; L=50 }; MotherTz = @{ T='s'; L=9 }
  CustIDGroup = @{ T='i' }; CustIsGroup = @{ T='i' }; HozPowerDocNum = @{ T='s'; L=50 }
}
$script:CustSystem = @('CustomerID','DelFlag','InputUsr','InputDate','ChangeDate','ItemCreated')
$script:CustAlias = @{ id='IDnum'; idnumber='IDnum'; tz='IDnum'; familyname='Pname'; lastname='Pname'; surname='Pname'; firstname='Lname'; givenname='Lname'; email='ManEmail'; mail='ManEmail'
  mobile='CellPhone'; cell='CellPhone'; phone='Phone1'; street='Address'; zip='ZipCode'; pobox='Lbox'; kind='CkindID'; birthday='BirthDate'; birthdate='BirthDate'; website='ManHomePage'; profession='CustProf'; spouse='Spouse'; gender='Msex'; sex='Msex'; notes='Notes'; note='Notes'; englishname='LnameENG' }
function Get-FieldsInput {
  $raw = ''
  if ($FieldsB64) { $raw = [Text.Encoding]::UTF8.GetString([Convert]::FromBase64String($FieldsB64)) } elseif ($Fields) { $raw = $Fields }
  if (-not $raw) { throw '-Fields (JSON object, column -> value) required' }
  try { $o = $raw | ConvertFrom-Json } catch { throw "-Fields is not valid JSON: $($_.Exception.Message)" }
  if ($o -isnot [pscustomobject]) { throw '-Fields must be a JSON object, e.g. {"Phone1":"050-1234567","City":"Haifa"}' }
  $o
}
function Parse-CustFields($o, [switch]$Create) {
  $out = [ordered]@{}
  foreach ($p in $o.PSObject.Properties) {
    $n = $p.Name; $key = $null
    foreach ($k in $script:CustSpec.Keys) { if ($k -ieq $n) { $key = $k } }
    if (-not $key -and $script:CustAlias.ContainsKey($n.ToLower())) { $key = $script:CustAlias[$n.ToLower()] }
    if (-not $key) {
      if ($script:CustSystem | Where-Object { $_ -ieq $n }) { throw "Field '$n' is managed by Legal/the tool and cannot be set" }
      throw "Unknown customer field '$n'. Editable fields: $($script:CustSpec.Keys -join ', ')"
    }
    $sp = $script:CustSpec[$key]; $v = $p.Value
    if ($null -eq $v -or "$v".Trim() -eq '') { if ($Create) { continue } else { $out[$key] = $null; continue } }
    switch ($sp.T) {
      's' { $s = "$v".Trim(); if ($sp.L -and $s.Length -gt $sp.L) { throw "Field $key is too long ($($s.Length) > $($sp.L) characters)" }; $out[$key] = $s }
      'i' { $i = 0; if (-not [int]::TryParse("$v", [ref]$i)) { throw "Field $key must be a whole number" }; $out[$key] = $i }
      'd' { $out[$key] = (ParseDate "$v") }
    }
  }
  if ($out.Contains('ManEmail') -and $null -ne $out['ManEmail'] -and $out['ManEmail'] -notmatch '^[^@\s]+@[^@\s]+\.[^@\s]+$') { throw "ManEmail '$($out['ManEmail'])' is not a valid e-mail address" }
  if ($out.Contains('CkindID') -and $null -ne $out['CkindID']) { if ((Q "SELECT CKindID FROM tblBankCustomerKind WHERE CKindID=$($out['CkindID'])").Rows.Count -eq 0) { throw "CkindID $($out['CkindID']) does not exist (see GetCustomer / tblBankCustomerKind: 1 client, 2 lawyer, 3 contact, 4 insurer, 5 other, 6 expert, 7 bank, 8 investigations, 9 hospital, 10 government, 11 services, 12 mailing list)" } }
  if ($out.Contains('CkindID') -and $null -eq $out['CkindID']) { throw 'CkindID cannot be cleared' }
  $out
}
function Get-CustRow($id) { $r = (Q "SELECT * FROM tblCustomer WHERE CustomerID=$id").Rows; if ($r.Count -eq 0) { throw "Customer $id not found" }; $r[0] }
function Resolve-CustomerId { if ($CustomerId) { return [int]$CustomerId }; if ($Case) { return [int](Get-Chain $Case).Root.CustomerID }; throw '-CustomerId (or -Case) required' }
function Assert-CustomerAllowed($cid) {
  if ($AllowRealData) { return }
  $ids = @((Q "SELECT CaseID FROM tblCase WHERE CustomerID=$cid").Rows | ForEach-Object { [int]$_.CaseID })
  if ($ids.Count -eq 0 -or @($ids | Where-Object { @(Get-TestIds) -notcontains $_ }).Count -gt 0) { throw "Customer $cid is not a test customer. Editing real customers needs -AllowRealData after explicit user approval." }
}
function Fmt-CustVal($v) { if ($v -is [DBNull] -or $null -eq $v) { '' } elseif ($v -is [datetime]) { $v.ToString('yyyy-MM-dd') } else { "$v".Trim() } }
function Do-FindCustomer {
  if (-not $Name) { throw '-Name required (name, ID number, phone, e-mail or city)' }
  $n = $Name.Trim().Replace("'","''")
  $rows = (Q ("SELECT TOP 50 CustomerID,CkindID,Pname,Lname,IDnum,CellPhone,Phone1,ManEmail,City FROM tblCustomer WHERE Pname LIKE '%$n%' OR Lname LIKE '%$n%' OR (Lname & ' ' & Pname) LIKE '%$n%' OR IDnum LIKE '%$n%' OR CellPhone LIKE '%$n%' OR Phone1 LIKE '%$n%' OR Phone1W LIKE '%$n%' OR ManEmail LIKE '%$n%' OR City LIKE '%$n%' ORDER BY CustomerID")).Rows
  foreach ($r in $rows) {
    $cases = [int](Q "SELECT COUNT(*) AS n FROM tblCase WHERE CustomerID=$($r.CustomerID)").Rows[0].n
    Say ("customer {0} | kind {1} | {2} {3} | ID {4} | {5} | {6} | {7} | {8} | cases {9}" -f $r.CustomerID,$r.CkindID,(Fmt-CustVal $r.Lname),(Fmt-CustVal $r.Pname),(Fmt-CustVal $r.IDnum),(Fmt-CustVal $r.CellPhone),(Fmt-CustVal $r.Phone1),(Fmt-CustVal $r.ManEmail),(Fmt-CustVal $r.City),$cases)
  }
  Say "[ROWS] $($rows.Count) customers"
}
function Do-GetCustomer {
  $id = Resolve-CustomerId; $r = Get-CustRow $id
  $kind = (Q "SELECT Ckind FROM tblBankCustomerKind WHERE CKindID=$(Nz $r.CkindID 0)").Rows
  Say ("Customer {0} | kind {1} ({2}) | first name (Lname): {3} | family name (Pname): {4}" -f $id,(Nz $r.CkindID ''),$(if ($kind.Count) { $kind[0].Ckind } else { '?' }),(Fmt-CustVal $r.Lname),(Fmt-CustVal $r.Pname))
  Say 'Fields with a value:'
  $empty = New-Object System.Collections.ArrayList
  foreach ($k in $script:CustSpec.Keys) { $v = Fmt-CustVal $r.$k; if ($v -and $v -ne '0') { Say ("  {0,-15} = {1}" -f $k,$v) } else { [void]$empty.Add($k) } }
  Say ("Empty fields (can be added with SetCustomer): " + ($empty -join ', '))
  Say ("System: InputUsr={0}; InputDate={1}; ChangeDate={2}; DelFlag={3}" -f (Fmt-CustVal $r.InputUsr),(Fmt-CustVal $r.InputDate),(Fmt-CustVal $r.ChangeDate),(Nz $r.DelFlag ''))
  Say 'Cases of this customer:'
  foreach ($c in (Q "SELECT CaseID,CaseNum,SueKind,CaseStatus,CaseCustName FROM tblCase WHERE CustomerID=$id AND (SueKind<>77 OR SueKind IS NULL) ORDER BY CaseID").Rows) { Say ("  case {0} | num {1} | sueKind {2} | status '{3}' | {4}" -f $c.CaseID,$c.CaseNum,$c.SueKind,(Fmt-CustVal $c.CaseStatus),(Fmt-CustVal $c.CaseCustName)) }
}
function Do-SetCustomer {
  $id = Resolve-CustomerId; $cur = Get-CustRow $id; Assert-CustomerAllowed $id
  $new = Parse-CustFields (Get-FieldsInput)
  $set = [ordered]@{}
  foreach ($k in $new.Keys) {
    $old = Fmt-CustVal $cur.$k; $nv = Fmt-CustVal $new[$k]
    if ($old -eq $nv -or ($k -in 'Msex','CustIDGroup','CustIsGroup' -and $old -eq '' -and $nv -eq '0')) { Say "[SKIP] $k already '$old'"; continue }
    $set[$k] = $new[$k]; Say ("[CHANGE] {0}: '{1}' -> '{2}'" -f $k,$old,$nv)
  }
  if ($set.Count -eq 0) { throw 'Nothing to change: every given value equals the current one' }
  if (($set.Contains('Pname') -or $set.Contains('Lname')) -and -not $AllowRename) { throw 'Changing the customer name needs -AllowRename (and explicit user approval): the case names (CaseCustName), the case folders and the receiver names stored on existing documents and events are NOT updated by this tool.' }
  if ($set.Contains('Pname') -or $set.Contains('Lname')) { Say '[NOTE] name change: existing cases, folders and act receiver names keep the old name' }
  if ($set.Contains('IDnum') -and $null -ne $set['IDnum']) {
    $dup = @((Q ("SELECT CustomerID FROM tblCustomer WHERE IDnum='" + "$($set['IDnum'])".Replace("'","''") + "' AND CustomerID<>$id")).Rows)
    if ($dup.Count -gt 0) { throw "Another customer (CustomerID $($dup[0].CustomerID)) already has ID number $($set['IDnum'])" }
    if ("$($set['IDnum'])" -match '^\d{9}$') { $d = "$($set['IDnum'])".ToCharArray() | ForEach-Object { [int]"$_" }; $sum = 0; for ($i = 0; $i -lt 9; $i++) { $m = $d[$i] * (($i % 2) + 1); if ($m -gt 9) { $m -= 9 }; $sum += $m }; if ($sum % 10 -ne 0) { Say '[WARN] the ID number does not pass the Israeli check digit (fine for companies, passports and foreign IDs)' } }
  }
  $set['ChangeDate'] = (Get-Date)
  Do-Update 'tblCustomer' $set 'CustomerID' $id
  $script:Out = @{ customerId = $id; changed = @($set.Keys | Where-Object { $_ -ne 'ChangeDate' }) }
}
function Do-NewCustomer {
  if (-not $Test -and -not $AllowRealData) { throw 'Creating a real customer needs -AllowRealData after explicit user approval (name + kind).' }
  $new = Parse-CustFields (Get-FieldsInput) -Create
  if (-not $new.Contains('Pname') -and -not $new.Contains('Lname')) { throw 'A name is required: Pname (family name) and/or Lname (first name)' }
  if (-not $new.Contains('CkindID')) { $new['CkindID'] = 1 }
  $pn = $(if ($new.Contains('Pname')) { $new['Pname'] } else { '' }); $ln = $(if ($new.Contains('Lname')) { $new['Lname'] } else { '' })
  $dup = @((Q ("SELECT CustomerID FROM tblCustomer WHERE Pname='" + "$pn".Replace("'","''") + "' AND Lname='" + "$ln".Replace("'","''") + "' AND CkindID=$($new['CkindID'])")).Rows)
  if ($dup.Count -gt 0) { throw "A customer with this name and kind already exists (CustomerID $($dup[0].CustomerID)); use SetCustomer on it" }
  if ($new.Contains('IDnum')) { $d2 = @((Q ("SELECT CustomerID FROM tblCustomer WHERE IDnum='" + "$($new['IDnum'])".Replace("'","''") + "'")).Rows); if ($d2.Count -gt 0) { throw "Customer $($d2[0].CustomerID) already has ID number $($new['IDnum'])" } }
  $now = Get-Date; $row = [ordered]@{}; foreach ($k in $new.Keys) { $row[$k] = $new[$k] }
  $row['InputUsr'] = $script:User; $row['InputDate'] = $now.Date; $row['ChangeDate'] = $now
  $cid = Do-Insert 'tblCustomer' $row -Identity
  $script:Out = @{ customerId = $cid; changed = @($new.Keys) }
}
# ---------------- client folder scan + one-shot organize plan (spec OrganizeCase 1.0) ----------------
# Source folders the tool may read files from (AddDocument inside a plan, ScanClientFolder). Setting SourceRoots (array) in the settings file,
# set through the setup (-SourceRoot). There is no default folder: until one is set, ScanClientFolder / AddDocument are refused.
function Get-SourceRoots {
  $r = New-Object System.Collections.ArrayList
  $pr = $script:Cfg.PSObject.Properties['SourceRoots']
  if ($null -ne $pr -and $null -ne $pr.Value) { foreach ($x in @($pr.Value)) { if ("$x".Trim()) { [void]$r.Add("$x".Trim().TrimEnd('\','/')) } } }
  @($r | Select-Object -Unique)
}
function Assert-SourcePath([string]$p) {
  if (-not $p) { throw 'a source path is required' }
  $full = [IO.Path]::GetFullPath($p).TrimEnd('\')
  foreach ($root in (Get-SourceRoots)) {
    $rf = [IO.Path]::GetFullPath($root).TrimEnd('\')
    if ($full.Equals($rf, [StringComparison]::OrdinalIgnoreCase) -or $full.StartsWith($rf + '\', [StringComparison]::OrdinalIgnoreCase)) { return $full }
  }
  if (@(Get-SourceRoots).Count -eq 0) { throw "No source folder is set. Ask the user for the folder that holds the client files and set it with the setup (source_root): $p" }
  throw "Path is outside the allowed source folders ($((Get-SourceRoots) -join '; ')): $p  (change them with the setup: source_root)"
}
function Get-CaseTreeIds([int]$rootId) {
  $ids = New-Object System.Collections.ArrayList; [void]$ids.Add($rootId); $i = 0
  while ($i -lt $ids.Count -and $i -lt 500) { foreach ($k in (Q "SELECT CaseID FROM tblCase WHERE CaseParentID=$($ids[$i]) AND SueKind=77").Rows) { [void]$ids.Add([int]$k.CaseID) }; $i++ }
  @($ids)
}
function Do-ScanClientFolder {
  if (-not $Case) { throw '-Case required (the root case of the client)' }; if (-not $Source) { throw '-Source required (the local client folder)' }
  $src = Assert-SourcePath $Source
  if (-not (Test-Path -LiteralPath $src -PathType Container)) { throw "Source folder not found: $src" }
  $r = Get-CaseRow $Case; if ((Nz $r.SueKind 0) -eq 77) { throw 'Give the root case of the client, not a sub-folder' }
  $ids = Get-CaseTreeIds $Case; $idList = ($ids -join ',')
  Say ("CASE {0} num {1} | root {2}" -f $r.CaseID,(Nz $r.CaseNum ''),(Get-DocDir $Case))
  $subs = @((Q "SELECT CaseID,CaseSubject,CaseParentID FROM tblCase WHERE CaseID IN ($idList) AND SueKind=77 ORDER BY CaseID").Rows)
  if ($subs.Count -eq 0) { Say 'SUBFOLDERS: (none)' } else { Say ('SUBFOLDERS: ' + (($subs | ForEach-Object { "$($_.CaseID)=$($_.CaseSubject)" }) -join '; ')) }
  Say 'LEGAL acts: ActID|kind|size|title|ext|case'
  $bySize = @{}; $legalIds = New-Object System.Collections.ArrayList
  foreach ($a in (Q "SELECT ActID,CaseID,ActKindID,ActTeur,DocPath FROM tblCaseAct WHERE CaseID IN ($idList) AND DocPath IS NOT NULL ORDER BY ActID").Rows) {
    if (-not "$($a.DocPath)") { continue }
    $cur = Resolve-DocPath "$($a.DocPath)"; $sz = FSize $cur; $ext = [IO.Path]::GetExtension($cur).TrimStart('.').ToLower()
    [void]$legalIds.Add([int]$a.ActID)
    Say (" {0}|{1}|{2}|{3}|{4}|{5}" -f $a.ActID,$a.ActKindID,$(if ($sz -ge 0) { $sz } else { 'MISSING' }),(("$($a.ActTeur)" -replace '[\r\n|]+',' ')),$ext,$a.CaseID)
    if ($sz -ge 0) { $key = "$sz|$ext"; if (-not $bySize.ContainsKey($key)) { $bySize[$key] = New-Object System.Collections.ArrayList }; [void]$bySize[$key].Add([int]$a.ActID) }
  }
  $local = @(Get-ChildItem -LiteralPath $src -Recurse -File -Force -ErrorAction SilentlyContinue | Where-Object { $_.Name -notmatch '^(~\$|Thumbs\.db$|desktop\.ini$)' })
  Say 'LOCAL files: rel_path|size|mtime(yyyy-MM-dd)|ext'
  $rels = @{}; $matchedLocal = @{}; $matchedActs = @{}; $mlist = New-Object System.Collections.ArrayList
  foreach ($f in $local) {
    $rel = $f.FullName.Substring($src.Length).TrimStart('\'); $rels[$f.FullName] = $rel; $ext = $f.Extension.TrimStart('.').ToLower()
    Say (" {0}|{1}|{2:yyyy-MM-dd}|{3}" -f $rel,$f.Length,$f.LastWriteTime,$ext)
    $key = "$($f.Length)|$ext"
    if ($bySize.ContainsKey($key)) { foreach ($aid in $bySize[$key]) { [void]$mlist.Add("local=$rel legal=$aid"); $matchedActs[$aid] = 1 }; $matchedLocal[$f.FullName] = 1 }
  }
  Say 'MATCH (same size and extension):'; foreach ($m in $mlist) { Say " $m" }
  Say 'LOCAL_ONLY:'; foreach ($f in $local) { if (-not $matchedLocal.ContainsKey($f.FullName)) { Say " $($rels[$f.FullName])" } }
  Say ('LEGAL_ONLY: ' + (@($legalIds | Where-Object { -not $matchedActs.ContainsKey($_) }) -join ', '))
  $bn = @($local | Group-Object { (Split-Path $rels[$_.FullName] -Parent) + '\' + [IO.Path]::GetFileNameWithoutExtension($_.Name).ToLower() } | Where-Object { $_.Count -gt 1 })
  Say ('SAME_BASENAME_GROUPS: ' + (($bn | ForEach-Object { '[' + (($_.Group | ForEach-Object { $rels[$_.FullName] }) -join ', ') + ']' }) -join ' '))
  $ss = @($local | Where-Object { $_.Length -gt 0 } | Group-Object Length | Where-Object { $_.Count -gt 1 })
  Say ('SAME_SIZE_LOCAL_GROUPS: ' + (($ss | ForEach-Object { '[' + (($_.Group | ForEach-Object { $rels[$_.FullName] }) -join ', ') + ']' }) -join ' '))
  Say "[SCAN] $($local.Count) local files, $($legalIds.Count) acts with files in $($ids.Count) case(s)"
}

$script:PlanOps = @('NewSubfolder','SetKind','Rename','Move','AddDocument','LinkVersion')
$script:PlanCase = 0; $script:PlanRefs = @{}; $script:Touched = @{}; $script:PlanWarn = New-Object System.Collections.ArrayList
function PP($s,$n) { $p = $s.PSObject.Properties[$n]; if ($null -ne $p -and $null -ne $p.Value -and "$($p.Value)".Trim() -ne '') { $p.Value } else { $null } }
function NormRef($r) { "$r".Trim().TrimStart('@') }
function Reset-StepVars {
  foreach ($vn in 'Case','Act','ToCase','Child') { Set-Variable -Name $vn -Value 0 -Scope Script }
  foreach ($vn in 'Name','Kind','Text','NewText','Date','File') { Set-Variable -Name $vn -Value '' -Scope Script }
  Set-Variable -Name Move -Value $false -Scope Script
}
function Set-PlanRef($name,$type,[int]$id,[bool]$existing) { $n = NormRef $name; if ($n) { $script:PlanRefs[$n] = @{ type = $type; id = $id; existing = $existing } } }
function Resolve-PlanRef($v,[string]$type,[int]$no) {
  $s = "$v".Trim(); if (-not $s) { throw "missing $type reference" }
  if ($s.StartsWith('@')) {
    $n = $s.Substring(1)
    if ($type -eq 'case' -and ($n -eq 'case' -or $n -eq 'root' -or $n -eq 'legal')) { return [int]$script:PlanCase }
    if ($script:PlanRefs.ContainsKey($n)) { $e = $script:PlanRefs[$n]; if ($e.type -ne $type) { throw "ref '@$n' is a $($e.type), a $type is needed" }; return [int]$e.id }
    throw "ref '@$n' is not defined (define it with 'ref' in an earlier step)"
  }
  $i = 0; if (-not [int]::TryParse($s,[ref]$i)) { throw "'$s' is neither a number nor a @ref" }
  $i
}
function Assert-ActInTree($actId) {
  $a = Get-ActRow $actId
  if ([int](Get-Chain $a.CaseID).Root.CaseID -ne $script:PlanCase) { throw "act $actId is not in the case tree of case $($script:PlanCase)" }
  $a
}
function Assert-CaseInTree($cid) {
  $c = Get-CaseRow $cid
  if ([int](Get-Chain $cid).Root.CaseID -ne $script:PlanCase) { throw "case $cid is not in the case tree of case $($script:PlanCase)" }
  if ([int]$cid -ne $script:PlanCase -and (Nz $c.SueKind 0) -ne 77) { throw "case $cid is not a sub-folder" }
  $c
}
function Test-PlanStatic($steps) {
  $err = New-Object System.Collections.ArrayList; $defs = @{}; $no = 0
  if ($steps.Count -eq 0) { [void]$err.Add('the plan is empty') }
  if ($steps.Count -gt 200) { [void]$err.Add("the plan has $($steps.Count) steps (maximum 200)") }
  $reqMap = @{ NewSubfolder = @('name'); SetKind = @('act','kind'); Rename = @('act','text'); Move = @('act','to'); AddDocument = @('file'); LinkVersion = @('act','child') }
  $refFields = [ordered]@{ act = 'act'; child = 'act'; to = 'case' }
  foreach ($st in $steps) {
    $no++; $op = "$(PP $st 'op')"
    if ($op -eq 'Delete') { [void]$err.Add("#$no Delete is not allowed in a plan"); continue }
    if ($script:PlanOps -notcontains $op) { [void]$err.Add("#$no unknown op '$op' (allowed: $($script:PlanOps -join ', '))"); continue }
    foreach ($f in $reqMap[$op]) { if ($null -eq (PP $st $f)) { [void]$err.Add("#$no ${op}: field '$f' is required") } }
    foreach ($f in $refFields.Keys) {
      $v = PP $st $f; if ($null -eq $v) { continue }
      $s = "$v".Trim()
      if ($s.StartsWith('@')) {
        $rn = $s.Substring(1)
        if ($refFields[$f] -eq 'case' -and ($rn -eq 'case' -or $rn -eq 'root' -or $rn -eq 'legal')) { continue }
        if (-not $defs.ContainsKey($rn)) { [void]$err.Add("#$no ${op}: ref '$s' is not defined by an earlier step"); continue }
        if ($defs[$rn] -ne $refFields[$f]) { [void]$err.Add("#$no ${op}: ref '$s' is a $($defs[$rn]), field '$f' needs a $($refFields[$f])") }
      } else {
        $i = 0; if (-not [int]::TryParse($s,[ref]$i)) { [void]$err.Add("#$no ${op}: '$f' must be a number or a @ref (got '$s')"); continue }
        try { if ($refFields[$f] -eq 'act') { [void](Assert-ActInTree $i) } else { [void](Assert-CaseInTree $i) } } catch { [void]$err.Add("#$no ${op}: $($_.Exception.Message)") }
      }
    }
    foreach ($tf in 'name','text') { $tv = PP $st $tf; if ($null -ne $tv) { $o = "$tv".Trim(); $c = Sanitize $o; if ($c -ne $o) { [void]$script:PlanWarn.Add("#$no ${tf}: '$o' is changed by the file-name rules to '$c'") } } }
    try {
      switch ($op) {
        'SetKind' {
          $kid = Resolve-Kind "$(PP $st 'kind')"; $kn = Get-KindName $kid
          if (-not $kn.Name) { throw "kind $kid does not exist (see ListAllKinds)" }
          if ($kid -eq 54) { throw 'kind 54 (document version) cannot be set; use LinkVersion' }
          if (Is-Calendar $kid) { throw "kind $kid ($($kn.Name)) is a calendar/event kind" }
        }
        'AddDocument' {
          $sf = Assert-SourcePath "$(PP $st 'file')"
          if (-not (Test-Path -LiteralPath $sf -PathType Leaf)) { throw "file not found: $sf" }
          if ($sf -match '(?i)MasTmd[\\/]+config\.json') { throw 'this file cannot be imported' }
          if (PP $st 'kind') { $kid = Resolve-Kind "$(PP $st 'kind')"; $kn = Get-KindName $kid; if (-not $kn.Name) { throw "kind $kid does not exist" }; if ($kid -eq 54) { throw 'kind 54 cannot be used in AddDocument' }; if (Is-Calendar $kid) { throw "kind $kid is a calendar/event kind" } }
          if (PP $st 'date') { [void](ParseDate "$(PP $st 'date')") }
        }
      }
    } catch { [void]$err.Add("#$no ${op}: $($_.Exception.Message)") }
    $rf = PP $st 'ref'
    if ($null -ne $rf) {
      $rn = NormRef $rf
      if ($op -ne 'NewSubfolder' -and $op -ne 'AddDocument') { [void]$err.Add("#$no ${op}: 'ref' is only for NewSubfolder and AddDocument") }
      elseif ($rn -notmatch '^[A-Za-z0-9_֐-׿-]+$') { [void]$err.Add("#$no ${op}: bad ref name '$rf'") }
      elseif ($defs.ContainsKey($rn) -or $rn -eq 'case' -or $rn -eq 'root' -or $rn -eq 'legal') { [void]$err.Add("#$no ${op}: ref '$rn' is already defined") }
      else { $defs[$rn] = $(if ($op -eq 'NewSubfolder') { 'case' } else { 'act' }) }
    }
  }
  @($err)
}
function Touch([int]$id) { $script:Touched[$id] = 1 }
function Invoke-PlanStep($st,[int]$no) {
  $op = "$(PP $st 'op')"; Reset-StepVars; $sim = $script:Sim
  switch ($op) {
    'NewSubfolder' {
      $fn = Sanitize "$(PP $st 'name')"; $rf = PP $st 'ref'
      $ex = @((Q "SELECT CaseID,CaseSubject FROM tblCase WHERE CaseParentID=$($script:PlanCase) AND SueKind=77").Rows | Where-Object { "$($_.CaseSubject)".Trim() -eq $fn })
      if ($ex.Count -gt 0) { Set-PlanRef $rf 'case' ([int]$ex[0].CaseID) $true; return @{ s = 'SKIP'; m = "NewSubfolder `"$fn`": exists (case $($ex[0].CaseID))" } }
      Set-Variable -Name Case -Value $script:PlanCase -Scope Script; Set-Variable -Name Name -Value $fn -Scope Script
      Do-NewSubfolder; $nid = [int]$script:Out.caseId; Set-PlanRef $rf 'case' $nid $false
      return @{ s = 'OK'; m = "NewSubfolder `"$fn`" -> $(if ($sim) { 'new' } else { "case $nid" })" }
    }
    'SetKind' {
      $aid = Resolve-PlanRef (PP $st 'act') 'act' $no; $ar = Assert-ActInTree $aid; Touch $aid
      $kid = Resolve-Kind "$(PP $st 'kind')"
      if ([int]$ar.ActKindID -eq 54) { throw "act $aid is an old document version (kind 54); its kind cannot be changed" }
      if ([int]$ar.ActKindID -eq $kid) { return @{ s = 'SKIP'; m = "SetKind act ${aid}: already kind $kid" } }
      Set-Variable -Name Act -Value $aid -Scope Script; Set-Variable -Name Kind -Value "$kid" -Scope Script
      Do-SetKind
      return @{ s = 'OK'; m = "SetKind act $aid -> $kid ($((Get-KindName $kid).Name))" }
    }
    'Rename' {
      $aid = Resolve-PlanRef (PP $st 'act') 'act' $no; $ar = Assert-ActInTree $aid; Touch $aid
      $nt = Sanitize "$(PP $st 'text')"; if (-not $nt) { throw 'empty text' }
      $hasFile = ($ar.DocPath -isnot [DBNull] -and "$($ar.DocPath)")
      if ("$($ar.ActTeur)" -eq $nt) {
        if (-not $hasFile) { return @{ s = 'SKIP'; m = "Rename act ${aid}: already `"$nt`"" } }
        $cur = Resolve-DocPath "$($ar.DocPath)"
        if ([IO.Path]::GetFileName($cur) -eq ("$aid$nt" + [IO.Path]::GetExtension($cur))) { return @{ s = 'SKIP'; m = "Rename act ${aid}: already `"$nt`"" } }
      }
      Set-Variable -Name Act -Value $aid -Scope Script; Set-Variable -Name NewText -Value $nt -Scope Script
      Do-Rename
      return @{ s = 'OK'; m = "Rename act $aid -> `"$nt`"" }
    }
    'Move' {
      $aid = Resolve-PlanRef (PP $st 'act') 'act' $no; $ar = Assert-ActInTree $aid; Touch $aid
      $tc = Resolve-PlanRef (PP $st 'to') 'case' $no; [void](Assert-CaseInTree $tc)
      if ([int]$ar.CaseID -eq $tc) { return @{ s = 'SKIP'; m = "Move act ${aid}: already in case $tc" } }
      Set-Variable -Name Act -Value $aid -Scope Script; Set-Variable -Name ToCase -Value $tc -Scope Script
      Do-MoveDoc
      return @{ s = 'OK'; m = "Move act $aid -> case $tc" }
    }
    'AddDocument' {
      $tc = $script:PlanCase; if (PP $st 'to') { $tc = Resolve-PlanRef (PP $st 'to') 'case' $no }; [void](Assert-CaseInTree $tc)
      $sf = Assert-SourcePath "$(PP $st 'file')"
      if (-not (Test-Path -LiteralPath $sf -PathType Leaf)) { throw "file not found: $sf" }
      $fi = Get-Item -LiteralPath $sf
      $kd = 1; if (PP $st 'kind') { $kd = Resolve-Kind "$(PP $st 'kind')" }
      if ($kd -eq 54) { throw 'kind 54 cannot be used in AddDocument' }
      $tt = Sanitize $(if (PP $st 'text') { "$(PP $st 'text')" } else { [IO.Path]::GetFileNameWithoutExtension($sf) })
      if (-not $tt) { throw 'empty title' }
      $ds = $(if (PP $st 'date') { "$(PP $st 'date')" } else { $fi.LastWriteTime.ToString('yyyy-MM-dd') })
      $rf = PP $st 'ref'
      $treeList = ((Get-CaseTreeIds $script:PlanCase) -join ',')
      foreach ($x in (Q "SELECT ActID,ActTeur,DocPath FROM tblCaseAct WHERE CaseID IN ($treeList) AND DocPath IS NOT NULL").Rows) {
        if ("$($x.ActTeur)".Trim() -ne $tt -or -not "$($x.DocPath)") { continue }
        if ((FSize (Resolve-DocPath "$($x.DocPath)")) -eq [long]$fi.Length) { Set-PlanRef $rf 'act' ([int]$x.ActID) $true; Touch ([int]$x.ActID); return @{ s = 'SKIP'; m = "AddDocument `"$tt`": duplicate (act $($x.ActID))" } }
      }
      Set-Variable -Name Case -Value $tc -Scope Script; Set-Variable -Name File -Value $sf -Scope Script; Set-Variable -Name Kind -Value "$kd" -Scope Script
      Set-Variable -Name Text -Value $tt -Scope Script; Set-Variable -Name Date -Value $ds -Scope Script
      Do-AddDocument; $nid = [int]$script:Out.actId; Set-PlanRef $rf 'act' $nid $false; Touch $nid
      return @{ s = 'OK'; m = "AddDocument `"$tt`" -> $(if ($sim) { 'new act' } else { "act $nid" }) in case $tc" }
    }
    'LinkVersion' {
      $oid = Resolve-PlanRef (PP $st 'act') 'act' $no; $nid2 = Resolve-PlanRef (PP $st 'child') 'act' $no
      [void](Assert-ActInTree $oid); [void](Assert-ActInTree $nid2); Touch $oid; Touch $nid2
      if ([int](Q "SELECT COUNT(*) AS n FROM tblCaseActVer WHERE ActID=$oid AND ActIDChild=$nid2").Rows[0].n -gt 0) { return @{ s = 'SKIP'; m = "LinkVersion ${oid}->${nid2}: already linked" } }
      Set-Variable -Name Act -Value $oid -Scope Script; Set-Variable -Name Child -Value $nid2 -Scope Script
      Do-LinkVersion
      return @{ s = 'OK'; m = "LinkVersion $oid -> $nid2" }
    }
  }
  throw "unknown op '$op'"
}
function Log-Step($planId,[int]$no,$op) {
  $o = [ordered]@{ time = (Get-Date).ToString('s'); action = 'OrganizeCase'; plan = $planId; step = $no; op = $op; applied = $true; user = $script:User; results = @($script:Results) }
  ($o | ConvertTo-Json -Depth 5 -Compress) | Add-Content -Path (Join-Path $script:Here 'write-log.jsonl') -Encoding UTF8
}
function Do-OrganizeCase {
  if (-not $Case) { throw '-Case required (the root case of the client)' }
  if (-not $PlanFile) { throw '-PlanFile required' }
  $pf = [IO.Path]::GetFullPath($PlanFile); $pd = [IO.Path]::GetFullPath((Join-Path $script:Here 'plans'))
  if (-not $pf.StartsWith($pd + '\', [StringComparison]::OrdinalIgnoreCase)) { throw 'PlanFile must be inside the tool plans folder' }
  if (-not (Test-Path -LiteralPath $pf -PathType Leaf)) { throw "Plan file not found: $pf" }
  try { $obj = Get-Content -LiteralPath $pf -Raw -Encoding UTF8 | ConvertFrom-Json } catch { throw "The plan is not valid JSON: $($_.Exception.Message)" }
  $steps = @($obj)
  if ($steps.Count -eq 1 -and $null -ne $steps[0].PSObject.Properties['plan']) { $steps = @($steps[0].plan) }
  $rc = Get-CaseRow $Case; if ((Nz $rc.SueKind 0) -eq 77) { throw 'Give the root case of the client, not a sub-folder' }
  Assert-Allowed $Case
  $script:PlanCase = [int]$Case; $script:PlanRefs = @{}; $script:Touched = @{}; $script:PlanWarn.Clear()
  $errs = @(Test-PlanStatic $steps)
  if ($errs.Count -gt 0) { foreach ($e in $errs) { Write-Host "[ERROR] $e" }; throw "the plan was rejected ($($errs.Count) problem(s)); nothing was written" }
  $sim = $script:Sim; $planId = [guid]::NewGuid().ToString('N').Substring(0,8)
  $script:Quiet = $true
  $lines = New-Object System.Collections.ArrayList; $nOk = 0; $nSkip = 0; $no = 0; $bk = ''
  if (-not $sim) { $bk = Backup-Db }
  foreach ($st in $steps) {
    $no++; $op = "$(PP $st 'op')"
    $script:UndoArgs = @(); $script:UndoMoves = @(); $script:UndoDirs = @(); $script:Results.Clear()
    $script:Tx = $script:Conn.BeginTransaction()
    try {
      $r = Invoke-PlanStep $st $no
      $script:Tx.Commit(); $script:Tx = $null
    } catch {
      $msg = $_.Exception.Message
      try { if ($script:Tx) { $script:Tx.Rollback() } } catch {}
      $script:Tx = $null
      Undo-Files; foreach ($dd in $script:UndoDirs) { Remove-Item -LiteralPath $dd -Force -ErrorAction SilentlyContinue }
      $script:UndoArgs = @(); $script:UndoMoves = @(); $script:UndoDirs = @()
      if ($no -eq 1 -and $msg -match '(?i)cannot be located|could not update|currently locked|locked by|being used by') { $msg = "the database is locked for writing - close the case card in Legal and run again ($msg)" }
      $script:Quiet = $false
      foreach ($l in $lines) { Write-Host $l }
      Write-Host "[ERROR] step #$no ($op): $msg"
      if ($sim) { Write-Host "PLAN FAILED in the simulation at step #$no of $($steps.Count); nothing was written" }
      else { Write-Host "STOPPED at step #$no of $($steps.Count): steps 1-$($no - 1) were executed, steps $no-$($steps.Count) were NOT executed | backup $bk" }
      throw "OrganizeCase stopped at step #$no"
    }
    if ($r.s -eq 'SKIP') { $nSkip++ } else { $nOk++ }
    if (-not $sim) { Log-Step $planId $no $op }
    [void]$lines.Add("#$no $($r.s) $($r.m)")
  }
  $script:Quiet = $false
  foreach ($l in $lines) { Write-Host $l }
  $warn = @($script:PlanWarn) + @($script:Notes | Where-Object { $_ -notmatch 'LinkVersion applies|^\[BACKUP\]' } | Select-Object -Unique -First 8)
  foreach ($w in $warn) { Write-Host ("[WARN] " + ("$w" -replace '^\[NOTE\]\s*','')) }
  if ($sim) {
    if ($nOk -eq 0) { Write-Host "[NOTHING TO DO] all $nSkip steps are already satisfied; no confirmation token is issued"; return }
    Write-Host "[DRY-RUN] simulated $($steps.Count) steps on a scratch copy of the database: $nOk to execute, $nSkip to skip. Nothing was written, no file was touched. (IDs of new items are provisional; real IDs are assigned at apply.)"
    return
  }
  $newl = @(); foreach ($k in ($script:PlanRefs.Keys | Sort-Object)) { $e = $script:PlanRefs[$k]; $newl += ("{0}{1}={2}{3}" -f $(if ($e.type -eq 'case') { '@' } else { '' }),$k,$e.id,$(if ($e.existing) { '(existing)' } else { '' })) }
  $bad = 0; $badl = @()
  foreach ($aid in ($script:Touched.Keys | Sort-Object)) {
    $ar = (Q "SELECT ActID,ActTeur,DocPath FROM tblCaseAct WHERE ActID=$aid").Rows
    if ($ar.Count -eq 0) { $bad++; $badl += "act $aid missing"; continue }
    if ($ar[0].DocPath -is [DBNull] -or -not "$($ar[0].DocPath)") { continue }
    $cur = Resolve-DocPath "$($ar[0].DocPath)"
    if (-not (Test-Path -LiteralPath $cur)) { $bad++; $badl += "act $aid file missing"; continue }
    if ([IO.Path]::GetFileNameWithoutExtension($cur) -ne "$aid$($ar[0].ActTeur)") { $bad++; $badl += "act $aid file name '$([IO.Path]::GetFileName($cur))' does not match ActID+title" }
  }
  Write-Host "APPLIED $nOk steps ($nSkip skipped) | backup $([IO.Path]::GetFileName($bk))"
  if ($newl.Count -gt 0) { Write-Host ('NEW: ' + ($newl -join ' ')) }
  Write-Host "VERIFY: $($script:Touched.Count) acts checked, $bad problems"
  foreach ($b in ($badl | Select-Object -First 10)) { Write-Host "  PROBLEM: $b" }
}
function Remove-SimCopy {
  if ($script:SimTmp) {
    try { if ($script:Conn) { $script:Conn.Close(); $script:Conn.Dispose() } } catch {}
    try { [System.Data.OleDb.OleDbConnection]::ReleaseObjectPool() } catch {}
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
    foreach ($p in @($script:SimTmp, ($script:SimTmp -replace '\.mdb$','.ldb'))) { Remove-Item -LiteralPath $p -Force -ErrorAction SilentlyContinue }
    $script:SimTmp = $null
  }
}
# ---------------- case screen fields (tblCase / tblCaseDetail / tblCaseSides) ----------------
# V = verified against real data, I = inferred from the column name/type (the column is empty in the whole database), U = candidate, not verified.
# The mapping of screen field -> column is documented in the legal-db skill ("Legal screens <-> database columns").
$script:CaseSpec = [ordered]@{
  CaseSubject = @{ T='s'; L=120; V='I'; S='שם התיק' }; CaseParentID = @{ T='i'; V='I'; S='תיק בדרגה מעל' }
  CaseOpenDate = @{ T='d'; V='V'; S='תאריך פתיחה' }; CaseDueDate = @{ T='d'; V='I'; S='תאריך הארוע' }
  CaseOwner = @{ T='s'; L=50; V='I'; S='מטפל בתיק' }; CaseOwnerMaster = @{ T='s'; L=100; V='V'; S='אחראי תיק' }
  CaseHeldBy = @{ T='s'; L=50; V='U'; S='(CaseHeldBy)' }; CaseHeldFor = @{ T='s'; L=50; V='U'; S='(CaseHeldFor)' }
  CaseFilePath = @{ T='s'; L=255; V='U'; S='מיקום תיק פיסי?' }; BarCode = @{ T='s'; L=50; V='U'; S='מפתח מיקום?' }; CaseIsScaned = @{ T='b'; V='I'; S='תיק סרוק' }
  CaseNotes = @{ T='s'; L=155; V='V'; S='הערות' }
  SueDate = @{ T='d'; V='I'; S='תאריך תביעה' }; SueTeur = @{ T='m'; V='V'; S='תיאור תביעה' }
  CourtName = @{ T='s'; L=50; V='V'; S='בית משפט' }; CourtCity = @{ T='s'; L=50; V='I'; S='(עיר בית משפט)' }; CourtJudge = @{ T='s'; L=50; V='I'; S='שופט' }
  CivilCaseNum = @{ T='s'; L=150; V='V'; S='מס'' תיק ביהמ"ש' }; CivilCaseNum2 = @{ T='s'; L=50; V='I'; S='הליך נוסף: מס'' תיק' }
  CourtName2 = @{ T='s'; L=50; V='I'; S='הליך נוסף: בית משפט' }; CourtCity2 = @{ T='s'; L=50; V='I'; S='הליך נוסף: עיר' }
  OtherLawID = @{ T='i'; V='V'; S='עו"ד שכנגד (מזהה לקוח/איש קשר)' }; LeasCustID = @{ T='i'; V='V'; S='צד שכנגד (מזהה לקוח/איש קשר)' }; OtherLawCaseNum = @{ T='s'; L=50; V='I'; S='מספרו' }
  OtherCaseNum0 = @{ T='s'; L=50; V='U'; S='(OtherCaseNum0)' }; OtherCaseNum1 = @{ T='s'; L=50; V='U'; S='(OtherCaseNum1)' }
  OtherCaseNum2 = @{ T='s'; L=50; V='U'; S='(OtherCaseNum2)' }; OtherCaseNum3 = @{ T='s'; L=50; V='U'; S='(OtherCaseNum3)' }
  InsureName = @{ T='i'; V='U'; S='(InsureName)' }; InsureNum = @{ T='s'; L=50; V='U'; S='(InsureNum)' }; InsureMan = @{ T='s'; L=50; V='U'; S='(InsureMan)' }
  InsureManCustID = @{ T='i'; V='U'; S='(InsureManCustID)' }; CaseMesiraDate = @{ T='d'; V='U'; S='(CaseMesiraDate)' }; CaseMasterID = @{ T='s'; L=50; V='U'; S='(CaseMasterID)' }
  CaseHashTags = @{ T='s'; L=255; V='I'; S='תגיות תיק (tblCaseDetail)'; Detail = $true }
}
$script:CaseBlocked = @{
  CaseID = 'is the key of the case'
  CustomerID = 'the customer link also decides the case name and the documents folder (<CaseCustName> <CaseNum>); changing it would orphan the folder and every DocPath. Open a new case for the right customer instead'
  CaseCustName = 'is derived from the customer (Lname + Pname) and names the documents folder'
  CaseNum = 'names the documents folder (<CaseCustName> <CaseNum>) and is assigned by NewCase'
  CaseNumSort = 'is derived from the case number'
  SueKind = 'changing the case type changes the process model and the value rows; not supported'
  CaseStatus = 'use SetStatus (status catalog check)'; CaseCloseDate = 'use CloseCase / ReopenCase (status and date go together)'
  NodeCaption = 'use SetStage'; CurrentFlowID = 'use SetStage'
  InputUsr = 'is the user who opened the case (system field)'
}
function Get-CaseFieldsInput {
  $raw = ''
  if ($FieldsB64) { $raw = [Text.Encoding]::UTF8.GetString([Convert]::FromBase64String($FieldsB64)) } elseif ($Fields) { $raw = $Fields }
  if (-not $raw) { throw '-Fields (JSON object, column -> value) required' }
  try { $o = $raw | ConvertFrom-Json } catch { throw "-Fields is not valid JSON: $($_.Exception.Message)" }
  if ($o -isnot [pscustomobject]) { throw '-Fields must be a JSON object, e.g. {"CourtName":"...","CaseNotes":"..."}' }
  $o
}
function Convert-FieldValue($key,$spec,$v) {
  switch ($spec.T) {
    's' { $s = "$v".Trim(); if ($spec.L -and $s.Length -gt $spec.L) { throw "Field $key is too long ($($s.Length) > $($spec.L) characters)" }; $s }
    'm' { "$v".Trim() }
    'i' { $i = 0; if (-not [int]::TryParse("$v",[ref]$i)) { throw "Field $key must be a whole number" }; $i }
    'd' { ParseDate "$v" }
    'b' { $s = "$v".Trim().ToLower(); if ($s -in 'true','1','yes','y') { $true } elseif ($s -in 'false','0','no','n') { $false } else { throw "Field $key must be true or false" } }
  }
}
function Do-SetCase {
  if (-not $Case) { throw '-Case required' }
  $row = Get-CaseRow $Case; Assert-Allowed $Case
  $o = Get-CaseFieldsInput; $isSub = ((Nz $row.SueKind 0) -eq 77)
  $new = [ordered]@{}; $detail = [ordered]@{}
  foreach ($p in $o.PSObject.Properties) {
    $key = $null; foreach ($k in $script:CaseSpec.Keys) { if ($k -ieq $p.Name) { $key = $k } }
    if (-not $key) {
      foreach ($b in $script:CaseBlocked.Keys) { if ($b -ieq $p.Name) { throw "Field '$($p.Name)' cannot be edited with SetCase: $($script:CaseBlocked[$b])." } }
      throw "Unknown or unsupported case field '$($p.Name)'. Editable fields: $($script:CaseSpec.Keys -join ', ')"
    }
    $sp = $script:CaseSpec[$key]
    if ($isSub -and $key -ne 'CaseNotes') { throw "Case $Case is a sub-folder (SueKind 77); only the root case has these fields (rename a sub-folder with RenameFolder)." }
    $v = $p.Value
    $val = $null; if ($null -ne $v -and "$v".Trim() -ne '') { $val = Convert-FieldValue $key $sp $v }
    if ($sp.Detail) { $detail[$key] = $val } else { $new[$key] = $val }
    if ($sp.V -ne 'V') { Say ("[WARN] {0}: the mapping of the screen field '{1}' to this column is {2}" -f $key,$sp.S,$(if ($sp.V -eq 'I') { 'inferred (the column is empty in the whole database), check it in Legal' } else { 'NOT verified (candidate only)' })) }
  }
  if ($new.Contains('CaseSubject') -and $null -eq $new['CaseSubject']) { throw 'CaseSubject cannot be cleared here' }
  if ($new.Contains('CaseOpenDate') -and $null -eq $new['CaseOpenDate']) { throw 'CaseOpenDate cannot be cleared' }
  foreach ($k in 'OtherLawID','LeasCustID','InsureManCustID') { if ($new.Contains($k) -and $null -ne $new[$k] -and $new[$k] -ne 0) { if ((Q "SELECT CustomerID FROM tblCustomer WHERE CustomerID=$($new[$k])").Rows.Count -eq 0) { throw "$k $($new[$k]) is not an existing customer/contact (see FindCustomer)" } } }
  foreach ($k in 'CaseOwner','CaseOwnerMaster') { if ($new.Contains($k) -and $new[$k]) { $nm = "$($new[$k])".Replace("'","''"); if ((Q "SELECT OwenrName FROM tblBankOwner WHERE OwenrName='$nm'").Rows.Count -eq 0) { Say "[WARN] $k '$($new[$k])' is not a Legal user name (see legal_list_users)" } } }
  if ($new.Contains('CaseParentID') -and $null -ne $new['CaseParentID']) {
    $pid2 = [int]$new['CaseParentID']
    if ($pid2 -eq [int]$Case) { throw 'A case cannot be its own parent case' }
    [void](Get-CaseRow $pid2)
    $chk = $pid2; $n = 0
    while ($chk -gt 0 -and $n -lt 20) { if ($chk -eq [int]$Case) { throw 'CaseParentID would create a loop' }; $chk = [int](Nz (Get-CaseRow $chk).CaseParentID 0); $n++ }
  }
  $set = [ordered]@{}
  foreach ($k in $new.Keys) {
    $old = Fmt-CustVal $row.$k; $nv = Fmt-CustVal $new[$k]
    if ($old -eq $nv -or ($old -eq '' -and $nv -eq '0') -or ($old -eq 'False' -and $nv -eq 'False')) { Say "[SKIP] $k already '$old'"; continue }
    $set[$k] = $new[$k]; Say ("[CHANGE] {0}: '{1}' -> '{2}'" -f $k,$old,$nv)
  }
  $dset = [ordered]@{}
  if ($detail.Count -gt 0) {
    $dr = (Q "SELECT * FROM tblCaseDetail WHERE CaseID=$Case").Rows
    if ($dr.Count -eq 0) { throw "Case $Case has no tblCaseDetail row (open the case in Legal once)" }
    foreach ($k in $detail.Keys) { $old = Fmt-CustVal $dr[0].$k; $nv = Fmt-CustVal $detail[$k]; if ($old -eq $nv) { Say "[SKIP] $k already '$old'"; continue }; $dset[$k] = $detail[$k]; Say ("[CHANGE] {0} (tblCaseDetail): '{1}' -> '{2}'" -f $k,$old,$nv) }
  }
  if ($set.Count -eq 0 -and $dset.Count -eq 0) { throw 'Nothing to change: every given value equals the current one' }
  if ($set.Count -gt 0) { Do-Update 'tblCase' $set 'CaseID' $Case }
  if ($dset.Count -gt 0) { Do-Update 'tblCaseDetail' $dset 'CaseID' $Case }
  $script:Out = @{ caseId = $Case; changed = @(@($set.Keys) + @($dset.Keys)); detail = @($dset.Keys) }
  Say '[NOTE] if this case is open in a Legal card, close and reopen the card before saving there (stale row -> "Row cannot be located for updating")'
}
$script:SideSpec = [ordered]@{ TypeID = @{ T='i' }; Lname = @{ T='s'; L=50 }; Pname = @{ T='s'; L=50 }; Notes = @{ T='s'; L=150 }; CustomerID_Link = @{ T='i' } }
function Parse-SideFields($o,[switch]$Create) {
  $out = [ordered]@{}
  foreach ($p in $o.PSObject.Properties) {
    $key = $null; foreach ($k in $script:SideSpec.Keys) { if ($k -ieq $p.Name) { $key = $k } }
    if (-not $key) { throw "Unknown side field '$($p.Name)'. Fields: $($script:SideSpec.Keys -join ', ')" }
    $v = $p.Value; if ($null -eq $v -or "$v".Trim() -eq '') { if ($Create) { continue } else { $out[$key] = $null; continue } }
    $out[$key] = Convert-FieldValue $key $script:SideSpec[$key] $v
  }
  if ($out.Contains('TypeID') -and $null -ne $out['TypeID']) { $tn = (Q "SELECT BankName FROM tblBankCaseSides WHERE BankID=$($out['TypeID'])").Rows; if ($tn.Count -eq 0 -or -not "$($tn[0].BankName)".Trim()) { throw "TypeID $($out['TypeID']) is not a side type (tblBankCaseSides: 1 לקוח, 2 צד שני, 3 צד ג, 4 קונה, 5 מוכר, 6 בא כח צד שני, 7 בא כח קונה, 8 בא כח מוכר, 9 חייב, 10 זוכה, 11 בא כח חייב, 12 בא כח זוכה)" } }
  if ($out.Contains('CustomerID_Link') -and $null -ne $out['CustomerID_Link'] -and $out['CustomerID_Link'] -ne 0) { if ((Q "SELECT CustomerID FROM tblCustomer WHERE CustomerID=$($out['CustomerID_Link'])").Rows.Count -eq 0) { throw "CustomerID_Link $($out['CustomerID_Link']) is not an existing customer/contact (see FindCustomer)" } }
  $out
}
function Do-AddSide {
  if (-not $Case) { throw '-Case required' }
  [void](Get-CaseRow $Case); Assert-Allowed $Case
  $new = Parse-SideFields (Get-CaseFieldsInput) -Create
  if (-not $new.Contains('Lname') -and -not $new.Contains('Pname') -and -not $new.Contains('CustomerID_Link')) { throw 'A side needs a name (Pname / Lname) or a linked customer (CustomerID_Link)' }
  if (-not $new.Contains('TypeID')) { $new['TypeID'] = 2; Say '[NOTE] TypeID not given: 2 (צד שני = the opposing side)' }
  Say '[WARN] AddSide writes tblCaseSides (additional sides). The main "צד שכנגד" and "עו"ד שכנגד" fields of the case screen are the columns LeasCustID and OtherLawID: use SetCase for them. The mapping of "צד נוסף" to tblCaseSides is not verified (the table is empty in the database); check it in Legal'
  $mx = 0; foreach ($r in (Q 'SELECT CaseSideID FROM tblCaseSides').Rows) { if ([int]$r.CaseSideID -gt $mx) { $mx = [int]$r.CaseSideID } }
  $row = [ordered]@{ CaseSideID = ($mx + 1); CaseID = [int]$Case }; foreach ($k in $new.Keys) { $row[$k] = $new[$k] }
  [void](Do-Insert 'tblCaseSides' $row)
  $script:Out = @{ sideId = ($mx + 1); caseId = $Case }
}
function Do-SetSide {
  if (-not $Side) { throw '-Side (CaseSideID) required' }
  $cur = (Q "SELECT * FROM tblCaseSides WHERE CaseSideID=$Side").Rows; if ($cur.Count -eq 0) { throw "Side $Side not found" }
  Assert-Allowed ([int]$cur[0].CaseID)
  $new = Parse-SideFields (Get-CaseFieldsInput)
  $set = [ordered]@{}
  foreach ($k in $new.Keys) { $old = Fmt-CustVal $cur[0].$k; $nv = Fmt-CustVal $new[$k]; if ($old -eq $nv) { Say "[SKIP] $k already '$old'"; continue }; $set[$k] = $new[$k]; Say ("[CHANGE] {0}: '{1}' -> '{2}'" -f $k,$old,$nv) }
  if ($set.Count -eq 0) { throw 'Nothing to change: every given value equals the current one' }
  Do-Update 'tblCaseSides' $set 'CaseSideID' $Side
  $script:Out = @{ sideId = $Side; caseId = [int]$cur[0].CaseID }
}
function Get-CaseContacts([int]$caseId) { @((Q "SELECT ccID,ccCaseID,ccCustomerID,ccNotes FROM tblCaseCust WHERE ccCaseID=$caseId ORDER BY ccID").Rows) }
function Do-AddCaseContact {
  if (-not $Case) { throw '-Case required' }; if (-not $CustomerId) { throw '-CustomerId required (the customer/contact to link; create it first with NewCustomer if needed)' }
  [void](Get-CaseRow $Case); Assert-Allowed $Case
  $cu = (Q "SELECT CustomerID,Pname,Lname FROM tblCustomer WHERE CustomerID=$CustomerId").Rows; if ($cu.Count -eq 0) { throw "Customer $CustomerId does not exist (see FindCustomer / NewCustomer)" }
  $dup = @(Get-CaseContacts $Case | Where-Object { [int]$_.ccCustomerID -eq [int]$CustomerId })
  if ($dup.Count -gt 0) { throw "Customer $CustomerId is already linked to case $Case (contact row $($dup[0].ccID)); use SetCaseContact" }
  $mx = 0; foreach ($r in (Q 'SELECT ccID FROM tblCaseCust').Rows) { if ([int]$r.ccID -gt $mx) { $mx = [int]$r.ccID } }
  $row = [ordered]@{ ccID = ($mx + 1); ccCaseID = [int]$Case; ccCustomerID = [int]$CustomerId }
  if ($Text) { if ($Text.Length -gt 255) { throw 'The role note is too long (max 255 characters)' }; $row['ccNotes'] = $Text.Trim() }
  [void](Do-Insert 'tblCaseCust' $row)
  $script:Out = @{ contactId = ($mx + 1); caseId = $Case }
}
function Do-SetCaseContact {
  if (-not $Contact) { throw '-Contact (ccID) required' }
  $cur = (Q "SELECT * FROM tblCaseCust WHERE ccID=$Contact").Rows; if ($cur.Count -eq 0) { throw "Contact row $Contact not found" }
  Assert-Allowed ([int]$cur[0].ccCaseID)
  $set = [ordered]@{}
  if ($CustomerId -and [int]$CustomerId -ne [int]$cur[0].ccCustomerID) {
    if ((Q "SELECT CustomerID FROM tblCustomer WHERE CustomerID=$CustomerId").Rows.Count -eq 0) { throw "Customer $CustomerId does not exist" }
    $set['ccCustomerID'] = [int]$CustomerId; Say "[CHANGE] ccCustomerID: '$($cur[0].ccCustomerID)' -> '$CustomerId'"
  }
  if ($script:BoundParams.ContainsKey('Text')) {
    $old = Fmt-CustVal $cur[0].ccNotes; $nv = "$Text".Trim(); if ($nv.Length -gt 255) { throw 'The role note is too long (max 255 characters)' }
    if ($old -ne $nv) { $set['ccNotes'] = $(if ($nv) { $nv } else { $null }); Say "[CHANGE] ccNotes: '$old' -> '$nv'" } else { Say "[SKIP] ccNotes already '$old'" }
  }
  if ($set.Count -eq 0) { throw 'Nothing to change (give -CustomerId and/or -Text)' }
  Do-Update 'tblCaseCust' $set 'ccID' $Contact
  $script:Out = @{ contactId = $Contact; caseId = [int]$cur[0].ccCaseID }
}
# ---------------- main ----------------
$script:Out = @{}
try {
  if ($env:MASTMD_CONFIG) { Say "[CONFIG] settings file overridden by MASTMD_CONFIG: $($env:MASTMD_CONFIG)" }
  Say ("[MODE] " + $(if ($script:TestMode) { 'TEST MODE ON (TestMode=true): test shortcuts enabled' } else { 'PRODUCTION (TestMode=false): real data only; -Test and -DbOverride are disabled' }))
  # AccEnv: read-only hand-off of the resolved settings to the accounting scripts (database path, user, VAT, backup settings). The password is never printed.
  if ($Action -eq 'AccEnv') { Write-Output ('ACCENV_JSON=' + ([ordered]@{ db = "$($script:DbPath)"; root = "$($script:Root)"; user = "$($script:User)"; vat = [int]$script:Vat; backupDir = (Cfg 'BackupDir' ''); keep = [int]$script:Cfg.BackupsToKeep; testMode = [bool]$script:TestMode } | ConvertTo-Json -Compress)); exit 0 }
  if ($Action -in 'ShowPaths','SetRoot') { Do-Paths; exit 0 }
  if ($Action -eq 'OrganizeCase') {
    # Dry-run = full simulation on a scratch copy of the database (file operations are virtual); apply = the real thing, one backup, one transaction per step.
    if (-not $script:Apply) {
      $script:SimTmp = Join-Path ([IO.Path]::GetTempPath()) ("mastmd-sim-" + [guid]::NewGuid().ToString('N') + '.mdb')
      Copy-Item -LiteralPath $script:DbPath -Destination $script:SimTmp
      $script:DbPath = $script:SimTmp; $script:Sim = $true; $script:Apply = $true
    }
    Open-Db
    Do-OrganizeCase
    $script:Conn.Close(); Remove-SimCopy
    exit 0
  }
  if ($Action -in 'Query','ScanClientFolder','NetDocs') { Open-Db -ReadOnly } else { Open-Db }
  $readOnly = $Action -in 'NetDocs','ListKinds','ListAllKinds','Query','GetCustomer','FindCustomer','Find','Info','ListStatuses','FindStatus','ListStages','ScanClientFolder'
  if ($readOnly) {
    switch ($Action) { 'NetDocs' { Do-NetDocs } 'ScanClientFolder' { Do-ScanClientFolder } 'ListStages' { Do-ListStages } 'ListKinds' { Do-ListKinds } 'ListAllKinds' { Do-ListAllKinds } 'Query' { Do-Query } 'Find' { Do-Find } 'Info' { Do-Info } 'ListStatuses' { Do-ListStatuses } 'FindStatus' { Do-FindStatus } 'GetCustomer' { Do-GetCustomer } 'FindCustomer' { Do-FindCustomer } }
    $script:Conn.Close(); exit 0
  }
  if ($script:Apply) { [void](Backup-Db); $script:Tx = $script:Conn.BeginTransaction() } else { Say '[DRY-RUN] nothing will be written. Add -Apply to execute.' }
  switch ($Action) {
    'AddEvent'    { Do-AddEvent }
    'AddDocument' { Do-AddDocument }
    'Rename'      { Do-Rename }
    'Move'        { Do-MoveDoc }
    'Delete'      { Do-DeleteAct }
    'SetKind'     { Do-SetKind }
    'NewVersion'  { Do-NewVersion }
    'LinkVersion' { Do-LinkVersion }
    'SetCustomer' { Do-SetCustomer }
    'NewCustomer' { Do-NewCustomer }
    'SetCase'     { Do-SetCase }
    'AddSide'     { Do-AddSide }
    'SetSide'     { Do-SetSide }
    'AddCaseContact' { Do-AddCaseContact }
    'SetCaseContact' { Do-SetCaseContact }
    'NewCase'     { Do-NewCase }
    'NewSubfolder' { Do-NewSubfolder }
    'RenameFolder' { Do-RenameFolder }
    'SetStatus'   { Do-SetStatus }
    'CloseCase'   { Do-CloseCase }
    'ReopenCase'  { Do-ReopenCase }
    'AddStatus'   { Do-AddStatus }
    'RemoveStatus' { Do-RemoveStatus }
    'SetStage'    { Do-SetStage }
    'DeleteFlow'  { Do-DeleteFlow }
  }
  if ($script:Apply) {
    $script:Tx.Commit(); $script:Tx = $null
    Log-Run @{ out = $script:Out; args = @{ Case = $Case; Act = $Act; ToCase = $ToCase; Kind = $Kind; Text = $Text; NewText = $NewText } }
    Say '[OK] committed.'
    # verification
    if ($script:Out.actId -and $Action -ne 'Delete') {
      $v = Get-ActRow $script:Out.actId
      $fileInfo = ''
      if ($v.DocPath -isnot [DBNull] -and $v.DocPath) {
        $ok = Test-Path -LiteralPath (Resolve-DocPath $v.DocPath)
        $leaf = [IO.Path]::GetFileNameWithoutExtension($v.DocPath)
        $fileInfo = " | file exists: $ok | name matches ActID+ActTeur: $($leaf -eq ("$($v.ActID)$($v.ActTeur)"))"
      }
      Say ("[VERIFY] act {0} case {1} kind {2} text '{3}'{4}" -f $v.ActID,$v.CaseID,$v.ActKindID,(("$($v.ActTeur)" -replace "\r?\n",' ')),$fileInfo)
    }
    if ($script:Out.caseId) {
      $v = Get-CaseRow $script:Out.caseId
      $cd = Nz $v.CaseCloseDate $null
      Say ("[VERIFY] case {0} | num {1} | name '{2}' | subject '{3}' | sueKind {4} | parent {5} | customer {6} | status '{7}' | close date {8} | stage '{9}'" -f $v.CaseID,(Nz $v.CaseNum ''),(Nz $v.CaseCustName ''),(Nz $v.CaseSubject ''),$v.SueKind,(Nz $v.CaseParentID ''),(Nz $v.CustomerID ''),(Nz $v.CaseStatus ''),$(if ($cd) { ([datetime]$cd).ToString('yyyy-MM-dd') } else { '-' }),(Nz $v.NodeCaption ''))
    }
    if ($Action -eq 'SetCase' -and $script:Out.caseId) {
      $v = Get-CaseRow $script:Out.caseId; $dd = $null
      if ($script:Out.detail.Count -gt 0) { $dd = (Q "SELECT * FROM tblCaseDetail WHERE CaseID=$($script:Out.caseId)").Rows[0] }
      Say ('[VERIFY] case {0} | changed: {1}' -f $v.CaseID,((@($script:Out.changed) | ForEach-Object { $c0 = $_; if (@($script:Out.detail) -contains $c0) { "$c0='$(Fmt-CustVal $dd.$c0)'" } else { "$c0='$(Fmt-CustVal $v.$c0)'" } }) -join '; '))
    }
    if ($Action -in 'AddCaseContact','SetCaseContact' -and $script:Out.contactId) {
      $cv = (Q "SELECT * FROM tblCaseCust WHERE ccID=$($script:Out.contactId)").Rows
      if ($cv.Count) { $cn = (Q "SELECT Pname,Lname FROM tblCustomer WHERE CustomerID=$([int]$cv[0].ccCustomerID)").Rows; Say ('[VERIFY] contact row {0} | case {1} | customer {2} ({3}) | role/notes: {4}' -f $cv[0].ccID,$cv[0].ccCaseID,$cv[0].ccCustomerID,$(if ($cn.Count) { (("$(Nz $cn[0].Lname '') $(Nz $cn[0].Pname '')").Trim()) } else { 'MISSING CUSTOMER' }),(Fmt-CustVal $cv[0].ccNotes)) } else { Say "[VERIFY] contact row $($script:Out.contactId) NOT FOUND" }
    }
    if ($Action -in 'AddSide','SetSide' -and $script:Out.sideId) {
      $sv = (Q "SELECT * FROM tblCaseSides WHERE CaseSideID=$($script:Out.sideId)").Rows
      if ($sv.Count) { Say ('[VERIFY] side {0} | case {1} | type {2} | {3} {4} | customer link {5} | notes {6}' -f $sv[0].CaseSideID,$sv[0].CaseID,$sv[0].TypeID,(Fmt-CustVal $sv[0].Lname),(Fmt-CustVal $sv[0].Pname),(Fmt-CustVal $sv[0].CustomerID_Link),(Fmt-CustVal $sv[0].Notes)) } else { Say "[VERIFY] side $($script:Out.sideId) NOT FOUND" }
    }
    if ($Action -in 'SetCustomer','NewCustomer' -and $script:Out.customerId) {
      $v = Get-CustRow $script:Out.customerId
      Say ('[VERIFY] customer {0} | kind {1} | {2} {3} | changed: {4}' -f $v.CustomerID,$v.CkindID,(Fmt-CustVal $v.Lname),(Fmt-CustVal $v.Pname),(($script:Out.changed | ForEach-Object { "$_='$(Fmt-CustVal $v.$_)'" }) -join '; '))
    }
    if ($Action -eq 'Delete') { $left = (Q "SELECT COUNT(*) AS n FROM tblCaseAct WHERE ActID=$Act").Rows[0].n; Say "[VERIFY] act $Act remaining rows: $left" }
  }
  $script:Conn.Close()
} catch {
  if ($script:Tx) { try { $script:Tx.Rollback() } catch {} }
  if ($script:Apply) { Undo-Files; foreach ($dd in $script:UndoDirs) { Remove-Item -LiteralPath $dd -Force -ErrorAction SilentlyContinue } }
  Write-Output "[ERROR] $($_.Exception.Message)"
  if ($script:Conn) { try { $script:Conn.Close() } catch {} }
  Remove-SimCopy
  exit 1
}

















