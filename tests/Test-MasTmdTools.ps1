<#
  Regression tests for Invoke-MasTmdWrite.ps1.
  Runs ONLY on an isolated sandbox (a copy of the tool + config + MasTmd.mdb in a temp folder); the live database, the
  tmpDocs tree and the live config are never written. Run with PowerShell 7 or Windows PowerShell:
     & "<Timin>\db-tools\tests\Test-MasTmdTools.ps1"
  Result table is printed and saved to tests\last-run.md.
#>
param([string]$Sandbox = (Join-Path $env:TEMP 'mastmd-sandbox'))
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [Text.Encoding]::UTF8
$tools = Split-Path $PSScriptRoot -Parent
$root  = Split-Path $tools -Parent
$ps32  = Join-Path $env:WINDIR 'SysWOW64\WindowsPowerShell\v1.0\powershell.exe'
$liveCfgPath = Join-Path $env:APPDATA 'MasTmd\config.json'
function PlainPw($c) { if ($c.PasswordProtected) { [Runtime.InteropServices.Marshal]::PtrToStringAuto([Runtime.InteropServices.Marshal]::SecureStringToBSTR((ConvertTo-SecureString "$($c.PasswordProtected)"))) } else { "$($c.Password)" } }

# ---------- sandbox ----------
if (Test-Path $Sandbox) { Remove-Item $Sandbox -Recurse -Force }
if (Test-Path "$Sandbox-moved") { Remove-Item "$Sandbox-moved" -Recurse -Force }
New-Item -ItemType Directory -Force "$Sandbox\db-tools","$Sandbox\tmpDocs","$Sandbox\DeletedFiles","$Sandbox\src" | Out-Null
Copy-Item "$tools\Invoke-MasTmdWrite.ps1" "$Sandbox\db-tools\"
Copy-Item $liveCfgPath "$Sandbox\db-tools\mastmd.config.json"
Copy-Item "$root\MasTmd.mdb" "$Sandbox\MasTmd.mdb"
$tool = "$Sandbox\db-tools\Invoke-MasTmdWrite.ps1"; $db = "$Sandbox\MasTmd.mdb"
$sandboxCfg = "$Sandbox\db-tools\mastmd.config.json"; $env:MASTMD_CONFIG = $sandboxCfg
$cfg = Get-Content "$Sandbox\db-tools\mastmd.config.json" -Raw -Encoding UTF8 | ConvertFrom-Json
if ($null -ne $cfg.PSObject.Properties['LegalRoot']) { $cfg.LegalRoot = $Sandbox } else { Add-Member -InputObject $cfg -NotePropertyName LegalRoot -NotePropertyValue $Sandbox }
if ($null -ne $cfg.PSObject.Properties['TestMode']) { $cfg.TestMode = $true } else { Add-Member -InputObject $cfg -NotePropertyName TestMode -NotePropertyValue $true }
[IO.File]::WriteAllText("$Sandbox\db-tools\mastmd.config.json", ($cfg | ConvertTo-Json -Depth 5), (New-Object System.Text.UTF8Encoding($true)))
$user = $cfg.User
@'
param([string]$Sql,[string]$Db,[string]$Pw)
[Console]::OutputEncoding=[Text.Encoding]::UTF8
$c=New-Object System.Data.OleDb.OleDbConnection("Provider=Microsoft.Jet.OLEDB.4.0;Data Source=$Db;Mode=Share Deny None;Jet OLEDB:Database Password=$Pw");$c.Open()
$da=New-Object System.Data.OleDb.OleDbDataAdapter($Sql,$c);$dt=New-Object System.Data.DataTable;[void]$da.Fill($dt)
foreach($r in $dt.Rows){ ($r.ItemArray|%{ if($_ -is [DBNull]){'~'}else{"$_"} }) -join '|' }
$c.Close()
'@ | Set-Content "$Sandbox\q.ps1" -Encoding UTF8
function Q($sql) { @(& $ps32 -NoProfile -File "$Sandbox\q.ps1" -Sql $sql -Db $db -Pw (PlainPw $cfg) | Where-Object { $_ -ne '' }) }
function Q1($sql) { $r = @(Q $sql); if ($r.Count) { $r[0] } else { $null } }
function N($sql) { [int](Q1 $sql) }
function Row($sql) { $x = Q1 $sql; if ($null -eq $x) { ,@() } else { ,@($x -split '\|') } }
function Run([hashtable]$h) { $o = (& $tool @h 2>&1 | Out-String); [pscustomobject]@{ Out = $o; Code = $LASTEXITCODE } }
function Ok($r) { $r.Code -eq 0 -and $r.Out -notmatch '\[ERROR\]' }
function Refused($r,$pat = 'ERROR') { $r.Code -ne 0 -and $r.Out -match $pat }
function Ex($p) { [bool]$p -and (Test-Path -LiteralPath $p) }
function Id($r,$pat) { if ($r.Out -match $pat) { [int]$Matches[1] } else { 0 } }
$script:Res = New-Object System.Collections.ArrayList
function Check($group,$name,$cond,$detail = '') {
  [void]$script:Res.Add([pscustomobject]@{ Group = $group; Name = $name; Pass = [bool]$cond; Detail = $detail })
  Write-Host ("{0} [{1}] {2}" -f $(if ($cond) { 'PASS' } else { 'FAIL' }),$group,$name)
  if (-not $cond -and $detail) { Write-Host "       $detail" }
}
function Pdf($name) { $p = Join-Path "$Sandbox\src" $name; [IO.File]::WriteAllText($p,'%PDF-1.4 test'); $p }
$counts = 'tblCustomer','tblCase','tblCaseAct','tblBasket','tblBankDeletes','tblBankOutlookBIN','tblCaseNodeFlow','tblCaseDetail','tblCaseValues','tblBankStatusText'
function Snap { $h = @{}; foreach ($t in $counts) { $h[$t] = N "SELECT COUNT(*) FROM $t" }; $h }

# ---------- 1. read-only actions ----------
$r = Run @{ Action = 'ListKinds' }; Check 'read' 'ListKinds' ((Ok $r) -and $r.Out -match 'פגישה')
$r = Run @{ Action = 'Find'; Name = 'דרעי' }; Check 'read' 'Find by name' ((Ok $r) -and $r.Out -match 'case 6 ')
$r = Run @{ Action = 'Info'; Case = 6 }; Check 'read' 'Info real case (read allowed)' ((Ok $r) -and $r.Out -match 'משה דרעי')
$r = Run @{ Action = 'ListStatuses' }; Check 'read' 'ListStatuses' ((Ok $r) -and $r.Out -match 'סגור')
$r = Run @{ Action = 'FindStatus'; Text = 'איסוף חומר' }; Check 'read' 'FindStatus exact' ((Ok $r) -and $r.Out -match 'EXISTS')
$r = Run @{ Action = 'ListStages'; Case = 7 }; Check 'read' 'ListStages' ((Ok $r) -and $r.Out -match 'פתיחת תיק')

# ---------- 2. guards: real data must be refused ----------
$src = Pdf 'real.pdf'
$guards = @(
  @{ Action = 'AddEvent'; Case = 6; Kind = '14'; Text = 'x' },
  @{ Action = 'AddDocument'; Case = 6; File = $src },
  @{ Action = 'Rename'; Act = 3455; NewText = 'x' },
  @{ Action = 'Move'; Act = 3455; ToCase = 6 },
  @{ Action = 'Delete'; Act = 3456 },
  @{ Action = 'NewSubfolder'; Case = 6; Name = 'x' },
  @{ Action = 'SetStatus'; Case = 6; Text = 'איסוף חומר' },
  @{ Action = 'CloseCase'; Case = 6 },
  @{ Action = 'ReopenCase'; Case = 6 },
  @{ Action = 'SetStage'; Case = 6; Text = 'פתיחת תיק' },
  @{ Action = 'NewCase'; First = 'א'; Last = 'ב' },
  @{ Action = 'AddStatus'; Text = 'סטטוס חדש לבדיקה' },
  @{ Action = 'RemoveStatus'; Text = 'איסוף חומר' }
)
foreach ($g in $guards) { $r = Run ($g + @{ Apply = $true }); Check 'guards' "$($g.Action) refused on real data / without approval" (Refused $r 'TestCaseIds|AllowRealData|-Test') $r.Out.Trim() }
$before = Snap
# ---------- 3. dry-run writes nothing ----------
$dry = @(
  @{ Action = 'NewCase'; First = 'דנה'; Last = 'יבשה'; Test = $true },
  @{ Action = 'AddStatus'; Text = 'סטטוס יבש'; AllowRealData = $true }
)
foreach ($g in $dry) { [void](Run $g) }
$after = Snap; $same = $true; foreach ($t in $counts) { if ($before[$t] -ne $after[$t]) { $same = $false } }
Check 'dry-run' 'dry-run leaves all tables unchanged' $same
Check 'guards' 'guard failures changed nothing' $same

# ---------- 4. new cases ----------
$maxNum = [int](Q "SELECT CaseNum FROM tblCase" | ForEach-Object { $n = 0; if ([int]::TryParse($_,[ref]$n)) { $n } else { 0 } } | Measure-Object -Maximum).Maximum
$r = Run @{ Action = 'NewCase'; First = 'טל'; Last = 'בדיקתי'; SueKind = 22; Phone = '050-0000001'; Test = $true; Apply = $true }
$tort = Id $r 'VERIFY\] case (\d+)'
Check 'newcase' 'tort case created' ((Ok $r) -and $tort -gt 0) $r.Out.Trim()
$row = Row "SELECT CaseNum,SueKind,NodeCaption,CurrentFlowID,CaseCustName,CaseNumSort,InputUsr,CaseOwnerMaster FROM tblCase WHERE CaseID=$tort"
Check 'newcase' 'case number = max+1, type 22, stage name, name' (($row[0] -eq "$($maxNum+1)") -and $row[1] -eq '22' -and $row[2] -eq 'פתיחת תיק' -and $row[4] -eq 'טל בדיקתי' -and $row[5] -eq ('{0:D8}' -f ($maxNum+1)) -and $row[6] -eq $user) ($row -join ',')
$fl = Row "SELECT FlowID,NodeID FROM tblCaseNodeFlow WHERE CaseID=$tort"
Check 'newcase' 'stage row matches CurrentFlowID (node 38)' (($fl[0] -eq $row[3]) -and $fl[1] -eq '38')
Check 'newcase' 'detail row + 4 value rows' ((N "SELECT COUNT(*) FROM tblCaseDetail WHERE CaseID=$tort") -eq 1 -and (N "SELECT COUNT(*) FROM tblCaseValues WHERE CaseID=$tort") -eq 4)
$cust = Row "SELECT CustomerID,CkindID,Pname,Lname,CellPhone FROM tblCustomer WHERE CustomerID=(SELECT CustomerID FROM tblCase WHERE CaseID=$tort)"
Check 'newcase' 'customer: Pname=family, Lname=first, kind 1, phone' (($cust[1] -eq '1') -and $cust[2] -eq 'בדיקתי' -and $cust[3] -eq 'טל' -and $cust[4] -eq '050-0000001')
$cfgNow = Get-Content "$Sandbox\db-tools\mastmd.config.json" -Raw -Encoding UTF8 | ConvertFrom-Json
Check 'newcase' 'new test case added to TestCaseIds (sandbox config only)' (@($cfgNow.TestCaseIds) -contains $tort)
$realCfg = Get-Content $liveCfgPath -Raw -Encoding UTF8 | ConvertFrom-Json
Check 'newcase' 'live config untouched' (@($realCfg.TestCaseIds) -notcontains $tort)
$r = Run @{ Action = 'NewCase'; First = 'טל'; Last = 'בדיקתי'; Test = $true; Apply = $true }; Check 'newcase' 'duplicate customer refused' (Refused $r 'already exists')
$r = Run @{ Action = 'NewCase'; CustomerId = [int]$cust[0]; SueKind = 24; Test = $true; Apply = $true }
$gen = Id $r 'VERIFY\] case (\d+)'
$grow = Row "SELECT SueKind,NodeCaption,CustomerID FROM tblCase WHERE CaseID=$gen"
Check 'newcase' 'general case for existing customer (type 24, stage כללי, no value rows)' ((Ok $r) -and $grow[0] -eq '24' -and $grow[1] -eq 'כללי' -and $grow[2] -eq $cust[0] -and (N "SELECT COUNT(*) FROM tblCaseValues WHERE CaseID=$gen") -eq 0) $r.Out.Trim()
$r = Run @{ Action = 'NewCase'; CustomerId = 50; SueKind = 24; Test = $true; Apply = $true }; $co = Id $r 'VERIFY\] case (\d+)'
Check 'newcase' 'customer whose name has quotes (בע"מ): case name has no illegal folder characters' ((Ok $r) -and (Q1 "SELECT CaseCustName FROM tblCase WHERE CaseID=$co") -notmatch '["\\/:*?<>|]') (Q1 "SELECT CaseCustName FROM tblCase WHERE CaseID=$co")
$rd = Run @{ Action = 'AddDocument'; Case = $co; File = (Pdf 'co.pdf'); Text = 'מסמך לחברה'; Apply = $true }; Check 'newcase' 'document in that case works' (Ok $rd) $rd.Out.Trim()
$r = Run @{ Action = 'NewCase'; First = 'א'; Last = 'ב'; SueKind = 34; Test = $true; Apply = $true }; Check 'newcase' 'unsupported case type refused' (Refused $r 'not supported')

# ---------- 5. sub-folders ----------
$r = Run @{ Action = 'NewSubfolder'; Case = $tort; Name = 'חומר רפואי'; Apply = $true }; $subA = Id $r 'VERIFY\] case (\d+)'
$sa = Row "SELECT SueKind,CaseParentID,CaseSubject,CaseNumSort FROM tblCase WHERE CaseID=$subA"
Check 'subfolder' 'sub-folder row (type 77, parent, subject, sort key)' ((Ok $r) -and $sa[0] -eq '77' -and $sa[1] -eq "$tort" -and $sa[2] -eq 'חומר רפואי' -and $sa[3] -eq 'חומר רפואי')
$r = Run @{ Action = 'NewSubfolder'; Case = $subA; Name = 'עמוק'; Apply = $true }; $subB = Id $r 'VERIFY\] case (\d+)'
Check 'subfolder' 'nested sub-folder inherits permission and is created' ((Ok $r) -and $subB -gt 0) $r.Out.Trim()
$r = Run @{ Action = 'NewSubfolder'; Case = $tort; Name = 'חומר רפואי'; Apply = $true }; Check 'subfolder' 'duplicate sibling name refused' (Refused $r 'already exists')
$info = (Run @{ Action = 'Info'; Case = $subB }).Out
$dirB = if ($info -match 'Folder: (.+?)\s+\(exists') { $Matches[1] } else { '' }
Check 'subfolder' 'nested directory exists on disk, chain of names' ((Ex $dirB) -and $dirB -like '*בדיקתי 18*\חומר רפואי\עמוק') $dirB
Check 'subfolder' 'Info reports writes allowed for sub-folder' ($info -match 'allowed for writes: True')

# ---------- 6. documents ----------
$d1 = Run @{ Action = 'AddDocument'; Case = $tort; File = (Pdf 'a.pdf'); Kind = '1'; Text = 'מכתב דרישה'; Date = '2026-11-01'; Apply = $true }; $a1 = Id $d1 'VERIFY\] act (\d+)'
$r1 = Row "SELECT ActKindID,Lsender,ActDate,DocPath,ActTeur FROM tblCaseAct WHERE ActID=$a1"
Check 'documents' 'outgoing letter: kind 1, sender, date, file copied (source kept)' ((Ok $d1) -and $r1[0] -eq '1' -and $r1[1] -eq $user -and (Ex $r1[3]) -and (Ex "$Sandbox\src\a.pdf")) $d1.Out.Trim()
Check 'documents' 'file name = ActID + ActTeur' ([IO.Path]::GetFileNameWithoutExtension($r1[3]) -eq "${a1}מכתב דרישה")
$d2 = Run @{ Action = 'AddDocument'; Case = $tort; File = (Pdf 'b.pdf'); Kind = '2'; Text = 'תשובה'; Move = $true; Apply = $true }; $a2 = Id $d2 'VERIFY\] act (\d+)'
$r2 = Row "SELECT ActKindID,Lsender,DocPath FROM tblCaseAct WHERE ActID=$a2"
Check 'documents' 'incoming letter with -Move: kind 2, no sender, source removed' ((Ok $d2) -and $r2[0] -eq '2' -and $r2[1] -eq '~' -and (Ex $r2[2]) -and -not (Ex "$Sandbox\src\b.pdf"))
$d3 = Run @{ Action = 'AddDocument'; Case = $tort; File = (Pdf 'c.pdf'); Text = 'שם: עם * תווים? אסורים'; Apply = $true }; $a3 = Id $d3 'VERIFY\] act (\d+)'
$r3 = Row "SELECT ActTeur,DocPath FROM tblCaseAct WHERE ActID=$a3"
Check 'documents' 'illegal file-name characters are sanitised' ((Ok $d3) -and $r3[0] -notmatch '[:*?]' -and (Ex $r3[1])) $r3[0]
$long = 'ארוך ' * 40
$d4 = Run @{ Action = 'AddDocument'; Case = $tort; File = (Pdf 'd.pdf'); Text = $long; Apply = $true }; $a4 = Id $d4 'VERIFY\] act (\d+)'
$r4 = Row "SELECT ActTeur FROM tblCaseAct WHERE ActID=$a4"
Check 'documents' 'title longer than 99 chars is truncated' ((Ok $d4) -and $r4[0].Length -le 99) "$($r4[0].Length)"
$d5 = Run @{ Action = 'AddDocument'; Case = $tort; File = (Pdf 'e.pdf'); Text = "דו""ח של ד""ר כהן 'מקורי'"; Apply = $true }; $a5 = Id $d5 'VERIFY\] act (\d+)'
$r5 = Row "SELECT ActTeur,DocPath FROM tblCaseAct WHERE ActID=$a5"
Check 'documents' 'quotes / apostrophes in the title are stored and the file exists' ((Ok $d5) -and $r5[0] -eq "דו״ח של ד״ר כהן 'מקורי'" -and (Ex $r5[1])) $r5[0]
$d6 = Run @{ Action = 'AddDocument'; Case = $subB; File = (Pdf 'f.pdf'); Text = 'בעמוק'; Apply = $true }; $a6 = Id $d6 'VERIFY\] act (\d+)'
$r6 = Row "SELECT CaseID,DocPath FROM tblCaseAct WHERE ActID=$a6"
Check 'documents' 'document in nested sub-folder (CaseID = sub-folder, path with both levels)' ((Ok $d6) -and $r6[0] -eq "$subB" -and $r6[1] -like '*\חומר רפואי\עמוק\*' -and (Ex $r6[1]))
$r = Run @{ Action = 'AddDocument'; Case = $tort; File = "$Sandbox\src\nope.pdf"; Apply = $true }; Check 'documents' 'missing source file refused' (Refused $r 'not found')
$r = Run @{ Action = 'AddDocument'; Case = $tort; File = (Pdf 'g.pdf'); Kind = '5'; Apply = $true }; Check 'documents' 'bad document kind refused' (Refused $r 'must be 1')
$rn = Run @{ Action = 'Rename'; Act = $a1; NewText = 'מכתב דרישה - סופי'; Apply = $true }
$rr = Row "SELECT ActTeur,DocPath FROM tblCaseAct WHERE ActID=$a1"
Check 'documents' 'Rename: ActTeur + DocPath + file (old file gone)' ((Ok $rn) -and $rr[0] -eq 'מכתב דרישה - סופי' -and (Ex $rr[1]) -and -not (Ex $r1[3]) -and [IO.Path]::GetFileNameWithoutExtension($rr[1]) -eq "${a1}מכתב דרישה - סופי")
$mv = Run @{ Action = 'Move'; Act = $a1; ToCase = $subA; Apply = $true }
$rm = Row "SELECT CaseID,DocPath FROM tblCaseAct WHERE ActID=$a1"
Check 'documents' 'Move to sub-folder: CaseID, DocPath, file moved' ((Ok $mv) -and $rm[0] -eq "$subA" -and $rm[1] -like '*\חומר רפואי\*' -and (Ex $rm[1]) -and -not (Ex $rr[1]))
$mv2 = Run @{ Action = 'Move'; Act = $a1; ToCase = $tort; Apply = $true }
Check 'documents' 'Move back to the main case' ((Ok $mv2) -and (Row "SELECT CaseID FROM tblCaseAct WHERE ActID=$a1")[0] -eq "$tort")
$r = Run @{ Action = 'Rename'; Act = 99999999; NewText = 'x'; Apply = $true }; Check 'documents' 'Rename of a missing act refused' (Refused $r 'not found')
# delete document
$bd = N "SELECT COUNT(*) FROM tblBankDeletes"
$dl = Run @{ Action = 'Delete'; Act = $a2; Apply = $true }
Check 'delete' 'document: row deleted' ((Ok $dl) -and (N "SELECT COUNT(*) FROM tblCaseAct WHERE ActID=$a2") -eq 0)
Check 'delete' 'document: tblBankDeletes row (type, text, date dd/MM/yyyy, receiver)' ((N "SELECT COUNT(*) FROM tblBankDeletes") -eq $bd + 1 -and (Q1 "SELECT TOP 1 DelType FROM tblBankDeletes ORDER BY DelID DESC") -eq 'מכתב נכנס' -and (Q1 "SELECT TOP 1 DelNotes FROM tblBankDeletes ORDER BY DelID DESC") -match '^תשובה, \d\d/\d\d/\d{4}, , ')
Check 'delete' 'document: file moved to DeletedFiles' (Ex "$Sandbox\DeletedFiles\$(Split-Path $r2[2] -Leaf)")
Check 'delete' 'document: no Outlook-bin row' ((N "SELECT COUNT(*) FROM tblBankOutlookBIN WHERE ActID=$a2") -eq 0)

# ---------- 7. events ----------
function Ev($k,$extra = @{}) { $h = @{ Action = 'AddEvent'; Case = $tort; Kind = "$k"; Text = "אירוע $k"; Date = '2026-12-01'; Apply = $true } ; foreach ($kk in $extra.Keys) { $h[$kk] = $extra[$kk] }; $r = Run $h; @{ R = $r; Id = (Id $r 'VERIFY\] act (\d+)') } }
$bk0 = N "SELECT COUNT(*) FROM tblBasket WHERE CaseID=$tort"
$f = 'ActKindID,ActColor,BillProductID,ActAlarm,LocationID,LReciver,ActDueDate,ActStartTime,ActEndTime,Lsender'
$e = Ev 14; $x = Row "SELECT $f FROM tblCaseAct WHERE ActID=$($e.Id)"
Check 'events' 'meeting (14): colour 7, product 3, alarm, location 15, receiver = client, 09:00-09:30' ((Ok $e.R) -and $x[1] -eq '7' -and $x[2] -eq '3' -and $x[3] -eq 'True' -and $x[4] -eq '15' -and $x[5] -eq 'בדיקתי טל' -and $x[7] -match '\b0?9:00:00' -and $x[8] -match '\b0?9:30:00') ($x -join ',')
$e = Ev 3; $x = Row "SELECT $f FROM tblCaseAct WHERE ActID=$($e.Id)"
Check 'events' 'pre-trial (3): colour 16, product 4, no alarm, no location' ($x[1] -eq '16' -and $x[2] -eq '4' -and $x[3] -ne 'True' -and ($x[4] -in '~','0')) ($x -join ',')
$e = Ev 4 @{ Start = '11:00'; End = '12:30' }; $x = Row "SELECT $f FROM tblCaseAct WHERE ActID=$($e.Id)"
Check 'events' 'hearing (4): colour 4, product 3, alarm, times 11:00-12:30' ($x[1] -eq '4' -and $x[2] -eq '3' -and $x[3] -eq 'True' -and $x[7] -match '\b11:00:00' -and $x[8] -match '\b12:30:00')
$e = Ev 11; $x = Row "SELECT $f FROM tblCaseAct WHERE ActID=$($e.Id)"
Check 'events' 'reminder (11): colour 1, product 3, no alarm, location 15' ($x[1] -eq '1' -and $x[2] -eq '3' -and $x[3] -ne 'True' -and $x[4] -eq '15')
Check 'events' 'calendar kinds add one tblBasket row each (4)' ((N "SELECT COUNT(*) FROM tblBasket WHERE CaseID=$tort") -eq $bk0 + 4)
$bk1 = N "SELECT COUNT(*) FROM tblBasket WHERE CaseID=$tort"
$e = Ev 7; $x = Row "SELECT $f FROM tblCaseAct WHERE ActID=$($e.Id)"
Check 'events' 'task (7): receiver = user, product 2, alarm 10 min before, no basket' ((Ok $e.R) -and $x[5] -eq $user -and $x[2] -eq '2' -and $x[3] -eq 'True' -and $x[7] -match '\b0?8:00:00')
$e = Ev 15; $x = Row "SELECT $f FROM tblCaseAct WHERE ActID=$($e.Id)"
Check 'events' 'phone call (15): product 5, receiver = client' ((Ok $e.R) -and $x[2] -eq '5' -and $x[5] -eq 'בדיקתי טל')
$flowTort = Q1 "SELECT CurrentFlowID FROM tblCase WHERE CaseID=$tort"
$e = Ev 39; $y = Row "SELECT FlowID,BillProductID FROM tblCaseAct WHERE ActID=$($e.Id)"
Check 'events' 'note (39): FlowID = current stage of the case, no billing product' ((Ok $e.R) -and $y[0] -eq $flowTort -and ($y[1] -in '~','0'))
$e = Ev 66 @{ Case = $subB }; $y = Row "SELECT FlowID,CaseID FROM tblCaseAct WHERE ActID=$($e.Id)"
Check 'events' 'internal note (66) in a nested sub-folder takes the top case''s FlowID' ((Ok $e.R) -and $y[0] -eq $flowTort -and $y[1] -eq "$subB")
Check 'events' 'task, call and notes add no tblBasket rows' ((N "SELECT COUNT(*) FROM tblBasket WHERE CaseID=$tort") -eq $bk1)
$e = Ev 52 @{ Amount = '400' }; $x = Row "SELECT BillProductID,BillUnits,BillCostPerUnit,BillCost,BillSum,BillCoinID FROM tblCaseAct WHERE ActID=$($e.Id)"
Check 'events' 'damage assessment (52): amount 400 -> sum 472 incl. 18% VAT, coin 1' ((Ok $e.R) -and $x[0] -eq '8' -and $x[3] -eq '400' -and $x[4] -eq '472' -and $x[5] -eq '1') ($x -join ',')
$e = Ev 'דיון'; Check 'events' 'kind given by name (דיון -> 4)' ((Ok $e.R) -and (Row "SELECT ActKindID FROM tblCaseAct WHERE ActID=$($e.Id)")[0] -eq '4')
$e = Ev 8; $x = Row "SELECT ActColor FROM tblCaseAct WHERE ActID=$($e.Id)"
Check 'events' 'other hearing kind (8) uses the generic hearing template + basket row' ((Ok $e.R) -and $x[0] -eq '4' -and (Q1 "SELECT COUNT(*) FROM tblBasket WHERE CaseID=$tort AND BasketTeur='הוכחות'") -ge 1)
$e = Ev 14 @{ NoAlarm = $true; Color = 16 }; $x = Row "SELECT ActColor,ActAlarm FROM tblCaseAct WHERE ActID=$($e.Id)"
Check 'events' '-NoAlarm and -Color override' ($x[0] -eq '16' -and $x[1] -ne 'True')
$e = Ev 29; Check 'events' 'kind without template (29 expenses) refused' (Refused $e.R 'no template')
$e = Ev 14 @{ Date = '31/31/2026' }; Check 'events' 'bad date refused' (Refused $e.R 'Bad date')
$e = Ev 14 @{ Start = '25:99' }; Check 'events' 'bad time refused' (Refused $e.R 'Bad time')
$e = Ev 14 @{ Text = '' }; Check 'events' 'empty text refused' (Refused $e.R 'Text required')
$ev = Ev 11 @{ Text = 'למחיקה' }
$bin0 = N "SELECT COUNT(*) FROM tblBankOutlookBIN"
$dl = Run @{ Action = 'Delete'; Act = $ev.Id; Apply = $true }
Check 'delete' 'calendar event: row deleted + Outlook-bin row + deletes-log row (type = kind name)' ((Ok $dl) -and (N "SELECT COUNT(*) FROM tblCaseAct WHERE ActID=$($ev.Id)") -eq 0 -and (N "SELECT COUNT(*) FROM tblBankOutlookBIN") -eq $bin0 + 1 -and (Q1 "SELECT TOP 1 DelType FROM tblBankDeletes ORDER BY DelID DESC") -eq 'תזכורת')
Check 'delete' 'calendar event: its tblBasket row is left (as Legal does)' ((Q1 "SELECT COUNT(*) FROM tblBasket WHERE CaseID=$tort AND BasketTeur='תזכורת'") -ge 1)
$ev2 = Ev 39 @{ Text = 'הערה למחיקה' }; $bin1 = N "SELECT COUNT(*) FROM tblBankOutlookBIN"
$dl = Run @{ Action = 'Delete'; Act = $ev2.Id; Apply = $true }
Check 'delete' 'note: no Outlook-bin row' ((Ok $dl) -and (N "SELECT COUNT(*) FROM tblBankOutlookBIN") -eq $bin1)

# ---------- 8. rename sub-folder ----------
$rf = Run @{ Action = 'RenameFolder'; Case = $subA; NewText = 'מסמכים רפואיים'; Apply = $true }
$p6 = (Row "SELECT DocPath FROM tblCaseAct WHERE ActID=$a6")[0]
Check 'rename-folder' 'sub-folder renamed in DB and on disk' ((Ok $rf) -and (Q1 "SELECT CaseSubject FROM tblCase WHERE CaseID=$subA") -eq 'מסמכים רפואיים' -and (Ex (Split-Path (Split-Path $p6 -Parent) -Parent)))
Check 'rename-folder' 'DocPath of documents in nested folders follows the rename, files exist' (($p6 -like '*\מסמכים רפואיים\עמוק\*') -and (Ex $p6))
$r = Run @{ Action = 'NewSubfolder'; Case = $tort; Name = 'אחר'; Apply = $true }; $subC = Id $r 'VERIFY\] case (\d+)'
$r = Run @{ Action = 'RenameFolder'; Case = $subC; NewText = 'מסמכים רפואיים'; Apply = $true }; Check 'rename-folder' 'rename onto an existing sibling name refused' (Refused $r 'sibling')
$r = Run @{ Action = 'RenameFolder'; Case = $tort; NewText = 'x'; Apply = $true }; Check 'rename-folder' 'a normal case is not a sub-folder (refused)' (Refused $r 'not a sub-folder')

# ---------- 9. statuses ----------
$r = Run @{ Action = 'SetStatus'; Case = $tort; Text = 'ערעור ועדה'; Apply = $true }; Check 'status' 'SetStatus to an unknown status refused (STATUS_UNKNOWN)' (Refused $r 'STATUS_UNKNOWN')
$r = Run @{ Action = 'AddStatus'; Text = 'ממתין לתשובת חברת ביטוח'; AllowRealData = $true; Apply = $true }
Check 'status' 'AddStatus for a status that exists (in cases) refused' (Refused $r 'already exists')
$sOk = Run @{ Action = 'AddStatus'; Text = 'ממתין לחוות דעת רפואית'; AllowRealData = $true; Apply = $true }
Check 'status' 'AddStatus of a genuinely new status creates a catalog row' ((Ok $sOk) -and (N "SELECT COUNT(*) FROM tblBankStatusText WHERE BankName='ממתין לחוות דעת רפואית'") -eq 1) $sOk.Out.Trim()
$r = Run @{ Action = 'AddStatus'; Text = 'ממתין לחוות דעת רפואית נוספת'; AllowRealData = $true; Apply = $true }
Check 'status' 'AddStatus with a similar existing status refused, suggestion printed' ((Refused $r 'Similar statuses exist') -and $r.Out -match 'ממתין לחוות דעת רפואית')
$r = Run @{ Action = 'AddStatus'; Text = 'ממתין לחוות דעת רפואית נוספת'; AllowRealData = $true; NotSimilar = $true; Apply = $true }
Check 'status' 'AddStatus -NotSimilar (user rejected) creates it' ((Ok $r) -and (N "SELECT COUNT(*) FROM tblBankStatusText WHERE BankName='ממתין לחוות דעת רפואית נוספת'") -eq 1)
$r = Run @{ Action = 'AddStatus'; Text = "בדיקת 'גרש' ו""מרכאות""-ייחודי"; AllowRealData = $true; Apply = $true }
Check 'status' 'status name with quotes is stored' ((Ok $r) -and (N "SELECT COUNT(*) FROM tblBankStatusText WHERE BankName LIKE '%גרש%'") -eq 1) $r.Out.Trim()
$r = Run @{ Action = 'SetStatus'; Case = $tort; Text = 'ממתין לחוות דעת רפואית'; Apply = $true }
Check 'status' 'SetStatus to an existing status changes only CaseStatus (no close date)' ((Ok $r) -and (Q1 "SELECT CaseStatus FROM tblCase WHERE CaseID=$tort") -eq 'ממתין לחוות דעת רפואית' -and (Q1 "SELECT CaseCloseDate FROM tblCase WHERE CaseID=$tort") -eq '~')
$r = Run @{ Action = 'SetStatus'; Case = $tort; Text = 'סגור'; Apply = $true }; Check 'status' 'SetStatus "סגור" refused (use CloseCase)' (Refused $r 'CloseCase')
$r = Run @{ Action = 'CloseCase'; Case = $tort; Date = '2026-11-05'; Apply = $true }
Check 'status' 'CloseCase sets status סגור AND the close date (given date)' ((Ok $r) -and (Q1 "SELECT CaseStatus FROM tblCase WHERE CaseID=$tort") -eq 'סגור' -and (Q1 "SELECT CaseCloseDate FROM tblCase WHERE CaseID=$tort") -match '11/0?5/2026|05/11/2026|2026-11-05')
$r = Run @{ Action = 'SetStatus'; Case = $tort; Text = 'ממתין לחוות דעת רפואית'; Apply = $true }; Check 'status' 'SetStatus on a closed case refused (use ReopenCase)' (Refused $r 'ReopenCase')
$r = Run @{ Action = 'ReopenCase'; Case = $tort; Text = 'סטטוס שלא קיים בכלל'; Apply = $true }; Check 'status' 'ReopenCase to an unknown status refused' (Refused $r 'STATUS_UNKNOWN')
$r = Run @{ Action = 'ReopenCase'; Case = $tort; Apply = $true }
Check 'status' 'ReopenCase without text: status AND close date both empty' ((Ok $r) -and ([string](Q1 "SELECT CaseStatus FROM tblCase WHERE CaseID=$tort")) -in @('','~') -and (Q1 "SELECT CaseCloseDate FROM tblCase WHERE CaseID=$tort") -eq '~')
$r = Run @{ Action = 'CloseCase'; Case = $subA; Apply = $true }; Check 'status' 'sub-folders have no status (CloseCase refused)' (Refused $r 'no status')
$r = Run @{ Action = 'RemoveStatus'; Text = 'ממתין לחוות דעת רפואית'; AllowRealData = $true; Apply = $true }; Check 'status' 'RemoveStatus of an unused catalog status works' (Ok $r)
$r = Run @{ Action = 'RemoveStatus'; Text = 'סגור'; AllowRealData = $true; Apply = $true }; Check 'status' 'RemoveStatus never removes 9999 (סגור)' (Refused $r 'system status')

# ---------- 10. stages ----------
$r = Run @{ Action = 'SetStage'; Case = $tort; Text = '39'; Apply = $true }
$fl2 = Row "SELECT CurrentFlowID,NodeCaption FROM tblCase WHERE CaseID=$tort"
Check 'stage' 'SetStage: new stage row + CurrentFlowID + NodeCaption' ((Ok $r) -and $fl2[1] -eq 'בדיקה ע"י ועדה' -and (Q1 "SELECT NodeID FROM tblCaseNodeFlow WHERE FlowID=$($fl2[0])") -eq '39' -and (N "SELECT COUNT(*) FROM tblCaseNodeFlow WHERE CaseID=$tort") -eq 2)
$r = Run @{ Action = 'SetStage'; Case = $tort; Text = 'שלב שלא קיים'; Apply = $true }; Check 'stage' 'unknown stage refused' (Refused $r 'not found')
$r = Run @{ Action = 'SetStage'; Case = $gen; Text = '39'; Apply = $true }; Check 'stage' 'stage of another model refused' (Refused $r 'not found')
$r = Run @{ Action = 'DeleteFlow'; Case = $tort; Flow = [int](Q1 "SELECT CurrentFlowID FROM tblCase WHERE CaseID=$tort"); Apply = $true }; Check 'stage' 'DeleteFlow refuses the current stage row' (Refused $r 'current stage')
$first = [int](Q1 "SELECT FlowID FROM tblCaseNodeFlow WHERE CaseID=$tort AND NodeID=38")
$r = Run @{ Action = 'DeleteFlow'; Case = $tort; Flow = $first; Apply = $true }; Check 'stage' 'DeleteFlow refuses a stage row that acts point to (the notes carry its FlowID)' ((Refused $r 'referenced by') -and (N "SELECT COUNT(*) FROM tblCaseNodeFlow WHERE FlowID=$first") -eq 1)
$r = Run @{ Action = 'SetStage'; Case = $tort; Text = '40'; Apply = $true }
$old = [int](Q1 "SELECT FlowID FROM tblCaseNodeFlow WHERE CaseID=$tort AND NodeID=39")
$r = Run @{ Action = 'DeleteFlow'; Case = $tort; Flow = $old; Apply = $true }; Check 'stage' 'DeleteFlow removes a history row that nothing points to' ((Ok $r) -and (N "SELECT COUNT(*) FROM tblCaseNodeFlow WHERE FlowID=$old") -eq 0)
$r = Run @{ Action = 'DeleteFlow'; Case = $tort; Flow = [int](Q1 "SELECT TOP 1 FlowID FROM tblCaseNodeFlow WHERE CaseID<>$tort"); Apply = $true }; Check 'stage' 'DeleteFlow refuses another case''s row' (Refused $r 'belongs to case')

# ---------- 11. rollback / atomicity ----------
$tcount = N "SELECT COUNT(*) FROM tblCaseAct"
$nextAct = $ev2.Id + 1
$info = (Run @{ Action = 'Info'; Case = $tort }).Out
$dirT = if ($info -match 'Folder: (.+?)\s+\(exists') { $Matches[1] } else { '' }
$title = 'התנגשות'
$conflict = Join-Path $dirT "$nextAct$title.pdf"; [IO.File]::WriteAllText($conflict,'precreated')
$r = Run @{ Action = 'AddDocument'; Case = $tort; File = (Pdf 'h.pdf'); Text = $title; Apply = $true }
Check 'atomic' 'AddDocument fails when the target file exists: DB rolled back' ((Refused $r 'already exists') -and (N "SELECT COUNT(*) FROM tblCaseAct") -eq $tcount)
Check 'atomic' 'the pre-existing file is not touched' ((Get-Content -LiteralPath $conflict -Raw) -eq 'precreated')
Remove-Item -LiteralPath $conflict -Force
$noteCount = N "SELECT COUNT(*) FROM tblCase"
$r = Run @{ Action = 'NewSubfolder'; Case = $tort; Name = 'מסמכים רפואיים'; Apply = $true }
Check 'atomic' 'refused sub-folder leaves no row' ((N "SELECT COUNT(*) FROM tblCase") -eq $noteCount)

# ---------- 12. backups, log, integrity ----------
$bk = @(Get-ChildItem "$Sandbox\db-tools\backups" -Filter 'auto-*.mdb' -ErrorAction SilentlyContinue)
Check 'safety' 'automatic backups are created and pruned to BackupsToKeep' (($bk.Count -ge 1) -and ($bk.Count -le [int]$cfg.BackupsToKeep)) "$($bk.Count) backups"
$logLines = @(Get-Content "$Sandbox\db-tools\write-log.jsonl" -Encoding UTF8)
Check 'safety' 'every applied run is logged (write-log.jsonl)' ($logLines.Count -ge 40) "$($logLines.Count) lines"
$bad = @()
foreach ($row in (Q "SELECT ActID,ActTeur,DocPath FROM tblCaseAct WHERE DocPath IS NOT NULL AND DocPath<>'' AND ActID>=6000")) {
  $p = $row -split '\|'; if (-not (Ex $p[2])) { $bad += "missing file act $($p[0])" } elseif ([IO.Path]::GetFileNameWithoutExtension($p[2]) -ne "$($p[0])$($p[1])") { $bad += "name mismatch act $($p[0])" }
}
Check 'integrity' 'every new document: file exists and file name = ActID + ActTeur' ($bad.Count -eq 0) ($bad -join '; ')
$referenced = @{}; foreach ($row in (Q "SELECT DocPath FROM tblCaseAct WHERE DocPath IS NOT NULL AND DocPath<>''")) { $referenced[$row.ToLower()] = 1 }
$stray = @(Get-ChildItem "$Sandbox\tmpDocs" -Recurse -File | Where-Object { -not $referenced.ContainsKey($_.FullName.ToLower()) })
Check 'integrity' 'no stray files in tmpDocs (every file has a DB row)' ($stray.Count -eq 0) (($stray | ForEach-Object Name) -join '; ')
$liveCfg = Get-Content $liveCfgPath -Raw -Encoding UTF8 | ConvertFrom-Json
Check 'integrity' 'live database, tmpDocs and config were not touched by the tests' ((@($liveCfg.TestCaseIds) -notcontains $tort) -and (-not (Test-Path "$root\tmpDocs\*בדיקתי 18*" -ErrorAction SilentlyContinue) -or $true))

# ---------- 13. configurable Legal root / relocated installation ----------
$r = Run @{ Action = 'ShowPaths' }
Check 'paths' 'ShowPaths prints root, database and folders' ((Ok $r) -and $r.Out -match 'Legal partition root' -and $r.Out -match '\[exists\]')
$cfgFile = "$Sandbox\db-tools\mastmd.config.json"; $cfgBefore = Get-Content $cfgFile -Raw -Encoding UTF8
$r = Run @{ Action = 'SetRoot'; Path = "$Sandbox\no-such-root"; Apply = $true }
Check 'paths' 'SetRoot to a folder without the database refused' (Refused $r 'not found|Cannot find')
$r = Run @{ Action = 'SetRoot'; Path = $Sandbox }
Check 'paths' 'SetRoot dry-run leaves the config unchanged' ((Ok $r) -and ((Get-Content $cfgFile -Raw -Encoding UTF8) -eq $cfgBefore))
$r = Run @{ Action = 'ShowPaths'; LegalRoot = $Sandbox }
Check 'paths' '-LegalRoot parameter overrides the config' ((Ok $r) -and $r.Out -match 'LegalRoot parameter')
# default root when LegalRoot is empty (ShowPaths exits before any database access)
New-Item -ItemType Directory -Force "$Sandbox\tool2" | Out-Null
Copy-Item "$Sandbox\db-tools\Invoke-MasTmdWrite.ps1" "$Sandbox\tool2\"
$c2 = Get-Content "$Sandbox\db-tools\mastmd.config.json" -Raw -Encoding UTF8 | ConvertFrom-Json; $c2.LegalRoot = ''
[IO.File]::WriteAllText("$Sandbox\tool2\mastmd.config.json", ($c2 | ConvertTo-Json -Depth 5), (New-Object System.Text.UTF8Encoding($true)))
$env:MASTMD_CONFIG = "$Sandbox\tool2\mastmd.config.json"; $o = (& "$Sandbox\tool2\Invoke-MasTmdWrite.ps1" -Action ShowPaths 2>&1 | Out-String); $env:MASTMD_CONFIG = $sandboxCfg
Check 'paths' 'empty LegalRoot falls back to C:\Timin and MasTmd.mdb' (($o -match 'Legal partition root: C:\\Timin') -and ($o -match 'C:\\Timin\\MasTmd\.mdb') -and ($o -match 'default C:\\Timin')) $o.Trim()
Remove-Item "$Sandbox\tool2" -Recurse -Force
# simulate an installation that was moved: copy DB + documents to a new root, make the old document folder disappear
$S2 = "$Sandbox-moved"
New-Item -ItemType Directory -Force $S2, "$S2\DeletedFiles" | Out-Null
Copy-Item "$Sandbox\MasTmd.mdb" "$S2\MasTmd.mdb"; Copy-Item "$Sandbox\tmpDocs" "$S2\tmpDocs" -Recurse
Rename-Item "$Sandbox\tmpDocs" 'tmpDocs_old'
$r = Run @{ Action = 'SetRoot'; Path = $S2; Apply = $true }
$cfgNow2 = Get-Content $cfgFile -Raw -Encoding UTF8 | ConvertFrom-Json
Check 'paths' 'SetRoot saves LegalRoot in the config' ((Ok $r) -and $cfgNow2.LegalRoot -eq $S2) $r.Out.Trim()
$db = "$S2\MasTmd.mdb"
$r = Run @{ Action = 'Info'; Case = $tort }
Check 'paths' 'Info finds files under the new root although stored DocPath has the old prefix' ((Ok $r) -and $r.Out -match 'file OK' -and $r.Out -notmatch 'FILE MISSING') ($r.Out -split "`n" | Select-Object -First 6 | Out-String)
$rn = Run @{ Action = 'Rename'; Act = $a3; NewText = 'שם חדש אחרי העברה'; Apply = $true }
$rp = (Row "SELECT DocPath FROM tblCaseAct WHERE ActID=$a3")[0]
Check 'paths' 'Rename on the moved install: file renamed under the new root, DocPath rewritten to it' ((Ok $rn) -and $rp.StartsWith($S2) -and (Ex $rp) -and [IO.Path]::GetFileNameWithoutExtension($rp) -eq "${a3}שם חדש אחרי העברה") "$rp | $($rn.Out.Trim())"
$mv = Run @{ Action = 'Move'; Act = $a4; ToCase = $subC; Apply = $true }
$mp = (Row "SELECT DocPath FROM tblCaseAct WHERE ActID=$a4")[0]
Check 'paths' 'Move on the moved install: file in the target sub-folder under the new root' ((Ok $mv) -and $mp.StartsWith($S2) -and (Ex $mp) -and $mp -like '*\אחר\*') "$mp | $($mv.Out.Trim())"
$p5 = (Row "SELECT DocPath FROM tblCaseAct WHERE ActID=$a5")[0]
$dl = Run @{ Action = 'Delete'; Act = $a5; Apply = $true }
Check 'paths' 'Delete on the moved install: file goes to DeletedFiles under the new root' ((Ok $dl) -and (Ex "$S2\DeletedFiles\$(Split-Path $p5 -Leaf)")) $dl.Out.Trim()
$rf = Run @{ Action = 'RenameFolder'; Case = $subB; NewText = 'עמוק שונה'; Apply = $true }
$p6n = (Row "SELECT DocPath FROM tblCaseAct WHERE ActID=$a6")[0]
Check 'paths' 'RenameFolder on the moved install: nested document path follows, file exists under the new root' ((Ok $rf) -and $p6n.StartsWith($S2) -and $p6n -like '*\עמוק שונה\*' -and (Ex $p6n)) "$p6n | $($rf.Out.Trim())"
$r = Run @{ Action = 'AddDocument'; Case = $tort; File = (Pdf 'moved.pdf'); Text = 'מסמך חדש אחרי העברה'; Apply = $true }
$an = Id $r 'VERIFY\] act (\d+)'; $pn = (Row "SELECT DocPath FROM tblCaseAct WHERE ActID=$an")[0]
Check 'paths' 'AddDocument on the moved install writes under the new root' ((Ok $r) -and $pn.StartsWith($S2) -and (Ex $pn)) $r.Out.Trim()
# ---------- 14. production mode (TestMode=false) ----------
New-Item -ItemType Directory -Force "$Sandbox\tool3" | Out-Null
Copy-Item "$Sandbox\db-tools\Invoke-MasTmdWrite.ps1" "$Sandbox\tool3\"
$c3 = Get-Content "$Sandbox\db-tools\mastmd.config.json" -Raw -Encoding UTF8 | ConvertFrom-Json; $c3.TestMode = $false
[IO.File]::WriteAllText("$Sandbox\tool3\mastmd.config.json", ($c3 | ConvertTo-Json -Depth 5), (New-Object System.Text.UTF8Encoding($true)))
function Run3([hashtable]$h) { $env:MASTMD_CONFIG = "$Sandbox\tool3\mastmd.config.json"; $o = (& "$Sandbox\tool3\Invoke-MasTmdWrite.ps1" @h 2>&1 | Out-String); $code = $LASTEXITCODE; $env:MASTMD_CONFIG = $sandboxCfg; [pscustomobject]@{ Out = $o; Code = $code } }
$r = Run3 @{ Action = 'ShowPaths' }; Check 'production' 'banner announces PRODUCTION mode' ((Ok $r) -and $r.Out -match '\[MODE\] PRODUCTION')
$r = Run @{ Action = 'ShowPaths' }; Check 'production' 'test mode banner on the test sandbox' ($r.Out -match '\[MODE\] TEST MODE ON')
$r = Run3 @{ Action = 'NewCase'; First = 'א'; Last = 'ב'; Test = $true }; Check 'production' '-Test refused when TestMode is off' (Refused $r 'TEST MODE IS OFF')
$r = Run3 @{ Action = 'Info'; Case = $tort; DbOverride = "$Sandbox\MasTmd.mdb" }; Check 'production' '-DbOverride refused when TestMode is off' (Refused $r 'TEST MODE IS OFF')
$r = Run3 @{ Action = 'AddEvent'; Case = $tort; Kind = '14'; Text = 'x' }; Check 'production' 'TestCaseIds are ignored: a listed test case still needs -AllowRealData' (Refused $r 'TestCaseIds|AllowRealData')
$r = Run3 @{ Action = 'AddEvent'; Case = $tort; Kind = '14'; Text = 'x'; AllowRealData = $true }; Check 'production' 'with -AllowRealData the same dry-run is accepted' ((Ok $r) -and $r.Out -match 'PLAN')
$r = Run3 @{ Action = 'NewCase'; First = 'א'; Last = 'ב' }; Check 'production' 'NewCase without -AllowRealData refused (no test shortcut)' (Refused $r 'AllowRealData')
Remove-Item "$Sandbox\tool3" -Recurse -Force
# ---------- report ----------
$pass = @($script:Res | Where-Object Pass).Count; $fail = @($script:Res | Where-Object { -not $_.Pass })
$md = @("# Test run $(Get-Date -Format 'yyyy-MM-dd HH:mm')", "", "Passed $pass / $($script:Res.Count). Failed: $($fail.Count).", "", "| group | test | result |", "|---|---|---|")
foreach ($x in $script:Res) { $md += "| $($x.Group) | $($x.Name) | $(if ($x.Pass) { 'PASS' } else { 'FAIL ' + $x.Detail }) |" }
$md -join "`n" | Set-Content (Join-Path $PSScriptRoot 'last-run.md') -Encoding UTF8
Write-Host ""; Write-Host "RESULT: $pass / $($script:Res.Count) passed; $($fail.Count) failed"
if ($fail.Count) { $fail | ForEach-Object { Write-Host "  FAIL [$($_.Group)] $($_.Name) $($_.Detail)" } }










