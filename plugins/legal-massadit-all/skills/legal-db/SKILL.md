---
name: legal-db
description: Work with the Legal (ליגל) law-office case-management software through its database (MasTmd.mdb) - find and read customers and cases, open a customer/case, EDIT and ADD customer details (every customer field), create customers/contacts, add calendar events (meeting, pre-trial, hearing, reminder, task, call, notes, damage assessment), add/rename/move/delete/re-type case documents and sub-folders, create document versions, change case status, close or reopen a case, read the database with a safe SELECT. Use whenever the user asks to open or organise a client file, edit or add client details (phone, address, e-mail, ID number, notes...), create events/documents/sub-folders, normalise file names, change a case status, or read case data from Legal. Also triggers on "ליגל", "תכתוב לליגל", "תיצור בליגל", "תעדכן ללקוח".
compatibility: Requires Windows with local PowerShell and the Legal software (Access/Jet database). Works in Claude Code and in the Code tab of the Claude desktop app; not in plain chat or Cowork sandboxes.
---

# Legal-Massadit skill (Legal / ליגל)

## Where things are
`${CLAUDE_PLUGIN_ROOT}` is replaced by the plugin's installation folder when this skill loads (if you ever see it literally, use the path from the session-start message `[Legal-Massadit plugin] root: ...`). The tools are in `${CLAUDE_PLUGIN_ROOT}\tools\`, the reference in `${CLAUDE_PLUGIN_ROOT}\docs\reference.md` (read it before acting on anything you are unsure about). The session-start message `[Legal-Massadit plugin] root: ...` also shows the plugin root.

| file | what |
|---|---|
| `tools\Invoke-MasTmdWrite.ps1` | THE write tool: dry-run by default, `-Apply` to write. Also read-only actions `Find`, `Info`, `NetDocs` (court documents from Net HaMishpat), `FindCustomer`, `GetCustomer`, `ListKinds`, `ListAllKinds` (full kinds catalog), `Query -Sql` (one read-only SELECT), `ListStatuses`, `FindStatus`, `ShowPaths` |
| `tools\Invoke-MasTmd.ps1` | read-only database queries (`-Action Query -Sql "..."`, Tables, Columns, Test) |
| `tools\Setup-MasTmd.ps1` | settings wizard (see "First-run setup") |
| `%APPDATA%\MasTmd\config.json` | settings file (per Windows user): mode, Legal folder, user name, VAT, event location, backups |

## Vocabulary rule: "ליגל" / "Legal" = the software we work against
When the user says "תכתוב לליגל", "תשאל את ליגל", "תיצור בליגל", "בדוק בליגל", they mean: do it **through this tool**, the way the software itself would store it. It is not a request to contact a company or an external service. Answer in Hebrew and call the system "ליגל". If a request is outside what the tool does safely, say so instead of improvising.

## How to run the tool

**Which tools to use (explicit): the Legal-Connector tools packed inside this plugin.** Their full names are `mcp__plugin_legal-massadit-all_Legal-Connector__legal_read`, `mcp__plugin_legal-massadit-all_Legal-Connector__legal_preview`, `mcp__plugin_legal-massadit-all_Legal-Connector__legal_apply`, `mcp__plugin_legal-massadit-all_Legal-Connector__legal_setup_status`, `mcp__plugin_legal-massadit-all_Legal-Connector__legal_list_users`, `mcp__plugin_legal-massadit-all_Legal-Connector__legal_setup_apply`. Short names: legal_read (read-only lookups), legal_preview (dry run, returns a one-time token), legal_apply (writes exactly what was previewed, needs the token), legal_setup_status, legal_list_users, legal_setup_apply (first-time setup / settings). If they are not in your tool list, load them with ToolSearch (select: + the full names above, or the keyword query legal_read / legal_setup) before doing anything else. They enforce the two steps: legal_preview writes nothing, legal_apply writes only what was previewed and only with its token. **Do not look for device_bash and do not run the PowerShell scripts when these tools exist.** Only when they are genuinely not available (ToolSearch found nothing): use the PowerShell scripts through device_bash or a local shell, and tell the user in Hebrew that the Legal-Connector extension is missing, to install it, restart Claude Desktop completely and open a new chat.
From PowerShell (any version; it relaunches itself in 32-bit Windows PowerShell), with a quoted full path:
`& "${CLAUDE_PLUGIN_ROOT}\tools\Invoke-MasTmdWrite.ps1" -Action <Action> ...`
### Complete list of what the tools can do (MCP tool `legal_read` / `legal_preview` + `legal_apply`; the same names are the `-Action` values of the script)
Arguments use the MCP names (`case`, `act`, `customer_id`, `fields`, ...); the script uses `-Case`, `-Act`, `-CustomerId`, `-Fields` (or `-FieldsB64`). **Know all of this before answering "can you do X?".**

**Read only (`legal_read`, nothing is written):**
- `Find name` - cases by client name. `Info case` - case summary: folder, sub-folders, every document/event (kind, date, title, file status, version chain, document number).
- `FindCustomer name` - customers/contacts by name, ID number, phone, e-mail or city. `GetCustomer customer_id|case` - EVERY customer field with its value, the list of empty fields (that can be added) and the customer's cases.
- `ListKinds` (kinds with a verified template), `ListAllKinds` (the full kinds catalog from the database: id, name, group, colour, what the tool can do with it).
- `Query sql [max_rows]` - ONE read-only SELECT (default 200 rows, max 1000). Refused: write keywords, password/secret-like columns (list columns instead of `*` on tables that hold secrets, e.g. the users table), functions outside a safe list.
- `ListStatuses`, `FindStatus text`, `ListStages case` (process-model stages, read only), `ShowPaths`.
- `NetDocs [case] [from] [to] [net_type]` - court documents received from Net HaMishpat (decisions, judgments, motions, responses, pleadings), classified, with side, judge, motion no., ActID and the acts without a title (see "מסמכי נט המשפט" below).
- Setup tools: `legal_setup_status`, `legal_list_users`, `legal_setup_apply`.

**Customers (write, preview then apply):**
- `SetCustomer customer_id fields [allow_name_change]` - edit, ADD or clear details. `fields` is a JSON object column -> value; `null` or `""` clears a field. Shows `[CHANGE] field: 'old' -> 'new'` per field and refuses a no-op. Sets `ChangeDate` like Legal. Checked: field names (aliases accepted: email, mobile, phone, id, street, zip, firstname, lastname, kind, birthdate...), maximum lengths, e-mail format, dates `yyyy-MM-dd`, kind exists, duplicate ID number (refused; a bad Israeli ID check digit only warns). System fields (`CustomerID`, `DelFlag`, `InputUsr`, `InputDate`, `ChangeDate`) can never be set. **Changing `Pname`/`Lname` (the name) needs `allow_name_change` and the user's explicit approval: case names, case folders and the receiver names written on existing documents/events are NOT updated.**
- `NewCustomer fields` - create a customer/contact without opening a case (`CkindID`: 1 client (default), 2 lawyer, 3 contact, 4 insurer, 5 other, 6 expert, 7 bank, 8 investigations, 9 hospital, 10 government, 11 services, 12 mailing list). A name (`Pname` and/or `Lname`) is required; refuses a duplicate name+kind or ID number.
- Customer fields (tblCustomer; labels inferred from the column names): `CkindID` kind; `IDnum` ID number; `Pname` FAMILY name; `Lname` FIRST name; `LnameENG` English name; `OTLName`; `Prefix` title; `City`, `Address` street, `HouseNum`, `ZipCode`, `Lbox` P.O. box, `CityArea`; `ManEmail` e-mail; `Phone1`, `Phone2`, `Fax`, `Phone1W`, `Phone2W`, `FaxW` (W = work), `CellPhone`, `CellPhone2`, `ManHomePage` website; `Notes`, `CustNoteJump` (pop-up note), `Opinion`, `Pdetail0/1/2` (free detail lines); `BirthDate`, `BirthState`, `Msex`, `FamStatus`, `Spouse`, `Anniversary`, `CustProf` profession, `ArmyNum`; `FatherName`, `FatherTz`, `MotherName`, `MotherTz`; `CustIDGroup`, `CustIsGroup`; `HozPowerDocNum`. Always read the customer with `GetCustomer` first and show old -> new before applying.
- `NewCase first last [sue_kind 24|22|98|20|102] [phone] [customer_id]` - customer (unless `customer_id`) + case + first stage + details.

**Cases and folders:** `NewSubfolder case name`, `RenameFolder case new_text`, `SetStatus`, `CloseCase [date]`, `ReopenCase [text]`, `AddStatus text [not_similar]`, `RemoveStatus text` (see "Status vs. closing a case").

**Calendar and events:** `AddEvent case kind text [date start end color amount no_alarm]` - meeting 14, pre-trial 3, hearing 4, reminder 11, task 7, call 15, event note 39, internal note 66, damage assessment 52 (other hearing/meeting kinds use a generic template).

**Documents:** `AddDocument case file [kind text date move]` (any non-calendar document kind from `ListAllKinds`; default 1 outgoing; 2 incoming), `Rename act new_text` (title AND file name together), `Move act to_case`, `Delete act` (file goes to `DeletedFiles`; refused inside a version chain), `SetKind act kind` (document kind only; never a calendar event, never 54).
**Case screen (connector 1.1.0):** `SetCase case fields` edits the case-screen fields (JSON column -> value, old -> new shown, `[WARN]` for unverified mappings; also `CaseHashTags` in `tblCaseDetail`); `AddCaseContact case customer_id text` / `SetCaseContact contact_id [customer_id] [text]` manage the contacts / additional parties of the case and the contact's role (`tblCaseCust.ccNotes`, verified); `Info` of a case lists them. The main opposing party and opposing lawyer are `SetCase` fields `LeasCustID` and `OtherLawID`. `AddSide`/`SetSide` (`tblCaseSides`, unused by the screen) are secondary and unverified. Never editable with SetCase: customer link, case number, case type, status/close date, stage, creator (see the screens section below).
**Whole-client organizing (connector 1.1.0):** `legal_read ScanClientFolder case source` compares a local client folder with the case in one compact answer; `legal_preview` / `legal_apply` `OrganizeCase case plan` runs a whole plan (NewSubfolder, SetKind, Rename, Move, AddDocument, LinkVersion; up to 200 steps, never Delete) with ONE backup and ONE token; the preview is a full simulation, steps already satisfied are SKIPped, the run stops at the first failure. Files are imported only from the folders set with `source_root` in the setup. For the full procedure use the `legal-organize-client` skill; for one-off changes keep using the single actions.
**Document versions:** `NewVersion act [file]` - exactly like Legal's version dialog (new act, same title and document number, the old act becomes kind 54, `tblCaseActVer` link, old file copied to `VerFiles`; nothing deleted). `LinkVersion act child` - merge two existing documents of the same case (e.g. docx + pdf) as versions without deleting anything (a combination of Legal's own steps, not a screen action: tell the user to check it in Legal).

**Script only, NOT exposed through the MCP tools:** `SetStage`, `DeleteFlow` (process-model stages), `SetRoot`, and the settings wizard. Do not promise them from the connector.

Script usage, only when the MCP tools are not available (see above):
`Info -Case`, `AddEvent -Case -Kind -Text [-Date yyyy-MM-dd -Start HH:mm -End HH:mm -Color -Amount -NoAlarm]`, `AddDocument -Case -File [-Kind -Text -Date -Move]`, `Rename -Act -NewText`, `Move -Act -ToCase`, `Delete -Act`, `SetKind -Act -Kind`, `NewVersion -Act [-File]`, `LinkVersion -Act -Child`, `GetCustomer -CustomerId|-Case`, `FindCustomer -Name`, `SetCustomer -CustomerId -FieldsB64 <base64 of the UTF-8 JSON> [-AllowRename]`, `NewCustomer -FieldsB64 ...` (use `-FieldsB64`: quotes in `-Fields` JSON do not survive Windows PowerShell 5.1 argument passing), `NewCase -First -Last [-SueKind -Phone -CustomerId]`, `NewSubfolder -Case -Name`, `RenameFolder -Case -NewText`, `SetStatus -Case -Text`, `CloseCase -Case [-Date]`, `ReopenCase -Case [-Text]`, `AddStatus -Text [-NotSimilar]`, `RemoveStatus -Text`, `Query -Sql [-MaxRows]`, `NetDocs [-Case] [-From] [-To] [-NetType]`, `ListKinds`, `ListAllKinds`, `ListStatuses`, `FindStatus -Text`, `ListStages -Case`, `ShowPaths`, `SetRoot -Path`.
Case ids are `CaseID` (not the displayed case number); `Find`/`Info` show both. Sub-folders are cases with `SueKind=77`. Never write the `.mdb` or the documents folder by any other route (no raw SQL writes, no manual file moves): the tool keeps rows, file names and paths consistent.
**Concurrency rule:** if the case card is open in Legal when the tool writes to that case, Legal fails on its next save of that card ("Row cannot be located for updating"). Ask the user to close the card first and reopen it afterwards.

## מסמכי נט המשפט (court documents from Net HaMishpat)
- **Where they are:** Legal downloads a case's court documents from Net HaMishpat into **`tblCaseNet`** (one row per court item: `NetDate` court date, `NetNotes` the Net description, `NetNum` motion number, `DecSigner` judge, `NetType` 1 motion/decision · 4 pleading · 5 decision, `NetDocTypeID` 60 motion · 71 decision on a motion · 73 judgment · 379 response · 4 statement of claim · 27 statement of defence, `DocStatus` -1 = not downloaded / cancelled, `CaseID` = the ROOT case) and saves each file as an act of **kind 57 "נט המשפט"** (`InputUser` "נטהמשפט", `Lsender` = filing side such as "תובע 1" / "נתבע 1" / "מבקש 1", `ActDueDate` = court date, `ActDate` = download date). The act title (`ActTeur`) is often EMPTY, so the documents look unrecognised in `Info`.
- **Always use `legal_read NetDocs`** (not raw `Query`, not OCR first) for any question about decisions, judgments, motions, responses or pleadings received from Net HaMishpat ("אילו החלטות התקבלו מנט המשפט בתיק X", "מה הוגש בתיק", "פסקי דין", "בקשות של הנתבעת"): `case` = CaseID (root or sub-folder; the whole case tree is scanned) or none = every case; `from` / `to` = court dates; `net_type` = `decision` (includes judgments), `judgment`, `motion`, `response`, `pleading`, `protocol`, `notice`, `mail`, `other` (comma-separated).
- Each line: court date | type (פסק דין / החלטה / בקשה / תגובה/תשובה / כתב טענות / פרוטוקול / הודעת מזכירות) | side (the filer; for a decision "על בקשת <side>" = whose motion it decides) | judge | motion no. | ActID (+ the sub-folder case it sits in) | title in Legal | Net description | flags. Flags: `NO TITLE`, `GENERIC TITLE` (title starts with "מסמך"), `TYPE CHECK` (a hand/OCR title names another type than the Net record), `NOT IN LEGAL` (in Net but no file in Legal), `FILE MISSING`, `no Net record (kind 57 only)`. Acts that need a title get a `suggested title` built from the Net record.
- Answer in Hebrew as a classified list (grouped by type, by date), name the judge and the side, and say how many have no title / are not in Legal. To fix titles: `Rename act new_text` (or `OrganizeCase` for many) with the suggested title + " – <client>" (the office naming pattern), after the user's approval; for a `TYPE CHECK` act read the PDF first. Kind 57 is the right kind for court documents: do not SetKind them. Their folder is the sub-folder **"כתבי טענות והליכים"**.

## Status vs. closing a case
- **Close the case** => `CloseCase`: status "סגור" **and** the close date (default today), always together.
- **Any other status** (e.g. "ממתין לתשובת חברת ביטוח") => `SetStatus`: only the status, **no close date**. `SetStatus` refuses "סגור" (use `CloseCase`), closed cases (use `ReopenCase`) and statuses that do not exist.
- **Open a case** (status AND close date empty) => `ReopenCase` with no `-Text`. With `-Text <status>`: reopen into that existing status.
- **New status procedure - never create a status straight away:** (1) `FindStatus` / `ListStatuses`; the tool matches by wording only, **you also judge by meaning**. (2) Exact match -> use it. Similar -> offer it first (AskUserQuestion: use the similar one / create a new one). (3) If a different wording would fit the existing style better, offer it as another option. (4) Only if the user says nothing fits -> `AddStatus -Text <name> -NotSimilar -AllowRealData`, then `SetStatus`. The catalog is shared and appears in Legal's status list, so get the exact final name approved first. `RemoveStatus` removes a catalog status no case uses.

## Interactive protocol (guided, Hebrew, RTL)
Never ask free text when choices exist.
1. **Understand the goal.** Missing details -> `AskUserQuestion`: one question per item, 2-4 short options, recommended first; `multiSelect: true` (checkboxes) when several items may apply.
2. **Resolve the target** with `Find`/`Info`; confirm only if ambiguous.
3. **Dry-run** (no `-Apply`) and present the plan as a clean visual card (`mcp__visualize__show_widget` after `read_me` with modules `interactive`, `mockup`): before -> after for names, dates, folders. Templates: `cards\plan-card.html` (one action) and `cards\batch-card.html` (many items with a checkbox each, "select all", live count) in this skill's folder. A button click arrives as a normal user message: treat it as the decision.
4. **Approval** with `AskUserQuestion` (first option = approve). Never apply without an explicit yes in this turn.
5. **Apply** with `-Apply -AllowRealData` for the approved change only (the tool backs up the database first), then **verify** (`[VERIFY]` line; `Info` for batches) and report briefly what changed and what to check in Legal.
6. Short messages in Hebrew; show CaseID/ActID so the user can find items.

## First-run setup (starts by itself, interactive in the chat)
**When the session-start message says FIRST-TIME SETUP NOT DONE, or any tool prints `[SETUP REQUIRED]`, start the setup immediately - before doing whatever else the user asked, and without waiting for a slash command.** Tell the user in one Hebrew sentence that this is the first use and a short setup follows, then run the flow of `commands\legal-setup.md` (same as `/legal-massadit-all:legal-setup`):
1. Ask the questions in the chat with the interactive panel. AskUserQuestion REJECTS any question with fewer than 2 options, so never send a one-option question and never fall back to a plain-text list instead of the panel. Use exactly this flow: (A) ONE AskUserQuestion call with two questions, each with 2+ real options: (1) work mode: "Production (Recommended)" / "Test"; (2) "Keep the settings?" - on first use list the defaults (Legal folder C:\Timin, VAT 18%, 15 backups, no default event location); if settings already exist (legal_setup_status prints SAVED SETTINGS, or run `Setup-MasTmd.ps1 -ShowSettings`), list the CURRENT saved values (mode, folder, user, VAT, event location, backups) instead - never claim a default that differs from what is saved: "Yes, keep the defaults (Recommended)" / "No, I want to change something". (B) Only if the user chose to change something: a second AskUserQuestion with multiSelect true, "What do you want to change?", options Legal folder / VAT % / Number of backups / Backup folder / Default event location (max 4 options per question, so split into two questions if needed); then ask the chosen values in plain chat text. (C) The user name is required: get the Legal users from the database (MCP tool legal_list_users, or `powershell -NoProfile -File "<plugin root>\tools\Setup-MasTmd.ps1" -ListUsers [-LegalRoot "<folder>"]`, which prints `USER: <name>` lines) and ask it in a second AskUserQuestion panel: one user found = options "<name> (Recommended)" / "Another name"; several users = one option per user (up to 4; if there are more than 4, ask in plain text); none found = ask in plain chat text. If the user picks "Another name", ask for the name in text. Use the name exactly as listed. Settings: work mode, Legal folder (default `C:\Timin`), user name (required), VAT % (default 18), default event location (or none), backups to keep (default 15), backup folder (default: the tool's `backups` folder).
2. Run `powershell -NoProfile -File "${CLAUDE_PLUGIN_ROOT}\tools\Setup-MasTmd.ps1" -Auto -Mode production -LegalRoot "..." -UserName "..." -VatPercent N [-EventLocation N] [-Keep N] [-BackupFolder "..."]` with the answers, through `device_bash` (or a local PowerShell/Bash tool when the session already runs on the user's computer). Test mode only with `-Mode test -ConfirmTest TEST` and only if the user explicitly chose it in this conversation.
3. On `ERROR` explain in Hebrew what to fix and ask again. Otherwise run `Invoke-MasTmdWrite.ps1 -Action ShowPaths`, report the mode, the Legal folder and whether the database was found, and continue with the user's original request.
The database password is built into the tools (the same for every Legal installation): never ask for it. **Never create/edit the settings file (`config.json`) or set `MASTMD_CONFIG`**; settings change only through the wizard. Later changes of settings: run the same flow, asking only what the user wants to change. `SetRoot` (Legal folder) is the only setting the tool itself may change, and only when the user asks. These tools need the `device_bash` tool (the chat linked to the user's computer through the Claude desktop app); without it, tell the user to open the chat in the desktop app, or to run `Setup-MasTmd.ps1` in a terminal.
## Mode rule: TestMode (set by the user, never by Claude)
Every run prints `[MODE] ...`.
- **PRODUCTION** (`TestMode=false`, also when missing): real data only. The tool refuses `-Test`/`-DbOverride` and ignores test-case lists. Do not create dummy customers, cases, documents or events, do not look for ways around a refusal. If the user wants test data, say it needs a separate test installation.
- **TEST MODE**: test machines only.
- **Never edit the settings file or `TestMode`, never set or use the `MASTMD_CONFIG` environment variable, never copy the tool to run it under another configuration, never suggest flipping the mode.** The plugin also blocks such tool calls. If the banner says PRODUCTION treat everything as the customer's real data.

## מסכי ליגל ↔ עמודות במסד (חובה לקרוא לפני פתיחת תיק, עדכון תיק, פתיחת לקוח או עדכון פרטי לקוח)

המפה נבנתה ממסכי "פרטי תיק" ו"פרטי איש קשר" של ליגל, מול סכמת המסד (`tblCase` 132 עמודות, `tblCaseDetail`, `tblCustomer` 50 עמודות) ומול נתוני אמת (תיק לדוגמה שנפתח במסך כללי, וסטטיסטיקת מילוי של כל התיקים והלקוחות במסד).
**מאומת** = נראה בנתוני אמת. **משוער** = לפי שם העמודה/סוגה, העמודה ריקה בכל המסד ולכן אי אפשר לאמת מנתונים: לפני כתיבה לעמודה כזו, לומר למשתמש שהמיפוי משוער, ולבקש אישור.

### הקישור לקוח ↔ תיק (חובה לוודא תמיד)
- התיק מצביע על הלקוח בעמודה **`tblCase.CustomerID` = `tblCustomer.CustomerID`** (במסך: השדה "לקוח" בראש פרטי התיק, קישור לכרטיס הלקוח). מאומת: אין תיקים בלי לקוח תואם.
- **תת-תיקייה** (`SueKind=77`) אינה מקושרת ללקוח: אין לה `CustomerID`; היא שייכת לתיק דרך `CaseParentID` ושמה ב-`CaseSubject`.
- `tblCase.CaseCustName` הוא **עותק טקסטואלי** של שם הלקוח = `Lname` + רווח + `Pname` (למשל `<שם פרטי> <שם משפחה>` כפי שמוצג בשדה "לקוח"). משמש לשם תיקיית המסמכים `<CaseCustName> <CaseNum>`. שינוי שם לקוח ב-`SetCustomer` אינו מעדכן אותו, ולכן שינוי שם דורש אישור נפרד ודיווח.
- בפתיחת תיק: (1) `FindCustomer` לפי שם, ת.ז. וטלפון כדי לא ליצור לקוח כפול; (2) לקוח קיים: `NewCase customer_id=<id>`; לקוח חדש עם פרטים: `NewCustomer` ואז `NewCase customer_id`, או `NewCase first last phone` לפרטים מינימליים; (3) **אימות אחרי הכתיבה**: `GetCustomer case=<CaseID>` מחזיר את אותו לקוח, `CustomerID` נכון, `CaseCustName` = `Lname Pname`, `CaseNum` ייחודי (הבא בתור), `SueKind` נכון, `CaseOwnerMaster` ו-`InputUsr` = המשתמש הנוכחי, `NodeCaption` = שלב הפתיחה.

### מסך פרטי תיק (`tblCase`)
| שדה במסך | עמודה | סטטוס / הערה |
|---|---|---|
| לקוח (קישור) | `CustomerID` | מאומת. ראה למעלה |
| מספר תיק | `CaseNum` (+ `CaseNumSort` = 8 ספרות עם אפסים) | מאומת. הבא בתור = מקסימום+1 (NewCase) |
| שם התיק | `CaseSubject` | משוער חזק (מלא בתיקים כמו "תביעת פלתד"; ריק בתיק חדש). באותה עמודה נשמר שם תת-תיקייה |
| תיק בדרגה מעל | `CaseParentID` | משוער. אותה עמודה משמשת תתי-תיקיות |
| תאריך פתיחה | `CaseOpenDate` | מאומת |
| מטפל בתיק | `CaseOwner` | משוער (23 מלאים, שמות משתמשים). `CaseHeldBy`/`CaseHeldFor` ריקות בכל המסד |
| אחראי תיק | `CaseOwnerMaster` | מאומת (בתיק שנפתח במשרד `CaseOwner` ריק, `CaseOwnerMaster` = המשתמש שפתח והמסך מציג אותו) |
| סוג התיק | `SueKind` (קטלוג `tblBankSueKind`) | מאומת. 24 כללי; 22/98/20/102 נזיקין; 77 = תת-תיקייה (לא סוג אמיתי) |
| תאריך הארוע | `CaseDueDate` | משוער (10 מלאים, תאריכי תאונה). לא `SueDate` |
| בית משפט / שופט | `CourtName` / `CourtJudge` | `CourtName` מאומת בחלקו ("פלתד"); `CourtJudge` ריק בכל המסד |
| מס' תיק ביהמ"ש | `CivilCaseNum` | מאומת (למשל `16261-11-24`) |
| תאריך תביעה | `SueDate` | משוער (ריק בכל המסד) |
| תיאור תביעה | `SueTeur` | מאומת (טקסט חופשי) |
| הליך נוסף (כפתור) | `CourtName2`, `CourtCity2`, `CivilCaseNum2` | משוער |
| צד שכנגד | `LeasCustID` = מזהה לקוח/איש קשר (קיים ב-`tblCustomer`) | **מאומת**: אחרי שהמשתמש הזין צד שכנגד בכרטיס תיק קיים, העמודה התמלאה והמסך לא כתב ל-`tblCaseSides`. `SetCase` |
| צד נוסף / מגעים / תפקיד של איש קשר | שורה ב-`tblCaseCust`: `ccCaseID` (התיק), `ccCustomerID` (הלקוח/איש הקשר המקושר), **`ccNotes` = התפקיד** (טקסט חופשי, למשל "איש קשר") | **מאומת**: אחרי שהמשתמש הוסיף איש קשר לתיק עם תפקיד, נוצרה שורה כזו וה-`ccNotes` הכיל את התפקיד. `AddCaseContact` / `SetCaseContact`; `Info` של התיק מציג אותם. טבלת `tblCaseSides` ריקה ולא בשימוש המסך (`AddSide`/`SetSide` נשארו ככלי משני ולא אומתו) |
| עו"ד שכנגד / מספרו | `OtherLawID` = מזהה לקוח/איש קשר (הרשימה במסך כוללת לקוחות מסוג 2 עו"ד) / `OtherLawCaseNum` | `OtherLawID` **מאומת** (התמלא אחרי הזנה בכרטיס תיק קיים); `OtherLawCaseNum` משוער (לא הוזן). `SetCase` |
| הערות (בצד השכנגד) | `CaseNotes` (עד 155 תווים) | מאומת (4 מלאים) |
| שלב בתהליך | `NodeCaption` + `CurrentFlowID` (→ `tblCaseNodeFlow`) | מאומת. משנים רק עם `SetStage` |
| סטטוס | `CaseStatus` | מאומת. `SetStatus` (סטטוס קיים בלבד) |
| תאריך סגירה / תיק סגור (תיבה) | `CaseCloseDate` + `CaseStatus='סגור'` | מאומת. רק `CloseCase`/`ReopenCase`, תמיד יחד |
| נפתח ע"י | `InputUsr` | מאומת |
| תיק סרוק (תיבה) | `CaseIsScaned` | משוער (ריק) |
| מיקום תיק פיסי / מפתח מיקום | לא אומת: `CaseFilePath` / `BarCode` (מועמדים) | כולן ריקות בכל המסד. לא לכתוב בלי אימות מול ליגל |
| תגיות תיק | `tblCaseDetail.CaseHashTags` | משוער |
כפתורי המסך (מסמך חדש, מידע נוסף = `tblCaseDetail`, מגעים, הסטוריה, ארועים = `tblCaseAct`, הסכם תיק) הם לשוניות ולא שדות של `tblCase`.

### מסך פרטי איש קשר / לקוח (`tblCustomer`)
**שימו לב לשמות:** שדה "שם פרטי" במסך הוא `Pname` ושדה "שם משפחה" הוא `Lname` (מאומת בלקוח אמיתי: שדה "שם פרטי" במסך הציג את ערך `Pname` ושדה "שם משפחה" את ערך `Lname`). במשרד `Pname` מכיל בפועל את שם המשפחה ו-`Lname` את השם הפרטי. תמיד להציג למשתמש את הערכים בשני השדות לפני כתיבה, ולא להפוך אותם.
| שדה במסך | עמודה | סטטוס / הערה |
|---|---|---|
| שם פרטי / שם משפחה | `Pname` / `Lname` | מאומת (ראה למעלה) |
| תעודת זהות | `IDnum` | מאומת. ייחודי (הכלי בודק כפילות ותקינות ספרת ביקורת) |
| משלח יד | `CustProf` | מאומת |
| תואר | `Prefix` | משוער (ריק) |
| מין | `Msex` | מאומת חלקית (ערך 1 = זכר) |
| טלפון בית / סלולרי 1 / סלולרי 2 | `Phone1` / `CellPhone` / `CellPhone2` | מאומת |
| טלפון עבודה | `Phone1W` | מאומת |
| הערות קשר | `Pdetail0` (עד 250) | משוער (דוגמה: שמות קרובים). לא `Notes` |
| פקס בית / פקס עבודה | `Fax` / `FaxW` | מאומת |
| שיוך לסוג | `CkindID` (קטלוג `tblBankCustomerKind`: 1 לקוח, 2 עו"ד, 3 איש קשר, 4 חברת ביטוח, 5 אחר, 6 מומחה, 7 בנק, 8 חקירות, 9 בית חולים, 10 ממשלתי, 11 שירותים, 12 רשימת תפוצה) | מאומת |
| קבוצה/חברת אם | `CustIDGroup` (+ `CustIsGroup`) | משוער |
| תאריך לידה | `BirthDate` | משוער (ריק) |
| הערות נוספות | `Notes` (עד 255) | מאומת |
| רחוב / מספר בית / ת.ד. / עיר / מיקוד | `Address` / `HouseNum` / `Lbox` / `City` (**עד 20 תווים**) / `ZipCode` | מאומת |
| כתובת דואל / כתובת אינטרנט | `ManEmail` / `ManHomePage` | מאומת |
עמודות במסד שאינן במסך: `Phone2`, `Phone2W`, `LnameENG`, `OTLName`, `Opinion`, `Pdetail1`, `Pdetail2`, `BirthState`, `FamStatus`, `CityArea`, `ArmyNum`, `FatherName`, `FatherTz`, `MotherName`, `MotherTz`, `Anniversary`, `Spouse`, `CustNoteJump`, `HozPowerDocNum`. מותר לכתוב אותן רק כשהמשתמש מבקש במפורש, ולציין שאינן במסך. עמודות מערכת (`CustomerID`, `DelFlag`, `InputUsr`, `InputDate`, `ChangeDate`, `ItemCreated`) לא נכתבות ידנית. הכלים: `SetCustomer` (עריכה), `NewCustomer` (לקוח חדש), `FindCustomer`/`GetCustomer`.

### נוהל: פתיחת תיק / עדכון תיק / פתיחת לקוח / עדכון לקוח
1. לפני כל כתיבה: להציג למשתמש (קצר) אילו שדות מסך מתעדכנים ובאילו עמודות, ולסמן שדה "משוער" או "לא אומת".
2. להשוות כל שדה מבוקש מול הסכמה: שם עמודה קיים, אורך מרבי (`CaseNotes` 155, `City` 20, `FatherTz` 9, `Notes` 255), סוג (תאריך `yyyy-MM-dd`, מספר, כן/לא).
3. **הכלים לכל שדה במסך התיק:** פתיחת תיק `NewCase` (לקוח, סוג תיק, טלפון) · **`SetCase`** לכל שדות המסך שבטבלה (שם התיק, תיק בדרגה מעל, תאריך פתיחה, תאריך הארוע, מטפל, אחראי, בית משפט, שופט, מס' תיק ביהמ"ש, תאריך תביעה, תיאור תביעה, הליך נוסף, צד שכנגד, עו"ד שכנגד ומספרו, הערות, תיק סרוק, מיקום, תגיות) · **`AddCaseContact` / `SetCaseContact`** לצד נוסף, למגעים ולתפקיד איש קשר (`tblCaseCust`; צד שכנגד ועו"ד שכנגד הם שדות של `SetCase`: `LeasCustID`, `OtherLawID`) · `SetStatus` (סטטוס) · `CloseCase`/`ReopenCase` (תאריך סגירה / תיק סרוק) · `SetStage` (שלב בתהליך) · `NewSubfolder`/`RenameFolder`. שדות שאין לערוך עם `SetCase` ולמה: קישור הלקוח (`CustomerID`, קובע את תיקיית המסמכים), מספר תיק, סוג תיק, `CaseCustName`, סטטוס/סגירה/שלב (יש להם פעולות ייעודיות), `InputUsr`. הכלי מציג "לפני ← אחרי" ו-`[WARN]` על כל מיפוי משוער או לא מאומת: להעביר את האזהרה למשתמש ולבקש לבדוק בכרטיס התיק בליגל.
4. פרטי לקוח: `GetCustomer` לפני `SetCustomer`, הצגת "לפני ← אחרי", ושינוי שם רק עם `allow_name_change` ואישור נפרד (שם התיק ותיקיית המסמכים לא מתעדכנים).
5. אחרי הכתיבה: אימות (`GetCustomer`/`Info`), ודיווח אילו שדות במסך נשארו ריקים.

## Safety rules
- Every real change needs the user's explicit approval of the exact change (client, case, what changes).
- Not covered, tell the user it is outside the tool: producing tax documents (done in Legal itself; accounting reads, drafts and deal accounts are in the legal-accounting skill), enforcement modules, passwords/owners (users) tables, process-model editing (stage changes exist only in the script) and automation rules. **Customer details ARE covered** (`GetCustomer`, `SetCustomer`, `NewCustomer`), with these rules: read the customer first; show old -> new for every field and get explicit approval; never guess a value the user did not give; treat ID numbers, phones and addresses as private (never repeat them outside the task); changing a customer's name needs the explicit `allow_name_change` approval and the user must know existing case names and folders stay as they are.
- Deleting moves files to `DeletedFiles\` and logs to `tblBankDeletes` (like Legal). Do not delete unless asked.
- If a result looks wrong, stop and report. Automatic backups are in the tool's `backups` folder (restore only on explicit request, with Legal closed).
- Never print or paste the database password.

## Accounting (הנהלת חשבונות)
Accounting requests (debts, invoices, receipts, payments, deposits, VAT, income, cashflow, "who owes us", deal account, charge a client, record a payment, credit an invoice) belong to the **legal-accounting** skill: use it. It reads with legal_read (AccFind / AccCase / AccReport ...) and creates only DRAFTS and deal accounts through legal_preview / legal_apply; the produced document is made in Legal. Do not use Query or raw SQL for accounting reports.

## Known limits
- NewCase supports types 24 (general) and 22/98/20/102 (torts); other types are not verified.
- Customers: the tool edits the customer record (`tblCustomer`) only. Customer groups, call logs and the per-case party lists are not edited. Legal may keep a case's display name (`CaseCustName`) and receiver names on old acts as text copies: they do not follow a customer rename.
- A document's title (description), its `ActTeur` and its file name on disk are ONE value: the file is named `<ActID><title>.<ext>`. `Rename` changes the title and the file together so the link never breaks; there is no separate file-name field. `ActDocNum` (e.g. `7-1`) is the document number Legal assigns; this tool does not set it yet.
- Events: kinds in `ListKinds` have verified templates; other hearing/meeting kinds use a generic template.
- Legal may need a refresh to show changes made by the tool.
