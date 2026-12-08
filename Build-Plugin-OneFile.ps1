<#
  Builds a SEPARATE ONE-FILE variant: the plugin carries the Legal-Connector .mcpb inside it (plugin.json "mcpServers": "./servers/Legal-Connector.mcpb", documented by Anthropic), so one upload installs skills + tools.
  It does not touch the standard packages (Build-Plugin.ps1 / Build-Mcpb.ps1). Output: dist\Legal-Massadit-All-<version>.zip
  Do NOT install it together with the Legal-Connector extension (the tools would be duplicated).
      powershell -NoProfile -File "<...>\db-tools\Build-Plugin-OneFile.ps1" [-Version 1.1.1] [-OutDir <folder>]
#>
param([string]$Version = '1.4.2', [string]$OutDir = (Join-Path $PSScriptRoot 'dist'), [ValidateSet('DEV','PROD')][string]$Flavor = 'DEV', [string]$DevDb = 'C:\Timin\db-tools\work\MasTmd-acc-cal.mdb', [string]$AllowCases = '')
$ErrorActionPreference = 'Stop'
$here = $PSScriptRoot; $src = Join-Path $here 'plugin-src'
$stage = Join-Path $OutDir '_stage-all'; if (Test-Path $stage) { Remove-Item $stage -Recurse -Force }
$utf8 = New-Object System.Text.UTF8Encoding($false); $utf8bom = New-Object System.Text.UTF8Encoding($true)
$pname = 'legal-massadit-all'; $srv = 'Legal-Connector'
$prefix = "mcp__plugin_${pname}_${srv}__"
# 1) build the standard plugin folder into a staging folder (its own zips there are discarded)
& (Join-Path $here 'Build-Plugin.ps1') -Version $Version -OutDir $stage | Out-Null
if ($LASTEXITCODE -ne 0 -and $null -ne $LASTEXITCODE) { throw 'standard build failed' }
$plug = Join-Path $stage 'legal-massadit-marketplace\plugins\legal-massadit'
# 2) identity of the variant
$pj = Get-Content "$plug\.claude-plugin\plugin.json" -Raw -Encoding UTF8 | ConvertFrom-Json
$pj.name = $pname; $pj.displayName = 'Legal-Massadit-All'; $pj.description = $pj.description + ' One-file variant: includes the Legal-Connector extension package.'
[IO.File]::WriteAllText("$plug\.claude-plugin\plugin.json", ($pj | ConvertTo-Json -Depth 5), $utf8)
# 3) the Legal-Connector extension (.mcpb) packed inside the plugin
& (Join-Path $here 'Build-Mcpb.ps1') -Version $Version -OutDir $stage -Flavor $Flavor -DevDb $DevDb -AllowCases $AllowCases | Out-Null
# the connector is unpacked INTO the plugin and started through a standard .mcp.json (a .mcpb path in plugin.json "mcpServers" fails to start: "Executable not found: stdio")
Add-Type -AssemblyName System.IO.Compression.FileSystem
$tmpx = Join-Path $stage '_mcpb'; [IO.Compression.ZipFile]::ExtractToDirectory((Join-Path $stage "Legal-Connector-$Version.mcpb"), $tmpx)
foreach ($d in 'mcp', 'tools') { New-Item -ItemType Directory -Force "$plug\$d" | Out-Null; Copy-Item "$tmpx\$d\*" "$plug\$d" -Recurse -Force }
$mcpJson = '{"mcpServers":{"Legal-Connector":{"command":"powershell","args":["-NoProfile","-ExecutionPolicy","Bypass","-File","${CLAUDE_PLUGIN_ROOT}/mcp/legal-mcp.ps1"]}}}'
[IO.File]::WriteAllText("$plug\.mcp.json", $mcpJson, $utf8)
$pj = Get-Content "$plug\.claude-plugin\plugin.json" -Raw -Encoding UTF8 | ConvertFrom-Json
$pj | Add-Member -NotePropertyName mcpServers -NotePropertyValue './.mcp.json' -Force
[IO.File]::WriteAllText("$plug\.claude-plugin\plugin.json", ($pj | ConvertTo-Json -Depth 5), $utf8)
# 4) texts: tool names, command name, wording
$rep = @(
  @('mcp__Legal-Connector__', $prefix),
  @('/legal-massadit:legal-setup', "/${pname}:legal-setup"),
  @('the Legal-Connector extension tools', 'the Legal-Connector tools packed inside this plugin'),
  @('reinstall this plugin (Legal-Massadit-All) in Claude Desktop, restart Claude Desktop completely and open a new conversation that runs on this computer; do not install the separate Legal-Connector extension together with it', 'reinstall this plugin (Legal-Massadit-All) in Claude Desktop, restart Claude Desktop completely and open a new conversation that runs on this computer; do not install the separate Legal-Connector extension together with it')
)
foreach ($f in "$plug\skills\legal-db\SKILL.md", "$plug\commands\legal-setup.md", "$plug\hooks\check-setup.ps1", "$plug\hooks\guard.ps1") {
  $c = Get-Content $f -Raw -Encoding UTF8; foreach ($r in $rep) { $c = $c.Replace($r[0], $r[1]) }
  $enc = if ($f -like '*.ps1') { $utf8bom } else { $utf8 }; [IO.File]::WriteAllText($f, $c, $enc)
}
# 5) README banner for the variant
$banner = @"
> **גרסת קובץ אחד (ניסוי) – `Legal-Massadit-All` $Version.** זו גרסה נפרדת של הפלאגין: חבילת התוסף `Legal-Connector.mcpb` כלולה בתוכה (לפי התיעוד: `mcpServers` ב-`plugin.json` מצביע על קובץ `.mcpb`), ולכן **מעלים קובץ אחד בלבד**. **אל תתקין אותה יחד עם התוסף או עם הפלאגין הרגיל `Legal-Massadit`** (ייווצרו כלים כפולים). הכלים נקראים כאן `$($prefix)legal_read`, `legal_preview`, `legal_apply`, `legal_setup_status`, `legal_list_users`, `legal_setup_apply`; הפקודה היא `/${pname}:legal-setup`. לפי התיעוד, שרת MCP של פלאגין נטען בשיחות שרצות על המחשב (לשונית Code עם סביבה Local, ו-Cowork מקומי), ולא בשיחות ענן. אם הוא לא נטען, ב-Claude Code אפשר לבדוק עם `/mcp`. בכל מקום בהמשך שכתוב "התוסף" או "Legal-Connector" – הכוונה לשרת הפנימי של הפלאגין הזה; סעיפי ההתקנה של ה-`.mcpb` לא רלוונטיים.

"@
foreach ($r in "$plug\README.md", "$stage\legal-massadit-marketplace\README.md") { $c = Get-Content $r -Raw -Encoding UTF8; $c = $c.Replace('# Legal-Massadit – פלאגין לעבודה עם ליגל מתוך Claude', "# Legal-Massadit-All – פלאגין לעבודה עם ליגל מתוך Claude`n`n$banner").Replace('/legal-massadit:legal-setup', "/${pname}:legal-setup"); [IO.File]::WriteAllText($r, $c, $utf8) }
# 6) checks: syntax, JSON, forbidden tokens, server layout
$problems = New-Object System.Collections.ArrayList
foreach ($f in Get-ChildItem $plug -Recurse -Filter *.ps1) { $e = $null; [void][System.Management.Automation.Language.Parser]::ParseFile($f.FullName, [ref]$null, [ref]$e); if ($e) { [void]$problems.Add("syntax error in $($f.Name)") } }
foreach ($f in Get-ChildItem $plug -Recurse -Filter *.json) { try { [void](Get-Content $f.FullName -Raw -Encoding UTF8 | ConvertFrom-Json) } catch { [void]$problems.Add("invalid JSON: $($f.Name)") } }
$deny = @('דרעי', 'איפרגן', 'כהן-בדיקה', 'בדיקתי', 'לקוח בדיקה', 'תיקיות אחסון', 'G:\', 'Users\User', 'TestCaseIds":')
foreach ($f in Get-ChildItem $plug -Recurse -File | Where-Object { $_.Extension -in '.md', '.json', '.ps1', '.html', '.txt' }) { $c = Get-Content $f.FullName -Raw -Encoding UTF8; foreach ($d in $deny) { if ($c.Contains($d)) { [void]$problems.Add("forbidden token '$d' in $($f.Name)") } } }
if (-not (Test-Path "$plug\tools\Setup-MasTmd.ps1")) { [void]$problems.Add('tools missing next to mcp') }
if ($problems.Count) { $problems | ForEach-Object { Write-Host "BUILD FAILED: $_" -ForegroundColor Red }; exit 1 }
# 7) zip: plugin at the zip root, forward-slash entries
Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem
$zip = Join-Path $OutDir "Legal-Massadit-All-$Version.zip"; if (Test-Path $zip) { Remove-Item $zip -Force }
$fs = [IO.File]::Open($zip, 'Create'); $za = New-Object System.IO.Compression.ZipArchive($fs, [System.IO.Compression.ZipArchiveMode]::Create)
$base = (Resolve-Path $plug).Path.TrimEnd('\')
foreach ($f in Get-ChildItem $plug -Recurse -File) { [void][System.IO.Compression.ZipFileExtensions]::CreateEntryFromFile($za, $f.FullName, $f.FullName.Substring($base.Length + 1).Replace('\', '/'), [System.IO.Compression.CompressionLevel]::Optimal) }
$za.Dispose(); $fs.Dispose()
$z = [System.IO.Compression.ZipFile]::OpenRead($zip); $names = @($z.Entries | ForEach-Object FullName); $z.Dispose()
if ($names -notcontains '.claude-plugin/plugin.json' -or $names -notcontains 'mcp/legal-mcp.ps1' -or $names -notcontains '.mcp.json') { Write-Host 'BUILD FAILED: zip layout' -ForegroundColor Red; exit 1 }
Remove-Item $stage -Recurse -Force
Write-Host "Variant built: $zip ($([math]::Round((Get-Item $zip).Length / 1KB)) KB)" -ForegroundColor Green
Write-Host "  plugin: $pname v$Version; MCP tools: ${prefix}legal_read ..."