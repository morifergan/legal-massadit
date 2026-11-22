<#
  Builds the Claude Desktop extension (.mcpb): a zip with manifest.json at its root + the restricted MCP server + the Legal tools.
      powershell -NoProfile -File "<...>\db-tools\Build-Mcpb.ps1" [-Version 1.1.1] [-OutDir <folder>]
  The official `mcpb` CLI (needs Node.js) is not used here; this script produces the same zip layout and checks the manifest itself.
#>
param([string]$Version = '1.2.0', [string]$OutDir = (Join-Path $PSScriptRoot 'dist'), [ValidateSet('DEV','PROD')][string]$Flavor = 'DEV', [string]$DevDb = 'C:\Timin\db-tools\work\MasTmd-acc-cal.mdb', [string]$AllowCases = '')
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Drawing, System.IO.Compression, System.IO.Compression.FileSystem
$here = $PSScriptRoot; $src = Join-Path $here 'plugin-src'
$stage = Join-Path $OutDir 'legal-connector-mcpb'
$nobom = New-Object System.Text.UTF8Encoding($false)
if (Test-Path $stage) { Remove-Item $stage -Recurse -Force }
New-Item -ItemType Directory -Force "$stage\mcp", "$stage\tools" | Out-Null
# manifest (version filled in)
$m = (Get-Content "$src\mcpb\manifest.json" -Raw -Encoding UTF8).Replace('__VERSION__', $Version)
[IO.File]::WriteAllText("$stage\manifest.json", $m, $nobom)
# the server version follows the build version
$mcpSrc = (Get-Content "$src\mcp\legal-mcp.ps1" -Raw -Encoding UTF8) -replace '\$serverVersion = ''[^'']*''', ('$serverVersion = ''' + $Version + '''')
[IO.File]::WriteAllText("$stage\mcp\legal-mcp.ps1", $mcpSrc, (New-Object System.Text.UTF8Encoding($true)))   # BOM: Windows PowerShell 5.1 reads the Hebrew text correctly
foreach ($t in 'Invoke-MasTmdWrite.ps1', 'Invoke-MasTmd.ps1', 'Setup-MasTmd.ps1') { Copy-Item (Join-Path $here $t) "$stage\tools\$t" }
# accounting module (reads, drafts, deal accounts) + its shared resolver; flavor.json decides which database it may open
foreach ($t in 'Invoke-MasTmdAcc.ps1', 'Invoke-MasTmdAccWrite.ps1', 'AccCommon.ps1') { Copy-Item (Join-Path $here "tools\$t") "$stage\tools\$t" }
$flv = [ordered]@{ flavor = $Flavor }; if ($Flavor -eq 'DEV') { $flv['db'] = $DevDb }
if ($AllowCases) { $flv['allowCases'] = @($AllowCases -split '[,; ]+' | Where-Object { $_ } | ForEach-Object { [int]$_ }) }
[IO.File]::WriteAllText("$stage\tools\flavor.json", ($flv | ConvertTo-Json), $nobom)
Copy-Item "$src\LICENSE" "$stage\LICENSE"
# 512x512 icon
$img = [System.Drawing.Image]::FromFile("$src\icon.png"); $bmp = New-Object System.Drawing.Bitmap 512, 512
$g = [System.Drawing.Graphics]::FromImage($bmp); $g.InterpolationMode = 'HighQualityBicubic'; $g.SmoothingMode = 'AntiAlias'; $g.DrawImage($img, 0, 0, 512, 512)
$bmp.Save("$stage\icon.png", [System.Drawing.Imaging.ImageFormat]::Png); $g.Dispose(); $bmp.Dispose(); $img.Dispose()
@'
# Legal-Connector - Claude Desktop extension (version $Version)

Install: Settings > Extensions, drag the .mcpb file in and confirm. Remove an older "Legal DB" extension first. Then quit Claude Desktop completely, reopen it and start a NEW conversation that runs on this computer (Code tab, Local environment).
Tools (full names): mcp__Legal-Connector__legal_read, legal_preview, legal_apply, legal_setup_status, legal_list_users, legal_setup_apply. Preview first, apply only after explicit approval.
First run: Claude asks the setup questions in the chat (work mode, Legal folder, user - picked from the users found in the Legal database -, VAT, backups) and saves them with legal_setup_apply. The settings live in the user's AppData, so they survive updates.
Windows only. Unofficial - not made or supported by the Legal vendor. Pair it with the Legal-Massadit plugin (skills + /legal-massadit:legal-setup).
'@ | Set-Content "$stage\README.md" -Encoding UTF8
# ---- checks
$problems = New-Object System.Collections.ArrayList
$mj = $null; try { $mj = Get-Content "$stage\manifest.json" -Raw -Encoding UTF8 | ConvertFrom-Json } catch { [void]$problems.Add('manifest.json is not valid JSON') }
if ($mj) {
  foreach ($k in 'manifest_version', 'name', 'version', 'description', 'author', 'server') { if ($null -eq $mj.$k) { [void]$problems.Add("manifest: missing '$k'") } }
  if (-not $mj.author.name) { [void]$problems.Add('manifest: author.name missing') }
  if ($mj.version -notmatch '^\d+\.\d+\.\d+') { [void]$problems.Add('manifest: version is not semver') }
  if (-not (Test-Path (Join-Path $stage $mj.server.entry_point))) { [void]$problems.Add('manifest: server.entry_point file missing') }
  if (-not (Test-Path (Join-Path $stage $mj.icon))) { [void]$problems.Add('manifest: icon file missing') }
}
foreach ($f in Get-ChildItem $stage -Recurse -Filter *.ps1) { $e = $null; [void][System.Management.Automation.Language.Parser]::ParseFile($f.FullName, [ref]$null, [ref]$e); if ($e) { [void]$problems.Add("syntax error in $($f.Name)") } }
$deny = @('דרעי', 'איפרגן', 'כהן-בדיקה', 'בדיקתי', 'לקוח בדיקה', 'תיקיות אחסון', 'G:\', 'Users\User')
foreach ($f in Get-ChildItem $stage -Recurse -File | Where-Object { $_.Extension -in '.md', '.json', '.ps1', '.txt' -or $_.Name -eq 'LICENSE' }) {
  $t = Get-Content $f.FullName -Raw -Encoding UTF8; foreach ($d in $deny) { if ($t.Contains($d)) { [void]$problems.Add("forbidden token '$d' in $($f.FullName.Substring($stage.Length + 1))") } }
}
if ($problems.Count) { $problems | ForEach-Object { Write-Host "BUILD FAILED: $_" -ForegroundColor Red }; exit 1 }
# ---- zip (.mcpb), forward-slash entry names, manifest at the root
$out = Join-Path $OutDir "Legal-Connector-$Version.mcpb"; if (Test-Path $out) { Remove-Item $out -Force }
$fs = [IO.File]::Open($out, 'Create'); $za = New-Object System.IO.Compression.ZipArchive($fs, [System.IO.Compression.ZipArchiveMode]::Create)
$base = (Resolve-Path $stage).Path.TrimEnd('\')
foreach ($f in Get-ChildItem $stage -Recurse -File) { [void][System.IO.Compression.ZipFileExtensions]::CreateEntryFromFile($za, $f.FullName, $f.FullName.Substring($base.Length + 1).Replace('\', '/'), [System.IO.Compression.CompressionLevel]::Optimal) }
$za.Dispose(); $fs.Dispose()
$z = [System.IO.Compression.ZipFile]::OpenRead($out); $names = @($z.Entries | ForEach-Object FullName); $z.Dispose()
if ($names -notcontains 'manifest.json') { Write-Host 'BUILD FAILED: manifest.json is not at the zip root' -ForegroundColor Red; exit 1 }
Write-Host "Extension built: $out ($([math]::Round((Get-Item $out).Length / 1KB)) KB)" -ForegroundColor Green
$names | ForEach-Object { "    $_" }
