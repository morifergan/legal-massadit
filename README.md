# Legal-Massadit

Plugin + connector for working with the Legal (ליגל) law-office software from Claude (Windows, Claude Desktop Code tab / Claude Code).
Unofficial. **This repository is private on purpose**: the tools carry the Legal database password that is built into the installation, and the build scripts carry the list of office-specific words that must never reach a customer package. Do not make it public without removing both.

## What is here
| path | what |
|---|---|
| `plugin-src/` | the plugin: skills (`legal-db`, `legal-organize-client`, `legal-accounting`), hooks, setup command, docs, and the connector server (`mcp/legal-mcp.ps1`, `mcpb/manifest.json`) |
| `Invoke-MasTmd*.ps1`, `Setup-MasTmd.ps1`, `Verify-Relations.ps1` | the Legal tools (write, read, setup) |
| `tools/` | accounting module: `Invoke-MasTmdAcc.ps1` (reads and reports), `Invoke-MasTmdAccWrite.ps1` (drafts, deal account), `AccCommon.ps1`, `Acc-Snapshot.ps1`, `Acc-Render.ps1` |
| `tests/` | test suites (run on copies of the database only) |
| `Build-*.ps1` | package builders |
| `.claude-plugin/marketplace.json` + `plugins/legal-massadit-all/` | the installable plugin (plugin + connector in one), used by the Claude marketplace |
| Releases | the built packages of every version (`.zip`, `.mcpb`) |

## Install and update (Claude marketplace)
In Claude Code / the Code tab: `/plugin marketplace add morifergan/legal-massadit`, then install `legal-massadit-all`. The repository is private, so git must be signed in on that computer (`gh auth login`, then `gh auth setup-git`). A new version is picked up when `version` in `.claude-plugin/marketplace.json` and the plugin changes (the update script below does both).

## Flavors
* `DEV`: the accounting module reads and writes only a COPY of the database (`tools/flavor.json` names it). Every accounting result starts with a `[DEV]` line. Other (older) actions work as before.
* `PROD`: the accounting module works on the live database from the user's Legal settings (reads freely, writes drafts only through preview + approval).

## Publish a new version (always through a pull request)
Every update of the connector or the plugin goes to this repository through a branch, a pull request and a merge, never a direct push to `main`. An update that is not merged and version-bumped is not published and not installed.
```powershell
.\Publish-Update.ps1 -Version 1.2.0 -Flavor PROD     # sync from db-tools, build, bump the marketplace version, open a PR, merge it, tag, create the release
```
Needs `gh` signed in. The version must go up on every publish (the automatic update happens only then). Databases, backups and settings are never included (see `.gitignore`).
## Build only
`Build-Plugin-OneFile.ps1 -Version x.y.z -Flavor DEV|PROD` (plugin + connector in one zip), `Build-Mcpb.ps1` (the connector alone), `Build-Plugin.ps1` (plugin alone).