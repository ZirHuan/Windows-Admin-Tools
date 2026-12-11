# nemesISS - NemesIIS (CVE-2026-142748) check and hunt

Read-only PowerShell tools for the NemesIIS vulnerability (CVE-2026-142748) in
ASP.NET on IIS. None of the scripts change anything on the servers they inspect.

| Script | Runs on | What it does |
|---|---|---|
| `Check-NemesIIS.ps1` | each IIS server, locally | Quick exposure check: IIS/ASP.NET installed, .NET version, `System.Web.dll` build, sites and app pools, latest KB, uptime, and where each site really logs. |
| `Check-NemesIIS-AD.ps1` | an admin machine with RSAT-AD and WinRM access | The same exposure check for all enabled server objects in AD, through WinRM. Writes a CSV report. |
| `Hunt-NemesIIS.ps1` | each IIS server, locally | Hunts for published indicators in the IIS logs, the file system, the Security event log and the IIS configuration. Writes a report to the desktop. |

Run them in PowerShell started **as administrator**.

## Fixed builds used by the version comparison

| .NET branch | Fixed `System.Web.dll` build |
|---|---|
| 4.6.2 - 4.7.2 | 4.7.4152.0 |
| 4.8 | 4.8.4813.0 |
| 4.8.1 | 4.8.9366.0 |

These are the values in the scripts (sources are named in each script's header). Check them
against the Microsoft advisory before relying on them. The KB check is the reliable check.
.NET 3.5 (v2.0 app pools) is **not** covered by the version comparison.

## Log locations

All three scripts share one block that finds the log directories IIS really writes to
(site and siteDefaults settings, central logging, shared configuration, HTTP.sys
HTTPERR). It warns when a directory looks wrong: missing, empty, stale while the site
runs, logging off, ETW only, non-W3C format, missing URI fields, or W3SVC folders that
belong to no site. **Any such warning means the log hunt may have missed attack traffic.**

No hit from `Hunt-NemesIIS.ps1` is not proof of a clean server.

## PowerShell 7

In PowerShell 7 the `WebAdministration` module only loads through a compatibility
session that has no `IIS:` drive. `Check-NemesIIS.ps1` and `Hunt-NemesIIS.ps1`
therefore re-run themselves in Windows PowerShell 5.1 with the same parameters.

## Editing the shared block

The log-location block is copied into all three scripts between the
`# >>> IisLogLocation block` and `# <<< IisLogLocation block` markers. Edit
`lib/IisLogLocation.block.ps1` only, then run `lib/Sync-IisLogBlock.sh` to copy it
into the scripts (it also keeps the UTF-8 BOM).

See [CHANGELOG.md](CHANGELOG.md).
