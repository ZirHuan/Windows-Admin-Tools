# nemesISS - NemesIIS (CVE-2026-142748) check and hunt

Read-only PowerShell tools for the NemesIIS vulnerability (CVE-2026-142748) in
ASP.NET on IIS. All scripts are read-only, except `Install-NemesIISPatch.ps1`, which installs
updates and can restart the server.

| Script | Runs on | What it does |
|---|---|---|
| `Check-NemesIIS.ps1` | each IIS server, locally | Quick exposure check: IIS/ASP.NET installed, .NET version, `System.Web.dll` build, sites and app pools, latest KB, uptime, and where each site really logs. |
| `Check-NemesIIS-AD.ps1` | an admin machine with RSAT-AD and WinRM access | The same exposure check for all enabled server objects in AD, through WinRM. Writes a CSV report. |
| `Find-InternetFacingIIS.ps1` | an admin machine with WinRM access (RSAT-AD unless `-ComputerName` is used) | Evidence that servers are reachable from the internet: public client IPs in IIS and HTTPERR logs, public IPs on network cards, HTTP.sys ports. Searches one domain, several, or the whole forest. Writes a CSV report. |
| `Install-NemesIISPatch.ps1` | each server, locally | **Changes the server.** Downloads the December 2026 updates for this server from the Microsoft Update Catalog (OOB update + .NET CU for its .NET branch), checks each file against the catalog's hash, installs them with wusa and can restart. `-DownloadOnly` and `-Offline` for servers without internet. Windows Server 2016-2025 only. |
| `Hunt-NemesIIS.ps1` | each IIS server, locally | Hunts for published indicators in the IIS logs, the file system, the Security event log and the IIS configuration. Writes a report to the desktop. |
| `Find-NemesIISExploitAttempts.ps1` | each IIS server, locally | Follow-up when the hunt finds exploit traffic: **every** attempt (the hunt prints only 500) to a CSV with site, client IP, status and response size; flags small HTTP 200 responses (what a working probe returns); per-site baseline of normal 200 sizes; 4688 coverage and processes started by `w3wp.exe`; `System.Web.dll` build and hotfix dates; every other request from the IPs that got 200 (POST / script-file requests flagged); code and config files changed in the site folders. |

Run them in PowerShell started **as administrator**.

`Check-NemesIIS.ps1` and `Check-NemesIIS-AD.ps1` also report:

- **December 2026 KBs:** whether the out-of-band update of 10 December and the .NET CU for the
  server's .NET branch are installed, and whether a restart is pending.
- **Internet exposure:** the same evidence as `Find-InternetFacingIIS.ps1`. The AD report sorts
  vulnerable + internet-facing servers first (`Prio 1`).

## December 2026 KBs (Windows Server)

Read from the Microsoft Update Catalog on 2026-12-11. The list is in `lib/Dec2026Patch.block.ps1`.

| OS | OOB 2026-12-10 | .NET CU 2026-12 |
|---|---|---|
| Server 2025 (26100) | KB5143580 | 4.8.1: KB5137282 |
| Server 2022 (20348) | KB5143584 | 4.8.1: KB5137284, 4.8: KB5137287 (combined KB5139776) |
| Server 2019 (17763) | KB5143582 | 4.8: KB5137289, 4.7.2: KB5137290 (combined KB5139772) |
| Server 2016 (14393) | KB5143581 | 4.8: KB5137295 (4.6.2-4.7.2 come with the OS update) |

A later cumulative update replaces these in the installed-updates list. The scripts then report
"newer KB installed: verify".

## Internet exposure is evidence, not proof

PowerShell cannot see firewall or NAT rules. A server behind a reverse proxy or load balancer only
shows the proxy's internal IP in its logs, so check the proxy and the firewall publishing rules too.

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

## Editing the shared blocks

Shared code lives in `lib/<Name>.block.ps1` and is copied into each script that uses it,
between the `# >>> <Name> block` and `# <<< <Name> block` markers:

| Block | Used by |
|---|---|
| `IisLogLocation` | Check, Check-AD, Hunt, Find-InternetFacingIIS |
| `IisExposure` | Check, Check-AD, Find-InternetFacingIIS |
| `Dec2026Patch` | Check, Check-AD, Install-NemesIISPatch |

Edit only the file in `lib/`, then run `lib/Sync-Blocks.sh` to copy it into the scripts
(it also keeps the UTF-8 BOM).

See [CHANGELOG.md](CHANGELOG.md).
