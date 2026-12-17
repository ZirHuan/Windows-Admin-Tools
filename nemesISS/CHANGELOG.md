# Changelog - nemesISS

Format based on [Keep a Changelog](https://keepachangelog.com/). Versions follow
[Semantic Versioning](https://semver.org/). Git tags: `nemesiss-vX.Y.Z`.

## [1.3.0] - 2026-12-17

### Added
- `Find-NemesIISExploitAttempts.ps1` 1.1.0:
  - Section 6: every other request from the client IPs whose exploit attempt got HTTP 200
    (`followup-requests.csv`). POST/PUT and requests for script files (.aspx/.ashx/.cshtml/...)
    that got 200 are flagged - that is how an upload or a web shell shows up after a working probe.
  - Section 7: code and config files created or changed in the site folders since `-Since`
    (`site-files-changed.csv`). Script-type files whose name occurs only once are listed in the
    report; files a deployment writes again in every release copy are not.

### Tested
- Windows Server 2022 test bench with IIS, Windows PowerShell 5.1: synthetic log with two IPs that
  got 200 (one followed by a POST to an .ashx and a GET of an .aspx, both flagged; another IP's
  normal POST ignored) and a planted .aspx next to two release copies of one .cshtml (only the
  .aspx listed).

## [1.2.0] - 2026-12-17

### Added
- `Find-NemesIISExploitAttempts.ps1` (1.0.0): lists every exploit attempt (X-Marker /
  `Shared Sub New` payload, WinSxS `aspnet_webadmin` path) per site with status, response size
  and client IP in a CSV. Flags HTTP 200 responses under 1500 bytes - a working probe ends the
  response right after setting the marker header, so a 200 the size of a normal page means the
  application answered with its own page. Per-site baseline of normal 200 sizes, oldest 4688
  event and processes started by `w3wp.exe`, `System.Web.dll` build and hotfix install dates.
  Reads the `#Fields` header of each log and handles payloads with spaces and U+2028 in the URI.

### Tested
- Windows Server 2022 test bench, Windows PowerShell 5.1, synthetic W3C log with payload lines
  (302 on port 80, 200 normal size, 200 small, 404, one attempt before `-Since`): all four
  in-window attempts found, the small 200 flagged, the old one excluded, baseline correct.

## [1.1.0] - 2026-12-11

### Added
- `Find-InternetFacingIIS.ps1`: evidence that servers are reachable from the internet (public
  client IPs in IIS and HTTPERR logs, public NIC addresses, HTTP.sys ports). One domain, several,
  the whole forest, or a list of servers (`-ComputerName`).
- `Install-NemesIISPatch.ps1`: downloads and installs the December 2026 updates for Windows Server
  2016-2025 from the Microsoft Update Catalog. Each file is checked against the catalog's hash.
  `-DownloadOnly`, `-Offline`, exit codes 0 / 3010 / 1641 / 1 / 2. The first nemesISS script
  that changes the server.
- `Check-NemesIIS.ps1` and `Check-NemesIIS-AD.ps1`: December 2026 KB check (OOB + .NET CU for the
  server's .NET branch, pending restart) and internet-exposure evidence. The AD report sorts
  vulnerable + internet-facing servers first (`Prio`).
- Shared blocks `lib/IisExposure.block.ps1` and `lib/Dec2026Patch.block.ps1`.

### Changed
- `lib/Sync-IisLogBlock.sh` replaced by `lib/Sync-Blocks.sh`, which syncs every `lib/*.block.ps1`.

### Fixed
- `Check-NemesIIS.ps1` compared .NET 4.6.2-4.7.2 servers against the 4.8 fixed build, so a
  patched 4.7.2 server was reported as not patched. It now uses 4.7.4152.0, like the AD check.

## [1.0.0] - 2026-12-11

### Added
- `Check-NemesIIS.ps1`: per-server exposure check.
- `Check-NemesIIS-AD.ps1`: exposure check for all enabled servers in AD, via WinRM, with CSV report.
- `Hunt-NemesIIS.ps1`: read-only hunt for published indicators.
- Shared log-location block (`lib/IisLogLocation.block.ps1`) in all three scripts, with
  warnings when a log directory looks wrong. Kept in step by `lib/Sync-IisLogBlock.sh`.
- `Check-NemesIIS.ps1` and `Hunt-NemesIIS.ps1` re-run themselves in Windows PowerShell 5.1
  when started in PowerShell 7, where the `IIS:` drive is not available.

### Tested
- Windows Server 2022 test bench, Windows PowerShell 5.1 and PowerShell 7: 10 log-configuration
  scenarios (default and site-level directories, siteDefaults, central W3C logging before and
  after an IIS restart, logging off, IIS format, ETW only, missing URI fields, `dontLog`, stale
  directory). The hunt found the test request in every scenario in both engines.
