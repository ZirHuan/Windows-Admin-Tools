# Changelog - nemesISS

Format based on [Keep a Changelog](https://keepachangelog.com/). Versions follow
[Semantic Versioning](https://semver.org/). Git tags: `nemesiss-vX.Y.Z`.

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
