# Changelog - Inventory

## Invoke-ServerInventory.ps1

### 1.0.0 - 2026-12-15

Initial version. Read-only first-pass inventory of Windows Server 2016+:

- Targets from `-ComputerName`, from AD (enabled, active `Windows Server*` objects), or the
  local machine off-domain. WinRM fan-out with `-ThrottleLimit`; local machine in-process.
- Sections AD, UPDATES, SERVICES, SOFTWARE, FEATURES, EVENTS, DEFENDER, CERTS (each skippable).
- Output: `REPORT.md` (AI/human hand-off), CSVs per area, `raw\<server>.json`.
- Collector returns one JSON string per server so nothing is lost to remoting serialization
  depth; dates are emitted without a `T` so PowerShell 7 `ConvertFrom-Json` keeps them as text.

Tested 2026-12-15:
- Standalone Server 2022 on Windows PowerShell 5.1 and PowerShell 7.4 (local mode).
- AD lab, Server 2022 (one DC, one member CA, one RDS host): run from the RDS host as SYSTEM
  with `-Credential`; AD discovery, DC detection, FSMO, replication check and WinRM
  collection from all three servers verified.
- Fixed during testing: report helper was named `Md`, which is a built-in alias for `mkdir`
  (aliases win over functions) - renamed; `StateRepository` added to the benign
  auto-stopped list; Unicode direction marks stripped from event messages.
