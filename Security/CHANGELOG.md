# Changelog - Security tools

## Invoke-RansomwareTriage

### 1.2.0 - 2026-12-17
- KEY FINDINGS block at the top of SUMMARY.txt: one line per check, `[!]` when there is
  something to look at.
- New executables are checked for an Authenticode signature; files that are not
  Microsoft-signed, or sit in odd places (Users\Public, ProgramData root, Temp), are listed first.
- Group membership events (4728/4732/4756) report the MEMBER that was added, not the group.
- Scheduled tasks: tasks under \Microsoft\ are only listed when created in the window with an
  odd-path or LOLBin command (Windows Update and Defender no longer flood the list).
- PowerShell 400 events show the host command line only, without the script's own runs.
- `-RansomExtension` (default `.sorry`).
- Tested on Windows Server 2022 (PS 5.1) and a lab domain controller with planted artefacts
  (ransom files and note, tools in Users\Public, service, task, Defender exclusion, new admin /
  Domain Admin, GPO, NETLOGON script, failed logons): every one flagged.

### 1.1.1 - 2026-12-17
- Fix: "Argument types do not match" when the summary was built on a server without SQL
  Server. Cause: `@()` around an EMPTY generic List passed as a parameter throws in
  Windows PowerShell 5.1 (PowerShell 7 does not). Grouping no longer uses Group-Object either.

### 1.1.0 - 2026-12-17
- Domain controller mode (automatic): AD users created / password set in the window,
  privileged group members, changed groups, new computers, GPOs and SYSVOL files changed in
  the window (copied), krbtgt / Administrator, 4768 and directory-change events.
- `-SuspectAccount`: logon/auth timeline for one or more accounts.

### 1.0.1 - 2026-12-17
- Ransom note search includes `.md` files.

### 1.0.0 - 2026-12-17
- Initial release. Read-only, offline triage of a ransomware-hit Windows Server: logon / RDP /
  failed logon events, account and group changes, service and task installs, log clearing,
  Defender, PowerShell, persistence (services, tasks, Run keys, IFEO, WMI), users and profiles,
  file sweep (extension timeline, ransom notes, new executables, attacker tool names),
  SQL Server ERRORLOG, IIS logs, raw .evtx export. Output folder + zip with SHA256.

## Get-FailedLogonReport

### 1.0.2 - 2026-11-17
- Fix: crashed with "The property '#text' cannot be found" on 4625 events that
  contain empty `<Data/>` fields (StrictMode). EventData now read via
  namespace-agnostic XPath + InnerText.

### 1.0.1 - 2026-11-17
- Performance: 1.0.0 crawled on servers with many 4625 events (array `+=` and a
  per-event pipeline scan in correlation were both quadratic). Now List[object] +
  single-pass two-pointer correlation, progress output every 2000 events.
- New `-MaxEvents` to cap how many of the newest 4625 events are read.

### 1.0.0 - 2026-11-17
- Initial release. Summarises Security 4625 failed logons and recovers the source IP
  that 4625 leaves blank for NTLM/NLA logons, using RdpCoreTS/Operational events
  131 (connection accepted) and 140 (bad credentials).
- Time-based correlation of blank-IP 4625 to RDP connects (marked "probable").
- Live 3389/445 sessions, NLA state, firewall logging state; `-EnableFirewallLog` switch.
- PowerShell 3.0+ (Windows Server 2012 / 2012 R2).
