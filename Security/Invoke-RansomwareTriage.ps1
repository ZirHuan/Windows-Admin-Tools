<#
.SYNOPSIS
    Offline ransomware triage for a Windows Server. Read-only evidence collection.

.DESCRIPTION
    Collects what is needed to find the initial access vector and the account used:
      - RDP / logon events (4624, 4625, 4648, 4778/4779, 1149, LSM 21-25, RdpCoreTS 131/140)
      - account and group changes, service and task installs, log clearing
      - Defender detections and tampering, PowerShell logging, WMI persistence
      - persistence: services, scheduled tasks (XML), Run keys, IFEO / accessibility backdoors
      - local users, Administrators / Remote Desktop Users, user profiles (creation time)
      - file system sweep: encryption timeline per extension, ransom notes,
        executables/scripts/webshells created since StartDate, known attacker tools
      - SQL Server ERRORLOG (Visma) failed logins and xp_cmdshell changes, IIS logs
      - raw .evtx export of the key logs for offline analysis (Hayabusa / Chainsaw)

    Changes NOTHING on the system: no services, no config, no deletes.
    Run elevated. Write the output to a USB drive, not to the victim disk.

.PARAMETER StartDate
    Start of the investigation window. Default: 30 days back. Pick it well before the
    suspected encryption date; attackers are often inside 1-3 weeks before encrypting.

.PARAMETER OutRoot
    Folder the IR_<host>_<time> output folder is created in. Default: the script folder.

.PARAMETER SkipFileScan
    Skip the full-disk file sweep (it can take 10-60 min on large data disks).

.PARAMETER MaxEventsPerQuery
    Cap per event query. Default 300000.

.PARAMETER RansomExtension
    Extension the ransomware appends (default .sorry). Counted in KEY FINDINGS.

.PARAMETER SuspectAccount
    One or more account names (sam name, DOMAIN\ prefix allowed). Every logon/auth event
    for them is pulled into its own timeline - on a DC this shows every machine and IP
    the account authenticated from (4624/4768/4776).

    On a domain controller (detected automatically) extra checks run: AD users created or
    password-reset in the window, privileged group members, changed groups, new computers,
    GPOs and SYSVOL files modified in the window, krbtgt/Administrator, directory-change events.

.EXAMPLE
    powershell.exe -ExecutionPolicy Bypass -File E:\Invoke-RansomwareTriage.ps1 -StartDate 2026-11-15 -OutRoot E:\

.NOTES
    Version : 1.2.0
    Target  : Windows Server 2012 R2 - 2025, Windows PowerShell 5.1 (works on PS 7).
    Encoding: pure ASCII + UTF-8 BOM.
#>
[CmdletBinding()]
param(
    [datetime]$StartDate = (Get-Date).AddDays(-30),
    [string]$OutRoot = $PSScriptRoot,
    [switch]$SkipFileScan,
    [int]$MaxEventsPerQuery = 300000,
    [string[]]$SuspectAccount,
    [string]$RansomExtension = '.sorry'
)

$ErrorActionPreference = 'Continue'
$ProgressPreference    = 'SilentlyContinue'
$ScriptVersion         = '1.2.0'

if (-not $OutRoot) { $OutRoot = (Get-Location).Path }
$stamp = Get-Date -Format 'yyyyMMdd-HHmmss'
$Out   = Join-Path $OutRoot ('IR_{0}_{1}' -f $env:COMPUTERNAME, $stamp)
foreach ($d in @('', 'evtx', 'events', 'system', 'persistence', 'files', 'logs', 'users', 'dc')) {
    New-Item -ItemType Directory -Path (Join-Path $Out $d) -Force | Out-Null
}

$Summary = New-Object System.Collections.Generic.List[string]

# ---------------------------------------------------------------- helpers
function Write-Step {
    param([string]$Message)
    $line = '[{0}] {1}' -f (Get-Date -Format 'HH:mm:ss'), $Message
    Write-Host $line -ForegroundColor Cyan
    Add-Content -Path (Join-Path $Out 'collection.log') -Value $line
}

function Add-Sum { param([string]$Line) $Summary.Add($Line) }

function Add-Section {
    param([string]$Title, $Rows, [int]$Top = 25)
    Add-Sum ''
    Add-Sum ('=== ' + $Title + ' ===')
    $arr = @($Rows | Where-Object { $_ -ne $null })
    if ($arr.Count -eq 0) { Add-Sum '(none)'; return }
    $txt = $arr | Select-Object -First $Top | Format-Table -AutoSize -Wrap | Out-String -Width 400
    Add-Sum $txt.TrimEnd()
    if ($arr.Count -gt $Top) { Add-Sum ('... {0} more rows, see CSV' -f ($arr.Count - $Top)) }
}

function Save-Csv {
    param($Rows, [string]$Rel)
    $p = Join-Path $Out $Rel
    $arr = @($Rows | Where-Object { $_ -ne $null })
    if ($arr.Count -gt 0) { $arr | Export-Csv -Path $p -NoTypeInformation -Encoding UTF8 }
    else { Set-Content -Path $p -Value '(no rows)' -Encoding UTF8 }
}

function Save-Cmd {
    param([string]$Rel, [scriptblock]$Block)
    $p = Join-Path $Out $Rel
    try { & $Block 2>&1 | Out-File -FilePath $p -Encoding UTF8 -Width 4096 }
    catch { ('ERROR: ' + $_.Exception.Message) | Out-File -FilePath $p -Encoding UTF8 }
}

function ConvertTo-CleanIP {
    param([string]$Ip)
    if (-not $Ip -or $Ip -eq '-') { return '' }
    $Ip = $Ip.Trim()
    if ($Ip -match '^\[(.+)\]:\d+$') { $Ip = $Matches[1] }
    elseif ($Ip -match '^(\d{1,3}(\.\d{1,3}){3}):\d+$') { $Ip = $Matches[1] }
    $Ip = $Ip -replace '^::ffff:', ''
    return $Ip
}

function Test-PublicIP {
    param([string]$Ip)
    if (-not $Ip -or $Ip -eq '-' -or $Ip -eq 'LOCAL') { return $false }
    $Ip = ($Ip -split '%')[0]
    if ($Ip -match '^(10\.|127\.|0\.|169\.254\.|192\.168\.|172\.(1[6-9]|2\d|3[01])\.)') { return $false }
    if ($Ip -match '^(::1$|::$|fe80:|fc|fd)') { return $false }
    if ($Ip -match '^\d{1,3}(\.\d{1,3}){3}$' -or $Ip -match ':') { return $true }
    return $false
}

function Get-First {
    param([hashtable]$H, [string[]]$Keys)
    foreach ($k in $Keys) {
        if ($H.ContainsKey($k)) {
            $v = [string]$H[$k]
            if ($v -and $v -ne '-') { return $v }
        }
    }
    return ''
}

$script:SidCache = @{}
function Resolve-Sid {
    param([string]$Sid)
    if (-not $Sid) { return '' }
    if ($script:SidCache.ContainsKey($Sid)) { return $script:SidCache[$Sid] }
    $n = $Sid
    try { $n = ((New-Object System.Security.Principal.SecurityIdentifier($Sid)).Translate([System.Security.Principal.NTAccount]).Value -split '\\')[-1] } catch { }
    $script:SidCache[$Sid] = $n
    return $n
}

function ConvertFrom-EventRecord {
    param($Ev)
    $d = @{}
    try {
        $x = [xml]$Ev.ToXml()
        foreach ($sec in $x.DocumentElement.ChildNodes) {
            if ($sec.LocalName -eq 'EventData') {
                $i = 0
                foreach ($n in $sec.ChildNodes) {
                    if ($n.NodeType -ne 'Element') { continue }
                    $nm = $n.GetAttribute('Name')
                    if (-not $nm) { $nm = 'Data' + $i }
                    $d[$nm] = $n.InnerText
                    $i++
                }
            }
            elseif ($sec.LocalName -eq 'UserData') {
                foreach ($c in $sec.ChildNodes) {
                    foreach ($n in $c.ChildNodes) {
                        if ($n.NodeType -eq 'Element') { $d[$n.LocalName] = $n.InnerText }
                    }
                }
            }
        }
    } catch { }

    $detail = ($d.GetEnumerator() | Sort-Object Name | ForEach-Object {
        '{0}={1}' -f $_.Name, (([string]$_.Value) -replace '\s+', ' ')
    }) -join ' | '
    if ($detail.Length -gt 30000) { $detail = $detail.Substring(0, 30000) + ' ...[truncated]' }

    $acct = Get-First $d @('TargetUserName', 'User', 'Param1', 'AccountName', 'UserName', 'SubjectUserName')
    $grp  = ''
    if ($Ev.Id -in @(4728, 4729, 4732, 4733, 4756, 4757)) {
        # group membership change: TargetUserName is the GROUP - report the MEMBER as Account
        $grp = $acct
        $msid = Get-First $d @('MemberSid')
        $mn   = Get-First $d @('MemberName')
        $acct = Resolve-Sid $msid
        if ((-not $acct -or $acct -eq $msid) -and $mn -match '^CN=([^,]+)') { $acct = $Matches[1] }
    }

    [pscustomobject]@{
        TimeCreated = $Ev.TimeCreated.ToString('yyyy-MM-dd HH:mm:ss')
        LogName     = $Ev.LogName
        Id          = $Ev.Id
        Account     = $acct
        Group       = $grp
        Domain      = Get-First $d @('TargetDomainName', 'Param2', 'SubjectDomainName', 'Domain')
        SourceIP    = ConvertTo-CleanIP (Get-First $d @('IpAddress', 'Address', 'Param3', 'ClientAddress', 'ClientIP', 'SourceAddress'))
        LogonType   = Get-First $d @('LogonType')
        Workstation = Get-First $d @('WorkstationName', 'Workstation', 'ClientName')
        AuthPackage = Get-First $d @('AuthenticationPackageName', 'LmPackageName')
        Subject     = Get-First $d @('SubjectUserName')
        Detail      = $detail
    }
}

function Get-Events {
    param([string]$LogName, [int[]]$Ids, [string]$OutFile)
    $filter = @{ LogName = $LogName; StartTime = $StartDate }
    if ($Ids) { $filter['Id'] = $Ids }
    $ev = @()
    try {
        $ev = @(Get-WinEvent -FilterHashtable $filter -MaxEvents $MaxEventsPerQuery -ErrorAction Stop)
    } catch {
        if ($_.Exception.Message -notmatch 'No events were found') {
            Write-Step ('  {0}: {1}' -f $LogName, $_.Exception.Message)
        }
    }
    $rows = @($ev | ForEach-Object { ConvertFrom-EventRecord $_ })
    Save-Csv $rows ('events\' + $OutFile)
    Write-Step ('  {0} [{1}] -> {2} rows' -f $LogName, ($Ids -join ','), $rows.Count)
    if ($rows.Count -ge $MaxEventsPerQuery) {
        Add-Sum ('WARNING: {0} {1} hit the {2} event cap - oldest events in the window are missing.' -f $LogName, ($Ids -join ','), $MaxEventsPerQuery)
    }
    return ,$rows
}

function Get-Stats {
    param($Rows, [string[]]$Props)
    # Plain hashtable grouping: Group-Object on PS 5.1 can throw
    # "Argument types do not match"; and @() around an EMPTY generic List
    # passed as a parameter throws the same error - so iterate $Rows directly.
    $h = @{}
    if ($null -eq $Rows) { return }
    foreach ($r in $Rows) {
        if ($null -eq $r) { continue }
        $key = (@(foreach ($p in $Props) { [string]$r.$p })) -join ', '
        $g = $h[$key]
        if ($null -eq $g) {
            $g = @{ N = 0; First = ''; Last = ''; IP = [string]$r.SourceIP }
            $h[$key] = $g
        }
        $g.N++
        $t = [string]$r.TimeCreated
        if (-not $g.First -or $t -lt $g.First) { $g.First = $t }
        if (-not $g.Last -or $t -gt $g.Last) { $g.Last = $t }
    }
    $res = foreach ($k in @($h.Keys)) {
        [pscustomobject]@{
            Count  = $h[$k].N
            Key    = $k
            Public = (Test-PublicIP $h[$k].IP)
            First  = $h[$k].First
            Last   = $h[$k].Last
        }
    }
    @($res) | Sort-Object Count -Descending
}

function Get-RegValues {
    param([string]$Path)
    $k = $null
    try { $k = Get-Item -LiteralPath $Path -ErrorAction Stop } catch { return }
    foreach ($n in $k.GetValueNames()) {
        [pscustomobject]@{ Key = $Path; Name = $n; Value = [string]$k.GetValue($n) }
    }
}

function Copy-Evidence {
    param([string]$Source, [string]$DestRel, [string]$ListRel)
    $dest = Join-Path $Out $DestRel
    New-Item -ItemType Directory -Path $dest -Force | Out-Null
    $items = @(Get-ChildItem -LiteralPath $Source -Recurse -File -Force -ErrorAction SilentlyContinue)
    $list = foreach ($f in $items) {
        $h = ''
        try { $h = (Get-FileHash -LiteralPath $f.FullName -Algorithm SHA256 -ErrorAction Stop).Hash } catch { }
        $rel = $f.FullName.Substring($Source.Length).TrimStart('\')
        $target = Join-Path $dest $rel
        New-Item -ItemType Directory -Path (Split-Path $target -Parent) -Force | Out-Null
        $ok = $true
        try { Copy-Item -LiteralPath $f.FullName -Destination $target -Force -ErrorAction Stop } catch { $ok = $false }
        [pscustomobject]@{
            FullName = $f.FullName; Length = $f.Length
            Created  = $f.CreationTime.ToString('yyyy-MM-dd HH:mm:ss')
            Modified = $f.LastWriteTime.ToString('yyyy-MM-dd HH:mm:ss')
            SHA256   = $h; Copied = $ok
        }
    }
    if ($ListRel) { Save-Csv $list $ListRel }
}

# ---------------------------------------------------------------- start
$isAdmin = ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole(
    [Security.Principal.WindowsBuiltInRole]::Administrator)

$tz = ''
try { $tz = (Get-TimeZone).Id } catch { $tz = (& tzutil /g) }

Add-Sum ('RANSOMWARE TRIAGE SUMMARY  (Invoke-RansomwareTriage.ps1 v{0})' -f $ScriptVersion)
Add-Sum ('Host           : {0}' -f $env:COMPUTERNAME)
Add-Sum ('Collected      : {0} local time' -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'))
Add-Sum ('Time zone      : {0}   (ALL times in this report are server local time)' -f $tz)
Add-Sum ('Window from    : {0}' -f $StartDate.ToString('yyyy-MM-dd HH:mm:ss'))
Add-Sum ('Elevated       : {0}' -f $isAdmin)
Add-Sum ('Run by         : {0}\{1}' -f $env:USERDOMAIN, $env:USERNAME)
$isDC = $false
try { $isDC = ((Get-CimInstance Win32_ComputerSystem -ErrorAction Stop).DomainRole -ge 4) } catch { }
Add-Sum ('Domain ctrl    : {0}' -f $isDC)
if ($SuspectAccount) { Add-Sum ('Suspect acct   : {0}' -f ($SuspectAccount -join ', ')) }
if ($RansomExtension -and -not $RansomExtension.StartsWith('.')) { $RansomExtension = '.' + $RansomExtension }
Add-Sum ('Ransom ext     : {0}' -f $RansomExtension)
$hdrEnd = $Summary.Count
$execPriority = @()
if (-not $isAdmin) {
    Write-Warning 'NOT elevated: the Security log and many items will be missing. Re-run as Administrator.'
    Add-Sum 'WARNING: not elevated - Security log and several sources were NOT collected.'
}
Write-Step ('Output: ' + $Out)

# ---------------------------------------------------------------- 1. volatile state first
Write-Step 'Volatile state (sessions, processes, network)'
Save-Cmd 'system\qwinsta.txt'        { qwinsta }
Save-Cmd 'system\quser.txt'          { quser }
Save-Cmd 'system\netstat-anob.txt'   { netstat -anob }
Save-Cmd 'system\ipconfig-all.txt'   { ipconfig /all }
Save-Cmd 'system\dnscache.txt'       { ipconfig /displaydns }
Save-Cmd 'system\arp.txt'            { arp -a }
Save-Cmd 'system\route.txt'          { route print }
Save-Cmd 'system\net-share.txt'      { net share }
Save-Cmd 'system\net-session.txt'    { net session }
Save-Cmd 'system\net-use.txt'        { net use }
Save-Cmd 'system\tasklist-v.txt'     { tasklist /v }
Save-Cmd 'system\tasklist-svc.txt'   { tasklist /svc }

$procs = @(Get-CimInstance Win32_Process -ErrorAction SilentlyContinue | ForEach-Object {
    $owner = ''
    try {
        $o = Invoke-CimMethod -InputObject $_ -MethodName GetOwner -ErrorAction Stop
        if ($o.User) { $owner = $o.Domain + '\' + $o.User }
    } catch { }
    $hash = ''
    if ($_.ExecutablePath -and $_.ExecutablePath -notmatch '(?i)^[a-z]:\\windows\\') {
        try { $hash = (Get-FileHash -LiteralPath $_.ExecutablePath -Algorithm SHA256 -ErrorAction Stop).Hash } catch { }
    }
    $created = ''
    if ($_.CreationDate) { $created = $_.CreationDate.ToString('yyyy-MM-dd HH:mm:ss') }
    [pscustomobject]@{
        Created = $created; ProcessId = $_.ProcessId; ParentProcessId = $_.ParentProcessId
        Name = $_.Name; Owner = $owner; ExecutablePath = $_.ExecutablePath
        CommandLine = $_.CommandLine; SHA256 = $hash
    }
})
Save-Csv $procs 'system\processes.csv'
$susProc = @($procs | Where-Object {
    ($_.ExecutablePath -and $_.ExecutablePath -notmatch '(?i)^[a-z]:\\(windows|program files|program files \(x86\))\\') -or
    ($_.CommandLine -match '(?i)(-enc |-encodedcommand|frombase64|downloadstring|iex|invoke-webrequest|bitsadmin|certutil.+-urlcache|vssadmin.+delete|wmic.+shadowcopy|bcdedit|wbadmin.+delete|cipher /w)')
})

# ---------------------------------------------------------------- 2. system info
Write-Step 'System info, RDP config, Defender'
Save-Cmd 'system\systeminfo.txt' { systeminfo }
Save-Csv (Get-HotFix -ErrorAction SilentlyContinue | Select-Object HotFixID, Description, InstalledOn, InstalledBy) 'system\hotfixes.csv'
Save-Cmd 'system\vss-shadows.txt'      { vssadmin list shadows }
Save-Cmd 'system\vss-shadowstorage.txt' { vssadmin list shadowstorage }
Save-Cmd 'system\firewall-profiles.txt' { netsh advfirewall show allprofiles }
Save-Cmd 'system\firewall-rules.txt'    { netsh advfirewall firewall show rule name=all verbose }

$cfg = New-Object System.Collections.Generic.List[object]
$cfgPaths = @(
    'Registry::HKEY_LOCAL_MACHINE\SYSTEM\CurrentControlSet\Control\Terminal Server',
    'Registry::HKEY_LOCAL_MACHINE\SYSTEM\CurrentControlSet\Control\Terminal Server\WinStations\RDP-Tcp',
    'Registry::HKEY_LOCAL_MACHINE\SOFTWARE\Policies\Microsoft\Windows NT\Terminal Services',
    'Registry::HKEY_LOCAL_MACHINE\SYSTEM\CurrentControlSet\Control\Lsa',
    'Registry::HKEY_LOCAL_MACHINE\SYSTEM\CurrentControlSet\Control\SecurityProviders\WDigest',
    'Registry::HKEY_LOCAL_MACHINE\SOFTWARE\Microsoft\Windows\CurrentVersion\Policies\System',
    'Registry::HKEY_LOCAL_MACHINE\SOFTWARE\Policies\Microsoft\Windows Defender',
    'Registry::HKEY_LOCAL_MACHINE\SOFTWARE\Policies\Microsoft\Windows Defender\Real-Time Protection',
    'Registry::HKEY_LOCAL_MACHINE\SOFTWARE\Microsoft\Windows Defender\Exclusions\Paths',
    'Registry::HKEY_LOCAL_MACHINE\SOFTWARE\Microsoft\Windows Defender\Exclusions\Processes',
    'Registry::HKEY_LOCAL_MACHINE\SOFTWARE\Microsoft\Windows Defender\Exclusions\Extensions'
)
foreach ($p in $cfgPaths) { foreach ($r in @(Get-RegValues $p)) { $cfg.Add($r) } }
Save-Csv $cfg 'system\security-config-registry.csv'

$rdpKeyVals = @($cfg | Where-Object { $_.Name -in @('fDenyTSConnections', 'PortNumber', 'UserAuthentication', 'SecurityLayer', 'UseLogonCredential', 'LocalAccountTokenFilterPolicy', 'DisableRestrictedAdmin', 'DisableAntiSpyware', 'DisableRealtimeMonitoring', 'RunAsPPL') })
$defExcl = @($cfg | Where-Object { $_.Key -match 'Exclusions' })

$mpStatus = $null
try {
    $mpStatus = Get-MpComputerStatus -ErrorAction Stop
    $mpStatus | Format-List * | Out-File (Join-Path $Out 'system\defender-status.txt') -Encoding UTF8 -Width 4096
    Get-MpPreference -ErrorAction Stop | Format-List * | Out-File (Join-Path $Out 'system\defender-preference.txt') -Encoding UTF8 -Width 4096
    Save-Csv (Get-MpThreatDetection -ErrorAction Stop | Select-Object InitialDetectionTime, LastThreatStatusChangeTime, ThreatID, ProcessName, DomainUser, @{n='Resources';e={$_.Resources -join '; '}}, ActionSuccess) 'system\defender-detections.csv'
} catch { Write-Step ('  Defender cmdlets: ' + $_.Exception.Message) }

# installed software
$sw = foreach ($p in @('Registry::HKEY_LOCAL_MACHINE\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall',
                       'Registry::HKEY_LOCAL_MACHINE\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall')) {
    Get-ChildItem -LiteralPath $p -ErrorAction SilentlyContinue | ForEach-Object {
        $n = $_.GetValue('DisplayName')
        if ($n) {
            [pscustomobject]@{
                DisplayName = $n; Version = $_.GetValue('DisplayVersion'); Publisher = $_.GetValue('Publisher')
                InstallDate = [string]$_.GetValue('InstallDate'); InstallLocation = $_.GetValue('InstallLocation')
            }
        }
    }
}
Save-Csv ($sw | Sort-Object InstallDate -Descending) 'system\installed-software.csv'
$startYmd = $StartDate.ToString('yyyyMMdd')
$remoteRx = '(?i)(anydesk|teamviewer|screenconnect|connectwise|atera|splashtop|rustdesk|logmein|gotoassist|radmin|ammyy|supremo|dameware|meshagent|tightvnc|ultravnc|realvnc|ngrok|zerotier|tailscale|rclone|megasync|filezilla|winscp|7-zip|winrar|advanced ip scanner|netscan|nmap|wireshark|putty)'
$swNew = @($sw | Where-Object { ($_.InstallDate -and $_.InstallDate -ge $startYmd) -or ($_.DisplayName -match $remoteRx) })

# ---------------------------------------------------------------- 3. event logs: metadata + raw export
Write-Step 'Event log metadata and raw .evtx export'
$keyLogs = @(
    'Security', 'System', 'Application',
    'Microsoft-Windows-TerminalServices-LocalSessionManager/Operational',
    'Microsoft-Windows-TerminalServices-RemoteConnectionManager/Operational',
    'Microsoft-Windows-RemoteDesktopServices-RdpCoreTS/Operational',
    'Microsoft-Windows-Windows Defender/Operational',
    'Microsoft-Windows-PowerShell/Operational',
    'Windows PowerShell',
    'Microsoft-Windows-TaskScheduler/Operational',
    'Microsoft-Windows-WMI-Activity/Operational',
    'Microsoft-Windows-WinRM/Operational',
    'Microsoft-Windows-Bits-Client/Operational',
    'Microsoft-Windows-SMBServer/Security',
    'Microsoft-Windows-Sysmon/Operational',
    'OpenSSH/Operational'
)
$logMeta = foreach ($ln in $keyLogs) {
    $li = Get-WinEvent -ListLog $ln -ErrorAction SilentlyContinue
    $old = ''; $new = ''
    if ($li -and $li.RecordCount -gt 0) {
        try { $old = (Get-WinEvent -LogName $ln -MaxEvents 1 -Oldest -ErrorAction Stop).TimeCreated.ToString('yyyy-MM-dd HH:mm:ss') } catch { }
        try { $new = (Get-WinEvent -LogName $ln -MaxEvents 1 -ErrorAction Stop).TimeCreated.ToString('yyyy-MM-dd HH:mm:ss') } catch { }
        $file = Join-Path (Join-Path $Out 'evtx') (($ln -replace '[/\\ ]', '_') + '.evtx')
        & wevtutil.exe epl "$ln" "$file" /ow:true 2>&1 | Out-Null
    }
    [pscustomobject]@{
        Log       = $ln
        Exists    = [bool]$li
        Records   = $(if ($li) { $li.RecordCount } else { 0 })
        MaxSizeMB = $(if ($li) { [math]::Round($li.MaximumSizeInBytes / 1MB, 1) } else { 0 })
        Mode      = $(if ($li) { [string]$li.LogMode } else { '' })
        Oldest    = $old
        Newest    = $new
    }
}
Save-Csv $logMeta 'events\_log-metadata.csv'
$secMeta = $logMeta | Where-Object { $_.Log -eq 'Security' }
if ($secMeta -and $secMeta.Oldest -and ([datetime]$secMeta.Oldest -gt $StartDate)) {
    Add-Sum ('WARNING: Security log only reaches back to {0} (max {1} MB). Older logon events are LOST - check the DC, firewall/VPN logs and backups of this server.' -f $secMeta.Oldest, $secMeta.MaxSizeMB)
}

# ---------------------------------------------------------------- 4. parsed events
Write-Step 'Parsing events (can take several minutes on a busy server)'
$e4624 = Get-Events 'Security' @(4624) 'sec-4624-logon-success.csv'
$eFail = Get-Events 'Security' @(4625, 4771, 4776) 'sec-4625-logon-failed.csv'
$e4648 = Get-Events 'Security' @(4648) 'sec-4648-explicit-creds.csv'
$eRdpS = Get-Events 'Security' @(4778, 4779) 'sec-4778-rdp-reconnect.csv'
$eAcct = Get-Events 'Security' @(4720, 4722, 4723, 4724, 4725, 4726, 4738, 4740, 4767, 4781, 4728, 4729, 4732, 4733, 4756, 4757) 'sec-account-group-changes.csv'
$ePers = Get-Events 'Security' @(4697, 4698, 4699, 4700, 4702, 4719, 1102, 4657) 'sec-persistence-logclear.csv'
$eProc = Get-Events 'Security' @(4688) 'sec-4688-process-creation.csv'
$eShr  = Get-Events 'Security' @(5140) 'sec-5140-share-access.csv'
$eSys  = Get-Events 'System' @(7045, 7040, 7034, 104, 6005, 6006, 6008, 1074) 'sys-services-boot-logclear.csv'
$eApp  = Get-Events 'Application' @(18456, 18453, 18454, 15457, 11707, 1033, 1034) 'app-mssql-msi.csv'
$eLsm  = Get-Events 'Microsoft-Windows-TerminalServices-LocalSessionManager/Operational' @(21, 22, 23, 24, 25, 39, 40, 41) 'rdp-lsm-sessions.csv'
$eRcm  = Get-Events 'Microsoft-Windows-TerminalServices-RemoteConnectionManager/Operational' @(1149, 261) 'rdp-rcm-1149-auth.csv'
$eCore = Get-Events 'Microsoft-Windows-RemoteDesktopServices-RdpCoreTS/Operational' @(131, 140) 'rdp-corets-131-140.csv'
$eDef  = Get-Events 'Microsoft-Windows-Windows Defender/Operational' @(1013, 1116, 1117, 1118, 1119, 5001, 5004, 5007, 5010, 5012, 5013) 'defender.csv'
$ePs   = Get-Events 'Microsoft-Windows-PowerShell/Operational' @(4104) 'ps-4104-scriptblock.csv'
$ePsC  = Get-Events 'Windows PowerShell' @(400, 403, 600, 800) 'ps-classic-400-600.csv'
$eTask = Get-Events 'Microsoft-Windows-TaskScheduler/Operational' @(106, 140, 141, 200, 201) 'taskscheduler.csv'
$eWmi  = Get-Events 'Microsoft-Windows-WMI-Activity/Operational' @(5857, 5858, 5859, 5860, 5861) 'wmi-activity.csv'
$eBits = Get-Events 'Microsoft-Windows-Bits-Client/Operational' @(59, 60) 'bits.csv'
$eWrm  = Get-Events 'Microsoft-Windows-WinRM/Operational' @(91, 6) 'winrm.csv'
$eSsh  = Get-Events 'OpenSSH/Operational' $null 'openssh.csv'

# ---------------------------------------------------------------- 5. users and profiles
Write-Step 'Local users, groups, profiles, user artefacts'
if ($isDC) {
    Set-Content -Path (Join-Path $Out 'users\local-users.csv') -Value '(domain controller: no local SAM accounts - see dc\ad-users.csv)' -Encoding UTF8
} else {
    try {
        Save-Csv (Get-LocalUser -ErrorAction Stop | Select-Object Name, Enabled, LastLogon, PasswordLastSet, PasswordExpires, Description, SID) 'users\local-users.csv'
    } catch {
        Save-Csv (Get-CimInstance Win32_UserAccount -Filter 'LocalAccount=True' | Select-Object Name, Disabled, Lockout, PasswordRequired, Description, SID) 'users\local-users.csv'
    }
}
foreach ($sid in @('S-1-5-32-544', 'S-1-5-32-555', 'S-1-5-32-580')) {
    $gname = ''
    try { $gname = ((New-Object System.Security.Principal.SecurityIdentifier($sid)).Translate([System.Security.Principal.NTAccount]).Value -split '\\')[-1] } catch { }
    if ($gname) {
        $gn = $gname
        Save-Cmd ('users\group-' + $sid + '.txt') { net localgroup "$gn" }
    }
}

$profiles = @(Get-CimInstance Win32_UserProfile -ErrorAction SilentlyContinue | Where-Object { -not $_.Special } | ForEach-Object {
    $created = ''
    try { $created = (Get-Item -LiteralPath $_.LocalPath -Force -ErrorAction Stop).CreationTime.ToString('yyyy-MM-dd HH:mm:ss') } catch { }
    $last = ''
    if ($_.LastUseTime) { $last = $_.LastUseTime.ToString('yyyy-MM-dd HH:mm:ss') }
    [pscustomobject]@{
        Profile = (Split-Path $_.LocalPath -Leaf); SID = $_.SID; LocalPath = $_.LocalPath
        FolderCreated = $created; LastUseTime = $last; Loaded = $_.Loaded
    }
})
Save-Csv $profiles 'users\profiles.csv'
$profNew = @($profiles | Where-Object { $_.FolderCreated -and ([datetime]$_.FolderCreated -ge $StartDate) })

# per-user artefacts: PSReadLine history, RDP cache (outgoing RDP), Default.rdp, Recent
$userDirs = @(Get-ChildItem -LiteralPath 'C:\Users' -Directory -Force -ErrorAction SilentlyContinue)
foreach ($u in $userDirs) {
    $hist = Join-Path $u.FullName 'AppData\Roaming\Microsoft\Windows\PowerShell\PSReadLine'
    if (Test-Path -LiteralPath $hist) { Copy-Evidence $hist ('users\' + $u.Name + '\PSReadLine') $null }
    $rdpCache = Join-Path $u.FullName 'AppData\Local\Microsoft\Terminal Server Client\Cache'
    if (Test-Path -LiteralPath $rdpCache) { Copy-Evidence $rdpCache ('users\' + $u.Name + '\RDPCache') $null }
    $rdpFile = Join-Path $u.FullName 'Documents\Default.rdp'
    if (Test-Path -LiteralPath $rdpFile) {
        New-Item -ItemType Directory -Path (Join-Path $Out ('users\' + $u.Name)) -Force | Out-Null
        Copy-Item -LiteralPath $rdpFile -Destination (Join-Path $Out ('users\' + $u.Name + '\Default.rdp')) -Force -ErrorAction SilentlyContinue
    }
    $recent = Join-Path $u.FullName 'AppData\Roaming\Microsoft\Windows\Recent'
    if (Test-Path -LiteralPath $recent) {
        Save-Csv (Get-ChildItem -LiteralPath $recent -Force -ErrorAction SilentlyContinue |
            Select-Object Name, CreationTime, LastWriteTime) ('users\' + $u.Name + '-recent.csv')
    }
}
$psHistFiles = @(Get-ChildItem -LiteralPath (Join-Path $Out 'users') -Recurse -File -Filter 'ConsoleHost_history.txt' -ErrorAction SilentlyContinue)

# ---------------------------------------------------------------- 6. persistence
Write-Step 'Persistence: services, tasks, Run keys, IFEO, WMI, startup'
$svc = @(Get-CimInstance Win32_Service -ErrorAction SilentlyContinue | Select-Object Name, DisplayName, State, StartMode, StartName, PathName)
Save-Csv $svc 'persistence\services.csv'
$susSvc = @($svc | Where-Object {
    $_.PathName -and (
        ($_.PathName -notmatch '(?i)^"?[a-z]:\\(windows|program files|program files \(x86\))\\') -or
        ($_.PathName -match '(?i)(powershell|cmd(\.exe)?\s+/|%comspec%|\\temp\\|\\appdata\\|\\programdata\\|\\users\\public\\|rundll32|mshta|regsvr32|-enc\s)')
    )
})

Save-Cmd 'persistence\schtasks-verbose.csv' { schtasks /query /fo csv /v }
$taskRoot = 'C:\Windows\System32\Tasks'
$tasks = @(Get-ChildItem -LiteralPath $taskRoot -Recurse -File -Force -ErrorAction SilentlyContinue | ForEach-Object {
    $f = $_
    $author = ''; $regDate = ''; $cmd = ''; $userId = ''
    try {
        $x = [xml](Get-Content -LiteralPath $f.FullName -Raw -ErrorAction Stop)
        $author  = [string]$x.Task.RegistrationInfo.Author
        $regDate = [string]$x.Task.RegistrationInfo.Date
        $userId  = [string]($x.Task.Principals.Principal.UserId)
        $cmd     = (@($x.Task.Actions.Exec) | ForEach-Object { ([string]$_.Command + ' ' + [string]$_.Arguments).Trim() }) -join ' ; '
    } catch { }
    [pscustomobject]@{
        Task = $f.FullName.Substring($taskRoot.Length); FileCreated = $f.CreationTime.ToString('yyyy-MM-dd HH:mm:ss')
        FileModified = $f.LastWriteTime.ToString('yyyy-MM-dd HH:mm:ss'); RegDate = $regDate
        Author = $author; RunAs = $userId; Command = $cmd
    }
})
Save-Csv $tasks 'persistence\scheduled-tasks.csv'
# Non-Microsoft task folder with an Exec action -> always listed.
# Tasks under \Microsoft\ (attackers hide there too) -> listed when created in the window
# only when CREATED in the window with an odd-path or LOLBin command (built-in tasks use rundll32/.vbs too).
$taskOddCmd = '(?i)(\\users\\|\\temp\\|\\perflogs\\|^"?[a-z]:\\programdata\\(?!microsoft\\)|powershell|pwsh|cmd(\.exe)?\s*/c|mshta|rundll32|regsvr32|wscript|cscript|certutil|bitsadmin|\.(bat|vbs|js|hta|ps1)\b)'
$susTasks = @($tasks | Where-Object {
    $_.Command -and (
        ($_.Task -notmatch '(?i)^\\Microsoft\\') -or
        ([datetime]$_.FileCreated -ge $StartDate -and (
            ($_.Command -notmatch '(?i)^"?(%(windir|systemroot|programfiles)%|[a-z]:\\(windows|program files|program files \(x86\)|programdata\\microsoft)\\)') -or
            ($_.Command -match $taskOddCmd)))
    )
})

$runPaths = @(
    'Registry::HKEY_LOCAL_MACHINE\SOFTWARE\Microsoft\Windows\CurrentVersion\Run',
    'Registry::HKEY_LOCAL_MACHINE\SOFTWARE\Microsoft\Windows\CurrentVersion\RunOnce',
    'Registry::HKEY_LOCAL_MACHINE\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Run',
    'Registry::HKEY_LOCAL_MACHINE\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\RunOnce',
    'Registry::HKEY_LOCAL_MACHINE\SOFTWARE\Microsoft\Windows\CurrentVersion\Policies\Explorer\Run',
    'Registry::HKEY_LOCAL_MACHINE\SOFTWARE\Microsoft\Windows NT\CurrentVersion\Winlogon'
)
foreach ($hk in @(Get-ChildItem -LiteralPath 'Registry::HKEY_USERS' -ErrorAction SilentlyContinue | Where-Object { $_.PSChildName -notmatch '_Classes$' })) {
    $base = 'Registry::HKEY_USERS\' + $hk.PSChildName
    $runPaths += ($base + '\Software\Microsoft\Windows\CurrentVersion\Run')
    $runPaths += ($base + '\Software\Microsoft\Windows\CurrentVersion\RunOnce')
    $runPaths += ($base + '\Software\Microsoft\Windows\CurrentVersion\Explorer\RunMRU')
    $runPaths += ($base + '\Software\Microsoft\Terminal Server Client\Default')
    foreach ($srv in @(Get-ChildItem -LiteralPath ($base + '\Software\Microsoft\Terminal Server Client\Servers') -ErrorAction SilentlyContinue)) {
        $runPaths += ('Registry::' + $srv.Name)
    }
}
$runVals = @(foreach ($p in $runPaths) { Get-RegValues $p })
$runVals = @($runVals | Where-Object { $_.Key -notmatch 'Winlogon$' -or $_.Name -in @('Shell', 'Userinit', 'Taskman', 'AppSetup', 'AutoAdminLogon', 'DefaultUserName') })
Save-Csv $runVals 'persistence\run-keys-winlogon-rdpclient.csv'
$rdpOutgoing = @($runVals | Where-Object { $_.Key -match 'Terminal Server Client' })

$accExe = @('sethc.exe', 'utilman.exe', 'osk.exe', 'Magnify.exe', 'Narrator.exe', 'DisplaySwitch.exe', 'AtBroker.exe')
$ifeo = @(foreach ($e in $accExe) {
    $dbg = $null
    try { $dbg = (Get-Item -LiteralPath ('Registry::HKEY_LOCAL_MACHINE\SOFTWARE\Microsoft\Windows NT\CurrentVersion\Image File Execution Options\' + $e) -ErrorAction Stop).GetValue('Debugger') } catch { }
    $fp = Join-Path $env:windir ('System32\' + $e)
    $orig = ''; $mod = ''
    if (Test-Path -LiteralPath $fp) {
        $fi = Get-Item -LiteralPath $fp -Force
        $orig = $fi.VersionInfo.OriginalFilename
        $mod = $fi.LastWriteTime.ToString('yyyy-MM-dd HH:mm:ss')
    }
    [pscustomobject]@{
        Binary = $e; IFEO_Debugger = $dbg; OriginalFilename = $orig; Modified = $mod
        Suspicious = [bool]($dbg -or ($orig -match '(?i)^(cmd|powershell|explorer|taskmgr)'))
    }
})
Save-Csv $ifeo 'persistence\accessibility-backdoor-check.csv'
$ifeoAll = @(Get-ChildItem -LiteralPath 'Registry::HKEY_LOCAL_MACHINE\SOFTWARE\Microsoft\Windows NT\CurrentVersion\Image File Execution Options' -ErrorAction SilentlyContinue | ForEach-Object {
    $dbg = $_.GetValue('Debugger')
    if ($dbg) { [pscustomobject]@{ Image = $_.PSChildName; Debugger = $dbg } }
})
Save-Csv $ifeoAll 'persistence\ifeo-debuggers.csv'

$wmi = New-Object System.Collections.Generic.List[object]
foreach ($cls in @('__EventFilter', 'CommandLineEventConsumer', 'ActiveScriptEventConsumer', '__FilterToConsumerBinding')) {
    try {
        Get-CimInstance -Namespace 'root\subscription' -ClassName $cls -ErrorAction Stop | ForEach-Object {
            $wmi.Add([pscustomobject]@{
                Class = $cls; Name = $_.Name; Query = $_.Query
                CommandLine = $_.CommandLineTemplate; Script = $_.ScriptText
                Filter = [string]$_.Filter; Consumer = [string]$_.Consumer
            })
        }
    } catch { }
}
Save-Csv $wmi 'persistence\wmi-subscriptions.csv'
$wmiSus = @($wmi | Where-Object { $_.Class -ne '__EventFilter' -and $_.Name -ne 'SCM Event Log Consumer' -and $_.Consumer -notmatch 'SCM Event Log Consumer' })

$startup = @()
foreach ($sd in @('C:\ProgramData\Microsoft\Windows\Start Menu\Programs\StartUp')) {
    $startup += @(Get-ChildItem -LiteralPath $sd -Force -ErrorAction SilentlyContinue | Select-Object FullName, CreationTime, LastWriteTime)
}
foreach ($u in $userDirs) {
    $sd = Join-Path $u.FullName 'AppData\Roaming\Microsoft\Windows\Start Menu\Programs\Startup'
    $startup += @(Get-ChildItem -LiteralPath $sd -Force -ErrorAction SilentlyContinue | Select-Object FullName, CreationTime, LastWriteTime)
}
Save-Csv $startup 'persistence\startup-folders.csv'

# ---------------------------------------------------------------- 7. application logs (SQL / IIS / firewall / prefetch)
Write-Step 'SQL Server ERRORLOG, IIS logs, firewall log, Prefetch'
$sqlFail = New-Object System.Collections.Generic.List[object]
$sqlCfg  = New-Object System.Collections.Generic.List[string]
$startYmdDash = $StartDate.ToString('yyyy-MM-dd')
$errLogs = @()
foreach ($root in @('C:\Program Files\Microsoft SQL Server', 'C:\Program Files (x86)\Microsoft SQL Server')) {
    if (Test-Path -LiteralPath $root) {
        $errLogs += @(Get-ChildItem -LiteralPath $root -Recurse -File -Filter 'ERRORLOG*' -Force -ErrorAction SilentlyContinue)
    }
}
foreach ($el in $errLogs) {
    $inst = ($el.FullName -split '\\') | Where-Object { $_ -match '^MSSQL\d+\.' } | Select-Object -First 1
    $dest = Join-Path $Out ('logs\sql\' + $inst)
    New-Item -ItemType Directory -Path $dest -Force | Out-Null
    Copy-Item -LiteralPath $el.FullName -Destination $dest -Force -ErrorAction SilentlyContinue
    foreach ($line in @(Get-Content -LiteralPath $el.FullName -ErrorAction SilentlyContinue)) {
        if ($line.Length -lt 10 -or $line.Substring(0, 10) -lt $startYmdDash) { continue }
        if ($line -match "Login failed for user '([^']*)'.*\[CLIENT: ([^\]]+)\]") {
            $sqlFail.Add([pscustomobject]@{ TimeCreated = $line.Substring(0, 19); Account = $Matches[1]; SourceIP = $Matches[2]; Instance = $inst })
        }
        elseif ($line -match '(?i)(xp_cmdshell|Ole Automation|clr enabled|Configuration option|sp_configure|external scripts)') {
            $sqlCfg.Add(($inst + ' | ' + $line))
        }
    }
}
Save-Csv $sqlFail 'logs\sql-failed-logins.csv'
$sqlCfg | Out-File (Join-Path $Out 'logs\sql-config-changes.txt') -Encoding UTF8

$iisRoot = 'C:\inetpub\logs\LogFiles'
if (Test-Path -LiteralPath $iisRoot) {
    $budget = 1GB; $used = 0
    $iisFiles = @(Get-ChildItem -LiteralPath $iisRoot -Recurse -File -Force -ErrorAction SilentlyContinue |
        Where-Object { $_.LastWriteTime -ge $StartDate } | Sort-Object LastWriteTime -Descending)
    foreach ($f in $iisFiles) {
        if (($used + $f.Length) -gt $budget) { Write-Step '  IIS copy budget (1 GB) reached'; break }
        $rel = $f.FullName.Substring($iisRoot.Length).TrimStart('\')
        $t = Join-Path (Join-Path $Out 'logs\iis') $rel
        New-Item -ItemType Directory -Path (Split-Path $t -Parent) -Force | Out-Null
        Copy-Item -LiteralPath $f.FullName -Destination $t -Force -ErrorAction SilentlyContinue
        $used += $f.Length
    }
}
$fwLog = Join-Path $env:windir 'System32\LogFiles\Firewall'
if (Test-Path -LiteralPath $fwLog) { Copy-Evidence $fwLog 'logs\firewall' 'logs\firewall-files.csv' }
$pf = Join-Path $env:windir 'Prefetch'
if (Test-Path -LiteralPath $pf) {
    Save-Csv (Get-ChildItem -LiteralPath $pf -Filter '*.pf' -Force -ErrorAction SilentlyContinue |
        Select-Object Name, CreationTime, LastWriteTime, Length | Sort-Object LastWriteTime -Descending) 'files\prefetch-list.csv'
    Copy-Evidence $pf 'files\prefetch' $null
}

# ---------------------------------------------------------------- 8. file system sweep
$extStats = @{}
$notes = New-Object System.Collections.Generic.List[object]
$execs = New-Object System.Collections.Generic.List[object]
$tools = New-Object System.Collections.Generic.List[object]
$fileCount = 0; $dirErr = 0
if (-not $SkipFileScan) {
    Write-Step 'File system sweep (fixed disks). This is the slow part.'
    $skipRx  = '(?i)^[a-z]:\\Windows\\(WinSxS|SoftwareDistribution|servicing|assembly|Microsoft\.NET|Installer\\\$PatchCache\$)(\\|$)'
    $noteRx  = '(?i)(readme|read_me|read-me|restore|recover|decrypt|how[_\- ]?to|help[_\- ]?(me|decrypt|restore|files)|ransom|instruction|!!!|_info\.|unlock|your[_\- ]?files|attention)'
    $noteExt = @('.txt', '.md', '.html', '.htm', '.hta', '.rtf', '.url', '.png', '.bmp', '.jpg')
    $execExt = @('.exe', '.dll', '.sys', '.ps1', '.psm1', '.bat', '.cmd', '.vbs', '.vbe', '.js', '.jse', '.wsf', '.hta', '.scr', '.msi', '.jar', '.py', '.lnk',
                 '.zip', '.7z', '.rar', '.aspx', '.ashx', '.asmx', '.asp', '.php', '.jsp')
    $toolRx  = '(?i)(mimikatz|lazagne|procdump|psexe[cs]|paexec|rclone|megasync|megacmd|filezilla|winscp|netscan|advanced_ip_scanner|advanced_port_scanner|ipscan|angryip|adfind|sharphound|bloodhound|rubeus|kerbrute|anydesk|teamviewer|screenconnect|atera|splashtop|rustdesk|ngrok|chisel|plink|ligolo|cobalt|beacon|nssm|defendercontrol|dcontrol|gmer|pchunter|processhacker|systeminformer|powertool|backstab|killav|nirsoft|netpass|mailpassview|webbrowserpassview|secretsdump|crackmapexec|impacket|veeam.?(get.?creds|hax)|^7za?\.exe$|^winrar|^rar\.exe$|^tor\.exe$|^everything)'
    $hiddenEvidence = $Out

    $stack = New-Object System.Collections.Generic.Stack[string]
    foreach ($dr in @(Get-CimInstance Win32_LogicalDisk -Filter 'DriveType=3' -ErrorAction SilentlyContinue)) { $stack.Push($dr.DeviceID + '\') }
    while ($stack.Count -gt 0) {
        $dir = $stack.Pop()
        if ($dir -match $skipRx) { continue }
        if ($dir.StartsWith($hiddenEvidence, [System.StringComparison]::OrdinalIgnoreCase)) { continue }
        $items = $null
        try { $items = (New-Object System.IO.DirectoryInfo($dir)).GetFileSystemInfos() } catch { $dirErr++; continue }
        foreach ($it in $items) {
            if ($it -is [System.IO.DirectoryInfo]) {
                if (($it.Attributes -band [System.IO.FileAttributes]::ReparsePoint) -eq 0) { $stack.Push($it.FullName) }
                continue
            }
            $fileCount++
            if (($fileCount % 200000) -eq 0) { Write-Step ('  ... {0} files scanned' -f $fileCount) }
            $ext = $it.Extension.ToLowerInvariant()
            if (-not $ext) { $ext = '(none)' }
            $lw = $it.LastWriteTime
            $ct = $it.CreationTime
            if ($lw -ge $StartDate) {
                $s = $extStats[$ext]
                if (-not $s) { $s = @{ N = 0; Min = $lw; Max = $lw; Sample = $it.FullName }; $extStats[$ext] = $s }
                $s.N++
                if ($lw -lt $s.Min) { $s.Min = $lw }
                if ($lw -gt $s.Max) { $s.Max = $lw }
            }
            if (($ct -ge $StartDate -or $lw -ge $StartDate) -and ($noteExt -contains $ext) -and ($it.Name -match $noteRx) -and $notes.Count -lt 20000) {
                $notes.Add([pscustomobject]@{ Created = $ct.ToString('yyyy-MM-dd HH:mm:ss'); Modified = $lw.ToString('yyyy-MM-dd HH:mm:ss'); Length = $it.Length; FullName = $it.FullName })
            }
            if ($execExt -contains $ext) {
                if ($it.Name -match $toolRx -and $tools.Count -lt 5000) {
                    $tools.Add([pscustomobject]@{ Created = $ct.ToString('yyyy-MM-dd HH:mm:ss'); Modified = $lw.ToString('yyyy-MM-dd HH:mm:ss'); Length = $it.Length; FullName = $it.FullName })
                }
                if ($ct -ge $StartDate -and $execs.Count -lt 20000) {
                    $execs.Add([pscustomobject]@{ Created = $ct.ToString('yyyy-MM-dd HH:mm:ss'); Modified = $lw.ToString('yyyy-MM-dd HH:mm:ss'); Length = $it.Length; FullName = $it.FullName; Signer = ''; SHA256 = '' })
                }
            }
        }
    }
    Write-Step ('  Sweep done: {0} files, {1} unreadable folders' -f $fileCount, $dirErr)

    # hash + signature check of new executables outside the Windows folder (skip > 200 MB)
    Write-Step ('  Hashing / signature check of {0} new executable-type files' -f $execs.Count)
    foreach ($e in $execs) {
        if ($e.FullName -notmatch '(?i)^[a-z]:\\windows\\' -and $e.Length -lt 200MB) {
            try { $e.SHA256 = (Get-FileHash -LiteralPath $e.FullName -Algorithm SHA256 -ErrorAction Stop).Hash } catch { }
            if ($e.FullName -match '(?i)\.(exe|dll|sys|scr|msi|ps1|psm1|vbs|js)$') {
                try {
                    $sig = Get-AuthenticodeSignature -LiteralPath $e.FullName -ErrorAction Stop
                    if ($sig.Status -eq 'Valid' -and $sig.SignerCertificate) {
                        $e.Signer = ($sig.SignerCertificate.Subject -replace '^.*?CN=([^,]+).*$', '$1')
                    } else {
                        $e.Signer = 'UNSIGNED/' + [string]$sig.Status
                    }
                } catch { $e.Signer = 'CHECK-FAILED' }
            }
        }
    }
    $extRows = @($extStats.GetEnumerator() | ForEach-Object {
        [pscustomobject]@{
            Extension = $_.Key; FilesModified = $_.Value.N
            FirstWrite = $_.Value.Min.ToString('yyyy-MM-dd HH:mm:ss'); LastWrite = $_.Value.Max.ToString('yyyy-MM-dd HH:mm:ss')
            Sample = $_.Value.Sample
        }
    } | Sort-Object FilesModified -Descending)
    Save-Csv $extRows 'files\extension-timeline.csv'
    Save-Csv ($notes | Sort-Object Created) 'files\ransom-note-candidates.csv'
    Save-Csv ($execs | Sort-Object Created) 'files\executables-scripts-created-since-start.csv'
    Save-Csv ($tools | Sort-Object Created) 'files\attacker-tool-name-hits.csv'
} else {
    Write-Step 'File sweep skipped (-SkipFileScan)'
}

# ---------------------------------------------------------------- 8b. domain controller checks
function ConvertTo-ADUserRow {
    param($U)
    $pls = $null; $llt = $null
    if ($U.pwdLastSet -and [int64]$U.pwdLastSet -gt 0) { $pls = [datetime]::FromFileTime([int64]$U.pwdLastSet) }
    if ($U.lastLogonTimestamp -and [int64]$U.lastLogonTimestamp -gt 0) { $llt = [datetime]::FromFileTime([int64]$U.lastLogonTimestamp) }
    [pscustomobject]@{
        SamAccountName = $U.SamAccountName; Enabled = $U.Enabled; Created = $U.whenCreated; Changed = $U.whenChanged
        PwdLastSet = $pls; LastLogonTS = $llt; AdminCount = $U.adminCount; Description = $U.Description
        SID = [string]$U.SID; DN = $U.DistinguishedName
    }
}

$e4768 = @(); $eDir = @()
$dcUsersNew = @(); $dcUsersPwd = @(); $dcBuiltin = @(); $dcPriv = @(); $dcGroupsChg = @()
$dcCompNew = @(); $dcGpo = @(); $dcSysvol = @(); $dcErr = New-Object System.Collections.Generic.List[string]
if ($isDC) {
    Write-Step 'Domain controller checks'
    $e4768 = Get-Events 'Security' @(4768) 'dc-4768-tgt-requests.csv'
    $eDir  = Get-Events 'Security' @(4741, 4742, 4743, 5136, 5137, 5141, 4794, 4706, 4707, 4713, 4739, 4765, 4766) 'dc-directory-changes.csv'
    $d = $StartDate
    try {
        Import-Module ActiveDirectory -ErrorAction Stop
        $userRows = @(Get-ADUser -Filter * -Properties whenCreated, whenChanged, pwdLastSet, lastLogonTimestamp, adminCount, Description -ErrorAction Stop |
            ForEach-Object { ConvertTo-ADUserRow $_ })
        Save-Csv $userRows 'dc\ad-users.csv'
        $dcUsersNew = @($userRows | Where-Object { $_.Created -and $_.Created -ge $StartDate } | Sort-Object Created)
        $dcUsersPwd = @($userRows | Where-Object { $_.PwdLastSet -and $_.PwdLastSet -ge $StartDate } | Sort-Object PwdLastSet)
        $dcBuiltin  = @($userRows | Where-Object { $_.SID -match '-(500|502)$' })

        $dom = Get-ADDomain -ErrorAction Stop
        $ds  = $dom.DomainSID.Value
        $privIds = @("$ds-512", "$ds-518", "$ds-519", "$ds-520", 'S-1-5-32-544', 'S-1-5-32-548', 'S-1-5-32-549', 'S-1-5-32-551', 'DnsAdmins')
        foreach ($gid in $privIds) {
            $g = $null
            try { $g = Get-ADGroup -Identity $gid -Properties whenChanged, member -ErrorAction Stop } catch { continue }
            $members = @()
            try { $members = @(Get-ADGroupMember -Identity $g -Recursive -ErrorAction Stop | ForEach-Object { $_.SamAccountName + ' (' + $_.objectClass + ')' }) }
            catch { $members = @($g.member | ForEach-Object { [string]$_ + ' (raw DN)' }) }
            if ($members.Count -eq 0) { $members = @('(empty)') }
            foreach ($m in $members) {
                $dcPriv += [pscustomobject]@{ Group = $g.Name; GroupChanged = $g.whenChanged; Member = $m }
            }
        }
        Save-Csv $dcPriv 'dc\privileged-group-members.csv'
        $dcGroupsChg = @(Get-ADGroup -Filter 'whenChanged -ge $d' -Properties whenChanged, whenCreated -ErrorAction Stop |
            Select-Object Name, whenCreated, whenChanged, GroupScope, DistinguishedName | Sort-Object whenChanged)
        Save-Csv $dcGroupsChg 'dc\groups-changed.csv'
        $dcCompNew = @(Get-ADComputer -Filter 'whenCreated -ge $d' -Properties whenCreated, OperatingSystem -ErrorAction Stop |
            Select-Object Name, whenCreated, OperatingSystem, DistinguishedName | Sort-Object whenCreated)
        Save-Csv $dcCompNew 'dc\computers-created.csv'
    } catch { $dcErr.Add('ActiveDirectory module: ' + $_.Exception.Message) }

    try {
        Import-Module GroupPolicy -ErrorAction Stop
        $allGpo = @(Get-GPO -All -ErrorAction Stop | Select-Object DisplayName, Id, CreationTime, ModificationTime, GpoStatus)
        Save-Csv $allGpo 'dc\gpo-all.csv'
        $dcGpo = @($allGpo | Where-Object { $_.ModificationTime -ge $StartDate -or $_.CreationTime -ge $StartDate } | Sort-Object ModificationTime)
    } catch { $dcErr.Add('GroupPolicy module: ' + $_.Exception.Message) }

    $svReg = ''
    try { $svReg = (Get-Item -LiteralPath 'Registry::HKEY_LOCAL_MACHINE\SYSTEM\CurrentControlSet\Services\Netlogon\Parameters' -ErrorAction Stop).GetValue('SysVol') } catch { }
    $svRoot = ''
    if ($svReg) {
        $cand = Join-Path (Split-Path $svReg -Parent) 'domain'
        if (Test-Path -LiteralPath $cand) { $svRoot = $cand } elseif (Test-Path -LiteralPath $svReg) { $svRoot = $svReg }
    }
    if ($svRoot) {
        $dcSysvol = @(Get-ChildItem -LiteralPath $svRoot -Recurse -File -Force -ErrorAction SilentlyContinue |
            Where-Object { $_.LastWriteTime -ge $StartDate -or $_.CreationTime -ge $StartDate } | ForEach-Object {
                $rel = $_.FullName.Substring($svRoot.Length).TrimStart('\')
                $t = Join-Path (Join-Path $Out 'dc\sysvol-changed') $rel
                New-Item -ItemType Directory -Path (Split-Path $t -Parent) -Force | Out-Null
                Copy-Item -LiteralPath $_.FullName -Destination $t -Force -ErrorAction SilentlyContinue
                [pscustomobject]@{ Created = $_.CreationTime.ToString('yyyy-MM-dd HH:mm:ss'); Modified = $_.LastWriteTime.ToString('yyyy-MM-dd HH:mm:ss'); Length = $_.Length; File = $rel }
            } | Sort-Object Modified)
        Save-Csv $dcSysvol 'dc\sysvol-changed.csv'
    } else { $dcErr.Add('SYSVOL path not found') }
}

# suspect account timeline (any machine)
$suspectRows = @()
if ($SuspectAccount) {
    $sa = @($SuspectAccount | ForEach-Object { ($_ -split '\\')[-1] })
    $suspectRows = @(@($e4624) + @($eFail) + @($e4768) + @($e4648) + @($eRdpS) + @($eRcm) + @($eLsm) + @($eAcct) | Where-Object {
        $_ -ne $null -and ($sa -contains (($_.Account -split '\\')[-1]))
    } | Sort-Object TimeCreated)
    Save-Csv $suspectRows 'events\suspect-account-timeline.csv'
}

# ---------------------------------------------------------------- 9. analysis / summary
Write-Step 'Building summary'
$logonTypeLegend = 'LogonType: 2=console 3=network(SMB/NLA pre-auth) 7=unlock/reconnect 10=RDP 11=cached'

$rdp10   = @($e4624 | Where-Object { $_.LogonType -eq '10' })
$net3    = @($e4624 | Where-Object { $_.LogonType -eq '3' -and $_.Account -notmatch '\$$' -and $_.Account -ne 'ANONYMOUS LOGON' -and $_.SourceIP })
$net3Pub = @($net3 | Where-Object { Test-PublicIP $_.SourceIP })
$rcm1149 = @($eRcm | Where-Object { $_.Id -eq 1149 })
$lsmLog  = @($eLsm | Where-Object { $_.Id -in @(21, 25) })
$fail    = @($eFail | Where-Object { $_.Id -eq 4625 })

$failIp = @{}
foreach ($r in $fail) { if ($r.SourceIP) { $failIp[$r.SourceIP] = 1 } }
foreach ($r in $sqlFail) { if ($r.SourceIP) { $failIp[$r.SourceIP] = 1 } }
$bruteSucc = @($e4624 | Where-Object { $_.SourceIP -and $failIp.ContainsKey($_.SourceIP) -and $_.Account -notmatch '\$$' })

Add-Sum ''
Add-Sum '#################### INITIAL ACCESS / ACCOUNT CANDIDATES ####################'
Add-Sum $logonTypeLegend
Add-Section 'RDP logons 4624 type 10 by Account/SourceIP (Public=True means internet source)' (Get-Stats $rdp10 @('Account', 'SourceIP')) 40
Add-Section 'RDP authentications 1149 (RemoteConnectionManager) by Account/SourceIP' (Get-Stats $rcm1149 @('Account', 'SourceIP')) 40
Add-Section 'RDP session logon/reconnect LSM 21/25 by Account/SourceIP' (Get-Stats $lsmLog @('Account', 'SourceIP')) 40
Add-Section 'RDP reconnect/disconnect 4778/4779 by Account/SourceIP' (Get-Stats $eRdpS @('Account', 'SourceIP')) 30
Add-Section 'Network logons (type 3) from PUBLIC IPs by Account/SourceIP' (Get-Stats $net3Pub @('Account', 'SourceIP', 'AuthPackage')) 40
Add-Section 'SUCCESSFUL logons from IPs that also had FAILED logons (brute force -> success)' (Get-Stats $bruteSucc @('Account', 'SourceIP', 'LogonType')) 40
Add-Section 'Failed logons 4625 by SourceIP' (Get-Stats $fail @('SourceIP')) 30
Add-Section 'Failed logons 4625 by Account' (Get-Stats $fail @('Account')) 30
Add-Section 'SQL Server failed logins by Account/SourceIP (ERRORLOG)' (Get-Stats $sqlFail @('Account', 'SourceIP')) 30
Add-Section 'Explicit credential use 4648 by Subject -> Account' (Get-Stats $e4648 @('Subject', 'Account')) 30
Add-Section 'User profiles CREATED in window (first interactive logon of that account here)' $profNew 40
Add-Section 'Outgoing RDP history from this server (lateral movement)' $rdpOutgoing 40

Add-Sum ''
Add-Sum '#################### ATTACKER ACTIVITY ####################'
Add-Section 'Account / group changes (4720 create, 4722 enable, 4724 pw reset, 4728/4732/4756 group add)' ($eAcct | Select-Object TimeCreated, Id, Account, Group, Subject, Detail) 50
Add-Section 'Log cleared (Security 1102 / System 104)' (@($ePers | Where-Object { $_.Id -eq 1102 }) + @($eSys | Where-Object { $_.Id -eq 104 }) | Select-Object TimeCreated, LogName, Id, Subject, Detail) 20
Add-Section 'Service installs (System 7045 / Security 4697)' (@($eSys | Where-Object { $_.Id -eq 7045 }) + @($ePers | Where-Object { $_.Id -eq 4697 }) | Select-Object TimeCreated, Id, Account, Detail) 50
Add-Section 'Scheduled task created/updated (4698/4702, TaskScheduler 106/140)' (@($ePers | Where-Object { $_.Id -in @(4698, 4702) }) + @($eTask | Where-Object { $_.Id -in @(106, 140) }) | Select-Object TimeCreated, Id, Account, Detail) 50
Add-Section 'Defender detections / tampering (1116/1117 detect, 5001 RTP off, 5007 config change, 5010/5012 off)' ($eDef | Select-Object TimeCreated, Id, Detail) 50
Add-Section 'Audit policy changed 4719' (@($ePers | Where-Object { $_.Id -eq 4719 }) | Select-Object TimeCreated, Subject, Detail) 20
Add-Section 'Software installed (MsiInstaller 11707/1033)' (@($eApp | Where-Object { $_.Id -in @(11707, 1033) }) | Select-Object TimeCreated, Id, Detail) 30
Add-Section 'Installed software in window or remote/exfil tools' $swNew 40
$psHosts = @($ePsC | Where-Object { $_.Id -eq 400 -and $_.Detail -notmatch 'Invoke-RansomwareTriage' } | ForEach-Object {
    $ha = ''
    if ($_.Detail -match 'HostApplication=(.*?)\s+EngineVersion=') { $ha = $Matches[1] }
    [pscustomobject]@{ TimeCreated = $_.TimeCreated; HostApplication = $ha }
} | Where-Object { $_.HostApplication -and $_.HostApplication -notmatch '(?i)^"?[a-z]:\\windows\\system32\\windowspowershell\\v1\.0\\powershell(_ise)?\.exe"?\s*$' })
Add-Section 'PowerShell engine starts 400 with command line (encoded/download = bad)' $psHosts 30
Add-Section 'BITS transfers (download URLs)' ($eBits | Select-Object TimeCreated, Id, Detail) 20
Add-Section 'Reboots / shutdowns (6005/6006/6008/1074)' (@($eSys | Where-Object { $_.Id -in @(6005, 6006, 6008, 1074) }) | Select-Object TimeCreated, Id, Account, Detail) 30
Add-Sum ''
Add-Sum ('PowerShell 4104 script blocks in window: {0} (see events\ps-4104-scriptblock.csv)' -f @($ePs).Count)
Add-Sum ('Process creation 4688 in window: {0} (0 = process auditing was off)' -f @($eProc).Count)
Add-Sum ('PSReadLine history files copied: {0} (users\<name>\PSReadLine)' -f $psHistFiles.Count)

Add-Sum ''
Add-Sum '#################### PERSISTENCE / CONFIG ####################'
Add-Section 'Suspicious services (path outside Windows/Program Files or LOLBin)' ($susSvc | Select-Object Name, State, StartMode, StartName, PathName) 40
Add-Section 'Scheduled tasks: non-Microsoft, new in window, or LOLBin/odd-path command' ($susTasks | Sort-Object FileModified -Descending) 40
Add-Section 'Run keys / Winlogon (HKLM + loaded user hives)' ($runVals | Where-Object { $_.Key -notmatch 'Terminal Server Client' }) 40
Add-Section 'Accessibility backdoor check (sethc/utilman IFEO or replaced binary)' $ifeo 10
Add-Section 'All IFEO Debugger values' $ifeoAll 20
Add-Section 'WMI permanent subscriptions (non-default)' $wmiSus 20
Add-Section 'Startup folder items' $startup 20
Add-Section 'RDP / LSA / WDigest / Defender policy values' $rdpKeyVals 30
Add-Section 'Defender exclusions (registry)' $defExcl 30
Add-Section 'Running processes outside Windows/Program Files or with suspicious command line' ($susProc | Select-Object Created, ProcessId, ParentProcessId, Name, Owner, CommandLine) 40
if ($mpStatus) {
    Add-Sum ''
    Add-Sum ('Defender: AMServiceEnabled={0} RealTimeProtectionEnabled={1} AntivirusSignatureLastUpdated={2}' -f $mpStatus.AMServiceEnabled, $mpStatus.RealTimeProtectionEnabled, $mpStatus.AntivirusSignatureLastUpdated)
}
Add-Sum ''
Add-Sum 'SQL config-related ERRORLOG lines (xp_cmdshell etc.):'
if ($sqlCfg.Count -gt 0) { $sqlCfg | Select-Object -First 30 | ForEach-Object { Add-Sum ('  ' + $_) } } else { Add-Sum '  (none / no SQL ERRORLOG found)' }

Add-Sum ''
Add-Sum '#################### ENCRYPTION TIMELINE / FILES ####################'
if (-not $SkipFileScan) {
    Add-Sum ('Files scanned: {0}   unreadable folders: {1}' -f $fileCount, $dirErr)
    Add-Section 'Extensions written in window (ransom extension = top unknown one; FirstWrite ~ encryption start)' ($extRows | Select-Object Extension, FilesModified, FirstWrite, LastWrite, Sample) 25
    Add-Section 'Ransom note candidates (earliest first)' ($notes | Sort-Object Created) 25
    Add-Section 'Known attacker / remote / exfil tool names on disk' ($tools | Sort-Object Created) 40
    $execNonWin = @($execs | Where-Object { $_.FullName -notmatch '(?i)^[a-z]:\\(windows|program files|program files \(x86\))\\' } | Sort-Object Created)
    $oddPlace = '(?i)(\\users\\public\\|^[a-z]:\\programdata\\[^\\]+$|\\perflogs\\|\\\$recycle\.bin\\|\\appdata\\(roaming|local\\temp)\\[^\\]+$|\\windows\\temp\\|^[a-z]:\\[^\\]+$|\\inetpub\\)'
    $execPriority = @($execNonWin | Where-Object {
        ($_.Signer -notmatch '^Microsoft') -or ($_.FullName -match $oddPlace)
    } | Where-Object { $_.FullName -notmatch '(?i)\\ProgramData\\Microsoft\\Windows Defender\\' })
    Add-Section 'NEW executables/scripts/archives/webshells: NOT Microsoft-signed or in odd places (attacker tools are here)' ($execPriority | Select-Object Created, Signer, Length, FullName) 80
    Add-Sum ('Other new executable-type files outside Windows/Program Files (Microsoft-signed, normal paths): {0} - see files\executables-scripts-created-since-start.csv' -f ($execNonWin.Count - $execPriority.Count))
} else {
    Add-Sum 'File sweep skipped.'
}

if ($SuspectAccount) {
    Add-Sum ''
    Add-Sum '#################### SUSPECT ACCOUNT ####################'
    Add-Section ('Suspect account(s) by Account/EventId/SourceIP/Workstation: ' + ($SuspectAccount -join ', ')) (Get-Stats $suspectRows @('Account', 'Id', 'SourceIP', 'Workstation')) 80
    Add-Sum 'Full timeline: events\suspect-account-timeline.csv'
}

if ($isDC) {
    Add-Sum ''
    Add-Sum '#################### DOMAIN CONTROLLER ####################'
    foreach ($m in $dcErr) { Add-Sum ('NOTE: ' + $m) }
    Add-Section 'AD users CREATED in window' ($dcUsersNew | Select-Object SamAccountName, Enabled, Created, AdminCount, Description) 50
    Add-Section 'AD users with PASSWORD SET in window (reset by attacker?)' ($dcUsersPwd | Select-Object SamAccountName, Enabled, PwdLastSet, LastLogonTS, AdminCount) 50
    Add-Section 'Built-in Administrator (-500) and krbtgt (-502)' ($dcBuiltin | Select-Object SamAccountName, Enabled, PwdLastSet, LastLogonTS, Changed) 5
    Add-Section 'Privileged group members - CHECK EVERY NAME' $dcPriv 100
    Add-Section 'AD groups changed in window (membership changes)' $dcGroupsChg 50
    Add-Section 'Computer objects created in window' $dcCompNew 30
    Add-Section 'GPOs created/modified in window (ransomware is often pushed by GPO)' $dcGpo 40
    Add-Section 'SYSVOL files created/modified in window (copied to dc\sysvol-changed)' $dcSysvol 60
    Add-Section 'Directory change events (4741/4742 computer, 5136/5137 object, 4794 DSRM, 4706/4707 trust)' ($eDir | Select-Object TimeCreated, Id, Account, Subject, Detail) 40
    Add-Sum ''
    Add-Sum 'NOT AFFECTED looks like: no unknown privileged members, no unexpected users/password resets,'
    Add-Sum 'no GPO/SYSVOL changes you cannot explain, no new services/tasks, no .sorry files, no ransom notes,'
    Add-Sum 'and the suspect account has no logons to/from this DC after the compromise date.'
}

Add-Sum ''
Add-Sum '#################### EVENT LOG COVERAGE ####################'
Add-Section 'Logs (Oldest = how far back evidence goes)' $logMeta 30

Add-Sum ''
Add-Sum 'NEXT STEPS: the account found here must also be checked on the domain controller (4624/4768/4776),'
Add-Sum 'the firewall/VPN logs (was 3389 forwarded? VPN logins for that account?), and on other servers it logged on to.'

# ---------------------------------------------------------------- key findings (top of SUMMARY)
function New-Flag {
    param([string]$Label, [int]$N)
    $mark = '[ ]'
    if ($N -gt 0) { $mark = '[!]' }
    '{0} {1,-66} {2,7}' -f $mark, $Label, $N
}
$ransomN = 0
if ($RansomExtension -and $extStats.ContainsKey($RansomExtension.ToLowerInvariant())) { $ransomN = $extStats[$RansomExtension.ToLowerInvariant()].N }
$failPublicIps = @($failIp.Keys | Where-Object { Test-PublicIP $_ }).Count
$flags = New-Object System.Collections.Generic.List[string]
$flags.Add('')
$flags.Add('#################### KEY FINDINGS   [!] = look at this section below ####################')
$flags.Add((New-Flag ('Files with ransom extension ' + $RansomExtension + ' (fixed disks)') $ransomN))
$flags.Add((New-Flag 'Ransom note candidates created in window' $notes.Count))
$flags.Add((New-Flag 'RDP logons (4624 type 10) from PUBLIC IPs' @($rdp10 | Where-Object { Test-PublicIP $_.SourceIP }).Count))
$flags.Add((New-Flag 'RDP authentications (1149) from PUBLIC IPs' @($rcm1149 | Where-Object { Test-PublicIP $_.SourceIP }).Count))
$flags.Add((New-Flag 'Network logons (type 3) from PUBLIC IPs' $net3Pub.Count))
$flags.Add((New-Flag 'Successful logons from IPs that also failed (brute force -> success)' $bruteSucc.Count))
$flags.Add((New-Flag 'Failed logons 4625 (hundreds+ = password guessing)' $fail.Count))
$flags.Add((New-Flag 'Distinct PUBLIC source IPs with failed logons' $failPublicIps))
$flags.Add((New-Flag 'SQL Server failed logins (ERRORLOG)' $sqlFail.Count))
$flags.Add((New-Flag 'Accounts created / enabled (4720/4722)' @($eAcct | Where-Object { $_.Id -in @(4720, 4722) }).Count))
$flags.Add((New-Flag 'Group membership ADDS (4728/4732/4756)' @($eAcct | Where-Object { $_.Id -in @(4728, 4732, 4756) }).Count))
$flags.Add((New-Flag 'Password resets by another account (4724)' @($eAcct | Where-Object { $_.Id -eq 4724 }).Count))
$flags.Add((New-Flag 'User profiles created in window (first logon here)' $profNew.Count))
$flags.Add((New-Flag 'Service installs (7045/4697)' (@($eSys | Where-Object { $_.Id -eq 7045 }).Count + @($ePers | Where-Object { $_.Id -eq 4697 }).Count)))
$flags.Add((New-Flag 'Scheduled tasks created (4698 / TaskScheduler 106)' (@($ePers | Where-Object { $_.Id -eq 4698 }).Count + @($eTask | Where-Object { $_.Id -eq 106 }).Count)))
$flags.Add((New-Flag 'Event log CLEARED (1102/104)' (@($ePers | Where-Object { $_.Id -eq 1102 }).Count + @($eSys | Where-Object { $_.Id -eq 104 }).Count)))
$flags.Add((New-Flag 'Defender detections (1116/1117)' @($eDef | Where-Object { $_.Id -in @(1116, 1117) }).Count))
$flags.Add((New-Flag 'Defender disabled / tampered (5001/5010/5012/5013)' @($eDef | Where-Object { $_.Id -in @(5001, 5010, 5012, 5013) }).Count))
$flags.Add((New-Flag 'Defender exclusions present (registry)' $defExcl.Count))
$flags.Add((New-Flag 'Suspicious services (odd path / LOLBin)' $susSvc.Count))
$flags.Add((New-Flag 'Scheduled tasks: non-Microsoft, new in window, or LOLBin/odd-path command' $susTasks.Count))
$flags.Add((New-Flag 'IFEO debugger / accessibility backdoor' (@($ifeo | Where-Object { $_.Suspicious }).Count + $ifeoAll.Count)))
$flags.Add((New-Flag 'WMI permanent subscriptions (non-default)' $wmiSus.Count))
$flags.Add((New-Flag 'Running processes from odd paths / suspicious command line' $susProc.Count))
$flags.Add((New-Flag 'Attacker/remote/exfil tool names outside Program Files' @($tools | Where-Object { $_.FullName -notmatch '(?i)^[a-z]:\\program files' }).Count))
$flags.Add((New-Flag 'New executables NOT Microsoft-signed or in odd places' $execPriority.Count))
$flags.Add((New-Flag 'Software installed in window or remote/exfil tools installed' $swNew.Count))
if ($isDC) {
    $flags.Add((New-Flag 'DC: AD users created in window' $dcUsersNew.Count))
    $flags.Add((New-Flag 'DC: AD passwords set in window (check each one)' $dcUsersPwd.Count))
    $flags.Add((New-Flag 'DC: AD groups changed in window' $dcGroupsChg.Count))
    $flags.Add((New-Flag 'DC: GPOs created/modified in window' $dcGpo.Count))
    $flags.Add((New-Flag 'DC: SYSVOL files created/modified in window' $dcSysvol.Count))
    $flags.Add((New-Flag 'DC: directory change events (4741/4742/5136/...)' $eDir.Count))
}
if ($SkipFileScan) { $flags.Add('NOTE: file sweep skipped - file-based rows above are 0 by design.') }
$flags.Add('A [!] is a pointer, not a verdict: open the section below and judge each row.')
$Summary.InsertRange($hdrEnd, $flags)

$sumPath = Join-Path $Out 'SUMMARY.txt'
$Summary | Out-File -FilePath $sumPath -Encoding UTF8 -Width 400

# ---------------------------------------------------------------- 10. package
Write-Step 'Packaging'
$zip = $Out + '.zip'
try {
    Compress-Archive -Path (Join-Path $Out '*') -DestinationPath $zip -CompressionLevel Optimal -Force -ErrorAction Stop
    $zh = (Get-FileHash -LiteralPath $zip -Algorithm SHA256).Hash
    ('{0}  {1}' -f $zh, (Split-Path $zip -Leaf)) | Out-File -FilePath ($zip + '.sha256') -Encoding ASCII
    Write-Step ('ZIP: {0}  SHA256 {1}' -f $zip, $zh)
} catch {
    Write-Step ('ZIP failed (folder is still complete): ' + $_.Exception.Message)
}
Write-Step ('DONE. Read first: ' + $sumPath)
