#Requires -Version 5.1
<#
.SYNOPSIS
    Read-only first-pass inventory of Windows servers (2016+): OS/patch status, services
    and their versions, installed software, event-log errors, plus an AD computer sweep.

.DESCRIPTION
    Purpose: a light "what are we dealing with" baseline of a Windows estate, producing a
    report that is easy to hand to Claude (or a human) for a deeper follow-up run.

    NOTHING here changes state. Always safe to re-run.

    Targets
      - -ComputerName given      : those servers.
      - no -ComputerName, domain : every ENABLED computer in AD whose OperatingSystem is
                                   "Windows Server*" and that logged on within
                                   -InactiveDays (stale ones are reported, not scanned).
      - no -ComputerName, no AD  : the local machine only.
    Remote collection runs over WinRM (Invoke-Command, fanned out with -ThrottleLimit).
    The local machine is collected in-process, no WinRM needed.

    Sections (each can be skipped with -Skip)
      AD        Domain/forest, DCs, FSMO holders, replication failures, every computer
                object: OS, last logon, stale, out-of-support OS.
      UPDATES   Installed hotfixes, newest-patch age, pending reboot, WSUS/WU config,
                Windows Update history failures (last 30 days).
      SERVICES  Every service: state, start mode, account, binary + file version
                (svchost services resolve to their ServiceDll). Flags auto-start services
                that are stopped (trigger-start and known-benign excluded), unquoted
                service paths, services running as user accounts.
      SOFTWARE  Installed programs from the Uninstall registry keys (never Win32_Product).
      FEATURES  Installed Windows roles/features.
      EVENTS    System + Application, Critical/Error, last -EventHoursBack hours,
                grouped by source/ID with counts. Known-important IDs are highlighted
                (unexpected shutdown, bugcheck, disk/NTFS, WHEA, service crashes,
                update failures, Netlogon, Group Policy, time).
      DEFENDER  Defender state and signature age.
      CERTS     LocalMachine\My certificates expiring within 30 days / expired.
    Always collected: OS, build+UBR, uptime, hardware, fixed-disk free space.

    Output folder  <OutputPath>\<yyyyMMdd-HHmmss>\
      REPORT.md          Human/AI-readable summary: findings by severity, per-server table,
                         AD summary, top event groups. Start here.
      findings.csv       Every finding: Severity, Target, Section, Code, Message.
      servers.csv        One row per server.
      services.csv, software.csv, hotfixes.csv, events.csv, features.csv
      ad-computers.csv, ad-dcs.csv
      raw\<server>.json  Everything collected from that server (full detail).
    Severity: FAIL > WARN > UNVERIFIED > INFO. UNVERIFIED means a check could not run;
    it is never silently treated as clean.

    For a deep domain audit (replication, DNS, certificates, privileged accounts, LAPS,
    delegation) run DomainScanner\Invoke-DomainHealthAudit.ps1 - this script only does
    a light AD pass.

.PARAMETER ComputerName
    Servers to inventory. Omit to discover from AD (or local-only off-domain).
    Use '.', 'localhost' or the local name to include the local machine.

.PARAMETER SearchBase
    AD distinguished name to limit the computer search to (e.g. an OU).

.PARAMETER Exclude
    Wildcard patterns of computer names to leave out (e.g. 'LAB-*','OLDSRV01').

.PARAMETER Credential
    Credential for WinRM to the servers. Default: the current user.

.PARAMETER Skip
    Sections to skip: AD, UPDATES, SERVICES, SOFTWARE, FEATURES, EVENTS, DEFENDER, CERTS.

.PARAMETER EventHoursBack
    Hours of event-log history to scan. Default 72.

.PARAMETER MaxEventsPerLog
    Cap on events read per log per server, newest first. Default 2000.

.PARAMETER InactiveDays
    A computer not logged on to AD for this many days is stale. Default 90.

.PARAMETER PatchWarnDays
    Newest installed hotfix older than this = WARN. Default 45.

.PARAMETER PatchFailDays
    Newest installed hotfix older than this = FAIL. Default 90.

.PARAMETER IgnoreStoppedService
    Wildcard service names not reported when set to Automatic but stopped.
    A built-in list of benign ones is used by default.

.PARAMETER ThrottleLimit
    Parallel WinRM connections. Default 16.

.PARAMETER OutputPath
    Root folder for reports. Default C:\Logs\ServerInventory.

.PARAMETER CsvDelimiter
    CSV delimiter. Default ','. Use ';' for Swedish-locale Excel.

.EXAMPLE
    .\Invoke-ServerInventory.ps1
    Domain-joined: inventory every active Windows Server in AD. Off-domain: this machine.

.EXAMPLE
    .\Invoke-ServerInventory.ps1 -ComputerName SRV01,SRV02 -Credential (Get-Credential)
    Two named servers with an explicit admin credential.

.EXAMPLE
    .\Invoke-ServerInventory.ps1 -SearchBase 'OU=Servers,DC=contoso,DC=local' -Skip SOFTWARE -EventHoursBack 168
    One OU, no software list, a week of event logs.

.NOTES
    Version   : 1.0.0
    Read-only : always safe to re-run
    Needs     : PowerShell 5.1+ on the runner; WinRM + local admin on the targets;
                RSAT ActiveDirectory module for the AD section.

    Changelog:
      1.0.0  2026-12-15  Initial version.
#>
[CmdletBinding()]
param(
    [string[]]$ComputerName,
    [string]$SearchBase,
    [string[]]$Exclude,
    [System.Management.Automation.PSCredential]$Credential,
    [ValidateSet('AD', 'UPDATES', 'SERVICES', 'SOFTWARE', 'FEATURES', 'EVENTS', 'DEFENDER', 'CERTS')]
    [string[]]$Skip = @(),
    [ValidateRange(1, 8760)][int]$EventHoursBack = 72,
    [ValidateRange(10, 100000)][int]$MaxEventsPerLog = 2000,
    [ValidateRange(1, 3650)][int]$InactiveDays = 90,
    [ValidateRange(1, 3650)][int]$PatchWarnDays = 45,
    [ValidateRange(1, 3650)][int]$PatchFailDays = 90,
    [string[]]$IgnoreStoppedService = @(
        'gupdate', 'gupdatem', 'edgeupdate', 'edgeupdatem', 'MicrosoftEdgeElevationService',
        'sppsvc', 'RemoteRegistry', 'MapsBroker', 'tiledatamodelsvc', 'WbioSrvc',
        'ShellHWDetection', 'TrustedInstaller', 'CDPSvc', 'DoSvc', 'UsoSvc', 'WaaSMedicSvc',
        'BITS', 'wuauserv', 'StateRepository', 'stisvc', 'sacsvr', 'NetTcpPortSharing', 'clr_optimization_*',
        'CDPUserSvc_*', 'OneSyncSvc_*', 'WpnUserService_*', 'PimIndexMaintenanceSvc_*',
        'UnistoreSvc_*', 'UserDataSvc_*', 'MessagingService_*', 'BcastDVRUserService_*',
        'CaptureService_*', 'cbdhsvc_*', 'DevicesFlowUserSvc_*', 'PrintWorkflowUserSvc_*'
    ),
    [ValidateRange(1, 128)][int]$ThrottleLimit = 16,
    [string]$OutputPath = 'C:\Logs\ServerInventory',
    [ValidateLength(1, 1)][string]$CsvDelimiter = ','
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
$ScriptVersion = '1.0.0'
$RunStart = Get-Date

# ---------------------------------------------------------------------------------------
# Collector - runs ON each server (remote or local). PS 5.1-safe, read-only.
# Returns ONE JSON string so nothing is lost to remoting serialization depth.
# Dates are emitted as 'yyyy-MM-dd HH:mm:ss' strings (no 'T', so PS 7 ConvertFrom-Json keeps
# them as strings) and ages are computed here, on the server's own clock.
# ---------------------------------------------------------------------------------------
$CollectorBlock = {
    param([int]$EventHoursBack, [int]$MaxEventsPerLog, [string[]]$SkipList, [string]$CollectorVersion)
    Set-StrictMode -Off
    $ErrorActionPreference = 'Continue'
    $now = Get-Date
    $errs = New-Object System.Collections.Generic.List[string]
    function Iso($d) { if ($null -ne $d -and $d -is [datetime]) { $d.ToString('yyyy-MM-dd HH:mm:ss') } else { $null } }
    function AgeDays($d) { if ($null -ne $d -and $d -is [datetime]) { [math]::Round(($now - $d).TotalDays, 1) } else { $null } }
    function Want([string]$s) { return ($SkipList -notcontains $s) }
    function Get-ExePath([string]$p) {
        if ([string]::IsNullOrWhiteSpace($p)) { return $null }
        $p = [Environment]::ExpandEnvironmentVariables($p.Trim())
        if ($p.StartsWith('"')) {
            $e = $p.IndexOf('"', 1)
            if ($e -gt 1) { return $p.Substring(1, $e - 1) }
        }
        $m = [regex]::Match($p, '^(.+?\.(exe|dll|sys))(\s|$)', 'IgnoreCase')
        if ($m.Success) { return $m.Groups[1].Value }
        return ($p -split ' ')[0]
    }

    # ---- OS / hardware / disks (always) ----
    $os = $null; $cs = $null; $cv = $null
    try { $os = Get-CimInstance Win32_OperatingSystem -ErrorAction Stop } catch { $errs.Add("OS: $($_.Exception.Message)") }
    try { $cs = Get-CimInstance Win32_ComputerSystem -ErrorAction Stop } catch { $errs.Add("ComputerSystem: $($_.Exception.Message)") }
    try { $cv = Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion' -ErrorAction Stop } catch { $errs.Add("CurrentVersion: $($_.Exception.Message)") }
    $osInfo = [pscustomobject]@{
        Caption        = if ($os) { $os.Caption } else { $null }
        Version        = if ($os) { $os.Version } else { $null }
        Build          = if ($cv) { [int]$cv.CurrentBuild } else { $null }
        UBR            = if ($cv -and $null -ne $cv.UBR) { [int]$cv.UBR } else { $null }
        DisplayVersion = if ($cv) { @($cv.DisplayVersion, $cv.ReleaseId) | Where-Object { $_ } | Select-Object -First 1 } else { $null }
        EditionID      = if ($cv) { $cv.EditionID } else { $null }
        InstallationType = if ($cv) { $cv.InstallationType } else { $null }
        InstallDate    = if ($os) { Iso $os.InstallDate } else { $null }
        LastBoot       = if ($os) { Iso $os.LastBootUpTime } else { $null }
        UptimeDays     = if ($os) { AgeDays $os.LastBootUpTime } else { $null }
        Domain         = if ($cs) { $cs.Domain } else { $null }
        PartOfDomain   = if ($cs) { [bool]$cs.PartOfDomain } else { $null }
        DomainRole     = if ($cs) { [int]$cs.DomainRole } else { $null }   # 4/5 = DC
        TimeZone       = try { (Get-TimeZone).Id } catch { $null }
    }
    $hw = [pscustomobject]@{
        Manufacturer   = if ($cs) { $cs.Manufacturer } else { $null }
        Model          = if ($cs) { $cs.Model } else { $null }
        LogicalCPUs    = if ($cs) { $cs.NumberOfLogicalProcessors } else { $null }
        MemoryGB       = if ($cs) { [math]::Round($cs.TotalPhysicalMemory / 1GB, 1) } else { $null }
        FreeMemoryGB   = if ($os) { [math]::Round($os.FreePhysicalMemory * 1KB / 1GB, 1) } else { $null }
    }
    $disks = @()
    try {
        $disks = @(Get-CimInstance Win32_LogicalDisk -Filter 'DriveType=3' -ErrorAction Stop | ForEach-Object {
            [pscustomobject]@{
                Drive   = $_.DeviceID
                Label   = $_.VolumeName
                SizeGB  = [math]::Round($_.Size / 1GB, 1)
                FreeGB  = [math]::Round($_.FreeSpace / 1GB, 1)
                FreePct = if ($_.Size) { [math]::Round(100 * $_.FreeSpace / $_.Size, 1) } else { $null }
            }
        })
    } catch { $errs.Add("Disks: $($_.Exception.Message)") }

    # ---- UPDATES ----
    $hotfix = @(); $newestHf = $null; $pending = @(); $wuCfg = $null; $wuHist = @(); $wuHistErr = $null
    if (Want 'UPDATES') {
        try {
            $hotfix = @(Get-HotFix -ErrorAction Stop | ForEach-Object {
                $d = $null; try { $d = $_.InstalledOn } catch { }
                [pscustomobject]@{ HotFixID = $_.HotFixID; Description = $_.Description; InstalledOn = Iso $d; AgeDays = AgeDays $d; InstalledBy = $_.InstalledBy }
            })
            $newestHf = $hotfix | Where-Object { $null -ne $_.AgeDays } | Sort-Object AgeDays | Select-Object -First 1
        } catch { $errs.Add("HotFix: $($_.Exception.Message)") }

        if (Test-Path 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Component Based Servicing\RebootPending') { $pending += 'CBS' }
        if (Test-Path 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\WindowsUpdate\Auto Update\RebootRequired') { $pending += 'WindowsUpdate' }
        try {
            $pfro = (Get-ItemProperty 'HKLM:\SYSTEM\CurrentControlSet\Control\Session Manager' -Name PendingFileRenameOperations -ErrorAction Stop).PendingFileRenameOperations
            if ($pfro) { $pending += 'PendingFileRename' }
        } catch { }
        try {
            $cn1 = (Get-ItemProperty 'HKLM:\SYSTEM\CurrentControlSet\Control\ComputerName\ActiveComputerName' -ErrorAction Stop).ComputerName
            $cn2 = (Get-ItemProperty 'HKLM:\SYSTEM\CurrentControlSet\Control\ComputerName\ComputerName' -ErrorAction Stop).ComputerName
            if ($cn1 -ne $cn2) { $pending += 'ComputerRename' }
        } catch { }

        $pol = Get-ItemProperty 'HKLM:\SOFTWARE\Policies\Microsoft\Windows\WindowsUpdate' -ErrorAction SilentlyContinue
        $au  = Get-ItemProperty 'HKLM:\SOFTWARE\Policies\Microsoft\Windows\WindowsUpdate\AU' -ErrorAction SilentlyContinue
        $wuCfg = [pscustomobject]@{
            WUServer     = if ($pol) { $pol.WUServer } else { $null }
            UseWUServer  = if ($au) { $au.UseWUServer } else { $null }
            NoAutoUpdate = if ($au) { $au.NoAutoUpdate } else { $null }
            AUOptions    = if ($au) { $au.AUOptions } else { $null }
        }

        try {
            $session  = New-Object -ComObject Microsoft.Update.Session
            $searcher = $session.CreateUpdateSearcher()
            $total = $searcher.GetTotalHistoryCount()
            if ($total -gt 0) {
                $wuHist = @($searcher.QueryHistory(0, [math]::Min($total, 300)) | Where-Object { $_.Date -gt $now.AddDays(-30) } | ForEach-Object {
                    [pscustomobject]@{
                        Date       = Iso $_.Date
                        Title      = $_.Title
                        Operation  = [int]$_.Operation    # 1 install, 2 uninstall
                        ResultCode = [int]$_.ResultCode   # 2 ok, 3 ok w/ errors, 4 failed, 5 aborted
                        HResult    = ('0x{0:X8}' -f $_.HResult)
                    }
                })
            }
        } catch { $wuHistErr = $_.Exception.Message }
    }

    # ---- SERVICES ----
    $services = @()
    if (Want 'SERVICES') {
        try {
            $verCache = @{}
            $services = @(Get-CimInstance Win32_Service -ErrorAction Stop | ForEach-Object {
                $svc = $_
                $exe = Get-ExePath $svc.PathName
                $file = $exe
                $regBase = "HKLM:\SYSTEM\CurrentControlSet\Services\$($svc.Name)"
                if ($exe -and $exe -match '\\svchost\.exe$') {
                    $dll = (Get-ItemProperty "$regBase\Parameters" -Name ServiceDll -ErrorAction SilentlyContinue).ServiceDll
                    if (-not $dll) { $dll = (Get-ItemProperty $regBase -Name ServiceDll -ErrorAction SilentlyContinue).ServiceDll }
                    if ($dll) { $file = [Environment]::ExpandEnvironmentVariables($dll) }
                }
                $fv = $null; $pv = $null; $company = $null; $product = $null
                if ($file) {
                    if (-not $verCache.ContainsKey($file)) {
                        $vi = $null
                        try { $vi = (Get-Item -LiteralPath $file -ErrorAction Stop).VersionInfo } catch { }
                        $verCache[$file] = $vi
                    }
                    $vi = $verCache[$file]
                    if ($vi) { $fv = $vi.FileVersion; $pv = $vi.ProductVersion; $company = $vi.CompanyName; $product = $vi.ProductName }
                }
                $unquoted = $false
                if ($svc.PathName -and -not $svc.PathName.Trim().StartsWith('"') -and $exe -and $exe.Contains(' ')) { $unquoted = $true }
                [pscustomobject]@{
                    Name           = $svc.Name
                    DisplayName    = $svc.DisplayName
                    State          = $svc.State
                    StartMode      = $svc.StartMode
                    DelayedAuto    = $svc.DelayedAutoStart
                    TriggerStart   = (Test-Path "$regBase\TriggerInfo")
                    ExitCode       = $svc.ExitCode
                    StartName      = $svc.StartName
                    ProcessId      = $svc.ProcessId
                    PathName       = $svc.PathName
                    BinaryFile     = $file
                    FileVersion    = $fv
                    ProductVersion = $pv
                    Company        = $company
                    Product        = $product
                    UnquotedPath   = $unquoted
                }
            })
        } catch { $errs.Add("Services: $($_.Exception.Message)") }
    }

    # ---- SOFTWARE ----
    $software = @()
    if (Want 'SOFTWARE') {
        try {
            $keys = 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\*',
                    'HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall\*'
            $seen = @{}
            $software = @(Get-ItemProperty $keys -ErrorAction SilentlyContinue |
                Where-Object { $_.DisplayName -and -not $_.SystemComponent -and -not $_.ParentKeyName } |
                ForEach-Object {
                    $k = "$($_.DisplayName)|$($_.DisplayVersion)"
                    if (-not $seen.ContainsKey($k)) {
                        $seen[$k] = $true
                        [pscustomobject]@{
                            Name        = $_.DisplayName
                            Version     = $_.DisplayVersion
                            Publisher   = $_.Publisher
                            InstallDate = $_.InstallDate
                            Arch        = if ($_.PSPath -match 'WOW6432Node') { 'x86' } else { 'x64' }
                        }
                    }
                } | Sort-Object Name)
        } catch { $errs.Add("Software: $($_.Exception.Message)") }
    }

    # ---- FEATURES ----
    $features = @(); $featErr = $null
    if (Want 'FEATURES') {
        if (Get-Command Get-WindowsFeature -ErrorAction SilentlyContinue) {
            try {
                $features = @(Get-WindowsFeature -ErrorAction Stop | Where-Object { $_.Installed } | ForEach-Object {
                    [pscustomobject]@{ Name = $_.Name; DisplayName = $_.DisplayName; FeatureType = "$($_.FeatureType)"; Depth = $_.Depth }
                })
            } catch { $featErr = $_.Exception.Message }
        } else { $featErr = 'Get-WindowsFeature not available (not a server SKU or ServerManager module missing)' }
    }

    # ---- EVENTS ----
    $events = @()
    if (Want 'EVENTS') {
        $start = $now.AddHours(-$EventHoursBack)
        foreach ($log in 'System', 'Application') {
            $ev = @()
            try {
                $ev = @(Get-WinEvent -FilterHashtable @{ LogName = $log; Level = 1, 2; StartTime = $start } -MaxEvents $MaxEventsPerLog -ErrorAction Stop)
            } catch {
                if ($_.FullyQualifiedErrorId -notlike 'NoMatchingEventsFound*') { $errs.Add("Events/$($log): $($_.Exception.Message)") }
                continue
            }
            $capped = ($ev.Count -ge $MaxEventsPerLog)
            $events += @($ev | Group-Object ProviderName, Id | ForEach-Object {
                $g = @($_.Group | Sort-Object TimeCreated -Descending)
                $newest = $g[0]
                $msg = $null
                try { $msg = $newest.Message } catch { }
                if ($msg) { $msg = ($msg -replace '[\u200E\u200F\u202A-\u202E]', '' -replace '\s+', ' ').Trim(); if ($msg.Length -gt 300) { $msg = $msg.Substring(0, 300) + '...' } }
                [pscustomobject]@{
                    Log          = $log
                    Provider     = $newest.ProviderName
                    EventId      = $newest.Id
                    Level        = ($g | Measure-Object Level -Minimum).Minimum   # 1 critical, 2 error
                    Count        = $g.Count
                    First        = Iso $g[-1].TimeCreated
                    Last         = Iso $newest.TimeCreated
                    Message      = $msg
                    LogCapped    = $capped
                }
            })
        }
    }

    # ---- DEFENDER ----
    $defender = $null; $defErr = $null
    if (Want 'DEFENDER') {
        if (Get-Command Get-MpComputerStatus -ErrorAction SilentlyContinue) {
            try {
                $mp = Get-MpComputerStatus -ErrorAction Stop
                $defender = [pscustomobject]@{
                    AMServiceEnabled          = $mp.AMServiceEnabled
                    AntivirusEnabled          = $mp.AntivirusEnabled
                    RealTimeProtectionEnabled = $mp.RealTimeProtectionEnabled
                    AMRunningMode             = $mp.AMRunningMode
                    SignatureLastUpdated      = Iso $mp.AntivirusSignatureLastUpdated
                    SignatureAgeDays          = $mp.AntivirusSignatureAge
                    AMProductVersion          = $mp.AMProductVersion
                }
            } catch { $defErr = $_.Exception.Message }
        } else { $defErr = 'Defender module not present' }
    }

    # ---- CERTS ----
    $certs = @()
    if (Want 'CERTS') {
        try {
            $certs = @(Get-ChildItem Cert:\LocalMachine\My -ErrorAction Stop | ForEach-Object {
                [pscustomobject]@{
                    Subject       = $_.Subject
                    Issuer        = $_.Issuer
                    NotAfter      = Iso $_.NotAfter
                    DaysLeft      = [math]::Floor(($_.NotAfter - $now).TotalDays)
                    HasPrivateKey = $_.HasPrivateKey
                    Thumbprint    = $_.Thumbprint
                }
            })
        } catch { $errs.Add("Certs: $($_.Exception.Message)") }
    }

    $result = [pscustomobject]@{
        CollectorVersion = $CollectorVersion
        CollectedAt      = Iso $now
        ComputerName     = $env:COMPUTERNAME
        PSVersion        = "$($PSVersionTable.PSVersion)"
        OS               = $osInfo
        Hardware         = $hw
        Disks            = @($disks)
        HotFixes         = @($hotfix)
        NewestHotFix     = $newestHf
        PendingReboot    = @($pending)
        WindowsUpdate    = [pscustomobject]@{ Config = $wuCfg; History30d = @($wuHist); HistoryError = $wuHistErr }
        Services         = @($services)
        Software         = @($software)
        Features         = @($features)
        FeaturesError    = $featErr
        Events           = @($events)
        Defender         = $defender
        DefenderError    = $defErr
        Certificates     = @($certs)
        Errors           = @($errs)
    }
    return ($result | ConvertTo-Json -Depth 6 -Compress)
}

# ---------------------------------------------------------------------------------------
# Runner-side helpers
# ---------------------------------------------------------------------------------------
$Findings = New-Object System.Collections.Generic.List[object]
function Add-Finding {
    param(
        [ValidateSet('FAIL', 'WARN', 'UNVERIFIED', 'INFO')][string]$Severity,
        [string]$Target, [string]$Section, [string]$Code, [string]$Message
    )
    $Findings.Add([pscustomobject]@{ Severity = $Severity; Target = $Target; Section = $Section; Code = $Code; Message = $Message })
}
function Write-Step([string]$Text) { Write-Host ("[{0:HH:mm:ss}] {1}" -f (Get-Date), $Text) -ForegroundColor Cyan }
function Get-Prop($Obj, [string]$Name) {
    # StrictMode-safe property read (JSON objects may lack a property on older collectors).
    if ($null -eq $Obj) { return $null }
    $p = $Obj.PSObject.Properties[$Name]
    if ($p) { return $p.Value } else { return $null }
}
function Write-Utf8Bom([string]$Path, [string]$Text) {
    [System.IO.File]::WriteAllText($Path, $Text, (New-Object System.Text.UTF8Encoding $true))
}
$CsvEncoding = if ($PSVersionTable.PSVersion.Major -ge 6) { 'utf8BOM' } else { 'UTF8' }
function Export-Report([object[]]$Rows, [string]$Name) {
    $path = Join-Path $RunDir $Name
    if ($Rows -and @($Rows).Count -gt 0) {
        $Rows | Export-Csv -LiteralPath $path -NoTypeInformation -Encoding $CsvEncoding -Delimiter $CsvDelimiter
    } else {
        Write-Utf8Bom $path ''
    }
}
function Format-Md([object]$v) {
    if ($null -eq $v) { return '' }
    return ("$v" -replace '\|', '/' -replace '\r?\n', ' ')
}
function Test-IsLocal([string]$Name) {
    $n = $Name.ToLowerInvariant()
    if ($n -in @('.', 'localhost', '127.0.0.1', '::1')) { return $true }
    $short = ($n -split '\.')[0]
    return ($short -eq $env:COMPUTERNAME.ToLowerInvariant())
}
function Get-OsSupport([string]$OsName) {
    # Returns @(Severity, Message) or $null. Dates are Microsoft lifecycle end-of-support.
    if (-not $OsName) { return $null }
    if ($OsName -match 'Windows Server (2003|2008|2012)') { return @('FAIL', "$OsName is out of support (2012/2012 R2 ended 2023-10-10, older earlier)") }
    if ($OsName -match 'Windows Server 2016') { return @('WARN', "$OsName extended support ends 2027-01-12 - plan the upgrade") }
    if ($OsName -match 'Windows (XP|Vista|7|8)\b') { return @('FAIL', "$OsName is out of support") }
    if ($OsName -match 'Windows 10') { return @('WARN', "$OsName reached end of support 2025-10-14 (ESU only)") }
    return $null
}

$SkipList = @($Skip | ForEach-Object { $_.ToUpperInvariant() })

# ---------------------------------------------------------------------------------------
# Output folder
# ---------------------------------------------------------------------------------------
$RunDir = Join-Path $OutputPath ($RunStart.ToString('yyyyMMdd-HHmmss'))
$RawDir = Join-Path $RunDir 'raw'
New-Item -ItemType Directory -Path $RawDir -Force | Out-Null
Write-Step "Invoke-ServerInventory $ScriptVersion - output: $RunDir"

# ---------------------------------------------------------------------------------------
# AD section
# ---------------------------------------------------------------------------------------
$AdInfo = $null
$AdComputers = @()
$AdDcs = @()
$AdAvailable = $false
$PartOfDomain = $false
try { $PartOfDomain = [bool](Get-CimInstance Win32_ComputerSystem).PartOfDomain } catch { }

if ($SkipList -notcontains 'AD') {
    if (-not $PartOfDomain) {
        Add-Finding INFO $env:COMPUTERNAME 'AD' 'AD_NOT_JOINED' 'Runner is not domain-joined - AD section skipped.'
    } elseif (-not (Get-Module -ListAvailable -Name ActiveDirectory)) {
        Add-Finding UNVERIFIED $env:COMPUTERNAME 'AD' 'AD_MODULE_MISSING' 'Domain-joined but the ActiveDirectory module is missing (install RSAT-AD-PowerShell). AD section not run.'
    } else {
        try {
            Import-Module ActiveDirectory -ErrorAction Stop -Verbose:$false
            $AdAvailable = $true
        } catch {
            Add-Finding UNVERIFIED $env:COMPUTERNAME 'AD' 'AD_MODULE_LOAD' "ActiveDirectory module failed to load: $($_.Exception.Message)"
        }
    }
}

if ($AdAvailable) {
    Write-Step 'AD: domain, DCs, computers'
    try {
        $dom = Get-ADDomain
        $forest = Get-ADForest
        $AdInfo = [ordered]@{
            Domain               = $dom.DNSRoot
            NetBIOS              = $dom.NetBIOSName
            DomainMode           = "$($dom.DomainMode)"
            ForestMode           = "$($forest.ForestMode)"
            PDCEmulator          = $dom.PDCEmulator
            RIDMaster            = $dom.RIDMaster
            InfrastructureMaster = $dom.InfrastructureMaster
            SchemaMaster         = $forest.SchemaMaster
            DomainNamingMaster   = $forest.DomainNamingMaster
            ReplicationFailures  = $null
        }
        $AdDcs = @(Get-ADDomainController -Filter * | ForEach-Object {
            [pscustomobject]@{
                Name            = $_.Name
                HostName        = $_.HostName
                Site            = $_.Site
                IPv4Address     = $_.IPv4Address
                OperatingSystem = $_.OperatingSystem
                IsGlobalCatalog = $_.IsGlobalCatalog
                IsReadOnly      = $_.IsReadOnly
                FSMORoles       = ($_.OperationMasterRoles -join ',')
            }
        })
        try {
            $repl = @(Get-ADReplicationFailure -Target $dom.DNSRoot -Scope Domain -ErrorAction Stop | Where-Object { $_.FailureCount -gt 0 })
            $AdInfo.ReplicationFailures = $repl.Count
            foreach ($r in $repl) {
                Add-Finding FAIL $r.Server 'AD' 'AD_REPL_FAIL' ("Replication failure from {0}: {1} consecutive, last error {2}, first {3}" -f $r.Partner, $r.FailureCount, $r.LastError, $r.FirstFailureTime)
            }
        } catch {
            Add-Finding UNVERIFIED $dom.DNSRoot 'AD' 'AD_REPL_UNKNOWN' "Get-ADReplicationFailure failed: $($_.Exception.Message)"
        }
    } catch {
        Add-Finding UNVERIFIED $env:USERDNSDOMAIN 'AD' 'AD_QUERY' "AD domain query failed: $($_.Exception.Message)"
    }

    try {
        $adParams = @{
            Filter     = '*'
            Properties = 'OperatingSystem', 'OperatingSystemVersion', 'LastLogonDate', 'PasswordLastSet', 'Enabled', 'IPv4Address', 'DNSHostName', 'whenCreated', 'Description'
        }
        if ($SearchBase) { $adParams.SearchBase = $SearchBase }
        $cutoff = $RunStart.AddDays(-$InactiveDays)
        $AdComputers = @(Get-ADComputer @adParams | ForEach-Object {
            $stale = ($null -eq $_.LastLogonDate) -or ($_.LastLogonDate -lt $cutoff)
            [pscustomobject]@{
                Name               = $_.Name
                DNSHostName        = $_.DNSHostName
                Enabled            = $_.Enabled
                OperatingSystem    = $_.OperatingSystem
                OSVersion          = $_.OperatingSystemVersion
                IsServer           = ($_.OperatingSystem -like '*Server*')
                LastLogonDate      = if ($_.LastLogonDate) { $_.LastLogonDate.ToString('yyyy-MM-dd') } else { $null }
                DaysSinceLogon     = if ($_.LastLogonDate) { [math]::Floor(($RunStart - $_.LastLogonDate).TotalDays) } else { $null }
                PasswordLastSet    = if ($_.PasswordLastSet) { $_.PasswordLastSet.ToString('yyyy-MM-dd') } else { $null }
                Stale              = $stale
                IPv4Address        = $_.IPv4Address
                Created            = if ($_.whenCreated) { $_.whenCreated.ToString('yyyy-MM-dd') } else { $null }
                Description        = $_.Description
                DistinguishedName  = $_.DistinguishedName
            }
        })
        foreach ($c in $AdComputers | Where-Object { $_.Enabled }) {
            if ($c.Stale) {
                $why = if ($null -eq $c.DaysSinceLogon) { 'never logged on' } else { "last logon $($c.DaysSinceLogon) days ago" }
                Add-Finding WARN $c.Name 'AD' 'AD_STALE' "Enabled computer object is stale ($why). Retire or disable if gone."
            }
            $sup = Get-OsSupport $c.OperatingSystem
            if ($sup) { Add-Finding $sup[0] $c.Name 'AD' 'AD_OS_SUPPORT' $sup[1] }
        }
        $disabled = @($AdComputers | Where-Object { -not $_.Enabled }).Count
        if ($disabled) { Add-Finding INFO $env:USERDNSDOMAIN 'AD' 'AD_DISABLED' "$disabled disabled computer object(s) - see ad-computers.csv; candidates for cleanup." }
    } catch {
        Add-Finding UNVERIFIED $env:USERDNSDOMAIN 'AD' 'AD_COMPUTERS' "Get-ADComputer failed: $($_.Exception.Message)"
    }
}

# ---------------------------------------------------------------------------------------
# Target list
# ---------------------------------------------------------------------------------------
$Targets = @()
if ($ComputerName) {
    $Targets = @($ComputerName)
} elseif ($AdAvailable -and $AdComputers.Count) {
    $Targets = @($AdComputers | Where-Object { $_.Enabled -and $_.OperatingSystem -like 'Windows Server*' -and -not $_.Stale } |
        ForEach-Object { if ($_.DNSHostName) { $_.DNSHostName } else { $_.Name } })
    Write-Step "Targets from AD: $($Targets.Count) active Windows Server(s)"
} else {
    $Targets = @($env:COMPUTERNAME)
    Write-Step 'No -ComputerName and no AD: inventorying the local machine only'
}
if ($Exclude) {
    $Targets = @($Targets | Where-Object { $t = $_; -not ($Exclude | Where-Object { ($t -like $_) -or ((($t -split '\.')[0]) -like $_) }) })
}
$Targets = @($Targets | Sort-Object -Unique)
if (-not $Targets.Count) { throw 'No targets left to inventory (check -ComputerName / -SearchBase / -Exclude).' }

# ---------------------------------------------------------------------------------------
# Collection
# ---------------------------------------------------------------------------------------
$Collected = @{}          # target -> parsed object
$Unreachable = @{}        # target -> reason
$argList = @($EventHoursBack, $MaxEventsPerLog, $SkipList, $ScriptVersion)

$localTargets  = @($Targets | Where-Object { Test-IsLocal $_ })
$remoteTargets = @($Targets | Where-Object { -not (Test-IsLocal $_) })

foreach ($t in $localTargets) {
    Write-Step "Collecting locally: $t"
    try {
        $json = & $CollectorBlock @argList
        $Collected[$t] = $json
    } catch { $Unreachable[$t] = "Local collection failed: $($_.Exception.Message)" }
}

if ($remoteTargets.Count) {
    Write-Step "Collecting remotely over WinRM: $($remoteTargets.Count) server(s), throttle $ThrottleLimit"
    $icParams = @{
        ComputerName  = $remoteTargets
        ScriptBlock   = $CollectorBlock
        ArgumentList  = $argList
        ThrottleLimit = $ThrottleLimit
        SessionOption = (New-PSSessionOption -OpenTimeout 30000 -OperationTimeout 900000)
        ErrorAction   = 'SilentlyContinue'
        ErrorVariable = 'remoteErrors'
    }
    if ($Credential) { $icParams.Credential = $Credential }
    $remoteErrors = @()
    $out = @(Invoke-Command @icParams)
    foreach ($o in $out) {
        $key = $remoteTargets | Where-Object { $_ -eq $o.PSComputerName } | Select-Object -First 1
        if (-not $key) { $key = $o.PSComputerName }
        $Collected[$key] = [string]$o
    }
    foreach ($t in $remoteTargets | Where-Object { -not $Collected.ContainsKey($_) }) {
        $e = $remoteErrors | Where-Object {
            ("$($_.TargetObject)" -eq $t) -or ($_.PSObject.Properties['OriginInfo'] -and $_.OriginInfo -and $_.OriginInfo.PSComputerName -eq $t)
        } | Select-Object -First 1
        $Unreachable[$t] = if ($e) { ($e.Exception.Message -replace '\s+', ' ').Trim() } else { 'No result returned (WinRM)' }
    }
}

# ---------------------------------------------------------------------------------------
# Analysis
# ---------------------------------------------------------------------------------------
$EventRules = @(
    @{ P = '^Microsoft-Windows-Kernel-Power$'; Ids = @(41);           Code = 'EV_UNEXPECTED_REBOOT'; Text = 'Unexpected reboot / power loss (Kernel-Power 41)' }
    @{ P = '^EventLog$';                       Ids = @(6008);         Code = 'EV_UNEXPECTED_SHUTDOWN'; Text = 'Unexpected shutdown (EventLog 6008)' }
    @{ P = '^(Microsoft-Windows-WER-SystemErrorReporting|BugCheck)$'; Ids = @(1001); Code = 'EV_BUGCHECK'; Text = 'Bugcheck / blue screen' }
    @{ P = '^Microsoft-Windows-WHEA-Logger$';  Ids = $null;           Code = 'EV_HARDWARE'; Text = 'Hardware error (WHEA)' }
    @{ P = '^(disk|Disk|Ntfs|Microsoft-Windows-Ntfs|storport|stornvme|storahci|volmgr|iScsiPrt|mpio)$'; Ids = $null; Code = 'EV_STORAGE'; Text = 'Disk / storage / filesystem error' }
    @{ P = '^Service Control Manager$';        Ids = @(7031, 7034, 7023, 7024, 7000, 7001, 7009, 7011); Code = 'EV_SERVICE_FAIL'; Text = 'Service crashed or failed to start' }
    @{ P = '^Microsoft-Windows-WindowsUpdateClient$'; Ids = $null;    Code = 'EV_UPDATE_FAIL'; Text = 'Windows Update failure' }
    @{ P = '^(NETLOGON|Microsoft-Windows-Security-Kerberos|Kerberos|LsaSrv)$'; Ids = $null; Code = 'EV_DOMAIN_AUTH'; Text = 'Domain trust / secure channel / Kerberos error' }
    @{ P = '^Microsoft-Windows-GroupPolicy$';  Ids = $null;           Code = 'EV_GPO'; Text = 'Group Policy processing error' }
    @{ P = '^(Microsoft-Windows-Time-Service|W32Time)$'; Ids = $null; Code = 'EV_TIME'; Text = 'Time service error' }
    @{ P = '^(Microsoft-Windows-DNS-Client)$'; Ids = @(1014);         Code = 'EV_DNS'; Text = 'DNS name resolution timeouts' }
    @{ P = '^(Application Error|Application Hang|\.NET Runtime)$'; Ids = $null; Code = 'EV_APP_CRASH'; Text = 'Application crash/hang' }
)

$ServerRows = New-Object System.Collections.Generic.List[object]
$SvcRows    = New-Object System.Collections.Generic.List[object]
$SwRows     = New-Object System.Collections.Generic.List[object]
$HfRows     = New-Object System.Collections.Generic.List[object]
$EvRows     = New-Object System.Collections.Generic.List[object]
$FtRows     = New-Object System.Collections.Generic.List[object]
$Parsed     = @{}

foreach ($t in $Unreachable.Keys) {
    Add-Finding FAIL $t 'CONNECT' 'UNREACHABLE' "Could not collect - $($Unreachable[$t]). Nothing below is verified for this server."
    $ServerRows.Add([pscustomobject]@{ Computer = $t; Status = 'UNREACHABLE'; Detail = $Unreachable[$t] })
}

foreach ($t in ($Collected.Keys | Sort-Object)) {
    $raw = $Collected[$t]
    $safeName = ($t -replace '[^\w\.-]', '_')
    Write-Utf8Bom (Join-Path $RawDir "$safeName.json") $raw
    try { $d = $raw | ConvertFrom-Json } catch {
        Add-Finding UNVERIFIED $t 'CONNECT' 'PARSE_FAIL' "Collector output could not be parsed: $($_.Exception.Message)"
        continue
    }
    $Parsed[$t] = $d
    $name = $t
    $os = $d.OS

    foreach ($e in @($d.Errors)) { if ($e) { Add-Finding UNVERIFIED $name 'COLLECT' 'COLLECTOR_ERROR' $e } }

    # OS support + uptime
    $sup = Get-OsSupport $os.Caption
    if ($sup) { Add-Finding $sup[0] $name 'OS' 'OS_SUPPORT' $sup[1] }
    if ($null -ne $os.UptimeDays -and $os.UptimeDays -gt 60) {
        Add-Finding WARN $name 'OS' 'UPTIME_LONG' "Up $($os.UptimeDays) days - not rebooted since $($os.LastBoot), so recent cumulative updates cannot be active."
    }

    # Disks
    foreach ($dk in @($d.Disks)) {
        if ($null -eq $dk.FreePct) { continue }
        if ($dk.FreePct -lt 5) { Add-Finding FAIL $name 'OS' 'DISK_LOW' "$($dk.Drive) only $($dk.FreePct)% free ($($dk.FreeGB) of $($dk.SizeGB) GB)" }
        elseif ($dk.FreePct -lt 15) { Add-Finding WARN $name 'OS' 'DISK_LOW' "$($dk.Drive) $($dk.FreePct)% free ($($dk.FreeGB) of $($dk.SizeGB) GB)" }
    }

    # Updates
    $newest = $d.NewestHotFix
    if ($SkipList -notcontains 'UPDATES') {
        if ($null -eq $newest) {
            Add-Finding UNVERIFIED $name 'UPDATES' 'PATCH_UNKNOWN' 'No hotfix with an install date found - patch age could not be determined.'
        } elseif ($newest.AgeDays -gt $PatchFailDays) {
            Add-Finding FAIL $name 'UPDATES' 'PATCH_AGE' "Newest hotfix $($newest.HotFixID) installed $(($newest.InstalledOn -split ' ')[0]) ($([int]$newest.AgeDays) days ago)."
        } elseif ($newest.AgeDays -gt $PatchWarnDays) {
            Add-Finding WARN $name 'UPDATES' 'PATCH_AGE' "Newest hotfix $($newest.HotFixID) installed $(($newest.InstalledOn -split ' ')[0]) ($([int]$newest.AgeDays) days ago)."
        }
        $pr = @($d.PendingReboot)
        if ($pr -contains 'CBS' -or $pr -contains 'WindowsUpdate' -or $pr -contains 'ComputerRename') {
            Add-Finding WARN $name 'UPDATES' 'PENDING_REBOOT' "Reboot pending: $($pr -join ', ')"
        } elseif ($pr -contains 'PendingFileRename') {
            Add-Finding INFO $name 'UPDATES' 'PENDING_FILE_RENAME' 'PendingFileRenameOperations set (often an installer/AV, not necessarily a patch).'
        }
        $wu = $d.WindowsUpdate
        if ($wu.HistoryError) {
            Add-Finding UNVERIFIED $name 'UPDATES' 'WU_HISTORY' "Windows Update history not readable: $($wu.HistoryError)"
        } else {
            $failed = @($wu.History30d | Where-Object { $_.ResultCode -in 4, 5 })
            if ($failed.Count) {
                $titles = ($failed | Select-Object -First 3 | ForEach-Object { "$($_.Title) [$($_.HResult)]" }) -join '; '
                Add-Finding WARN $name 'UPDATES' 'WU_FAILED' "$($failed.Count) failed/aborted update install(s) last 30 days: $titles"
            }
        }
        if ($wu.Config -and $wu.Config.NoAutoUpdate -eq 1) {
            Add-Finding INFO $name 'UPDATES' 'WU_AUTO_OFF' 'Automatic Updates disabled by policy (NoAutoUpdate=1) - patching must happen some other way.'
        }
    }

    # Services
    $autoStopped = 0
    foreach ($s in @($d.Services)) {
        $SvcRows.Add([pscustomobject]@{
            Computer = $name; Name = $s.Name; DisplayName = $s.DisplayName; State = $s.State; StartMode = $s.StartMode
            DelayedAuto = $s.DelayedAuto; TriggerStart = $s.TriggerStart; ExitCode = $s.ExitCode; StartName = $s.StartName
            FileVersion = $s.FileVersion; ProductVersion = $s.ProductVersion; Company = $s.Company; Product = $s.Product
            BinaryFile = $s.BinaryFile; PathName = $s.PathName
        })
        if ($s.StartMode -eq 'Auto' -and $s.State -ne 'Running' -and -not $s.TriggerStart) {
            $sname = $s.Name
            $ignored = $IgnoreStoppedService | Where-Object { $sname -like $_ }
            if (-not $ignored) {
                $autoStopped++
                Add-Finding WARN $name 'SERVICES' 'SVC_AUTO_STOPPED' "Automatic service '$($s.DisplayName)' ($($s.Name)) is $($s.State), exit code $($s.ExitCode)"
            }
        }
        if ($s.UnquotedPath) {
            Add-Finding WARN $name 'SERVICES' 'SVC_UNQUOTED_PATH' "Unquoted service path with spaces (privilege-escalation risk): $($s.Name) -> $($s.PathName)"
        }
        if ($s.StartName -and $s.StartName -notmatch '^(LocalSystem|NT AUTHORITY\\|NT SERVICE\\|\.\\LocalSystem)' -and $s.StartName -notmatch '\$$') {
            Add-Finding INFO $name 'SERVICES' 'SVC_USER_ACCOUNT' "Service '$($s.Name)' runs as account '$($s.StartName)' (password to manage; consider gMSA)"
        }
    }

    foreach ($x in @($d.Software)) { $SwRows.Add([pscustomobject]@{ Computer = $name; Name = $x.Name; Version = $x.Version; Publisher = $x.Publisher; InstallDate = $x.InstallDate; Arch = $x.Arch }) }
    foreach ($x in @($d.HotFixes)) { $HfRows.Add([pscustomobject]@{ Computer = $name; HotFixID = $x.HotFixID; Description = $x.Description; InstalledOn = $x.InstalledOn; AgeDays = $x.AgeDays; InstalledBy = $x.InstalledBy }) }
    foreach ($x in @($d.Features)) { $FtRows.Add([pscustomobject]@{ Computer = $name; Name = $x.Name; DisplayName = $x.DisplayName; FeatureType = $x.FeatureType }) }
    if ($d.FeaturesError -and $SkipList -notcontains 'FEATURES') { Add-Finding INFO $name 'FEATURES' 'FEATURES_NA' $d.FeaturesError }

    # Events
    $errCount = 0; $critCount = 0
    foreach ($ev in @($d.Events)) {
        $errCount += $ev.Count
        if ($ev.Level -eq 1) { $critCount += $ev.Count }
        $tag = $null
        foreach ($r in $EventRules) {
            if ($ev.Provider -match $r.P -and ($null -eq $r.Ids -or $r.Ids -contains [int]$ev.EventId)) { $tag = $r; break }
        }
        $EvRows.Add([pscustomobject]@{
            Computer = $name; Log = $ev.Log; Provider = $ev.Provider; EventId = $ev.EventId
            Level = if ($ev.Level -eq 1) { 'Critical' } else { 'Error' }; Count = $ev.Count
            First = $ev.First; Last = $ev.Last; Category = if ($tag) { $tag.Code } else { '' }; Message = $ev.Message
        })
        if ($tag) {
            $sev = if ($tag.Code -eq 'EV_APP_CRASH' -or $tag.Code -eq 'EV_DNS') { 'INFO' } else { 'WARN' }
            Add-Finding $sev $name 'EVENTS' $tag.Code ("{0}: {1}/{2} x{3} (last {4}) - {5}" -f $tag.Text, $ev.Provider, $ev.EventId, $ev.Count, $ev.Last, $ev.Message)
        }
    }
    if (@($d.Events | Where-Object { $_.LogCapped }).Count) {
        Add-Finding INFO $name 'EVENTS' 'EV_CAPPED' "Event read hit -MaxEventsPerLog $MaxEventsPerLog - counts are a lower bound."
    }

    # Defender
    if ($SkipList -notcontains 'DEFENDER') {
        $df = $d.Defender
        if ($null -eq $df) {
            Add-Finding INFO $name 'DEFENDER' 'DEFENDER_NA' "Defender status not available: $($d.DefenderError). Confirm another AV is installed (see software.csv)."
        } else {
            if (-not $df.AntivirusEnabled) {
                Add-Finding WARN $name 'DEFENDER' 'DEFENDER_OFF' "Defender antivirus not enabled (mode: $($df.AMRunningMode)) - confirm another AV product protects this server."
            } else {
                if (-not $df.RealTimeProtectionEnabled) { Add-Finding WARN $name 'DEFENDER' 'DEFENDER_RTP_OFF' 'Defender real-time protection is off.' }
                if ($null -ne $df.SignatureAgeDays -and $df.SignatureAgeDays -gt 7) { Add-Finding WARN $name 'DEFENDER' 'DEFENDER_SIG_OLD' "Defender signatures $($df.SignatureAgeDays) days old (last $($df.SignatureLastUpdated))." }
            }
        }
    }

    # Certificates
    foreach ($c in @($d.Certificates)) {
        if ($c.DaysLeft -lt 0) {
            Add-Finding INFO $name 'CERTS' 'CERT_EXPIRED' "Expired certificate still in LocalMachine\My: $($c.Subject) (expired $($c.NotAfter))"
        } elseif ($c.DaysLeft -le 30) {
            Add-Finding WARN $name 'CERTS' 'CERT_EXPIRING' "Certificate expires in $($c.DaysLeft) days: $($c.Subject) ($($c.NotAfter))"
        }
    }

    $minDisk = @($d.Disks | Where-Object { $null -ne $_.FreePct } | Sort-Object FreePct | Select-Object -First 1)
    $ServerRows.Add([pscustomobject]@{
        Computer          = $name
        Status            = if (@($d.Errors).Count) { 'PARTIAL' } else { 'OK' }
        Detail            = if (@($d.Errors).Count) { "$(@($d.Errors).Count) collector error(s)" } else { '' }
        OS                = $os.Caption
        Build             = if ($null -ne $os.UBR) { "$($os.Build).$($os.UBR)" } else { "$($os.Build)" }
        Role              = if ($os.DomainRole -ge 4) { 'DC' } elseif ($os.PartOfDomain) { 'Member' } else { 'Standalone' }
        UptimeDays        = $os.UptimeDays
        NewestHotFix      = if ($newest) { $newest.HotFixID } else { $null }
        NewestHotFixDate  = if ($newest) { $newest.InstalledOn } else { $null }
        PatchAgeDays      = if ($newest) { $newest.AgeDays } else { $null }
        PendingReboot     = (@($d.PendingReboot) -join ',')
        WUServer          = if ($d.WindowsUpdate.Config) { $d.WindowsUpdate.Config.WUServer } else { $null }
        MinDiskFree       = if ($minDisk) { "$($minDisk[0].Drive) $($minDisk[0].FreePct)%" } else { $null }
        CPUs              = $d.Hardware.LogicalCPUs
        MemoryGB          = $d.Hardware.MemoryGB
        Model             = $d.Hardware.Model
        Services          = @($d.Services).Count
        AutoStopped       = $autoStopped
        Software          = @($d.Software).Count
        ErrorEvents       = $errCount
        CriticalEvents    = $critCount
        DefenderSigAge    = if ($d.Defender) { $d.Defender.SignatureAgeDays } else { $null }
        CollectorPS       = $d.PSVersion
    })
}

# ---------------------------------------------------------------------------------------
# Write CSVs
# ---------------------------------------------------------------------------------------
$sevOrder = @{ FAIL = 0; WARN = 1; UNVERIFIED = 2; INFO = 3 }
$SortedFindings = @($Findings | Sort-Object @{ Expression = { $sevOrder[$_.Severity] } }, Target, Section, Code)

Export-Report $SortedFindings 'findings.csv'
Export-Report @($ServerRows | ForEach-Object { $_ }) 'servers.csv'
Export-Report $SvcRows.ToArray() 'services.csv'
Export-Report $SwRows.ToArray() 'software.csv'
Export-Report $HfRows.ToArray() 'hotfixes.csv'
Export-Report $EvRows.ToArray() 'events.csv'
Export-Report $FtRows.ToArray() 'features.csv'
Export-Report $AdComputers 'ad-computers.csv'
Export-Report $AdDcs 'ad-dcs.csv'

# ---------------------------------------------------------------------------------------
# REPORT.md
# ---------------------------------------------------------------------------------------
$sb = New-Object System.Text.StringBuilder
function Add-ReportLine([string]$Line = '') { [void]$sb.AppendLine($Line) }

$counts = @{}
foreach ($s in 'FAIL', 'WARN', 'UNVERIFIED', 'INFO') { $counts[$s] = @($SortedFindings | Where-Object { $_.Severity -eq $s }).Count }
$okServers = @($ServerRows | Where-Object { $_.Status -ne 'UNREACHABLE' }).Count

Add-ReportLine "# Server inventory - $($RunStart.ToString('yyyy-MM-dd HH:mm'))"
Add-ReportLine ''
Add-ReportLine "_Invoke-ServerInventory $ScriptVersion - read-only. Run by $env:USERDOMAIN\$env:USERNAME on $env:COMPUTERNAME (PowerShell $($PSVersionTable.PSVersion)). Event window: last $EventHoursBack h. Skipped sections: $(if ($SkipList.Count) { $SkipList -join ', ' } else { 'none' })._"
Add-ReportLine ''
Add-ReportLine '## Overview'
Add-ReportLine ''
Add-ReportLine '| Item | Value |'
Add-ReportLine '|---|---|'
if ($AdInfo) { Add-ReportLine "| Domain | $($AdInfo.Domain) ($($AdInfo.NetBIOS)), domain mode $($AdInfo.DomainMode), forest mode $($AdInfo.ForestMode) |" }
Add-ReportLine "| Servers targeted | $($Targets.Count) |"
Add-ReportLine "| Collected | $okServers |"
Add-ReportLine "| Unreachable | $($Unreachable.Count) |"
Add-ReportLine "| Findings | FAIL $($counts.FAIL) / WARN $($counts.WARN) / UNVERIFIED $($counts.UNVERIFIED) / INFO $($counts.INFO) |"
if ($AdComputers.Count) {
    $en = @($AdComputers | Where-Object { $_.Enabled })
    Add-ReportLine "| AD computer objects | $($AdComputers.Count) total, $($en.Count) enabled, $(@($en | Where-Object { $_.IsServer }).Count) enabled servers, $(@($en | Where-Object { $_.Stale }).Count) enabled but stale (>$InactiveDays d) |"
}
Add-ReportLine ''

Add-ReportLine '## Findings (FAIL / WARN / UNVERIFIED)'
Add-ReportLine ''
$main = @($SortedFindings | Where-Object { $_.Severity -ne 'INFO' })
if ($main.Count) {
    Add-ReportLine '| Severity | Target | Section | Code | Message |'
    Add-ReportLine '|---|---|---|---|---|'
    foreach ($f in $main) { Add-ReportLine "| $($f.Severity) | $(Format-Md $f.Target) | $($f.Section) | $($f.Code) | $(Format-Md $f.Message) |" }
} else { Add-ReportLine '_None._' }
Add-ReportLine ''

Add-ReportLine '## Servers'
Add-ReportLine ''
Add-ReportLine '| Server | Status | OS | Build | Role | Uptime d | Newest KB (date) | Pending reboot | Min disk free | Auto-stopped svc | Error / critical events |'
Add-ReportLine '|---|---|---|---|---|---|---|---|---|---|---|'
foreach ($r in ($ServerRows | Sort-Object Computer)) {
    if ($r.Status -eq 'UNREACHABLE') {
        Add-ReportLine "| $(Format-Md $r.Computer) | UNREACHABLE | | | | | | | | | $(Format-Md $r.Detail) |"
        continue
    }
    $kb = if ($r.NewestHotFix) { "$($r.NewestHotFix) ($(($r.NewestHotFixDate -split ' ')[0]))" } else { 'UNVERIFIED' }
    Add-ReportLine "| $(Format-Md $r.Computer) | $($r.Status) | $(Format-Md $r.OS) | $($r.Build) | $($r.Role) | $($r.UptimeDays) | $kb | $(Format-Md $r.PendingReboot) | $($r.MinDiskFree) | $($r.AutoStopped) | $($r.ErrorEvents) / $($r.CriticalEvents) |"
}
Add-ReportLine ''

if ($AdInfo) {
    Add-ReportLine '## Active Directory (light pass)'
    Add-ReportLine ''
    Add-ReportLine "- FSMO: PDC $($AdInfo.PDCEmulator), RID $($AdInfo.RIDMaster), Infrastructure $($AdInfo.InfrastructureMaster), Schema $($AdInfo.SchemaMaster), Naming $($AdInfo.DomainNamingMaster)"
    $rf = if ($null -eq $AdInfo.ReplicationFailures) { 'UNVERIFIED' } else { $AdInfo.ReplicationFailures }
    Add-ReportLine "- Replication failures: $rf"
    Add-ReportLine ''
    if ($AdDcs.Count) {
        Add-ReportLine '| DC | Site | IPv4 | OS | GC | RODC | FSMO |'
        Add-ReportLine '|---|---|---|---|---|---|---|'
        foreach ($dc in $AdDcs) { Add-ReportLine "| $($dc.HostName) | $($dc.Site) | $($dc.IPv4Address) | $(Format-Md $dc.OperatingSystem) | $($dc.IsGlobalCatalog) | $($dc.IsReadOnly) | $($dc.FSMORoles) |" }
        Add-ReportLine ''
    }
    $osGroups = @($AdComputers | Where-Object { $_.Enabled } | Group-Object OperatingSystem | Sort-Object Count -Descending)
    if ($osGroups.Count) {
        Add-ReportLine '| Operating system (enabled objects) | Count | Stale |'
        Add-ReportLine '|---|---|---|'
        foreach ($g in $osGroups) {
            $osn = if ($g.Name) { $g.Name } else { '(empty - not Windows or never joined)' }
            Add-ReportLine "| $(Format-Md $osn) | $($g.Count) | $(@($g.Group | Where-Object { $_.Stale }).Count) |"
        }
        Add-ReportLine ''
    }
    Add-ReportLine '_For a full domain audit (replication detail, DNS, LDAPS/CA, privileged accounts, LAPS, delegation) run DomainScanner\Invoke-DomainHealthAudit.ps1._'
    Add-ReportLine ''
}

$evTop = @($EvRows | Sort-Object Count -Descending | Select-Object -First 25)
if ($evTop.Count) {
    Add-ReportLine "## Top event groups (all servers, last $EventHoursBack h)"
    Add-ReportLine ''
    Add-ReportLine '| Server | Log | Source / ID | Level | Count | Last | Category | Message (newest) |'
    Add-ReportLine '|---|---|---|---|---|---|---|---|'
    foreach ($e in $evTop) { Add-ReportLine "| $(Format-Md $e.Computer) | $($e.Log) | $(Format-Md $e.Provider) / $($e.EventId) | $($e.Level) | $($e.Count) | $($e.Last) | $($e.Category) | $(Format-Md $e.Message) |" }
    Add-ReportLine ''
}

$info = @($SortedFindings | Where-Object { $_.Severity -eq 'INFO' })
if ($info.Count) {
    Add-ReportLine '## Informational'
    Add-ReportLine ''
    Add-ReportLine '| Target | Section | Code | Message |'
    Add-ReportLine '|---|---|---|---|'
    foreach ($f in $info | Select-Object -First 200) { Add-ReportLine "| $(Format-Md $f.Target) | $($f.Section) | $($f.Code) | $(Format-Md $f.Message) |" }
    if ($info.Count -gt 200) { Add-ReportLine ''; Add-ReportLine "_$($info.Count - 200) more in findings.csv._" }
    Add-ReportLine ''
}

Add-ReportLine '## Files in this folder'
Add-ReportLine ''
Add-ReportLine '| File | Content |'
Add-ReportLine '|---|---|'
Add-ReportLine '| findings.csv | Every finding with severity, target, section, code |'
Add-ReportLine '| servers.csv | One row per server: OS, build, patch age, uptime, disks, counts |'
Add-ReportLine '| services.csv | Every service on every server, with binary file/product version and account |'
Add-ReportLine '| software.csv | Installed programs and versions per server |'
Add-ReportLine '| hotfixes.csv | Installed KBs per server |'
Add-ReportLine '| events.csv | Critical/Error event groups per server, with category tag |'
Add-ReportLine '| features.csv | Installed roles/features per server |'
Add-ReportLine '| ad-computers.csv / ad-dcs.csv | AD computer objects / domain controllers |'
Add-ReportLine '| raw\<server>.json | Full collected data per server |'
Add-ReportLine ''
Add-ReportLine '## Notes for the follow-up analysis'
Add-ReportLine ''
Add-ReportLine '- UNVERIFIED = the check could not run (access, missing module, WinRM). It is NOT a clean result.'
Add-ReportLine '- UNREACHABLE servers have no data at all; fix WinRM/access and re-run with -ComputerName.'
Add-ReportLine '- Patch age is the newest KB from Get-HotFix; it does not prove the server has the latest cumulative update. Compare Build.UBR with the current Microsoft release for that OS.'
Add-ReportLine '- Event counts cover only the window above and are capped per log at the configured maximum.'

Write-Utf8Bom (Join-Path $RunDir 'REPORT.md') $sb.ToString()

# ---------------------------------------------------------------------------------------
# Console summary
# ---------------------------------------------------------------------------------------
Write-Host ''
Write-Host ("Servers: {0} targeted, {1} collected, {2} unreachable" -f $Targets.Count, $okServers, $Unreachable.Count)
Write-Host ("Findings: FAIL {0}  WARN {1}  UNVERIFIED {2}  INFO {3}" -f $counts.FAIL, $counts.WARN, $counts.UNVERIFIED, $counts.INFO)
foreach ($f in $main | Select-Object -First 30) {
    $col = switch ($f.Severity) { 'FAIL' { 'Red' } 'WARN' { 'Yellow' } default { 'Magenta' } }
    Write-Host ("  {0,-10} {1,-25} {2}" -f $f.Severity, $f.Target, $f.Code) -ForegroundColor $col
}
if ($main.Count -gt 30) { Write-Host "  ... $($main.Count - 30) more in findings.csv" }
Write-Host ''
Write-Host "Report: $(Join-Path $RunDir 'REPORT.md')" -ForegroundColor Green

[pscustomobject]@{
    ReportPath  = (Join-Path $RunDir 'REPORT.md')
    OutputDir   = $RunDir
    Targets     = $Targets.Count
    Collected   = $okServers
    Unreachable = $Unreachable.Count
    Fail        = $counts.FAIL
    Warn        = $counts.WARN
    Unverified  = $counts.UNVERIFIED
    Info        = $counts.INFO
}
