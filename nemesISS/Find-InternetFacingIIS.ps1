#Requires -Version 5.1
<#
.SYNOPSIS
    Finds servers that run IIS / HTTP.sys and shows signs that they can be reached from the internet.
.DESCRIPTION
    PowerShell cannot see firewall or NAT rules, so this gives EVIDENCE, not proof. Per server:
      - W3SVC state and the IIS sites
      - Ports that HTTP.sys listens on (System, PID 4), minus ports that are not web sites
        (SMB, WinRM, WSD 5357/5358, SSDP 2869)
      - Public IP addresses bound to a network card (tunnel adapters such as Teredo are skipped)
      - Public client IPs (c-ip) in the IIS logs and the HTTP.sys HTTPERR logs of the last N days
        <-- strongest signal. HTTPERR also covers HTTP.sys services without IIS (ADFS, RD Gateway, SSTP).
    The log directories are the ones IIS really writes to (site and siteDefaults settings, central
    logging, shared configuration), and the script warns when logs are missing or incomplete,
    because then "no internet traffic" proves nothing.
    A server behind a reverse proxy or load balancer only shows the proxy's internal IP in c-ip:
    check the proxy itself and the firewall NAT/publishing rules too.
    Read-only: changes nothing on the servers.
.PARAMETER Domain
    Domain(s) to search. Default: the current domain.
.PARAMETER AllDomainsInForest
    Search every domain in the current forest.
.PARAMETER SearchBase
    Limit the search to an OU (DN). Used only for the domain the DN belongs to.
.PARAMETER ComputerName
    Check these servers instead of searching AD (no ActiveDirectory module needed).
.PARAMETER LogDays
    Read log files written in the last N days. Default 3.
.PARAMETER ActiveDays
    Skip computer accounts that have not logged on in N days. Default 30.
.PARAMETER MaxMBPerFile
    Read at most the last N MB of each log file. Default 20.
.PARAMETER ThrottleLimit
    Servers checked at the same time. Default 32.
.PARAMETER TimeoutMinutes
    Stop waiting for servers after N minutes. Default 30.
.PARAMETER OutDir
    Folder for the CSV report. Default: the current user's desktop.
.EXAMPLE
    .\Find-InternetFacingIIS.ps1
.EXAMPLE
    .\Find-InternetFacingIIS.ps1 -Domain contoso.local
    Another domain (needs a trust and admin rights on its servers).
.EXAMPLE
    .\Find-InternetFacingIIS.ps1 -AllDomainsInForest
.EXAMPLE
    .\Find-InternetFacingIIS.ps1 -SearchBase 'OU=Servers,DC=contoso,DC=local' -LogDays 7
.EXAMPLE
    .\Find-InternetFacingIIS.ps1 -ComputerName web01, web02.contoso.local
.NOTES
    Version 1.0.0 (2026-12-11). Changelog: CHANGELOG.md in this folder.
    Run in PowerShell started as administrator, with WinRM access to the servers.
#>
[CmdletBinding(DefaultParameterSetName = 'AD')]
param(
    [Parameter(ParameterSetName = 'AD')][string[]]$Domain,
    [Parameter(ParameterSetName = 'AD')][switch]$AllDomainsInForest,
    [Parameter(ParameterSetName = 'AD')][string]$SearchBase,
    [Parameter(ParameterSetName = 'AD')][int]$ActiveDays = 30,
    [Parameter(ParameterSetName = 'List', Mandatory = $true)][string[]]$ComputerName,
    [int]$LogDays = 3,
    [int]$MaxMBPerFile = 20,
    [int]$ThrottleLimit = 32,
    [int]$TimeoutMinutes = 30,
    [string]$OutDir = [Environment]::GetFolderPath('Desktop')
)

# --- 1. Servers ---------------------------------------------------------------
if ($PSCmdlet.ParameterSetName -eq 'List') {
    $targets = @($ComputerName | Select-Object -Unique)
    $scope = 'list'
} else {
    Import-Module ActiveDirectory -ErrorAction Stop
    if ($AllDomainsInForest) { $Domain = (Get-ADForest).Domains }
    elseif (-not $Domain)    { $Domain = (Get-ADDomain).DNSRoot }
    $cutoff = (Get-Date).AddDays(-$ActiveDays)
    $sbUsed = $false
    $servers = foreach ($d in $Domain) {
        $adParams = @{ Server = $d; Filter = "Enabled -eq 'True' -and OperatingSystem -like '*Server*'"; Properties = 'OperatingSystem', 'LastLogonDate', 'DNSHostName' }
        try {
            if ($SearchBase) {
                $dn = (Get-ADDomain -Server $d).DistinguishedName
                if ($SearchBase -notlike "*$dn") { Write-Verbose "SearchBase is not in $d - skipping that domain"; continue }
                $adParams.SearchBase = $SearchBase; $sbUsed = $true
            }
            Get-ADComputer @adParams | Where-Object { $_.LastLogonDate -gt $cutoff -and $_.DNSHostName }
        } catch { Write-Warning "Domain $d : $($_.Exception.Message)" }
    }
    if ($SearchBase -and -not $sbUsed) { throw "SearchBase '$SearchBase' does not belong to any of: $($Domain -join ', ')" }
    $targets = @($servers | ForEach-Object { $_.DNSHostName } | Select-Object -Unique)
    $scope = $Domain -join ', '
}
if (-not $targets) { throw 'No servers found.' }
Write-Host "Checking $($targets.Count) servers ($scope) ..." -ForegroundColor Cyan

# --- 2. Remote check (runs on each server) ---------------------------------------
$scan = {
    param($LogDays, $MaxMBPerFile)

    # >>> IisLogLocation block v1.0 - identical copy in all NemesIIS scripts; edit lib/IisLogLocation.block.ps1 and run lib/Sync-Blocks.sh
    # Purpose: find the IIS log directories that are really in use and warn when a directory looks wrong.
    # PS 2.0 compatible (runs remotely via Invoke-Command in Check-NemesIIS-AD.ps1): no ::new, [ordered], -in, .ForEach.
    function Get-IisLogLocation {
        param(
            [datetime]$Since     = (Get-Date).AddDays(-30),
            [int]     $StaleDays = 3,
            [string]  $Lang      = 'sv'
        )
        $msg = @{
            sv = @{
                NoIis      = 'Ingen IIS-konfiguration hittades ({0})'
                Redirect   = 'Delad IIS-konfiguration (redirection.config) aktiv: konfigurationen l^eses fr^an {0}'
                RedirNoRd  = 'Delad IIS-konfiguration pekar p^a {0} men den gick inte att l^esa: loggkatalogerna nedan kan vara fel'
                Central    = 'Central loggning ({0}): alla webbplatser loggar till {1}, inte till W3SVC<id>'
                CentralBin = 'Central BIN^ER loggning (.ibl): loggarna g^ar inte att s^oka i som text'
                DontLog    = 'httpLogging dontLog=true ({0}): IIS skriver inga f^orfr^agningar till loggen'
                Disabled   = 'Loggning ^er avst^engd f^or webbplatsen'
                EtwOnly    = 'logTargetW3C={0}: loggar skickas bara till ETW, inga loggfiler skrivs'
                Format     = 'Loggformat {0} (inte W3C): f^eltrubriker saknas, kontrollen av l^anga s^okv^egar fungerar inte'
                Missing    = 'Loggkatalogen finns inte: {0} (fel katalog, eller ingen trafik ^ennu)'
                Empty      = 'Inga *.log-filer i {0}'
                Stale      = 'Senaste loggfilen ^er {0} dagar gammal ({1}) fast webbplatsen ^er startad: loggarna skrivs troligen n^agon annanstans (FEL KATALOG?)'
                NotCovered = 'Senaste loggfilen ({0}) ^er ^eldre ^en perioden som s^oks (fr^an {1})'
                Gap        = '^Eldsta loggfilen ({0}) ^er nyare ^en periodens start ({1}): loggar saknas f^or b^orjan av perioden (rensade?)'
                Fields     = 'F^elten {0} loggas inte: s^okningen blir ofullst^endig'
                CentralOff = 'Central loggning ^er konfigurerad men IIS skriver fortfarande till {0} (senast {1}): ^endringen ^er inte aktiv ^en (IIS-omstart?) - katalogen s^oks ocks^a'
                Orphan     = 'Katalogen {0} h^or inte till n^agon befintlig webbplats men har loggar till {1} (borttagen/omskapad webbplats eller FEL KATALOG?) - s^oks ocks^a'
                Mismatch   = 'applicationHost.config ger {0} men WebAdministration ger {1}: WebAdministration anv^ends'
                Unc        = 'Loggkatalogen ligger p^a en n^etverkss^okv^eg: {0}'
                HttpErr    = 'HTTP.sys felloggar (HTTPERR) ligger p^a avvikande plats: {0}'
            }
            en = @{
                NoIis      = 'No IIS configuration found ({0})'
                Redirect   = 'Shared IIS configuration (redirection.config) is enabled: configuration is read from {0}'
                RedirNoRd  = 'Shared IIS configuration points to {0} but it could not be read: the log directories below may be wrong'
                Central    = 'Central logging ({0}): all sites log to {1}, not to W3SVC<id>'
                CentralBin = 'Central BINARY logging (.ibl): the logs cannot be searched as text'
                DontLog    = 'httpLogging dontLog=true ({0}): IIS writes no requests to the log'
                Disabled   = 'Logging is disabled for the site'
                EtwOnly    = 'logTargetW3C={0}: logs go to ETW only, no log files are written'
                Format     = 'Log format {0} (not W3C): no field headers, the long-path check does not work'
                Missing    = 'Log directory does not exist: {0} (wrong directory, or no traffic yet)'
                Empty      = 'No *.log files in {0}'
                Stale      = 'Newest log file is {0} days old ({1}) although the site is started: logs are probably written somewhere else (WRONG DIRECTORY?)'
                NotCovered = 'Newest log file ({0}) is older than the period searched (from {1})'
                Gap        = 'Oldest log file ({0}) is newer than the start of the period ({1}): logs are missing for the start of the period (purged?)'
                Fields     = 'Fields {0} are not logged: the search is incomplete'
                CentralOff = 'Central logging is configured but IIS still writes to {0} (newest {1}): the change is not active yet (IIS restart?) - scanned as well'
                Orphan     = 'Directory {0} belongs to no existing site but has logs up to {1} (deleted/recreated site or WRONG DIRECTORY?) - scanned as well'
                Mismatch   = 'applicationHost.config gives {0} but WebAdministration gives {1}: using WebAdministration'
                Unc        = 'Log directory is on a network path: {0}'
                HttpErr    = 'HTTP.sys error logs (HTTPERR) are in a non-default location: {0}'
            }
        }
        if (-not $msg.ContainsKey($Lang)) { $Lang = 'en' }
        # Swedish letters are written as ^a ^e ^o ^A ^E ^O so the file stays ASCII (PS 5.1 safe); decode here
        $M = @{}
        foreach ($k in @($msg[$Lang].Keys)) {
            $M[$k] = $msg[$Lang][$k].Replace('^a', [string][char]0xE5).Replace('^e', [string][char]0xE4).Replace('^o', [string][char]0xF6).Replace('^A', [string][char]0xC5).Replace('^E', [string][char]0xC4).Replace('^O', [string][char]0xD6)
        }
        $attr = { param($node, $name) if ($node -is [System.Xml.XmlElement] -and $node.HasAttribute($name)) { $node.GetAttribute($name) } else { $null } }
        $expand = { param($p) if ($p) { [Environment]::ExpandEnvironmentVariables($p).TrimEnd('\') } else { $p } }
        $dfmt = 'yyyy-MM-dd'

        $global = New-Object System.Collections.ArrayList
        $sites  = New-Object System.Collections.ArrayList
        $scan   = New-Object System.Collections.ArrayList   # directories that should be scanned: objects Path/Label/Recurse
        $result = New-Object PSObject -Property @{ Found = $false; ConfigPath = $null; Mode = $null; Sites = $sites; Warnings = $global; ScanDirs = $scan; HttpErrDir = $null }

        # --- HTTP.sys error log (exists even without IIS sites) -----------------------
        $httpErr = "$env:windir\System32\LogFiles\HTTPERR"
        $hp = Get-ItemProperty 'HKLM:\SYSTEM\CurrentControlSet\Services\HTTP\Parameters' -ErrorAction SilentlyContinue
        if ($hp -and $hp.ErrorLoggingDir) {
            $httpErr = Join-Path (& $expand $hp.ErrorLoggingDir) 'HTTPERR'
            [void]$global.Add(($M.HttpErr -f $httpErr))
        }
        $result.HttpErrDir = $httpErr

        # --- applicationHost.config (follow shared configuration) --------------------
        $cfgDir = "$env:windir\System32\inetsrv\config"
        $cfg    = Join-Path $cfgDir 'applicationHost.config'
        $redir  = Join-Path $cfgDir 'redirection.config'
        if (Test-Path $redir) {
            try {
                [xml]$rx = Get-Content $redir -ErrorAction Stop
                $cr = $rx.configuration.configurationRedirection
                if ((& $attr $cr 'enabled') -eq 'true') {
                    $shared = Join-Path (& $expand (& $attr $cr 'path')) 'applicationHost.config'
                    if (Test-Path $shared) { [void]$global.Add(($M.Redirect -f $shared)); $cfg = $shared }
                    else                   { [void]$global.Add(($M.RedirNoRd -f $shared)) }
                }
            } catch { [void]$global.Add(($M.RedirNoRd -f $redir)) }
        }
        $result.ConfigPath = $cfg
        if (-not (Test-Path $cfg)) { [void]$global.Add(($M.NoIis -f $cfg)); return $result }
        $result.Found = $true
        [xml]$x  = Get-Content $cfg
        $ah      = $x.configuration.'system.applicationHost'

        # WebAdministration, if present, gives the effective values that IIS itself uses (verified: it follows siteDefaults).
        # No Get-Module -ListAvailable guard: in PowerShell 7 it returns nothing although the import works (compat session).
        $wa = @{}
        try {
            Import-Module WebAdministration -ErrorAction Stop -WarningAction SilentlyContinue
            foreach ($w in @(Get-Website)) { $wa["$($w.id)"] = $w }
        } catch { $wa = @{} }   # fall back to applicationHost.config values only

        # --- server-wide settings -----------------------------------------------------
        $logEl = $ah.log
        $mode  = & $attr $logEl 'centralLogFileMode'; if (-not $mode) { $mode = 'Site' }
        $result.Mode = $mode
        $centralDir = $null; $centralNewest = $null
        if ($mode -eq 'CentralW3C') {
            $cd = & $attr $logEl.centralW3CLogFile 'directory'; if (-not $cd) { $cd = '%SystemDrive%\inetpub\logs\LogFiles' }
            $centralDir = Join-Path (& $expand $cd) 'W3SVC'
            [void]$global.Add(($M.Central -f $mode, $centralDir))
            [void]$scan.Add((New-Object PSObject -Property @{ Path = $centralDir; Label = 'central W3C'; Recurse = $false }))
        } elseif ($mode -eq 'CentralBinary') {
            $cd = & $attr $logEl.centralBinaryLogFile 'directory'; if (-not $cd) { $cd = '%SystemDrive%\inetpub\logs\LogFiles' }
            $centralDir = Join-Path (& $expand $cd) 'W3SVC'
            [void]$global.Add(($M.Central -f $mode, $centralDir))
            [void]$global.Add($M.CentralBin)
        }

        # httpLogging dontLog: server level and per <location>
        $dontLogFor = @{}
        $hl = $x.configuration.'system.webServer'.httpLogging
        if ((& $attr $hl 'dontLog') -eq 'true') { [void]$global.Add(($M.DontLog -f 'server')) }
        foreach ($loc in @($x.configuration.location)) {
            if (-not $loc) { continue }
            $lp = & $attr $loc 'path'
            $lh = $loc.'system.webServer'.httpLogging
            if ((& $attr $lh 'dontLog') -eq 'true') { $dontLogFor[($lp -split '/')[0]] = $lp }
        }

        # --- per site -------------------------------------------------------------------
        $defLf  = $ah.sites.siteDefaults.logFile
        $expect = @{}                       # expected log dir (lower case) -> site
        $roots  = @{}                       # parent directories to look for orphan W3SVC<n>
        $perSite = @{}                      # central mode: per-site dir IIS would use without central logging
        $defRoot = & $expand '%SystemDrive%\inetpub\logs\LogFiles'
        $roots[$defRoot.ToLower()] = $defRoot

        foreach ($s in @($ah.sites.site)) {
            if (-not $s) { continue }
            $id   = & $attr $s 'id'
            $name = & $attr $s 'name'
            $prot = @($s.bindings.binding | ForEach-Object { & $attr $_ 'protocol' })
            if ($prot.Count -gt 0 -and -not ($prot | Where-Object { $_ -match '^https?$' })) { continue }   # FTP-only site: other log path

            $lf = $s.logFile
            $dir = & $attr $lf 'directory';     if (-not $dir) { $dir = & $attr $defLf 'directory' };     if (-not $dir) { $dir = '%SystemDrive%\inetpub\logs\LogFiles' }
            $fmt = & $attr $lf 'logFormat';     if (-not $fmt) { $fmt = & $attr $defLf 'logFormat' };     if (-not $fmt) { $fmt = 'W3C' }
            $ena = & $attr $lf 'enabled';       if (-not $ena) { $ena = & $attr $defLf 'enabled' };       if (-not $ena) { $ena = 'true' }
            $tgt = & $attr $lf 'logTargetW3C';  if (-not $tgt) { $tgt = & $attr $defLf 'logTargetW3C' };  if (-not $tgt) { $tgt = 'File' }
            $flg = & $attr $lf 'logExtFileFlags'; if (-not $flg) { $flg = & $attr $defLf 'logExtFileFlags' }
            $dir = & $expand $dir
            $state = 'unknown'
            $warn = New-Object System.Collections.ArrayList

            if ($wa.ContainsKey($id)) {
                $w = $wa[$id]
                $state = "$($w.state)"
                $wd = & $expand $w.logFile.directory
                if ($wd -and $wd.ToLower() -ne $dir.ToLower()) { [void]$warn.Add(($M.Mismatch -f $dir, $wd)); $dir = $wd }
                if ($w.logFile.logFormat) { $fmt = "$($w.logFile.logFormat)" }
                if ($null -ne $w.logFile.enabled) { $ena = "$($w.logFile.enabled)".ToLower() }
                if ($w.logFile.logTargetW3C) { $tgt = "$($w.logFile.logTargetW3C)" }
                if ($w.logFile.logExtFileFlags) { $flg = "$($w.logFile.logExtFileFlags)" }
            } elseif ((& $attr $s 'serverAutoStart') -eq 'false') { $state = 'Stopped?' }

            $logDir = if ($centralDir) { $centralDir } else { Join-Path $dir "W3SVC$id" }
            $roots[$dir.ToLower()] = $dir
            if ($centralDir) { $perSite[(Join-Path $dir "W3SVC$id").ToLower()] = $name }
            $expect[$logDir.ToLower()] = $name

            if ($ena -eq 'false')                       { [void]$warn.Add($M.Disabled) }
            if ($tgt -and $tgt -notmatch 'File')        { [void]$warn.Add(($M.EtwOnly -f $tgt)) }
            if (-not $centralDir -and $fmt -ne 'W3C')   { [void]$warn.Add(($M.Format -f $fmt)) }
            if ($dontLogFor.ContainsKey($name))         { [void]$warn.Add(($M.DontLog -f $dontLogFor[$name])) }
            if ($dir -like '\\*')                       { [void]$warn.Add(($M.Unc -f $dir)) }

            $newest = $null; $oldest = $null; $nFiles = 0; $fields = $null
            if (-not (Test-Path $logDir)) {
                if ($ena -ne 'false') { [void]$warn.Add(($M.Missing -f $logDir)) }
            } else {
                $files = @(Get-ChildItem $logDir -Filter *.log -ErrorAction SilentlyContinue | Where-Object { -not $_.PSIsContainer } | Sort-Object LastWriteTime)
                $nFiles = $files.Count
                if ($nFiles -eq 0) { [void]$warn.Add(($M.Empty -f $logDir)) }
                else {
                    $oldest = $files[0].LastWriteTime; $newest = $files[$nFiles - 1].LastWriteTime
                    if ($centralDir) { $centralNewest = $newest }
                    $age = [int]((Get-Date) - $newest).TotalDays
                    if ($age -ge $StaleDays -and $state -match 'Started') { [void]$warn.Add(($M.Stale -f $age, $newest.ToString($dfmt))) }
                    if ($newest -lt $Since)                                 { [void]$warn.Add(($M.NotCovered -f $newest.ToString($dfmt), $Since.ToString($dfmt))) }
                    elseif ($files[0].CreationTime -gt $Since.AddDays(1) -and $oldest -gt $Since.AddDays(1)) { [void]$warn.Add(($M.Gap -f $oldest.ToString($dfmt), $Since.ToString($dfmt))) }
                    # fields actually written now = the LAST #Fields line of the newest file (IIS writes a new one when
                    # the field set changes mid-file). Reads the last 256 KB, then the head; shared read so the open log is allowed.
                    try {
                        $fs = New-Object IO.FileStream($files[$nFiles - 1].FullName, 'Open', 'Read', 'ReadWrite')
                        foreach ($start in @([Math]::Max(0, $fs.Length - 262144), 0)) {
                            [void]$fs.Seek($start, 'Begin')
                            $sr = New-Object IO.StreamReader($fs)
                            while ($null -ne ($l = $sr.ReadLine())) { if ($l.StartsWith('#Fields:')) { $fields = $l.Substring(8).Trim() } }
                            if ($fields -or $start -eq 0) { break }
                        }
                        $fs.Close()
                    } catch { $fields = $null }   # unreadable: fall back to the configured flags below
                    if ($fields) {
                        $miss = @(); foreach ($f in 'cs-uri-stem','cs-uri-query') { if ((' ' + $fields + ' ') -notmatch (' ' + $f + ' ')) { $miss += $f } }
                        if ($miss.Count) { [void]$warn.Add(($M.Fields -f ($miss -join ', '))) }
                    }
                }
                if (-not $fields -and $fmt -eq 'W3C' -and $flg) {
                    $miss = @(); foreach ($f in 'UriStem','UriQuery') { if ($flg -notmatch $f) { $miss += $f } }
                    if ($miss.Count) { [void]$warn.Add(($M.Fields -f ($miss -join ', '))) }
                }
                if (-not $centralDir) { [void]$scan.Add((New-Object PSObject -Property @{ Path = $logDir; Label = "site $id $name"; Recurse = $false })) }
            }

            [void]$sites.Add((New-Object PSObject -Property @{
                Id = $id; Name = $name; State = $state; Enabled = $ena; Format = $fmt; Target = $tgt
                LogDir = $logDir; Files = $nFiles; Oldest = $oldest; Newest = $newest; Fields = $fields; Warnings = $warn
            }))
        }

        # --- orphan W3SVC<n> directories (deleted/recreated site, or logs that went elsewhere) ---
        foreach ($root in @($roots.Values)) {
            if (-not (Test-Path $root)) { continue }
            foreach ($d in @(Get-ChildItem $root -ErrorAction SilentlyContinue | Where-Object { $_.PSIsContainer -and $_.Name -match '^W3SVC\d*$' })) {
                if ($expect.ContainsKey($d.FullName.ToLower())) { continue }
                $f = @(Get-ChildItem $d.FullName -Filter *.log -ErrorAction SilentlyContinue | Where-Object { -not $_.PSIsContainer } | Sort-Object LastWriteTime)
                if ($f.Count -eq 0) { continue }
                $last = $f[$f.Count - 1].LastWriteTime
                if ($perSite.ContainsKey($d.FullName.ToLower())) {
                    # per-site logs from before the switch to central logging are normal; newer than central = switch not active
                    if ($last -ge $Since -and (-not $centralNewest -or $last -gt $centralNewest)) { [void]$global.Add(($M.CentralOff -f $d.FullName, $last.ToString($dfmt))) }
                } elseif ($last -ge $Since) { [void]$global.Add(($M.Orphan -f $d.FullName, $last.ToString($dfmt))) }
                [void]$scan.Add((New-Object PSObject -Property @{ Path = $d.FullName; Label = 'no matching site'; Recurse = $false }))
            }
        }
        return $result
    }
    # <<< IisLogLocation block

    # >>> IisExposure block v1.0 - identical copy in every nemesISS script that uses it; edit lib/IisExposure.block.ps1 and run lib/Sync-Blocks.sh
    # Purpose: evidence that a server can be reached from the internet. PowerShell cannot see firewall or NAT
    # rules, so this is evidence, not proof. Strongest signal: public client IPs (c-ip) in the IIS and HTTPERR logs.
    # PS 2.0 compatible (runs remotely via Invoke-Command): no ::new, [ordered], -in, .ForEach, Get-NetTCPConnection.
    function Test-PublicIp {
        param([string]$Ip)
        if (-not $Ip) { return $false }
        $s = $Ip.Trim()
        $pct = $s.IndexOf('%'); if ($pct -ge 0) { $s = $s.Substring(0, $pct) }
        if ($s -match '^::ffff:(\d{1,3}(\.\d{1,3}){3})$') { $s = $Matches[1] }   # IPv4-mapped IPv6: test the IPv4 address
        $a = $null
        if (-not [System.Net.IPAddress]::TryParse($s, [ref]$a)) { return $false }
        $b = $a.GetAddressBytes()
        if ($b.Length -eq 16) {
            $zero = $true; for ($i = 0; $i -lt 15; $i++) { if ($b[$i] -ne 0) { $zero = $false; break } }
            if ($zero -and $b[15] -le 1) { return $false }                                            # :: and ::1
            if ($b[0] -eq 0xFE -and ($b[1] -band 0xC0) -eq 0x80) { return $false }                     # fe80::/10 link-local
            if ($b[0] -eq 0xFE -and ($b[1] -band 0xC0) -eq 0xC0) { return $false }                     # fec0::/10 site-local
            if (($b[0] -band 0xFE) -eq 0xFC) { return $false }                                         # fc00::/7 unique local
            if ($b[0] -eq 0xFF) { return $false }                                                      # multicast
            if ($b[0] -eq 0x20 -and $b[1] -eq 0x01 -and $b[2] -eq 0x0D -and $b[3] -eq 0xB8) { return $false } # 2001:db8::/32 documentation
            return $true
        }
        if ($b[0] -eq 0 -or $b[0] -eq 10 -or $b[0] -eq 127 -or $b[0] -ge 224) { return $false }        # this net, private, loopback, multicast/reserved
        if ($b[0] -eq 169 -and $b[1] -eq 254) { return $false }                                         # link-local
        if ($b[0] -eq 172 -and $b[1] -ge 16 -and $b[1] -le 31) { return $false }                        # private
        if ($b[0] -eq 192 -and $b[1] -eq 168) { return $false }                                         # private
        if ($b[0] -eq 100 -and $b[1] -ge 64 -and $b[1] -le 127) { return $false }                       # CGNAT
        if ($b[0] -eq 192 -and $b[1] -eq 0 -and ($b[2] -eq 0 -or $b[2] -eq 2)) { return $false }        # IETF, documentation
        if ($b[0] -eq 198 -and ($b[1] -eq 18 -or $b[1] -eq 19)) { return $false }                       # benchmarking
        if ($b[0] -eq 198 -and $b[1] -eq 51 -and $b[2] -eq 100) { return $false }                       # documentation
        if ($b[0] -eq 203 -and $b[1] -eq 0 -and $b[2] -eq 113) { return $false }                        # documentation
        return $true
    }

    function Get-IisExposure {
        param(
            $LogDirs,                    # directories to read: strings, or objects with .Path (Get-IisLogLocation ScanDirs)
            [string]$HttpErrDir,         # HTTP.sys error log directory (Get-IisLogLocation HttpErrDir)
            [int]   $Days = 3,           # log files written in the last N days
            [int]   $MaxMBPerFile = 20,  # read at most the last N MB of each file
            [int[]] $IgnorePorts = @(139, 445, 2869, 5357, 5358, 5985, 5986, 47001),  # HTTP.sys/System ports that are not web sites
            [string]$Lang = 'sv'
        )
        $msg = @{
            sv = @{
                Truncated = '{0} stora loggfiler: bara de sista {1} MB l^estes i varje'
                NoCip     = '{0} loggfiler saknar f^eltet c-ip (klient-IP loggas inte): {1}'
                NotW3c    = '{0} loggfiler ^er inte W3C (inga f^eltrubriker): {1}'
                ReadErr   = '{0} loggfiler gick inte att l^esa: {1}'
                NoFiles   = 'Inga loggfiler fr^an de senaste {0} dagarna hittades'
            }
            en = @{
                Truncated = '{0} large log files: only the last {1} MB of each were read'
                NoCip     = '{0} log files have no c-ip field (client IP is not logged): {1}'
                NotW3c    = '{0} log files are not W3C (no field headers): {1}'
                ReadErr   = '{0} log files could not be read: {1}'
                NoFiles   = 'No log files from the last {0} days were found'
            }
        }
        if (-not $msg.ContainsKey($Lang)) { $Lang = 'en' }
        $M = @{}
        foreach ($k in $msg[$Lang].Keys) {
            $M[$k] = $msg[$Lang][$k].Replace('^a', [string][char]0xE5).Replace('^e', [string][char]0xE4).Replace('^o', [string][char]0xF6)
        }

        # --- HTTP.sys listening ports (PID 4 = System). netstat is used because Get-NetTCPConnection needs 2012+.
        # Listening sockets are matched on the foreign address (0.0.0.0:0 / [::]:0), because the state word is localized.
        $ports = @{}
        $ns = @(netstat.exe -ano -p TCP 2>$null) + @(netstat.exe -ano -p TCPv6 2>$null)
        foreach ($l in $ns) {
            if ($l -match '^\s*TCP\s+(\S+):(\d+)\s+(0\.0\.0\.0:0|\[::\]:0)\s+\S+\s+(\d+)\s*$' -and $Matches[4] -eq '4') {
                $p = [int]$Matches[2]
                if ($IgnorePorts -notcontains $p) { $ports[$p] = 1 }
            }
        }
        $portList = @($ports.Keys | Sort-Object) -join ','

        # --- public addresses bound to a network card (loopback and tunnel adapters such as Teredo are skipped)
        $nic = @()
        foreach ($ni in [System.Net.NetworkInformation.NetworkInterface]::GetAllNetworkInterfaces()) {
            if ("$($ni.OperationalStatus)" -ne 'Up') { continue }
            $t = "$($ni.NetworkInterfaceType)"
            if ($t -eq 'Loopback' -or $t -eq 'Tunnel') { continue }
            foreach ($ua in $ni.GetIPProperties().UnicastAddresses) {
                $ip = $ua.Address.ToString()
                if (Test-PublicIp $ip) { $nic += ($ip -replace '%.*$', '') }
            }
        }

        # --- public client IPs in IIS and HTTPERR logs
        $cut   = (Get-Date).AddDays(-$Days)
        $max   = [long]$MaxMBPerFile * 1MB
        $ext   = @{}
        $dirs  = @()
        foreach ($d in @($LogDirs)) {
            if ($d -is [string]) { $dirs += $d } elseif ($d -and $d.Path) { $dirs += "$($d.Path)" }
        }
        if ($HttpErrDir) { $dirs += $HttpErrDir }
        $seen = @{}; $files = 0; $trunc = 0
        $noCip = @(); $notW3c = @(); $readErr = @()
        foreach ($dir in $dirs) {
            if (-not $dir) { continue }
            $key = $dir.ToLower()
            if ($seen.ContainsKey($key)) { continue }
            $seen[$key] = 1
            if (-not (Test-Path $dir)) { continue }
            foreach ($f in @(Get-ChildItem $dir -Filter *.log -ErrorAction SilentlyContinue | Where-Object { -not $_.PSIsContainer -and $_.LastWriteTime -ge $cut })) {
                $files++
                $fs = $null
                try {
                    # IIS keeps today's file open: FileShare ReadWrite is required
                    $fs = New-Object System.IO.FileStream($f.FullName, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]'ReadWrite, Delete')
                    $sr = New-Object System.IO.StreamReader($fs)
                    # The #Fields header is at the top of the file. Read it first, then jump to the tail.
                    $col = -1; $hasFields = $false; $n = 0
                    while ($n -lt 100) {
                        $line = $sr.ReadLine(); $n++
                        if ($line -eq $null) { break }
                        if (-not $line.StartsWith('#')) { break }
                        if ($line.StartsWith('#Fields:')) { $hasFields = $true; $col = [array]::IndexOf(($line.Substring(8).Trim() -split '\s+'), 'c-ip') }
                    }
                    if ($fs.Length -gt $max) {
                        $trunc++
                        $fs.Position = $fs.Length - $max
                        $sr.DiscardBufferedData()
                        [void]$sr.ReadLine()                # skip the partial first line
                    } else {
                        $fs.Position = 0
                        $sr.DiscardBufferedData()
                    }
                    while (($line = $sr.ReadLine()) -ne $null) {
                        if ($line.Length -eq 0) { continue }
                        if ($line[0] -eq '#') {
                            if ($line.StartsWith('#Fields:')) { $hasFields = $true; $col = [array]::IndexOf(($line.Substring(8).Trim() -split '\s+'), 'c-ip') }
                            continue
                        }
                        if ($col -lt 0) { continue }
                        $parts = $line.Split(' ')
                        if ($parts.Length -le $col) { continue }
                        $ip = $parts[$col]
                        if (Test-PublicIp $ip) {
                            if ($ext.ContainsKey($ip)) { $ext[$ip]++ } else { $ext[$ip] = 1 }
                        }
                    }
                    if (-not $hasFields)  { $notW3c += $f.FullName }
                    elseif ($col -lt 0)   { $noCip  += $f.FullName }
                } catch {
                    $readErr += $f.FullName
                } finally {
                    if ($fs) { $fs.Dispose() }
                }
            }
        }

        $notes = @()
        if ($files -eq 0)    { $notes += ($M.NoFiles -f $Days) }
        if ($trunc)          { $notes += ($M.Truncated -f $trunc, $MaxMBPerFile) }
        if ($noCip.Count)    { $notes += ($M.NoCip -f $noCip.Count, (@($noCip | Select-Object -First 3) -join ', ')) }
        if ($notW3c.Count)   { $notes += ($M.NotW3c -f $notW3c.Count, (@($notW3c | Select-Object -First 3) -join ', ')) }
        if ($readErr.Count)  { $notes += ($M.ReadErr -f $readErr.Count, (@($readErr | Select-Object -First 3) -join ', ')) }

        $top = @($ext.GetEnumerator() | Sort-Object Value -Descending | Select-Object -First 5 | ForEach-Object { "$($_.Key)($($_.Value))" }) -join ' '
        if     ($ext.Count)   { $verdict = 'Internet' }
        elseif ($nic.Count)   { $verdict = 'PublicNic' }
        elseif ($ports.Count) { $verdict = 'Listener' }
        else                  { $verdict = 'None' }

        New-Object PSObject -Property @{
            Verdict      = $verdict      # Internet | PublicNic | Listener | None
            HttpSysPorts = $portList
            PublicNicIP  = (@($nic | Select-Object -Unique) -join ',')
            ExternalIPs  = $ext.Count
            TopExternal  = $top
            LogFiles     = $files
            Notes        = $notes
        }
    }
    # <<< IisExposure block

    $svc = Get-Service W3SVC -ErrorAction SilentlyContinue
    $sites = '-'; $warn = @(); $dirs = @(); $httpErr = "$env:windir\System32\LogFiles\HTTPERR"
    if ($svc) {
        $loc = Get-IisLogLocation -Since (Get-Date).AddDays(-$LogDays) -StaleDays $LogDays -Lang 'en'
        $sites = (@($loc.Sites) | ForEach-Object { "$($_.Name) [$($_.State)]" }) -join '; '
        $dirs = @($loc.ScanDirs)
        if ($loc.HttpErrDir) { $httpErr = $loc.HttpErrDir }
        $warn = @($loc.Warnings)
        foreach ($s in @($loc.Sites)) { foreach ($w in @($s.Warnings)) { $warn += "site $($s.Id) $($s.Name): $w" } }
    }
    $ex = Get-IisExposure -LogDirs $dirs -HttpErrDir $httpErr -Days $LogDays -MaxMBPerFile $MaxMBPerFile -Lang 'en'
    $iis = '-'; if ($svc) { $iis = "$($svc.Status)" }
    New-Object PSObject -Property @{
        VerdictCode  = $ex.Verdict
        IIS          = $iis
        HttpSysPorts = $ex.HttpSysPorts
        Sites        = $sites
        PublicNicIP  = $ex.PublicNicIP
        ExternalIPs  = $ex.ExternalIPs
        TopExternal  = $ex.TopExternal
        LogFiles     = $ex.LogFiles
        Notes        = (@($ex.Notes) + $warn) -join ' | '
    }
}

$job = Invoke-Command -ComputerName $targets -ScriptBlock $scan -ArgumentList $LogDays, $MaxMBPerFile -ThrottleLimit $ThrottleLimit -AsJob
$null = Wait-Job $job -Timeout ($TimeoutMinutes * 60)
$results = @(Receive-Job $job -ErrorAction SilentlyContinue)
$failed  = @($job.ChildJobs | Where-Object { $_.State -eq 'Failed' } | ForEach-Object {
    $why = if ($_.JobStateInfo.Reason) { $_.JobStateInfo.Reason.Message -replace '\s+', ' ' } else { 'unknown error' }
    "$($_.Location): $why"
})
$timedOut = @($job.ChildJobs | Where-Object { $_.State -eq 'Running' -or $_.State -eq 'NotStarted' } | ForEach-Object Location)
Remove-Job $job -Force

# --- 3. Report -----------------------------------------------------------------
$verdictText = @{ Internet = 'INTERNET TRAFFIC SEEN'; PublicNic = 'PUBLIC IP ON NIC'; Listener = 'web listener - check firewall/NAT'; None = 'no web listener' }
$order       = @{ Internet = 0; PublicNic = 1; Listener = 2; None = 3 }
$out = $results | Select-Object @{n = 'Server'; e = { $_.PSComputerName } }, @{n = 'Verdict'; e = { $verdictText[$_.VerdictCode] } },
                                @{n = 'Order'; e = { $order[$_.VerdictCode] } }, IIS, HttpSysPorts, ExternalIPs, TopExternal, PublicNicIP, LogFiles, Sites, Notes |
       Sort-Object Order, Server
$csv = Join-Path $OutDir ("InternetFacing-{0:yyyyMMdd-HHmm}.csv" -f (Get-Date))
$out | Select-Object * -ExcludeProperty Order | Export-Csv $csv -NoTypeInformation -Encoding UTF8 -Delimiter ';'
$out | Where-Object { $_.Order -lt 3 } | Format-Table Server, Verdict, IIS, HttpSysPorts, ExternalIPs, TopExternal, PublicNicIP -AutoSize -Wrap

$noted = @($out | Where-Object { $_.Order -lt 3 -and $_.Notes })
if ($noted.Count) {
    Write-Host 'Log notes - "no internet traffic" may be wrong on these servers:' -ForegroundColor Yellow
    foreach ($o in $noted) {
        Write-Host "  $($o.Server)" -ForegroundColor Yellow
        foreach ($n in ($o.Notes -split ' \| ')) { Write-Host "    - $n" -ForegroundColor Yellow }
    }
}
if ($failed.Count)   { Write-Warning ("Could not check (WinRM/remote error):`n  " + ($failed -join "`n  ")) }
if ($timedOut.Count) { Write-Warning ("No answer within $TimeoutMinutes min: " + ($timedOut -join ', ')) }
Write-Host "Full result: $csv" -ForegroundColor Green
