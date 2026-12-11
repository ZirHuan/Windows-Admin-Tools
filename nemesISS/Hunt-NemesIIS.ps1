<#
.SYNOPSIS
    Read-only hunt for NemesIIS (CVE-2026-142748) indicators on an IIS server.
.DESCRIPTION
    Searches IIS logs, the file system, the Security event log and the IIS configuration
    for published indicators. Changes nothing. Run in PowerShell started as administrator.
    Indicators are taken from computingforgeeks.com/nemesiis-cve-2026-142748 (Huntress data).
    No hit is NOT proof of a clean server: the logs may be incomplete and cookieless tokens
    are stripped before IIS logging (check NetScaler/WAF logs as well).
.PARAMETER Since
    Start of the period for file and event checks. Default 2026-12-01.
.PARAMETER OutDir
    Folder for the report. Default: the current user's desktop.
.PARAMETER StaleLogDays
    A started site whose newest log file is this many days old or older gets a
    "wrong directory?" warning. Default 3. Raise it for sites with very little traffic.
.NOTES
    Version 1.0.0 (2026-12-11). Changelog: CHANGELOG.md in this folder.
    Section 0 finds the log directories IIS really uses (site and siteDefaults settings,
    central logging, shared configuration, HTTP.sys HTTPERR) and warns when a directory
    looks wrong: missing, empty, stale while the site runs, logging off, ETW only,
    non-W3C format, missing URI fields, or W3SVC folders that belong to no site.
    Any such warning means section 1 may have missed attack traffic.
#>
[CmdletBinding()]
param(
    [datetime]$Since = '2026-12-01',
    [string]$OutDir = [Environment]::GetFolderPath('Desktop'),
    [int]$StaleLogDays = 3
)

# PowerShell 7 loads WebAdministration only through a compatibility session without the IIS: drive
# (verified on the bench), so the script re-runs itself in Windows PowerShell 5.1 with the same parameters.
if ($PSVersionTable.PSEdition -eq 'Core' -and $PSCommandPath) {
    $ps51 = Join-Path $env:windir 'System32\WindowsPowerShell\v1.0\powershell.exe'
    if (Test-Path $ps51) {
        Write-Host 'PowerShell 7 detected: re-running in Windows PowerShell 5.1 (the IIS: drive is required).' -ForegroundColor Yellow
        $a = @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', $PSCommandPath)
        foreach ($k in $PSBoundParameters.Keys) {
            $v = $PSBoundParameters[$k]
            if ($v -is [System.Management.Automation.SwitchParameter]) { if ($v.IsPresent) { $a += "-$k" }; continue }
            if ($v -is [datetime]) { $v = $v.ToString('yyyy-MM-dd HH:mm:ss') }
            $a += "-$k"; $a += "$v"
        }
        & $ps51 @a
        return
    }
}

$ErrorActionPreference = 'Continue'
$principal = [Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()
if (-not $principal.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)) {
    Write-Error 'Run PowerShell as administrator (right-click > Run as administrator).'
    return
}

$stamp  = Get-Date -Format 'yyyyMMdd-HHmm'
$report = Join-Path $OutDir "NemesIIS-hunt-$env:COMPUTERNAME-$stamp.txt"
$hits   = New-Object System.Collections.Generic.List[string]

function Add-Section([string]$title) { $hits.Add(''); $hits.Add("=== $title ===") }
function Add-Line([string]$text)     { $hits.Add($text); Write-Host $text }
function Add-Warn([string]$text)     { $hits.Add($text); Write-Host $text -ForegroundColor Yellow }

# >>> IisLogLocation block v1.0 - identical copy in all NemesIIS scripts; edit lib/IisLogLocation.block.ps1 and run lib/Sync-IisLogBlock.sh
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

Import-Module WebAdministration -ErrorAction SilentlyContinue
Add-Line "Server: $env:COMPUTERNAME   Run: $(Get-Date -Format 's')   Since: $($Since.ToString('yyyy-MM-dd'))"

# ---------------------------------------------------------------- 0. Log locations
Add-Section '0. Log locations (where IIS really writes, and whether a directory looks wrong)'
netsh http flush logbuffer | Out-Null
$loc     = Get-IisLogLocation -Since $Since -StaleDays $StaleLogDays -Lang 'en'
$logWarn = New-Object System.Collections.Generic.List[string]
Add-Line "Config: $($loc.ConfigPath)   Logging mode: $($loc.Mode)   Sites: $(@($loc.Sites).Count)"
foreach ($w in $loc.Warnings) { $logWarn.Add($w); Add-Warn "WARNING: $w" }
foreach ($s in $loc.Sites) {
    $span = if ($s.Files) { "$($s.Files) files, $($s.Oldest.ToString('yyyy-MM-dd')) .. $($s.Newest.ToString('yyyy-MM-dd'))" } else { 'no log files' }
    Add-Line "Site $($s.Id) '$($s.Name)' [$($s.State)] $($s.Format) -> $($s.LogDir)  ($span)"
    foreach ($w in $s.Warnings) { $logWarn.Add("Site $($s.Id) '$($s.Name)': $w"); Add-Warn "  WARNING: $w" }
}
if ($logWarn.Count -eq 0) { Add-Line 'No log-location warnings: every site logs to its expected directory and the logs cover the period.' }

# ---------------------------------------------------------------- 1. IIS logs
Add-Section '1. IIS logs (regex from the article + long paths)'

$regex = 'aspnet_webadmin|/Windows/WinSxS/|/\.\.\.(/|\s)|\((X|S)\(|%E2%80%A[89]|\u2028|%E2%80%9[CD]|[\u201C\u201D]|(\\|%5C)\.\.|Shared[+\s]Sub[+\s]New|HttpContext\.Current\.Response|o_[a-z0-9]{6}\.txt'
$re = [regex]::new($regex, 'IgnoreCase')

# Directories from section 0, the default root (recursive, as a safety net) and HTTP.sys HTTPERR
$defaultRoot = "$env:SystemDrive\inetpub\logs\LogFiles"
$logFiles = @(
    foreach ($d in $loc.ScanDirs) { if (Test-Path $d.Path) { Get-ChildItem $d.Path -Filter *.log -File -ErrorAction SilentlyContinue } }
    if (Test-Path $defaultRoot) { Get-ChildItem $defaultRoot -Recurse -Filter *.log -File -ErrorAction SilentlyContinue }
    if ($loc.HttpErrDir -and (Test-Path $loc.HttpErrDir)) { Get-ChildItem $loc.HttpErrDir -Filter *.log -File -ErrorAction SilentlyContinue }
) | Where-Object { $_.LastWriteTime -ge $Since.AddDays(-1) } | Sort-Object FullName -Unique

Add-Line "Log files scanned: $($logFiles.Count)"
$logFiles | Group-Object DirectoryName | ForEach-Object { Add-Line "  $($_.Name)  ($($_.Count) files)" }
if ($logFiles.Count -eq 0) { $logWarn.Add('No log files in the period were found at all.'); Add-Warn 'WARNING: no log files in the period were found at all - section 1 says nothing.' }
$logHits = 0
foreach ($f in $logFiles) {
    $stemIdx = -1
    # Open with FileShare.ReadWrite so today's log, still held open by HTTP.sys, can be read
    try {
        $fs = [IO.FileStream]::new($f.FullName, 'Open', 'Read', 'ReadWrite')
        $sr = [IO.StreamReader]::new($fs)
        $lines = New-Object System.Collections.Generic.List[string]
        while ($null -ne ($l = $sr.ReadLine())) { $lines.Add($l) }
        $sr.Close(); $fs.Close()
    } catch {
        Add-Line "COULD NOT READ $($f.FullName): $($_.Exception.Message)"
        continue
    }
    foreach ($line in $lines) {
        if ($line.StartsWith('#Fields:')) {
            $fields  = $line.Substring(8).Trim().Split(' ')
            $stemIdx = [array]::IndexOf($fields, 'cs-uri-stem')
            continue
        }
        if ($line.StartsWith('#')) { continue }
        $flag = $re.IsMatch($line)
        if (-not $flag -and $stemIdx -ge 0) {
            $parts = $line.Split(' ')
            if ($parts.Count -gt $stemIdx) {
                $stem = $parts[$stemIdx]
                if ($stem.Length -ge 250 -or ($stem.Split('/') | Where-Object { $_.Length -ge 240 })) { $flag = $true }
            }
        }
        if ($flag) {
            $logHits++
            if ($logHits -le 500) { Add-Line "$($f.Name): $line" }
        }
    }
}
Add-Line "Log hits: $logHits$(if ($logHits -gt 500) { ' (first 500 shown)' })"

# ---------------------------------------------------------------- 2. Files
Add-Section '2. Suspicious files'
$names = 'gp.exe','netsvc.exe','nm-helper.exe','m15.dll'
foreach ($root in 'C:\Windows\Temp','C:\ProgramData','C:\Users\Public') {
    Get-ChildItem $root -Recurse -File -Force -ErrorAction SilentlyContinue |
        Where-Object { $names -contains $_.Name.ToLower() -or $_.Name -match '^o_[a-z0-9]{6}\.txt$' } |
        ForEach-Object { Add-Line "FILE  $($_.FullName)  $($_.LastWriteTime)" }
}
if (Test-Path 'C:\ProgramData\netsvc') { Add-Line 'FOLDER C:\ProgramData\netsvc exists' }

# New compiled ASP.NET assemblies
foreach ($fw in 'Framework','Framework64') {
    $tmp = "$env:windir\Microsoft.NET\$fw\v4.0.30319\Temporary ASP.NET Files"
    if (Test-Path $tmp) {
        Get-ChildItem $tmp -Recurse -File -Force -ErrorAction SilentlyContinue |
            Where-Object { ($_.Name -like 'App_Web_*.dll' -or $_.Extension -eq '.compiled') -and $_.CreationTime -ge $Since } |
            ForEach-Object { Add-Line "COMPILED  $($_.FullName)  $($_.CreationTime)" }
    }
}

# .aspx files created/changed in site and app roots
$roots = @()
foreach ($site in Get-Website) {
    $roots += [Environment]::ExpandEnvironmentVariables($site.physicalPath)
    Get-WebApplication -Site $site.name | ForEach-Object { $roots += [Environment]::ExpandEnvironmentVariables($_.PhysicalPath) }
}
foreach ($r in ($roots | Where-Object { $_ -and (Test-Path $_) } | Sort-Object -Unique)) {
    Get-ChildItem $r -Recurse -File -Include *.aspx,*.ashx,*.asmx,*.asax,*.config -ErrorAction SilentlyContinue |
        Where-Object { $_.CreationTime -ge $Since -or $_.LastWriteTime -ge $Since } |
        ForEach-Object { Add-Line "WEBROOT  $($_.FullName)  created $($_.CreationTime)  changed $($_.LastWriteTime)" }
}

# ---------------------------------------------------------------- 3. Event log
Add-Section '3. Security log: processes started by w3wp.exe (4688)'
$ev = Get-WinEvent -FilterHashtable @{ LogName = 'Security'; Id = 4688; StartTime = $Since } -ErrorAction SilentlyContinue
if (-not $ev) {
    Add-Line 'No 4688 events. Process-creation auditing is probably off, so this check says nothing.'
} else {
    $n = 0
    foreach ($e in $ev) {
        $x = [xml]$e.ToXml()
        $d = @{}; foreach ($item in $x.Event.EventData.Data) { $d[$item.Name] = $item.'#text' }
        if ($d['ParentProcessName'] -match 'w3wp\.exe$') {
            $n++
            Add-Line "$($e.TimeCreated)  $($d['NewProcessName'])  $($d['CommandLine'])"
        }
    }
    Add-Line "Processes started by w3wp.exe: $n (vbc.exe can be normal compilation; cmd/whoami/hostname/powershell are not)"
}

Add-Section '3b. Security log: reads of the WinSxS carrier file (4663)'
$ev2 = Get-WinEvent -FilterHashtable @{ LogName = 'Security'; Id = 4663; StartTime = $Since } -ErrorAction SilentlyContinue |
    Where-Object { $_.Message -match 'aspnet_webadmin' -and $_.Message -match 'w3wp\.exe' }
if ($ev2) { $ev2 | ForEach-Object { Add-Line "$($_.TimeCreated)  4663 aspnet_webadmin read by w3wp.exe" } }
else      { Add-Line 'No hits. Requires file auditing (SACL) on the carrier file, which is usually missing.' }

# ---------------------------------------------------------------- 4. Running now
Add-Section '4. Running child processes of w3wp.exe'
$w3 = Get-CimInstance Win32_Process -Filter "Name='w3wp.exe'"
$ids = $w3.ProcessId
Get-CimInstance Win32_Process | Where-Object { $ids -contains $_.ParentProcessId } |
    ForEach-Object { Add-Line "PID $($_.ProcessId)  $($_.Name)  $($_.CommandLine)" }
Get-CimInstance Win32_Process | Where-Object { $_.ExecutablePath -like 'C:\Windows\Temp\*' } |
    ForEach-Object { Add-Line "FROM TEMP  PID $($_.ProcessId)  $($_.ExecutablePath)  $($_.CommandLine)" }

# ---------------------------------------------------------------- 5. Configuration
Add-Section '5. Defender exclusions (no timestamp, judge whether each is expected)'
try {
    $mp = Get-MpPreference
    foreach ($p in 'ExclusionPath','ExclusionProcess','ExclusionExtension') {
        foreach ($v in $mp.$p) { Add-Line "$p : $v" }
    }
} catch { Add-Line "Get-MpPreference failed: $($_.Exception.Message)" }

Add-Section '5b. IIS global modules and handlers outside inetsrv/.NET'
$okPath = '(?i)^(C:\\Windows\\System32\\inetsrv|C:\\Windows\\SysWOW64\\inetsrv|C:\\Windows\\Microsoft\.NET|C:\\Program Files\\IIS|C:\\Program Files \(x86\)\\IIS|C:\\Program Files\\dotnet)'
Get-WebGlobalModule | ForEach-Object {
    $img = [Environment]::ExpandEnvironmentVariables($_.Image)
    if ($img -notmatch $okPath) { Add-Line "GLOBAL MODULE  $($_.Name)  $img" }
}
$psPaths = @('IIS:\') + (Get-Website | ForEach-Object { "IIS:\Sites\$($_.name)" })
foreach ($pp in $psPaths) {
    Get-WebHandler -PSPath $pp -ErrorAction SilentlyContinue | Where-Object { $_.ScriptProcessor } | ForEach-Object {
        $sp = [Environment]::ExpandEnvironmentVariables(($_.ScriptProcessor -split '\|')[0])
        if ($sp -notmatch $okPath) { Add-Line "HANDLER  $pp  $($_.Name)  $sp" }
    }
}

Add-Section 'Summary'
if ($logWarn.Count) {
    Add-Warn "$($logWarn.Count) log-location warning(s) - see section 0. Section 1 may have missed traffic:"
    foreach ($w in $logWarn) { Add-Warn "  - $w" }
} else { Add-Line 'Log locations: no warnings.' }
Add-Line "Log hits: $logHits"

$hits | Set-Content -Path $report -Encoding UTF8
Write-Host ''
Write-Host "Report: $report"
Write-Host 'Note: IIS log times are UTC. No hits does not prove a clean server.'