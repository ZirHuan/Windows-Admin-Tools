<#
  NemesIIS (CVE-2026-142748) - snabbkontroll per server
  Version 1.1.0 (2026-12-11). Changelog: CHANGELOG.md i samma mapp.
  Kor som admin lokalt pa varje server (eller via Invoke-Command).
  Visar: IIS/ASP.NET installerat, .NET-version, System.Web.dll-build, webbplatser/app pools, senaste KB och uptime.

  Fixade builds enligt watchTowr (verifiera mot Microsofts advisory/BigFix-fixlet):
    .NET 4.8   -> 4.8.4813.0 eller senare
    .NET 4.8.1 -> 4.8.9366.0 eller senare
    .NET 4.6.2-4.7.2 -> 4.7.4152.0 eller senare
  OBS: Att System.Web.dll ar filen som bar fix-builden ar ett antagande - KB-kontrollen ar den sakra kontrollen.

  Loggkataloger: visar vilken katalog varje webbplats faktiskt loggar till och varnar om katalogen
  verkar fel (saknas, tom, gammal fast webbplatsen kor, loggning av, bara ETW, inte W3C, URI-falt
  saknas, W3SVC-mappar utan webbplats). Varning = Hunt-NemesIIS.ps1 kan missa trafik.
  -Since        Periodens start for loggtackning. Standard 2026-12-01.
  -StaleLogDays Startad webbplats vars senaste loggfil ar sa manga dagar gammal varnas. Standard 3.
  KB-kontroll: december 2026-uppdateringarna for detta OS (OOB 10 dec + .NET-CU) och om omstart vantar.
  Exponering: tecken pa att servern nas fran internet - publika klient-IP i IIS- och HTTPERR-loggarna
  (starkast), publik IP pa natverkskortet, portar som HTTP.sys lyssnar pa. Bevis, inte facit: brandvagg/NAT syns inte.
  -ExposureDays Antal dagar loggar som lases for exponering. Standard 3.
  -SkipExposure Hoppa over exponeringskontrollen.
#>
[CmdletBinding()]
param(
    [datetime]$Since = '2026-12-01',
    [int]$StaleLogDays = 3,
    [int]$ExposureDays = 3,
    [switch]$SkipExposure
)

# PowerShell 7 loads WebAdministration only through a compatibility session without the IIS: drive
# (verified on the bench), so the script re-runs itself in Windows PowerShell 5.1 with the same parameters.
if ($PSVersionTable.PSEdition -eq 'Core' -and $PSCommandPath) {
    $ps51 = Join-Path $env:windir 'System32\WindowsPowerShell\v1.0\powershell.exe'
    if (Test-Path $ps51) {
        Write-Host 'PowerShell 7 upptackt: kor om i Windows PowerShell 5.1 (IIS:-enheten kravs).' -ForegroundColor Yellow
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

# >>> Dec2026Patch block v1.0 - identical copy in every nemesISS script that uses it; edit lib/Dec2026Patch.block.ps1 and run lib/Sync-Blocks.sh
# Purpose: the December 2026 updates for Windows Server and whether they are installed.
# KB numbers, titles and builds: Microsoft Update Catalog, read 2026-12-11. Check them against Microsoft before relying on them.
# PS 2.0 compatible (runs remotely via Invoke-Command): no ::new, [ordered], -in, .ForEach.
function Get-Dec2026KbMap {
    # Key = CurrentBuild.
    #   Oob     = out-of-band cumulative update 2026-12-10 (contains the 2026-12-08 update, Lcu)
    #   OobUbr  = build revision the Oob sets, from its catalog title (0 = not in the title)
    #   Lcu     = cumulative update 2026-12-08;  LcuUbr likewise
    #   DotNet  = 2026-12 .NET Framework cumulative update per .NET branch; Combined = the catalog's combined package
    #   Catalog = OS name as written in Microsoft Update Catalog titles
    # Server 2016: the catalog lists a separate .NET update only for 4.8; .NET 4.6.2-4.7.2 on 1607 is
    # serviced through the OS cumulative update.
    @{
        '26100' = @{ Name = 'Windows Server 2025'; Catalog = 'Microsoft server operating system version 24H2'
                     Oob = 'KB5143580'; OobUbr = 34034; Lcu = 'KB5134635'; LcuUbr = 34029
                     DotNet = @{ '4.8.1' = 'KB5137282' }; Combined = '' }
        '20348' = @{ Name = 'Windows Server 2022'; Catalog = 'Microsoft server operating system version 21H2'
                     Oob = 'KB5143584'; OobUbr = 0; Lcu = 'KB5133464'; LcuUbr = 0
                     DotNet = @{ '4.8.1' = 'KB5137284'; '4.8' = 'KB5137287' }; Combined = 'KB5139776' }
        '17763' = @{ Name = 'Windows Server 2019'; Catalog = 'Windows Server 2019'
                     Oob = 'KB5143582'; OobUbr = 0; Lcu = 'KB5134640'; LcuUbr = 0
                     DotNet = @{ '4.8' = 'KB5137289'; '4.6.2-4.7.2' = 'KB5137290' }; Combined = 'KB5139772' }
        '14393' = @{ Name = 'Windows Server 2016'; Catalog = 'Windows Server 2016'
                     Oob = 'KB5143581'; OobUbr = 0; Lcu = 'KB5134786'; LcuUbr = 0
                     DotNet = @{ '4.8' = 'KB5137295'; '4.6.2-4.7.2' = 'OS' }; Combined = '' }
    }
}

function Get-DotNetBranch {
    $rel = (Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\NET Framework Setup\NDP\v4\Full' -ErrorAction SilentlyContinue).Release
    if     ($rel -ge 533320) { '4.8.1' }
    elseif ($rel -ge 528040) { '4.8' }
    elseif ($rel)            { '4.6.2-4.7.2' }
    else                     { '' }
}

function Get-Dec2026PatchState {
    param([string]$Lang = 'sv')
    $txt = @{
        sv = @{ Installed = 'Installerad'; LcuOnly = 'Bara 8 dec-uppdateringen (OOB saknas)'; NewerKb = 'Saknas i listan, men nyare KB installerad: verifiera'
                Missing = 'SAKNAS'; NoMap = 'Ok^ent OS (finns inte i KB-listan)'; NoFix = 'Ingen patch f^or detta OS'; ViaOs = 'Ing^ar i OS-uppdateringen'; NoNet = 'Ingen .NET 4.x' }
        en = @{ Installed = 'Installed'; LcuOnly = 'Only the Dec 8 update (OOB missing)'; NewerKb = 'Not listed, but a newer KB is installed: verify'
                Missing = 'MISSING'; NoMap = 'Unknown OS (not in the KB list)'; NoFix = 'No patch for this OS'; ViaOs = 'Part of the OS update'; NoNet = 'No .NET 4.x' }
    }
    if (-not $txt.ContainsKey($Lang)) { $Lang = 'en' }
    $T = @{}
    foreach ($k in $txt[$Lang].Keys) { $T[$k] = $txt[$Lang][$k].Replace('^a', [string][char]0xE5).Replace('^e', [string][char]0xE4).Replace('^o', [string][char]0xF6) }

    $cv = Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion'
    $build = "$($cv.CurrentBuild)"; if (-not $build) { $build = "$($cv.CurrentBuildNumber)" }
    $ubr = 0; if ($cv.UBR) { $ubr = [int]$cv.UBR }
    $branch = Get-DotNetBranch

    # Installed updates. InstalledOn can be empty; the date is only used for the "newer KB" hint.
    $hf = @{}; $hfDate = @{}
    foreach ($q in @(Get-HotFix -ErrorAction SilentlyContinue)) {
        if (-not $q.HotFixID) { continue }
        $id = $q.HotFixID.ToUpper(); $hf[$id] = 1
        $d = $null; try { $d = [datetime]$q.InstalledOn } catch { }
        if ($d) { $hfDate[$id] = $d }
    }
    $reboot = (Test-Path 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Component Based Servicing\RebootPending') -or
              (Test-Path 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\WindowsUpdate\Auto Update\RebootRequired')

    $r = New-Object PSObject -Property @{
        Build = "$build.$ubr"; OsName = ''; DotNetBranch = $branch
        OobKb = ''; OobCode = ''; Oob = ''
        DotNetKb = ''; DotNetCode = ''; DotNet = ''
        RebootPending = [bool]$reboot
    }
    $map = Get-Dec2026KbMap
    if (-not $map.ContainsKey($build)) {
        if ([int]$build -le 9600) { $r.OobCode = 'NoFix' } else { $r.OobCode = 'NoMap' }
        $r.Oob = $T[$r.OobCode]; $r.DotNetCode = $r.OobCode; $r.DotNet = $r.Oob
        return $r
    }
    $e = $map[$build]
    $r.OsName = $e.Name; $r.OobKb = $e.Oob
    # "Newer KB": any update installed on/after 2026-12-10 that is not one of the December updates above.
    # A later cumulative update replaces the December one in the list, so it can only be a hint.
    $dec = @($e.Oob, $e.Lcu, $e.Combined) + @($e.DotNet.Values)
    $newer = $false
    foreach ($id in $hfDate.Keys) {
        if ($dec -notcontains $id -and $hfDate[$id] -ge [datetime]'2026-12-10') { $newer = $true; break }
    }

    if ($hf.ContainsKey($e.Oob) -or ($e.OobUbr -gt 0 -and $ubr -ge $e.OobUbr)) { $r.OobCode = 'Installed' }
    elseif ($hf.ContainsKey($e.Lcu) -or ($e.LcuUbr -gt 0 -and $ubr -ge $e.LcuUbr)) { $r.OobCode = 'LcuOnly' }
    elseif ($newer)                                                                  { $r.OobCode = 'NewerKb' }
    else                                                                             { $r.OobCode = 'Missing' }
    $r.Oob = $T[$r.OobCode]

    if (-not $branch) { $r.DotNetCode = 'NoNet' }
    else {
        $kb = $e.DotNet[$branch]
        if (-not $kb) { $r.DotNetCode = 'NoMap' }
        elseif ($kb -eq 'OS') { $r.DotNetKb = $e.Oob; $r.DotNetCode = 'ViaOs' }
        else {
            $r.DotNetKb = $kb
            if ($hf.ContainsKey($kb) -or ($e.Combined -and $hf.ContainsKey($e.Combined))) { $r.DotNetCode = 'Installed' }
            elseif ($newer) { $r.DotNetCode = 'NewerKb' }
            else            { $r.DotNetCode = 'Missing' }
        }
    }
    $r.DotNet = $T[$r.DotNetCode]
    return $r
}
# <<< Dec2026Patch block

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

function U([string]$t) { $t.Replace('^a', [string][char]0xE5).Replace('^e', [string][char]0xE4).Replace('^o', [string][char]0xF6).Replace('^A', [string][char]0xC5).Replace('^E', [string][char]0xC4).Replace('^O', [string][char]0xD6) }

$r = [ordered]@{ Server = $env:COMPUTERNAME }

# IIS
$w3svc = Get-Service W3SVC -ErrorAction SilentlyContinue
$r.IIS = if ($w3svc) { "$($w3svc.Status) / $($w3svc.StartType)" } else { 'Ej installerad' }

# Relevanta roller/features
if (Get-Command Get-WindowsFeature -ErrorAction SilentlyContinue) {
    $feat = Get-WindowsFeature Web-Server, Web-Asp-Net45, Web-Asp-Net, Web-Ftp-Server, RDS-Web-Access, RDS-Gateway, Web-Mgmt-Service |
            Where-Object Installed | Select-Object -ExpandProperty Name
    $r.Features = if ($feat) { $feat -join ', ' } else { '-' }
}

# .NET Framework 4.x
$rel = (Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\NET Framework Setup\NDP\v4\Full' -ErrorAction SilentlyContinue).Release
$r.NetRelease = $rel
$r.NetVersion = if ($rel -ge 533320) { '4.8.1' } elseif ($rel -ge 528040) { '4.8' } else { "<4.8 ($rel)" }

$sw = "$env:windir\Microsoft.NET\Framework64\v4.0.30319\System.Web.dll"
if (Test-Path $sw) {
    $fv = (Get-Item $sw).VersionInfo.FileVersion
    $r.SystemWebFileVersion = $fv
    if ($fv -match '^(\d+\.\d+\.\d+)') {
        $v = [version]($Matches[1] + '.0')
        $fixed = if ($r.NetVersion -eq '4.8.1') { [version]'4.8.9366.0' } elseif ($r.NetVersion -eq '4.8') { [version]'4.8.4813.0' } else { [version]'4.7.4152.0' }
        $r.SystemWebPatched = if ($v -ge $fixed) { "JA (>= $fixed)" } else { "NEJ (< $fixed)" }
    }
}

# Webbplatser och app pools (bara om IIS finns)
if ($w3svc) {
    try {
        Import-Module WebAdministration -ErrorAction Stop
        $r.Sites = (Get-ChildItem IIS:\Sites | ForEach-Object {
            "$($_.Name) [$($_.State)] $(($_.Bindings.Collection | ForEach-Object { $_.protocol + ' ' + $_.bindingInformation }) -join '; ')"
        }) -join ' | '
        $r.AppPools_v4 = (Get-ChildItem IIS:\AppPools | Where-Object managedRuntimeVersion -eq 'v4.0' |
            ForEach-Object { "$($_.Name) [$($_.State)]" }) -join ', '
    } catch { $r.Sites = "WebAdministration kunde inte laddas: $($_.Exception.Message)" }
}

# Loggkataloger (bara om IIS finns)
$logWarn = @()
if ($w3svc) {
    $loc = Get-IisLogLocation -Since $Since -StaleDays $StaleLogDays -Lang 'sv'
    $r.LoggKataloger = ($loc.Sites | ForEach-Object {
        $n = if ($_.Newest) { $_.Newest.ToString('yyyy-MM-dd') } else { '-' }
        "$($_.Id) $($_.Name): $($_.LogDir) ($($_.Files) filer, senast $n)"
    }) -join ' | '
    $logWarn = @($loc.Warnings) + @(foreach ($s in $loc.Sites) { foreach ($w in $s.Warnings) { "Webbplats $($s.Id) $($s.Name): $w" } })
    $r.LoggVarningar = if ($logWarn.Count) { "$($logWarn.Count) st, se nedan" } else { 'inga' }
}

# December 2026-uppdateringarna
$kb = Get-Dec2026PatchState -Lang 'sv'
$r.OsBuild = "$($kb.Build) $($kb.OsName)"
$r.OOB_10dec = if ($kb.OobKb) { "$($kb.OobKb): $($kb.Oob)" } else { $kb.Oob }
$r.DotNetCU = if ($kb.DotNetKb) { "$($kb.DotNetKb) (.NET $($kb.DotNetBranch)): $($kb.DotNet)" } else { $kb.DotNet }
$r.OmstartVantar = if ($kb.RebootPending) { (U 'JA - skyddet g^eller f^orst efter omstart') } else { 'nej' }

# Exponering mot internet (bevis, inte facit)
if (-not $SkipExposure) {
    $scanDirs = @(); $httpErr = "$env:windir\System32\LogFiles\HTTPERR"
    if ($w3svc -and $loc) { $scanDirs = @($loc.ScanDirs); if ($loc.HttpErrDir) { $httpErr = $loc.HttpErrDir } }
    $ex = Get-IisExposure -LogDirs $scanDirs -HttpErrDir $httpErr -Days $ExposureDays -Lang 'sv'
    $verdictText = @{ Internet = 'INTERNETTRAFIK SEDD'; PublicNic = (U 'PUBLIK IP P^A N^ETVERKSKORT'); Listener = (U 'webblyssnare - kontrollera brandv^egg/NAT'); None = 'ingen webblyssnare' }
    $r.Exponering = $verdictText[$ex.Verdict]
    $r.ExternaKlienter = "$($ex.ExternalIPs) publika IP i $($ex.LogFiles) loggfiler ($ExposureDays d)$(if ($ex.TopExternal) { ': ' + $ex.TopExternal })"
    $r.PublikNicIP = if ($ex.PublicNicIP) { $ex.PublicNicIP } else { '-' }
    $r.HttpSysPortar = if ($ex.HttpSysPorts) { $ex.HttpSysPorts } else { '-' }
}

# Senaste KB och uptime
$r.LastHotfixes = (Get-HotFix | Sort-Object InstalledOn -Descending | Select-Object -First 5 |
    ForEach-Object { "$($_.HotFixID) ($(if ($_.InstalledOn) { $_.InstalledOn.ToString('yyyy-MM-dd') }))" }) -join ', '
$boot = (Get-CimInstance Win32_OperatingSystem).LastBootUpTime
$r.LastBoot = $boot.ToString('yyyy-MM-dd HH:mm')

[pscustomobject]$r | Format-List
if (-not $SkipExposure -and @($ex.Notes).Count) {
    Write-Host 'NOTERINGAR OM EXPONERINGSKONTROLLEN:' -ForegroundColor Yellow
    foreach ($n in $ex.Notes) { Write-Host "  - $n" -ForegroundColor Yellow }
}
if ($logWarn.Count) {
    Write-Host ('VARNINGAR OM LOGGKATALOGER (IoC-jakt i IIS-loggarna kan bli ofullst' + [char]0xE4 + 'ndig):') -ForegroundColor Yellow
    foreach ($w in $logWarn) { Write-Host "  - $w" -ForegroundColor Yellow }
}
