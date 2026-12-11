<#
  NemesIIS (CVE-2026-142748) - snabbkontroll per server
  Version 1.0.0 (2026-12-11). Changelog: CHANGELOG.md i samma mapp.
  Kor som admin lokalt pa varje server (eller via Invoke-Command).
  Visar: IIS/ASP.NET installerat, .NET-version, System.Web.dll-build, webbplatser/app pools, senaste KB och uptime.

  Fixade builds enligt watchTowr (verifiera mot Microsofts advisory/BigFix-fixlet):
    .NET 4.8   -> 4.8.4813.0 eller senare
    .NET 4.8.1 -> 4.8.9366.0 eller senare
  OBS: Att System.Web.dll ar filen som bar fix-builden ar ett antagande - KB-kontrollen ar den sakra kontrollen.

  Loggkataloger: visar vilken katalog varje webbplats faktiskt loggar till och varnar om katalogen
  verkar fel (saknas, tom, gammal fast webbplatsen kor, loggning av, bara ETW, inte W3C, URI-falt
  saknas, W3SVC-mappar utan webbplats). Varning = Hunt-NemesIIS.ps1 kan missa trafik.
  -Since        Periodens start for loggtackning. Standard 2026-12-01.
  -StaleLogDays Startad webbplats vars senaste loggfil ar sa manga dagar gammal varnas. Standard 3.
#>
[CmdletBinding()]
param(
    [datetime]$Since = '2026-12-01',
    [int]$StaleLogDays = 3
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
        $fixed = if ($r.NetVersion -eq '4.8.1') { [version]'4.8.9366.0' } else { [version]'4.8.4813.0' }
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

# Senaste KB och uptime
$r.LastHotfixes = (Get-HotFix | Sort-Object InstalledOn -Descending | Select-Object -First 5 |
    ForEach-Object { "$($_.HotFixID) ($(if ($_.InstalledOn) { $_.InstalledOn.ToString('yyyy-MM-dd') }))" }) -join ', '
$boot = (Get-CimInstance Win32_OperatingSystem).LastBootUpTime
$r.LastBoot = $boot.ToString('yyyy-MM-dd HH:mm')

[pscustomobject]$r | Format-List
if ($logWarn.Count) {
    Write-Host ('VARNINGAR OM LOGGKATALOGER (IoC-jakt i IIS-loggarna kan bli ofullst' + [char]0xE4 + 'ndig):') -ForegroundColor Yellow
    foreach ($w in $logWarn) { Write-Host "  - $w" -ForegroundColor Yellow }
}
