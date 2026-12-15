#Requires -Version 5.1
#Requires -RunAsAdministrator
<#
.SYNOPSIS
    Hamtar december 2026-uppdateringarna for IIS-servrar fran Microsoft Update Catalog och installerar
    dem pa DEN HAR servern. (NemesIIS CVE-2026-142748, iis2bleed CVE-2026-145705, CVE-2026-105519)
.DESCRIPTION
    OBS: Detta ar det enda skriptet i nemesISS som ANDRAR servern (installerar uppdateringar, kan starta om).
    Bara Windows Server 2016 / 2019 / 2022 / 2025. KB-listan finns i Dec2026Patch-blocket nedan
    (lasta ur Microsoft Update Catalog 2026-12-11).
      1. Tar reda pa OS-build och .NET-gren och vad som redan ar installerat.
      2. Hamtar till -Path det som saknas:
           - OOB-uppdateringen 10 dec for detta OS (kumulativ, innehaller aven uppdateringen 8 dec)
           - .NET Framework-CU 2026-12 for serverns .NET-gren
         Varje fil kontrolleras mot SHA-256/SHA-1 som katalogen anger innan den anvands.
      3. Installerar med wusa.exe (tva varv: pa Server 2025 maste checkpoint-paketet in forst).
      4. Startar om med -Reboot, annars talar skriptet om att omstart kravs.
    Logg (transcript + wusa-loggar) sparas i -Path. Verifiera efterat med Check-NemesIIS.ps1.
.PARAMETER Path          Mapp for nedladdningar och loggar. Standard C:\Updates.
.PARAMETER Reboot        Starta om efter 2 minuter om det behovs (avbryt med shutdown /a).
.PARAMETER DownloadOnly  Hamta bara, installera inte (t.ex. for att kopiera till servrar utan internet).
.PARAMETER Offline       Kontakta inte katalogen: installera alla *.msu som redan ligger i -Path.
.EXAMPLE
    .\Install-NemesIISPatch.ps1 -Reboot
.EXAMPLE
    .\Install-NemesIISPatch.ps1 -DownloadOnly -Path D:\Dec2026
    Pa en server med internet. Kopiera sedan mappen till en server utan internet och kor dar:
    .\Install-NemesIISPatch.ps1 -Offline -Path D:\Dec2026 -Reboot
.NOTES
    Version 1.0.0 (2026-12-11). Changelog: CHANGELOG.md i samma mapp.
    Avslutningskoder: 0 = klart, ingen omstart behovs | 3010 = omstart kravs | 1641 = omstart startad
                      1 = fel (se loggen) | 2 = OS stods inte
    Svenska tecken i strangar skrivs som ^a ^e ^o ^A ^E ^O och avkodas av U, sa filen ar ren ASCII (PS 5.1).
#>
[CmdletBinding(DefaultParameterSetName = 'Online')]
param(
    [string]$Path = 'C:\Updates',
    [switch]$Reboot,
    [Parameter(ParameterSetName = 'Online')][switch]$DownloadOnly,
    [Parameter(ParameterSetName = 'Offline')][switch]$Offline
)

function U([string]$t) { $t.Replace('^a', [string][char]0xE5).Replace('^e', [string][char]0xE4).Replace('^o', [string][char]0xF6).Replace('^A', [string][char]0xC5).Replace('^E', [string][char]0xC4).Replace('^O', [string][char]0xD6) }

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

# ---------- Microsoft Update Catalog ----------
$Catalog = 'https://www.catalog.update.microsoft.com'
$Lang    = @{ 'Accept-Language' = 'en-US' }   # without it the catalog can answer with translated titles

function Find-CatalogUpdate([string]$Kb, [string]$OsCatalogName, [string]$Arch) {
    $html = (Invoke-WebRequest "$Catalog/Search.aspx?q=$([uri]::EscapeDataString($Kb))" -Headers $Lang -UseBasicParsing -TimeoutSec 120).Content
    $hits = [regex]::Matches($html, 'id=["''](?<id>[0-9a-fA-F-]{36})_link["''][^>]*>\s*(?<t>[^<]+?)\s*</a>') |
        ForEach-Object { [pscustomobject]@{ Id = $_.Groups['id'].Value; Title = [System.Net.WebUtility]::HtmlDecode($_.Groups['t'].Value) } }
    @($hits | Where-Object { $_.Title -like "*$OsCatalogName*" -and $_.Title -match "\b$Arch\b" -and $_.Title -notmatch 'Dynamic|Preview' })[0]
}

function Get-FileDigest([string]$File, [string]$Algorithm) {
    $hex = (Get-FileHash $File -Algorithm $Algorithm).Hash
    $bytes = for ($i = 0; $i -lt $hex.Length; $i += 2) { [Convert]::ToByte($hex.Substring($i, 2), 16) }
    [Convert]::ToBase64String([byte[]]$bytes)
}

function Test-CatalogFile([string]$File, $Info) {
    if ($Info.Sha256) { return (Get-FileDigest $File 'SHA256') -eq $Info.Sha256 }
    if ($Info.Sha1)   { return (Get-FileDigest $File 'SHA1')   -eq $Info.Sha1 }
    Write-Warning (U "Katalogen angav ingen kontrollsumma f^or $(Split-Path $File -Leaf)")
    return $true
}

function Save-CatalogUpdate($Update) {
    $json = '[{"size":0,"languages":"","uidInfo":"' + $Update.Id + '","updateID":"' + $Update.Id + '"}]'
    $html = (Invoke-WebRequest "$Catalog/DownloadDialog.aspx" -Method Post -Headers $Lang -UseBasicParsing -TimeoutSec 120 `
                 -ContentType 'application/x-www-form-urlencoded' -Body ('updateIDs=' + [uri]::EscapeDataString($json))).Content
    $files = @{}
    foreach ($m in [regex]::Matches($html, "files\[(?<n>\d+)\]\.(?<k>url|digest|sha256)\s*=\s*'(?<v>[^']*)'")) {
        $n = $m.Groups['n'].Value
        if (-not $files.ContainsKey($n)) { $files[$n] = @{} }
        $files[$n][$m.Groups['k'].Value] = $m.Groups['v'].Value
    }
    $list = @($files.Values | Where-Object { $_.url -match '^https?://' })
    if (-not $list) { throw (U "Ingen nedladdningsl^enk f^or: $($Update.Title)") }
    foreach ($f in $list) {
        $info = @{ Sha256 = $f.sha256; Sha1 = $f.digest }
        $file = Join-Path $Path ([uri]$f.url).Segments[-1]
        if (Test-Path $file) {
            if (Test-CatalogFile $file $info) { Write-Host "    finns redan: $(Split-Path $file -Leaf)"; Get-Item $file; continue }
            Write-Host (U "    finns men kontrollsumman st^emmer inte, h^emtar om: $(Split-Path $file -Leaf)") -ForegroundColor Yellow
            Remove-Item $file -Force
        }
        Write-Host "    laddar ner: $(Split-Path $file -Leaf)"
        $part = "$file.part"
        Invoke-WebRequest $f.url -OutFile $part -UseBasicParsing -TimeoutSec 3600
        if (-not (Test-CatalogFile $part $info)) {
            Remove-Item $part -Force
            throw (U "Kontrollsumman st^emmer inte f^or $(Split-Path $file -Leaf) - filen ^er borttagen")
        }
        Move-Item $part $file -Force
        Get-Item $file
    }
}

# ---------- Start ----------
$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'   # otherwise downloads are extremely slow in PS 5.1
[Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
New-Item -Path $Path -ItemType Directory -Force | Out-Null
$logFile = Join-Path $Path ("Install-{0}-{1:yyyyMMdd-HHmmss}.log" -f $env:COMPUTERNAME, (Get-Date))
Start-Transcript -Path $logFile | Out-Null
$exitCode = 0
try {
    $cv = Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion'
    $arch = if ($env:PROCESSOR_ARCHITECTURE -eq 'ARM64' -or $env:PROCESSOR_ARCHITEW6432 -eq 'ARM64') { 'arm64' } else { 'x64' }
    Write-Host "$env:COMPUTERNAME  $($cv.ProductName)  build $($cv.CurrentBuild).$($cv.UBR)  $arch" -ForegroundColor Cyan
    $map = Get-Dec2026KbMap
    if ($cv.InstallationType -notmatch 'Server') {
        Write-Warning (U 'Bara Windows Server st^ods av det h^er skriptet.'); $exitCode = 2; return
    }
    if ([int]$cv.CurrentBuild -le 9600) {
        Write-Warning (U 'Server 2012 R2 eller ^eldre: ingen december-patch. Isolera eller avveckla servern.'); $exitCode = 2; return
    }
    if (-not $map.ContainsKey("$($cv.CurrentBuild)")) {
        Write-Warning (U "Ok^end serverversion (build $($cv.CurrentBuild)). L^egg till den i Dec2026Patch-blocket."); $exitCode = 2; return
    }
    $e  = $map["$($cv.CurrentBuild)"]
    $st = Get-Dec2026PatchState -Lang 'sv'
    $svc = Get-Service W3SVC -ErrorAction SilentlyContinue
    Write-Host ("IIS: {0}" -f $(if ($svc) { $svc.Status } else { U 'inte installerat (tj^enster som anv^ender HTTP.sys beh^over ^end^a OS-patchen)' }))
    Write-Host ("OOB $($e.Oob): $($st.Oob)")
    Write-Host (".NET $($st.DotNetBranch): $(if ($st.DotNetKb) { $st.DotNetKb + ': ' })$($st.DotNet)")

    # ---------- Hamta ----------
    $files = @()
    if ($Offline) {
        $files = @(Get-ChildItem $Path -Filter *.msu | Sort-Object Name)
        Write-Host (U "Offline: $($files.Count) .msu-filer i $Path") -ForegroundColor Cyan
    } else {
        $want = @()
        if ($st.OobCode -ne 'Installed') { $want += $e.Oob }
        if ($st.DotNetKb -and $st.DotNetCode -ne 'Installed' -and $st.DotNetCode -ne 'ViaOs') { $want += $st.DotNetKb }
        if ($want) { Write-Host (U "H^emtar fr^an Microsoft Update Catalog ($($e.Catalog), $arch) ...") -ForegroundColor Cyan }
        foreach ($kbId in $want) {
            $u = Find-CatalogUpdate $kbId $e.Catalog $arch
            if (-not $u) { throw (U "Hittade inte $kbId f^or $($e.Catalog) $arch i katalogen") }
            Write-Host "  $($u.Title)"
            $files += Save-CatalogUpdate $u
        }
    }
    $files = @($files | Sort-Object FullName -Unique)
    if ($DownloadOnly) {
        Write-Host (U "Bara nedladdning: $($files.Count) filer i $Path. Inget installerat.") -ForegroundColor Green
        return
    }

    # ---------- Installera ----------
    $restart = $false
    $errors = 0
    if ($files) {
        Write-Host "Installerar $($files.Count) paket ..." -ForegroundColor Cyan
        # wusa.exe works for .msu on every version (DISM /Online does not take .msu on Server 2019 and older).
        # Two passes: on Server 2025 the checkpoint package must be installed before the newest cumulative update.
        $todo = $files
        foreach ($pass in 1, 2) {
            $failed = @()
            foreach ($pkg in $todo) {
                Write-Host "  $($pkg.Name) ..." -NoNewline
                $wlog = Join-Path $Path ("wusa-{0}-pass{1}.evtx" -f $pkg.BaseName, $pass)
                $p = Start-Process wusa.exe -ArgumentList "`"$($pkg.FullName)`" /quiet /norestart /log:`"$wlog`"" -Wait -PassThru
                switch ($p.ExitCode) {
                    0           { Write-Host ' OK' -ForegroundColor Green }
                    3010        { Write-Host (U ' OK (omstart kr^evs)') -ForegroundColor Green; $restart = $true }
                    2359302     { Write-Host ' redan installerad' -ForegroundColor DarkGray }
                    -2145124329 { Write-Host ' passar inte detta OS' -ForegroundColor DarkGray }
                    default {
                        $hex = '0x{0:X8}' -f $p.ExitCode
                        if ($pass -eq 1) { Write-Host (U " misslyckades ($hex), f^ors^oker igen") -ForegroundColor Yellow; $failed += $pkg }
                        else { Write-Host " FEL ($hex)" -ForegroundColor Red; $errors++ }
                    }
                }
            }
            if (-not $failed) { break }
            $todo = $failed
        }
    } else {
        Write-Host 'Inget att installera.' -ForegroundColor Green
    }

    # ---------- Omstart ----------
    if ((Test-Path 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Component Based Servicing\RebootPending') -or
        (Test-Path 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\WindowsUpdate\Auto Update\RebootRequired')) { $restart = $true }
    if ($errors) {
        Write-Host (U "$errors paket misslyckades - se ovan. Startar INTE om.") -ForegroundColor Red
        Write-Host (U "Felorsak: wusa-loggarna i $Path eller C:\Windows\Logs\CBS\CBS.log") -ForegroundColor Red
        $exitCode = 1
    } elseif ($restart -and $Reboot) {
        Write-Host (U 'Startar om om 2 minuter (avbryt med: shutdown /a).') -ForegroundColor Yellow
        shutdown.exe /r /t 120 /d p:2:17 /c "IIS dec 2026 security update" | Out-Null
        $exitCode = 1641
    } elseif ($restart) {
        Write-Host (U 'OMSTART KR^EVS - skyddet g^eller f^orst efter omstart.') -ForegroundColor Yellow
        $exitCode = 3010
    } else {
        Write-Host (U 'Ingen omstart beh^ovs.') -ForegroundColor Green
    }
}
catch {
    Write-Host "FEL: $($_.Exception.Message)" -ForegroundColor Red
    $exitCode = 1
}
finally {
    Stop-Transcript | Out-Null
    Write-Host "Logg: $logFile" -ForegroundColor Cyan
}
exit $exitCode
