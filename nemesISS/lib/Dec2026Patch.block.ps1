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
