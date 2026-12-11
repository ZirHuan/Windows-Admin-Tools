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
