<#
.SYNOPSIS
    Blue's Network Doctor - diagnose and repair a Windows 10 / 11 network connection. No questions are asked.

.DESCRIPTION
    Run with no switches it shows a connection report with a plain-language diagnosis.
    Everything is chosen with switches, so the window's tick-list and the text menu can combine them freely.
    Needs an administrator window (the setup menu already is one). Nothing is kept on the PC: the speed-test
    download goes to a temp folder that is removed at the end.

    DIAGNOSE   -Report      connection report + diagnosis (default when no other switch is given)
               -AutoFix     report, then repair step by step (safe steps first) and test again after each stage
               -PublicIp  -Ping  -Trace  -Lookup  (with -Target <host>, default google.com)
               -SpeedTest   Ookla Speedtest CLI (official download; add -SpeedtestSha256 <hash> to pin it)
    REPAIR     -QuickRepair = Winsock + IP stack + DNS cache + ARP cache + proxy + adapters restart + DHCP renew
               -FullRepair  = QuickRepair + routing table reset
               or one by one: -Winsock -IpStack -FlushDns -RenewIp -Proxy -ArpCache -Routes -Adapters
               -Firewall       resets Windows Firewall to its defaults (removes custom rules)
               -NetcfgRebuild  removes and reinstalls ALL network adapters (restart needed)
    DNS        -DnsGoogle  -DnsCloudflare  -DnsQuad9  -DnsAuto (back to the router / DHCP)
    TCP        -TcpReset    puts the TCP settings back to the Windows defaults
    WI-FI      -WifiList  -WifiDeleteAll  -WifiDelete -WifiName "<profile>"  (deletes one saved network)
    WINDOWS    -Sfc  -Dism

    Exit codes: 0 all fine | 1 something failed | 5 not an administrator
#>
#Requires -Version 5.1
param(
    [switch]$Report, [switch]$AutoFix, [switch]$QuickRepair, [switch]$FullRepair,
    [switch]$Winsock, [switch]$IpStack, [switch]$FlushDns, [switch]$RenewIp, [switch]$Proxy,
    [switch]$ArpCache, [switch]$Routes, [switch]$Firewall, [switch]$Adapters, [switch]$NetcfgRebuild,
    [switch]$DnsGoogle, [switch]$DnsCloudflare, [switch]$DnsQuad9, [switch]$DnsAuto,
    [switch]$TcpReset,
    [switch]$WifiList, [switch]$WifiDeleteAll, [switch]$WifiDelete, [string]$WifiName = '',
    [switch]$Sfc, [switch]$Dism,
    [switch]$PublicIp, [switch]$Ping, [switch]$Trace, [switch]$Lookup, [string]$Target = '',
    [switch]$SpeedTest, [string]$SpeedtestSha256 = '',      # optional: the SHA-256 of the Ookla zip; when given, any other file is refused
    [switch]$NoElevate                       # accepted so the one-click setup can pass it; this script never elevates itself
)

$ErrorActionPreference = 'Continue'
$ProgressPreference = 'SilentlyContinue'     # the progress bar makes downloads many times slower in Windows PowerShell 5.1
try { [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12 } catch { }

$script:Problems    = New-Object System.Collections.ArrayList
$script:Steps       = 0
$script:RepairsRan  = $false
$script:NeedRestart = $false
$script:Temp        = Join-Path $env:TEMP ('BlueNet-' + [guid]::NewGuid().ToString('N').Substring(0, 8))

# ============================================================================
# 1. SMALL HELPERS
# ============================================================================
function Say {
    # One line of output:  [ ok ] good   [ !! ] warning   [ xx ] problem   [ .. ] information
    param([string]$Text, [string]$Kind = 'Info')
    switch ($Kind) {
        'Good' { $tag = '[ ok ]'; $color = 'Green' }
        'Warn' { $tag = '[ !! ]'; $color = 'Yellow' }
        'Bad'  { $tag = '[ xx ]'; $color = 'Red' }
        'Dim'  { $tag = '      '; $color = 'DarkGray' }
        default { $tag = '[ .. ]'; $color = 'Cyan' }
    }
    Write-Host ('{0} {1}' -f $tag, $Text) -ForegroundColor $color
}

function Invoke-Native {
    # Runs a Windows command-line tool, prints what it says (indented) and gives back its exit code.
    param([string]$File, [string[]]$Arguments = @())
    $code = 0
    try {
        $out = & $File @Arguments 2>&1
        $code = $LASTEXITCODE
        foreach ($line in @($out)) {
            $text = (([string]$line) -replace "`0", '').TrimEnd()          # sfc prints UTF-16: drop the stray zero characters
            if ($text.Trim()) { Write-Host ('       ' + $text) -ForegroundColor Gray }
        }
    } catch {
        Say ('{0} could not run: {1}' -f $File, $_.Exception.Message) 'Bad'
        return 1
    }
    if ($null -eq $code) { $code = 0 }
    return [int]$code
}

function Step {
    # Runs one repair action. The script block returns the exit code of the last command (0 = fine).
    # -Soft: a non-zero code is only a warning (for commands that are not available on every Windows build).
    param([string]$Name, [scriptblock]$Body, [switch]$Soft)
    $script:Steps++
    Say $Name 'Info'
    $code = 0
    try { $code = @(& $Body) | Select-Object -Last 1 } catch {
        Say ('  failed: ' + $_.Exception.Message) 'Bad'
        [void]$script:Problems.Add($Name)
        return
    }
    if ($code -is [int] -and $code -ne 0) {
        if ($Soft) { Say ('  returned code {0} - some parts are refused or missing on some Windows builds; continuing.' -f $code) 'Warn' }
        else { Say ('  finished with code {0}.' -f $code) 'Bad'; [void]$script:Problems.Add($Name) }
    } else {
        Say '  done.' 'Good'
    }
}

function Test-IsAdmin {
    try {
        $me = New-Object Security.Principal.WindowsPrincipal([Security.Principal.WindowsIdentity]::GetCurrent())
        return $me.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
    } catch { return $false }
}

function Get-UpAdapters {
    try { return @(Get-NetAdapter -Physical -ErrorAction Stop | Where-Object { $_.Status -eq 'Up' }) } catch { return @() }
}

# ============================================================================
# 2. TESTS AND THE REPORT
# ============================================================================
function Test-PingHost {
    param([string]$HostName, [int]$Count = 3)
    $ping = New-Object Net.NetworkInformation.Ping
    $ok = 0; $sum = 0
    for ($i = 0; $i -lt $Count; $i++) {
        try {
            $reply = $ping.Send($HostName, 2000)
            if ($reply.Status -eq 'Success') { $ok++; $sum += $reply.RoundtripTime }
        } catch { }
    }
    $avg = 0
    if ($ok -gt 0) { $avg = [math]::Round($sum / $ok) }
    return @{ Ok = $ok; Count = $Count; Avg = $avg }
}

function Test-DnsName {
    # $Server empty = the DNS the PC uses now. With a server = ask that server directly.
    param([string]$Name, [string]$Server = '')
    try {
        if ($Server) { $answer = Resolve-DnsName -Name $Name -Server $Server -Type A -DnsOnly -ErrorAction Stop }
        else         { $answer = [Net.Dns]::GetHostAddresses($Name) }
        return (@($answer).Count -gt 0)
    } catch { return $false }
}

function Test-WebAccess {
    # Microsoft's own connection-test page. Returns Ok, Portal (a login page answered instead) or Fail.
    try {
        $r = Invoke-WebRequest -Uri 'http://www.msftconnecttest.com/connecttest.txt' -UseBasicParsing -TimeoutSec 8 -ErrorAction Stop
        if (([string]$r.Content).Trim() -eq 'Microsoft Connect Test') { return 'Ok' }
        return 'Portal'
    } catch { return 'Fail' }
}

function Get-NetState {
    # Runs the connection tests. Prints them when $Print is $true. Returns the results for the diagnosis / auto fix.
    param([bool]$Print = $true)
    $state = @{ Adapter = $false; Gateway = ''; GatewayOk = $false; InternetOk = $false; DnsOk = $false; DnsDirectOk = $false; Web = 'Fail' }

    $up = @(Get-UpAdapters)
    $state.Adapter = ($up.Count -gt 0)
    if ($Print) {
        Say 'Network adapters' 'Info'
        if ($up.Count -eq 0) { Say '  No connected adapter found.' 'Bad' }
        foreach ($a in $up) { Say ('  {0}  ({1}, {2})' -f $a.Name, $a.InterfaceDescription, $a.LinkSpeed) 'Good' }
    }

    try {
        $configs = @(Get-NetIPConfiguration -ErrorAction Stop | Where-Object { $_.NetAdapter.Status -eq 'Up' })
        foreach ($c in $configs) {
            $ip = ''; $dns = ''
            if ($c.IPv4Address) { $ip = [string]@($c.IPv4Address)[0].IPAddress }
            if ($c.DNSServer)   { $dns = (@($c.DNSServer | Where-Object { $_.AddressFamily -eq 2 } | ForEach-Object { $_.ServerAddresses }) -join ', ') }
            if ($c.IPv4DefaultGateway -and -not $state.Gateway) { $state.Gateway = [string]@($c.IPv4DefaultGateway)[0].NextHop }
            if ($Print) {
                Say ('  {0}: IP {1}   gateway {2}   DNS {3}' -f $c.InterfaceAlias, $ip, $(if ($c.IPv4DefaultGateway) { [string]@($c.IPv4DefaultGateway)[0].NextHop } else { 'none' }), $dns) 'Dim'
                if ($ip -like '169.254.*') { Say '  This adapter gave itself a 169.254.x.x address: it got no address from the router (DHCP failed).' 'Warn' }
            }
        }
    } catch { if ($Print) { Say ('  IP details unavailable: ' + $_.Exception.Message) 'Warn' } }

    if ($Print) { Say 'Connection tests' 'Info' }
    if ($state.Gateway) {
        $g = Test-PingHost $state.Gateway 3
        $state.GatewayOk = ($g.Ok -gt 0)
        if ($Print) {
            if ($state.GatewayOk) { Say ('  Router {0}: answers ({1}/{2}, {3} ms)' -f $state.Gateway, $g.Ok, $g.Count, $g.Avg) 'Good' }
            else { Say ('  Router {0}: no answer' -f $state.Gateway) 'Bad' }
        }
    } elseif ($Print) { Say '  No default gateway: the PC has no route out of this network.' 'Bad' }

    foreach ($ipTarget in @('1.1.1.1', '8.8.8.8')) {
        $p = Test-PingHost $ipTarget 3
        if ($p.Ok -gt 0) { $state.InternetOk = $true }
        if ($Print) {
            if ($p.Ok -gt 0) { Say ('  Internet {0}: reachable ({1}/{2}, {3} ms)' -f $ipTarget, $p.Ok, $p.Count, $p.Avg) 'Good' }
            else { Say ('  Internet {0}: no answer' -f $ipTarget) 'Warn' }
        }
    }

    $state.DnsOk = (Test-DnsName 'www.microsoft.com')
    $state.DnsDirectOk = (Test-DnsName 'www.microsoft.com' '1.1.1.1')
    if ($Print) {
        if ($state.DnsOk) { Say '  Name lookup with the current DNS: works' 'Good' }
        else { Say '  Name lookup with the current DNS: FAILS' 'Bad' }
        if (-not $state.DnsOk) {
            if ($state.DnsDirectOk) { Say '  Name lookup straight from 1.1.1.1: works (so the DNS this PC uses is the problem)' 'Warn' }
        }
    }

    $state.Web = Test-WebAccess
    if ($Print) {
        switch ($state.Web) {
            'Ok'     { Say '  Web access (HTTP): works' 'Good' }
            'Portal' { Say '  Web access (HTTP): a login / landing page answered instead of the internet (hotel, school or office Wi-Fi?)' 'Warn' }
            default  { Say '  Web access (HTTP): fails' 'Bad' }
        }
    }
    return $state
}

function Write-Diagnosis {
    param($State)
    Say 'Diagnosis' 'Info'
    if (-not $State.Adapter)                               { Say '  No active network adapter. Check the cable, the Wi-Fi switch / airplane mode, or the adapter driver. Try -Adapters.' 'Bad'; return }
    if (-not $State.Gateway)                               { Say '  Connected, but no gateway was given: DHCP is failing. Try -RenewIp, then -Adapters.' 'Bad'; return }
    if (-not $State.GatewayOk -and -not $State.InternetOk) { Say '  The router does not answer. Check the cable / Wi-Fi signal and restart the router; then try -Adapters.' 'Bad'; return }
    if (-not $State.InternetOk)                            { Say '  The router answers but nothing reaches the internet: the modem or the internet provider is the problem, not this PC.' 'Bad'; return }
    if (-not $State.DnsOk)                                 { Say '  The internet works but names do not resolve: DNS is the problem. Try -FlushDns, then -DnsCloudflare (or -DnsGoogle).' 'Bad'; return }
    if ($State.Web -eq 'Portal')                           { Say '  A sign-in page is blocking the connection: open a browser and sign in to the network.' 'Warn'; return }
    if ($State.Web -ne 'Ok')                               { Say '  Everything below the web works but HTTP does not: a proxy, firewall or antivirus is in the way. Try -Proxy.' 'Bad'; return }
    Say '  Everything looks healthy.' 'Good'
}

function Show-WifiStatus {
    # Signal of the current Wi-Fi connection (only when this PC has Wi-Fi and is connected).
    try {
        $lines = @(& netsh wlan show interfaces 2>&1 | ForEach-Object { ([string]$_).Trim() })
        $keep = @('^SSID\s', '^Signal', '^Radio type', '^Channel', '^Receive rate', '^Transmit rate', '^Authentication')
        $found = $false
        foreach ($line in $lines) {
            foreach ($pattern in $keep) {
                if ($line -match $pattern -and $line -notmatch '^BSSID') { Say ('  ' + $line) 'Dim'; $found = $true; break }
            }
        }
        if ($found) { Write-Host '' }
    } catch { }
}

function Invoke-Report {
    $state = Get-NetState $true
    Show-WifiStatus
    Write-Diagnosis $state
    return $state
}

# ============================================================================
# 3. REPAIR ACTIONS
# ============================================================================
function Reset-Winsock   { Step 'Reset Winsock'                { Invoke-Native 'netsh.exe' @('winsock', 'reset') };  $script:NeedRestart = $true }
function Reset-IpStack   { Step 'Reset the TCP/IP stack'       { Invoke-Native 'netsh.exe' @('int', 'ip', 'reset') } -Soft; $script:NeedRestart = $true }
function Clear-DnsCache  { Step 'Flush the DNS cache'          { Invoke-Native 'ipconfig.exe' @('/flushdns') } }
function Clear-ArpCache  { Step 'Clear the ARP cache'          { Invoke-Native 'netsh.exe' @('interface', 'ip', 'delete', 'arpcache') } -Soft }
function Reset-Proxy     { Step 'Reset the WinHTTP proxy'      { Invoke-Native 'netsh.exe' @('winhttp', 'reset', 'proxy') } }
function Reset-Routes    { Step 'Clear the routing table'      { Invoke-Native 'route.exe' @('-f') } }
function Reset-Firewall  { Step 'Reset Windows Firewall to its defaults' { Invoke-Native 'netsh.exe' @('advfirewall', 'reset') } }
function Rebuild-Netcfg  { Step 'Remove and reinstall all network adapters' { Invoke-Native 'netcfg.exe' @('-d') }; $script:NeedRestart = $true }

function Restart-Adapters {
    Step 'Restart the network adapters' {
        $list = @(Get-NetAdapter -Physical -ErrorAction Stop | Where-Object { $_.Status -ne 'Disabled' })
        if ($list.Count -eq 0) { Write-Host '       no adapter to restart' -ForegroundColor Gray; return 0 }
        foreach ($a in $list) {
            try { Restart-NetAdapter -Name $a.Name -Confirm:$false -ErrorAction Stop; Write-Host ('       restarted ' + $a.Name) -ForegroundColor Gray }
            catch { Write-Host ('       could not restart {0}: {1}' -f $a.Name, $_.Exception.Message) -ForegroundColor Yellow }
        }
        Start-Sleep -Seconds 4                                          # let the link come back before the next step
        return 0
    }
}

function Renew-DhcpLease {
    Step 'Renew the IP address (DHCP)' {
        [void](Invoke-Native 'ipconfig.exe' @('/release'))
        return (Invoke-Native 'ipconfig.exe' @('/renew'))
    } -Soft
}

function Set-DnsServers {
    param([string]$Label, [string[]]$Servers)
    Step ('DNS: ' + $Label) {
        $list = @(Get-UpAdapters)
        if ($list.Count -eq 0) { Write-Host '       no connected adapter' -ForegroundColor Yellow; return 1 }
        $bad = 0
        foreach ($a in $list) {
            try {
                if ($Servers) { Set-DnsClientServerAddress -InterfaceIndex $a.ifIndex -ServerAddresses $Servers -ErrorAction Stop }
                else          { Set-DnsClientServerAddress -InterfaceIndex $a.ifIndex -ResetServerAddresses -ErrorAction Stop }
                Write-Host ('       {0}: set' -f $a.Name) -ForegroundColor Gray
            } catch { Write-Host ('       {0}: {1}' -f $a.Name, $_.Exception.Message) -ForegroundColor Yellow; $bad++ }
        }
        try { Clear-DnsClientCache } catch { }
        return $bad
    }
}

function Reset-TcpSettings {
    Step 'TCP settings back to the Windows defaults' {
        [void](Invoke-Native 'netsh.exe' @('int', 'tcp', 'set', 'global', 'autotuninglevel=normal'))
        [void](Invoke-Native 'netsh.exe' @('int', 'tcp', 'set', 'global', 'rss=enabled'))
        [void](Invoke-Native 'netsh.exe' @('int', 'tcp', 'set', 'global', 'ecncapability=default'))
        return (Invoke-Native 'netsh.exe' @('int', 'tcp', 'show', 'global'))
    } -Soft
}

# ============================================================================
# 4. WI-FI, WINDOWS REPAIR, TOOLS
# ============================================================================
function Show-WifiProfiles { Step 'Saved Wi-Fi networks' { Invoke-Native 'netsh.exe' @('wlan', 'show', 'profiles') } -Soft }
function Remove-AllWifi    { Step 'Delete ALL saved Wi-Fi networks' { Invoke-Native 'netsh.exe' @('wlan', 'delete', 'profile', 'name=*') } }
function Remove-OneWifi {
    if (-not $WifiName.Trim()) { Say 'Delete one Wi-Fi network: give its name with -WifiName "<profile>".' 'Warn'; return }
    Step ('Delete the saved Wi-Fi network "{0}"' -f $WifiName) { Invoke-Native 'netsh.exe' @('wlan', 'delete', 'profile', ('name=' + $WifiName)) }
}

function Invoke-Sfc  { Step 'System File Checker (this takes a while)' { Invoke-Native 'sfc.exe' @('/scannow') } }
function Invoke-Dism { Step 'DISM: repair the Windows image (this takes a while)' { Invoke-Native 'dism.exe' @('/Online', '/Cleanup-Image', '/RestoreHealth', '/NoRestart') } }

function Get-PublicIp {
    Say 'Public IP address' 'Info'
    foreach ($url in @('https://api.ipify.org', 'https://checkip.amazonaws.com')) {
        try {
            $r = Invoke-WebRequest -Uri $url -UseBasicParsing -TimeoutSec 10 -ErrorAction Stop
            Say ('  ' + ([string]$r.Content).Trim()) 'Good'
            return
        } catch { }
    }
    Say '  Could not read the public IP (no internet, or the lookup sites are blocked).' 'Bad'
    [void]$script:Problems.Add('Public IP')
}

function Invoke-Speedtest {
    # Official Ookla Speedtest CLI: downloaded to the temp folder, its digital signature is checked before it runs.
    Say 'Speed test (Ookla)' 'Info'
    $script:Steps++
    $zip = Join-Path $script:Temp 'speedtest.zip'
    $dir = Join-Path $script:Temp 'speedtest'
    $url = 'https://install.speedtest.net/app/cli/ookla-speedtest-1.2.0-win64.zip'
    try {
        New-Item -ItemType Directory -Path $dir -Force | Out-Null
        $got = $false
        for ($try = 1; $try -le 3 -and -not $got; $try++) {
            try { Invoke-WebRequest -Uri $url -OutFile $zip -UseBasicParsing -TimeoutSec 120 -ErrorAction Stop; $got = $true }
            catch { Say ('  download attempt {0}/3 failed: {1}' -f $try, $_.Exception.Message) 'Warn'; Start-Sleep -Seconds (2 * $try) }
        }
        if (-not $got) { throw 'the Speedtest download failed' }
        $zipHash = (Get-FileHash -LiteralPath $zip -Algorithm SHA256).Hash
        if ($SpeedtestSha256.Trim()) {
            if ($zipHash -ine $SpeedtestSha256.Trim()) { throw ('the download does not match the pinned SHA-256 ({0}) - it was NOT run' -f $zipHash) }
            Say '  SHA-256 matches the pinned value.' 'Good'
        } else {
            Say ('  Downloaded from install.speedtest.net over HTTPS. SHA-256: {0}' -f $zipHash) 'Dim'
            Say '  (To pin it, add  -SpeedtestSha256 <that value>  to the Args of the speed-test cards in tools.json.)' 'Dim'
        }
        Expand-Archive -LiteralPath $zip -DestinationPath $dir -Force
        $exe = Join-Path $dir 'speedtest.exe'
        if (-not (Test-Path -LiteralPath $exe)) { throw 'speedtest.exe was not in the download' }
        # Ookla's CLI is usually NOT code-signed, so a missing signature is only a note. A signature that is present but
        # broken, or a file that is not Ookla's, is refused.
        $sig = Get-AuthenticodeSignature -FilePath $exe
        $info = (Get-Item -LiteralPath $exe).VersionInfo
        $who = ('{0} {1}' -f $info.CompanyName, $info.ProductName)
        if ($sig.Status -eq 'HashMismatch') { throw 'the file signature is broken - it was NOT run' }
        if ($sig.Status -eq 'Valid') {
            $signer = ''
            if ($sig.SignerCertificate) { $signer = [string]$sig.SignerCertificate.Subject }
            if ($signer -notmatch 'Ookla|Speedtest') { throw ('signed by someone else ({0}) - it was NOT run' -f $signer) }
            Say '  Signed by Ookla.' 'Good'
        } else {
            if ($who -notmatch 'Ookla|Speedtest') { throw ('the file does not identify itself as Ookla''s Speedtest ({0}) - it was NOT run' -f $who.Trim()) }
            Say '  Not code-signed (Ookla does not sign this build); the file identifies itself as Ookla''s Speedtest.' 'Dim'
        }
        Say '  Measuring - about 30 seconds...' 'Dim'
        $raw = (& $exe --accept-license --accept-gdpr --format=json 2>&1 | Out-String)
        $resultLine = $null
        foreach ($line in ($raw -split "`r?`n")) { if ($line -match '^\s*\{.*"type"\s*:\s*"result"') { $resultLine = $line } }
        if (-not $resultLine) { throw ('no result: ' + $raw.Trim()) }
        $r = $resultLine | ConvertFrom-Json
        Say ('  Provider : {0}' -f $r.isp) 'Good'
        Say ('  Server   : {0} ({1})' -f $r.server.name, $r.server.location) 'Good'
        Say ('  Ping     : {0} ms   (jitter {1} ms)' -f [math]::Round([double]$r.ping.latency, 1), [math]::Round([double]$r.ping.jitter, 1)) 'Good'
        Say ('  Download : {0} Mbps' -f [math]::Round([double]$r.download.bandwidth * 8 / 1e6, 1)) 'Good'
        Say ('  Upload   : {0} Mbps' -f [math]::Round([double]$r.upload.bandwidth * 8 / 1e6, 1)) 'Good'
        if ($null -ne $r.packetLoss) { Say ('  Packet loss: {0} %' -f $r.packetLoss) 'Dim' }
        if ($r.result.url) { Say ('  Result   : {0}' -f $r.result.url) 'Dim' }
    } catch {
        Say ('  Speed test failed: ' + $_.Exception.Message) 'Bad'
        [void]$script:Problems.Add('Speed test')
    }
}

# ============================================================================
# 5. AUTO FIX  (safe steps first, tested after every stage)
# ============================================================================
function Invoke-AutoFix {
    Say 'Auto fix: looking at the connection first...' 'Info'
    $state = Get-NetState $true
    Write-Diagnosis $state
    $healthy = ($state.Adapter -and $state.GatewayOk -and $state.InternetOk -and $state.DnsOk -and $state.Web -eq 'Ok')
    if ($healthy) { Say 'Nothing to fix.' 'Good'; return }
    if ($state.Web -eq 'Portal' -and $state.DnsOk) { Say 'Only a sign-in page is in the way - nothing a repair can do.' 'Warn'; return }
    if ($state.Adapter -and $state.GatewayOk -and -not $state.InternetOk) { Say 'The router answers but the internet does not: that is the modem or the provider. Repairs on this PC will not help.' 'Warn'; return }

    $script:RepairsRan = $true
    Say 'Stage 1: refresh the address and the DNS cache' 'Info'
    Clear-DnsCache
    if (-not $state.GatewayOk -or -not $state.Adapter) { Restart-Adapters }
    Renew-DhcpLease
    Start-Sleep -Seconds 3
    $state = Get-NetState $false
    if ($state.Adapter -and $state.InternetOk -and $state.DnsOk -and $state.Web -eq 'Ok') { Say 'Fixed by stage 1.' 'Good'; return }

    Say 'Stage 2: DNS and proxy' 'Info'
    Reset-Proxy
    if (-not $state.DnsOk) { Set-DnsServers 'Cloudflare 1.1.1.1 (use -DnsAuto to go back to the router)' @('1.1.1.1', '1.0.0.1') }
    Start-Sleep -Seconds 3
    $state = Get-NetState $false
    if ($state.Adapter -and $state.InternetOk -and $state.DnsOk -and $state.Web -eq 'Ok') { Say 'Fixed by stage 2.' 'Good'; return }

    Say 'Stage 3: rebuild the network stack (a restart is needed afterwards)' 'Info'
    Reset-Winsock
    Reset-IpStack
    Clear-ArpCache
    Restart-Adapters
    Renew-DhcpLease
    Start-Sleep -Seconds 4
    Say 'Final check' 'Info'
    $state = Get-NetState $true
    Write-Diagnosis $state
}

# ============================================================================
# 6. MAIN
# ============================================================================
if (-not (Test-IsAdmin)) {
    Say 'This needs an administrator window.' 'Bad'
    exit 5
}

# a few switches mean several actions
if ($QuickRepair -or $FullRepair) { $Winsock = $true; $IpStack = $true; $FlushDns = $true; $ArpCache = $true; $Proxy = $true; $Adapters = $true; $RenewIp = $true }
if ($FullRepair) { $Routes = $true }
if ($Routes) { $Adapters = $true; $RenewIp = $true }          # clearing the routes cuts the PC off until the address is renewed
if (-not $Target.Trim()) { $Target = 'google.com' }

$repairs = @($Winsock, $IpStack, $FlushDns, $RenewIp, $Proxy, $ArpCache, $Routes, $Firewall, $Adapters, $NetcfgRebuild,
             $DnsGoogle, $DnsCloudflare, $DnsQuad9, $DnsAuto, $TcpReset, $WifiDeleteAll, $WifiDelete)
$anyRepair = $false
foreach ($flag in $repairs) { if ([bool]$flag) { $anyRepair = $true } }
$anyAction = ($anyRepair -or $Report -or $AutoFix -or $WifiList -or $Sfc -or $Dism -or $PublicIp -or $Ping -or $Trace -or $Lookup -or $SpeedTest)
if (-not $anyAction) { $Report = $true }                        # no switch at all: just look

try {
    New-Item -ItemType Directory -Path $script:Temp -Force -ErrorAction SilentlyContinue | Out-Null
    Say ("Blue's Network Doctor  -  {0}" -f (Get-CimInstance Win32_OperatingSystem -ErrorAction SilentlyContinue).Caption) 'Info'

    if ($Report)  { [void](Invoke-Report) }
    if ($AutoFix) { Invoke-AutoFix }

    if ($Winsock)       { Reset-Winsock }
    if ($IpStack)       { Reset-IpStack }
    if ($ArpCache)      { Clear-ArpCache }
    if ($Proxy)         { Reset-Proxy }
    if ($Routes)        { Reset-Routes }
    if ($Firewall)      { Reset-Firewall }
    if ($NetcfgRebuild) { Rebuild-Netcfg }
    if ($FlushDns)      { Clear-DnsCache }
    if ($Adapters)      { Restart-Adapters }
    if ($RenewIp)       { Renew-DhcpLease }
    if ($anyRepair)     { $script:RepairsRan = $true }

    if ($DnsGoogle)     { Set-DnsServers 'Google 8.8.8.8' @('8.8.8.8', '8.8.4.4') }
    if ($DnsCloudflare) { Set-DnsServers 'Cloudflare 1.1.1.1' @('1.1.1.1', '1.0.0.1') }
    if ($DnsQuad9)      { Set-DnsServers 'Quad9 9.9.9.9' @('9.9.9.9', '149.112.112.112') }
    if ($DnsAuto)       { Set-DnsServers 'back to automatic (router / DHCP)' @() }
    if ($TcpReset)      { Reset-TcpSettings }

    if ($WifiList)      { Show-WifiProfiles }
    if ($WifiDeleteAll) { Remove-AllWifi }
    if ($WifiDelete)    { Remove-OneWifi }

    if ($Sfc)           { Invoke-Sfc }
    if ($Dism)          { Invoke-Dism }

    if ($PublicIp)      { Get-PublicIp }
    if ($Ping)          { Step ('Ping {0}' -f $Target) { Invoke-Native 'ping.exe' @('-n', '4', $Target) } }
    if ($Trace)         { Step ('Trace route to {0}' -f $Target) { Invoke-Native 'tracert.exe' @('-d', '-h', '20', '-w', '1000', $Target) } }
    if ($Lookup)        { Step ('DNS lookup {0}' -f $Target) { Invoke-Native 'nslookup.exe' @($Target) } }
    if ($SpeedTest)     { Invoke-Speedtest }

    # after repairs: a short check, so the result is visible without running anything else
    if ($script:RepairsRan -and -not $AutoFix -and -not $NetcfgRebuild) {
        Start-Sleep -Seconds 3
        Say 'Connection check after the repair' 'Info'
        $after = Get-NetState $true
        Write-Diagnosis $after
    }

    Write-Host ''
    if ($script:Problems.Count -eq 0) { Say ('Finished - {0} step(s), no problems.' -f $script:Steps) 'Good' }
    else { Say ('Finished - {0} step(s), {1} problem(s): {2}' -f $script:Steps, $script:Problems.Count, ($script:Problems.ToArray() -join '; ')) 'Warn' }
    if ($script:NeedRestart -and $script:RepairsRan) { Say 'Restart the PC to finish the network repair (Winsock / TCP/IP / adapter changes).' 'Warn' }
}
finally {
    try { Remove-Item -LiteralPath $script:Temp -Recurse -Force -ErrorAction SilentlyContinue } catch { }
}
if ($script:Problems.Count -gt 0) { exit 1 }
exit 0
