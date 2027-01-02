#Requires -Version 5.1
<#
.SYNOPSIS
    Windows Update control - several ways to hold updates back, and one way to put everything back. Standalone.

.DESCRIPTION
    -Mode Status     only shows what is set now (changes nothing)
    -Mode Security   stay on this Windows version: security / quality updates keep coming, the next big feature update does not
    -Mode Block      no automatic updates, but the Microsoft Store, Defender and winget keep working (the services stay available)
    -Mode BlockAll   hard block: the update services are switched off. The Store and some app installs will fail too
    -Mode Drivers    Windows Update stops offering drivers (everything else carries on)
    -Mode Delay      big feature updates wait 365 days, quality updates wait 30 days (updates still arrive, just later)
    -Mode Ask        Windows asks before it downloads or installs anything (nothing happens by itself; you can still update by hand)
    -Mode NoRestart  Windows never restarts the PC by itself while someone is signed in
    -Mode CheckNow   checks for updates right now, lists what it found, and opens Windows Update (changes no settings)
    -Mode Restore    removes everything this script set and puts Windows Update back to its defaults

    The modes add up (for example Security then Drivers). Restore always undoes all of them.
    Needs administrator rights. Policy settings are honoured best on Pro / Enterprise / Education; Home follows most of them too.
#>
[CmdletBinding()]
param(
    [ValidateSet('Status', 'Security', 'Block', 'BlockAll', 'Drivers', 'Delay', 'Ask', 'NoRestart', 'CheckNow', 'Restore')]
    [string]$Mode = 'Status'
)

$ErrorActionPreference = 'Continue'
$WuPolicy = 'HKLM:\SOFTWARE\Policies\Microsoft\Windows\WindowsUpdate'
$AuPolicy = 'HKLM:\SOFTWARE\Policies\Microsoft\Windows\WindowsUpdate\AU'
$Marker   = 'HKLM:\SOFTWARE\BlueSetup\WindowsUpdate'          # remembers each service's start type before it was changed
$TaskPaths = @('\Microsoft\Windows\WindowsUpdate\', '\Microsoft\Windows\UpdateOrchestrator\')
$Services  = @('wuauserv', 'UsoSvc', 'WaaSMedicSvc')
$Default   = @{ wuauserv = 3; UsoSvc = 2; WaaSMedicSvc = 3 }   # used by Restore when there is no remembered value

function Write-Log {
    param([string]$Message, [string]$Level = 'INFO')
    $color = 'Gray'
    if ($Level -eq 'OK') { $color = 'Green' } elseif ($Level -eq 'WARN') { $color = 'Yellow' } elseif ($Level -eq 'ERROR') { $color = 'Red' }
    Write-Host ('[{0}] {1}' -f $Level, $Message) -ForegroundColor $color
}

function Test-IsAdmin {
    $id = [Security.Principal.WindowsIdentity]::GetCurrent()
    return ([Security.Principal.WindowsPrincipal]$id).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
}

function Set-PolicyValue {
    param([string]$Path, [string]$Name, $Value, [string]$Type = 'DWord')
    try {
        if (-not (Test-Path -LiteralPath $Path)) { New-Item -Path $Path -Force | Out-Null }
        New-ItemProperty -Path $Path -Name $Name -Value $Value -PropertyType $Type -Force | Out-Null
        return $true
    } catch { Write-Log ('Could not set {0}: {1}' -f $Name, $_.Exception.Message) 'WARN'; return $false }
}

function Remove-PolicyValue {
    param([string]$Path, [string]$Name)
    try {
        if (Test-Path -LiteralPath $Path) {
            if ($null -ne (Get-ItemProperty -LiteralPath $Path -Name $Name -ErrorAction SilentlyContinue)) { Remove-ItemProperty -LiteralPath $Path -Name $Name -ErrorAction Stop; return $true }
        }
    } catch { Write-Log ('Could not remove {0}: {1}' -f $Name, $_.Exception.Message) 'WARN' }
    return $false
}

function Get-PolicyValue {
    param([string]$Path, [string]$Name)
    try { $p = Get-ItemProperty -LiteralPath $Path -Name $Name -ErrorAction Stop; return $p.$Name } catch { return $null }
}

function Get-StartType {
    param([string]$Name)
    try { return [int](Get-ItemProperty -LiteralPath ('HKLM:\SYSTEM\CurrentControlSet\Services\' + $Name) -Name Start -ErrorAction Stop).Start } catch { return -1 }
}

function Set-StartType {
    # 2 = automatic, 3 = manual, 4 = disabled. Written straight to the registry because Set-Service is refused for WaaSMedicSvc.
    param([string]$Name, [int]$Start)
    try {
        Set-ItemProperty -LiteralPath ('HKLM:\SYSTEM\CurrentControlSet\Services\' + $Name) -Name Start -Value $Start -Type DWord -ErrorAction Stop
        return $true
    } catch {
        try { Set-Service -Name $Name -StartupType $(if ($Start -eq 4) { 'Disabled' } elseif ($Start -eq 2) { 'Automatic' } else { 'Manual' }) -ErrorAction Stop; return $true }
        catch { return $false }
    }
}

function Save-StartTypes {
    # Remembers the start type the first time only, so Restore can put it back exactly.
    try {
        if (-not (Test-Path -LiteralPath $Marker)) { New-Item -Path $Marker -Force | Out-Null }
        foreach ($s in $Services) {
            $have = Get-PolicyValue $Marker $s
            if ($null -eq $have) {
                $now = Get-StartType $s
                if ($now -ge 2 -and $now -le 3) { New-ItemProperty -Path $Marker -Name $s -Value $now -PropertyType DWord -Force | Out-Null }
            }
        }
    } catch { }
}

function Set-UpdateTasks {
    param([bool]$Enable)
    $done = 0
    foreach ($tp in $TaskPaths) {
        try {
            foreach ($t in @(Get-ScheduledTask -TaskPath $tp -ErrorAction Stop)) {
                try {
                    if ($Enable) { if ([string]$t.State -eq 'Disabled') { Enable-ScheduledTask -InputObject $t -ErrorAction Stop | Out-Null; $done++ } }
                    else { if ([string]$t.State -ne 'Disabled') { Disable-ScheduledTask -InputObject $t -ErrorAction Stop | Out-Null; $done++ } }
                } catch { }
            }
        } catch { }
    }
    return $done
}

function Reset-Services {
    # Update services back to a normal, startable state (used before Block and by Restore).
    foreach ($s in $Services) {
        $want = [int]$Default[$s]
        $saved = Get-PolicyValue $Marker $s
        if ($null -ne $saved) { $want = [int]$saved }
        $now = Get-StartType $s
        if ($now -eq 4 -or $now -eq -1) {
            if ($now -eq -1) { continue }
            if (Set-StartType $s $want) { Write-Log ('Service {0} switched back on (start type {1}).' -f $s, $want) 'OK' }
            else { Write-Log ('Service {0} could not be switched back on (protected by Windows).' -f $s) 'WARN' }
        }
    }
}

function Get-WindowsVersionInfo {
    $cv = Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion' -ErrorAction SilentlyContinue
    $build = 0
    try { $build = [int]$cv.CurrentBuildNumber } catch { }
    $product = 'Windows 10'
    if ($build -ge 22000) { $product = 'Windows 11' }
    $ver = [string]$cv.DisplayVersion
    if (-not $ver) { $ver = [string]$cv.ReleaseId }
    return @{ Product = $product; Version = $ver; Build = $build }
}

function Show-Status {
    $wu = Get-WindowsVersionInfo
    Write-Log ('This PC: {0} {1} (build {2})' -f $wu.Product, $wu.Version, $wu.Build)
    $lock = Get-PolicyValue $WuPolicy 'TargetReleaseVersion'
    $lockTo = Get-PolicyValue $WuPolicy 'TargetReleaseVersionInfo'
    $noAuto = Get-PolicyValue $AuPolicy 'NoAutoUpdate'
    $drv = Get-PolicyValue $WuPolicy 'ExcludeWUDriversInQualityUpdate'
    $defFeat = Get-PolicyValue $WuPolicy 'DeferFeatureUpdates'
    $defQual = Get-PolicyValue $WuPolicy 'DeferQualityUpdates'
    $auOpt = Get-PolicyValue $AuPolicy 'AUOptions'
    $noReboot = Get-PolicyValue $AuPolicy 'NoAutoRebootWithLoggedOnUsers'
    $wuStart = Get-StartType 'wuauserv'
    $usoStart = Get-StartType 'UsoSvc'
    $medStart = Get-StartType 'WaaSMedicSvc'
    if ($lock -eq 1) { Write-Log ('Feature updates: held back - staying on {0}' -f $lockTo) 'WARN' } else { Write-Log 'Feature updates: normal' 'OK' }
    if ($noAuto -eq 1) { Write-Log 'Automatic updates: switched off by policy' 'WARN' } else { Write-Log 'Automatic updates: normal' 'OK' }
    if ($drv -eq 1) { Write-Log 'Drivers from Windows Update: not offered' 'WARN' } else { Write-Log 'Drivers from Windows Update: normal' 'OK' }
    if ($defFeat -eq 1 -or $defQual -eq 1) { Write-Log ('Updates are delayed: feature updates {0} days, quality updates {1} days' -f (Get-PolicyValue $WuPolicy 'DeferFeatureUpdatesPeriodInDays'), (Get-PolicyValue $WuPolicy 'DeferQualityUpdatesPeriodInDays')) 'WARN' } else { Write-Log 'Update delay: none' 'OK' }
    if ($noAuto -ne 1 -and $auOpt -eq 2) { Write-Log 'Updates: Windows asks before it downloads or installs' 'WARN' }
    if ($noReboot -eq 1) { Write-Log 'Restarts: never by itself while someone is signed in' 'WARN' } else { Write-Log 'Restarts: normal' 'OK' }
    $names = @{ 2 = 'automatic'; 3 = 'manual'; 4 = 'DISABLED'; -1 = 'not found' }
    Write-Log ('Services: Windows Update = {0}, Update Orchestrator = {1}, Update Medic = {2}' -f $names[$wuStart], $names[$usoStart], $names[$medStart])
    $off = 0; $all = 0
    foreach ($tp in $TaskPaths) { try { foreach ($t in @(Get-ScheduledTask -TaskPath $tp -ErrorAction Stop)) { $all++; if ([string]$t.State -eq 'Disabled') { $off++ } } } catch { } }
    Write-Log ('Update scheduled tasks switched off: {0} of {1}' -f $off, $all)
    $verdict = 'Windows Update is working normally.'
    if ($wuStart -eq 4) { $verdict = 'HARD BLOCK: the update services are disabled (the Store and app installs may fail).' }
    elseif ($noAuto -eq 1) { $verdict = 'BLOCKED: no automatic updates. The Store, Defender and winget still work.' }
    elseif ($lock -eq 1) { $verdict = ('LOCKED to {0}: security updates continue, no new feature version.' -f $lockTo) }
    elseif ($auOpt -eq 2) { $verdict = 'ASK FIRST: Windows asks before it downloads or installs updates.' }
    elseif ($defFeat -eq 1 -or $defQual -eq 1) { $verdict = 'DELAYED: updates still come, but later than normal.' }
    elseif ($drv -eq 1) { $verdict = 'Windows Update works, but it does not offer drivers.' }
    elseif ($noReboot -eq 1) { $verdict = 'Windows Update works, but it will not restart the PC by itself.' }
    Write-Log $verdict 'OK'
}

# ------------------------------------------------------------------------------------------------ run
if (-not (Test-IsAdmin)) { Write-Log 'This needs administrator rights. Start the setup as administrator and try again.' 'ERROR'; exit 1 }

switch ($Mode) {
    'Status' { Show-Status }

    'Security' {
        $wu = Get-WindowsVersionInfo
        if (-not $wu.Version) { Write-Log 'Could not read this PC''s Windows version, so it cannot be locked.' 'ERROR'; exit 1 }
        [void](Set-PolicyValue $WuPolicy 'ProductVersion' $wu.Product 'String')
        [void](Set-PolicyValue $WuPolicy 'TargetReleaseVersion' 1)
        [void](Set-PolicyValue $WuPolicy 'TargetReleaseVersionInfo' $wu.Version 'String')
        Write-Log ('Locked to {0} {1}: security and quality updates carry on, the next feature version will not be offered.' -f $wu.Product, $wu.Version) 'OK'
        Show-Status
    }

    'Block' {
        Save-StartTypes
        Reset-Services                                  # the services must stay available: that is what keeps the Store working
        [void](Set-PolicyValue $AuPolicy 'NoAutoUpdate' 1)
        [void](Set-PolicyValue $AuPolicy 'AUOptions' 2)
        $n = Set-UpdateTasks $false
        Write-Log ('Automatic updates switched off. {0} update scheduled task(s) disabled.' -f $n) 'OK'
        Write-Log 'The Windows Update service is left on manual, so the Microsoft Store, Defender and winget keep working.' 'OK'
        Show-Status
    }

    'BlockAll' {
        Save-StartTypes
        [void](Set-PolicyValue $AuPolicy 'NoAutoUpdate' 1)
        [void](Set-PolicyValue $AuPolicy 'AUOptions' 2)
        $n = Set-UpdateTasks $false
        foreach ($s in $Services) {
            try { Stop-Service -Name $s -Force -ErrorAction SilentlyContinue } catch { }
            if (Set-StartType $s 4) { Write-Log ('Service {0} disabled.' -f $s) 'OK' }
            else { Write-Log ('Service {0} could not be disabled (Windows protects it).' -f $s) 'WARN' }
        }
        Write-Log ('{0} update scheduled task(s) disabled.' -f $n)
        Write-Log 'Hard block is on. The Microsoft Store and some app installs will fail until you run Restore.' 'WARN'
        Show-Status
    }

    'Drivers' {
        [void](Set-PolicyValue $WuPolicy 'ExcludeWUDriversInQualityUpdate' 1)
        Write-Log 'Windows Update will no longer offer drivers. Everything else is unchanged.' 'OK'
        Show-Status
    }

    'Delay' {
        [void](Set-PolicyValue $WuPolicy 'DeferFeatureUpdates' 1)
        [void](Set-PolicyValue $WuPolicy 'DeferFeatureUpdatesPeriodInDays' 365)
        [void](Set-PolicyValue $WuPolicy 'DeferQualityUpdates' 1)
        [void](Set-PolicyValue $WuPolicy 'DeferQualityUpdatesPeriodInDays' 30)
        Write-Log 'Big feature updates now wait 365 days and quality updates wait 30 days. Updates are not stopped, only delayed.' 'OK'
        Show-Status
    }

    'Ask' {
        [void](Set-PolicyValue $AuPolicy 'NoAutoUpdate' 0)
        [void](Set-PolicyValue $AuPolicy 'AUOptions' 2)
        Write-Log 'Windows now asks before it downloads or installs updates. You can still update by hand from Settings. The Store keeps working.' 'OK'
        Show-Status
    }

    'NoRestart' {
        [void](Set-PolicyValue $AuPolicy 'NoAutoRebootWithLoggedOnUsers' 1)
        Write-Log 'Windows will not restart the PC by itself while someone is signed in. Updates that need a restart wait for you.' 'OK'
        Show-Status
    }

    'CheckNow' {
        Write-Log 'Checking for updates now. This can take a minute ...'
        try { $uso = Join-Path $env:SystemRoot 'System32\UsoClient.exe'; if (Test-Path -LiteralPath $uso) { Start-Process -FilePath $uso -ArgumentList 'StartScan' -WindowStyle Hidden } } catch { }
        try {
            $session  = New-Object -ComObject Microsoft.Update.Session
            $searcher = $session.CreateUpdateSearcher()
            $found    = $searcher.Search('IsInstalled=0 and IsHidden=0')
            $n = [int]$found.Updates.Count
            if ($n -eq 0) { Write-Log 'Windows is up to date. No updates were found.' 'OK' }
            else {
                Write-Log ('{0} update(s) available:' -f $n) 'OK'
                $shown = 0
                foreach ($u in $found.Updates) { if ($shown -ge 15) { break }; Write-Log ('  - ' + $u.Title); $shown++ }
                if ($n -gt 15) { Write-Log ('  ... and {0} more' -f ($n - 15)) }
            }
        } catch {
            Write-Log ('The check did not finish: {0}' -f $_.Exception.Message) 'WARN'
            Write-Log 'If updates are blocked on this PC, run "Update: back to normal" first.'
        }
        try { Start-Process 'ms-settings:windowsupdate' -ErrorAction Stop } catch { }
    }

    'Restore' {
        $removed = 0
        foreach ($n in @('TargetReleaseVersion', 'TargetReleaseVersionInfo', 'ProductVersion', 'ExcludeWUDriversInQualityUpdate', 'DeferFeatureUpdates', 'DeferFeatureUpdatesPeriodInDays', 'DeferQualityUpdates', 'DeferQualityUpdatesPeriodInDays')) { if (Remove-PolicyValue $WuPolicy $n) { $removed++ } }
        foreach ($n in @('NoAutoUpdate', 'AUOptions', 'NoAutoRebootWithLoggedOnUsers')) { if (Remove-PolicyValue $AuPolicy $n) { $removed++ } }
        Write-Log ('{0} policy value(s) removed.' -f $removed) 'OK'
        Reset-Services
        $t = Set-UpdateTasks $true
        Write-Log ('{0} update scheduled task(s) switched back on.' -f $t)
        foreach ($s in @('wuauserv', 'UsoSvc')) { try { Start-Service -Name $s -ErrorAction SilentlyContinue } catch { } }
        try { if (Test-Path -LiteralPath $Marker) { Remove-Item -LiteralPath $Marker -Recurse -Force -ErrorAction SilentlyContinue } } catch { }
        Write-Log 'Windows Update is back to its defaults.' 'OK'
        Show-Status
    }
}
