#Requires -Version 5.1
<#
.SYNOPSIS
    Turns Microsoft Defender real-time protection off or on. Standalone.

.DESCRIPTION
    -Mode Status   shows what Defender is doing now (changes nothing)
    -Mode Off      turns real-time protection off
    -Mode On       turns real-time protection back on

    Needs administrator rights. If Windows Security's "Tamper Protection" is on, Windows refuses the change on purpose;
    this script then says so, opens the page where you can switch Tamper Protection off yourself, waits up to two minutes for you to do that,
    and then carries on by itself. It does not try to get around it.
    Turning protection off leaves the PC unprotected: turn it back on when you are done.
#>
[CmdletBinding()]
param(
    [ValidateSet('Status', 'Off', 'On')]
    [string]$Mode = 'Status'
)

$ErrorActionPreference = 'Continue'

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

function Get-DefenderState {
    try { return (Get-MpComputerStatus -ErrorAction Stop) } catch { return $null }
}

function Show-Status {
    $st = Get-DefenderState
    if (-not $st) {
        Write-Log 'Microsoft Defender cannot be read here (it may be removed, or another antivirus has taken over).' 'WARN'
        return $null
    }
    if ($st.RealTimeProtectionEnabled) { Write-Log 'Real-time protection: ON' 'OK' } else { Write-Log 'Real-time protection: OFF' 'WARN' }
    if ($st.IsTamperProtected) { Write-Log 'Tamper Protection: ON (Windows blocks changes made from scripts)' } else { Write-Log 'Tamper Protection: off' }
    if ($st.AntivirusEnabled) { Write-Log 'Defender antivirus: active' } else { Write-Log 'Defender antivirus: not the active antivirus (another one may be installed)' 'WARN' }
    try { Write-Log ('Signatures: {0}' -f $st.AntivirusSignatureLastUpdated.ToString('yyyy-MM-dd')) } catch { }
    return $st
}

function Set-Realtime {
    param([bool]$Disable)
    try { Set-MpPreference -DisableRealtimeMonitoring $Disable -ErrorAction Stop }
    catch { Write-Log ('Windows refused the change: {0}' -f $_.Exception.Message) 'WARN' }
    Start-Sleep -Seconds 2                                   # Defender takes a moment to apply it
    $st = Get-DefenderState
    if (-not $st) { return $false }
    return ([bool]$st.RealTimeProtectionEnabled -eq (-not $Disable))
}

if (-not (Test-IsAdmin)) { Write-Log 'This needs administrator rights. Start the setup as administrator and try again.' 'ERROR'; exit 1 }

switch ($Mode) {
    'Status' { [void](Show-Status) }

    'Off' {
        $st = Get-DefenderState
        if ($st -and $st.IsTamperProtected) {
            Write-Log 'Tamper Protection is on, so Windows will not let a script turn real-time protection off.' 'WARN'
            Write-Log 'Windows Security is opening: go to Virus and threat protection settings and switch Tamper Protection OFF. This waits up to 2 minutes and carries on as soon as you do.' 'WARN'
            try { Start-Process 'windowsdefender://threatsettings' } catch { }
            $waited = 0
            while ($waited -lt 120) {
                Start-Sleep -Seconds 2; $waited += 2
                $st = Get-DefenderState
                if (-not $st -or -not $st.IsTamperProtected) { break }
            }
            if ($st -and $st.IsTamperProtected) {
                Write-Log 'Tamper Protection is still on, so nothing was changed. Switch it off and run this again.' 'WARN'
                [void](Show-Status)
                break
            }
            Write-Log 'Tamper Protection is off now.' 'OK'
        }
        if (Set-Realtime $true) {
            Write-Log 'Real-time protection is now OFF. The PC is not protected until you turn it on again.' 'WARN'
        } else {
            Write-Log 'Real-time protection is still on. Another security setting or product may be controlling it.' 'WARN'
        }
        [void](Show-Status)
    }

    'On' {
        if (Set-Realtime $false) { Write-Log 'Real-time protection is ON again.' 'OK' }
        else { Write-Log 'Could not confirm that real-time protection is on. Open Windows Security and check.' 'WARN' }
        [void](Show-Status)
    }
}
