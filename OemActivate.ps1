#Requires -Version 5.1
<#
.SYNOPSIS
    Activates Windows with the OEM product key stored in this PC's BIOS/UEFI (Windows 10 and 11).

.DESCRIPTION
    Many branded PCs and laptops ship with a Windows key embedded in the firmware. This script:
      1. checks whether Windows is already activated - if so, it stops;
      2. reads the key from the firmware (the "MSDM" table) through Windows' own licensing service;
      3. installs that key and activates through Microsoft's activation servers;
      4. shows a pop-up with the result.
    If the firmware holds no key, a pop-up says NO OEM KEY FOUND so you can activate manually.
    Nothing here bypasses licensing: it only uses the key that came with the machine.
    Needs administrator rights and an internet connection.
#>
[CmdletBinding()]
param()

$title = 'OEM Windows activation'

function Show-Popup {
    # Pop-up that closes by itself after $Seconds (0 = stays until clicked). Icons: 64 info, 48 warning, 16 error.
    param([string]$Message, [int]$Icon = 64, [int]$Seconds = 0)
    try { [void](New-Object -ComObject WScript.Shell).Popup($Message, $Seconds, $title, (0 + $Icon + 4096)) }   # 4096 = on top
    catch { Write-Host $Message }
}

function Test-IsAdmin {
    $id = [Security.Principal.WindowsIdentity]::GetCurrent()
    return (New-Object Security.Principal.WindowsPrincipal $id).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
}

function Get-WindowsLicense {
    # The licence record of the installed Windows (the one that has a key part attached).
    $filter = "ApplicationId='55c92734-d682-4d71-983e-d6ec3f16059f' AND PartialProductKey IS NOT NULL"
    return (Get-CimInstance -ClassName SoftwareLicensingProduct -Filter $filter -ErrorAction Stop | Select-Object -First 1)
}

function Get-StatusText {
    param($License)
    if ($null -eq $License) { return 'unknown' }
    switch ([int]$License.LicenseStatus) {
        0 { return 'unlicensed' }
        1 { return 'activated' }
        2 { return 'initial grace period' }
        3 { return 'additional grace period' }
        4 { return 'non-genuine grace period' }
        5 { return 'notification mode' }
        6 { return 'extended grace period' }
        default { return 'unknown' }
    }
}

try {
    if (-not (Test-IsAdmin)) {
        Show-Popup 'Run this tool as administrator.' 48
        exit 1
    }

    # 1. Already activated? Then there is nothing to do.
    $license = Get-WindowsLicense
    if ($license -and [int]$license.LicenseStatus -eq 1) {
        Show-Popup ("Windows is already activated.`n`n" + $license.Name) 64 8
        exit 0
    }

    # 2. Read the key from the firmware.
    $service = Get-CimInstance -ClassName SoftwareLicensingService -ErrorAction Stop
    $key = [string]$service.OA3xOriginalProductKey
    $key = $key.Trim().ToUpper()
    if ($key -notmatch '^[A-Z0-9]{5}(-[A-Z0-9]{5}){4}$') {
        Show-Popup ("NO OEM KEY FOUND`n`nThis PC's BIOS does not contain a Windows key.`nActivate Windows manually.") 48 0
        exit 2
    }
    $shown = 'XXXXX-XXXXX-XXXXX-XXXXX-' + $key.Substring($key.Length - 5)

    # 3. Install the key, then activate online.
    try {
        [void](Invoke-CimMethod -InputObject $service -MethodName InstallProductKey -Arguments @{ ProductKey = $key } -ErrorAction Stop)
        [void](Invoke-CimMethod -InputObject $service -MethodName RefreshLicenseStatus -ErrorAction Stop)
    } catch {
        Show-Popup ("An OEM key was found ($shown) but Windows did not accept it.`n`n" + $_.Exception.Message + "`n`nThe key may belong to a different Windows edition than the one installed. Activate manually.") 16 0
        exit 3
    }

    $license = Get-WindowsLicense
    try {
        [void](Invoke-CimMethod -InputObject $license -MethodName Activate -ErrorAction Stop)
    } catch {
        Show-Popup ("OEM key installed ($shown) but online activation failed.`n`n" + $_.Exception.Message + "`n`nCheck the internet connection and try again, or activate manually.") 48 0
        exit 4
    }

    # 4. Report the real result.
    $license = Get-WindowsLicense
    if ($license -and [int]$license.LicenseStatus -eq 1) {
        Show-Popup ("Windows activated with the OEM key from the BIOS.`n`nKey: $shown`n" + $license.Name) 64 10
        exit 0
    }
    Show-Popup ("OEM key installed ($shown) but Windows reports: " + (Get-StatusText $license) + ".`nActivate manually.") 48 0
    exit 5
}
catch {
    Show-Popup ("OEM activation could not run:`n`n" + $_.Exception.Message) 16 0
    exit 9
}
