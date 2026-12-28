#Requires -Version 5.1
<#
.SYNOPSIS
    Adds or removes "Take Ownership" in the right-click menu of files and folders. Standalone.

.DESCRIPTION
    -Mode Add      adds "Take Ownership" to the right-click menu (files and folders)
    -Mode Remove   removes it again (only entries named "Take Ownership" are removed)
    -Mode Status   shows whether it is there (changes nothing)

    Clicking it asks Windows for administrator rights, makes the Administrators group the owner of the item
    (takeown) and gives that group full control (icacls). On a folder it does the same for everything inside.
    Do not use it on Windows, Program Files or other system folders: it can break updates and security.
#>
[CmdletBinding()]
param(
    [ValidateSet('Status', 'Add', 'Remove')]
    [string]$Mode = 'Status'
)

$ErrorActionPreference = 'Continue'
# The verb is called "runas" on purpose: Windows then asks for administrator rights by itself when it is clicked.
$Entries = @(
    @{ Key = '*\shell\runas';         Cmd = 'cmd.exe /c takeown /f "%1" && icacls "%1" /grant *S-1-5-32-544:F /c /l & pause' },
    @{ Key = 'Directory\shell\runas'; Cmd = 'cmd.exe /c takeown /f "%1" /r /d y && icacls "%1" /grant *S-1-5-32-544:F /t /c /l /q & pause' }
)
$Title = 'Take Ownership'
# Places where other "Take Ownership" .reg files usually put their entry. Remove clears these too (only an entry named "Take Ownership").
$Others = @('*\shell\TakeOwnership', 'Directory\shell\TakeOwnership', 'Folder\shell\TakeOwnership', 'Drive\shell\runas', 'Drive\shell\TakeOwnership',
            'dllfile\shell\runas', 'dllfile\shell\TakeOwnership', 'exefile\shell\TakeOwnership', 'AllFilesystemObjects\shell\TakeOwnership')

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

function Get-EntryTitle {
    # The text of the entry if it exists, otherwise $null. .NET is used because the key name contains a "*".
    param([string]$Key)
    try {
        $k = [Microsoft.Win32.Registry]::ClassesRoot.OpenSubKey($Key)
        if (-not $k) { return $null }
        $v = [string]$k.GetValue('')
        $k.Close()
        return $v
    } catch { return $null }
}

function Add-Entry {
    param($Entry)
    $existing = Get-EntryTitle $Entry.Key
    if ($null -ne $existing -and ($existing -replace '&', '') -ine $Title) {
        Write-Log ('"{0}" already holds another menu entry ("{1}"). It is left alone.' -f $Entry.Key, $existing) 'WARN'
        return $false
    }
    try {
        $k = [Microsoft.Win32.Registry]::ClassesRoot.CreateSubKey($Entry.Key)
        $k.SetValue('', $Title)
        $k.SetValue('HasLUAShield', '')
        $k.SetValue('NoWorkingDirectory', '')
        $k.SetValue('Position', 'Middle')
        $k.Close()
        $c = [Microsoft.Win32.Registry]::ClassesRoot.CreateSubKey($Entry.Key + '\command')
        $c.SetValue('', $Entry.Cmd)
        $c.SetValue('IsolatedCommand', $Entry.Cmd)
        $c.Close()
        return $true
    } catch { Write-Log ('Could not write {0}: {1}' -f $Entry.Key, $_.Exception.Message) 'ERROR'; return $false }
}

function Remove-Entry {
    param($Entry)
    $existing = Get-EntryTitle $Entry.Key
    if ($null -eq $existing) { return $false }
    if (($existing -replace '&', '') -ine $Title) { Write-Log ('"{0}" is a different menu entry ("{1}"). It is left alone.' -f $Entry.Key, $existing) 'WARN'; return $false }
    try { [Microsoft.Win32.Registry]::ClassesRoot.DeleteSubKeyTree($Entry.Key); return $true }
    catch { Write-Log ('Could not remove {0}: {1}' -f $Entry.Key, $_.Exception.Message) 'ERROR'; return $false }
}

function Show-Status {
    foreach ($o in $Others) { if ($null -ne (Get-EntryTitle $o) -and ((Get-EntryTitle $o) -replace '&', '') -ieq $Title) { Write-Log ('Another "Take Ownership" entry exists at {0} (Remove clears it)' -f $o) 'WARN' } }
    foreach ($e in $Entries) {
        $what = 'files'
        if ($e.Key -like 'Directory*') { $what = 'folders' }
        $t = Get-EntryTitle $e.Key
        if (($t -replace '&', '') -ieq $Title) { Write-Log ('Right-click menu for {0}: "Take Ownership" is there' -f $what) 'OK' }
        elseif ($null -ne $t) { Write-Log ('Right-click menu for {0}: another entry ("{1}") uses the place' -f $what, $t) 'WARN' }
        else { Write-Log ('Right-click menu for {0}: not added' -f $what) }
    }
}

if (-not (Test-IsAdmin)) { Write-Log 'This needs administrator rights. Start the setup as administrator and try again.' 'ERROR'; exit 1 }

switch ($Mode) {
    'Status' { Show-Status }
    'Add' {
        $n = 0
        foreach ($e in $Entries) { if (Add-Entry $e) { $n++ } }
        Write-Log ('"Take Ownership" added to {0} of 2 right-click menus (files, folders). On Windows 11 look under "Show more options".' -f $n) 'OK'
        Show-Status
    }
    'Remove' {
        $n = 0
        foreach ($e in $Entries) { if (Remove-Entry $e) { $n++ } }
        foreach ($o in $Others) { if (Remove-Entry @{ Key = $o }) { $n++; Write-Log ('Also removed the entry at {0}' -f $o) } }
        Write-Log ('"Take Ownership" removed from {0} right-click menu place(s).' -f $n) 'OK'
        Show-Status
    }
}
