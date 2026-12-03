#Requires -Version 5.1
<#
.SYNOPSIS
    Re-pins the SHA-256 of every file listed in tools.json.

.DESCRIPTION
    Run this on your own PC, in the folder that holds your repo files, after you change or replace
    any script or .exe. For each tool in tools.json it finds the file with the same name next to
    this script, calculates its SHA-256 and writes it into the entry's "Sha256" field.
    The dashboard refuses to run a file whose hash no longer matches - that is the safety net,
    so a forgotten update shows up as a clear "HASH MISMATCH" instead of running a changed file.

    Skipped: "web" tools (they come from someone else's link and change over time) and groups.

.PARAMETER Folder
    Folder with tools.json and the files it points to. Default: the folder of this script.

.PARAMETER CheckOnly
    Only report what is out of date. Nothing is written.

.EXAMPLE
    .\Update-ToolHashes.ps1
    .\Update-ToolHashes.ps1 -CheckOnly
#>
[CmdletBinding()]
param(
    [string]$Folder = $PSScriptRoot,
    [string]$CatalogFile = 'tools.json',
    [switch]$CheckOnly
)

if (-not $Folder) { $Folder = (Get-Location).Path }
$catalogPath = Join-Path $Folder $CatalogFile
if (-not (Test-Path -LiteralPath $catalogPath)) {
    Write-Host "Cannot find $catalogPath" -ForegroundColor Red
    exit 1
}

$catalog = Get-Content -LiteralPath $catalogPath -Raw -Encoding UTF8 | ConvertFrom-Json
$changed = 0
$problems = 0

foreach ($entry in $catalog.PSObject.Properties) {
    if ($entry.Name.StartsWith('_')) { continue }                 # comment keys
    $tool = $entry.Value
    if ($tool -isnot [pscustomobject]) { continue }

    $type = ([string]$tool.Type).ToLower()
    if ($type -eq 'group' -or $type -eq 'menu' -or $type -eq 'web') { continue }

    # Work out which file this entry points to (by its file name).
    $source = [string]@($tool.Url)[0]
    if (-not $source) { $source = [string]$tool.Path }
    $leaf = Split-Path -Leaf (($source -split '\?')[0])
    $file = Join-Path $Folder $leaf

    $label = '[{0}] {1}' -f $entry.Name, $tool.Name
    if (-not (Test-Path -LiteralPath $file)) {
        Write-Host ('{0,-34} file not found: {1}' -f $label, $leaf) -ForegroundColor Yellow
        $problems++
        continue
    }

    $hash = (Get-FileHash -LiteralPath $file -Algorithm SHA256).Hash.ToLower()
    $old  = ([string]$tool.Sha256).ToLower()

    if ($old -eq $hash) {
        Write-Host ('{0,-34} up to date' -f $label) -ForegroundColor DarkGray
    } else {
        $what = 'pinned'
        if ($old) { $what = 'CHANGED' }
        Write-Host ('{0,-34} {1}  {2}' -f $label, $what, $hash.Substring(0, 12)) -ForegroundColor Cyan
        Add-Member -InputObject $tool -NotePropertyName Sha256 -NotePropertyValue $hash -Force
        $changed++
    }
}

if ($changed -eq 0) {
    Write-Host "`nNothing to update." -ForegroundColor Green
} elseif ($CheckOnly) {
    Write-Host ("`n{0} entr{1} out of date. Run again without -CheckOnly to update tools.json." -f $changed, $(if ($changed -eq 1) { 'y is' } else { 'ies are' })) -ForegroundColor Yellow
} else {
    $json = $catalog | ConvertTo-Json -Depth 10
    [IO.File]::WriteAllText($catalogPath, $json + "`n", (New-Object Text.UTF8Encoding($false)))
    Write-Host ("`ntools.json updated ({0}). Upload it together with the changed files." -f $changed) -ForegroundColor Green
}
if ($problems -gt 0) { Write-Host "$problems entr(y/ies) could not be checked - see above." -ForegroundColor Yellow }
