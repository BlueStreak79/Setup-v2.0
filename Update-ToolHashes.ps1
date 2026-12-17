#Requires -Version 5.1
<#
.SYNOPSIS
    Re-pins the SHA-256 of every file listed in tools.json (and extra.json).

.DESCRIPTION
    Run this on your own PC, in the folder that holds your repo files, after you change or replace
    any script or .exe. For each tool it finds the file with the same name next to this script,
    calculates its SHA-256 and writes it into the tool's "Sha256" field.
    The menu refuses to run a file whose hash no longer matches - that is the safety net,
    so a forgotten update shows up as a clear "HASH MISMATCH" instead of running a changed file.

    Understands both layouts: the new one ("Menus" -> "Tools") and the older one (one block per key).
    Skipped: "web" tools (they come from someone else's link and change over time), groups and menus.

.PARAMETER Folder
    Folder with the json files and the files they point to. Default: the folder of this script.

.PARAMETER CatalogFile
    Which list to update. Default: tools.json. Run it again with -CatalogFile extra.json for your own list.

.PARAMETER CheckOnly
    Only report what is out of date. Nothing is written.

.EXAMPLE
    .\Update-ToolHashes.ps1
    .\Update-ToolHashes.ps1 -CatalogFile extra.json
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
$script:changed = 0
$script:problems = 0

function Update-OneTool {
    # Checks one tool block and pins its hash.
    param($Tool, [string]$Label)
    if ($Tool -isnot [pscustomobject]) { return }
    $type = ([string]$Tool.Type).ToLower()
    if ($type -eq 'group' -or $type -eq 'menu' -or $type -eq 'web') { return }

    # Which file does this tool point to? (by its file name)
    $source = [string]@($Tool.Url)[0]
    if (-not $source) { $source = [string]$Tool.Path }
    if (-not $source) { return }
    $leaf = Split-Path -Leaf (($source -split '\?')[0])
    $file = Join-Path $Folder $leaf
    if (-not (Test-Path -LiteralPath $file)) {                      # files may live in sub-folders (scripts, apps ...)
        $found = Get-ChildItem -LiteralPath $Folder -Recurse -File -Filter $leaf -ErrorAction SilentlyContinue | Select-Object -First 1
        if ($found) { $file = $found.FullName }
    }

    if (-not (Test-Path -LiteralPath $file)) {
        Write-Host ('{0,-38} file not found: {1}' -f $Label, $leaf) -ForegroundColor Yellow
        $script:problems++
        return
    }

    $hash = (Get-FileHash -LiteralPath $file -Algorithm SHA256).Hash.ToLower()
    $old  = ([string]$Tool.Sha256).ToLower()
    if ($old -eq $hash) {
        Write-Host ('{0,-38} up to date' -f $Label) -ForegroundColor DarkGray
    } else {
        $what = 'pinned'
        if ($old) { $what = 'CHANGED' }
        Write-Host ('{0,-38} {1}  {2}' -f $Label, $what, $hash.Substring(0, 12)) -ForegroundColor Cyan
        Add-Member -InputObject $Tool -NotePropertyName Sha256 -NotePropertyValue $hash -Force
        $script:changed++
    }
}

# new layout: Menus -> Tools, and Tools at the top
foreach ($menu in @($catalog.Menus)) {
    foreach ($tool in @($menu.Tools)) { Update-OneTool $tool ('{0} / {1}' -f $menu.Name, $tool.Name) }
}
foreach ($tool in @($catalog.Tools)) { Update-OneTool $tool ([string]$tool.Name) }

# older layout: one block per key
foreach ($entry in $catalog.PSObject.Properties) {
    if ($entry.Name.StartsWith('_') -or @('Menus', 'Tools', 'OneClick') -contains $entry.Name) { continue }
    Update-OneTool $entry.Value ('[{0}] {1}' -f $entry.Name, $entry.Value.Name)
}

if ($script:changed -eq 0) {
    Write-Host "`nNothing to update." -ForegroundColor Green
} elseif ($CheckOnly) {
    Write-Host ("`n{0} item(s) out of date. Run again without -CheckOnly to update {1}." -f $script:changed, $CatalogFile) -ForegroundColor Yellow
} else {
    $json = $catalog | ConvertTo-Json -Depth 12
    [IO.File]::WriteAllText($catalogPath, $json + "`n", (New-Object Text.UTF8Encoding($false)))
    Write-Host ("`n{0} updated ({1} change(s)). Upload it together with the changed files." -f $CatalogFile, $script:changed) -ForegroundColor Green
}
if ($script:problems -gt 0) { Write-Host ("{0} tool(s) could not be checked - see above." -f $script:problems) -ForegroundColor Yellow }
