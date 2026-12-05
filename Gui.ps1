<#
.SYNOPSIS
    The window version of Blue's Setup menu. Loaded by Run.ps1 - it is not run on its own.

.DESCRIPTION
    Left side : the one-click button, the categories (sub-menus) and quick actions.
    Right side: the tools of the chosen category as numbered cards (click one, or press its number).
    Title bar : this PC's details (Copy serial / Copy all), a Theme drop-down (25 themes), Reload and a Text menu switch.
    Bottom    : an activity log, and a terminal (a hidden administrator PowerShell you can type commands into).

    Tools run in a separate hidden PowerShell process, so the window never freezes while something downloads or installs.
    It uses the same engine as the text menu (Invoke-ToolByKey in Run.ps1), so downloads, hash checks,
    mirrors and groups behave exactly the same. If anything stops the window from opening, Run.ps1
    simply shows the text menu instead.
#>

# ============================================================================
# 1. COLOURS AND THEMES
# ============================================================================
function script:ConvertTo-GuiColor {
    param([string]$Hex)
    return [Windows.Media.Color][Windows.Media.ColorConverter]::ConvertFromString($Hex)
}

function script:New-GuiGradient {
    param([string]$From, [string]$To)
    $brush = [Windows.Media.LinearGradientBrush]::new()
    $brush.StartPoint = [Windows.Point]::new(0, 0)
    $brush.EndPoint   = [Windows.Point]::new(1, 0)
    [void]$brush.GradientStops.Add([Windows.Media.GradientStop]::new((ConvertTo-GuiColor $From), 0.0))
    [void]$brush.GradientStops.Add([Windows.Media.GradientStop]::new((ConvertTo-GuiColor $To), 1.0))
    return $brush
}

function script:Get-GuiThemeColors {
    # The theme's colours from config.json, with the built-in theme filling any gaps.
    param([string]$Name)
    $theme = $null
    if ($script:Config.Themes) {
        $prop = $script:Config.Themes.PSObject.Properties[$Name]
        if ($prop) { $theme = $prop.Value }
    }
    $pick = @{}
    foreach ($role in @('GradientFrom', 'GradientTo', 'Accent', 'Group', 'Text', 'Dim', 'Good', 'Warn', 'Bad', 'Border')) {
        $fallback = [string](Get-Prop $script:BuiltInTheme $role '#FFFFFF')
        $hex = [string](Get-Prop $theme $role $fallback)
        if ($hex -notmatch '^#[0-9A-Fa-f]{6}$') { $hex = $fallback }
        $pick[$role] = $hex
    }
    return $pick
}

function script:Set-GuiTheme {
    # Re-colours the whole window. Every colour in the window is a named resource, so this is instant.
    param([string]$Name)
    $c = Get-GuiThemeColors $Name
    $rgb = ConvertTo-Rgb $c['Border']
    $tint = { param($share) ('#{0:X2}{1:X2}{2:X2}' -f [int]($rgb[0] * $share), [int]($rgb[1] * $share), [int]($rgb[2] * $share)) }

    $colors = [ordered]@{
        Bg = (& $tint 0.07); Panel = (& $tint 0.11); Card = (& $tint 0.17); CardHover = (& $tint 0.27)
        Accent = $c['Accent']; Group = $c['Group']; Text = $c['Text']; Dim = $c['Dim']
        Good = $c['Good']; Warn = $c['Warn']; Bad = $c['Bad']; Border = $c['Border']
    }
    # The window's colours are brushes in its resource list. Changing the Color of each existing brush
    # re-colours everything at once and never hands WPF a new object. (If a brush ever turns out to be
    # locked, a fresh one is put in its place instead.)
    foreach ($key in $colors.Keys) {
        $color = ConvertTo-GuiColor $colors[$key]
        $existing = $script:GuiWindow.Resources[$key]
        if ($existing -is [Windows.Media.SolidColorBrush] -and -not $existing.IsFrozen) { $existing.Color = $color }
        else { $script:GuiWindow.Resources[$key] = [Windows.Media.SolidColorBrush]::new($color) }
    }
    $fromColor = ConvertTo-GuiColor $c['GradientFrom']
    $toColor   = ConvertTo-GuiColor $c['GradientTo']
    $grad = $script:GuiWindow.Resources['Grad']
    if ($grad -is [Windows.Media.LinearGradientBrush] -and -not $grad.IsFrozen -and $grad.GradientStops.Count -ge 2) {
        $grad.GradientStops[0].Color = $fromColor
        $grad.GradientStops[1].Color = $toColor
    } else {
        $script:GuiWindow.Resources['Grad'] = New-GuiGradient $c['GradientFrom'] $c['GradientTo']
    }

    $script:GuiThemeName = $Name
    $themeNames = @()
    if ($script:Config.Themes) { $themeNames = @($script:Config.Themes.PSObject.Properties | ForEach-Object { $_.Name }) }
    $themeNumber = [Array]::IndexOf($themeNames, $Name) + 1
    $script:GuiWindow.FindName('ThemeBtn').Content = ('Theme {0}: {1}  v' -f $themeNumber, $Name)
    foreach ($themeName in @($script:GuiThemeItems.Keys)) {                 # mark the current one in the drop-down
        $role = 'Card'
        if ($themeName -eq $Name) { $role = 'CardHover' }
        $script:GuiThemeItems[$themeName].SetResourceReference([Windows.Controls.Control]::BackgroundProperty, $role)
    }
}

function script:Build-GuiThemeList {
    # One row per theme in config.json (colour swatch + name) inside the Theme drop-down.
    $list = $script:GuiWindow.FindName('ThemeList')
    $list.Children.Clear()
    $script:GuiThemeItems = @{}
    if (-not $script:Config.Themes) { return }
    $themeNumber = 0
    foreach ($prop in $script:Config.Themes.PSObject.Properties) {
        $themeNumber++
        $colors = Get-GuiThemeColors $prop.Name
        $item = New-Object Windows.Controls.Button
        $item.Style = $script:GuiWindow.FindResource('NavBtn')
        $item.Padding = New-Object Windows.Thickness 10, 7, 10, 7
        $item.Margin = New-Object Windows.Thickness 0, 0, 0, 3
        $item.HorizontalContentAlignment = 'Left'
        $item.Tag = $prop.Name

        $row = New-Object Windows.Controls.StackPanel
        $row.Orientation = 'Horizontal'
        $swatch = New-Object Windows.Controls.Border
        $swatch.Width = 46; $swatch.Height = 16
        $swatch.CornerRadius = New-Object Windows.CornerRadius 5
        $swatch.Margin = New-Object Windows.Thickness 0, 0, 12, 0
        $swatch.Background = New-GuiGradient $colors['GradientFrom'] $colors['GradientTo']
        $label = New-Object Windows.Controls.TextBlock
        $label.Text = ('{0,2}   {1}' -f $themeNumber, $prop.Name)
        $label.FontFamily = [Windows.Media.FontFamily]::new('Consolas')
        $label.VerticalAlignment = 'Center'
        $label.SetResourceReference([Windows.Controls.TextBlock]::ForegroundProperty, 'Text')
        [void]$row.Children.Add($swatch)
        [void]$row.Children.Add($label)
        $item.Content = $row

        $item.Add_Click({
            param($sender, $e)
            $script:GuiWindow.FindName('ThemePopup').IsOpen = $false
            Set-GuiTheme ([string]$sender.Tag)
        })
        [void]$list.Children.Add($item)
        $script:GuiThemeItems[[string]$prop.Name] = $item
    }
}

# ============================================================================
# 2. RUNNING TOOLS IN A SEPARATE PROCESS
#    Every click starts a hidden PowerShell process that runs the tool with the same engine as the text
#    menu and writes its progress to a small text file. The window only reads that file, so nothing a
#    tool does (downloads, installers, waiting for a click) can ever freeze the window.
# ============================================================================
# Reading this PC's details (model, serial, CPU ...). Kept in step with SystemInfo.ps1; it runs inside the worker
# so the title bar never depends on a download.
$script:GuiSysInfoCode = @'
function Get-CimSafe {
    param([string]$Class)
    try { return @(Get-CimInstance -ClassName $Class -ErrorAction Stop) } catch { return @() }
}

function Join-Text {
    # Joins the non-empty parts: Join-Text @('Dell', '', 'XPS 13') -> "Dell XPS 13"
    param([object[]]$Parts, [string]$Separator = ' ')
    $clean = @($Parts | Where-Object { $_ -and ([string]$_).Trim() } | ForEach-Object { ([string]$_).Trim() })
    return ($clean -join $Separator)
}

function Get-OrNA {
    param($Text)
    if ($null -eq $Text -or [string]::IsNullOrWhiteSpace([string]$Text)) { return 'N/A' }
    return ([string]$Text).Trim()
}

function Format-Size {
    # Decimal GB/TB, the way drives are sold (512 GB, 1 TB).
    param([double]$Bytes)
    $gb = [math]::Round($Bytes / 1e9)
    if ($gb -ge 1000) { return ('{0} TB' -f [math]::Round($gb / 1000, 2)) }
    return ('{0} GB' -f $gb)
}

function Get-StorageText {
    $lines = @()
    foreach ($d in (Get-CimSafe Win32_DiskDrive)) {
        if ([string]$d.InterfaceType -eq 'USB') { continue }                 # internal drives only
        $kind = ''
        $id = ([string]$d.Model + ' ' + [string]$d.PNPDeviceID)
        if ($id -match 'NVMe') { $kind = 'NVMe' }
        if ($id -match 'SSD') { $kind = Join-Text @($kind, 'SSD') }
        $lines += ('{0}  ({1})' -f (Get-OrNA $d.Model), (Join-Text @($kind, (Format-Size $d.Size)) ', '))
    }
    return (Get-OrNA ($lines -join "`n"))
}

function Get-MemoryText {
    param($ComputerSystem)
    $ramTypes = @{ 20 = 'DDR'; 21 = 'DDR2'; 24 = 'DDR3'; 26 = 'DDR4'; 34 = 'DDR5'; 29 = 'LPDDR3'; 30 = 'LPDDR4'; 35 = 'LPDDR5' }
    $total = ''
    if ($ComputerSystem) { $total = ('{0} GB' -f [math]::Round($ComputerSystem.TotalPhysicalMemory / 1GB)) }

    $modules = @(Get-CimSafe Win32_PhysicalMemory)
    if ($modules.Count -eq 0) { return (Get-OrNA $total) }

    $sizes = ($modules | ForEach-Object { '{0} GB' -f [math]::Round($_.Capacity / 1GB) }) -join ' + '
    $type  = $ramTypes[[int]$modules[0].SMBIOSMemoryType]
    $speed = $modules[0].ConfiguredClockSpeed
    if (-not $speed) { $speed = $modules[0].Speed }
    $speedText = ''
    if ($speed) { $speedText = ('{0} MHz' -f $speed) }

    $detail = Join-Text @($sizes, (Join-Text @($type, $speedText))) ', '
    return ('{0}  ({1})' -f $total, $detail)
}

function Get-SystemRows {
    # Returns the list of Label/Value pairs the window shows.
    $cs   = Get-CimSafe Win32_ComputerSystem | Select-Object -First 1
    $bios = Get-CimSafe Win32_BIOS           | Select-Object -First 1
    $bb   = Get-CimSafe Win32_BaseBoard      | Select-Object -First 1
    $os   = Get-CimSafe Win32_OperatingSystem | Select-Object -First 1
    $cpus = @(Get-CimSafe Win32_Processor)
    $gpus = @(Get-CimSafe Win32_VideoController)

    # Processor, with core / thread counts.
    $cpuText = ''
    if ($cpus.Count -gt 0) {
        $cores   = ($cpus | Measure-Object -Property NumberOfCores -Sum).Sum
        $threads = ($cpus | Measure-Object -Property NumberOfLogicalProcessors -Sum).Sum
        $cpuText = (($cpus[0].Name) -replace '\s+', ' ').Trim()
        if ($cores -and $threads) { $cpuText += ('  ({0} cores / {1} threads)' -f $cores, $threads) }
    }

    # BIOS version and date.
    $biosDate = ''
    if ($bios -and $bios.ReleaseDate) { $biosDate = '(' + $bios.ReleaseDate.ToString('yyyy-MM-dd') + ')' }

    # Windows. Some Windows 11 builds still report "Windows 10" in the caption, so go by the build number.
    $caption = ''; $versionText = ''; $installed = ''
    if ($os) {
        $caption = [string]$os.Caption
        if ([int]$os.BuildNumber -ge 22000) { $caption = $caption -replace 'Windows 10', 'Windows 11' }
        $display = ''; $ubr = ''
        try {
            $cv = Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion' -ErrorAction Stop
            $display = [string]$cv.DisplayVersion
            $ubr = [string]$cv.UBR
        } catch { }
        $build = [string]$os.BuildNumber
        if ($ubr) { $build += '.' + $ubr }
        $versionText = Join-Text @($display, ('(build {0})' -f $build), [string]$os.OSArchitecture) ', '
        $versionText = $versionText -replace ', \(build', '  (build'
        if ($os.InstallDate) { $installed = $os.InstallDate.ToString('yyyy-MM-dd') }
    }

    $rows = New-Object Collections.Generic.List[object]
    $add = {
        param($Label, $Value)
        $rows.Add([pscustomobject]@{ Label = $Label; Value = (Get-OrNA $Value) })
    }
    & $add 'Computer name' $env:COMPUTERNAME
    & $add 'Model'         (Join-Text @($cs.Manufacturer, $cs.Model))
    & $add 'Serial number' $bios.SerialNumber
    & $add 'BIOS'          (Join-Text @($bios.SMBIOSBIOSVersion, $biosDate))
    & $add 'Motherboard'   (Join-Text @($bb.Manufacturer, $bb.Product))
    & $add 'Processor'     $cpuText
    & $add 'Memory'        (Get-MemoryText $cs)
    & $add 'Storage'       (Get-StorageText)
    & $add 'Graphics'      (($gpus | ForEach-Object { $_.Name }) -join "`n")
    & $add 'Windows'       $caption
    & $add 'Version'       $versionText
    & $add 'Installed'     $installed
    return $rows
}
'@

function script:New-GuiWorker {
    # Writes worker.ps1 (the engine functions + the loaded settings) into the temp folder. Returns its path.
    $engine = @('Write-Log', 'Get-Prop', 'Expand-Vars', 'Add-CacheBuster', 'Test-PermanentFailure', 'Get-ToolType', 'Get-ToolDest',
                'Start-Prefetch', 'Confirm-FileHash', 'Get-ToolFile', 'New-RunnerScript', 'Invoke-ToolByKey', 'Write-Status')
    $functions = New-Object Text.StringBuilder
    foreach ($name in $engine) {
        $cmd = Get-Command -Name $name -CommandType Function -ErrorAction Stop
        [void]$functions.AppendLine('function ' + $name + ' {')
        [void]$functions.AppendLine($cmd.Definition)
        [void]$functions.AppendLine('}')
        [void]$functions.AppendLine('')
    }

    # the loaded settings and tool list, handed to the worker as a file
    $statePath = Join-Path $script:WorkDir 'state.xml'
    $state = [pscustomobject]@{
        Config = $script:Config; Vars = $script:Vars; Catalog = $script:Catalog
        WorkDir = $script:WorkDir; LogFile = $script:LogFile; CacheDir = $script:CacheDir
    }
    Export-Clixml -InputObject $state -LiteralPath $statePath -Depth 10

    $template = @'
param([string]$Key, [string]$StatusFile, [string]$ExtraArgs = '')
$ProgressPreference = 'SilentlyContinue'
try { [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12 } catch { }
$env:BLUESETUP_STATUS = $StatusFile        # tools started from here copy their output into this file

@@FUNCTIONS@@
@@SYSINFO@@
$state = Import-Clixml -LiteralPath '@@STATE@@'
$script:Config   = $state.Config
$script:Vars     = $state.Vars
$script:Catalog  = $state.Catalog
$script:WorkDir  = $state.WorkDir
$script:LogFile  = $state.LogFile
$script:CacheDir = $state.CacheDir

# Write-Status looks for $script:GuiQueue: here it appends every line to the status file the window reads.
$statusPath = $StatusFile
$sink = {
    param($item)
    try { Add-Content -LiteralPath $statusPath -Value ('{0}|{1}' -f $item.Kind, $item.Message) -Encoding UTF8 } catch { }
}.GetNewClosure()
$script:GuiQueue = New-Object psobject
Add-Member -InputObject $script:GuiQueue -MemberType ScriptMethod -Name Enqueue -Value $sink

try {
    if ($Key -eq 'SELFTEST') {
        $script:GuiQueue.Enqueue([pscustomobject]@{ Kind = 'Dim'; Message = ('Ready - {0} tools loaded.' -f @($script:Catalog.Keys).Count) })
    }
    elseif ($Key -eq 'SYSINFO') {
        # ExtraArgs = the JSON file to write
        $script:GuiQueue.Enqueue([pscustomobject]@{ Kind = 'Dim'; Message = 'Reading this PC''s details...' })
        $rows = @(Get-SystemRows)
        [IO.File]::WriteAllText($ExtraArgs, (ConvertTo-Json -InputObject $rows -Depth 3), (New-Object Text.UTF8Encoding($false)))
        $script:GuiQueue.Enqueue([pscustomobject]@{ Kind = 'Dim'; Message = ('PC details read ({0} items).' -f $rows.Count) })
    }
    elseif ($Key -eq 'SELECTION') {
        # ExtraArgs = "<group key>|<ticked keys, comma separated>": run the group's own steps, but only the ticked tools.
        # Ticked tools that are not in the group's steps start together in one extra last step.
        $parts = $ExtraArgs -split '\|', 2
        $groupKey = $parts[0].Trim().ToUpper()
        $picked = @($parts[1] -split ',' | ForEach-Object { $_.Trim().ToUpper() } | Where-Object { $_ })
        $steps = New-Object System.Collections.ArrayList
        $used = @{}
        foreach ($stage in @($script:Catalog[$groupKey].Items)) {
            $keep = @(@($stage) | ForEach-Object { ([string]$_).Trim().ToUpper() } | Where-Object { $picked -contains $_ })
            if ($keep.Count -gt 0) { [void]$steps.Add($keep); foreach ($k in $keep) { $used[$k] = $true } }
        }
        $more = @($picked | Where-Object { -not $used.ContainsKey($_) })
        if ($more.Count -gt 0) { [void]$steps.Add($more) }
        $script:Catalog['SEL'] = [pscustomobject]@{ Name = 'Selected tools'; Type = 'group'; Items = $steps.ToArray() }
        [void](Invoke-ToolByKey -Key 'SEL')
    }
    else {
        [void](Invoke-ToolByKey -Key $Key -ExtraArgs $ExtraArgs)
    }
} catch {
    $script:GuiQueue.Enqueue([pscustomobject]@{ Kind = 'Bad'; Message = ('Stopped: ' + $_.Exception.Message) })
}
'@
    $text = $template.Replace('@@FUNCTIONS@@', $functions.ToString()).Replace('@@SYSINFO@@', $script:GuiSysInfoCode).Replace('@@STATE@@', $statePath.Replace("'", "''"))
    $path = Join-Path $script:WorkDir 'worker.ps1'
    [IO.File]::WriteAllText($path, $text, (New-Object Text.UTF8Encoding($true)))
    return $path
}

function script:Start-GuiAction {
    # Starts a tool in its own hidden worker process. -Silent = a background lookup (no "running" indicator).
    param([string]$Key, [string]$ExtraArgs = '', [switch]$Silent, [string]$JsonPath = '')
    $statusFile = Join-Path $script:WorkDir ('status-{0}.log' -f [guid]::NewGuid().ToString('N').Substring(0, 8))
    $psExe = Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe'
    if (-not (Test-Path -LiteralPath $psExe)) { $psExe = 'powershell.exe' }
    $argText = '-NoProfile -ExecutionPolicy Bypass -File "{0}" -Key {1} -StatusFile "{2}"' -f $script:GuiWorker, $Key, $statusFile
    if ($ExtraArgs) { $argText += (' -ExtraArgs "{0}"' -f $ExtraArgs) }
    try {
        $process = Start-Process -FilePath $psExe -ArgumentList $argText -WindowStyle Hidden -PassThru -ErrorAction Stop
        try { $null = $process.Handle } catch { }
        $script:GuiJobs.Add(@{ Process = $process; Key = $Key; File = $statusFile; Read = 0; Silent = [bool]$Silent; Json = $JsonPath; Started = (Get-Date); Warned = $false })
    } catch {
        Add-GuiLogLine 'Bad' ('Could not start {0}: {1}' -f $Key, $_.Exception.Message)
    }
    Update-GuiBusy
}

function script:Update-GuiBusy {
    $bar = $script:GuiWindow.FindName('BusyBar')
    $label = $script:GuiWindow.FindName('ActivityLabel')
    $running = @($script:GuiJobs | Where-Object { -not $_.Silent }).Count
    if ($running -gt 0) {
        $bar.Visibility = 'Visible'
        $label.Text = ('ACTIVITY  -  {0} running' -f $running)
    } else {
        $bar.Visibility = 'Hidden'
        $label.Text = 'ACTIVITY'
    }
}

function script:Add-GuiLogLine {
    # One line in the live activity panel. Kind: Info, Good, Warn, Bad, Dim (details) or Out (output of a tool).
    param([string]$Kind, [string]$Message)
    $role = 'Text'
    switch ($Kind) {
        'Good' { $tag = '[ ok ]'; $role = 'Good' }
        'Warn' { $tag = '[ !! ]'; $role = 'Warn' }
        'Bad'  { $tag = '[ xx ]'; $role = 'Bad' }
        'Dim'  { $tag = '[ .. ]'; $role = 'Dim' }
        'Out'  { $tag = '   |  '; $role = 'Dim' }
        default { $tag = '[ .. ]' }
    }
    if ($Kind -eq 'Out') { $display = '         {0}{1}' -f $tag, $Message }
    else { $display = '{0}  {1}  {2}' -f (Get-Date -Format 'HH:mm:ss'), $tag, $Message }

    $line = New-Object Windows.Controls.TextBlock
    $line.Text = $display
    $line.TextWrapping = 'Wrap'
    $line.FontFamily = [Windows.Media.FontFamily]::new('Consolas')
    $line.FontSize = 12
    $line.SetResourceReference([Windows.Controls.TextBlock]::ForegroundProperty, $role)
    $log = $script:GuiWindow.FindName('LogPanel')
    [void]$log.Children.Add($line)
    while ($log.Children.Count -gt 600) { $log.Children.RemoveAt(0) }
    $script:GuiWindow.FindName('LogScroll').ScrollToEnd()
}

function script:Read-GuiJobOutput {
    # Shows the lines a worker has added to its status file since the last look.
    param($Job)
    if (-not (Test-Path -LiteralPath $Job.File)) { return }
    $text = ''
    try {
        $stream = [IO.File]::Open($Job.File, [IO.FileMode]::Open, [IO.FileAccess]::Read, [IO.FileShare]::ReadWrite)
        $reader = New-Object IO.StreamReader($stream, [Text.Encoding]::UTF8)
        $text = $reader.ReadToEnd()
        $reader.Dispose()
        $stream.Dispose()
    } catch { return }
    $lines = @($text -split "`r?`n" | Where-Object { $_ -ne '' })
    for ($i = $Job.Read; $i -lt $lines.Count; $i++) {
        $split = $lines[$i].IndexOf('|')
        if ($split -lt 1) { continue }
        Add-GuiLogLine $lines[$i].Substring(0, $split) $lines[$i].Substring($split + 1)
    }
    $Job.Read = $lines.Count
}

function script:Update-GuiActivity {
    # Runs every 200 ms: shows new messages from the tools and tidies up finished ones.
    try {
        foreach ($job in @($script:GuiJobs)) {
            Read-GuiJobOutput $job
            $finished = $true
            try { $finished = $job.Process.HasExited } catch { }
            if ($finished) {
                Read-GuiJobOutput $job                      # the last lines written just before it ended
                [void]$script:GuiJobs.Remove($job)
                Remove-Item -LiteralPath $job.File -Force -ErrorAction SilentlyContinue
                if ($job.Key -eq 'SYSINFO' -and $job.Json) {
                    try { Import-GuiSysInfo $job.Json } catch { Add-GuiLogLine 'Bad' ('System information: ' + $_.Exception.Message); Show-GuiInfoNote 'System information could not be shown.' }
                }
            }
            elseif ($job.Key -eq 'SYSINFO' -and -not $job.Warned -and ((Get-Date) - $job.Started).TotalSeconds -gt 45) {
                $job.Warned = $true
                Add-GuiLogLine 'Warn' 'Reading the PC details is taking longer than usual (a slow disk or Windows management service)...'
            }
        }
        Update-GuiBusy
        Update-GuiTerminal
        Update-GuiReload
    } catch { Write-Log ('Window refresh error: ' + $_.Exception.Message) 'WARN' }
}

# ============================================================================
# 3. PAGES AND CARDS
# ============================================================================
function script:New-GuiCard {
    param([string]$Key, [int]$Number)
    $tool = $script:Catalog[$Key]
    $kind = Get-ToolType $tool

    $card = New-Object Windows.Controls.Button
    $card.Style  = $script:GuiWindow.FindResource('CardBtn')
    $card.Width  = 268
    $card.Margin = New-Object Windows.Thickness 0, 0, 12, 12
    $card.Tag    = $Key

    $dock = New-Object Windows.Controls.DockPanel

    # numbered badge
    $badge = New-Object Windows.Controls.Border
    $badge.Width = 32; $badge.Height = 32
    $badge.CornerRadius = New-Object Windows.CornerRadius 9
    $badge.Margin = New-Object Windows.Thickness 0, 0, 12, 0
    $badge.VerticalAlignment = 'Center'
    $badge.SetResourceReference([Windows.Controls.Border]::BackgroundProperty, 'Accent')
    $num = New-Object Windows.Controls.TextBlock
    $num.Text = [string]$Number
    $num.FontWeight = [Windows.FontWeights]::Bold
    $num.HorizontalAlignment = 'Center'
    $num.VerticalAlignment = 'Center'
    $num.SetResourceReference([Windows.Controls.TextBlock]::ForegroundProperty, 'Bg')
    $badge.Child = $num
    [Windows.Controls.DockPanel]::SetDock($badge, 'Left')
    [void]$dock.Children.Add($badge)

    # sub-menus get an arrow on the right
    if ($kind -eq 'menu') {
        $arrow = New-Object Windows.Controls.TextBlock
        $arrow.Text = '>'
        $arrow.FontSize = 18
        $arrow.VerticalAlignment = 'Center'
        $arrow.SetResourceReference([Windows.Controls.TextBlock]::ForegroundProperty, 'Accent')
        [Windows.Controls.DockPanel]::SetDock($arrow, 'Right')
        [void]$dock.Children.Add($arrow)
    }

    # name + description
    $stack = New-Object Windows.Controls.StackPanel
    $name = New-Object Windows.Controls.TextBlock
    $name.Text = [string]$tool.Name
    $name.FontWeight = [Windows.FontWeights]::SemiBold
    $name.TextTrimming = 'CharacterEllipsis'
    $name.SetResourceReference([Windows.Controls.TextBlock]::ForegroundProperty, 'Text')
    [void]$stack.Children.Add($name)

    $desc = New-Object Windows.Controls.TextBlock
    $desc.Text = [string](Get-Prop $tool 'Desc' '')
    $desc.FontSize = 12
    $desc.TextTrimming = 'CharacterEllipsis'
    $desc.SetResourceReference([Windows.Controls.TextBlock]::ForegroundProperty, 'Dim')
    [void]$stack.Children.Add($desc)
    [void]$dock.Children.Add($stack)

    # no pinned hash? a small * says so
    if ($script:Config.VerifyHashes -and @('group', 'menu') -notcontains $kind -and -not (Get-Prop $tool 'Sha256')) {
        $name.Text = $name.Text + '  *'
        $card.ToolTip = 'No hash pinned - runs without an integrity check'
    }

    $card.Content = $dock
    $card.Add_Click({ param($sender, $e) Invoke-GuiKey ([string]$sender.Tag) })
    return $card
}

function script:Show-GuiPage {
    param([string]$MenuKey = '')
    $w = $script:GuiWindow
    $page = $w.FindName('Page')
    $page.Children.Clear()
    $script:GuiMenuKey  = $MenuKey
    $script:GuiPageKeys = New-Object Collections.Generic.List[string]

    $title = 'Tools'
    if ($MenuKey) { $title = [string]$script:Catalog[$MenuKey].Name }
    $w.FindName('PageTitle').Text = $title
    if ($script:GuiStack.Count -gt 0) { $w.FindName('BackBtn').Visibility = 'Visible' } else { $w.FindName('BackBtn').Visibility = 'Collapsed' }

    $groups = Get-MenuLayout -MenuKey $MenuKey
    $number = 0
    foreach ($g in $groups.Keys) {
        if ($groups.Count -gt 1) {
            $head = New-Object Windows.Controls.TextBlock
            $head.Text = $g.ToUpper()
            $head.FontSize = 12
            $head.FontWeight = [Windows.FontWeights]::SemiBold
            $head.Margin = New-Object Windows.Thickness 2, 14, 0, 8
            $head.SetResourceReference([Windows.Controls.TextBlock]::ForegroundProperty, 'Group')
            [void]$page.Children.Add($head)
        }
        $wrap = New-Object Windows.Controls.WrapPanel
        foreach ($key in $groups[$g]) {
            $number++
            $script:GuiPageKeys.Add($key)
            [void]$wrap.Children.Add((New-GuiCard $key $number))
        }
        [void]$page.Children.Add($wrap)
    }

    # highlight the matching sidebar entry
    foreach ($navKey in $script:GuiNav.Keys) {
        $role = 'Card'
        if ($navKey -eq $script:GuiRoot) { $role = 'CardHover' }
        $script:GuiNav[$navKey].SetResourceReference([Windows.Controls.Control]::BackgroundProperty, $role)
    }
}

function script:Invoke-GuiKey {
    # A card was clicked (or its number pressed): open a sub-menu, or start the tool.
    param([string]$Key)
    $tool = $script:Catalog[$Key]
    if (-not $tool) { return }
    if ((Get-ToolType $tool) -eq 'menu') {
        $script:GuiStack.Push($script:GuiMenuKey)
        Show-GuiPage $Key
    } elseif (@(Get-Prop $tool 'Options' @()).Count -gt 0) {          # an entry with tick-boxes
        $script:GuiStack.Push($script:GuiMenuKey)
        Show-GuiOptions $Key
    } else {
        Start-GuiAction $Key
    }
}

function script:Invoke-GuiNav {
    # A sidebar entry was clicked.
    param([string]$Key)
    $tool = $script:Catalog[$Key]
    if (-not $tool) { return }
    if ((Get-ToolType $tool) -eq 'menu') {
        $script:GuiStack.Clear()
        $script:GuiRoot = $Key
        Show-GuiPage $Key
    } elseif (@(Get-Prop $tool 'Options' @()).Count -gt 0) {
        $script:GuiStack.Clear()
        $script:GuiStack.Push($script:GuiRoot)
        Show-GuiOptions $Key
    } else {
        Start-GuiAction $Key
    }
}

function script:Build-GuiSidebar {
    $side = $script:GuiWindow.FindName('Sidebar')
    $side.Children.Clear()
    $script:GuiNav = @{}

    $layout = Get-MenuLayout -MenuKey ''
    $all = @()
    foreach ($g in $layout.Keys) { $all += @($layout[$g]) }
    $groupKeys = @($all | Where-Object { (Get-ToolType $script:Catalog[$_]) -eq 'group' })
    $menuKeys  = @($all | Where-Object { (Get-ToolType $script:Catalog[$_]) -eq 'menu' })
    $otherKeys = @($all | Where-Object { @('group', 'menu') -notcontains (Get-ToolType $script:Catalog[$_]) })

    $newLabel = {
        param($text)
        $l = New-Object Windows.Controls.TextBlock
        $l.Text = $text
        $l.FontSize = 11
        $l.FontWeight = [Windows.FontWeights]::SemiBold
        $l.Margin = New-Object Windows.Thickness 4, 16, 0, 8
        $l.SetResourceReference([Windows.Controls.TextBlock]::ForegroundProperty, 'Dim')
        $l
    }
    $newButton = {
        param($key, $styleName)
        $b = New-Object Windows.Controls.Button
        $b.Style = $script:GuiWindow.FindResource($styleName)
        $b.Content = [string]$script:Catalog[$key].Name
        $b.Tag = $key
        $b.Margin = New-Object Windows.Thickness 0, 0, 0, 8
        $b.HorizontalContentAlignment = 'Left'
        $b.Add_Click({ param($sender, $e) Invoke-GuiNav ([string]$sender.Tag) })
        $b
    }

    foreach ($key in $groupKeys) {                                   # the one-click buttons
        $b = & $newButton $key 'PrimaryBtn'
        $b.SetResourceReference([Windows.Controls.Control]::BackgroundProperty, 'Grad')
        $b.ToolTip = [string](Get-Prop $script:Catalog[$key] 'Desc' '')
        [void]$side.Children.Add($b)
    }
    if ($menuKeys.Count -gt 0) {
        [void]$side.Children.Add((& $newLabel 'CATEGORIES'))
        foreach ($key in $menuKeys) {
            $b = & $newButton $key 'NavBtn'
            $script:GuiNav[$key] = $b
            [void]$side.Children.Add($b)
        }
    }
    if ($otherKeys.Count -gt 0) {
        [void]$side.Children.Add((& $newLabel 'QUICK ACTIONS'))
        foreach ($key in $otherKeys) { [void]$side.Children.Add((& $newButton $key 'NavBtn')) }
    }
    if ($menuKeys.Count -gt 0) { $script:GuiRoot = $menuKeys[0] } else { $script:GuiRoot = '' }
}

# ============================================================================
# 3b. SYSTEM INFORMATION IN THE TITLE BAR
# ============================================================================
function script:Set-GuiClipboard {
    # The clipboard is sometimes briefly locked by another program, so try a few times.
    param([string]$Text)
    for ($i = 0; $i -lt 5; $i++) {
        try { [Windows.Clipboard]::SetText($Text); return $true } catch { Start-Sleep -Milliseconds 100 }
    }
    return $false
}

function script:Show-GuiCopied {
    # Flips a button's label to "Copied!" for a moment.
    param($Button, [string]$Original)
    $Button.Content = 'Copied!'
    $timer = New-Object Windows.Threading.DispatcherTimer
    $timer.Interval = [TimeSpan]::FromMilliseconds(1400)
    $timer.Add_Tick({ param($s, $e) $s.Stop(); $Button.Content = $Original }.GetNewClosure())
    $timer.Start()
}

function script:Show-GuiInfoNote {
    param([string]$Text)
    $panel = $script:GuiWindow.FindName('InfoPanel')
    $panel.Children.Clear()
    $note = New-Object Windows.Controls.TextBlock
    $note.Text = $Text
    $note.FontSize = 12.5
    $note.Margin = New-Object Windows.Thickness 0, 8, 0, 4
    $note.SetResourceReference([Windows.Controls.TextBlock]::ForegroundProperty, 'Dim')
    [void]$panel.Children.Add($note)
}

function script:Start-GuiSysInfo {
    # Reads the PC's details in a background process (SystemInfo.ps1 -JsonPath), so the window never waits for it.
    $json = Join-Path $script:WorkDir 'sysinfo.json'
    Remove-Item -LiteralPath $json -Force -ErrorAction SilentlyContinue
    Show-GuiInfoNote 'Reading this PC''s details...'
    Start-GuiAction 'SYSINFO' $json -Silent -JsonPath $json
}

function script:Import-GuiSysInfo {
    # Turns the JSON written by SystemInfo.ps1 into the little label/value tiles under the title.
    param([string]$Path)
    $rows = @()
    try {
        if (Test-Path -LiteralPath $Path) { $rows = @(Get-Content -LiteralPath $Path -Raw -Encoding UTF8 | ConvertFrom-Json) }
    } catch { Add-GuiLogLine 'Bad' ('System information file: ' + $_.Exception.Message) }
    if ($rows.Count -eq 0) {
        Show-GuiInfoNote 'System information could not be read (see Live activity).'
        Add-GuiLogLine 'Warn' 'The PC details could not be read - see the log in C:\ProgramData\BlueSetup\logs.'
        return
    }
    $script:GuiSysRows = $rows

    $panel = $script:GuiWindow.FindName('InfoPanel')
    $panel.Children.Clear()
    foreach ($label in @('Model', 'Serial number', 'Processor', 'Memory', 'Storage', 'Graphics', 'Windows', 'Version')) {
        $row = $rows | Where-Object { $_.Label -eq $label } | Select-Object -First 1
        if (-not $row) { continue }
        $value = ([string]$row.Value) -replace '\s*\r?\n\s*', ' / '

        $tile = New-Object Windows.Controls.Border
        $tile.CornerRadius = New-Object Windows.CornerRadius 8
        $tile.Padding = New-Object Windows.Thickness 10, 4, 10, 4
        $tile.Margin = New-Object Windows.Thickness 0, 6, 8, 0
        $tile.ToolTip = ('{0}: {1}' -f $label, $value)
        $tile.SetResourceReference([Windows.Controls.Border]::BackgroundProperty, 'Card')
        $line = New-Object Windows.Controls.StackPanel
        $line.Orientation = 'Horizontal'

        $name = New-Object Windows.Controls.TextBlock
        $name.Text = $label + '  '
        $name.FontSize = 11
        $name.VerticalAlignment = 'Center'
        $name.SetResourceReference([Windows.Controls.TextBlock]::ForegroundProperty, 'Dim')

        $text = New-Object Windows.Controls.TextBlock
        $text.Text = $value
        $text.FontSize = 12.5
        $text.MaxWidth = 330
        $text.TextTrimming = 'CharacterEllipsis'
        $text.VerticalAlignment = 'Center'
        if ($label -eq 'Serial number') {
            $text.FontWeight = [Windows.FontWeights]::Bold
            $text.SetResourceReference([Windows.Controls.TextBlock]::ForegroundProperty, 'Accent')
        } else {
            $text.SetResourceReference([Windows.Controls.TextBlock]::ForegroundProperty, 'Text')
        }
        [void]$line.Children.Add($name)
        [void]$line.Children.Add($text)
        $tile.Child = $line
        [void]$panel.Children.Add($tile)
    }

    $serial = ($rows | Where-Object { $_.Label -eq 'Serial number' } | Select-Object -First 1).Value
    $script:GuiSerial = [string]$serial
    $script:GuiAllText = (($rows | ForEach-Object { '{0,-14}: {1}' -f $_.Label, (([string]$_.Value) -replace '\s*\r?\n\s*', ', ') }) -join "`r`n")
    $script:GuiWindow.FindName('CopySerialBtn').IsEnabled = ($script:GuiSerial -and $script:GuiSerial -ne 'N/A')
    $script:GuiWindow.FindName('CopyAllBtn').IsEnabled = $true
}

# ============================================================================
# 3c. TERMINAL  (a hidden administrator PowerShell, driven from the box at the bottom)
# ============================================================================
function script:Add-GuiTermText {
    param([string]$Text)
    $out = $script:GuiWindow.FindName('TermOut')
    $out.AppendText($Text + "`r`n")
    if ($out.Text.Length -gt 60000) { $out.Text = $out.Text.Substring(30000) }
    $out.ScrollToEnd()
}

function script:Start-GuiTerminal {
    $psExe = Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe'
    if (-not (Test-Path -LiteralPath $psExe)) { $psExe = 'powershell.exe' }
    $info = New-Object System.Diagnostics.ProcessStartInfo
    $info.FileName = $psExe
    $info.Arguments = '-NoLogo -NoProfile -ExecutionPolicy Bypass'
    $info.UseShellExecute = $false
    $info.CreateNoWindow = $true
    $info.RedirectStandardInput = $true
    $info.RedirectStandardOutput = $true
    $info.RedirectStandardError = $true
    $info.StandardOutputEncoding = [Text.Encoding]::UTF8
    $info.StandardErrorEncoding = [Text.Encoding]::UTF8
    $info.WorkingDirectory = $env:SystemDrive + '\'
    $process = [System.Diagnostics.Process]::Start($info)
    $process.StandardInput.AutoFlush = $true
    $script:TermProc = $process
    $script:TermOutTask = $process.StandardOutput.ReadLineAsync()
    $script:TermErrTask = $process.StandardError.ReadLineAsync()
    # no prompt text, no progress bars: only the output of the commands you type
    $process.StandardInput.WriteLine("function prompt { '' }; `$ProgressPreference = 'SilentlyContinue'")
}

function script:Send-GuiTerminal {
    param([string]$Text)
    $command = $Text.Trim()
    if (-not $command) { return }
    $script:TermHistory.Add($command)
    $script:TermHistoryPos = $script:TermHistory.Count
    Add-GuiTermText ('PS> ' + $command)
    try {
        if (-not $script:TermProc -or $script:TermProc.HasExited) { Start-GuiTerminal }
        $script:TermProc.StandardInput.WriteLine($command)
    } catch { Add-GuiTermText ('[could not send the command: ' + $_.Exception.Message + ']') }
}

function script:Update-GuiTerminal {
    # Runs on every refresh: shows any new output lines (without ever waiting for them).
    if (-not $script:TermProc) { return }
    for ($n = 0; $n -lt 2; $n++) {
        if ($n -eq 0) { $task = $script:TermOutTask } else { $task = $script:TermErrTask }
        $budget = 150
        while ($task -and $task.IsCompleted -and $budget -gt 0) {
            $budget--
            $line = $null
            try { $line = $task.Result } catch { }
            if ($null -eq $line) { $task = $null; break }                       # that stream ended
            if ($line -notmatch '^#< CLIXML' -and $line -notmatch '^<Objs ') { Add-GuiTermText $line }
            if ($n -eq 0) { $task = $script:TermProc.StandardOutput.ReadLineAsync() } else { $task = $script:TermProc.StandardError.ReadLineAsync() }
        }
        if ($n -eq 0) { $script:TermOutTask = $task } else { $script:TermErrTask = $task }
    }
    if (-not $script:TermOutTask -and -not $script:TermErrTask) {
        Add-GuiTermText '[terminal closed - type a command to start a new one]'
        $script:TermProc = $null
    }
}

function script:Stop-GuiTerminal {
    if ($script:TermProc) { try { if (-not $script:TermProc.HasExited) { $script:TermProc.Kill() } } catch { } }
    $script:TermProc = $null
}

# ============================================================================
# 3d. TICK-BOX PAGES  (entries with "Options" in tools.json, such as the Windows settings)
# ============================================================================
function script:Update-GuiOptionCount {
    $count = @($script:GuiOptionBoxes | Where-Object { $_.Box.IsChecked }).Count
    if ($script:GuiOptionIsGroup) { $script:GuiApplyBtn.Content = ('Start selected ({0})' -f $count) }
    else { $script:GuiApplyBtn.Content = ('Apply selected ({0})' -f $count) }
    $script:GuiApplyBtn.IsEnabled = ($count -gt 0)
}

function script:Add-GuiOptionRow {
    # One tick-box card. $Value = the argument (settings page) or the tool key (one-click page) it stands for.
    param($Page, [string]$Name, [string]$Desc, [string]$Value, [bool]$Checked)
    $card = New-Object Windows.Controls.Border
    $card.CornerRadius = New-Object Windows.CornerRadius 10
    $card.Padding = New-Object Windows.Thickness 14, 9, 14, 9
    $card.Margin = New-Object Windows.Thickness 0, 0, 0, 7
    $card.SetResourceReference([Windows.Controls.Border]::BackgroundProperty, 'Card')

    $box = New-Object Windows.Controls.CheckBox
    $box.Style = $script:GuiWindow.FindResource('TickBox')
    $box.IsChecked = $Checked

    $stack = New-Object Windows.Controls.StackPanel
    $title = New-Object Windows.Controls.TextBlock
    $title.Text = $Name
    $title.FontWeight = [Windows.FontWeights]::SemiBold
    $title.TextWrapping = 'Wrap'
    $title.SetResourceReference([Windows.Controls.TextBlock]::ForegroundProperty, 'Text')
    [void]$stack.Children.Add($title)
    if ($Desc) {
        $detail = New-Object Windows.Controls.TextBlock
        $detail.Text = $Desc
        $detail.FontSize = 12
        $detail.TextWrapping = 'Wrap'
        $detail.SetResourceReference([Windows.Controls.TextBlock]::ForegroundProperty, 'Dim')
        [void]$stack.Children.Add($detail)
    }
    $box.Content = $stack
    $box.Add_Checked({ Update-GuiOptionCount })
    $box.Add_Unchecked({ Update-GuiOptionCount })
    $script:GuiOptionBoxes.Add(@{ Box = $box; Value = $Value; Default = $Checked })
    $card.Child = $box
    [void]$Page.Children.Add($card)
}

function script:Add-GuiOptionHeading {
    param($Page, [string]$Text)
    $head = New-Object Windows.Controls.TextBlock
    $head.Text = $Text.ToUpper()
    $head.FontSize = 12
    $head.FontWeight = [Windows.FontWeights]::SemiBold
    $head.Margin = New-Object Windows.Thickness 2, 14, 0, 8
    $head.SetResourceReference([Windows.Controls.TextBlock]::ForegroundProperty, 'Group')
    [void]$Page.Children.Add($head)
}

function script:Show-GuiOptions {
    # A tick-box page for an entry with "Options". For a normal tool the ticks become arguments (Windows settings);
    # for a group (the one-click setup) the ticks are the tools to run. Ticked by default = the entry's "Checked" values.
    param([string]$Key)
    $tool = $script:Catalog[$Key]
    $isGroup = ((Get-ToolType $tool) -eq 'group')
    $w = $script:GuiWindow
    $page = $w.FindName('Page')
    $page.Children.Clear()
    $script:GuiPageKeys = New-Object Collections.Generic.List[string]     # number keys do nothing here
    $script:GuiMenuKey = ''
    $script:GuiOptionBoxes = New-Object Collections.Generic.List[object]
    $script:GuiOptionIsGroup = $isGroup
    $w.FindName('PageTitle').Text = [string]$tool.Name
    $w.FindName('BackBtn').Visibility = 'Visible'

    if ($isGroup) {
        $intro = New-Object Windows.Controls.TextBlock
        $intro.Text = 'Everything ticked starts together. The ticks you see are the defaults - untick what you do not need, tick more to add extras, then press Start.'
        $intro.TextWrapping = 'Wrap'
        $intro.FontSize = 12.5
        $intro.Margin = New-Object Windows.Thickness 0, 2, 0, 8
        $intro.SetResourceReference([Windows.Controls.TextBlock]::ForegroundProperty, 'Dim')
        [void]$page.Children.Add($intro)
    }

    # buttons
    $bar = New-Object Windows.Controls.WrapPanel
    $bar.Margin = New-Object Windows.Thickness 0, 2, 0, 4
    $newButton = {
        param($text, $styleName)
        $b = New-Object Windows.Controls.Button
        $b.Style = $script:GuiWindow.FindResource($styleName)
        $b.Content = $text
        $b.Padding = New-Object Windows.Thickness 14, 7, 14, 7
        $b.Margin = New-Object Windows.Thickness 0, 0, 8, 6
        $b
    }
    $defaults = & $newButton 'Defaults' 'NavBtn'
    $defaults.Add_Click({ foreach ($o in $script:GuiOptionBoxes) { $o.Box.IsChecked = $o.Default } })
    $all = & $newButton 'Select all' 'NavBtn'
    $all.Add_Click({ foreach ($o in $script:GuiOptionBoxes) { $o.Box.IsChecked = $true } })
    $none = & $newButton 'Select none' 'NavBtn'
    $none.Add_Click({ foreach ($o in $script:GuiOptionBoxes) { $o.Box.IsChecked = $false } })
    $apply = & $newButton 'Start' 'PrimaryBtn'
    $apply.FontSize = 13.5
    $apply.Padding = New-Object Windows.Thickness 20, 8, 20, 8
    $apply.Tag = @{ Key = $Key; IsGroup = $isGroup }
    $apply.Add_Click({
        param($sender, $e)
        $info = $sender.Tag
        $values = @($script:GuiOptionBoxes | Where-Object { $_.Box.IsChecked } | ForEach-Object { [string]$_.Value })
        if ($values.Count -eq 0) { Add-GuiLogLine 'Warn' 'Nothing is ticked.'; return }
        if ($info.IsGroup) { Start-GuiAction 'SELECTION' ('{0}|{1}' -f $info.Key, ($values -join ',')) }
        else { Start-GuiAction ([string]$info.Key) ($values -join ' ') }
    })
    $script:GuiApplyBtn = $apply
    [void]$bar.Children.Add($defaults); [void]$bar.Children.Add($all); [void]$bar.Children.Add($none)
    if ($isGroup) {
        $now = & $newButton 'Run defaults now' 'NavBtn'
        $now.Tag = $Key
        $now.Add_Click({ param($sender, $e) Start-GuiAction ([string]$sender.Tag) })
        [void]$bar.Children.Add($now)
    }
    [void]$bar.Children.Add($apply)
    [void]$page.Children.Add($bar)

    # the entry's own options, grouped by their "Group"
    $groups = [ordered]@{}
    $listed = @{}
    foreach ($option in @($tool.Options)) {
        $g = [string](Get-Prop $option 'Group' 'Options')
        if (-not $groups.Contains($g)) { $groups[$g] = New-Object Collections.Generic.List[object] }
        $groups[$g].Add($option)
    }
    foreach ($g in $groups.Keys) {
        Add-GuiOptionHeading $page $g
        foreach ($option in $groups[$g]) {
            if ($isGroup) {
                $value = ([string](Get-Prop $option 'Key' '')).ToUpper()
                $listed[$value] = $true
            } else {
                $value = [string](Get-Prop $option 'Arg' '')
            }
            Add-GuiOptionRow $page ([string](Get-Prop $option 'Name' $value)) ([string](Get-Prop $option 'Desc' '')) $value ([bool](Get-Prop $option 'Checked' $true))
        }
    }

    # one-click setup: every other tool in the lists can be added with a tick (unticked by default)
    if ($isGroup) {
        $extras = @()
        foreach ($k in $script:Catalog.Keys) {
            $t = $script:Catalog[$k]
            if ($k -eq $Key -or $listed.ContainsKey($k)) { continue }
            if (@('exe', 'ps1', 'cmd', 'web') -notcontains (Get-ToolType $t)) { continue }
            if ((Get-Prop $t 'Show' $true) -eq $false -or (Get-Prop $t 'Extra' $true) -eq $false) { continue }
            if (@(Get-Prop $t 'Options' @()).Count -gt 0) { continue }
            $extras += $k
        }
        if ($extras.Count -gt 0) {
            Add-GuiOptionHeading $page 'More tools you can add'
            foreach ($k in $extras) {
                $t = $script:Catalog[$k]
                $detail = ((([string](Get-Prop $t 'Group' '')) + '  -  ' + ([string](Get-Prop $t 'Desc' ''))).Trim(' ', '-'))
                Add-GuiOptionRow $page ([string]$t.Name) $detail $k $false
            }
        }
    }
    Update-GuiOptionCount
}

# ============================================================================
# 3e. RELOAD  (picks up new tools you added to the repo, without closing the window)
# ============================================================================
function script:Start-GuiReload {
    if ($script:GuiReloadPending) { return }
    $urls = @()
    foreach ($entry in @($script:Config.Catalogs)) { $urls += [string]@($entry | ForEach-Object { Expand-Vars ([string]$_) })[0] }
    Start-TextPrefetch -Urls $urls
    $script:GuiReloadPending = $true
    $script:GuiReloadStarted = Get-Date
    Add-GuiLogLine 'Info' 'Reloading the tool lists...'
}

function script:Update-GuiReload {
    # Runs on every refresh: once the downloads have arrived, rebuild the menus.
    if (-not $script:GuiReloadPending) { return }
    $waiting = @($script:TextPrefetch.Values | Where-Object { -not $_.IsCompleted })
    if ($waiting.Count -gt 0 -and ((Get-Date) - $script:GuiReloadStarted).TotalSeconds -lt 25) { return }
    $script:GuiReloadPending = $false
    try {
        Import-AllTools
        $script:GuiWorker = New-GuiWorker
        Build-GuiSidebar
        $script:GuiStack.Clear()
        Show-GuiPage $script:GuiRoot
        $script:GuiWindow.FindName('SubText').Text = ('{0}   |   {1} tools' -f (Get-OsLabel), $script:Catalog.Count)
        Add-GuiLogLine 'Good' ('Lists reloaded - {0} tools.' -f $script:Catalog.Count)
    } catch { Add-GuiLogLine 'Bad' ('Reload failed: ' + $_.Exception.Message) }
}

# ============================================================================
# 4. THE WINDOW
# ============================================================================
$script:GuiXaml = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="Setup" Width="1180" Height="800" MinWidth="900" MinHeight="560"
        WindowStartupLocation="CenterScreen" Background="{DynamicResource Bg}"
        FontFamily="Segoe UI" FontSize="14" UseLayoutRounding="True">
  <Window.Resources>
    <SolidColorBrush x:Key="Bg" Color="#0A0513"/>
    <SolidColorBrush x:Key="Panel" Color="#0E071B"/>
    <SolidColorBrush x:Key="Card" Color="#150A2A"/>
    <SolidColorBrush x:Key="CardHover" Color="#220F44"/>
    <SolidColorBrush x:Key="Accent" Color="#22D3EE"/>
    <SolidColorBrush x:Key="Group" Color="#A78BFA"/>
    <SolidColorBrush x:Key="Text" Color="#E5E7EB"/>
    <SolidColorBrush x:Key="Dim" Color="#6B7280"/>
    <SolidColorBrush x:Key="Good" Color="#34D399"/>
    <SolidColorBrush x:Key="Warn" Color="#FBBF24"/>
    <SolidColorBrush x:Key="Bad" Color="#F87171"/>
    <SolidColorBrush x:Key="Border" Color="#7C3AED"/>
    <LinearGradientBrush x:Key="Grad" StartPoint="0,0" EndPoint="1,0">
      <GradientStop Color="#8B5CF6" Offset="0"/>
      <GradientStop Color="#22D3EE" Offset="1"/>
    </LinearGradientBrush>

    <Style x:Key="NavBtn" TargetType="Button">
      <Setter Property="Background" Value="{DynamicResource Card}"/>
      <Setter Property="Foreground" Value="{DynamicResource Text}"/>
      <Setter Property="Padding" Value="16,11"/>
      <Setter Property="Cursor" Value="Hand"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="Button">
            <Border x:Name="Box" Background="{TemplateBinding Background}" CornerRadius="10" Padding="{TemplateBinding Padding}">
              <ContentPresenter HorizontalAlignment="{TemplateBinding HorizontalContentAlignment}" VerticalAlignment="Center"/>
            </Border>
            <ControlTemplate.Triggers>
              <Trigger Property="IsMouseOver" Value="True">
                <Setter TargetName="Box" Property="Background" Value="{DynamicResource CardHover}"/>
              </Trigger>
              <Trigger Property="IsEnabled" Value="False">
                <Setter TargetName="Box" Property="Opacity" Value="0.4"/>
              </Trigger>
            </ControlTemplate.Triggers>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>

    <Style x:Key="PrimaryBtn" TargetType="Button">
      <Setter Property="Background" Value="{DynamicResource Grad}"/>
      <Setter Property="Foreground" Value="White"/>
      <Setter Property="FontSize" Value="16"/>
      <Setter Property="FontWeight" Value="Bold"/>
      <Setter Property="Padding" Value="16,15"/>
      <Setter Property="Cursor" Value="Hand"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="Button">
            <Border x:Name="Box" Background="{TemplateBinding Background}" CornerRadius="12" Padding="{TemplateBinding Padding}">
              <ContentPresenter HorizontalAlignment="{TemplateBinding HorizontalContentAlignment}" VerticalAlignment="Center"/>
            </Border>
            <ControlTemplate.Triggers>
              <Trigger Property="IsMouseOver" Value="True">
                <Setter TargetName="Box" Property="Opacity" Value="0.88"/>
              </Trigger>
              <Trigger Property="IsEnabled" Value="False">
                <Setter TargetName="Box" Property="Opacity" Value="0.4"/>
              </Trigger>
            </ControlTemplate.Triggers>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>

    <Style x:Key="CardBtn" TargetType="Button">
      <Setter Property="Background" Value="{DynamicResource Card}"/>
      <Setter Property="Foreground" Value="{DynamicResource Text}"/>
      <Setter Property="BorderBrush" Value="{DynamicResource CardHover}"/>
      <Setter Property="BorderThickness" Value="1"/>
      <Setter Property="Padding" Value="14,12"/>
      <Setter Property="Cursor" Value="Hand"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="Button">
            <Border x:Name="Box" Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}"
                    BorderThickness="{TemplateBinding BorderThickness}" CornerRadius="12" Padding="{TemplateBinding Padding}">
              <ContentPresenter VerticalAlignment="Center"/>
            </Border>
            <ControlTemplate.Triggers>
              <Trigger Property="IsMouseOver" Value="True">
                <Setter TargetName="Box" Property="Background" Value="{DynamicResource CardHover}"/>
                <Setter TargetName="Box" Property="BorderBrush" Value="{DynamicResource Accent}"/>
              </Trigger>
            </ControlTemplate.Triggers>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>

    <Style x:Key="TickBox" TargetType="CheckBox">
      <Setter Property="Foreground" Value="{DynamicResource Text}"/>
      <Setter Property="Cursor" Value="Hand"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="CheckBox">
            <StackPanel Orientation="Horizontal" Background="Transparent">
              <Border x:Name="Box" Width="24" Height="24" CornerRadius="7" BorderThickness="2"
                      Background="{DynamicResource Bg}" BorderBrush="{DynamicResource Dim}" VerticalAlignment="Center">
                <Path x:Name="Tick" Data="M 4,12 L 9,17 L 19,6" Stroke="{DynamicResource Bg}" StrokeThickness="2.8"
                      StrokeStartLineCap="Round" StrokeEndLineCap="Round" StrokeLineJoin="Round" Visibility="Collapsed"/>
              </Border>
              <ContentPresenter Margin="14,0,0,0" VerticalAlignment="Center"/>
            </StackPanel>
            <ControlTemplate.Triggers>
              <Trigger Property="IsChecked" Value="True">
                <Setter TargetName="Box" Property="Background" Value="{DynamicResource Accent}"/>
                <Setter TargetName="Box" Property="BorderBrush" Value="{DynamicResource Accent}"/>
                <Setter TargetName="Tick" Property="Visibility" Value="Visible"/>
              </Trigger>
              <Trigger Property="IsMouseOver" Value="True">
                <Setter TargetName="Box" Property="BorderBrush" Value="{DynamicResource Accent}"/>
              </Trigger>
            </ControlTemplate.Triggers>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>
  </Window.Resources>

  <Grid>
    <Grid.RowDefinitions>
      <RowDefinition Height="Auto"/>
      <RowDefinition Height="*"/>
      <RowDefinition Height="150"/>
    </Grid.RowDefinitions>

    <!-- title bar: name, buttons, and this PC's details with copy buttons -->
    <Border Grid.Row="0" Background="{DynamicResource Panel}" BorderBrush="{DynamicResource Grad}" BorderThickness="0,0,0,3" Padding="26,14,26,12">
      <StackPanel>
        <DockPanel>
          <StackPanel DockPanel.Dock="Right" Orientation="Horizontal" VerticalAlignment="Center">
            <Button x:Name="ReloadBtn" Style="{StaticResource NavBtn}" Padding="12,6" FontSize="12" Margin="0,0,8,0" Content="Reload"/>
            <Button x:Name="TextMenuBtn" Style="{StaticResource NavBtn}" Padding="12,6" FontSize="12" Margin="0,0,8,0" Content="Text menu"/>
            <Button x:Name="ThemeBtn" Style="{StaticResource NavBtn}" Padding="12,6" FontSize="12" Margin="0,0,10,0" Content="Theme"/>
            <Popup x:Name="ThemePopup" PlacementTarget="{Binding ElementName=ThemeBtn}" Placement="Bottom" StaysOpen="False" AllowsTransparency="True">
              <Border Background="{DynamicResource Panel}" BorderBrush="{DynamicResource Border}" BorderThickness="1" CornerRadius="10" Padding="6" Margin="0,6,0,8">
                <ScrollViewer MaxHeight="440" VerticalScrollBarVisibility="Auto">
                  <StackPanel x:Name="ThemeList" MinWidth="230"/>
                </ScrollViewer>
              </Border>
            </Popup>
            <Border x:Name="AdminBadge" CornerRadius="10" Padding="11,4" Background="{DynamicResource Card}">
              <TextBlock x:Name="AdminText" FontSize="12" FontWeight="SemiBold"/>
            </Border>
          </StackPanel>
          <StackPanel>
            <TextBlock x:Name="TitleText" FontSize="28" FontWeight="Bold" Foreground="{DynamicResource Grad}"/>
            <TextBlock x:Name="SubText" FontSize="13" Foreground="{DynamicResource Dim}" Margin="0,2,0,0"/>
          </StackPanel>
        </DockPanel>
        <DockPanel Margin="0,10,0,0">
          <StackPanel DockPanel.Dock="Right" Orientation="Horizontal" VerticalAlignment="Top">
            <Button x:Name="CopySerialBtn" Style="{StaticResource PrimaryBtn}" Padding="14,6" FontSize="12.5" Margin="8,6,0,0" Content="Copy serial" IsEnabled="False"/>
            <Button x:Name="CopyAllBtn" Style="{StaticResource NavBtn}" Padding="14,6" FontSize="12.5" Margin="8,6,0,0" Content="Copy all" IsEnabled="False"/>
          </StackPanel>
          <WrapPanel x:Name="InfoPanel"/>
        </DockPanel>
      </StackPanel>
    </Border>

    <!-- body: sidebar | page | live activity -->
    <Grid Grid.Row="1">
      <Grid.ColumnDefinitions>
        <ColumnDefinition Width="250"/>
        <ColumnDefinition Width="*" MinWidth="420"/>
        <ColumnDefinition Width="6"/>
        <ColumnDefinition Width="380" MinWidth="240"/>
      </Grid.ColumnDefinitions>

      <Border Grid.Column="0" Background="{DynamicResource Panel}">
        <ScrollViewer VerticalScrollBarVisibility="Auto">
          <StackPanel x:Name="Sidebar" Margin="16,16,16,12"/>
        </ScrollViewer>
      </Border>

      <Grid Grid.Column="1" Margin="22,14,8,6">
        <Grid.RowDefinitions>
          <RowDefinition Height="Auto"/>
          <RowDefinition Height="*"/>
        </Grid.RowDefinitions>
        <DockPanel Grid.Row="0">
          <Button x:Name="BackBtn" DockPanel.Dock="Left" Style="{StaticResource NavBtn}" Padding="12,6" Margin="0,0,14,0" Visibility="Collapsed"/>
          <TextBlock x:Name="PageTitle" FontSize="22" FontWeight="SemiBold" Foreground="{DynamicResource Text}" VerticalAlignment="Center"/>
        </DockPanel>
        <ScrollViewer Grid.Row="1" VerticalScrollBarVisibility="Auto">
          <StackPanel x:Name="Page" Margin="0,8,12,10"/>
        </ScrollViewer>
      </Grid>

      <GridSplitter Grid.Column="2" Width="6" HorizontalAlignment="Stretch" ResizeBehavior="PreviousAndNext" Background="{DynamicResource CardHover}"/>

      <Border Grid.Column="3" Background="{DynamicResource Panel}" Padding="16,12,14,10">
        <DockPanel>
          <DockPanel DockPanel.Dock="Top" Margin="0,0,0,8">
            <Button x:Name="LogClearBtn" DockPanel.Dock="Right" Style="{StaticResource NavBtn}" Padding="10,2" FontSize="11" Content="Clear"/>
            <ProgressBar x:Name="BusyBar" DockPanel.Dock="Right" Width="70" Height="5" Margin="0,0,10,0" IsIndeterminate="True" Visibility="Hidden"
                         Foreground="{DynamicResource Accent}" Background="{DynamicResource Card}" BorderThickness="0"/>
            <TextBlock x:Name="ActivityLabel" Text="LIVE ACTIVITY" FontSize="11" FontWeight="SemiBold" Foreground="{DynamicResource Dim}" VerticalAlignment="Center"/>
          </DockPanel>
          <ScrollViewer x:Name="LogScroll" VerticalScrollBarVisibility="Auto">
            <StackPanel x:Name="LogPanel"/>
          </ScrollViewer>
        </DockPanel>
      </Border>
    </Grid>

    <!-- command box -->
    <Border Grid.Row="2" Background="{DynamicResource Bg}" BorderBrush="{DynamicResource CardHover}" BorderThickness="0,1,0,0" Padding="20,8,20,10">
      <DockPanel>
        <DockPanel DockPanel.Dock="Top" Margin="0,0,0,4">
          <Button x:Name="TermClearBtn" DockPanel.Dock="Right" Style="{StaticResource NavBtn}" Padding="10,2" FontSize="11" Content="Clear"/>
          <TextBlock Text="COMMAND BOX  -  type a PowerShell command (administrator), ENTER to run, Up/Down for history" FontSize="11" FontWeight="SemiBold" Foreground="{DynamicResource Dim}" VerticalAlignment="Center"/>
        </DockPanel>
        <DockPanel DockPanel.Dock="Bottom" Margin="0,6,0,0">
          <TextBlock Text="PS&gt;" FontFamily="Consolas" FontSize="13" Foreground="{DynamicResource Accent}" VerticalAlignment="Center" Margin="0,0,8,0"/>
          <TextBox x:Name="TermIn" FontFamily="Consolas" FontSize="13" Background="{DynamicResource Card}" Foreground="{DynamicResource Text}"
                   CaretBrush="{DynamicResource Accent}" BorderThickness="0" Padding="8,6"/>
        </DockPanel>
        <TextBox x:Name="TermOut" IsReadOnly="True" TextWrapping="Wrap" VerticalScrollBarVisibility="Auto" FontFamily="Consolas" FontSize="12.5"
                 Background="Transparent" Foreground="{DynamicResource Text}" BorderThickness="0"/>
      </DockPanel>
    </Border>
  </Grid>
</Window>
'@

function script:Show-GuiMenu {
    # Builds and shows the window. Returns $true when it was shown (and closed), $false when it could not be built.
    $shown = $false
    $script:GuiJobs        = New-Object Collections.Generic.List[object]
    $script:GuiStack       = New-Object Collections.Generic.Stack[string]
    $script:GuiNav         = @{}
    $script:GuiThemeItems  = @{}
    $script:GuiWorker      = ''
    $script:GuiSerial      = ''
    $script:GuiAllText     = ''
    $script:GuiReloadPending = $false
    $script:GuiOptionIsGroup = $false
    $script:TermProc       = $null
    $script:TermOutTask    = $null
    $script:TermErrTask    = $null
    $script:TermHistory    = New-Object Collections.Generic.List[string]
    $script:TermHistoryPos = 0
    $timer = $null
    try {
        Initialize-WpfAssemblies

        $script:GuiWindow = [Windows.Markup.XamlReader]::Load((New-Object System.Xml.XmlNodeReader ([xml]$script:GuiXaml)))
        $w = $script:GuiWindow

        # fit the window to this screen's usable area (above the taskbar) and centre it
        $area = [Windows.SystemParameters]::WorkArea
        $w.WindowStartupLocation = 'Manual'
        $w.MaxWidth  = $area.Width
        $w.MaxHeight = $area.Height
        $w.Width  = [Math]::Min(1200, [Math]::Floor($area.Width * 0.94))
        $w.Height = [Math]::Min(820,  [Math]::Floor($area.Height * 0.94))
        $w.Left = $area.Left + [Math]::Floor(($area.Width - $w.Width) / 2)
        $w.Top  = $area.Top + [Math]::Floor(($area.Height - $w.Height) / 2)
        $w.Title = [string]$script:Config.Title
        $w.FindName('TitleText').Text = [string]$script:Config.Title
        $w.FindName('SubText').Text = ('{0}   |   {1} tools' -f (Get-OsLabel), $script:Catalog.Count)

        $back = $w.FindName('BackBtn')
        $back.Content = '< Back'
        $back.Add_Click({
            if ($script:GuiStack.Count -gt 0) { Show-GuiPage ($script:GuiStack.Pop()) }
        })

        $adminText = $w.FindName('AdminText')
        if (Test-IsAdmin) { $adminText.Text = 'Administrator'; $adminText.SetResourceReference([Windows.Controls.TextBlock]::ForegroundProperty, 'Good') }
        else { $adminText.Text = 'Not administrator'; $adminText.SetResourceReference([Windows.Controls.TextBlock]::ForegroundProperty, 'Warn') }

        # title-bar buttons
        $w.FindName('ThemeBtn').Add_Click({ $script:GuiWindow.FindName('ThemePopup').IsOpen = $true })
        $w.FindName('ReloadBtn').Add_Click({ Start-GuiReload })
        $w.FindName('TextMenuBtn').Add_Click({ $script:GuiSwitchToConsole = $true; $script:GuiWindow.Close() })
        $w.FindName('CopySerialBtn').Add_Click({
            param($sender, $e)
            if (Set-GuiClipboard $script:GuiSerial) { Show-GuiCopied $sender 'Copy serial' }
        })
        $w.FindName('CopyAllBtn').Add_Click({
            param($sender, $e)
            if (Set-GuiClipboard $script:GuiAllText) { Show-GuiCopied $sender 'Copy all' }
        })

        # terminal box
        $termIn = $w.FindName('TermIn')
        $termIn.Add_KeyDown({
            param($sender, $e)
            $name = $e.Key.ToString()
            if ($name -eq 'Return') {
                $text = $sender.Text
                $sender.Text = ''
                Send-GuiTerminal $text
                $e.Handled = $true
            }
            elseif ($name -eq 'Up') {
                if ($script:TermHistoryPos -gt 0) { $script:TermHistoryPos--; $sender.Text = $script:TermHistory[$script:TermHistoryPos]; $sender.CaretIndex = $sender.Text.Length }
                $e.Handled = $true
            }
            elseif ($name -eq 'Down') {
                if ($script:TermHistoryPos -lt ($script:TermHistory.Count - 1)) { $script:TermHistoryPos++; $sender.Text = $script:TermHistory[$script:TermHistoryPos]; $sender.CaretIndex = $sender.Text.Length }
                else { $script:TermHistoryPos = $script:TermHistory.Count; $sender.Text = '' }
                $e.Handled = $true
            }
        })
        $w.FindName('TermClearBtn').Add_Click({ $script:GuiWindow.FindName('TermOut').Clear() })
        $w.FindName('LogClearBtn').Add_Click({ $script:GuiWindow.FindName('LogPanel').Children.Clear() })
        Add-GuiTermText 'Type a PowerShell command and press ENTER (runs as administrator in the background; Up/Down = history). What the tools are doing is shown in Live activity on the right.'

        Build-GuiThemeList
        Set-GuiTheme (Resolve-ThemeName ([string]$script:Config.Theme))
        Build-GuiSidebar
        Show-GuiPage $script:GuiRoot
        Show-GuiInfoNote 'Reading this PC''s details...'

        # the worker script that tools run in (a separate hidden PowerShell process per click)
        $script:GuiWorker = New-GuiWorker

        # refreshes the activity log, the terminal and reloads every 200 ms
        $timer = New-Object Windows.Threading.DispatcherTimer
        $timer.Interval = [TimeSpan]::FromMilliseconds(200)
        $timer.Add_Tick({ Update-GuiActivity })
        $timer.Start()

        # keys 1-9 start the numbered cards of the current page (not while typing in a box)
        $w.Add_PreviewKeyDown({
            param($sender, $e)
            if ($e.OriginalSource -is [Windows.Controls.TextBox]) { return }
            if ($e.Key.ToString() -match '^(D|NumPad)([1-9])$') {
                $index = [int]$Matches[2] - 1
                if ($index -lt $script:GuiPageKeys.Count) { Invoke-GuiKey $script:GuiPageKeys[$index]; $e.Handled = $true }
            }
        })

        $w.Add_Closing({
            param($sender, $e)
            $running = @($script:GuiJobs | Where-Object { -not $_.Silent }).Count
            if ($running -gt 0) {
                $answer = [Windows.MessageBox]::Show('Something is still running. Close anyway?', [string]$script:Config.Title, 'YesNo', 'Question')
                if ($answer -ne 'Yes') { $e.Cancel = $true; $script:GuiSwitchToConsole = $false }
            }
        })

        # once the window is on screen: hide the console behind it, read this PC's details, and start the AutoRun item if any
        $script:GuiFirstRender = $true
        $w.Add_ContentRendered({
            if (-not $script:GuiFirstRender) { return }
            $script:GuiFirstRender = $false
            Set-ConsoleVisible $false
            Start-GuiAction 'SELFTEST' -Silent
            Start-GuiSysInfo
            $auto = [string]$env:BLUESETUP_RUN
            if (-not $auto) { $auto = [string]$script:Config.AutoRun }
            $auto = $auto.Trim().ToUpper()
            if ($auto -and $script:Catalog.Contains($auto) -and (Get-ToolType $script:Catalog[$auto]) -ne 'menu') { Start-GuiAction $auto }
        })

        Write-Log 'Window opened.'
        $shown = $true
        [void]$w.ShowDialog()
        return $true
    }
    catch {
        Write-Log ('Window error: ' + $_.Exception.Message) 'ERROR'
        $script:GuiFallbackReason = ('{0}  [Gui.ps1 line {1}: {2}]' -f $_.Exception.Message, $_.InvocationInfo.ScriptLineNumber, ([string]$_.InvocationInfo.Line).Trim())
        if ($shown) { return $true }          # it was open and the person used it - do not open the text menu on top
        Set-ConsoleVisible $true
        return $false
    }
    finally {
        if ($timer) { try { $timer.Stop() } catch { } }
        Stop-GuiTerminal
    }
}
