<#
.SYNOPSIS
    The window version of Blue's Setup menu. Loaded by Run.ps1 - it is not run on its own.

.DESCRIPTION
    Title bar : this PC's details (Copy serial / Copy all) and a 3-line menu: text menu, reload, theme,
                where the Live activity panel sits (right / left / bottom / hidden), clear, open logs.
    Left      : the one-click button, the menus and quick actions.
    Middle    : the tools of the chosen menu as numbered cards (click one, or press its number).
    Activity  : a PowerShell-style log of everything that runs. You can drag its edge to resize it.

    Every click is handed to a hidden helper PowerShell process (one is kept warmed up, so tools start at once),
    so the window itself never waits for a download or an installer. It uses the same engine as the text menu
    (Invoke-ToolByKey in Run.ps1). If anything stops the window from opening, Run.ps1 shows the text menu instead.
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
    foreach ($role in @('Bg', 'Panel', 'Card', 'CardHover')) {          # optional: a theme may set its own backgrounds (the light, colourful ones do)
        $hex = [string](Get-Prop $theme $role '')
        if ($hex -match '^#[0-9A-Fa-f]{6}$') { $pick[$role] = $hex }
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
    foreach ($role in @('Bg', 'Panel', 'Card', 'CardHover')) { if ($c.ContainsKey($role)) { $colors[$role] = $c[$role] } }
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
    $script:GuiWindow.FindName('MenuThemeBtn').Content = (New-GuiIconBlock ('Theme {0}:  {1}' -f $themeNumber, $Name) 'theme' 16 'Group')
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
            Set-GuiTheme ([string]$sender.Tag)
        })
        [void]$list.Children.Add($item)
        $script:GuiThemeItems[[string]$prop.Name] = $item
    }
}

# ============================================================================
# 2. HELPER PROCESSES  (every tool runs outside the window, so the window never waits)
# ============================================================================

# Reading this PC's details (model, serial, CPU ...). It runs inside a helper in two stages: the quick facts first,
# the slower ones (memory modules, drives, graphics) second - so most of the title bar fills in within a second or two.
$script:GuiSysInfoCode = @'
function Get-CimSafe {
    param([string]$Class)
    try { return @(Get-CimInstance -ClassName $Class -ErrorAction Stop) } catch { return @() }
}
function Join-Text {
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
    param([double]$Bytes)
    $gb = [math]::Round($Bytes / 1e9)
    if ($gb -ge 1000) { return ('{0} TB' -f [math]::Round($gb / 1000, 2)) }
    return ('{0} GB' -f $gb)
}
function New-InfoRow {
    param([string]$Label, $Value)
    return [pscustomobject]@{ Label = $Label; Value = (Get-OrNA $Value) }
}
function Format-MacText {
    # 00-11-22-33-44-55 (empty when the adapter has none)
    param($Address)
    try { $b = $Address.GetAddressBytes(); if ($b.Length -ge 6) { return (($b | ForEach-Object { $_.ToString('X2') }) -join '-') } } catch { }
    return ''
}

function Get-CpuCodename {
    # The code name of the processor family (Comet Lake, Ice Lake, Zen 3 ...), worked out from its name. Empty when it is not known.
    param([string]$Name)
    $n = ([string]$Name) -replace '\((R|TM|r|tm)\)', ''
    $n = ($n -replace '\s+', ' ').Trim()
    if (-not $n) { return '' }
    if ($n -match 'Intel') {
        if ($n -match 'Ultra\s*[3579]\s*(?:Processor\s*)?(\d{3})([A-Z]*)') {
            $num = [int]$Matches[1]; $sfx = [string]$Matches[2]
            if ($sfx -match '^V') { return 'Lunar Lake' }
            if ($num -ge 200) {
                if ($sfx -eq 'HX') { return 'Arrow Lake-HX' }
                if ($sfx -eq 'H') { return 'Arrow Lake-H' }
                if ($sfx -eq 'U') { return 'Arrow Lake-U' }
                return 'Arrow Lake'
            }
            return 'Meteor Lake'
        }
        if ($n -match 'Core\s*i[3579]-(\d{3,5})([A-Z]\w*)?') {
            $num = [string]$Matches[1]; $sfx = [string]$Matches[2]
            if ($num.Length -eq 3) { return 'Nehalem / Westmere' }
            $gen = 0
            if ($num.Length -eq 4) {
                $two = [int]$num.Substring(0, 2)
                if ($two -ge 10 -and $two -le 14) {                     # 4-digit numbers that start with 10-14 are the thin-and-light 10th-13th generation
                    if ($two -eq 10) { return 'Ice Lake' }
                    if ($two -eq 11) { return 'Tiger Lake' }
                    if ($two -eq 12) { return 'Alder Lake' }
                    return 'Raptor Lake'
                }
                $gen = [int]$num.Substring(0, 1)
            } else { $gen = [int]$num.Substring(0, 2) }
            switch ($gen) {
                2 { return 'Sandy Bridge' }
                3 { return 'Ivy Bridge' }
                4 { return 'Haswell' }
                5 { return 'Broadwell' }
                6 { return 'Skylake' }
                7 { return 'Kaby Lake' }
                8 { if ($sfx -match '^[UY]') { return 'Kaby Lake Refresh' } ; return 'Coffee Lake' }
                9 { return 'Coffee Lake Refresh' }
                10 { return 'Comet Lake' }
                11 { if ($sfx -match '^[HG]') { return 'Tiger Lake' } ; return 'Rocket Lake' }
                12 { return 'Alder Lake' }
                13 { return 'Raptor Lake' }
                14 { return 'Raptor Lake Refresh' }
            }
            return ''
        }
        if ($n -match '\bN(100|200|300|95|97)\b') { return 'Alder Lake-N' }
        if ($n -match '(Celeron|Pentium)') {
            if ($n -match '\bN(4500|4505|5100|5105|5095|6000)\b') { return 'Jasper Lake' }
            if ($n -match '\b[NJ](4000|4020|4100|4120|4005|4105|4125|5000|5005|5030)\b') { return 'Gemini Lake' }
            if ($n -match '\b[NJ](3350|3450|4200|3355|3455)\b') { return 'Apollo Lake' }
            if ($n -match '\bG(\d)(\d{3})\b') {
                $first = [string]$Matches[1]; $rest = [string]$Matches[2]
                if ($first -eq '1' -or $first -eq '2') { return 'Ivy Bridge' }
                if ($first -eq '3') { return 'Haswell' }
                if ($first -eq '4') { if ($rest -match '^(56|60|62)') { return 'Kaby Lake' } ; return 'Skylake' }
                if ($first -eq '5') { if ($rest -match '^9') { return 'Comet Lake' } ; return 'Coffee Lake' }
                if ($first -eq '6') { if ($rest -match '^9') { return 'Alder Lake' } ; return 'Comet Lake' }
                if ($first -eq '7') { return 'Alder Lake' }
            }
        }
        return ''
    }
    if ($n -match 'AMD') {
        $zen = @{ 'Summit Ridge' = 'Zen'; 'Pinnacle Ridge' = 'Zen+'; 'Raven Ridge' = 'Zen'; 'Picasso' = 'Zen+'; 'Matisse' = 'Zen 2'; 'Renoir' = 'Zen 2'; 'Lucienne' = 'Zen 2'
                  'Mendocino' = 'Zen 2'; 'Cezanne' = 'Zen 3'; 'Vermeer' = 'Zen 3'; 'Barcelo' = 'Zen 3'; 'Rembrandt' = 'Zen 3+'; 'Raphael' = 'Zen 4'; 'Phoenix' = 'Zen 4'
                  'Dragon Range' = 'Zen 4'; 'Hawk Point' = 'Zen 4'; 'Granite Ridge' = 'Zen 5'; 'Fire Range' = 'Zen 5'; 'Strix Point' = 'Zen 5'; 'Krackan Point' = 'Zen 5'; 'Strix Halo' = 'Zen 5' }
        $code = ''
        if ($n -match 'Ryzen\s+AI\s+Max') { $code = 'Strix Halo' }
        elseif ($n -match 'Ryzen\s+AI\s+[3579]?\s*(?:PRO\s+)?(?:HX\s*)?(\d{3})') {
            $num = [int]$Matches[1]
            if ($num -in 330, 340, 350) { $code = 'Krackan Point' } else { $code = 'Strix Point' }
        }
        elseif ($n -match 'Ryzen\s+(?:[3579]|Threadripper)\s*(?:PRO\s+)?(\d{4})([A-Za-z0-9]*)') {
            $num = [string]$Matches[1]; $sfx = [string]$Matches[2]
            $g = [int]$num.Substring(0, 1)
            $tail = $num.Substring(2, 2)
            $mobile = ($sfx -match '^(U|H|HS|HX|C|E)')
            $apu = ($sfx -match '^GE?$')
            switch ($g) {
                1 { $code = 'Summit Ridge' }
                2 { if ($mobile -or $apu) { $code = 'Raven Ridge' } else { $code = 'Pinnacle Ridge' } }
                3 { if ($mobile -or $apu) { $code = 'Picasso' } else { $code = 'Matisse' } }
                4 { $code = 'Renoir' }
                5 {
                    if ($sfx -eq 'U' -and @('5300', '5500', '5700') -contains $num) { $code = 'Lucienne' }
                    elseif ($mobile -or $apu) { $code = 'Cezanne' }
                    elseif ($num -eq '5500' -or ($num -eq '5700' -and -not $sfx)) { $code = 'Cezanne' }
                    else { $code = 'Vermeer' }
                }
                6 { $code = 'Rembrandt' }
                7 {
                    if ($sfx -match '^HX') { $code = 'Dragon Range' }
                    elseif ($mobile) {
                        if ($tail -eq '20') { $code = 'Mendocino' }
                        elseif ($tail -eq '30') { $code = 'Barcelo' }
                        elseif ($tail -eq '35' -or $tail -eq '36') { $code = 'Rembrandt' }
                        elseif ($tail -eq '40' -or $tail -eq '45') { $code = 'Phoenix' }
                    } else { $code = 'Raphael' }
                }
                8 { if ($mobile) { $code = 'Hawk Point' } else { $code = 'Phoenix' } }
                9 { if ($sfx -match '^HX') { $code = 'Fire Range' } elseif (-not $mobile) { $code = 'Granite Ridge' } }
            }
        }
        if ($code) { return ('{0} ({1})' -f $code, $zen[$code]) }
    }
    return ''
}
function Get-QuickRows {
    $cs   = Get-CimSafe Win32_ComputerSystem | Select-Object -First 1
    $bios = Get-CimSafe Win32_BIOS           | Select-Object -First 1
    $bb   = Get-CimSafe Win32_BaseBoard      | Select-Object -First 1
    $os   = Get-CimSafe Win32_OperatingSystem | Select-Object -First 1
    $cpus = @(Get-CimSafe Win32_Processor)

    $cpuText = ''
    if ($cpus.Count -gt 0) {
        $cores   = ($cpus | Measure-Object -Property NumberOfCores -Sum).Sum
        $threads = ($cpus | Measure-Object -Property NumberOfLogicalProcessors -Sum).Sum
        $cpuText = (([string]$cpus[0].Name) -replace '\s+', ' ').Trim()
        if ($cores -and $threads) { $cpuText += ('  ({0} cores / {1} threads)' -f $cores, $threads) }
    }
    $biosDate = ''
    if ($bios -and $bios.ReleaseDate) { $biosDate = '(' + $bios.ReleaseDate.ToString('yyyy-MM-dd') + ')' }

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
    $total = ''
    if ($cs) { $total = ('{0} GB' -f [math]::Round($cs.TotalPhysicalMemory / 1GB)) }

    $rows = New-Object Collections.Generic.List[object]
    $rows.Add((New-InfoRow 'Computer name' $env:COMPUTERNAME))
    $rows.Add((New-InfoRow 'Model' (Join-Text @($cs.Manufacturer, $cs.Model))))
    $rows.Add((New-InfoRow 'Serial number' $bios.SerialNumber))
    $rows.Add((New-InfoRow 'BIOS' (Join-Text @($bios.SMBIOSBIOSVersion, $biosDate))))
    $rows.Add((New-InfoRow 'Motherboard' (Join-Text @($bb.Manufacturer, $bb.Product))))
    $rows.Add((New-InfoRow 'Processor' $cpuText))
    $rows.Add((New-InfoRow 'Memory' $total))
    $rows.Add((New-InfoRow 'Windows' $caption))
    $rows.Add((New-InfoRow 'Version' $versionText))
    $rows.Add((New-InfoRow 'Installed' $installed))
    try {
        $nets = New-Object System.Collections.ArrayList
        foreach ($nic in [Net.NetworkInformation.NetworkInterface]::GetAllNetworkInterfaces()) {
            $nt = [string]$nic.NetworkInterfaceType
            if ($nt -ne 'Ethernet' -and $nt -ne 'Wireless80211' -and $nt -ne 'GigabitEthernet' -and $nt -ne 'FastEthernetT') { continue }
            $desc = [string]$nic.Description
            if ($desc -match 'Virtual|VMware|VirtualBox|Hyper-V|Loopback|Pseudo|WAN Miniport|TAP-|Bluetooth|Wintun|vEthernet') { continue }
            $mac = Format-MacText $nic.GetPhysicalAddress()
            if (-not $mac) { continue }
            $state = 'Not connected'
            if ([string]$nic.OperationalStatus -eq 'Up') { $state = 'Connected' }
            $ipText = ''
            if ($state -eq 'Connected') {
                try { foreach ($u in $nic.GetIPProperties().UnicastAddresses) { if ([string]$u.Address.AddressFamily -eq 'InterNetwork') { $ipText = '  ' + $u.Address.ToString(); break } } } catch { }
            }
            $kindName = 'Ethernet'
            if ($nt -eq 'Wireless80211') { $kindName = 'Wi-Fi' }
            [void]$nets.Add(('{0} {1}  MAC {2}  {3}{4}' -f $kindName, ($desc -replace '/', '-'), $mac, $state, $ipText))
        }
        if ($nets.Count -gt 0) { $rows.Add((New-InfoRow 'Network adapters' ($nets.ToArray() -join ' / '))) }
    } catch { }
    try {
        $code = ''
        if ($cpus.Count -gt 0) { $code = Get-CpuCodename ([string]$cpus[0].Name) }
        if ($code) { $rows.Add((New-InfoRow 'Codename' $code)) }
        if ($cpus.Count -gt 0) {
            $c0 = $cpus[0]
            if ($c0.MaxClockSpeed) { $rows.Add((New-InfoRow 'Max speed' ('{0:N2} GHz' -f ([double]$c0.MaxClockSpeed / 1000)))) }
            $cache = @()
            if ($c0.L2CacheSize) { $cache += ('L2 {0:N1} MB' -f ([double]$c0.L2CacheSize / 1024)) }
            if ($c0.L3CacheSize) { $cache += ('L3 {0:N0} MB' -f ([double]$c0.L3CacheSize / 1024)) }
            if ($cache.Count -gt 0) { $rows.Add((New-InfoRow 'Cache' ($cache -join ',  '))) }
            if ($c0.SocketDesignation) { $rows.Add((New-InfoRow 'Socket' $c0.SocketDesignation)) }
            $virt = 'Unknown'
            if ($null -ne $c0.VirtualizationFirmwareEnabled) { if ($c0.VirtualizationFirmwareEnabled) { $virt = 'On' } else { $virt = 'Off (turn it on in the BIOS if needed)' } }
            $rows.Add((New-InfoRow 'Virtualization' $virt))
        }
    } catch { }
    try {
        $boot = ''
        $pe = (Get-ItemProperty 'HKLM:\SYSTEM\CurrentControlSet\Control' -Name PEFirmwareType -ErrorAction Stop).PEFirmwareType
        if ($pe -eq 2) { $boot = 'UEFI' } elseif ($pe -eq 1) { $boot = 'Legacy BIOS' }
        if ($boot) { $rows.Add((New-InfoRow 'Boot mode' $boot)) }
        $sb = 'Not available'
        if ($boot -eq 'Legacy BIOS') { $sb = 'Not supported (Legacy BIOS)' }
        else {
            try { if ((Get-ItemProperty 'HKLM:\SYSTEM\CurrentControlSet\Control\SecureBoot\State' -Name UEFISecureBootEnabled -ErrorAction Stop).UEFISecureBootEnabled -eq 1) { $sb = 'On' } else { $sb = 'Off' } } catch { }
        }
        $rows.Add((New-InfoRow 'Secure Boot' $sb))
    } catch { }
    try {
        $rows.Add((New-InfoRow 'User' $env:USERNAME))
        if ($cs) {
            if ($cs.PartOfDomain) { $rows.Add((New-InfoRow 'Domain' ('Domain: ' + $cs.Domain))) } else { $rows.Add((New-InfoRow 'Domain' ('Workgroup: ' + $cs.Domain))) }
        }
        $rows.Add((New-InfoRow 'Time zone' ([TimeZoneInfo]::Local.DisplayName)))
        if ($os -and $os.LastBootUpTime) { $rows.Add((New-InfoRow 'Last boot' $os.LastBootUpTime.ToString('yyyy-MM-dd HH:mm'))) }
    } catch { }
    return $rows.ToArray()
}
function Get-SlowRows {
    $ramTypes = @{ 20 = 'DDR'; 21 = 'DDR2'; 24 = 'DDR3'; 26 = 'DDR4'; 34 = 'DDR5'; 29 = 'LPDDR3'; 30 = 'LPDDR4'; 35 = 'LPDDR5' }
    $cs = Get-CimSafe Win32_ComputerSystem | Select-Object -First 1
    $memory = ''
    if ($cs) { $memory = ('{0} GB' -f [math]::Round($cs.TotalPhysicalMemory / 1GB)) }
    $modules = @(Get-CimSafe Win32_PhysicalMemory)
    if ($modules.Count -gt 0) {
        $sizes = ($modules | ForEach-Object { '{0} GB' -f [math]::Round($_.Capacity / 1GB) }) -join ' + '
        $type = $ramTypes[[int]$modules[0].SMBIOSMemoryType]
        $speed = $modules[0].ConfiguredClockSpeed
        if (-not $speed) { $speed = $modules[0].Speed }
        $speedText = ''
        if ($speed) { $speedText = ('{0} MHz' -f $speed) }
        $memory = ('{0}  ({1})' -f $memory, (Join-Text @($sizes, (Join-Text @($type, $speedText))) ', '))
    }

    $disks = @()
    foreach ($d in (Get-CimSafe Win32_DiskDrive)) {
        if ([string]$d.InterfaceType -eq 'USB') { continue }                 # internal drives only
        $kind = ''
        $id = ([string]$d.Model + ' ' + [string]$d.PNPDeviceID)
        if ($id -match 'NVMe') { $kind = 'NVMe' }
        if ($id -match 'SSD') { $kind = Join-Text @($kind, 'SSD') }
        $disks += ('{0}  ({1})' -f (Get-OrNA $d.Model), (Join-Text @($kind, (Format-Size $d.Size)) ', '))
    }
    $gpus = @(Get-CimSafe Win32_VideoController | ForEach-Object { $_.Name })

    $rows = New-Object Collections.Generic.List[object]
    $rows.Add((New-InfoRow 'Memory' $memory))
    $rows.Add((New-InfoRow 'Storage' ($disks -join "`n")))
    $rows.Add((New-InfoRow 'Graphics' ($gpus -join "`n")))
    try {
        $tpmText = 'Not found'
        $tpm = Get-CimInstance -Namespace 'root\cimv2\Security\MicrosoftTpm' -ClassName Win32_Tpm -ErrorAction Stop | Select-Object -First 1
        if ($tpm) {
            $ver = (([string]$tpm.SpecVersion) -split ',')[0].Trim()
            $tpmText = ('TPM {0}' -f $ver)
            if ($tpm.IsEnabled_InitialValue -eq $false) { $tpmText += ' (switched off)' }
        }
        $rows.Add((New-InfoRow 'TPM' $tpmText))
    } catch { $rows.Add((New-InfoRow 'TPM' 'Could not be read')) }
    return $rows.ToArray()
}
function Format-Gb {
    param([double]$Bytes)
    $gb = $Bytes / 1GB
    if ($gb -ge 1000) { return ('{0:N1} TB' -f ($gb / 1024)) }
    if ($gb -ge 100) { return ('{0:N0} GB' -f $gb) }
    return ('{0:N1} GB' -f $gb)
}
function Get-BatteryType {
    # "Lithium-ion", "Lithium polymer" ... or an empty text when the battery does not say.
    param($Battery)
    $text = ''
    try {
        $d = Get-CimInstance -Namespace 'root\wmi' -ClassName BatteryStaticData -ErrorAction Stop | Select-Object -First 1
        if ($d -and $d.Chemistry) {
            $raw = $d.Chemistry
            if ($raw -is [array]) { $raw = [Text.Encoding]::ASCII.GetString([byte[]]$raw) }
            $text = ([string]$raw).Trim([char]0, ' ').ToUpper()
        }
    } catch { }
    switch -Regex ($text) {
        '^(LION|LI-ION|LI ION)$' { return 'Lithium-ion' }
        '^(LIP|LIPO|LIPOLY|LI-POLY|LI-P)$' { return 'Lithium polymer' }
        '^NIMH$' { return 'Nickel-metal hydride' }
        '^NICD$' { return 'Nickel-cadmium' }
        '^PBAC$' { return 'Lead acid' }
    }
    if ($text) { return $text }
    try {
        $names = @{ 3 = 'Lead acid'; 4 = 'Nickel-cadmium'; 5 = 'Nickel-metal hydride'; 6 = 'Lithium-ion'; 7 = 'Zinc air'; 8 = 'Lithium polymer' }
        $code = [int]$Battery.Chemistry
        if ($names.ContainsKey($code)) { return $names[$code] }
    } catch { }
    return ''
}
function Get-BatteryCapacity {
    # Full-charge and design capacity in mWh. Tries four sources, because different PCs answer different ones.
    $full = 0.0; $design = 0.0; $how = ''
    try {
        $f = Get-CimInstance -Namespace 'root\wmi' -ClassName BatteryFullChargedCapacity -ErrorAction Stop | Select-Object -First 1
        $d = Get-CimInstance -Namespace 'root\wmi' -ClassName BatteryStaticData -ErrorAction Stop | Select-Object -First 1
        if ($f) { $full = [double]$f.FullChargedCapacity }
        if ($d) { $design = [double]$d.DesignedCapacity }
        if ($full -gt 0 -and $design -gt 0) { $how = 'Windows (WMI)' }
    } catch { }
    if ($full -le 0 -or $design -le 0) {
        try {
            $f = Get-WmiObject -Namespace 'root\wmi' -Class BatteryFullChargedCapacity -ErrorAction Stop | Select-Object -First 1
            $d = Get-WmiObject -Namespace 'root\wmi' -Class BatteryStaticData -ErrorAction Stop | Select-Object -First 1
            if ($f) { $full = [double]$f.FullChargedCapacity }
            if ($d) { $design = [double]$d.DesignedCapacity }
            if ($full -gt 0 -and $design -gt 0) { $how = 'Windows (legacy WMI)' }
        } catch { }
    }
    if ($full -le 0 -or $design -le 0) {
        try {
            $b = Get-CimSafe Win32_Battery | Select-Object -First 1
            if ($b -and [double]$b.DesignCapacity -gt 0 -and [double]$b.FullChargeCapacity -gt 0) { $design = [double]$b.DesignCapacity; $full = [double]$b.FullChargeCapacity; $how = 'battery info' }
        } catch { }
    }
    if ($full -le 0 -or $design -le 0) {
        $report = Join-Path ([IO.Path]::GetTempPath()) ('bs-battery-' + [guid]::NewGuid().ToString('N').Substring(0, 8) + '.xml')
        try {
            $null = & powercfg.exe /batteryreport /output $report /xml 2>&1
            if (Test-Path -LiteralPath $report) {
                $doc = New-Object Xml.XmlDocument
                $doc.Load($report)
                $n1 = $doc.SelectSingleNode("//*[local-name()='DesignCapacity']")
                $n2 = $doc.SelectSingleNode("//*[local-name()='FullChargeCapacity']")
                if ($n1 -and $n2) { $design = [double]$n1.InnerText; $full = [double]$n2.InnerText; $how = 'powercfg report' }
            }
        } catch { } finally { Remove-Item -LiteralPath $report -Force -ErrorAction SilentlyContinue }
    }
    if ($full -gt 0 -and $design -gt 0) { return @{ Full = $full; Design = $design; How = $how } }
    return $null
}
function Get-BatteryCycles {
    # Charge cycles, when the battery reports them. 0 = not reported.
    $n = 0
    try {
        $c = Get-CimInstance -Namespace 'root\wmi' -ClassName BatteryCycleCount -ErrorAction Stop | Select-Object -First 1
        if ($c) { $n = [int]$c.CycleCount }
    } catch { }
    return $n
}
function Get-HealthRows {
    # The Home page's health tiles. One "H.xxx" row each, value = "number|text". Every check is on its own, so one failure skips only that tile.
    $rows = New-Object Collections.Generic.List[object]
    try {
        $drive = [string]$env:SystemDrive
        $ld = $null
        foreach ($d in (Get-CimSafe Win32_LogicalDisk)) { if ([string]$d.DeviceID -eq $drive) { $ld = $d } }
        if ($ld -and $ld.Size) {
            $used = [int][math]::Round(100 * ([double]$ld.Size - [double]$ld.FreeSpace) / [double]$ld.Size)
            $rows.Add((New-InfoRow 'H.Disk' ('{0}|{1} free of {2} ({3})' -f $used, (Format-Gb $ld.FreeSpace), (Format-Gb $ld.Size), $drive)))
        }
    } catch { }
    try {
        $os = Get-CimSafe Win32_OperatingSystem | Select-Object -First 1
        if ($os -and $os.TotalVisibleMemorySize) {
            $total = [double]$os.TotalVisibleMemorySize * 1KB
            $free = [double]$os.FreePhysicalMemory * 1KB
            $pct = [int][math]::Round(100 * ($total - $free) / $total)
            $rows.Add((New-InfoRow 'H.RAM' ('{0}|{1} used of {2}' -f $pct, (Format-Gb ($total - $free)), (Format-Gb $total))))
        }
        if ($os -and $os.LastBootUpTime) {
            $span = (Get-Date) - $os.LastBootUpTime
            $upText = ('Up {0} h' -f [int]$span.TotalHours)
            if ($span.TotalHours -ge 48) { $upText = ('Up {0} days' -f [int]$span.TotalDays) }
            $rows.Add((New-InfoRow 'H.Uptime' ('{0}|{1}' -f [int]$span.TotalHours, $upText)))
        }
    } catch { }
    try {
        $pending = 0
        foreach ($key in @('HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Component Based Servicing\RebootPending', 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\WindowsUpdate\Auto Update\RebootRequired')) {
            if (Test-Path -LiteralPath $key) { $pending = 1 }
        }
        $text = 'Nothing waiting'
        if ($pending -eq 1) { $text = 'Windows is waiting for a restart' }
        $rows.Add((New-InfoRow 'H.Reboot' ('{0}|{1}' -f $pending, $text)))
    } catch { }
    try {
        $bat = @(Get-CimSafe Win32_Battery)
        if ($bat.Count -eq 0) { $rows.Add((New-InfoRow 'H.Battery' '-1||No battery (desktop PC)')) }
        else {
            $charge = 'n/a'
            if ($bat[0].EstimatedChargeRemaining -ne $null) { $charge = [string][int]$bat[0].EstimatedChargeRemaining }
            $type = Get-BatteryType $bat[0]
            $cap = Get-BatteryCapacity
            if ($cap -and $cap.Design -gt 0 -and $cap.Full -gt 0) {
                $health = [int][math]::Round(100 * $cap.Full / $cap.Design)
                if ($health -gt 100) { $health = 100 }
                $rows.Add((New-InfoRow 'H.Battery' ('{0}|{1}|Holds {2:N0} of {3:N0} mWh when new  (charge {4}%, read via {5})' -f $health, $type, $cap.Full, $cap.Design, $charge, $cap.How)))
            } else { $rows.Add((New-InfoRow 'H.Battery' ('-2|{0}|This battery does not report its capacity to Windows' -f $type))) }
        }
    } catch { }
    try {
        if (@(Get-CimSafe Win32_Battery).Count -gt 0) {
            $cycles = Get-BatteryCycles
            $cycleText = 'Not reported by this battery'
            if ($cycles -gt 0) { $cycleText = ('{0} charge cycles' -f $cycles) }
            $rows.Add((New-InfoRow 'H.BatCycles' ('{0}|{1}' -f $cycles, $cycleText)))
        }
    } catch { }
    try {
        $physical = @(Get-PhysicalDisk -ErrorAction Stop)
        if ($physical.Count -gt 0) {
            $parts = New-Object System.Collections.ArrayList
            foreach ($d in $physical) {
                $kind = [string]$d.MediaType
                if (-not $kind -or $kind -eq 'Unspecified') { $kind = 'Disk' }
                if ([string]$d.BusType -eq 'NVMe') { $kind = 'NVMe SSD' }
                [void]$parts.Add(('{0} ({1}, {2}, {3})' -f ([string]$d.FriendlyName).Trim(), $kind, (Format-Gb $d.Size), [string]$d.HealthStatus))
            }
            $rows.Add((New-InfoRow 'H.Disks' ('{0}|{1}' -f $physical.Count, ($parts.ToArray() -join ' ;; '))))
        }
    } catch { }
    try {
        $mods = @(Get-CimSafe Win32_PhysicalMemory)
        if ($mods.Count -gt 0) {
            $codes = @{ 20 = 'DDR'; 21 = 'DDR2'; 24 = 'DDR3'; 26 = 'DDR4'; 27 = 'LPDDR'; 28 = 'LPDDR2'; 29 = 'LPDDR3'; 30 = 'LPDDR4'; 34 = 'DDR5'; 35 = 'LPDDR5' }
            $kind = ''
            $code = [int]$mods[0].SMBIOSMemoryType
            if ($codes.ContainsKey($code)) { $kind = $codes[$code] }
            $speed = [int]$mods[0].ConfiguredClockSpeed
            if ($speed -le 0) { $speed = [int]$mods[0].Speed }
            $label = $kind
            if ($speed -gt 0) { $label = (($kind + ' ' + $speed + ' MHz').Trim()) }
            if (-not $label) { $label = 'Installed memory' }
            $slots = ('{0} modules' -f $mods.Count)
            $array = Get-CimSafe Win32_PhysicalMemoryArray | Select-Object -First 1
            if ($array -and [int]$array.MemoryDevices -gt 0) { $slots = ('{0} of {1} slots' -f $mods.Count, [int]$array.MemoryDevices) }
            $rows.Add((New-InfoRow 'H.RamInfo' ('{0}|{1}|{2}' -f $mods.Count, $label, $slots)))
        }
    } catch { }
    $sataUsed = 0
    $nvmeUsed = 0
    try {
        # Storage totals: internal disks only (USB sticks and cards are counted apart). Bus type tells SATA from NVMe.
        $pd = @(Get-PhysicalDisk -ErrorAction Stop)
        $cSsd = 0; $cHdd = 0; $cOth = 0; $cUsb = 0; $cInternal = 0; $bytes = 0.0
        foreach ($d in $pd) {
            $bus = [string]$d.BusType
            $media = [string]$d.MediaType
            if ($bus -eq 'USB' -or $bus -eq 'SD' -or $bus -eq 'MMC') { $cUsb++; continue }
            $cInternal++
            $bytes += [double]$d.Size
            if ($bus -eq 'NVMe') { $nvmeUsed++; $cSsd++ }
            elseif ($media -eq 'SSD') { $cSsd++ }
            elseif ($media -eq 'HDD') { $cHdd++ }
            else { $cOth++ }
            if ($bus -eq 'SATA' -or $bus -eq 'ATA') { $sataUsed++ }
        }
        if ($pd.Count -gt 0) {
            $rows.Add((New-InfoRow 'H.Storage' ('{0}|{1}|{2}|{3}|{4}|{5}|{6}|{7}' -f $cInternal, $cSsd, $cHdd, $cOth, $nvmeUsed, $sataUsed, $cUsb, (Format-Gb $bytes))))
        }
    } catch { }
    try {
        # Memory slots (from the BIOS): every module listed is a filled slot, the memory array says how many slots the board has.
        $mods = @(Get-CimSafe Win32_PhysicalMemory)
        $arrays = @(Get-CimSafe Win32_PhysicalMemoryArray)
        $slotTotal = 0
        $maxKb = 0.0
        foreach ($a in $arrays) {
            if ($arrays.Count -gt 1 -and [int]$a.Use -ne 3) { continue }
            $slotTotal += [int]$a.MemoryDevices
            if ($a.MaxCapacityEx) { $maxKb += [double]$a.MaxCapacityEx } elseif ($a.MaxCapacity) { $maxKb += [double]$a.MaxCapacity }
        }
        if ($slotTotal -le 0) { foreach ($a in $arrays) { $slotTotal += [int]$a.MemoryDevices } }
        if ($mods.Count -gt 0) {
            if ($slotTotal -lt $mods.Count) { $slotTotal = $mods.Count }
            # A laptop's BIOS often lists more memory slots than the board has, and soldered memory is not a slot at all.
            $isLaptop = $false
            try {
                $enc = Get-CimSafe Win32_SystemEnclosure | Select-Object -First 1
                if ($enc) { foreach ($ct in @($enc.ChassisTypes)) { if (@(8, 9, 10, 11, 12, 14, 18, 21, 30, 31, 32) -contains [int]$ct) { $isLaptop = $true } } }
                if (-not $isLaptop -and @(Get-CimSafe Win32_Battery).Count -gt 0) { $isLaptop = $true }
            } catch { }
            $soldered = 0
            $installed = 0.0
            $detail = New-Object System.Collections.ArrayList
            foreach ($m in $mods) {
                $installed += [double]$m.Capacity
                $isSold = $false
                $loc = (([string]$m.DeviceLocator) + ' ' + ([string]$m.BankLabel))
                $ff = [int]$m.FormFactor
                $mt = [int]$m.SMBIOSMemoryType
                if ($loc -match 'onboard|on-board|on board|soldered|memory ?down|system board') { $isSold = $true }
                elseif (@(2, 3, 4, 5, 9, 10, 14, 15, 16, 17, 18, 19, 20, 21, 22, 23) -contains $ff) { $isSold = $true }
                elseif (@(27, 28, 29, 30, 35) -contains $mt -and $ff -ne 12 -and $ff -ne 8) { $isSold = $true }
                if ($isSold) { $soldered++ }
                $where = [string]$m.DeviceLocator
                if (-not $where.Trim()) { $where = [string]$m.BankLabel }
                $speed = [int]$m.ConfiguredClockSpeed
                if ($speed -le 0) { $speed = [int]$m.Speed }
                $line = ('{0}: {1}' -f $where.Trim(), (Format-Gb ([double]$m.Capacity)))
                if ($isSold) { $line += ' (soldered)' }
                if ($speed -gt 0) { $line += (' {0} MHz' -f $speed) }
                $maker = ([string]$m.Manufacturer).Trim()
                if ($maker -match '^[A-Za-z]' -and $maker -notmatch '^(Unknown|Undefined|Manufacturer)') { $line += (' ' + $maker) }
                [void]$detail.Add(($line -replace '[\|\r\n]', ' '))
            }
            $maxText = ''
            if ($maxKb -gt 0) { $maxText = ('{0} GB' -f [math]::Round($maxKb / 1048576)) }
            $flags = New-Object System.Collections.ArrayList
            if ($isLaptop) { [void]$flags.Add('L') }
            if ($soldered -gt 0) { [void]$flags.Add(('S' + $soldered)) }
            $rows.Add((New-InfoRow 'H.RamSlots' ('{0}|{1}|{2}|{3}|{4}|{5}' -f $mods.Count, $slotTotal, (Format-Gb $installed), $maxText, ($flags.ToArray() -join ','), ($detail.ToArray() -join ' ;; '))))
        }
    } catch { }
    try {
        # SATA ports and M.2 / PCIe slots. Windows cannot see an empty socket by itself, so this only uses what the BIOS lists
        # (-1 = the BIOS does not list them).
        $sataTotal = -1
        $ports = @(Get-CimSafe Win32_PortConnector | Where-Object { (([string]$_.InternalReferenceDesignator) + ' ' + ([string]$_.ExternalReferenceDesignator)) -match 'SATA' })
        if ($ports.Count -gt 0 -and $ports.Count -ge $sataUsed) { $sataTotal = $ports.Count }
        $m2Total = -1; $m2Free = 0; $m2Used = 0; $pcieTotal = -1; $pcieFree = 0
        $slots = @(Get-CimSafe Win32_SystemSlot)
        if ($slots.Count -gt 0) {
            $m2 = @($slots | Where-Object { (([string]$_.SlotDesignation) + ' ' + ([string]$_.Tag)) -match 'M\.?2|M-?Key|NVMe' })
            $pcie = @($slots | Where-Object { (([string]$_.SlotDesignation) + ' ' + ([string]$_.Tag)) -match 'PCI' -and (([string]$_.SlotDesignation) + ' ' + ([string]$_.Tag)) -notmatch 'M\.?2|M-?Key|NVMe' })
            if ($m2.Count -gt 0) {
                $m2Total = $m2.Count
                $m2Free = @($m2 | Where-Object { [int]$_.CurrentUsage -eq 3 }).Count
                $m2Used = @($m2 | Where-Object { [int]$_.CurrentUsage -eq 4 }).Count
            }
            if ($pcie.Count -gt 0) {
                $pcieTotal = $pcie.Count
                $pcieFree = @($pcie | Where-Object { [int]$_.CurrentUsage -eq 3 }).Count
            }
        }
        $rows.Add((New-InfoRow 'H.Ports' ('1|{0}|{1}|{2}|{3}|{4}|{5}|{6}' -f $sataTotal, $sataUsed, $m2Total, $m2Free, $m2Used, $pcieTotal, $pcieFree)))
    } catch { }
    try {
        # devices Windows has no working driver for (disabled, disconnected and not-present devices are not counted)
        $bad = @(Get-CimInstance -ClassName Win32_PnPEntity -Filter 'ConfigManagerErrorCode <> 0' -ErrorAction Stop | Where-Object { @(22, 24, 45) -notcontains [int]$_.ConfigManagerErrorCode })
        $list = New-Object System.Collections.ArrayList
        foreach ($dev in @($bad | Select-Object -First 12)) {
            $hw = ''
            if ([string]$dev.DeviceID -match '(VEN_[0-9A-F]{4}&DEV_[0-9A-F]{4}|VID_[0-9A-F]{4}&PID_[0-9A-F]{4})') { $hw = ' ' + $Matches[1] }
            $nm = ([string]$dev.Name).Trim()
            if (-not $nm) { $nm = 'Unknown device' }
            [void]$list.Add((('{0} (code {1}){2}' -f $nm, [int]$dev.ConfigManagerErrorCode, $hw) -replace '[\|\r\n]', ' '))
        }
        $rows.Add((New-InfoRow 'H.Drivers' ('{0}|{1}' -f $bad.Count, ($list.ToArray() -join ' ;; '))))
    } catch { }
    try {
        $ping = New-Object Net.NetworkInformation.Ping
        $reply = $ping.Send('1.1.1.1', 1500)
        if ($reply.Status -eq [Net.NetworkInformation.IPStatus]::Success) { $rows.Add((New-InfoRow 'H.Net' ('{0}|Reply from the internet in {0} ms' -f [int]$reply.RoundtripTime))) }
        else { $rows.Add((New-InfoRow 'H.Net' '-1|No reply from the internet')) }
    } catch { $rows.Add((New-InfoRow 'H.Net' '-1|No reply from the internet')) }
    try {
        $wg = 0
        if (Get-Command winget -ErrorAction SilentlyContinue) { $wg = 1 }
        elseif (Test-Path -LiteralPath (Join-Path $env:LOCALAPPDATA 'Microsoft\WindowsApps\winget.exe')) { $wg = 1 }
        $text = 'Not found on this PC'
        if ($wg -eq 1) { $text = 'Package manager is available' }
        $rows.Add((New-InfoRow 'H.Winget' ('{0}|{1}' -f $wg, $text)))
    } catch { }
    try {
        $lic = Get-CimInstance -ClassName SoftwareLicensingProduct -Filter "ApplicationId='55c92734-d682-4d71-983e-d6ec3f16059f' AND PartialProductKey IS NOT NULL" -ErrorAction Stop | Select-Object -First 1
        if ($lic) {
            if ([int]$lic.LicenseStatus -eq 1) { $rows.Add((New-InfoRow 'H.Activation' ('1|Key type: {0}' -f (Get-OrNA $lic.ProductKeyChannel)))) }
            else { $rows.Add((New-InfoRow 'H.Activation' ('0|Licence status {0}' -f [int]$lic.LicenseStatus))) }
        }
    } catch { }
    try {
        # The screen's current mode and a few facts about the panel (cheap). The list of refresh rates is read apart (Get-DisplayModeRows), so Home never waits for it.
        $vc = @(Get-CimSafe Win32_VideoController | Where-Object { [int]$_.CurrentHorizontalResolution -gt 0 })
        if ($vc.Count -gt 0) {
            $inch = 0.0
            $mon = ''
            try {
                $bp = Get-CimInstance -Namespace 'root\wmi' -ClassName WmiMonitorBasicDisplayParams -ErrorAction Stop | Select-Object -First 1
                if ($bp -and [int]$bp.MaxHorizontalImageSize -gt 0) { $inch = [math]::Round([math]::Sqrt([math]::Pow([double]$bp.MaxHorizontalImageSize, 2) + [math]::Pow([double]$bp.MaxVerticalImageSize, 2)) / 2.54, 1) }
            } catch { }
            try {
                $mid = Get-CimInstance -Namespace 'root\wmi' -ClassName WmiMonitorID -ErrorAction Stop | Select-Object -First 1
                if ($mid) {
                    $mon = (-join (@($mid.UserFriendlyName) | Where-Object { [int]$_ -gt 0 } | ForEach-Object { [char][int]$_ })).Trim()
                    if (-not $mon) { $mon = (-join (@($mid.ManufacturerName) | Where-Object { [int]$_ -gt 0 } | ForEach-Object { [char][int]$_ })).Trim() }
                }
            } catch { }
            $dpi = 0
            try { $dpi = [int](Get-ItemProperty -LiteralPath 'HKCU:\Control Panel\Desktop\WindowMetrics' -Name AppliedDPI -ErrorAction Stop).AppliedDPI } catch { }
            if ($dpi -le 0) { try { $dpi = [int](Get-ItemProperty -LiteralPath 'HKCU:\Control Panel\Desktop' -Name LogPixels -ErrorAction Stop).LogPixels } catch { } }
            $scale = 0
            if ($dpi -gt 0) { $scale = [int][math]::Round($dpi * 100 / 96) }
            $gpuName = (([string]$vc[0].Name).Trim() -replace '\|', ' ')
            $monName = ($mon -replace '\|', ' ')
            $rows.Add((New-InfoRow 'H.Display' ('{0}|{1}|{2}|{3}|{4}|{5}|{6}|{7}|{8}' -f [int]$vc[0].CurrentRefreshRate, [int]$vc[0].CurrentHorizontalResolution, [int]$vc[0].CurrentVerticalResolution, $gpuName, [int]$vc[0].CurrentBitsPerPixel, $inch, $monName, $scale, [int]$vc[0].MaxRefreshRate)))
        }
    } catch { }
    return $rows.ToArray()
}
function Save-InfoRows {
    # One "Label<TAB>Value" line per detail, written to a temp name and renamed, so the window never reads half a file.
    param($Rows, [string]$Path)
    $out = New-Object System.Collections.ArrayList
    for ($i = 0; $i -lt $Rows.Count; $i++) {
        [void]$out.Add(([string]$Rows[$i].Label) + "`t" + (([string]$Rows[$i].Value) -replace '\s*\r?\n\s*', ' / '))
    }
    [IO.File]::WriteAllLines($Path + '.tmp', [string[]]$out.ToArray(), (New-Object Text.UTF8Encoding($false)))
    Move-Item -LiteralPath ($Path + '.tmp') -Destination $Path -Force
}
function Save-ChecklistRows {
    # The post-setup checklist: slower or on-demand facts. The file is rewritten after every item, so the window fills the list as answers arrive.
    # Row value = "state|text"   state 1 = fine, 0 = look at it, 2 = information only, -1 = could not be read.
    param([string]$Path)
    $rows = New-Object Collections.Generic.List[object]
    $put = {
        param($Label, $State, $Text)
        $row = New-InfoRow $Label ('{0}|{1}' -f $State, $Text)
        $at = -1
        for ($i = 0; $i -lt $rows.Count; $i++) { if ($rows[$i].Label -eq $Label) { $at = $i } }
        if ($at -ge 0) { $rows[$at] = $row } else { $rows.Add($row) }
        Save-InfoRows $rows.ToArray() $Path
    }
    & $put 'C.Updates' -1 'Checking Windows Update (this can take a minute)...'
    try { & $put 'C.Name' 2 ([string]$env:COMPUTERNAME) } catch { }
    try {
        $tz = Get-TimeZone
        & $put 'C.Time' 2 ('{0}   (now {1})' -f $tz.DisplayName, (Get-Date).ToString('yyyy-MM-dd HH:mm'))
    } catch { & $put 'C.Time' -1 'Not readable' }
    try {
        $scheme = (& powercfg.exe /getactivescheme 2>&1 | Out-String)
        if ($scheme -match '\(([^)]+)\)') { & $put 'C.Power' 2 $Matches[1] } else { & $put 'C.Power' -1 'Not readable' }
    } catch { & $put 'C.Power' -1 'Not readable' }
    try {
        $prog = [string](Get-ItemProperty -LiteralPath 'HKCU:\Software\Microsoft\Windows\Shell\Associations\UrlAssociations\https\UserChoice' -ErrorAction Stop).ProgId
        $name = $prog
        if ($prog -match 'Chrome') { $name = 'Google Chrome' }
        elseif ($prog -match 'MSEdge') { $name = 'Microsoft Edge' }
        elseif ($prog -match 'Firefox') { $name = 'Mozilla Firefox' }
        elseif ($prog -match 'Brave') { $name = 'Brave' }
        elseif ($prog -match 'Opera') { $name = 'Opera' }
        & $put 'C.Browser' 2 $name
    } catch { & $put 'C.Browser' 2 'Not chosen yet (Windows will ask the first time)' }
    try {
        $mp = Get-MpComputerStatus -ErrorAction Stop
        if ($mp.RealTimeProtectionEnabled) { & $put 'C.Defender' 1 ('Windows Security is on (signatures {0} day(s) old)' -f [int]$mp.AntivirusSignatureAge) }
        else {
            $others = @(Get-CimInstance -Namespace 'root\SecurityCenter2' -ClassName AntiVirusProduct -ErrorAction SilentlyContinue | ForEach-Object { [string]$_.displayName } | Where-Object { $_ -and $_ -notmatch 'Windows Defender' })
            if ($others.Count -gt 0) { & $put 'C.Defender' 2 ('Another antivirus is in charge: ' + ($others -join ', ')) }
            else { & $put 'C.Defender' 0 'Real-time protection is OFF' }
        }
    } catch { & $put 'C.Defender' -1 'Not readable (another antivirus may manage it)' }
    try {
        $out = (& manage-bde.exe -status $env:SystemDrive 2>&1 | Out-String)
        if ($out -match 'Protection Status:\s*(.+)') {
            $state = $Matches[1].Trim()
            if ($state -match 'On') { & $put 'C.BitLocker' 2 'ON for the system drive - make sure the recovery key is saved' }
            else { & $put 'C.BitLocker' 2 'Off for the system drive' }
        } elseif ($out -match 'administrator|denied|elevat') { & $put 'C.BitLocker' -1 'Needs administrator rights to read' }
        else { & $put 'C.BitLocker' -1 'Not available on this edition of Windows' }
    } catch { & $put 'C.BitLocker' -1 'Not readable' }
    try {
        $session = New-Object -ComObject Microsoft.Update.Session
        $found = $session.CreateUpdateSearcher().Search('IsInstalled=0 and IsHidden=0')
        $n = [int]$found.Updates.Count
        if ($n -eq 0) { & $put 'C.Updates' 1 'Windows is up to date' }
        else {
            $titles = New-Object System.Collections.ArrayList
            for ($i = 0; $i -lt [Math]::Min($n, 6); $i++) { [void]$titles.Add(([string]$found.Updates.Item($i).Title -replace '[\|\r\n]', ' ')) }
            & $put 'C.Updates' 0 ('{0} update(s) waiting: {1}' -f $n, ($titles.ToArray() -join ' ;; '))
        }
    } catch { & $put 'C.Updates' -1 'Could not check (no internet, or the Windows Update service is off)' }
    & $put 'C.Done' 1 'done'
}
function Get-DisplayModeRows {
    # Which refresh rates the main screen offers: asks Windows for every display mode. It needs a tiny helper class, so it runs apart from the quick rows.
    $script:DisplayError = ''
    $rows = New-Object Collections.Generic.List[object]
    try {
        if (-not ('BlueDisplay' -as [type])) {
            $src = @(
                'using System;',
                'using System.Runtime.InteropServices;',
                'public class BlueDisplay {',
                '  [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Ansi)]',
                '  public struct DEVMODE {',
                '    [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 32)] public string dmDeviceName;',
                '    public short dmSpecVersion; public short dmDriverVersion; public short dmSize; public short dmDriverExtra;',
                '    public int dmFields; public int dmPositionX; public int dmPositionY; public int dmDisplayOrientation; public int dmDisplayFixedOutput;',
                '    public short dmColor; public short dmDuplex; public short dmYResolution; public short dmTTOption; public short dmCollate;',
                '    [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 32)] public string dmFormName;',
                '    public short dmLogPixels; public int dmBitsPerPel; public int dmPelsWidth; public int dmPelsHeight;',
                '    public int dmDisplayFlags; public int dmDisplayFrequency; public int dmICMMethod; public int dmICMIntent;',
                '    public int dmMediaType; public int dmDitherType; public int dmReserved1; public int dmReserved2; public int dmPanningWidth; public int dmPanningHeight;',
                '  }',
                '  [DllImport("user32.dll", CharSet = CharSet.Ansi)]',
                '  public static extern bool EnumDisplaySettings(string deviceName, int modeNum, ref DEVMODE devMode);',
                '  public static string Modes() {',
                '    DEVMODE dm = new DEVMODE();',
                '    dm.dmSize = (short)Marshal.SizeOf(typeof(DEVMODE));',
                '    if (!EnumDisplaySettings(null, -1, ref dm)) return "";',
                '    System.Text.StringBuilder sb = new System.Text.StringBuilder();',
                '    sb.Append(dm.dmPelsWidth + "x" + dm.dmPelsHeight + "@" + dm.dmDisplayFrequency);',
                '    int i = 0;',
                '    while (i < 4000 && EnumDisplaySettings(null, i, ref dm)) {',
                '      if (dm.dmBitsPerPel >= 24 && dm.dmDisplayFrequency > 1) { sb.Append(";" + dm.dmPelsWidth + "x" + dm.dmPelsHeight + "@" + dm.dmDisplayFrequency); }',
                '      i++;',
                '    }',
                '    return sb.ToString();',
                '  }',
                '}'
            ) -join "`n"
            Add-Type -TypeDefinition $src -ErrorAction Stop
        }
        $res = [string][BlueDisplay]::Modes()
        if ($res) {
            $parts = $res -split ';'
            $cur = [string]$parts[0]
            $curRes = ([string]$cur).Split([char]64)[0]
            $same = New-Object System.Collections.ArrayList
            $all = New-Object System.Collections.ArrayList
            for ($n = 1; $n -lt $parts.Count; $n++) {
                $pair = ([string]$parts[$n]).Split([char]64)
                if ($pair.Count -lt 2) { continue }
                $hz = [int]$pair[1]
                if ($all -notcontains $hz) { [void]$all.Add($hz) }
                if ($pair[0] -eq $curRes -and $same -notcontains $hz) { [void]$same.Add($hz) }
            }
            $lists = New-Object System.Collections.ArrayList
            foreach ($src2 in @($same, $all)) {
                $sorted = @($src2.ToArray() | Sort-Object)
                $clean = New-Object System.Collections.ArrayList
                foreach ($x in $sorted) { if ($sorted -notcontains ($x + 1)) { [void]$clean.Add($x) } }      # 59 / 119 / 143 are the same rate as 60 / 120 / 144
                [void]$lists.Add(($clean.ToArray() -join ','))
            }
            $count = 0
            if ($lists[0]) { $count = @($lists[0] -split ',').Count }
            $rows.Add((New-InfoRow 'H.DisplayModes' ('{0}|{1}|{2}|{3}' -f $count, $cur, $lists[0], $lists[1])))
        } else { $script:DisplayError = 'Windows returned no display modes' }
    } catch { $script:DisplayError = $_.Exception.Message }
    return $rows.ToArray()
}
function Save-LaptopRows {
    # The laptop pre-delivery test: everything that can be read without anyone pressing anything. The file is rewritten after every item.
    # Row value = "state|text"   state 1 = fine, 0 = a problem, 2 = information only.
    param([string]$Path)
    $rows = New-Object Collections.Generic.List[object]
    $put = {
        param($Label, $State, $Text)
        $row = New-InfoRow $Label ('{0}|{1}' -f $State, $Text)
        $at = -1
        for ($i = 0; $i -lt $rows.Count; $i++) { if ($rows[$i].Label -eq $Label) { $at = $i } }
        if ($at -ge 0) { $rows[$at] = $row } else { $rows.Add($row) }
        Save-InfoRows $rows.ToArray() $Path
    }
    try {
        $cs = Get-CimSafe Win32_ComputerSystem | Select-Object -First 1
        $bios = Get-CimSafe Win32_BIOS | Select-Object -First 1
        & $put 'L.Model' 2 ('{0} {1}   -   serial {2}' -f ([string]$cs.Manufacturer).Trim(), ([string]$cs.Model).Trim(), ([string]$bios.SerialNumber).Trim())
    } catch { }
    try {
        # laptop / desktop / pc (a virtual machine or an unknown case)
        $kind = 'pc'
        $enc = Get-CimSafe Win32_SystemEnclosure | Select-Object -First 1
        if ($enc) {
            foreach ($ct in @($enc.ChassisTypes)) {
                if (@(8, 9, 10, 11, 12, 14, 18, 21, 30, 31, 32) -contains [int]$ct) { $kind = 'laptop' }
                elseif ($kind -ne 'laptop' -and @(3, 4, 5, 6, 7, 13, 15, 16, 17, 23, 24, 34, 35, 36) -contains [int]$ct) { $kind = 'desktop' }
            }
        }
        if ($kind -ne 'laptop' -and @(Get-CimSafe Win32_Battery).Count -gt 0) { $kind = 'laptop' }
        & $put 'L.Kind' 2 $kind
    } catch { }
    try {
        $cpu = Get-CimSafe Win32_Processor | Select-Object -First 1
        $cn = ([string]$cpu.Name) -replace '\s+', ' '
        $gpus = @(Get-CimSafe Win32_VideoController | ForEach-Object { ([string]$_.Name).Trim() } | Where-Object { $_ })
        & $put 'L.Cpu' 2 ('{0} ;; {1}' -f $cn.Trim(), ($gpus -join ' / '))
    } catch { }
    try {
        $mods = @(Get-CimSafe Win32_PhysicalMemory)
        if ($mods.Count -gt 0) {
            $codes = @{ 20 = 'DDR'; 21 = 'DDR2'; 24 = 'DDR3'; 26 = 'DDR4'; 27 = 'LPDDR'; 28 = 'LPDDR2'; 29 = 'LPDDR3'; 30 = 'LPDDR4'; 34 = 'DDR5'; 35 = 'LPDDR5' }
            $total = 0.0
            $each = New-Object System.Collections.ArrayList
            foreach ($m in $mods) { $total += [double]$m.Capacity; [void]$each.Add((Format-Gb ([double]$m.Capacity))) }
            $kind = ''
            if ($codes.ContainsKey([int]$mods[0].SMBIOSMemoryType)) { $kind = $codes[[int]$mods[0].SMBIOSMemoryType] }
            $speed = [int]$mods[0].ConfiguredClockSpeed
            if ($speed -le 0) { $speed = [int]$mods[0].Speed }
            $txt = ('{0} in {1} module(s): {2}' -f (Format-Gb $total), $mods.Count, ($each.ToArray() -join ' + '))
            if ($kind) { $txt += ('   -   ' + $kind) }
            if ($speed -gt 0) { $txt += (' ' + $speed + ' MHz') }
            if ($total -ge 3.5GB) { & $put 'L.Ram' 1 $txt } else { & $put 'L.Ram' 0 ($txt + '   -   very little memory') }
        } else { & $put 'L.Ram' 2 'The BIOS does not list the memory modules' }
    } catch { & $put 'L.Ram' 2 'Could not be read' }
    try {
        $pd = @(Get-PhysicalDisk -ErrorAction Stop | Where-Object { @('USB', 'SD', 'MMC') -notcontains [string]$_.BusType })
        $ssd = 0; $hdd = 0; $nv = 0; $oth = 0; $bad = 0
        $lines = New-Object System.Collections.ArrayList
        foreach ($d in $pd) {
            $bus = [string]$d.BusType
            $media = [string]$d.MediaType
            $kind = 'Disk'
            if ($bus -eq 'NVMe') { $kind = 'NVMe SSD'; $nv++; $ssd++ }
            elseif ($media -eq 'SSD') { $kind = 'SSD'; $ssd++ }
            elseif ($media -eq 'HDD') { $kind = 'HDD'; $hdd++ }
            else { $oth++ }
            $health = [string]$d.HealthStatus
            if ($health -ne 'Healthy') { $bad++ }
            $line = ('{0} - {1}, {2} - {3}' -f ([string]$d.FriendlyName).Trim(), $kind, (Format-Gb $d.Size), $health)
            try {
                $rel = $d | Get-StorageReliabilityCounter -ErrorAction Stop
                if ($rel) {
                    $bits = New-Object System.Collections.ArrayList
                    if ($null -ne $rel.Wear -and [string]$rel.Wear -ne '') { [void]$bits.Add(('wear {0}%' -f [int]$rel.Wear)); if ([int]$rel.Wear -ge 80) { $bad++ } }
                    if ($rel.PowerOnHours) { [void]$bits.Add(('{0} h powered on' -f [int]$rel.PowerOnHours)) }
                    if ($rel.Temperature) { [void]$bits.Add(('{0} C' -f [int]$rel.Temperature)) }
                    $errs = 0
                    foreach ($pn in @('ReadErrorsTotal', 'WriteErrorsTotal')) { if ($rel.$pn) { $errs += [int]$rel.$pn } }
                    if ($errs -gt 0) { [void]$bits.Add(('{0} read/write errors' -f $errs)); $bad++ }
                    if ($bits.Count -gt 0) { $line += ('   (' + ($bits.ToArray() -join ', ') + ')') }
                }
            } catch { }
            [void]$lines.Add($line)
        }
        try { foreach ($f in @(Get-CimInstance -Namespace 'root\wmi' -ClassName MSStorageDriver_FailurePredictStatus -ErrorAction Stop)) { if ($f.PredictFailure) { $bad++; [void]$lines.Add('SMART warns that a drive is about to fail') } } } catch { }
        & $put 'L.DiskCount' 2 ('SSD x{0} ({1} NVMe)   -   HDD x{2}   -   other x{3}' -f $ssd, $nv, $hdd, $oth)
        if ($pd.Count -eq 0) { & $put 'L.Disks' 0 'No internal drive found' }
        elseif ($bad -gt 0) { & $put 'L.Disks' 0 ($lines.ToArray() -join ' ;; ') }
        else { & $put 'L.Disks' 1 ($lines.ToArray() -join ' ;; ') }
    } catch { & $put 'L.Disks' 2 'Could not be read' }
    try {
        $wl = @(Get-NetAdapter -Physical -ErrorAction Stop | Where-Object { (([string]$_.InterfaceDescription) + ' ' + ([string]$_.Name)) -match 'Wi-?Fi|Wireless|802\.11|WLAN' })
        if ($wl.Count -eq 0) { & $put 'L.Wifi' 0 'No Wi-Fi adapter found (driver missing, or the card is not fitted)' }
        else {
            $a = $wl[0]
            $scan = (& netsh.exe wlan show networks 2>&1 | Out-String)
            $n = ([regex]::Matches($scan, '(?m)^\s*SSID\s+\d+\s*:')).Count
            $cur = ''
            $ifc = (& netsh.exe wlan show interfaces 2>&1 | Out-String)
            if ($ifc -match '(?m)^\s*SSID\s*:\s*(.+)$') { $cur = $Matches[1].Trim() }
            $txt = ([string]$a.InterfaceDescription).Trim()
            if ($n -gt 0) { $txt += ('   -   {0} network(s) in range' -f $n) }
            if ($cur) { $txt += ('   -   connected to ' + $cur) }
            if ($n -gt 0 -or $cur) { & $put 'L.Wifi' 1 $txt }
            elseif ([string]$a.Status -eq 'Disabled' -or $scan -match 'powered down|turned off') { & $put 'L.Wifi' 0 ($txt + '   -   Wi-Fi is switched off (check the Fn key or airplane mode)') }
            else { & $put 'L.Wifi' 0 ($txt + '   -   no networks found (move closer to a router; a loose antenna can cause this)') }
        }
    } catch { & $put 'L.Wifi' 2 'Could not be checked' }
    try {
        $bt = @(Get-PnpDevice -Class Bluetooth -PresentOnly -ErrorAction SilentlyContinue | Where-Object { ([string]$_.InstanceId) -match '^(USB|PCI|ACPI)\\' })
        if ($bt.Count -eq 0) { & $put 'L.Bluetooth' 0 'No Bluetooth adapter found (driver missing, or not fitted)' }
        else {
            $okc = @($bt | Where-Object { [string]$_.Status -eq 'OK' }).Count
            $names = (@($bt | ForEach-Object { ([string]$_.FriendlyName).Trim() } | Select-Object -Unique) -join ' / ')
            if ($okc -gt 0) { & $put 'L.Bluetooth' 1 ($names + '   -   working') }
            else { & $put 'L.Bluetooth' 0 ($names + '   -   present but not working (driver problem, or switched off)') }
        }
    } catch { & $put 'L.Bluetooth' 2 'Could not be checked' }
    try {
        $cams = @(Get-PnpDevice -Class Camera -PresentOnly -ErrorAction SilentlyContinue)
        $cams += @(Get-PnpDevice -Class Image -PresentOnly -ErrorAction SilentlyContinue | Where-Object { ([string]$_.FriendlyName) -match 'cam|video|UVC|integrated' })
        if ($cams.Count -eq 0) { & $put 'L.Camera' 0 'No camera found (driver missing, switched off in the BIOS, or not fitted)' }
        else {
            $names = (@($cams | ForEach-Object { ([string]$_.FriendlyName).Trim() } | Select-Object -Unique) -join ' / ')
            $okc = @($cams | Where-Object { [string]$_.Status -eq 'OK' }).Count
            if ($okc -gt 0) { & $put 'L.Camera' 1 ($names + '   -   detected') }
            else { & $put 'L.Camera' 0 ($names + '   -   present but not working') }
        }
    } catch { & $put 'L.Camera' 2 'Could not be checked' }
    try {
        $ends = @(Get-PnpDevice -Class AudioEndpoint -PresentOnly -ErrorAction SilentlyContinue | Where-Object { [string]$_.Status -eq 'OK' } | ForEach-Object { ([string]$_.FriendlyName).Trim() })
        $cards = @(Get-CimSafe Win32_SoundDevice | ForEach-Object { ([string]$_.Name).Trim() } | Where-Object { $_ })
        $txt = ($cards -join ' / ')
        if ($ends.Count -gt 0) { $txt += (' ;; ' + ($ends -join ' ;; ')) }
        if ($ends.Count -gt 0 -or $cards.Count -gt 0) { & $put 'L.Sound' 1 $txt } else { & $put 'L.Sound' 0 'No sound device found (driver missing)' }
    } catch { & $put 'L.Sound' 2 'Could not be checked' }
    & $put 'L.Done' 1 'done'
}
'@

$script:GuiDiskCode = @'
# ---- Disk health: SATA SMART (through WMI), the NVMe health log, and the counters Windows keeps. Read-only: nothing is ever written to a drive.
$script:GuiSmartNames = @{
    1 = 'Raw read error rate'; 2 = 'Throughput performance'; 3 = 'Spin-up time'; 4 = 'Start/stop count'; 5 = 'Reallocated sectors'
    7 = 'Seek error rate'; 8 = 'Seek time performance'; 9 = 'Power-on hours'; 10 = 'Spin retry count'; 11 = 'Calibration retry count'
    12 = 'Power cycle count'; 13 = 'Soft read error rate'; 171 = 'Program fail count'; 172 = 'Erase fail count'; 173 = 'Wear levelling count'
    174 = 'Unexpected power loss count'; 175 = 'Program fail count (chip)'; 176 = 'Erase fail count (chip)'; 177 = 'Wear range delta'
    179 = 'Used reserved blocks'; 180 = 'Unused reserved blocks'; 181 = 'Program fail count'; 182 = 'Erase fail count'; 183 = 'SATA downshift errors'
    184 = 'End-to-end error'; 187 = 'Reported uncorrectable errors'; 188 = 'Command timeout'; 189 = 'High fly writes'; 190 = 'Airflow temperature'
    191 = 'G-sense error rate'; 192 = 'Power-off retract count'; 193 = 'Load/unload cycle count'; 194 = 'Temperature'; 195 = 'Hardware ECC recovered'
    196 = 'Reallocation events'; 197 = 'Pending sectors'; 198 = 'Offline uncorrectable sectors'; 199 = 'Interface CRC errors'
    200 = 'Write error rate'; 201 = 'Soft read error rate'; 202 = 'Percent lifetime used'; 206 = 'Flying height'; 220 = 'Disk shift'
    222 = 'Loaded hours'; 223 = 'Load retry count'; 224 = 'Load friction'; 225 = 'Load cycle count'; 226 = 'Load-in time'
    231 = 'SSD life left'; 232 = 'Available reserved space'; 233 = 'Media wearout indicator'; 234 = 'Total erase count'
    240 = 'Head flying hours'; 241 = 'Total LBAs written'; 242 = 'Total LBAs read'
}

function ConvertFrom-SmartTable {
    # Turns the 512 bytes Windows gives for one SATA drive into a list of attributes (id, name, value, worst, limit, raw, state).
    param($Data, $Limits)
    $list = New-Object System.Collections.ArrayList
    if (-not $Data -or $Data.Length -lt 362) { return ,$list }
    $limit = @{}
    if ($Limits -and $Limits.Length -ge 362) {
        for ($o = 2; $o + 12 -le 362; $o += 12) { $lid = [int]$Limits[$o]; if ($lid -ne 0) { $limit[$lid] = [int]$Limits[$o + 1] } }
    }
    for ($o = 2; $o + 12 -le 362; $o += 12) {
        $id = [int]$Data[$o]
        if ($id -eq 0) { continue }
        $raw = [uint64]0
        for ($b = 5; $b -ge 0; $b--) { $raw = ($raw * 256) + [uint64]$Data[$o + 5 + $b] }
        $cur = [int]$Data[$o + 3]
        $worst = [int]$Data[$o + 4]
        $thr = 0
        if ($limit.ContainsKey($id)) { $thr = [int]$limit[$id] }
        $pre = (([int]$Data[$o + 1]) -band 1) -eq 1
        $name = 'Attribute ' + $id
        if ($script:GuiSmartNames.ContainsKey($id)) { $name = [string]$script:GuiSmartNames[$id] }
        $state = ''
        if ($thr -gt 0 -and $cur -gt 0 -and $cur -le $thr) { $state = 'bad' }
        elseif ($pre -and $thr -gt 0 -and $cur -gt 0 -and ($cur - $thr) -le 10) { $state = 'warn' }
        if (($id -eq 5 -or $id -eq 196 -or $id -eq 197 -or $id -eq 198 -or $id -eq 10 -or $id -eq 184 -or $id -eq 187) -and $raw -gt 0 -and $state -ne 'bad') { $state = 'warn' }
        [void]$list.Add(@{ Id = $id; Name = $name; Cur = $cur; Worst = $worst; Thr = $thr; Raw = $raw; State = $state })
    }
    return ,$list
}

function ConvertFrom-NvmeLog {
    # The 512-byte NVMe "SMART / health" log page (NVMe standard, log id 2).
    param($Log)
    if (-not $Log -or $Log.Length -lt 200) { return $null }
    $u64 = { param($off) [BitConverter]::ToUInt64($Log, $off) }
    $kelvin = [int][BitConverter]::ToUInt16($Log, 1)
    $tempC = $null
    if ($kelvin -gt 0) { $tempC = $kelvin - 273 }
    return @{
        Critical = [int]$Log[0]; TempC = $tempC; Spare = [int]$Log[3]; SpareLimit = [int]$Log[4]; Used = [int]$Log[5]
        Read = (& $u64 32); Written = (& $u64 48); Cycles = (& $u64 112); Hours = (& $u64 128); Unsafe = (& $u64 144)
        MediaErrors = (& $u64 160); WarnTempMin = [int][BitConverter]::ToUInt32($Log, 192); CritTempMin = [int][BitConverter]::ToUInt32($Log, 196)
    }
}

function Format-DiskBytes {
    param($Bytes)
    try {
        $b = [double]$Bytes
        if ($b -le 0) { return '' }
        if ($b -ge 1e12) { return ('{0:0.#} TB' -f ($b / 1e12)) }
        return ('{0:0} GB' -f ($b / 1e9))
    } catch { return '' }
}

function Get-DiskScore {
    # Our own 0-100 estimate of how healthy a drive is, and the reasons in plain words. It is a rule of thumb, not the number another program would show.
    # Kind: 'HDD' / 'SSD' / 'NVMe'.  Notes are "severity|text" with severity bad / warn / ok / info.
    param([string]$Kind, [string]$WinHealth, [bool]$PredictFail, $Smart, $Nvme, $WearUsed, $TempC, $Hours)
    $notes = New-Object System.Collections.ArrayList
    $score = 100
    $cap = 100
    $haveData = $false
    $lifeLeft = $null
    if ($WinHealth -eq 'Unhealthy') { $cap = [Math]::Min($cap, 10); [void]$notes.Add('bad|Windows reports this drive as Unhealthy.'); $haveData = $true }
    elseif ($WinHealth -eq 'Warning') { $cap = [Math]::Min($cap, 50); [void]$notes.Add('warn|Windows reports a warning for this drive.'); $haveData = $true }
    elseif ($WinHealth -eq 'Healthy') { $haveData = $true }
    if ($PredictFail) { $cap = [Math]::Min($cap, 5); [void]$notes.Add('bad|The drive itself predicts that it will fail (SMART). Back up the data and replace the drive.'); $haveData = $true }

    if ($Smart -and $Smart.Count -gt 0) {
        $haveData = $true
        $raw = @{}; $cur = @{}
        foreach ($a in $Smart) { $raw[[int]$a.Id] = [uint64]$a.Raw; $cur[[int]$a.Id] = [int]$a.Cur }
        $n = 0
        if ($raw.ContainsKey(5)) {
            $n = [uint64]$raw[5]
            if ($n -ge 100) { $score -= 60; $cap = [Math]::Min($cap, 40) } elseif ($n -ge 20) { $score -= 40 } elseif ($n -ge 5) { $score -= 25 } elseif ($n -ge 1) { $score -= 10 }
            if ($n -gt 0) { [void]$notes.Add(('warn|{0} sector(s) were remapped because they went bad (reallocated sectors).' -f $n)) }
        }
        if ($raw.ContainsKey(196) -and $raw[196] -gt 0 -and $n -eq 0) { $score -= 10; [void]$notes.Add(('warn|{0} reallocation event(s) were logged.' -f $raw[196])) }
        if ($raw.ContainsKey(197) -and $raw[197] -gt 0) {
            if ($raw[197] -ge 5) { $score -= 45 } else { $score -= 25 }
            [void]$notes.Add(('bad|{0} sector(s) are unstable and waiting to be remapped (pending sectors). This is a warning sign of a failing drive.' -f $raw[197]))
        }
        if ($raw.ContainsKey(198) -and $raw[198] -gt 0) { $score -= 30; [void]$notes.Add(('bad|{0} sector(s) could not be read even after retries (offline uncorrectable).' -f $raw[198])) }
        if ($raw.ContainsKey(10) -and $raw[10] -gt 0) { $score -= 15; [void]$notes.Add(('warn|The motor needed {0} retry(ies) to spin up (spin retry count).' -f $raw[10])) }
        if ($raw.ContainsKey(184) -and $raw[184] -gt 0) { $score -= 25; [void]$notes.Add(('warn|{0} end-to-end (data path) error(s) were logged.' -f $raw[184])) }
        if ($raw.ContainsKey(187) -and $raw[187] -gt 0) { $score -= 30; [void]$notes.Add(('bad|{0} uncorrectable read error(s) were reported.' -f $raw[187])) }
        if ($raw.ContainsKey(199) -and $raw[199] -gt 0) { [void]$notes.Add(('info|{0} interface CRC error(s): usually a bad or loose SATA cable or port, not the drive itself.' -f $raw[199])) }
        foreach ($a in $Smart) {
            if ($a.State -eq 'bad') { $cap = [Math]::Min($cap, 20); [void]$notes.Add(('bad|"{0}" is at or below its failure limit.' -f $a.Name)) }
        }
        if ($Kind -ne 'HDD') {
            foreach ($wid in @(231, 233, 177, 173)) {
                if ($cur.ContainsKey($wid) -and $cur[$wid] -ge 1 -and $cur[$wid] -le 100) { $lifeLeft = [int]$cur[$wid]; break }
            }
        }
    }
    if ($Nvme) {
        $haveData = $true
        $lifeLeft = [Math]::Max(0, 100 - [int]$Nvme.Used)
        if ($Nvme.Spare -lt $Nvme.SpareLimit) { $cap = [Math]::Min($cap, 30); [void]$notes.Add(('bad|Spare capacity ({0}%) is below the drive''s own limit ({1}%).' -f $Nvme.Spare, $Nvme.SpareLimit)) }
        $cw = [int]$Nvme.Critical
        if (($cw -band 1) -ne 0) { $cap = [Math]::Min($cap, 20); [void]$notes.Add('bad|The drive warns that its spare capacity is low.') }
        if (($cw -band 4) -ne 0) { $cap = [Math]::Min($cap, 20); [void]$notes.Add('bad|The drive warns that its reliability is degraded.') }
        if (($cw -band 8) -ne 0) { $cap = [Math]::Min($cap, 10); [void]$notes.Add('bad|The drive has switched itself to read-only.') }
        if (($cw -band 2) -ne 0) { [void]$notes.Add('warn|The drive reports a temperature warning.') }
        if (($cw -band 16) -ne 0) { $cap = [Math]::Min($cap, 40); [void]$notes.Add('warn|The drive''s backup power circuit has failed.') }
        $me = [uint64]$Nvme.MediaErrors
        if ($me -ge 100) { $score -= 50 } elseif ($me -ge 10) { $score -= 30 } elseif ($me -ge 1) { $score -= 10 }
        if ($me -gt 0) { [void]$notes.Add(('warn|{0} media or data integrity error(s) were logged.' -f $me)) }
        if ($Nvme.CritTempMin -gt 0) { [void]$notes.Add(('warn|The drive spent {0} minute(s) above its critical temperature.' -f $Nvme.CritTempMin)) }
        elseif ($Nvme.WarnTempMin -gt 0) { [void]$notes.Add(('info|The drive spent {0} minute(s) above its warning temperature.' -f $Nvme.WarnTempMin)) }
    }
    elseif ($null -ne $WearUsed -and $Kind -ne 'HDD') {
        $haveData = $true
        $fromWindows = [Math]::Max(0, 100 - [int]$WearUsed)
        if ($null -eq $lifeLeft -or $fromWindows -lt $lifeLeft) { $lifeLeft = $fromWindows }
    }
    if ($null -ne $lifeLeft) {
        if ($lifeLeft -le 10) { [void]$notes.Add(('bad|Only {0}% of the drive''s rated life is left.' -f $lifeLeft)) }
        elseif ($lifeLeft -le 30) { [void]$notes.Add(('warn|{0}% of the drive''s rated life is left.' -f $lifeLeft)) }
    }
    if ($null -ne $TempC) {
        $hot = 55; if ($Kind -ne 'HDD') { $hot = 70 }
        if ($TempC -ge $hot) { [void]$notes.Add(('warn|The drive is hot ({0} C). Check the airflow.' -f $TempC)) }
    }
    if ($null -ne $Hours -and [double]$Hours -ge 1) {
        $days = [Math]::Round([double]$Hours / 24, 0)
        [void]$notes.Add(('info|Powered on for {0} hours (about {1} days).' -f [int64]$Hours, [int64]$days))
    }
    $final = $null
    $verdict = 'Unknown'
    if ($haveData) {
        $final = [Math]::Max(0, [Math]::Min($score, $cap))
        if ($null -ne $lifeLeft) { $final = [Math]::Min($final, $lifeLeft) }
        $detailed = (($Smart -and $Smart.Count -gt 0) -or $Nvme -or ($null -ne $WearUsed))
        if ($final -ge 85) { $verdict = 'Good' } elseif ($final -ge 60) { $verdict = 'Fair' } elseif ($final -ge 30) { $verdict = 'Poor' } else { $verdict = 'Bad' }
        if (-not $detailed -and $verdict -eq 'Good') {
            $verdict = 'OK'
            [void]$notes.Add('info|Only the basic status could be read. Detailed SMART data is not available for this drive (USB and RAID drives often hide it).')
        }
    } else {
        [void]$notes.Add('info|Windows gave no health data for this drive (USB and RAID drives often hide it).')
    }
    if ($verdict -eq 'Good' -and ($notes | Where-Object { $_ -like 'warn|*' -or $_ -like 'bad|*' }).Count -eq 0) { [void]$notes.Insert(0, 'ok|No problem found.') }
    return @{ Score = $final; Verdict = $verdict; Notes = $notes; LifeLeft = $lifeLeft }
}

function Get-NvmeSmartLog {
    # Asks an NVMe drive for its health log through the storage driver (the same request other disk tools use). Returns 512 bytes or $null.
    param([int]$Disk)
    try {
        if (-not ('BlueNvme' -as [type])) {
            $src = @(
                'using System;',
                'using System.Runtime.InteropServices;',
                'using Microsoft.Win32.SafeHandles;',
                'public static class BlueNvme {',
                '  [DllImport("kernel32.dll", SetLastError = true, CharSet = CharSet.Unicode)]',
                '  static extern SafeFileHandle CreateFile(string name, uint access, uint share, IntPtr sec, uint disp, uint flags, IntPtr tmpl);',
                '  [DllImport("kernel32.dll", SetLastError = true)]',
                '  static extern bool DeviceIoControl(SafeFileHandle h, uint code, byte[] inBuf, int inSize, byte[] outBuf, int outSize, out int returned, IntPtr ov);',
                '  public static byte[] SmartLog(int disk) {',
                '    uint[] modes = new uint[] { 0u, 0xC0000000u };',
                '    foreach (uint access in modes) {',
                '      using (SafeFileHandle h = CreateFile("\\\\.\\PhysicalDrive" + disk, access, 3u, IntPtr.Zero, 3u, 0u, IntPtr.Zero)) {',
                '        if (h.IsInvalid) continue;',
                '        byte[] buf = new byte[8 + 40 + 512];',
                '        BitConverter.GetBytes(50).CopyTo(buf, 0);',
                '        BitConverter.GetBytes(0).CopyTo(buf, 4);',
                '        BitConverter.GetBytes(3).CopyTo(buf, 8);',
                '        BitConverter.GetBytes(2).CopyTo(buf, 12);',
                '        BitConverter.GetBytes(2).CopyTo(buf, 16);',
                '        BitConverter.GetBytes(0).CopyTo(buf, 20);',
                '        BitConverter.GetBytes(40).CopyTo(buf, 24);',
                '        BitConverter.GetBytes(512).CopyTo(buf, 28);',
                '        int ret;',
                '        if (DeviceIoControl(h, 0x002D1400u, buf, buf.Length, buf, buf.Length, out ret, IntPtr.Zero) && ret >= 560) {',
                '          byte[] log = new byte[512];',
                '          Array.Copy(buf, 48, log, 0, 512);',
                '          return log;',
                '        }',
                '      }',
                '    }',
                '    return null;',
                '  }',
                '}'
            ) -join "`n"
            Add-Type -TypeDefinition $src -Language CSharp -ErrorAction Stop
        }
        return [BlueNvme]::SmartLog($Disk)
    } catch { return $null }
}

function Get-DiskHealthRows {
    # One block of "D.<n>.<field>" rows per physical disk, plus D.Count. Every source is optional: what Windows does not give is left out.
    $rows = New-Object System.Collections.ArrayList
    $add = { param($k, $v) if ($null -ne $v -and ([string]$v).Trim() -ne '') { [void]$rows.Add((New-InfoRow $k ([string]$v))) } }
    $phys = @()
    try { $phys = @(Get-PhysicalDisk -ErrorAction Stop) } catch { }
    $wd = @(Get-CimSafe 'Win32_DiskDrive')
    $nums = New-Object System.Collections.ArrayList
    foreach ($p in $phys) { try { [void]$nums.Add([int]$p.DeviceId) } catch { } }
    foreach ($d in $wd) { try { if (-not $nums.Contains([int]$d.Index)) { [void]$nums.Add([int]$d.Index) } } catch { } }
    $nums = @($nums | Sort-Object)
    $fpData = @(); $fpLimits = @(); $fpStatus = @()
    try { $fpData = @(Get-CimInstance -Namespace 'root/wmi' -ClassName MSStorageDriver_FailurePredictData -ErrorAction Stop) } catch { }
    try { $fpLimits = @(Get-CimInstance -Namespace 'root/wmi' -ClassName MSStorageDriver_FailurePredictThresholds -ErrorAction Stop) } catch { }
    try { $fpStatus = @(Get-CimInstance -Namespace 'root/wmi' -ClassName MSStorageDriver_FailurePredictStatus -ErrorAction Stop) } catch { }
    & $add 'D.Count' $nums.Count
    foreach ($n in $nums) {
        $pd = $null; foreach ($p in $phys) { if ([string]$p.DeviceId -eq [string]$n) { $pd = $p } }
        $wdisk = $null; foreach ($d in $wd) { if ([string]$d.Index -eq [string]$n) { $wdisk = $d } }
        $pre = 'D.' + $n + '.'
        $model = ''; $serial = ''; $fw = ''; $size = 0; $bus = ''; $media = ''; $winHealth = ''
        if ($pd) { $model = [string]$pd.FriendlyName; $serial = [string]$pd.SerialNumber; $fw = [string]$pd.FirmwareVersion; $size = $pd.Size; $bus = [string]$pd.BusType; $media = [string]$pd.MediaType; $winHealth = [string]$pd.HealthStatus }
        if ($wdisk) {
            if (-not $model) { $model = [string]$wdisk.Model }
            if (-not $serial) { $serial = [string]$wdisk.SerialNumber }
            if (-not $fw) { $fw = [string]$wdisk.FirmwareRevision }
            if (-not $size) { $size = $wdisk.Size }
            if (-not $bus) { $bus = [string]$wdisk.InterfaceType }
        }
        $model = $model.Trim(); $serial = $serial.Trim()
        $kind = 'HDD'
        if ($bus -eq 'NVMe') { $kind = 'NVMe' }
        elseif ($media -eq 'SSD') { $kind = 'SSD' }
        elseif ($media -eq 'HDD') { $kind = 'HDD' }
        elseif ($model -match '(?i)ssd|solid|nvme|flash') { $kind = 'SSD' }
        $kindText = $kind
        if ($kind -eq 'SSD') { $kindText = 'SSD' } elseif ($kind -eq 'NVMe') { $kindText = 'NVMe SSD' } else { $kindText = 'Hard disk' }
        if ($bus -eq 'USB') { $kindText = $kindText + ' (USB)' }
        & $add ($pre + 'Model') $model
        & $add ($pre + 'Serial') $serial
        & $add ($pre + 'Firmware') $fw
        & $add ($pre + 'Size') (Format-DiskBytes $size)
        & $add ($pre + 'Kind') $kindText
        & $add ($pre + 'Bus') $bus
        & $add ($pre + 'Win') $winHealth

        $tempC = $null; $hours = $null; $wear = $null; $cycles = $null; $readErr = $null; $writeErr = $null
        if ($pd) {
            try {
                $rc = Get-StorageReliabilityCounter -PhysicalDisk $pd -ErrorAction Stop
                if ($rc) {
                    if ($null -ne $rc.Temperature -and [int]$rc.Temperature -gt 0) { $tempC = [int]$rc.Temperature }
                    if ($null -ne $rc.PowerOnHours -and [int64]$rc.PowerOnHours -gt 0) { $hours = [int64]$rc.PowerOnHours }
                    if ($null -ne $rc.Wear) { $wear = [int]$rc.Wear }
                    if ($null -ne $rc.StartStopCycleCount) { $cycles = [int64]$rc.StartStopCycleCount }
                    if ($null -ne $rc.ReadErrorsUncorrected) { $readErr = [int64]$rc.ReadErrorsUncorrected }
                    if ($null -ne $rc.WriteErrorsUncorrected) { $writeErr = [int64]$rc.WriteErrorsUncorrected }
                }
            } catch { }
        }
        $smart = $null; $predict = $false; $source = 'Windows counters'
        if ($wdisk -and $wdisk.PNPDeviceID -and $kind -ne 'NVMe') {
            $pnp = ([string]$wdisk.PNPDeviceID).ToUpper()
            $dat = $null; $lim = $null
            foreach ($f in $fpData) { if (([string]$f.InstanceName).ToUpper().StartsWith($pnp)) { $dat = $f.VendorSpecific } }
            foreach ($f in $fpLimits) { if (([string]$f.InstanceName).ToUpper().StartsWith($pnp)) { $lim = $f.VendorSpecific } }
            foreach ($f in $fpStatus) { if (([string]$f.InstanceName).ToUpper().StartsWith($pnp)) { if ($f.PredictFailure) { $predict = $true } } }
            if ($dat) {
                $smart = ConvertFrom-SmartTable ([byte[]]$dat) $(if ($lim) { [byte[]]$lim } else { $null })
                if ($smart.Count -gt 0) { $source = 'SATA SMART' } else { $smart = $null }
            }
        }
        $nvme = $null
        if ($kind -eq 'NVMe') {
            $log = Get-NvmeSmartLog $n
            if ($log) { $nvme = ConvertFrom-NvmeLog $log; if ($nvme) { $source = 'NVMe health log' } }
        }
        if ($smart) {
            foreach ($a in $smart) {
                if ($null -eq $tempC -and ($a.Id -eq 194 -or $a.Id -eq 190)) { $t = [int]([uint64]$a.Raw -band 255); if ($t -gt 0 -and $t -lt 120) { $tempC = $t } }
                if ($null -eq $hours -and $a.Id -eq 9) { $h = [uint64]$a.Raw -band 4294967295; if ($h -gt 0 -and $h -lt 500000) { $hours = [int64]$h } }
                if ($null -eq $cycles -and $a.Id -eq 12) { $cycles = [int64]([uint64]$a.Raw -band 4294967295) }
            }
        }
        $wearForScore = $wear
        if ($nvme) {
            if ($nvme.TempC) { $tempC = $nvme.TempC }
            $hours = [int64]$nvme.Hours
            $cycles = [int64]$nvme.Cycles
            $wearForScore = $nvme.Used
            & $add ($pre + 'Written') ((Format-DiskBytes ([double]$nvme.Written * 512000)))
            & $add ($pre + 'Read') ((Format-DiskBytes ([double]$nvme.Read * 512000)))
            & $add ($pre + 'Unsafe') $nvme.Unsafe
            & $add ($pre + 'Media') $nvme.MediaErrors
            & $add ($pre + 'Spare') ('{0}% (limit {1}%)' -f $nvme.Spare, $nvme.SpareLimit)
        }
        $res = Get-DiskScore $kind $winHealth $predict $smart $nvme $wearForScore $tempC $hours
        if ($null -ne $readErr -and $readErr -gt 0) { [void]$res.Notes.Add(('warn|Windows counted {0} uncorrected read error(s).' -f $readErr)) }
        if ($null -ne $writeErr -and $writeErr -gt 0) { [void]$res.Notes.Add(('warn|Windows counted {0} uncorrected write error(s).' -f $writeErr)) }
        $life = ''
        if ($null -ne $res.LifeLeft) {
            $life = ('{0}% left' -f $res.LifeLeft)
            $used = 100 - [int]$res.LifeLeft
            if ($used -ge 1 -and $hours -and [double]$hours -ge 200) {
                $yearsLeft = ([double]$hours * $res.LifeLeft / $used) / 8760
                if ($yearsLeft -gt 10) { $life += ', more than 10 years at this rate' }
                elseif ($yearsLeft -ge 1) { $life += (', about {0:0} year(s) more at this rate' -f $yearsLeft) }
                else { $life += ', less than a year more at this rate' }
            }
        }
        & $add ($pre + 'Source') $source
        if ($null -ne $res.Score) { & $add ($pre + 'Score') $res.Score }
        & $add ($pre + 'Verdict') $res.Verdict
        & $add ($pre + 'Temp') $tempC
        & $add ($pre + 'Hours') $hours
        & $add ($pre + 'Cycles') $cycles
        & $add ($pre + 'Life') $life
        & $add ($pre + 'Notes') (($res.Notes | ForEach-Object { [string]$_ }) -join ' ;; ')
        if ($smart) {
            & $add ($pre + 'Smart') ((@($smart | ForEach-Object { '{0}|{1}|{2}|{3}|{4}|{5}|{6}' -f $_.Id, $_.Name, $_.Cur, $_.Worst, $_.Thr, $_.Raw, $_.State })) -join ' ;; ')
        }
    }
    return $rows
}
'@

function script:New-GuiWorker {
    # Writes worker.ps1 (the engine functions + the loaded settings) into the temp folder. Returns its path.
    $engine = @('Write-Log', 'Get-Prop', 'Expand-Vars', 'Add-CacheBuster', 'Test-PermanentFailure', 'Get-ToolType', 'Get-ToolDest',
                'Begin-Prefetch', 'Wait-Prefetch', 'Start-Prefetch', 'Confirm-FileHash', 'Get-ToolFile', 'New-RunnerScript',
                'Invoke-ToolByKey', 'Invoke-ToolGroup', 'Invoke-ToolSelection', 'Write-Status', 'Add-FailedKey')
    $functions = New-Object Text.StringBuilder
    foreach ($name in $engine) {
        $cmd = Get-Command -Name $name -CommandType Function -ErrorAction SilentlyContinue
        if (-not $cmd) { if ($name -eq 'Add-FailedKey') { continue } else { throw ('Engine function missing: ' + $name) } }       # Add-FailedKey only exists in a newer Run.ps1
        [void]$functions.AppendLine('function ' + $name + ' {')
        [void]$functions.AppendLine($cmd.Definition)
        [void]$functions.AppendLine('}')
        [void]$functions.AppendLine('')
    }

    # the loaded settings and tool list, handed to the helper as a file
    $statePath = Join-Path $script:WorkDir 'state.xml'
    $state = [pscustomobject]@{
        Config = $script:Config; Vars = $script:Vars; Catalog = $script:Catalog
        WorkDir = $script:WorkDir; LogFile = $script:LogFile; CacheDir = $script:CacheDir
    }
    Export-Clixml -InputObject $state -LiteralPath $statePath -Depth 10

    $template = @'
param([string]$Key, [string]$StatusFile, [string]$ExtraArgs = '', [string]$CommandFile = '', [int]$ParentPid = 0)
$ProgressPreference = 'SilentlyContinue'
try { [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12 } catch { }
$env:BLUESETUP_STATUS = $StatusFile        # tools started from here copy their output into this file

@@FUNCTIONS@@
@@SYSINFO@@
@@DISKS@@
$state = Import-Clixml -LiteralPath '@@STATE@@'
$script:Config   = $state.Config
$script:Vars     = $state.Vars
$script:Catalog  = $state.Catalog
$script:WorkDir  = Join-Path $state.WorkDir ('h' + $PID)      # each helper has its own folder, so two helpers never touch the same file
try { New-Item -ItemType Directory -Path $script:WorkDir -Force -ErrorAction Stop | Out-Null } catch { $script:WorkDir = $state.WorkDir }
$script:LogFile  = $state.LogFile
$script:CacheDir = $state.CacheDir

# Write-Status looks for $script:GuiQueue: here it appends every line to the status file the window reads.
$statusStream = [IO.File]::Open($StatusFile, [IO.FileMode]::Append, [IO.FileAccess]::Write, [IO.FileShare]::ReadWrite)
$statusWriter = New-Object IO.StreamWriter($statusStream, (New-Object Text.UTF8Encoding($false)))
$statusWriter.AutoFlush = $true
$sink = {
    param($item)
    try { $statusWriter.WriteLine(('{0}|{1}' -f $item.Kind, (([string]$item.Message) -replace '[\r\n]+', ' '))) } catch { }
}.GetNewClosure()
$script:GuiQueue = New-Object psobject
Add-Member -InputObject $script:GuiQueue -MemberType ScriptMethod -Name Enqueue -Value $sink

# A "warm" helper is started ahead of time: it loads everything, then waits
# for the window to hand it a command (a small text file). That is why a click starts a tool almost instantly.
if ($CommandFile) {
    [IO.File]::WriteAllText($CommandFile + '.ready', '1')
    $idle = 0
    while (-not (Test-Path -LiteralPath $CommandFile)) {
        Start-Sleep -Milliseconds 50
        $idle++
        if ($idle % 50 -eq 0) {                                           # about every 2.5 seconds
            if ($ParentPid -gt 0 -and -not (Get-Process -Id $ParentPid -ErrorAction SilentlyContinue)) { return }   # the window is gone
            if ($idle -gt 30000) { return }                               # waited 25 minutes: give up
        }
    }
    $commandLines = [IO.File]::ReadAllLines($CommandFile)
    $Key = $commandLines[0]
    $ExtraArgs = ''
    if ($commandLines.Count -gt 1) { $ExtraArgs = $commandLines[1] }
}

try {
    if ($Key -eq 'SYSINFO') {
        # ExtraArgs = the details file to write (the second stage goes to the same name + ".2")
        $script:GuiQueue.Enqueue([pscustomobject]@{ Kind = 'Dim'; Message = 'Reading this PC''s details...' })
        Save-InfoRows (Get-QuickRows) $ExtraArgs
        Save-InfoRows (Get-SlowRows) ($ExtraArgs + '.2')
        Save-InfoRows (Get-HealthRows) ($ExtraArgs + '.3')          # last, and the window never waits for it: it only fills the Home tiles
        $script:GuiQueue.Enqueue([pscustomobject]@{ Kind = 'Dim'; Message = 'PC details are complete.' })
    }
    elseif ($Key -eq 'DISKS') {
        # ExtraArgs = the file to write: health rows of every physical drive (SMART, NVMe log, Windows counters)
        Save-InfoRows (Get-DiskHealthRows) $ExtraArgs
    }
    elseif ($Key -eq 'HEALTH') {
        # ExtraArgs = the file to write: only the Home page's health rows (the Refresh button, and after a tool finishes)
        Save-InfoRows (Get-HealthRows) $ExtraArgs
    }
    elseif ($Key -eq 'CHECKLIST') {
        # ExtraArgs = the file to write: the post-setup checklist rows (rewritten after every item)
        Save-ChecklistRows $ExtraArgs
    }
    elseif ($Key -eq 'LAPTEST') {
        # ExtraArgs = the file to write: the laptop pre-delivery test rows (rewritten after every item)
        Save-LaptopRows $ExtraArgs
    }
    elseif ($Key -eq 'DISPLAY') {
        # ExtraArgs = the file to write: the refresh rates the screen offers
        $dispRows = @(Get-DisplayModeRows)
        if ($dispRows.Count -eq 0) {                                 # say so (and why) instead of leaving the tile waiting
            $dispRows = @(New-InfoRow 'H.DisplayModes' '0|||')
            $script:GuiQueue.Enqueue([pscustomobject]@{ Kind = 'Warn'; Message = ('Display: the list of refresh rates is not available (' + [string]$script:DisplayError + ')') })
        }
        Save-InfoRows $dispRows $ExtraArgs
    }
    elseif ($Key -eq 'WINGETSEARCH') {
        # ExtraArgs = "<result file>|<source>|<search text>". Writes one line per package: Id <TAB> Name|Version|Source   (or ERROR <TAB> message)
        $parts = $ExtraArgs -split '\|', 3
        $outFile = $parts[0]
        $source = ''
        $query = ''
        if ($parts.Count -gt 1) { $source = $parts[1].Trim() }
        if ($parts.Count -gt 2) { $query = $parts[2].Trim() }
        $result = New-Object System.Collections.ArrayList
        try {
            $exe = ''
            $found = Get-Command winget.exe -ErrorAction SilentlyContinue | Select-Object -First 1
            if ($found) { $exe = [string]$found.Source }
            else { $alt = Join-Path $env:LOCALAPPDATA 'Microsoft\WindowsApps\winget.exe'; if (Test-Path -LiteralPath $alt) { $exe = $alt } }
            if (-not $exe) { [void]$result.Add("ERROR`twinget is not installed on this PC - use the Winget entry in the Setup tab first.") }
            elseif (-not $query) { [void]$result.Add("ERROR`tType the name of an app to search for.") }
            else {
                [Console]::OutputEncoding = [Text.Encoding]::UTF8
                # the winget source only (no slow Store lookup) and at most 30 rows; then, if that found nothing or the options are not known, everything
                $primary = @('--count', '30')
                if ($source -and $source -ne 'all') { $primary = @('--source', $source, '--count', '30') }
                $attempts = New-Object System.Collections.ArrayList
                [void]$attempts.Add($primary)
                [void]$attempts.Add(@())
                $tries = 0
                foreach ($extra in $attempts) {
                    $tries++
                    $result.Clear()
                    $lines = @(& $exe search $query @extra --accept-source-agreements --disable-interactivity 2>&1 | ForEach-Object { ([string]$_) -replace '^.*\r', '' })
                    $sep = -1
                    for ($i = 1; $i -lt $lines.Count; $i++) { if ($lines[$i] -match '^-{5,}\s*$') { $sep = $i; break } }
                    if ($sep -lt 1) { [void]$result.Add("ERROR`tNothing found for '" + $query + "'.") }
                    else {
                        $head = $lines[$sep - 1]
                        $cols = @([regex]::Matches($head, '\S+'))
                        if ($cols.Count -ge 3) {
                            $c1 = $cols[1].Index
                            $c2 = $cols[2].Index
                            $c3 = $head.Length
                            if ($cols.Count -ge 4) { $c3 = $cols[3].Index }
                            $cs = $cols[$cols.Count - 1].Index
                            for ($i = $sep + 1; $i -lt $lines.Count -and $result.Count -lt 30; $i++) {
                                $ln = [string]$lines[$i]
                                if (-not $ln.Trim()) { break }
                                if ($ln.Length -le $c2) { continue }
                                $name = $ln.Substring(0, $c1).Trim()
                                $id = $ln.Substring($c1, $c2 - $c1).Trim()
                                if ($id -notmatch '^[A-Za-z0-9][A-Za-z0-9._+\-]*$') { continue }
                                $ver = ''
                                $end = [Math]::Min($c3, $ln.Length)
                                if ($end -gt $c2) { $ver = $ln.Substring($c2, $end - $c2).Trim() }
                                $src = ''
                                if ($cols.Count -ge 4 -and $ln.Length -gt $cs) { $src = $ln.Substring($cs).Trim() }
                                [void]$result.Add((('{0}' + "`t" + '{1}|{2}|{3}') -f $id, ($name -replace '\|', ' '), $ver, $src))
                            }
                        }
                        if ($result.Count -eq 0) { [void]$result.Add("ERROR`tNothing found for '" + $query + "'.") }
                    }
                    if ($result.Count -gt 0 -and ([string]$result[0]) -notmatch '^ERROR') { break }
                    if ($tries -eq 1 -and $source -eq 'all' -and (($lines -join ' ') -notmatch 'recogni|unknown|invalid')) { break }
                }
            }
        } catch { [void]$result.Add("ERROR`t" + $_.Exception.Message) }
        [IO.File]::WriteAllLines($outFile + '.tmp', [string[]]$result.ToArray(), (New-Object Text.UTF8Encoding($false)))
        Move-Item -LiteralPath ($outFile + '.tmp') -Destination $outFile -Force
    }
    elseif ($Key -eq 'WINGETWARM') {
        # Brings winget's own app list up to date in the background, so the first real search does not have to.
        try {
            $exe = ''
            $found = Get-Command winget.exe -ErrorAction SilentlyContinue | Select-Object -First 1
            if ($found) { $exe = [string]$found.Source }
            else { $alt = Join-Path $env:LOCALAPPDATA 'Microsoft\WindowsApps\winget.exe'; if (Test-Path -LiteralPath $alt) { $exe = $alt } }
            if ($exe) { [void](& $exe source update --name winget --disable-interactivity 2>&1) }
        } catch { }
    }
    elseif ($Key -eq 'WINGETHOME') {
        # ExtraArgs = "<result file>|<id,id,...>". Writes one line per app: Id <TAB> its website (empty when winget has none).
        $parts = $ExtraArgs -split '\|', 2
        $outFile = $parts[0]
        $rows = New-Object System.Collections.ArrayList
        try {
            $exe = ''
            $found = Get-Command winget.exe -ErrorAction SilentlyContinue | Select-Object -First 1
            if ($found) { $exe = [string]$found.Source }
            else { $alt = Join-Path $env:LOCALAPPDATA 'Microsoft\WindowsApps\winget.exe'; if (Test-Path -LiteralPath $alt) { $exe = $alt } }
            if ($exe -and $parts.Count -gt 1) {
                [Console]::OutputEncoding = [Text.Encoding]::UTF8
                foreach ($appId in @($parts[1] -split ',')) {
                    $appId = $appId.Trim()
                    if ($appId -notmatch '^[A-Za-z0-9][A-Za-z0-9._+\-]*$') { continue }
                    $text = (& $exe show --id $appId --exact --source winget --accept-source-agreements --disable-interactivity 2>&1 | Out-String)
                    $url = ''
                    foreach ($label in 'Homepage', 'Publisher Url', 'Package Url') {
                        if (-not $url) { $m = [regex]::Match($text, '(?im)^\s*' + $label + ':\s*(https?://\S+)'); if ($m.Success) { $url = $m.Groups[1].Value } }
                    }
                    [void]$rows.Add($appId + "`t" + $url)
                }
            }
        } catch { }
        [IO.File]::WriteAllLines($outFile + '.tmp', [string[]]$rows.ToArray(), (New-Object Text.UTF8Encoding($false)))
        Move-Item -LiteralPath ($outFile + '.tmp') -Destination $outFile -Force
    }
    elseif ($Key -eq 'WINGETAPPS') {
        # ExtraArgs = winget package ids, comma separated. Installed one after the other (winget does not install in parallel).
        $ids = @($ExtraArgs -split ',' | ForEach-Object { $_.Trim() } | Where-Object { $_ })
        $exe = ''
        $found = Get-Command winget.exe -ErrorAction SilentlyContinue | Select-Object -First 1
        if ($found) { $exe = [string]$found.Source }
        else { $alt = Join-Path $env:LOCALAPPDATA 'Microsoft\WindowsApps\winget.exe'; if (Test-Path -LiteralPath $alt) { $exe = $alt } }
        $hasMark = [bool](Get-Command Add-FailedKey -ErrorAction SilentlyContinue)
        if (-not $exe) {
            Write-Status 'winget is not installed on this PC - use the Winget entry in the Setup tab first.' 'Bad'
            if ($hasMark) { foreach ($id in $ids) { Add-FailedKey ('WG:' + $id) } }
        } else {
            [Console]::OutputEncoding = [Text.Encoding]::UTF8
            $n = 0
            $bad = 0
            foreach ($id in $ids) {
                $n++
                Write-Status ('[{0}/{1}] Installing {2} ...' -f $n, $ids.Count, $id) 'Info'
                $code = -1
                try {
                    # Name the source: otherwise winget also asks msstore, and when that one fails (certificate, proxy, offline) the whole install stops
                    $src = @('--source', 'winget')
                    if ($id -cmatch '^[A-Z0-9]{12}$') { $src = @('--source', 'msstore') }      # a Microsoft Store product id
                    & $exe install --id $id --exact @src --silent --accept-package-agreements --accept-source-agreements --disable-interactivity 2>&1 | ForEach-Object {
                        $s = (([string]$_) -replace '^.*\r', '').Trim()
                        if ($s -and $s -notmatch '^[\-\\|/ ]+$' -and $s -notmatch '[\u2580-\u259F]' -and $s -notmatch '^\d+(\.\d+)?\s*(KB|MB|GB)\s*/') { Write-Status ('    ' + $s) 'Dim' }
                    }
                    $code = $LASTEXITCODE
                } catch { Write-Status ('    ' + $_.Exception.Message) 'Warn' }
                if ($code -eq 0 -or $code -eq 3010 -or $code -eq -1978335189 -or $code -eq -1978335135) { Write-Status ('{0}: done.' -f $id) 'Good' }
                else {
                    Write-Status ('{0}: failed (code {1}).' -f $id, $code) 'Warn'
                    $bad++
                    if ($hasMark) { Add-FailedKey ('WG:' + $id) }
                }
            }
            if ($bad -eq 0) { Write-Status ('All {0} app(s) done.' -f $ids.Count) 'Good' }
            else { Write-Status ('{0} of {1} app(s) failed - Retry failed runs only those again.' -f $bad, $ids.Count) 'Warn' }
        }
    }
    elseif ($Key -eq 'SELECTION') {
        # ExtraArgs = "<group key>|<ticked keys, comma separated>"
        $parts = $ExtraArgs -split '\|', 2
        [void](Invoke-ToolSelection -GroupKey $parts[0].Trim().ToUpper() -Keys @($parts[1] -split ','))
    }
    elseif ($Key -ne 'WARM') {
        $started = Invoke-ToolByKey -Key $Key -ExtraArgs $ExtraArgs
        $isGroupKey = ($script:Catalog.Contains($Key) -and (Get-ToolType $script:Catalog[$Key]) -eq 'group')
        if (-not $started -and -not $isGroupKey -and (Get-Command Add-FailedKey -ErrorAction SilentlyContinue)) { Add-FailedKey $Key }      # lets the window offer "Retry failed"
        # Scripts print their progress for as long as they run: stay until they finish, so the window shows it all live
        # and the progress bar ends when the work really ends. (Programs with their own window are not waited for.)
        $launched = $script:LastStart
        if ($started -and $launched -and $launched.Process -and -not $launched.Interactive -and @('ps1', 'web') -contains $launched.Type) {
            try {
                $launched.Process.WaitForExit()
                $code = $launched.Process.ExitCode
                if ($code -eq 0) { Write-Status ('{0} finished.' -f $launched.Name) 'Good' }
                else {
                    Write-Status ('{0} finished with exit code {1}.' -f $launched.Name, $code) 'Warn'
                    if (-not $isGroupKey -and (Get-Command Add-FailedKey -ErrorAction SilentlyContinue)) { Add-FailedKey $Key }
                }
            } catch { }
        }
    }
} catch {
    $script:GuiQueue.Enqueue([pscustomobject]@{ Kind = 'Bad'; Message = ('Stopped: ' + $_.Exception.Message) })
}
'@
    $text = $template.Replace('@@FUNCTIONS@@', $functions.ToString()).Replace('@@SYSINFO@@', $script:GuiSysInfoCode).Replace('@@DISKS@@', $script:GuiDiskCode).Replace('@@STATE@@', $statePath.Replace("'", "''"))
    $path = Join-Path $script:WorkDir 'worker.ps1'
    [IO.File]::WriteAllText($path, $text, (New-Object Text.UTF8Encoding($true)))
    return $path
}

function script:ConvertTo-PsLiteral {
    param([string]$Text)
    return ("'" + $Text.Replace("'", "''") + "'")
}

function script:Start-GuiProcess {
    # Starts worker.ps1 hidden. The command is passed encoded, so no quote or space in a path can break it, and any
    # error inside the helper (even a typo in the helper script) is written to the status file instead of vanishing.
    # It is started directly (no Windows shell involved), which is quicker and cannot stall the window.
    param([string]$Key, [string]$StatusFile, [string]$ExtraArgs = '', [string]$CommandFile = '')
    $psExe = Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe'
    if (-not (Test-Path -LiteralPath $psExe)) { $psExe = 'powershell.exe' }
    $call = '& {0} -Key {1} -StatusFile {2}' -f (ConvertTo-PsLiteral $script:GuiWorker), (ConvertTo-PsLiteral $Key), (ConvertTo-PsLiteral $StatusFile)
    if ($ExtraArgs)   { $call += (' -ExtraArgs ' + (ConvertTo-PsLiteral $ExtraArgs)) }
    if ($CommandFile) { $call += (' -CommandFile ' + (ConvertTo-PsLiteral $CommandFile) + ' -ParentPid ' + $PID) }
    $command = 'try { ' + $call + ' } catch { Add-Content -LiteralPath ' + (ConvertTo-PsLiteral $StatusFile) + ' -Value ("Bad|Helper error: " + $_.Exception.Message) -Encoding UTF8 }'
    $encoded = [Convert]::ToBase64String([Text.Encoding]::Unicode.GetBytes($command))
    $info = New-Object System.Diagnostics.ProcessStartInfo
    $info.FileName = $psExe
    $info.Arguments = '-NoProfile -NonInteractive -ExecutionPolicy Bypass -EncodedCommand ' + $encoded
    $info.UseShellExecute = $false
    $info.CreateNoWindow = $true
    $info.WindowStyle = [System.Diagnostics.ProcessWindowStyle]::Hidden
    $process = [System.Diagnostics.Process]::Start($info)
    # Helpers (and the tools they start) run slightly below the window's priority. On a slow or busy PC the window
    # then still answers clicks while installers and downloads are working.
    try { $process.PriorityClass = [System.Diagnostics.ProcessPriorityClass]::BelowNormal } catch { }
    return $process
}

function script:Start-GuiWarmWorker {
    # Keeps one helper loaded and waiting, so the next click does not pay for starting PowerShell.
    try {
        $id = [guid]::NewGuid().ToString('N').Substring(0, 8)
        $status = Join-Path $script:WorkDir ('status-{0}.log' -f $id)
        $command = Join-Path $script:WorkDir ('cmd-{0}.txt' -f $id)
        $process = Start-GuiProcess -Key 'WARM' -StatusFile $status -CommandFile $command
        $script:GuiWarm = @{ Process = $process; Status = $status; Command = $command }
    } catch {
        $script:GuiWarm = $null
        Write-Log ('Could not start a warm helper: ' + $_.Exception.Message) 'WARN'
    }
}

function script:Stop-GuiWarmWorker {
    if ($script:GuiWarm) { try { if (-not $script:GuiWarm.Process.HasExited) { $script:GuiWarm.Process.Kill() } } catch { } }
    $script:GuiWarm = $null
}

function script:Start-GuiAction {
    # Runs a tool in a helper process. -Silent = a background lookup (no "running" indicator).
    param([string]$Key, [string]$ExtraArgs = '', [switch]$Silent, [string]$JsonPath = '')
    $clock = [Diagnostics.Stopwatch]::StartNew()
    if (-not $Silent -and $Key -ne 'SYSINFO' -and $script:Catalog.Contains($Key)) {      # the "System information" entry shows its page inside this window
        $infoUrl = ''
        try { $infoUrl = (@(Get-Prop $script:Catalog[$Key] 'Url' '') -join ',') } catch { }
        if ($infoUrl -match '(?i)[\\/]SystemInfo\.ps1(\?.*)?$') { Show-GuiSystemInfo; return }
    }
    if (-not $script:GuiWorker) { $script:GuiWorker = New-GuiWorker }          # normally already made by the start-up steps
    $label = $Key
    if ($Key -eq 'SELECTION') { $label = 'the selected tools' }
    elseif ($Key -eq 'WINGETAPPS') { $label = 'winget apps' }
    elseif ($Key -eq 'LAPTEST') { $label = 'system check' }
    elseif ($script:Catalog.Contains($Key)) { $label = [string]$script:Catalog[$Key].Name }
    if (-not $Silent) {                                                   # the same thing twice at once would only clash
        for ($i = 0; $i -lt $script:GuiJobs.Count; $i++) {
            $other = $script:GuiJobs[$i]
            if (-not $other.Silent -and $other.Key -eq $Key -and $other.Args -eq $ExtraArgs) {
                Add-GuiLogLine 'Warn' ('{0} is already running - wait for it to finish.' -f $label)
                return
            }
        }
    }
    if (-not $Silent) { Add-GuiLogLine 'Head' $label }

    try {
        $warm = $script:GuiWarm
        $ready = $false
        if ($warm -and $Key -ne 'SYSINFO' -and $Key -ne 'HEALTH' -and $Key -ne 'CHECKLIST' -and $Key -ne 'LAPTEST' -and $Key -ne 'DISPLAY' -and $Key -ne 'DISKS') {
            try { $ready = (-not $warm.Process.HasExited) -and (Test-Path -LiteralPath ($warm.Command + '.ready')) } catch { $ready = $false }
        }
        if ($ready) {
            # hand the command to the helper that is already waiting
            $tmp = $warm.Command + '.tmp'
            [IO.File]::WriteAllLines($tmp, [string[]]@($Key, $ExtraArgs))
            Move-Item -LiteralPath $tmp -Destination $warm.Command -Force
            $process = $warm.Process
            $statusFile = $warm.Status
            $script:GuiWarm = $null
            $script:GuiWarmDue = (Get-Date).AddMilliseconds(600)           # the next warm helper is prepared shortly after, not during the click
        } else {
            $statusFile = Join-Path $script:WorkDir ('status-{0}.log' -f [guid]::NewGuid().ToString('N').Substring(0, 8))
            $process = Start-GuiProcess -Key $Key -StatusFile $statusFile -ExtraArgs $ExtraArgs
        }
        [void]$script:GuiJobs.Add(@{ Process = $process; Key = $Key; Args = $ExtraArgs; Label = $label; File = $statusFile; Offset = 0; Partial = ''
                               Pending = (New-Object 'Collections.Generic.Queue[string]'); Lines = 0; Silent = [bool]$Silent
                               Json = $JsonPath; Started = (Get-Date); Warned = $false; Got1 = $false; Got2 = $false; Got3 = $false })
    } catch {
        Add-GuiLogLine 'Bad' ('Could not start {0}: {1}' -f $label, $_.Exception.Message)
    }
    Update-GuiBusy
    if ($script:GuiHome -and -not $Silent) { try { Show-GuiHome } catch { } }
    if ($clock.ElapsedMilliseconds -gt 250) { Write-Log ('PERF: starting {0} took {1} ms' -f $label, $clock.ElapsedMilliseconds) 'PERF' }
}

function script:Remove-GuiJob {
    param($Job)
    $position = $script:GuiJobs.IndexOf($Job)
    if ($position -ge 0) { $script:GuiJobs.RemoveAt($position) }
}

function script:Update-GuiBusy {
    $bar = $script:GuiWindow.FindName('BusyBar')
    $label = $script:GuiWindow.FindName('ActivityLabel')
    $running = 0
    for ($i = 0; $i -lt $script:GuiJobs.Count; $i++) { if (-not $script:GuiJobs[$i].Silent) { $running++ } }
    if ($running -gt 0) { $text = ('LIVE ACTIVITY  -  {0} running' -f $running); $visible = 'Visible' }
    else { $text = 'LIVE ACTIVITY'; $visible = 'Hidden' }
    if ($label.Text -ne $text) { $label.Text = $text }
    if ([string]$bar.Visibility -ne $visible) { $bar.Visibility = $visible }
    try {                                                                       # the taskbar button shows work in progress / the result
        $ti = $script:GuiWindow.TaskbarItemInfo
        if ($ti) {
            if ($running -gt 0 -and $script:GuiAlerts) { $script:GuiAlertPending = $false; $ti.ProgressState = 'Indeterminate' }
            elseif (-not $script:GuiAlertPending) { $ti.ProgressState = 'None' }
        }
    } catch { }
}

# ---------------------------------------------------------------- the activity log
function script:Add-GuiLogLines {
    # Adds lines to the Live activity panel with a single, cheap call. The panel is coloured: the time is dim, a dot shows the kind
    # (green = done, amber = look at it, red = failed, blue = information), warnings and errors are tinted, and what a tool prints is indented.
    # $Items = an array or ArrayList of  @{ Kind = Head | Info | Good | Warn | Bad | Dim | Out ; Message = '...' }
    param($Items)
    if ($null -eq $Items -or $Items.Count -eq 0) { return }
    try {
        $box = $script:GuiWindow.FindName('LogBox')
        $doc = $box.Document
        $atEnd = $true
        try { $atEnd = (($box.VerticalOffset + $box.ViewportHeight + 40) -ge $box.ExtentHeight) } catch { }     # follow the new lines only while the end is in view
        $time = (Get-Date -Format 'HH:mm:ss') + '  '
        $dot = [string][char]0x25CF + ' '
        $arrow = [string][char]0x25BA + ' '
        $bar = [string][char]0x2502 + ' '
        $fg = [Windows.Documents.TextElement]::ForegroundProperty
        for ($n = 0; $n -lt $Items.Count; $n++) {
            $item = $Items[$n]
            $kind = [string]$item.Kind
            $msg = [string]$item.Message
            $p = New-Object Windows.Documents.Paragraph
            $p.Margin = New-Object Windows.Thickness 0
            if ($kind -eq 'Head') {
                $p.Margin = New-Object Windows.Thickness 0, 8, 0, 2
                $r = New-Object Windows.Documents.Run ($arrow + $msg)
                $r.FontWeight = [Windows.FontWeights]::SemiBold
                $r.SetResourceReference($fg, 'Accent')
                [void]$p.Inlines.Add($r)
            } elseif ($kind -eq 'Out') {
                $p.Margin = New-Object Windows.Thickness 82, 0, 0, 0
                $r1 = New-Object Windows.Documents.Run $bar
                $r1.SetResourceReference($fg, 'Dim')
                $r2 = New-Object Windows.Documents.Run $msg
                $r2.SetResourceReference($fg, 'Text')
                [void]$p.Inlines.Add($r1)
                [void]$p.Inlines.Add($r2)
            } else {
                $dotRole = 'Dim'; $msgRole = 'Text'
                switch ($kind) {
                    'Good' { $dotRole = 'Good' }
                    'Warn' { $dotRole = 'Warn'; $msgRole = 'Warn' }
                    'Bad'  { $dotRole = 'Bad'; $msgRole = 'Bad' }
                    'Info' { $dotRole = 'Accent' }
                    'Dim'  { $dotRole = 'Dim'; $msgRole = 'Dim' }
                }
                $p.Margin = New-Object Windows.Thickness 82, 0, 0, 0
                $p.TextIndent = -82.0
                $r0 = New-Object Windows.Documents.Run $time
                $r0.SetResourceReference($fg, 'Dim')
                $r1 = New-Object Windows.Documents.Run $dot
                $r1.SetResourceReference($fg, $dotRole)
                $r2 = New-Object Windows.Documents.Run $msg
                $r2.SetResourceReference($fg, $msgRole)
                [void]$p.Inlines.Add($r0)
                [void]$p.Inlines.Add($r1)
                [void]$p.Inlines.Add($r2)
            }
            [void]$doc.Blocks.Add($p)
        }
        $script:GuiLogChars += $Items.Count                                    # (counts lines now)
        if ($script:GuiLogChars -gt 700) {                                      # keep the log short so it stays quick
            for ($k = 0; $k -lt 250; $k++) { $first = $doc.Blocks.FirstBlock; if ($first) { [void]$doc.Blocks.Remove($first) } }
            $script:GuiLogChars = $doc.Blocks.Count
        }
        if ($atEnd) { $box.ScrollToEnd() }
    } catch { Write-Log ('Activity lines failed: ' + $_.Exception.Message) 'WARN' }
}

function script:Add-GuiLogLine {
    param([string]$Kind, [string]$Message)
    $one = New-Object System.Collections.ArrayList
    [void]$one.Add(@{ Kind = $Kind; Message = $Message })
    Add-GuiLogLines $one
}

function script:Read-GuiJobOutput {
    # Reads only what a helper has added to its status file since the last look (never the whole file again).
    param($Job)
    if (-not (Test-Path -LiteralPath $Job.File)) { return }
    $buffer = $null; $count = 0
    try {
        $stream = [IO.File]::Open($Job.File, [IO.FileMode]::Open, [IO.FileAccess]::Read, [IO.FileShare]::ReadWrite)
        try {
            if ($stream.Length -le $Job.Offset) { return }
            [void]$stream.Seek($Job.Offset, [IO.SeekOrigin]::Begin)
            $buffer = New-Object byte[] 65536
            $count = $stream.Read($buffer, 0, $buffer.Length)
            $Job.Offset += $count
        } finally { $stream.Dispose() }
    } catch { return }
    if ($count -le 0) { return }
    $text = $Job.Partial + [Text.Encoding]::UTF8.GetString($buffer, 0, $count).TrimStart([char]0xFEFF)
    $parts = $text -split "`r?`n"
    $Job.Partial = [string]$parts[$parts.Count - 1]                         # an unfinished last line waits for the next read
    for ($i = 0; $i -lt $parts.Count - 1; $i++) { if ($parts[$i] -ne '') { $Job.Pending.Enqueue([string]$parts[$i]) } }
    if ($Job.Pending.Count -gt 3000) {                                       # a very chatty tool: skip the oldest lines
        $skipped = $Job.Pending.Count - 800
        for ($i = 0; $i -lt $skipped; $i++) { [void]$Job.Pending.Dequeue() }
        $Job.Pending.Enqueue(('Warn|{0} lines were skipped to keep the window quick (the log file has them all).' -f $skipped))
    }
}

function script:Write-GuiDuplicateNote {
    # Two entries that start the very same file with the same options (for example one in tools.json and one in extra.json): both stay, and
    # a one-click run starts that file only once. A note in the log says which ones.
    $seen = @{}
    $notes = New-Object System.Collections.ArrayList
    foreach ($k in @($script:Catalog.Keys)) {
        $tool = $script:Catalog[$k]
        $type = Get-ToolType $tool
        if ($type -eq 'group' -or $type -eq 'menu') { continue }
        $url = (@(Get-Prop $tool 'Url' '') -join ',').Trim()
        if (-not $url) { continue }
        $sig = ($url + '|' + [string](Get-Prop $tool 'Args' '') + '|' + [string](Get-Prop $tool 'OneClickArgs' '')).ToLower()
        if ($seen.ContainsKey($sig)) { [void]$notes.Add(('{0} = {1}' -f [string]$script:Catalog[$seen[$sig]].Name, [string]$tool.Name)) } else { $seen[$sig] = $k }
    }
    if ($notes.Count -gt 0) { Add-GuiLogLine 'Dim' ('Listed twice (both kept; one-click starts the file once): ' + ($notes.ToArray() -join ';  ')) }
}

function script:Invoke-GuiBootStep {
    # Background preparation, one small step at a time, started only after the window is visible and responding:
    #   step 0: write the helper script    step 1: read this PC's details    step 2: start the waiting ("warm") helper
    # so a slow PC never has to load several PowerShell processes at once while the window is still appearing.
    try {
        switch ($script:GuiBootStep) {
            0 {
                $script:GuiWorker = New-GuiWorker
                try { Write-GuiDuplicateNote } catch { }
                $parseErrors = $null; $parseTokens = $null
                [void][System.Management.Automation.Language.Parser]::ParseFile($script:GuiWorker, [ref]$parseTokens, [ref]$parseErrors)
                if ($parseErrors -and $parseErrors.Count -gt 0) {
                    Add-GuiLogLine 'Bad' ('The helper script has a problem: {0} (line {1}). Tools cannot start until this is fixed.' -f $parseErrors[0].Message, $parseErrors[0].Extent.StartLineNumber)
                }
                $script:GuiBootStep = 1
                $script:GuiBootDue = (Get-Date).AddMilliseconds(400)
            }
            1 {
                Start-GuiSysInfo
                $script:GuiBootStep = 2
                $script:GuiBootDue = (Get-Date).AddMilliseconds(500)
            }
            2 {
                $info = $null
                for ($i = 0; $i -lt $script:GuiJobs.Count; $i++) { if ($script:GuiJobs[$i].Key -eq 'SYSINFO') { $info = $script:GuiJobs[$i] } }
                $waited = 0
                if ($info) { $waited = ((Get-Date) - $info.Started).TotalSeconds }
                if ($info -and -not $info.Got2 -and $waited -lt 25) { $script:GuiBootDue = (Get-Date).AddMilliseconds(500); return }   # let the details finish first
                if ((Get-Prop $script:Config 'WarmHelper' $true) -ne $false) { Start-GuiWarmWorker }
                $script:GuiBootStep = 3
            }
        }
    } catch {
        Write-Log ('Start-up step {0}: {1}' -f $script:GuiBootStep, $_.Exception.Message) 'WARN'
        Add-GuiLogLine 'Warn' ('Start-up step {0} failed: {1}' -f $script:GuiBootStep, $_.Exception.Message)
        $script:GuiBootStep++
        $script:GuiBootDue = (Get-Date).AddMilliseconds(500)
    }
}

function script:Update-GuiActivity {
    # Runs every 250 ms. It does a small, fixed amount of work each time, so the window always stays responsive.
    # (Collections of tools are only ever walked by index here - never converted with @() or piped.)
    $clock = [Diagnostics.Stopwatch]::StartNew()
    try { Update-GuiDisplayFit } catch { }
    if ($script:GuiBuildTask) { Update-GuiBuildTask }
    elseif (-not $script:GuiBuildTried -and $script:GuiBootStep -ge 3) { Start-GuiBuildFetch }                                          # the screen changed (a graphics driver, a resolution change)? fit the window now
    if ($script:GuiBootStep -lt 3 -and (Get-Date) -ge $script:GuiBootDue) { Invoke-GuiBootStep }
    if ($script:GuiWarmDue -and (Get-Date) -ge $script:GuiWarmDue) {           # prepare the next waiting helper
        $script:GuiWarmDue = $null
        if (-not $script:GuiWarm) { Start-GuiWarmWorker }
    }
    if ($script:GuiNumDue -and (Get-Date) -ge $script:GuiNumDue) { try { Complete-GuiNumberKey } catch { $script:GuiNumBuf = ''; $script:GuiNumDue = $null } }
    if ($script:GuiFocusMenu) {
        $script:GuiFocusMenu = $false
        try { if ($script:GuiWindow.FindName('MainMenuPopup').IsOpen) { [void]$script:GuiWindow.FindName('MenuTextBtn').Focus() } } catch { }
    }
    if ($script:GuiHome -and $script:GuiLiveDue -and (Get-Date) -ge $script:GuiLiveDue) {
        try { Update-GuiHomeLive } catch { $script:GuiLiveDue = (Get-Date).AddSeconds(5); Write-Log ('Home live refresh: ' + $_.Exception.Message) 'WARN' }
    }
    if ($script:GuiAppsOn) { Update-GuiAppTasks }
    if ($script:GuiJobs.Count -eq 0 -and -not $script:GuiReloadPending) { return }   # idle: nothing to do
    $batch = New-Object System.Collections.ArrayList
    $budget = 25
    $healthWanted = $false; $homeDirty = $false; $liveSeen = $false; $liveText = ''; $clearLive = $false           # the one-line live progress strip (a tool's progress bar)
    for ($index = $script:GuiJobs.Count - 1; $index -ge 0; $index--) {
        $job = $script:GuiJobs[$index]
        try {
            try { Read-GuiJobOutput $job } catch { Write-Log ('Status read: ' + $_.Exception.Message) 'WARN' }
            $finished = $true
            try { $finished = $job.Process.HasExited } catch { }

            while ($budget -gt 0 -and $job.Pending.Count -gt 0) {          # show a limited number of lines per refresh
                $line = $job.Pending.Dequeue()
                $budget--
                $job.Lines++
                if ($line.Trim().Length -eq 0) { continue }                  # empty lines add nothing
                $split = $line.IndexOf('|')
                if ($line.StartsWith('Live|')) {                           # progress bar: shown in the strip under the log, replaced each time
                    $liveSeen = $true; $liveText = $line.Substring(5); $job.HadLive = $true
                    continue
                }
                try { Write-Log ('{0} | {1}' -f $job.Label, $line) 'OUT' } catch { }          # what a tool prints also goes to the log file
                if ($split -lt 1) { [void]$batch.Add(@{ Kind = 'Out'; Message = $line }) }
                else { [void]$batch.Add(@{ Kind = $line.Substring(0, $split); Message = $line.Substring($split + 1) }) }
                if ($job.Key -eq 'WINGETAPPS') { try { Update-GuiAppState $line } catch { } }
            }

            if ($job.Key -eq 'SYSINFO') { Update-GuiSysInfoFiles $job }
            elseif ($job.Key -eq 'CHECKLIST' -and $job.Json -and (Test-Path -LiteralPath $job.Json)) {
                $stamp = [IO.File]::GetLastWriteTimeUtc($job.Json).Ticks
                if ($stamp -ne $job.Stamp) { $job.Stamp = $stamp; if (Import-GuiSysInfoRows $job.Json) { $script:GuiCheckDirty = $true } }
            }
            elseif (($job.Key -eq 'LAPTEST' -or $job.Key -eq 'DISPLAY') -and $job.Json -and (Test-Path -LiteralPath $job.Json)) {
                $stamp = [IO.File]::GetLastWriteTimeUtc($job.Json).Ticks
                if ($stamp -ne $job.Stamp) {
                    $job.Stamp = $stamp
                    if (Import-GuiSysInfoRows $job.Json) { if ($job.Key -eq 'LAPTEST') { $script:GuiCheckDirty = $true } else { $homeDirty = $true } }
                }
            }
            elseif ($job.Key -eq 'HEALTH' -and -not $job.Got3 -and $job.Json -and (Test-Path -LiteralPath $job.Json)) {
                if (Import-GuiSysInfoRows $job.Json) { $job.Got3 = $true; $script:GuiHealthAt = Get-Date; if ($script:GuiHome) { $homeDirty = $true } }
            }

            if ($finished) {
                try { Read-GuiJobOutput $job } catch { }                    # the last lines written just before it ended
                if ($job.Pending.Count -gt 0) { continue }                  # finish after every line has been shown
                Remove-GuiJob $job
                if ($job.HadLive) { $clearLive = $true }
                $code = ''
                try { $code = [string]$job.Process.ExitCode } catch { }
                $failedKeys = @()
                if (-not $job.Silent) {                                      # tools that failed inside this run (written by Run.ps1)
                    try {
                        $failFile = $job.File + '.failed'
                        if (Test-Path -LiteralPath $failFile) {
                            $failedKeys = @([IO.File]::ReadAllLines($failFile) | ForEach-Object { $x = ([string]$_).Trim(); if ($x -notlike 'WG:*') { $x = $x.ToUpper() }; $x } | Where-Object { $_ } | Select-Object -Unique)
                            Remove-Item -LiteralPath $failFile -Force -ErrorAction SilentlyContinue
                        }
                    } catch { }
                }
                Remove-Item -LiteralPath $job.File -Force -ErrorAction SilentlyContinue
                if ($job.Key -eq 'CHECKLIST') { try { [void](Import-GuiSysInfoRows $job.Json) } catch { }; $script:GuiCheckDirty = $true }
                if ($job.Key -eq 'LAPTEST') { try { [void](Import-GuiSysInfoRows $job.Json) } catch { }; $script:GuiCheckDirty = $true }
                if ($job.Key -eq 'DISPLAY') {
                    try { [void](Import-GuiSysInfoRows $job.Json) } catch { }
                    if (-not $script:GuiSysMap.Contains('H.DisplayModes')) { $script:GuiSysMap['H.DisplayModes'] = '0|||' }       # the helper ended without an answer: stop waiting
                    $homeDirty = $true
                }
                if ($job.Key -eq 'DISKS') {
                    try { [void](Import-GuiDiskRows $job.Json) } catch { }
                    $script:GuiDiskBusy = $false
                    if (-not $script:GuiDiskMap) { $script:GuiDiskMap = [ordered]@{ 'D.Count' = '0' } }          # the helper ended without an answer: stop waiting
                    if (Test-GuiPageIs '__DISKS') { try { Show-GuiDiskHealth } catch { Write-Log ('Disk health refresh: ' + $_.Exception.Message) 'WARN' } }
                }
                if ($job.Key -eq 'WINGETAPPS') {
                    $script:GuiAppProgress = ''
                    foreach ($sk in @($script:GuiAppState.Keys)) {                 # the engine's own failed list decides, not the text of the log
                        $sv = [string]$script:GuiAppState[$sk]
                        if ($sv -eq 'queued' -or $sv -eq 'installing') {
                            if ($failedKeys -contains ('WG:' + $sk)) { Set-GuiAppState $sk 'failed' }
                            elseif ($code -eq '0') { Set-GuiAppState $sk 'done' }
                            else { Set-GuiAppState $sk 'failed' }
                        } elseif ($sv -eq 'failed' -and $code -eq '0' -and ($failedKeys -notcontains ('WG:' + $sk))) { Set-GuiAppState $sk 'done' }
                    }
                    $script:GuiAppsDirty = $true
                }
                if ($job.Key -eq 'WINGETHOME') { try { Import-GuiAppHomes $job.Json } catch { $script:GuiAppHomeBusy = $false } }
                if ($job.Key -eq 'WINGETSEARCH') { try { Import-GuiAppResults $job.Json } catch { $script:GuiAppSearching = $false; $script:GuiAppStatus = 'The search result could not be read.' }; $script:GuiAppsDirty = $true }
                if (-not $job.Silent) {
                    $failedNow = @(Update-GuiRetry $job $code $failedKeys)
                    [void]$script:GuiHistory.Add(@{ Label = $job.Label; Code = $code; At = (Get-Date); Failed = $failedNow })
                    Invoke-GuiAlert (($code -eq '0') -and $failedNow.Count -eq 0) (((Get-Date) - $job.Started).TotalSeconds)
                    $noticeKind = 'Good'
                    if (-not (($code -eq '0') -and $failedNow.Count -eq 0)) { $noticeKind = 'Warn' }
                    $noticeText = Get-GuiJobNotice $job $code $failedNow
                    Add-GuiNotice $noticeKind $noticeText
                    if ($script:GuiHome) { $homeDirty = $true }
                    $healthWanted = $true
                    if ($job.Lines -eq 0 -and $code -ne '0') { [void]$batch.Add(@{ Kind = 'Warn'; Message = ('{0}: the helper ended without any message (exit code {1}). See the log in C:\ProgramData\BlueSetup\logs.' -f $job.Label, $code) }) }
                    else { [void]$batch.Add(@{ Kind = $noticeKind; Message = $noticeText }) }
                }
                if ($job.Key -eq 'HEALTH') { if (-not $job.Got3 -and $job.Json -and (Test-Path -LiteralPath $job.Json) -and (Import-GuiSysInfoRows $job.Json)) { $script:GuiHealthAt = Get-Date }; $homeDirty = $true }
                if ($job.Key -eq 'SYSINFO') { Update-GuiSysInfoFiles $job; if (-not $job.Got1) { Show-GuiInfoNote 'System information could not be read (see Live activity).' } }
            }
            elseif ($job.Key -eq 'SYSINFO' -and -not $job.Warned -and ((Get-Date) - $job.Started).TotalSeconds -gt 45) {
                $job.Warned = $true
                [void]$batch.Add(@{ Kind = 'Warn'; Message = 'Reading the PC details is taking longer than usual (a slow disk or Windows management service)...' })
            }
        } catch {
            Write-Log ('Window refresh error: ' + $_.Exception.Message) 'WARN'
            [void]$batch.Add(@{ Kind = 'Bad'; Message = ('Refresh problem: ' + $_.Exception.Message) })
            try { Remove-GuiJob $job } catch { }
        }
    }
    if ($batch.Count -gt 0) { Add-GuiLogLines $batch }
    if ($healthWanted -and $script:GuiHome) { try { Start-GuiHealth } catch { } }
    if ($script:GuiAppsDirty) {
        $script:GuiAppsDirty = $false
        if ($script:GuiAppsOn) { try { Show-GuiApps -Redraw } catch { Write-Log ('Apps refresh: ' + $_.Exception.Message) 'WARN' } }
    }
    if ($script:GuiCheckDirty) {
        $script:GuiCheckDirty = $false
        if ($script:GuiChecklistOn) { try { Show-GuiChecklist -Redraw } catch { Write-Log ('Checklist refresh: ' + $_.Exception.Message) 'WARN' } }
        elseif ($script:GuiLapOn) { try { Show-GuiLaptop -Redraw } catch { Write-Log ('System check refresh: ' + $_.Exception.Message) 'WARN' } }
    }
    if ($homeDirty -and $script:GuiHome) { try { Show-GuiHome } catch { Write-Log ('Home refresh: ' + $_.Exception.Message) 'WARN' } }
    if ($liveSeen -or $clearLive) {
        try {
            $strip = $script:GuiWindow.FindName('LiveLine')
            if ($liveSeen -and $liveText.Trim()) { $strip.Text = $liveText; $strip.Visibility = 'Visible' }
            else { $strip.Text = ''; $strip.Visibility = 'Collapsed' }
        } catch { Write-Log ('Live strip: ' + $_.Exception.Message) 'WARN' }
    }
    try { Update-GuiBusy } catch { }
    try { Update-GuiReload } catch { }
    if ($clock.ElapsedMilliseconds -gt 250) { Write-Log ('PERF: window refresh took {0} ms ({1} jobs, {2} lines)' -f $clock.ElapsedMilliseconds, $script:GuiJobs.Count, $batch.Count) 'PERF' }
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
    if ($script:GuiCompact) {
        $card.Width = 206
        $card.Margin = New-Object Windows.Thickness 0, 0, 8, 8
        $card.Padding = New-Object Windows.Thickness 10, 6, 10, 6
    }

    $dock = New-Object Windows.Controls.DockPanel

    # numbered badge
    $badge = New-Object Windows.Controls.Border
    $badge.Width = 32; $badge.Height = 32
    $badge.CornerRadius = New-Object Windows.CornerRadius 9
    $badge.Margin = New-Object Windows.Thickness 0, 0, 12, 0
    if ($script:GuiCompact) { $badge.Width = 26; $badge.Height = 26; $badge.Margin = New-Object Windows.Thickness 0, 0, 9, 0 }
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
    Set-GuiIconText $name ([string]$tool.Name) (Get-GuiToolIconKey $Key 'dot') 17 'Group'
    $name.FontWeight = [Windows.FontWeights]::SemiBold
    $name.TextWrapping = 'Wrap'                      # a long name goes on a second line instead of being cut off
    $name.MaxHeight = 40
    $name.ToolTip = [string]$tool.Name
    $name.SetResourceReference([Windows.Controls.TextBlock]::ForegroundProperty, 'Text')
    [void]$stack.Children.Add($name)

    $desc = New-Object Windows.Controls.TextBlock
    $desc.Text = [string](Get-Prop $tool 'Desc' '')
    $desc.FontSize = 12
    $desc.TextWrapping = 'Wrap'                      # the description sits under the title, up to three lines
    $desc.MaxHeight = 50
    $desc.ToolTip = [string](Get-Prop $tool 'Desc' '')
    $desc.SetResourceReference([Windows.Controls.TextBlock]::ForegroundProperty, 'Dim')
    [void]$stack.Children.Add($desc)
    if ($script:GuiCompact) { $desc.Visibility = 'Collapsed'; $card.ToolTip = [string](Get-Prop $tool 'Desc' '') }
    [void]$dock.Children.Add($stack)

    # no pinned hash? a small * says so
    if ($script:Config.VerifyHashes -and @('group', 'menu') -notcontains $kind -and -not (Get-Prop $tool 'Sha256')) {
        [void]$name.Inlines.Add((New-Object Windows.Documents.Run '  *'))
        $card.ToolTip = 'No hash pinned - runs without an integrity check'
    }

    $card.Content = $dock
    $card.Add_Click({ param($sender, $e) Invoke-GuiKey ([string]$sender.Tag) })
    return $card
}

function script:Show-GuiPage {
    param([string]$MenuKey = '')
    if ($MenuKey -eq '__HOME') { Show-GuiHome; return }
    $script:GuiHome = $false
    $script:GuiChecklistOn = $false
    $script:GuiAppsOn = $false
    $script:GuiLapOn = $false
    Stop-GuiMonitor
    $w = $script:GuiWindow
    $page = $w.FindName('Page')
    $page.Children.Clear()
    $script:GuiMenuKey  = $MenuKey
    $script:GuiPageKeys = New-Object Collections.Generic.List[string]

    $title = 'Tools'
    if ($MenuKey) { $title = [string]$script:Catalog[$MenuKey].Name }
    $ptKey = 'folder'
    if ($MenuKey) { $ptKey = Get-GuiToolIconKey $MenuKey 'folder' }
    Set-GuiPageTitle $title $ptKey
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

# ============================================================================
# 3a. THE HOME PAGE  (a dashboard: PC banner, live health tiles, quick start, what needs attention, this session)
# ============================================================================
$script:GuiMonitorCode = @'
param([string]$OutFile, [int]$ParentPid = 0)
# Live counters for the Home page, one line each, once a second: CPU, speed, disk activity, download / upload, process count,
# and (rarely) the local and public address.
$ErrorActionPreference = 'SilentlyContinue'
function New-Counter {
    param([string]$Category, [string]$Name, [string]$Instance)
    try {
        $c = New-Object Diagnostics.PerformanceCounter($Category, $Name, $Instance, $true)
        [void]$c.NextValue()
        return $c
    } catch { return $null }
}
$script:rx = New-Object System.Collections.ArrayList
$script:tx = New-Object System.Collections.ArrayList
function Reset-Nets {
    $script:rx = New-Object System.Collections.ArrayList
    $script:tx = New-Object System.Collections.ArrayList
    try {
        $cat = New-Object Diagnostics.PerformanceCounterCategory('Network Interface')
        foreach ($n in $cat.GetInstanceNames()) {
            $c1 = New-Counter 'Network Interface' 'Bytes Received/sec' $n
            $c2 = New-Counter 'Network Interface' 'Bytes Sent/sec' $n
            if ($c1 -and $c2) { [void]$script:rx.Add($c1); [void]$script:tx.Add($c2) }
        }
    } catch { }
}
function Format-MacText {
    # 00-11-22-33-44-55 (empty when the adapter has none)
    param($Address)
    try { $b = $Address.GetAddressBytes(); if ($b.Length -ge 6) { return (($b | ForEach-Object { $_.ToString('X2') }) -join '-') } } catch { }
    return ''
}

function Get-LocalAddress {
    # the adapter that has a default gateway is the one in use
    try {
        foreach ($nic in [Net.NetworkInformation.NetworkInterface]::GetAllNetworkInterfaces()) {
            if ([string]$nic.OperationalStatus -ne 'Up') { continue }
            if ([string]$nic.NetworkInterfaceType -eq 'Loopback' -or [string]$nic.NetworkInterfaceType -eq 'Tunnel') { continue }
            $props = $nic.GetIPProperties()
            $gateway = $false
            foreach ($g in $props.GatewayAddresses) { if ([string]$g.Address.AddressFamily -eq 'InterNetwork' -and $g.Address.ToString() -ne '0.0.0.0') { $gateway = $true } }
            if (-not $gateway) { continue }
            foreach ($u in $props.UnicastAddresses) { if ([string]$u.Address.AddressFamily -eq 'InterNetwork') { return @{ Ip = $u.Address.ToString(); Name = [string]$nic.Name; Mac = (Format-MacText $nic.GetPhysicalAddress()) } } }
        }
    } catch { }
    return $null
}
# the public address is asked for in a separate thread, so a slow answer never delays the counters
$script:extPs = $null; $script:extAsync = $null; $script:ext = ''; $script:extStart = 0; $script:extDone = -1000
function Update-Ext {
    param([int]$Loop)
    if ($script:extPs) {
        if ($script:extAsync.IsCompleted) {
            try {
                $r = $script:extPs.EndInvoke($script:extAsync)
                if ($r -and $r.Count -gt 0) { $v = ([string]$r[0]).Trim(); if ($v -match '^[0-9a-fA-F:.]{3,45}$') { $script:ext = $v } }
            } catch { }
            try { $script:extPs.Dispose() } catch { }
            $script:extPs = $null; $script:extDone = $Loop
        } elseif (($Loop - $script:extStart) -gt 15) {
            try { $script:extPs.Stop() } catch { }
            try { $script:extPs.Dispose() } catch { }
            $script:extPs = $null; $script:extDone = $Loop
        }
        return
    }
    $wait = 300
    if (-not $script:ext) { $wait = 30 }
    if ($Loop -ge 3 -and ($Loop - $script:extDone) -ge $wait) {
        try {
            $ps = [PowerShell]::Create()
            [void]$ps.AddScript({
                [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
                $wc = New-Object Net.WebClient
                foreach ($u in 'https://api.ipify.org', 'https://ifconfig.me/ip', 'https://icanhazip.com') {
                    try { $t = $wc.DownloadString($u).Trim(); if ($t) { return $t } } catch { }
                }
            })
            $script:extAsync = $ps.BeginInvoke()
            $script:extPs = $ps
            $script:extStart = $Loop
        } catch { $script:extDone = $Loop }
    }
}
$cpu  = New-Counter 'Processor' '% Processor Time' '_Total'
$perf = New-Counter 'Processor Information' '% Processor Performance' '_Total'
$disk = New-Counter 'PhysicalDisk' '% Disk Time' '_Total'
$baseMhz = 0
try { $baseMhz = [double]((Get-CimInstance -ClassName Win32_Processor | Select-Object -First 1).MaxClockSpeed) } catch { }
$loop = 0
$procs = 0
$addr = $null
$defState = ''
$defTamper = ''
while ($true) {
    if ($ParentPid -gt 0 -and ($loop % 5) -eq 0) {
        if (-not (Get-Process -Id $ParentPid -ErrorAction SilentlyContinue)) { break }      # the window is gone: stop
    }
    if (($loop % 60) -eq 0) { Reset-Nets }
    if (($loop % 5) -eq 0) { $addr = Get-LocalAddress }
    Update-Ext $loop
    $out = New-Object System.Collections.ArrayList
    $cpuValue = -1
    if ($cpu) { $cpuValue = [int][math]::Round($cpu.NextValue()) }
    else { try { $cpuValue = [int](Get-CimInstance -ClassName Win32_Processor | Measure-Object -Property LoadPercentage -Average).Average } catch { } }
    if ($cpuValue -ge 0) { [void]$out.Add('cpu=' + [math]::Min(100, $cpuValue)) }
    if ($perf -and $baseMhz -gt 0) { [void]$out.Add('mhz=' + [int]($baseMhz * $perf.NextValue() / 100)) }
    if ($disk) { [void]$out.Add('disk=' + [int][math]::Min(100, [math]::Round($disk.NextValue()))) }
    if ($script:rx.Count -gt 0) {
        $down = 0.0; $up = 0.0
        foreach ($c in $script:rx) { $down += $c.NextValue() }
        foreach ($c in $script:tx) { $up += $c.NextValue() }
        [void]$out.Add('rx=' + [int64]$down)
        [void]$out.Add('tx=' + [int64]$up)
    }
    if ($addr) { [void]$out.Add('lip=' + $addr.Ip); [void]$out.Add('nic=' + $addr.Name); if ($addr.Mac) { [void]$out.Add('mac=' + $addr.Mac) } }
    if ($script:ext) { [void]$out.Add('ext=' + $script:ext) }
    if (($loop % 5) -eq 0) { $procs = [Diagnostics.Process]::GetProcesses().Length }
    if ($procs -gt 0) { [void]$out.Add('procs=' + $procs) }
    if (($loop % 2) -eq 1) {                                   # Windows Defender: real-time protection and Tamper Protection (about 2 seconds old at most)
        try {
            $mp = Get-CimInstance -Namespace 'root/Microsoft/Windows/Defender' -ClassName MSFT_MpComputerStatus -ErrorAction Stop | Select-Object -First 1
            if ($mp) {
                $mode = ''
                try { $mode = [string]$mp.AMRunningMode } catch { }
                if ($mode -and $mode -notmatch '^Normal') { $defState = 'other' }
                elseif ($mp.RealTimeProtectionEnabled) { $defState = 'on' }
                else { $defState = 'off' }
                $defTamper = ''
                try { if ($null -ne $mp.IsTamperProtected) { $defTamper = [string][int][bool]$mp.IsTamperProtected } } catch { }
            } else { $defState = 'none' }
        } catch { $defState = 'none' }
    }
    if ($defState) { [void]$out.Add('def=' + $defState) }
    if ($defTamper -ne '') { [void]$out.Add('tamper=' + $defTamper) }
    try {
        $tmp = $OutFile + '.tmp'
        [IO.File]::WriteAllLines($tmp, [string[]]$out.ToArray())
        Move-Item -LiteralPath $tmp -Destination $OutFile -Force
    } catch { }
    $loop++
    Start-Sleep -Milliseconds 1000
}
'@

function script:Get-GuiDisplayView {
    # The screen facts in words (used by the Home tile and the detail popup).
    $h = Get-GuiHealth 'H.Display'
    if (-not $h) { return $null }
    $f = $h.Text -split '\|'
    if ($f.Count -lt 3 -or [int]$f[0] -le 0) { return $null }
    $w = [int]$f[0]; $ht = [int]$f[1]
    $hz = [int]$h.Pct
    $v = @{ Width = $w; Height = $ht; Hz = $hz; Gpu = [string]$f[2]; Bits = 0; Inch = 0.0; Monitor = ''; Scale = 0; MaxHz = 0 }
    if ($f.Count -ge 8) {
        $v.Bits = [int]$f[3]; $v.Monitor = [string]$f[5]; $v.Scale = [int]$f[6]; $v.MaxHz = [int]$f[7]
        $inch = 0.0
        if ([double]::TryParse(([string]$f[4] -replace ',', '.'), [Globalization.NumberStyles]::Float, [Globalization.CultureInfo]::InvariantCulture, [ref]$inch)) { $v.Inch = $inch }
    }
    $name = ''
    $table = @{ '1280x720' = 'HD'; '1366x768' = 'HD'; '1600x900' = 'HD+'; '1920x1080' = 'Full HD'; '1920x1200' = 'WUXGA'; '2560x1440' = 'QHD (2K)'; '2560x1600' = 'WQXGA'; '2880x1800' = 'Retina-class'; '3000x2000' = 'High-res 3:2'; '3840x2160' = '4K Ultra HD'; '3840x2400' = '4K+ (16:10)'; '2560x1080' = 'UltraWide Full HD'; '3440x1440' = 'UltraWide QHD' }
    $key = ('{0}x{1}' -f $w, $ht)
    if ($table.ContainsKey($key)) { $name = $table[$key] }
    $ratio = ''
    $r = $w / [double]$ht
    if ([math]::Abs($r - 1.778) -lt 0.03) { $ratio = '16:9' } elseif ([math]::Abs($r - 1.6) -lt 0.03) { $ratio = '16:10' } elseif ([math]::Abs($r - 1.5) -lt 0.03) { $ratio = '3:2' } elseif ([math]::Abs($r - 1.333) -lt 0.03) { $ratio = '4:3' } elseif ($r -gt 2.2) { $ratio = '21:9' }
    $v.Name = $name; $v.Ratio = $ratio
    $kind = @()
    if ($name) { $kind += $name }
    if ($ratio) { $kind += $ratio }
    if ($v.Inch -gt 0) { $kind += ('{0} inch' -f $v.Inch) }
    $v.Kind = ($kind -join '   ')
    $rates = ''
    $listed = $false
    $dm = Get-GuiHealth 'H.DisplayModes'
    if ($dm) {
        $mp = $dm.Text -split '\|'
        if ($mp.Count -ge 3 -and $mp[1]) { $rates = [string]$mp[1]; $listed = $true }
        if ($mp.Count -ge 4) { $v.AllRates = [string]$mp[2] }
    }
    $v.Rates = $rates
    if ($rates) { $v.RateLine = ('Can use: ' + ($rates -replace ',', ' / ') + ' Hz') }
    elseif ($dm) { if ($v.MaxHz -gt $hz) { $v.RateLine = ('Highest: {0} Hz (full list not available)' -f $v.MaxHz) } else { $v.RateLine = 'Only the current rate is offered' } }
    else { $v.RateLine = 'Other refresh rates: reading ...' }
    $v.FpsLine = ''
    if ($hz -gt 0) { $v.FpsLine = ('Shows up to {0} FPS now ({0} Hz)' -f $hz) }
    $extra = @()
    if ($v.Scale -gt 0) { $extra += ('Scaling {0}%' -f $v.Scale) }
    if ($v.Bits -gt 0) { $extra += ('{0}-bit colour' -f $v.Bits) }
    $v.ExtraLine = ($extra -join '   ')
    return $v
}

function script:Get-GuiRamView {
    # The memory-slot facts in words. Laptops: the BIOS often lists more slots than exist, and soldered memory is not a slot - so no false "empty" count.
    $h = Get-GuiHealth 'H.RamSlots'
    if (-not $h) { return $null }
    $b = $h.Text -split '\|', 5
    if ($b.Count -lt 5) { return $null }
    $used = [int]$h.Pct
    $tot = [int]$b[0]
    if ($tot -lt $used) { $tot = $used }
    $flag = [string]$b[3]
    $laptop = ($flag -match 'L')
    $sold = 0
    if ($flag -match 'S(\d+)') { $sold = [int]$Matches[1] }
    $v = @{ Used = $used; Total = $tot; Installed = [string]$b[1]; Max = [string]$b[2]; Laptop = $laptop; Soldered = $sold; Detail = @($b[4] -split ' ;; ') }
    if ($sold -gt 0 -and $sold -ge $used) {
        $v.Value = ('{0} soldered' -f $b[1])
        $v.Line1 = 'On the board - cannot be upgraded'
        $v.Line2 = 'Free slot: look at the bottom panel (BIOS says ' + $tot + ', not reliable)'
        $v.Note = 'This memory is soldered. Whether a spare slot exists cannot be read from Windows - open the memory cover to check.'
    } elseif ($laptop) {
        $v.Value = ('{0} module(s) fitted' -f $used)
        $v.Line1 = ('{0} installed' -f $b[1])
        if ($sold -gt 0) { $v.Line1 += ('  ({0} soldered)' -f $sold) }
        $v.Line2 = 'Free slots: check the cover (BIOS says ' + $tot + ', not reliable)'
        $v.Note = 'Laptop BIOS lists often show more slots than the board has, so an "empty" count would be a guess. Check the memory cover to be sure.'
    } else {
        $v.Value = ('{0} of {1} slots used' -f $used, $tot)
        $v.Line1 = ('{0} installed   {1} empty' -f $b[1], ($tot - $used))
        $v.Line2 = ''
        if ($b[2]) { $v.Line2 = ('Board supports up to {0}' -f $b[2]) }
        $v.Note = ''
    }
    return $v
}

function script:Get-GuiHealth {
    # One health row ("number|text") written by the helper. Returns @{ Pct; Text }, or $null while it is not known yet.
    param([string]$Label)
    if (-not $script:GuiSysMap.Contains($Label)) { return $null }
    $raw = [string]$script:GuiSysMap[$Label]
    $cut = $raw.IndexOf('|')
    if ($cut -lt 1) { return $null }
    $number = 0
    if (-not [int]::TryParse($raw.Substring(0, $cut), [ref]$number)) { return $null }
    return @{ Pct = $number; Text = $raw.Substring($cut + 1) }
}

function script:Add-GuiHomeHeading {
    param($Parent, [string]$Text)
    $head = New-Object Windows.Controls.TextBlock
    $head.Text = $Text
    $head.FontSize = 12
    $head.FontWeight = [Windows.FontWeights]::SemiBold
    $head.Margin = New-Object Windows.Thickness 2, 10, 0, 8
    $head.SetResourceReference([Windows.Controls.TextBlock]::ForegroundProperty, 'Group')
    [void]$Parent.Children.Add($head)
}

function script:New-GuiHomeTile {
    # One health tile. Bar = 0..100 fills the thin bar, -1 = no bar. Role = the theme colour: Good / Warn / Bad / Dim.
    param([string]$Title, [string]$Value, [string]$Sub, [int]$Bar, [string]$Role)
    $tile = New-Object Windows.Controls.Border
    $tile.Width = 138
    $tile.CornerRadius = New-Object Windows.CornerRadius 10
    $tile.Padding = New-Object Windows.Thickness 10, 7, 10, 8
    $tile.Margin = New-Object Windows.Thickness 0, 0, 8, 8
    $tile.SetResourceReference([Windows.Controls.Border]::BackgroundProperty, 'Card')
    $tile.ToolTip = ('{0}: {1}  {2}' -f $Title, $Value, $Sub)
    Set-GuiTileClick $tile $Title
    $stack = New-Object Windows.Controls.StackPanel

    $t = New-Object Windows.Controls.TextBlock
    Set-GuiIconText $t $Title.ToUpper() (Resolve-GuiIcon $Title) 13 'Group'
    $t.FontSize = 10
    $t.TextTrimming = 'CharacterEllipsis'
    $t.FontWeight = [Windows.FontWeights]::SemiBold
    $t.SetResourceReference([Windows.Controls.TextBlock]::ForegroundProperty, 'Dim')
    [void]$stack.Children.Add($t)

    $v = New-Object Windows.Controls.TextBlock
    $v.Text = $Value
    $v.FontSize = 16
    $v.FontWeight = [Windows.FontWeights]::Bold
    $v.Margin = New-Object Windows.Thickness 0, 2, 0, 0
    $v.TextTrimming = 'CharacterEllipsis'
    $v.SetResourceReference([Windows.Controls.TextBlock]::ForegroundProperty, $Role)
    [void]$stack.Children.Add($v)

    if ($Bar -ge 0) {
        $p = New-Object Windows.Controls.ProgressBar
        $p.Minimum = 0; $p.Maximum = 100
        $p.Value = [Math]::Min(100, $Bar)
        $p.Height = 4
        $p.BorderThickness = New-Object Windows.Thickness 0
        $p.Margin = New-Object Windows.Thickness 0, 6, 0, 0
        $p.SetResourceReference([Windows.Controls.Control]::ForegroundProperty, $Role)
        $p.SetResourceReference([Windows.Controls.Control]::BackgroundProperty, 'CardHover')
        [void]$stack.Children.Add($p)
    }
    $tile.Child = $stack
    return $tile
}

function script:Set-GuiDefSwitch {
    # The little on/off switch on the Defender tile: green and to the right = real-time protection on.
    param([bool]$On, [bool]$Enabled, [string]$Tip)
    $ui = $script:GuiDefUi
    if (-not $ui) { return }
    if ($ui.On -ne $On -or $null -eq $ui.On) {
        if ($On) { $ui.Track.SetResourceReference([Windows.Controls.Border]::BackgroundProperty, 'Good'); $ui.Knob.HorizontalAlignment = 'Right' }
        else { $ui.Track.SetResourceReference([Windows.Controls.Border]::BackgroundProperty, 'Dim'); $ui.Knob.HorizontalAlignment = 'Left' }
        $ui.On = $On
    }
    if ($ui.Enabled -ne $Enabled -or $null -eq $ui.Enabled) {
        if ($Enabled) { $ui.Track.Opacity = 1.0; $ui.Track.Cursor = [Windows.Input.Cursors]::Hand } else { $ui.Track.Opacity = 0.4; $ui.Track.Cursor = [Windows.Input.Cursors]::Arrow }
        $ui.Enabled = $Enabled
    }
    if ($ui.Track.ToolTip -ne $Tip) { $ui.Track.ToolTip = $Tip }
}

function script:New-GuiDefenderTile {
    # The DEFENDER tile on Home: real-time protection (read live by the helper) and a switch that turns it on or off.
    $tile = New-Object Windows.Controls.Border
    $tile.Width = 196
    $tile.CornerRadius = New-Object Windows.CornerRadius 10
    $tile.Padding = New-Object Windows.Thickness 10, 7, 10, 8
    $tile.Margin = New-Object Windows.Thickness 0, 0, 8, 8
    $tile.SetResourceReference([Windows.Controls.Border]::BackgroundProperty, 'Card')
    $stack = New-Object Windows.Controls.StackPanel

    $t = New-Object Windows.Controls.TextBlock
    Set-GuiIconText $t 'DEFENDER' 'shield' 13 'Group'
    $t.FontSize = 10
    $t.FontWeight = [Windows.FontWeights]::SemiBold
    $t.SetResourceReference([Windows.Controls.TextBlock]::ForegroundProperty, 'Dim')
    [void]$stack.Children.Add($t)

    $row = New-Object Windows.Controls.DockPanel
    $row.LastChildFill = $true
    $row.Margin = New-Object Windows.Thickness 0, 1, 0, 0

    $track = New-Object Windows.Controls.Border
    $track.Width = 44; $track.Height = 22
    $track.CornerRadius = New-Object Windows.CornerRadius 11
    $track.VerticalAlignment = 'Center'
    $track.SetResourceReference([Windows.Controls.Border]::BackgroundProperty, 'Dim')
    $knob = New-Object Windows.Shapes.Ellipse
    $knob.Width = 16; $knob.Height = 16
    $knob.Margin = New-Object Windows.Thickness 3, 0, 3, 0
    $knob.VerticalAlignment = 'Center'
    $knob.HorizontalAlignment = 'Left'
    $knob.Fill = [Windows.Media.Brushes]::White
    $track.Child = $knob
    $track.Add_MouseLeftButtonUp({ param($s, $e) $e.Handled = $true; try { Invoke-GuiDefenderToggle } catch { Write-Log ('Defender switch: ' + $_.Exception.Message) 'WARN' } })
    [Windows.Controls.DockPanel]::SetDock($track, 'Right')
    [void]$row.Children.Add($track)

    $v = New-Object Windows.Controls.TextBlock
    $v.Text = '...'
    $v.FontSize = 22
    $v.FontWeight = [Windows.FontWeights]::Bold
    $v.SetResourceReference([Windows.Controls.TextBlock]::ForegroundProperty, 'Text')
    [void]$row.Children.Add($v)
    [void]$stack.Children.Add($row)

    $s = New-Object Windows.Controls.TextBlock
    $s.Text = ' '
    $s.FontSize = 11
    $s.TextTrimming = 'CharacterEllipsis'
    $s.SetResourceReference([Windows.Controls.TextBlock]::ForegroundProperty, 'Dim')
    [void]$stack.Children.Add($s)

    Set-GuiTileClick $tile 'def'
    $tile.Child = $stack
    $script:GuiLive['def'] = @{ Value = $v; Sub = $s; Line = $null; Line2 = $null; Fill = $null; Bar = $null; Role = 'Text'; W = 0; H = 0; Tile = $tile }
    $script:GuiDefUi = @{ Track = $track; Knob = $knob; On = $null; Enabled = $null }
    if ($script:GuiDefLastM) { Update-GuiDefenderTile $script:GuiDefLastM }          # a redraw never flashes empty
    return $tile
}

function script:Update-GuiDefenderTile {
    # Called every second with the helper's values. The switch always shows what Windows reports, never a guess.
    param($M)
    if (-not $script:GuiLive['def'] -or -not $script:GuiDefUi) { return }
    $script:GuiDefLastM = $M
    $state = ''; $tamper = ''
    if ($M.ContainsKey('def')) { $state = [string]$M['def'] }
    if ($M.ContainsKey('tamper')) { $tamper = [string]$M['tamper'] }
    $script:GuiDefState = $state
    $script:GuiDefTamper = $tamper
    $busy = $false
    for ($i = 0; $i -lt $script:GuiJobs.Count; $i++) { $k = [string]$script:GuiJobs[$i].Key; if ($k -eq 'DEFOFF' -or $k -eq 'DEFON') { $busy = $true } }
    if ($null -eq $script:GuiDefAdmin) { $script:GuiDefAdmin = [bool](Test-IsAdmin) }

    $tamperLine = ''
    if ($tamper -eq '1') { $tamperLine = "`nTamper Protection is on" } elseif ($tamper -eq '0') { $tamperLine = "`nTamper Protection is off" }
    $value = '--'; $sub = 'Reading ...'; $role = 'Dim'; $on = $false; $enabled = $false; $tip = 'Reading the Defender status ...'
    if ($state -eq 'on') { $value = 'ON'; $sub = 'Real-time protection' + $tamperLine; $role = 'Good'; $on = $true; $enabled = $true; $tip = 'Real-time protection is ON. Click to turn it off.' }
    elseif ($state -eq 'off') { $value = 'OFF'; $sub = 'Real-time protection' + $tamperLine; $role = 'Warn'; $enabled = $true; $tip = 'Real-time protection is OFF. Click to turn it on.' }
    elseif ($state -eq 'other') { $value = 'Other AV'; $sub = "Another antivirus is in charge`nDefender is passive"; $tip = 'Another antivirus is in charge, so Defender is passive.' }
    elseif ($state -eq 'none') { $value = 'N/A'; $sub = "Defender is not available`non this PC"; $tip = 'Windows Defender is not available on this PC.' }
    if ($enabled -and -not $script:GuiDefAdmin) { $enabled = $false; $tip = 'Needs administrator rights. Start the setup as administrator.' }
    if ($enabled -and (-not $script:Catalog.Contains('DEFOFF') -or -not $script:Catalog.Contains('DEFON'))) { $enabled = $false; $tip = 'The Defender tools are not in the tool list (press Reload tool lists).' }
    if ($busy) { $enabled = $false; $sub = "Working ...`nsee Live activity"; $tip = 'Working ...' }
    Set-GuiLive 'def' $value $sub $role
    $script:GuiLive['def'].Tile.ToolTip = $tip
    $script:GuiDefWhy = ''
    if (-not $enabled) { $script:GuiDefWhy = $tip }
    Set-GuiDefSwitch $on $enabled $tip
    $script:GuiDefUi.Enabled = $enabled
}

function script:Invoke-GuiDefenderToggle {
    # The switch was clicked: run the same tool as the Defender ON / OFF cards (so the log, the notice and Tamper Protection handling are the same).
    if (-not $script:GuiDefUi -or -not $script:GuiDefUi.Enabled) {
        if ($script:GuiDefWhy -and $script:GuiDefWhy -ne 'Working ...') { Add-GuiNotice 'Warn' ('Defender: ' + $script:GuiDefWhy) }
        return
    }
    if ($script:GuiDefState -eq 'on') { Start-GuiAction 'DEFOFF' } else { Start-GuiAction 'DEFON' }
}

function script:New-GuiInfoTile {
    # A wider tile: a big value and a few small lines under it (the HARDWARE row on Home).
    param([string]$Title, [string]$Value, [string[]]$Lines, [int]$Width, [string]$Tip)
    $tile = New-Object Windows.Controls.Border
    $tile.Width = $Width
    $tile.CornerRadius = New-Object Windows.CornerRadius 10
    $tile.Padding = New-Object Windows.Thickness 10, 7, 10, 8
    $tile.Margin = New-Object Windows.Thickness 0, 0, 8, 8
    $tile.SetResourceReference([Windows.Controls.Border]::BackgroundProperty, 'Card')
    if ($Tip) { $tile.ToolTip = $Tip }
    Set-GuiTileClick $tile $Title
    $stack = New-Object Windows.Controls.StackPanel
    $t = New-Object Windows.Controls.TextBlock
    Set-GuiIconText $t $Title.ToUpper() (Resolve-GuiIcon $Title) 13 'Group'
    $t.FontSize = 10
    $t.TextTrimming = 'CharacterEllipsis'
    $t.FontWeight = [Windows.FontWeights]::SemiBold
    $t.SetResourceReference([Windows.Controls.TextBlock]::ForegroundProperty, 'Dim')
    [void]$stack.Children.Add($t)
    $v = New-Object Windows.Controls.TextBlock
    $v.Text = $Value
    $v.FontSize = 16
    $v.FontWeight = [Windows.FontWeights]::Bold
    $v.Margin = New-Object Windows.Thickness 0, 2, 0, 3
    $v.TextTrimming = 'CharacterEllipsis'
    $v.SetResourceReference([Windows.Controls.TextBlock]::ForegroundProperty, 'Text')
    [void]$stack.Children.Add($v)
    foreach ($line in @($Lines)) {
        if (-not $line) { continue }
        $l = New-Object Windows.Controls.TextBlock
        $l.Text = $line
        $l.FontSize = 11
        $l.TextTrimming = 'CharacterEllipsis'
        $l.SetResourceReference([Windows.Controls.TextBlock]::ForegroundProperty, 'Dim')
        [void]$stack.Children.Add($l)
    }
    $tile.Child = $stack
    return $tile
}

function script:Format-GuiGb {
    param([double]$Bytes)
    $gb = $Bytes / 1GB
    if ($gb -ge 1000) { return ('{0:N1} TB' -f ($gb / 1024)) }
    if ($gb -ge 100) { return ('{0:N0} GB' -f $gb) }
    return ('{0:N1} GB' -f $gb)
}

function script:Format-GuiSpeed {
    # bytes per second -> "3.2 Mbps" / "640 Kbps" (network speeds are quoted in bits)
    param([double]$BytesPerSecond)
    $bits = $BytesPerSecond * 8
    if ($bits -ge 1000000) { return ('{0:N1} Mbps' -f ($bits / 1000000)) }
    return ('{0:N0} Kbps' -f ($bits / 1000))
}

function script:Test-GuiHealthRunning {
    for ($i = 0; $i -lt $script:GuiJobs.Count; $i++) { if ($script:GuiJobs[$i].Key -eq 'HEALTH') { return $true } }
    return $false
}

function script:Start-GuiHealth {
    # Re-reads the Home page's health rows in a background helper (the same checks as at start-up). Never blocks the window.
    if (Test-GuiHealthRunning) { return }
    $file = Join-Path $script:WorkDir 'health.txt'
    Remove-Item -LiteralPath $file -Force -ErrorAction SilentlyContinue
    Start-GuiAction 'HEALTH' $file -Silent -JsonPath $file
    if ($script:GuiHome) { try { Show-GuiHome } catch { } }
}

function script:Get-GuiHomeSignature {
    # What the attention list depends on (internet up/down, system drive nearly full). When it changes, the page is redrawn;
    # everything else on the Home page is updated in place.
    $net = '-'
    $h = Get-GuiHealth 'H.Net'
    if ($h) { $net = [string]($h.Pct -lt 0) }
    $full = '-'
    $h = Get-GuiHealth 'H.Disk'
    if ($h) { $full = [string]($h.Pct -ge 90) }
    return ($net + ',' + $full)
}

function script:New-GuiLiveTile {
    # A Task-Manager style tile: title, big live value, one line of detail and (optionally) a 60-second graph.
    # It is updated IN PLACE every second by Update-GuiHomeLive - nothing is rebuilt.
    param([string]$Id, [string]$Title, [bool]$Graph, [bool]$Wide = $false)
    $gw = 176; $gh = 30
    $tileWidth = 196
    if ($Wide) { $gw = 240; $tileWidth = 260 }
    $tile = New-Object Windows.Controls.Border
    $tile.Width = $tileWidth
    $tile.CornerRadius = New-Object Windows.CornerRadius 10
    $tile.Padding = New-Object Windows.Thickness 10, 7, 10, 8
    $tile.Margin = New-Object Windows.Thickness 0, 0, 8, 8
    $tile.SetResourceReference([Windows.Controls.Border]::BackgroundProperty, 'Card')
    $stack = New-Object Windows.Controls.StackPanel

    $t = New-Object Windows.Controls.TextBlock
    $liveIcon = ''
    if ($Id -eq 'cpu') { $liveIcon = 'cpu' } elseif ($Id -eq 'ram') { $liveIcon = 'ram' } elseif ($Id -eq 'disk') { $liveIcon = 'disk' } elseif ($Id -eq 'net') { $liveIcon = 'wifi' } elseif ($Id -eq 'bat') { $liveIcon = 'battery' }
    Set-GuiIconText $t $Title.ToUpper() $liveIcon 13 'Group'
    $t.ToolTip = $Title
    $t.FontSize = 10
    $t.FontWeight = [Windows.FontWeights]::SemiBold
    $t.TextTrimming = 'CharacterEllipsis'
    $t.SetResourceReference([Windows.Controls.TextBlock]::ForegroundProperty, 'Dim')
    [void]$stack.Children.Add($t)

    $v = New-Object Windows.Controls.TextBlock
    $v.Text = '...'
    $v.FontSize = 22
    $v.FontWeight = [Windows.FontWeights]::Bold
    $v.Margin = New-Object Windows.Thickness 0, 1, 0, 0
    $v.SetResourceReference([Windows.Controls.TextBlock]::ForegroundProperty, 'Text')
    [void]$stack.Children.Add($v)

    $s = New-Object Windows.Controls.TextBlock
    $s.Text = ' '
    $s.FontSize = 11
    $s.TextTrimming = 'CharacterEllipsis'
    $s.SetResourceReference([Windows.Controls.TextBlock]::ForegroundProperty, 'Dim')
    [void]$stack.Children.Add($s)

    Set-GuiTileClick $tile $Id
    $entry = @{ Value = $v; Sub = $s; Line = $null; Line2 = $null; Fill = $null; Bar = $null; Role = 'Text'; W = $gw; H = $gh; Tile = $tile }
    if ($Graph) {
        $canvas = New-Object Windows.Controls.Canvas
        $canvas.Width = $gw; $canvas.Height = $gh
        $canvas.ClipToBounds = $true
        $canvas.Margin = New-Object Windows.Thickness 0, 6, 0, 0
        $fill = New-Object Windows.Shapes.Polygon
        $fill.Opacity = 0.2
        $fill.SetResourceReference([Windows.Shapes.Shape]::FillProperty, 'Accent')
        $line = New-Object Windows.Shapes.Polyline
        $line.StrokeThickness = 1.5
        $line.StrokeLineJoin = 'Round'
        $line.SetResourceReference([Windows.Shapes.Shape]::StrokeProperty, 'Accent')
        [void]$canvas.Children.Add($fill)
        [void]$canvas.Children.Add($line)
        if ($Id -eq 'net') {                                        # the network tile draws a second line: upload
            $line2 = New-Object Windows.Shapes.Polyline
            $line2.StrokeThickness = 1.5
            $line2.StrokeLineJoin = 'Round'
            $line2.SetResourceReference([Windows.Shapes.Shape]::StrokeProperty, 'Group')
            [void]$canvas.Children.Add($line2)
            $entry.Line2 = $line2
        }
        [void]$stack.Children.Add($canvas)
        $entry.Line = $line; $entry.Fill = $fill
    } else {
        $bar = New-Object Windows.Controls.ProgressBar
        $bar.Minimum = 0; $bar.Maximum = 100; $bar.Value = 0
        $bar.Height = 6
        $bar.BorderThickness = New-Object Windows.Thickness 0
        $bar.Margin = New-Object Windows.Thickness 0, 12, 0, 0
        $bar.SetResourceReference([Windows.Controls.Control]::ForegroundProperty, 'Accent')
        $bar.SetResourceReference([Windows.Controls.Control]::BackgroundProperty, 'CardHover')
        [void]$stack.Children.Add($bar)
        $entry.Bar = $bar
    }
    $tile.Child = $stack
    $script:GuiLive[$Id] = $entry

    # a redraw never flashes empty: put back the last values and the graph
    $last = $script:GuiLiveLast[$Id]
    if ($last) { Set-GuiLive $Id $last.Value $last.Sub $last.Role $last.Bar }
    if ($Graph -and $script:GuiHist[$Id]) { Update-GuiLiveGraph $Id }
    return $tile
}

function script:Set-GuiLive {
    param([string]$Id, [string]$Value, [string]$Sub, [string]$Role = 'Text', [int]$Bar = -1)
    $e = $script:GuiLive[$Id]
    if (-not $e) { return }
    if ($e.Value.Text -ne $Value) { $e.Value.Text = $Value }
    if ($e.Sub.Text -ne $Sub) { $e.Sub.Text = $Sub; $e.Sub.ToolTip = $Sub }
    if ($e.Role -ne $Role) { $e.Value.SetResourceReference([Windows.Controls.TextBlock]::ForegroundProperty, $Role); $e.Role = $Role }
    if ($e.Bar -and $Bar -ge 0) {
        $e.Bar.Value = [Math]::Min(100, $Bar)
        $barRole = $Role
        if ($Role -eq 'Text') { $barRole = 'Accent' }
        $e.Bar.SetResourceReference([Windows.Controls.Control]::ForegroundProperty, $barRole)
    }
    $script:GuiLiveLast[$Id] = @{ Value = $Value; Sub = $Sub; Role = $Role; Bar = $Bar }
}

function script:Update-GuiLiveGraph {
    param([string]$Id)
    $e = $script:GuiLive[$Id]
    $list = $script:GuiHist[$Id]
    if (-not $e -or -not $e.Line -or -not $list -or $list.Count -lt 2) { return }
    $max = [double]$script:GuiHistMax[$Id]
    if ($max -le 0) { $max = 100 }
    $count = $list.Count
    $step = $e.W / 59.0
    $points = New-Object Windows.Media.PointCollection
    $area = New-Object Windows.Media.PointCollection
    $area.Add((New-Object Windows.Point ($e.W - ($count - 1) * $step), $e.H))
    for ($i = 0; $i -lt $count; $i++) {
        $x = $e.W - ($count - 1 - $i) * $step
        $y = $e.H - 1 - ([Math]::Min([double]$list[$i], $max) / $max) * ($e.H - 3)
        $p = New-Object Windows.Point $x, $y
        $points.Add($p)
        $area.Add($p)
    }
    $area.Add((New-Object Windows.Point $e.W, $e.H))
    $e.Line.Points = $points
    $e.Fill.Points = $area
    $list2 = $script:GuiHist[$Id + '2']
    if ($e.Line2 -and $list2 -and $list2.Count -ge 2) {
        $count2 = $list2.Count
        $points2 = New-Object Windows.Media.PointCollection
        for ($i = 0; $i -lt $count2; $i++) {
            $x = $e.W - ($count2 - 1 - $i) * $step
            $y = $e.H - 1 - ([Math]::Min([double]$list2[$i], $max) / $max) * ($e.H - 3)
            $points2.Add((New-Object Windows.Point $x, $y))
        }
        $e.Line2.Points = $points2
    }
}

function script:Add-GuiLivePoint {
    # Max = the value that reaches the top of the graph; 0 = scale by itself (never below 1).
    param([string]$Id, [double]$Number, [double]$Max = 100)
    $list = $script:GuiHist[$Id]
    if (-not $list) { $list = New-Object System.Collections.ArrayList; $script:GuiHist[$Id] = $list }
    [void]$list.Add($Number)
    if ($list.Count -gt 60) { $list.RemoveAt(0) }
    if ($Max -le 0) {
        $Max = 1
        for ($i = 0; $i -lt $list.Count; $i++) { if ([double]$list[$i] -gt $Max) { $Max = [double]$list[$i] } }
        $other = $script:GuiHist[$Id + '2']
        if ($other) { for ($i = 0; $i -lt $other.Count; $i++) { if ([double]$other[$i] -gt $Max) { $Max = [double]$other[$i] } } }
    }
    $script:GuiHistMax[$Id] = $Max
    Update-GuiLiveGraph $Id
}

function script:Test-GuiMonitorAlive {
    try { return [bool]($script:GuiMon -and -not $script:GuiMon.HasExited) } catch { return $false }
}

function script:Stop-GuiMonitor {
    if ($script:GuiMon) { try { if (-not $script:GuiMon.HasExited) { $script:GuiMon.Kill() } } catch { } }
    $script:GuiMon = $null
}

function script:Start-GuiMonitor {
    # The counters behind CPU, disk activity and network speed live in a small helper (PowerShell takes about a second to start
    # and the counters a little longer), so the window itself never waits for them. It runs only while the Home page is open.
    if (Test-GuiMonitorAlive) { return }
    if ($script:GuiMonTried -and ((Get-Date) - $script:GuiMonTried).TotalSeconds -lt 20) { return }
    $script:GuiMonTried = Get-Date
    try {
        $codeFile = Join-Path $script:WorkDir 'monitor.ps1'
        [IO.File]::WriteAllText($codeFile, $script:GuiMonitorCode, (New-Object Text.UTF8Encoding($false)))
        $script:GuiMonFile = Join-Path $script:WorkDir 'monitor.txt'
        Remove-Item -LiteralPath $script:GuiMonFile -Force -ErrorAction SilentlyContinue
        $psExe = Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe'
        if (-not (Test-Path -LiteralPath $psExe)) { $psExe = 'powershell.exe' }
        $info = New-Object System.Diagnostics.ProcessStartInfo
        $info.FileName = $psExe
        $info.Arguments = ('-NoProfile -NonInteractive -ExecutionPolicy Bypass -File "{0}" -OutFile "{1}" -ParentPid {2}' -f $codeFile, $script:GuiMonFile, $PID)
        $info.UseShellExecute = $false
        $info.CreateNoWindow = $true
        $info.WindowStyle = [System.Diagnostics.ProcessWindowStyle]::Hidden
        $script:GuiMon = [System.Diagnostics.Process]::Start($info)
        try { $script:GuiMon.PriorityClass = [System.Diagnostics.ProcessPriorityClass]::BelowNormal } catch { }
    } catch { Write-Log ('Live monitor: ' + $_.Exception.Message) 'WARN' }
}

function script:Read-GuiMonitor {
    $result = @{}
    try {
        $file = $script:GuiMonFile
        if (-not $file -or -not (Test-Path -LiteralPath $file)) { return $result }
        if (((Get-Date) - [IO.File]::GetLastWriteTime($file)).TotalSeconds -gt 6) { return $result }      # stale: the helper is gone
        $lines = [IO.File]::ReadAllLines($file)
        for ($i = 0; $i -lt $lines.Length; $i++) {
            $cut = $lines[$i].IndexOf('=')
            if ($cut -gt 0) { $result[$lines[$i].Substring(0, $cut)] = $lines[$i].Substring($cut + 1) }
        }
    } catch { }
    return $result
}

function script:Update-GuiHomeLive {
    # Once a second while the Home page is open: update the live tiles in place. Nothing here waits: memory, battery and drive space
    # are single quick calls; CPU, disk activity and network speed come from the helper's file; the internet check is an async ping.
    $script:GuiLiveDue = (Get-Date).AddSeconds(1)
    if ([string]$script:GuiWindow.WindowState -eq 'Minimized') { return }
    $script:GuiLiveTick++
    $tick = $script:GuiLiveTick
    if ($script:GuiBootStep -ge 3 -and -not (Test-GuiMonitorAlive)) { Start-GuiMonitor }
    $m = Read-GuiMonitor

    # CPU
    if ($m.ContainsKey('cpu')) {
        $cpu = [int]$m['cpu']
        $bits = New-Object System.Collections.ArrayList
        if ($script:GuiSysMap.Contains('Codename')) { [void]$bits.Add([string]$script:GuiSysMap['Codename']) }
        if ($m.ContainsKey('mhz') -and [int]$m['mhz'] -gt 0) { [void]$bits.Add(('{0:N2} GHz' -f ([double]$m['mhz'] / 1000))) }
        if ($script:GuiCpuCores) { [void]$bits.Add([string]$script:GuiCpuCores) }
        if ($m.ContainsKey('procs')) { [void]$bits.Add(('{0} processes' -f $m['procs'])) }
        $role = 'Text'; if ($cpu -ge 95) { $role = 'Bad' } elseif ($cpu -ge 85) { $role = 'Warn' }
        Set-GuiLive 'cpu' ('{0}%' -f $cpu) ($bits.ToArray() -join '  |  ') $role
        Add-GuiLivePoint 'cpu' $cpu 100
    } else { Set-GuiLive 'cpu' '--' 'Reading the processor counters...' 'Dim' }

    # Memory
    try {
        if (-not $script:GuiMemInfo) {
            Add-Type -AssemblyName Microsoft.VisualBasic -ErrorAction Stop
            $script:GuiMemInfo = New-Object Microsoft.VisualBasic.Devices.ComputerInfo
        }
        $total = [double]$script:GuiMemInfo.TotalPhysicalMemory
        $free = [double]$script:GuiMemInfo.AvailablePhysicalMemory
        if ($total -gt 0) {
            $pct = [int][math]::Round(100 * ($total - $free) / $total)
            $sub = ('{0} of {1} used' -f (Format-GuiGb ($total - $free)), (Format-GuiGb $total))
            if ($script:GuiRamSlots) { $sub += ('  |  ' + $script:GuiRamSlots) }
            $role = 'Text'; if ($pct -ge 95) { $role = 'Bad' } elseif ($pct -ge 85) { $role = 'Warn' }
            Set-GuiLive 'ram' ('{0}%' -f $pct) $sub $role
            Add-GuiLivePoint 'ram' $pct 100
        }
    } catch { }

    # Drives: every 5 seconds, ALL fixed and removable drives that are ready; activity (all disks together) from the helper
    try {
        if ($tick % 5 -eq 1 -or -not $script:GuiDiskSub) {
            $lines = New-Object System.Collections.ArrayList
            $worst = 0
            $sysDrive = ([string]$env:SystemDrive).ToUpper()
            foreach ($di in [IO.DriveInfo]::GetDrives()) {
                if ([string]$di.DriveType -ne 'Fixed' -and [string]$di.DriveType -ne 'Removable') { continue }
                if (-not $di.IsReady -or $di.TotalSize -le 0) { continue }
                $used = [int][math]::Round(100 * ([double]$di.TotalSize - [double]$di.AvailableFreeSpace) / [double]$di.TotalSize)
                if ($used -gt $worst) { $worst = $used }
                $driveName = ([string]$di.Name).TrimEnd('\')
                if ($lines.Count -lt 5) { [void]$lines.Add(('{0}  {1}% full  |  {2} free of {3}' -f $driveName, $used, (Format-GuiGb $di.AvailableFreeSpace), (Format-GuiGb $di.TotalSize))) }
                if ($driveName.ToUpper() -eq $sysDrive) {
                    $script:GuiSysMap['H.Disk'] = ('{0}|{1} free of {2} ({3})' -f $used, (Format-GuiGb $di.AvailableFreeSpace), (Format-GuiGb $di.TotalSize), $driveName)
                }
            }
            if ($lines.Count -gt 0) { $script:GuiDiskSub = ($lines.ToArray() -join "`n"); $script:GuiDiskUsed = $worst }
        }
        if ($script:GuiDiskSub) {
            $role = 'Text'; if ($script:GuiDiskUsed -ge 95) { $role = 'Bad' } elseif ($script:GuiDiskUsed -ge 90) { $role = 'Warn' }
            if ($m.ContainsKey('disk')) {
                $act = [int]$m['disk']
                Set-GuiLive 'disk' ('{0}%' -f $act) $script:GuiDiskSub $role
                Add-GuiLivePoint 'disk' $act 100
            } else { Set-GuiLive 'disk' ('{0}% full' -f $script:GuiDiskUsed) $script:GuiDiskSub $role }
        }
    } catch { }

    # Internet check every 10 seconds (asynchronous: nothing waits)
    try {
        if ($script:GuiPingTask) {
            if ($script:GuiPingTask.IsCompleted) {
                $row = '-1|No reply from the internet'
                try { $reply = $script:GuiPingTask.Result; if ([string]$reply.Status -eq 'Success') { $row = ('{0}|Reply from the internet in {0} ms' -f [int]$reply.RoundtripTime) } } catch { }
                $script:GuiPingTask = $null
                $script:GuiSysMap['H.Net'] = $row
            } elseif (((Get-Date) - $script:GuiPingStarted).TotalSeconds -gt 8) { $script:GuiPingTask = $null }
        }
        if (-not $script:GuiPingTask -and ($tick % 10 -eq 2)) {
            if (-not $script:GuiPing) { $script:GuiPing = New-Object Net.NetworkInformation.Ping }
            $script:GuiPingTask = $script:GuiPing.SendPingAsync('1.1.1.1', 1500)
            $script:GuiPingStarted = Get-Date
        }
    } catch { $script:GuiPingTask = $null }

    # Network: download and upload speed, local and public address (all from the helper's file)
    try {
        $netRole = 'Text'
        $state = 'Checking the internet...'
        $hn = Get-GuiHealth 'H.Net'
        if ($hn) { if ($hn.Pct -lt 0) { $state = 'Offline'; $netRole = 'Bad' } else { $state = ('Online  {0} ms' -f $hn.Pct) } }
        if ($m.ContainsKey('nic')) { $state += ('  |  ' + $m['nic']) }
        if ($m.ContainsKey('mac')) { $state += ('  |  MAC ' + $m['mac']) }
        $local = '--'; $public = '--'
        if ($m.ContainsKey('lip')) { $local = [string]$m['lip'] }
        if ($m.ContainsKey('ext')) { $public = [string]$m['ext'] }
        $detail = ('Local {0}  |  Public {1}' -f $local, $public) + "`n" + $state
        if ($m.ContainsKey('rx') -and $m.ContainsKey('tx')) {
            $downBytes = [double]$m['rx']; $upBytes = [double]$m['tx']
            $arrowDown = [string][char]0x2193; $arrowUp = [string][char]0x2191
            $speedText = ('{0} {1}   {2} {3}' -f $arrowDown, (Format-GuiSpeed $downBytes), $arrowUp, (Format-GuiSpeed $upBytes))
            Set-GuiLive 'net' $speedText $detail $netRole
            Add-GuiLivePoint 'net2' ($upBytes * 8 / 1000000) 0
            Add-GuiLivePoint 'net' ($downBytes * 8 / 1000000) 0
        } else { Set-GuiLive 'net' '--' $detail $netRole }
    } catch { }

    # Battery (one quick call; the health and type come from the slower check)
    try {
        if (-not $script:GuiFormsLoaded) { Add-Type -AssemblyName System.Windows.Forms -ErrorAction Stop; $script:GuiFormsLoaded = $true }
        $power = [Windows.Forms.SystemInformation]::PowerStatus
        $status = [int]$power.BatteryChargeStatus
        $hb = Get-GuiHealth 'H.Battery'
        $noBattery = (($status -ne 255) -and (($status -band 128) -ne 0))
        if ($status -eq 255 -and $hb -and $hb.Pct -eq -1) { $noBattery = $true }          # 255 = "unknown": the slower check decides
        if ($noBattery) { Set-GuiLive 'bat' 'None' 'Desktop PC - no battery' 'Dim' }
        else {
            $level = [int][math]::Round(100 * [double]$power.BatteryLifePercent)
            if ($level -lt 0) { $level = 0 } elseif ($level -gt 100) { $level = 100 }
            $online = ([string]$power.PowerLineStatus -eq 'Online')
            $state = 'On battery'
            if ($online) { if (($status -band 8) -ne 0) { $state = 'Charging' } else { $state = 'Plugged in' } }
            elseif ([int]$power.BatteryLifeRemaining -gt 0) {
                $secs = [int]$power.BatteryLifeRemaining
                $state = ('On battery  ~{0}h {1:00}m' -f [int][math]::Floor($secs / 3600), [int][math]::Floor(($secs % 3600) / 60))
            }
            $healthText = ''
            if ($hb) { if ($hb.Pct -ge 0) { $healthText = ('  |  Health {0}%' -f $hb.Pct) } elseif ($hb.Pct -eq -2) { $healthText = '  |  Health n/a' } }
            $hc = Get-GuiHealth 'H.BatCycles'
            if ($hc -and $hc.Pct -gt 0) { $healthText += ('  |  {0} cycles' -f $hc.Pct) }
            $role = 'Text'
            if ($online) { $role = 'Good' } elseif ($level -lt 15) { $role = 'Bad' } elseif ($level -lt 30) { $role = 'Warn' }
            Set-GuiLive 'bat' ('{0}%' -f $level) ($state + $healthText) $role $level
        }
    } catch { }

    # Defender: real-time protection from the helper; the switch on the tile turns it on or off
    try { Update-GuiDefenderTile $m } catch { }

    # a change the attention list depends on: redraw the page once
    $signature = Get-GuiHomeSignature
    if ($null -eq $script:GuiHomeSig) { $script:GuiHomeSig = $signature }
    elseif ($signature -ne $script:GuiHomeSig) { $script:GuiHomeSig = $signature; Show-GuiHome }
}

function script:Open-GuiFromHome {
    # A button on the Home page: open the tool's tick-list or sub-menu (the Back button returns here), or just start it.
    param([string]$Key)
    if (-not $Key -or -not $script:Catalog.Contains($Key)) { return }
    if (Test-GuiTickPage $Key) {
        $script:GuiStack.Clear(); $script:GuiStack.Push('__HOME'); Show-GuiOptions $Key
    } elseif ((Get-ToolType $script:Catalog[$Key]) -eq 'menu') {
        $script:GuiStack.Clear(); $script:GuiStack.Push('__HOME'); Show-GuiPage $Key
    } else {
        Start-GuiAction $Key
    }
}

function script:Show-GuiHome {
    $w = $script:GuiWindow
    $page = $w.FindName('Page')
    $page.Children.Clear()
    $script:GuiHome = $true
    $script:GuiChecklistOn = $false
    $script:GuiAppsOn = $false
    $script:GuiLapOn = $false
    $script:GuiMenuKey = ''
    $script:GuiStack.Clear()
    $script:GuiPageKeys = New-Object Collections.Generic.List[string]
    Set-GuiPageTitle 'Home' 'home'
    $w.FindName('BackBtn').Visibility = 'Collapsed'
    foreach ($navKey in @($script:GuiNav.Keys)) {
        $role = 'Card'
        if ($navKey -eq '__HOME') { $role = 'CardHover' }
        $script:GuiNav[$navKey].SetResourceReference([Windows.Controls.Control]::BackgroundProperty, $role)
    }
    $map = $script:GuiSysMap
    $white = [Windows.Media.Brushes]::White
    $good = [string][char]0x2713
    $bad = [string][char]0x2717

    # ---- banner ----
    try {
        $hero = New-Object Windows.Controls.Border
        $hero.CornerRadius = New-Object Windows.CornerRadius 14
        $hero.Padding = New-Object Windows.Thickness 18, 12, 18, 12
        $hero.Margin = New-Object Windows.Thickness 0, 0, 0, 10
        $hero.SetResourceReference([Windows.Controls.Border]::BackgroundProperty, 'Grad')
        $dock = New-Object Windows.Controls.DockPanel

        $right = New-Object Windows.Controls.StackPanel
        $right.VerticalAlignment = 'Center'
        $right.Margin = New-Object Windows.Thickness 16, 0, 0, 0
        [Windows.Controls.DockPanel]::SetDock($right, 'Right')
        $chip = New-Object Windows.Controls.Border
        $chip.CornerRadius = New-Object Windows.CornerRadius 12
        $chip.Padding = New-Object Windows.Thickness 11, 5, 11, 5
        $chip.Background = New-Object Windows.Media.SolidColorBrush ([Windows.Media.Color]::FromArgb(80, 0, 0, 0))
        $chipText = New-Object Windows.Controls.StackPanel
        $osName = 'Windows'
        if ($map.Contains('Windows')) { $osName = [string]$map['Windows'] }
        $line1 = New-Object Windows.Controls.TextBlock
        $line1.Text = $osName
        $line1.FontWeight = [Windows.FontWeights]::Bold
        $line1.FontSize = 13
        $line1.Foreground = $white
        [void]$chipText.Children.Add($line1)
        if ($map.Contains('Version')) {
            $line2 = New-Object Windows.Controls.TextBlock
            $line2.Text = [string]$map['Version']
            $line2.FontSize = 11
            $line2.Foreground = $white
            $line2.Opacity = 0.85
            [void]$chipText.Children.Add($line2)
        }
        $chip.Child = $chipText
        [void]$right.Children.Add($chip)
        [void]$dock.Children.Add($right)

        $left = New-Object Windows.Controls.StackPanel
        $model = [string]$env:COMPUTERNAME
        if ($map.Contains('Model')) { $model = [string]$map['Model'] }
        $big = New-Object Windows.Controls.TextBlock
        $big.Text = $model
        $big.FontSize = 21
        $big.FontWeight = [Windows.FontWeights]::Bold
        $big.TextTrimming = 'CharacterEllipsis'
        $big.Foreground = $white
        [void]$left.Children.Add($big)

        $parts = New-Object System.Collections.ArrayList
        if ($map.Contains('Serial number')) { [void]$parts.Add('Serial ' + [string]$map['Serial number']) }
        if ($map.Contains('Processor')) { [void]$parts.Add((([string]$map['Processor']) -replace '\s{2,}.*$', '')) }
        if ($map.Contains('Memory')) { [void]$parts.Add((([string]$map['Memory']) -replace '\s{2,}.*$', '')) }
        $sub = New-Object Windows.Controls.TextBlock
        if ($parts.Count -gt 0) { $sub.Text = ($parts.ToArray() -join '   |   ') } else { $sub.Text = 'Reading this PC''s details...' }
        $sub.FontSize = 12
        $sub.TextTrimming = 'CharacterEllipsis'
        $sub.Foreground = $white
        $sub.Opacity = 0.9
        $sub.Margin = New-Object Windows.Thickness 0, 2, 0, 0
        [void]$left.Children.Add($sub)
        [void]$dock.Children.Add($left)
        $hero.Child = $dock
        [void]$page.Children.Add($hero)
    } catch { Write-Log ('Home banner: ' + $_.Exception.Message) 'WARN' }

    # ---- LIVE: Task-Manager style tiles, updated in place every second ----
    Add-GuiHomeHeading $page 'LIVE'
    $script:GuiLive = @{}
    $script:GuiCpuCores = ''
    $script:GuiRamSlots = ''
    $liveWrap = New-Object Windows.Controls.WrapPanel
    try {
        $cpuTitle = 'CPU'
        if ($map.Contains('Processor')) {
            $pt = [string]$map['Processor']
            $short = ((($pt -replace '\s{2,}.*$', '') -replace '\((R|TM)\)', '') -replace '\bCPU\b', '') -replace '@.*$', ''
            $cpuTitle = ('CPU  ' + (($short -replace '\s+', ' ').Trim()))
            if ($pt -match '\((\d+) cores / (\d+) threads\)') { $script:GuiCpuCores = ('{0}C/{1}T' -f $Matches[1], $Matches[2]) }
        }
        $ramTitle = 'MEMORY'
        $ri = Get-GuiHealth 'H.RamInfo'
        if ($ri) {
            $ramBits = $ri.Text -split '\|'
            if ($ramBits.Count -ge 1 -and $ramBits[0]) { $ramTitle = ('MEMORY  ' + $ramBits[0]) }
            if ($ramBits.Count -ge 2) { $script:GuiRamSlots = $ramBits[1] }
        }
        $batTitle = 'BATTERY'
        $hb = Get-GuiHealth 'H.Battery'
        if ($hb) {
            $batBits = $hb.Text -split '\|', 2
            if ($batBits[0]) { $batTitle = ('BATTERY  ' + $batBits[0]) }
        }
        [void]$liveWrap.Children.Add((New-GuiLiveTile 'cpu' $cpuTitle $true))
        [void]$liveWrap.Children.Add((New-GuiLiveTile 'ram' $ramTitle $true))
        $diskTile = New-GuiLiveTile 'disk' 'DISKS  activity and space' $true $true
        $hd = Get-GuiHealth 'H.Disks'
        if ($hd) { $diskTile.ToolTip = ($hd.Text -replace ' ;; ', "`n") }
        [void]$liveWrap.Children.Add($diskTile)
        [void]$liveWrap.Children.Add((New-GuiLiveTile 'net' 'NETWORK  download / upload' $true $true))
        $script:GuiLive['net'].Value.FontSize = 17
        [void]$liveWrap.Children.Add((New-GuiLiveTile 'bat' $batTitle $false))
        [void]$liveWrap.Children.Add((New-GuiDefenderTile))
    } catch { Write-Log ('Home live tiles: ' + $_.Exception.Message) 'WARN' }
    [void]$page.Children.Add($liveWrap)

    # ---- HARDWARE: storage and memory totals, filled and empty slots (read once by the helper, shown when it has finished) ----
    try {
        $hwSt = Get-GuiHealth 'H.Storage'
        $hwRam = Get-GuiHealth 'H.RamSlots'
        $hwPort = Get-GuiHealth 'H.Ports'
        if ($hwSt -or $hwRam -or $hwPort -or (Get-GuiHealth 'H.Display')) {
            Add-GuiHomeHeading $page 'HARDWARE  storage and slots'
            $hwWrap = New-Object Windows.Controls.WrapPanel
            $nvmeCount = 0
            if ($hwSt) {
                $b = $hwSt.Text -split '\|'
                if ($b.Count -ge 7) {
                    $nvmeCount = [int]$b[3]
                    $kinds = New-Object System.Collections.ArrayList
                    if ([int]$b[0] -gt 0) { $k = ('SSD x{0}' -f [int]$b[0]); if ($nvmeCount -gt 0) { $k += (' ({0} NVMe)' -f $nvmeCount) }; [void]$kinds.Add($k) }
                    if ([int]$b[1] -gt 0) { [void]$kinds.Add(('HDD x{0}' -f [int]$b[1])) }
                    if ([int]$b[2] -gt 0) { [void]$kinds.Add(('Other x{0}' -f [int]$b[2])) }
                    $l1 = 'No internal disk found'
                    if ($kinds.Count -gt 0) { $l1 = ($kinds.ToArray() -join '  +  ') }
                    $l2 = ('{0} internal disk(s)' -f $hwSt.Pct)
                    if ([int]$b[5] -gt 0) { $l2 += ('   {0} USB' -f [int]$b[5]) }
                    $tip = 'Storage'
                    $hd2 = Get-GuiHealth 'H.Disks'
                    if ($hd2) { $tip = ($hd2.Text -replace ' ;; ', "`n") }
                    [void]$hwWrap.Children.Add((New-GuiInfoTile 'Storage' $b[6] @($l1, $l2) 215 $tip))
                }
            }
            $rv = Get-GuiRamView
            if ($rv) {
                $rtip = (@($rv.Detail) -join "`n")
                if ($rv.Note) { $rtip += ("`n`n" + $rv.Note) }
                [void]$hwWrap.Children.Add((New-GuiInfoTile 'RAM slots' $rv.Value @($rv.Line1, $rv.Line2) 215 $rtip))
            }
            $dv2 = Get-GuiDisplayView
            if ($dv2) {
                $dval = ('{0} x {1}' -f $dv2.Width, $dv2.Height)
                if ($dv2.Hz -gt 0) { $dval += (' @ {0} Hz' -f $dv2.Hz) }
                $dtip = (@($dv2.Kind, $dv2.FpsLine, $dv2.RateLine, $dv2.ExtraLine, $dv2.Gpu, $dv2.Monitor) | Where-Object { $_ }) -join "`n"
                [void]$hwWrap.Children.Add((New-GuiInfoTile 'Display' $dval @($dv2.Kind, $dv2.FpsLine, $dv2.RateLine, $dv2.ExtraLine, $dv2.Gpu) 280 $dtip))
            }
            if ($hwPort) {
                $pp = $hwPort.Text -split '\|'
                if ($pp.Count -ge 7) {
                    $sTot = [int]$pp[0]; $sUsed = [int]$pp[1]
                    if ($sTot -gt 0) { $pv = ('SATA {0} of {1} used' -f $sUsed, $sTot); $p1 = ('SATA empty: {0}' -f ($sTot - $sUsed)) }
                    else { $pv = ('SATA {0} in use' -f $sUsed); $p1 = 'SATA empty: not listed by this BIOS' }
                    if ([int]$pp[2] -gt 0) { $p2 = ('M.2: {0} used, {1} free (of {2})' -f [int]$pp[4], [int]$pp[3], [int]$pp[2]) }
                    else { $p2 = ('M.2/NVMe: {0} drive(s), free slots not listed' -f $nvmeCount) }
                    $p3 = ''
                    if ([int]$pp[5] -gt 0) { $p3 = ('PCIe slots: {0} free (of {1})' -f [int]$pp[6], [int]$pp[5]) }
                    $ptip = "Windows cannot see an empty SATA or M.2 socket by itself.`nThese numbers come from what the BIOS lists; if it lists nothing, the free count says so.`nCheck the board manual to be sure."
                    [void]$hwWrap.Children.Add((New-GuiInfoTile 'Drive slots' $pv @($p1, $p2, $p3) 215 $ptip))
                }
            }
            [void]$page.Children.Add($hwWrap)
        }
        if ($script:GuiSysMap.Contains('H.Display') -and -not $script:GuiSysMap.Contains('H.DisplayModes') -and -not $script:GuiDispTried -and @($script:GuiJobs | Where-Object { -not $_.Silent }).Count -eq 0) {
            $script:GuiDispTried = $true                                   # the refresh-rate list is read once, in the background
            Start-GuiDisplayModes
        }
    } catch { Write-Log ('Home hardware tiles: ' + $_.Exception.Message) 'WARN' }

    # ---- CHECKS: slower facts, read by the helper (Refresh reads them again) ----
    $headRow = New-Object Windows.Controls.DockPanel
    $headRow.Margin = New-Object Windows.Thickness 2, 10, 0, 8
    $refresh = New-Object Windows.Controls.Button
    $refresh.Style = $w.FindResource('NavBtn')
    $refresh.Padding = New-Object Windows.Thickness 10, 2, 10, 2
    $refresh.FontSize = 11
    $refresh.ToolTip = 'Read the checks again now: licence, winget, restart, battery health. (They also refresh after every tool finishes.)'
    if (Test-GuiHealthRunning) { $refresh.Content = 'Refreshing...'; $refresh.IsEnabled = $false } else { $refresh.Content = 'Refresh' }
    $refresh.Add_Click({ Start-GuiHealth })
    [Windows.Controls.DockPanel]::SetDock($refresh, 'Right')
    [void]$headRow.Children.Add($refresh)
    if ($script:GuiHealthAt) {
        $stamp = New-Object Windows.Controls.TextBlock
        $stamp.Text = ('checked ' + ([datetime]$script:GuiHealthAt).ToString('HH:mm:ss'))
        $stamp.FontSize = 11
        $stamp.VerticalAlignment = 'Center'
        $stamp.Margin = New-Object Windows.Thickness 0, 0, 10, 0
        $stamp.SetResourceReference([Windows.Controls.TextBlock]::ForegroundProperty, 'Dim')
        [Windows.Controls.DockPanel]::SetDock($stamp, 'Right')
        [void]$headRow.Children.Add($stamp)
    }
    $headText = New-Object Windows.Controls.TextBlock
    $headText.Text = 'CHECKS'
    $headText.FontSize = 12
    $headText.FontWeight = [Windows.FontWeights]::SemiBold
    $headText.VerticalAlignment = 'Center'
    $headText.SetResourceReference([Windows.Controls.TextBlock]::ForegroundProperty, 'Group')
    [void]$headRow.Children.Add($headText)
    [void]$page.Children.Add($headRow)

    $wrap = New-Object Windows.Controls.WrapPanel
    $tiles = New-Object System.Collections.ArrayList
    try {
        $h = Get-GuiHealth 'H.Activation'
        if ($h) {
            if ($h.Pct -eq 1) { [void]$tiles.Add((New-GuiHomeTile 'Windows licence' 'Activated' $h.Text -1 'Good')) }
            else { [void]$tiles.Add((New-GuiHomeTile 'Windows licence' 'Not activated' $h.Text -1 'Warn')) }
        } else { [void]$tiles.Add((New-GuiHomeTile 'Windows licence' '...' 'checking' -1 'Dim')) }

        $h = Get-GuiHealth 'H.Winget'
        if ($h) {
            if ($h.Pct -eq 1) { [void]$tiles.Add((New-GuiHomeTile 'Winget' 'Ready' $h.Text -1 'Good')) }
            else { [void]$tiles.Add((New-GuiHomeTile 'Winget' 'Missing' $h.Text -1 'Warn')) }
        } else { [void]$tiles.Add((New-GuiHomeTile 'Winget' '...' 'checking' -1 'Dim')) }

        $h = Get-GuiHealth 'H.Reboot'
        if ($h) {
            $up = ''
            $u = Get-GuiHealth 'H.Uptime'
            if ($u) { $up = $u.Text }
            if ($h.Pct -eq 1) { [void]$tiles.Add((New-GuiHomeTile 'Restart' 'Needed' ($h.Text + '  ' + $up).Trim() -1 'Warn')) }
            else { [void]$tiles.Add((New-GuiHomeTile 'Restart' 'Not needed' ($h.Text + '  ' + $up).Trim() -1 'Good')) }
        } else { [void]$tiles.Add((New-GuiHomeTile 'Restart' '...' 'checking' -1 'Dim')) }

        $bs = Get-GuiBuildStatus
        if ($bs) {
            $bRole = 'Good'; if ($bs.Level -eq 0) { $bRole = 'Warn' } elseif ($bs.Level -eq 2) { $bRole = 'Dim' }
            $bTitle = $bs.Short; if ($bs.Level -eq 0 -and $bs.Newest) { $bTitle = ('-> ' + $bs.Newest) }
            [void]$tiles.Add((New-GuiHomeTile 'Windows build' $bTitle $bs.Detail -1 $bRole))
        }

        $h = Get-GuiHealth 'H.Drivers'
        if ($h) {
            if ($h.Pct -eq 0) { [void]$tiles.Add((New-GuiHomeTile 'Drivers' 'All good' 'No device is missing its driver' -1 'Good')) }
            else { [void]$tiles.Add((New-GuiHomeTile 'Drivers' ('{0} missing' -f $h.Pct) 'Click for the list' -1 'Warn')) }
        }
    } catch { Write-Log ('Home tiles: ' + $_.Exception.Message) 'WARN' }
    for ($i = 0; $i -lt $tiles.Count; $i++) { [void]$wrap.Children.Add($tiles[$i]) }
    [void]$page.Children.Add($wrap)

    # ---- needs attention (only when the health checks found something; each line can have a fix button) ----
    try {
        $notes = New-Object System.Collections.ArrayList
        $h = Get-GuiHealth 'H.Net';        if ($h -and $h.Pct -lt 0) { [void]$notes.Add(@('No internet connection.', 'NETAUTO', 'Auto fix connection')) }
        $h = Get-GuiHealth 'H.Activation'; if ($h -and $h.Pct -ne 1) { [void]$notes.Add(@('Windows is not activated.', 'OEM', 'Activate Windows (OEM)')) }
        $h = Get-GuiHealth 'H.Winget';     if ($h -and $h.Pct -ne 1) { [void]$notes.Add(@('Winget is not installed or not ready.', 'WINGET', 'Install or repair winget')) }
        $h = Get-GuiHealth 'H.Reboot';     if ($h -and $h.Pct -eq 1) { [void]$notes.Add(@('A restart is waiting - restart before installing more.', '', '')) }
        $h = Get-GuiHealth 'H.Disk';       if ($h -and $h.Pct -ge 90) { [void]$notes.Add(@('The system drive is almost full.', '', '')) }
        $h = Get-GuiHealth 'H.Disks';      if ($h -and $h.Text -match ', (Warning|Unhealthy)\)') { [void]$notes.Add(@(('A disk reports a problem: ' + (($h.Text -split ' ;; ' | Where-Object { $_ -match ', (Warning|Unhealthy)\)' } | Select-Object -First 1))), '', '')) }
        $h = Get-GuiHealth 'H.Battery';    if ($h -and $h.Pct -ge 0 -and $h.Pct -lt 60) { [void]$notes.Add(@(('The battery holds only {0}% of its original capacity.' -f $h.Pct), '', '')) }
        $h = Get-GuiHealth 'H.Drivers';    if ($h -and $h.Pct -gt 0) { [void]$notes.Add(@(('{0} device(s) have no working driver.' -f $h.Pct), '__DEVMGR', 'Open Device Manager')) }
        if ($script:GuiRetry.Count -gt 0) {
            $names = New-Object System.Collections.ArrayList
            foreach ($rk in @($script:GuiRetry.Keys)) { [void]$names.Add([string]$script:GuiRetry[$rk].Label) }
            [void]$notes.Add(@(('{0} item(s) failed: {1}' -f $names.Count, ($names.ToArray() -join ', ')), '__RETRY', 'Retry failed'))
        }
        $loaded = ($map.Contains('H.Net') -and $map.Contains('H.Activation') -and $map.Contains('H.Reboot'))
        if ($notes.Count -gt 0 -or $loaded) {
            Add-GuiHomeHeading $page 'NEEDS ATTENTION'
            if ($notes.Count -eq 0) {
                $ok = New-Object Windows.Controls.TextBlock
                $ok.Text = ($good + '  All good - nothing needs attention.')
                $ok.Margin = New-Object Windows.Thickness 2, 0, 0, 6
                $ok.SetResourceReference([Windows.Controls.TextBlock]::ForegroundProperty, 'Good')
                [void]$page.Children.Add($ok)
            }
            for ($i = 0; $i -lt $notes.Count; $i++) {
                $row = New-Object Windows.Controls.DockPanel
                $row.Margin = New-Object Windows.Thickness 2, 0, 0, 8
                $key = [string]$notes[$i][1]
                if ($key -and ($key.StartsWith('__') -or $script:Catalog.Contains($key))) {
                    $b = New-Object Windows.Controls.Button
                    $b.Style = $w.FindResource('NavBtn')
                    $b.Content = [string]$notes[$i][2]
                    $b.Padding = New-Object Windows.Thickness 12, 4, 12, 4
                    $b.FontSize = 12
                    $b.Margin = New-Object Windows.Thickness 14, 0, 0, 0
                    $b.Tag = $key
                    $b.Add_Click({ param($sender, $e) Invoke-GuiHomeAction ([string]$sender.Tag) })
                    [Windows.Controls.DockPanel]::SetDock($b, 'Right')
                    [void]$row.Children.Add($b)
                }
                $txt = New-Object Windows.Controls.TextBlock
                $txt.Text = ('!  ' + [string]$notes[$i][0])
                $txt.VerticalAlignment = 'Center'
                $txt.TextWrapping = 'Wrap'
                $txt.SetResourceReference([Windows.Controls.TextBlock]::ForegroundProperty, 'Warn')
                [void]$row.Children.Add($txt)
                [void]$page.Children.Add($row)
            }
        }
    } catch { Write-Log ('Home attention list: ' + $_.Exception.Message) 'WARN' }

    # ---- quick start ----
    try {
        Add-GuiHomeHeading $page 'QUICK START'
        $quick = New-Object Windows.Controls.WrapPanel
        $first = $true
        foreach ($key in @('F', 'NETREPORT', 'NETSPEED', 'I')) {
            if (-not $script:Catalog.Contains($key)) { continue }
            $b = New-Object Windows.Controls.Button
            $icRole = 'Group'
            if ($first -and (Get-ToolType $script:Catalog[$key]) -eq 'group') {
                $icRole = 'White'
                $b.Style = $w.FindResource('PrimaryBtn')
                $b.SetResourceReference([Windows.Controls.Control]::BackgroundProperty, 'Grad')
            } else { $b.Style = $w.FindResource('NavBtn') }
            $first = $false
            $b.Content = (New-GuiIconBlock ([string]$script:Catalog[$key].Name) (Get-GuiToolIconKey $key 'dot') 16 $icRole)
            $b.Padding = New-Object Windows.Thickness 14, 6, 14, 6
            $b.Margin = New-Object Windows.Thickness 0, 0, 8, 8
            $b.Tag = $key
            $b.Add_Click({ param($sender, $e) Open-GuiFromHome ([string]$sender.Tag) })
            [void]$quick.Children.Add($b)
        }
        $copySerial = New-Object Windows.Controls.Button
        $copySerial.Style = $w.FindResource('NavBtn')
        $copySerial.Content = (New-GuiIconBlock 'Copy serial' 'copy' 15 'Group')
        $copySerial.Padding = New-Object Windows.Thickness 14, 6, 14, 6
        $copySerial.Margin = New-Object Windows.Thickness 0, 0, 8, 8
        $copySerial.IsEnabled = [bool]($script:GuiSerial -and $script:GuiSerial -ne 'N/A')
        $copySerial.Add_Click({ param($sender, $e) if (Set-GuiClipboard $script:GuiSerial) { Show-GuiCopied $sender 'Copy serial' } })
        [void]$quick.Children.Add($copySerial)
        $copyAll = New-Object Windows.Controls.Button
        $copyAll.Style = $w.FindResource('NavBtn')
        $copyAll.Content = (New-GuiIconBlock 'Copy all details' 'copy' 15 'Group')
        $copyAll.Padding = New-Object Windows.Thickness 14, 6, 14, 6
        $copyAll.Margin = New-Object Windows.Thickness 0, 0, 8, 8
        $copyAll.IsEnabled = [bool]($script:GuiSysMap.Count -gt 0)
        $copyAll.Add_Click({ param($sender, $e) if (Set-GuiClipboard $script:GuiAllText) { Show-GuiCopied $sender 'Copy all details' } })
        [void]$quick.Children.Add($copyAll)
        $newQuick = {
            param($text, $tip)
            $q = New-Object Windows.Controls.Button
            $q.Style = $w.FindResource('NavBtn')
            $q.Content = (New-GuiIconBlock $text (Resolve-GuiIcon $text 'dot') 16 'Group')
            $q.ToolTip = $tip
            $q.Padding = New-Object Windows.Thickness 14, 6, 14, 6
            $q.Margin = New-Object Windows.Thickness 0, 0, 8, 8
            $q
        }
        $qApps = & $newQuick 'Apps (winget)' 'Search winget, pin apps and install them together (key W)'
        $qApps.Add_Click({ Show-GuiApps })
        [void]$quick.Children.Add($qApps)
        $qLap = & $newQuick 'System Check' 'Check a PC or laptop step by step: drives, screen, keyboard, camera, Wi-Fi, Bluetooth, sound, battery (key L)'
        $qLap.Add_Click({ Show-GuiLaptop })
        [void]$quick.Children.Add($qLap)
        $qCheck = & $newQuick 'Post-setup checklist' 'Updates, drivers, licence, antivirus, BitLocker, power plan ... (key K)'
        $qCheck.Add_Click({ Show-GuiChecklist -Fresh })
        [void]$quick.Children.Add($qCheck)
        $qCopy = & $newQuick 'Copy report' 'A handover report of this PC and this session, copied to the clipboard'
        $qCopy.Add_Click({ param($sender, $e) if (Set-GuiClipboard (Get-GuiReportText)) { Show-GuiCopied $sender 'Copy report' } })
        [void]$quick.Children.Add($qCopy)
        $qSave = & $newQuick 'Save report...' 'Save the handover report as a text file (for example on a USB stick)'
        $qSave.Add_Click({ Save-GuiReport })
        [void]$quick.Children.Add($qSave)
        [void]$page.Children.Add($quick)
    } catch { Write-Log ('Home quick start: ' + $_.Exception.Message) 'WARN' }

    # ---- this session ----
    try {
        Add-GuiHomeHeading $page 'THIS SESSION'
        $shown = 0
        for ($i = 0; $i -lt $script:GuiJobs.Count; $i++) {
            if ($script:GuiJobs[$i].Silent) { continue }
            $t = New-Object Windows.Controls.TextBlock
            $t.Text = ('...  ' + [string]$script:GuiJobs[$i].Label + '   running')
            $t.Margin = New-Object Windows.Thickness 2, 0, 0, 5
            $t.SetResourceReference([Windows.Controls.TextBlock]::ForegroundProperty, 'Accent')
            [void]$page.Children.Add($t)
            $shown++
        }
        $count = $script:GuiHistory.Count
        for ($i = $count - 1; $i -ge 0 -and $i -ge $count - 8; $i--) {
            $item = $script:GuiHistory[$i]
            $nFailed = 0
            if ($item.Failed) { $nFailed = @($item.Failed).Count }
            $okRun = (([string]$item.Code -eq '0') -and $nFailed -eq 0)
            $mark = $good; $role = 'Good'; $verdict = 'finished'
            if ($nFailed -gt 0) { $mark = $bad; $role = 'Warn'; $verdict = ('finished, {0} item(s) failed' -f $nFailed) }
            elseif (-not $okRun) { $mark = $bad; $role = 'Warn'; $verdict = ('stopped (code {0})' -f $item.Code) }
            $t = New-Object Windows.Controls.TextBlock
            $t.Text = ('{0}  {1}   {2}   {3}' -f $mark, [string]$item.Label, $verdict, ([datetime]$item.At).ToString('HH:mm'))
            $t.Margin = New-Object Windows.Thickness 2, 0, 0, 5
            $t.SetResourceReference([Windows.Controls.TextBlock]::ForegroundProperty, $role)
            [void]$page.Children.Add($t)
            $shown++
        }
        if ($shown -eq 0) {
            $t = New-Object Windows.Controls.TextBlock
            $t.Text = 'Nothing has run yet. Start the one-click setup, or pick a category on the left.'
            $t.TextWrapping = 'Wrap'
            $t.SetResourceReference([Windows.Controls.TextBlock]::ForegroundProperty, 'Dim')
            [void]$page.Children.Add($t)
        }
    } catch { Write-Log ('Home session list: ' + $_.Exception.Message) 'WARN' }
}

function script:Test-GuiTickPage {
    # True for an entry that opens a tick-list: the one-click setup, or any entry with an "Options" list.
    param([string]$Key)
    $tool = $script:Catalog[$Key]
    if (-not $tool) { return $false }
    if (@(Get-Prop $tool 'Options' @()).Count -gt 0) { return $true }
    if ((Get-ToolType $tool) -eq 'group') { return (@(Get-OneClickOptions $Key).Count -gt 0) }
    return $false
}

function script:Invoke-GuiKey {
    # A card was clicked (or its number pressed): open a sub-menu, or start the tool.
    param([string]$Key)
    $tool = $script:Catalog[$Key]
    if (-not $tool) { return }
    if ((Get-ToolType $tool) -eq 'menu') {
        $script:GuiStack.Push($script:GuiMenuKey)
        Show-GuiPage $Key
        Set-GuiPageFocus
    } elseif (Test-GuiTickPage $Key) {                                # an entry with tick-boxes
        $script:GuiStack.Push($script:GuiMenuKey)
        Show-GuiOptions $Key
        Set-GuiPageFocus $true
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
    } elseif (Test-GuiTickPage $Key) {
        $script:GuiStack.Clear()
        $script:GuiStack.Push($script:GuiRoot)
        Show-GuiOptions $Key
    } else {
        Start-GuiAction $Key
    }
}

function script:Set-GuiRing {
    # The focus ring around the button that has the keyboard focus is only drawn while the keyboard is in use (not after a mouse click).
    param([bool]$On)
    if ($script:GuiRingOn -eq $On) { return }
    $script:GuiRingOn = $On
    $v = 0.0
    if ($On) { $v = 1.0 }
    try { $script:GuiWindow.Resources['RingOn'] = [double]$v } catch { }
}

function script:Invoke-GuiButton {
    param($Button)
    if ($Button -and $Button.IsEnabled) { $Button.RaiseEvent((New-Object Windows.RoutedEventArgs ([Windows.Controls.Primitives.ButtonBase]::ClickEvent))) }
}

function script:Test-GuiInside {
    param($Element, $Container)
    $d = $Element
    for ($i = 0; $i -lt 60 -and $d; $i++) {
        if ([object]::ReferenceEquals($d, $Container)) { return $true }
        if ($d -isnot [Windows.Media.Visual]) { return $false }
        $d = [Windows.Media.VisualTreeHelper]::GetParent($d)
    }
    return $false
}

function script:Set-GuiPageFocus {
    # After the keyboard has changed the page, put the focus on its first item (the old page's button is gone, so the focus would be lost).
    param([bool]$Ticks = $false)
    try {
        if (-not ([Windows.Input.InputManager]::Current.MostRecentInputDevice -is [Windows.Input.KeyboardDevice])) { return }
        $page = $script:GuiWindow.FindName('Page')
        $page.UpdateLayout()
        if ($Ticks -and $script:GuiOptionBoxes -and $script:GuiOptionBoxes.Count -gt 0) { [void]$script:GuiOptionBoxes[0].Box.Focus(); return }
        [void]$page.MoveFocus((New-Object Windows.Input.TraversalRequest ([Windows.Input.FocusNavigationDirection]::First)))
    } catch { }
}

function script:Invoke-GuiBack {
    if ($script:GuiStack.Count -gt 0) { Show-GuiPage ($script:GuiStack.Pop()); Set-GuiPageFocus }
}

function script:Complete-GuiNumberKey {
    $n = 0
    if ($script:GuiNumBuf) { [void][int]::TryParse([string]$script:GuiNumBuf, [ref]$n) }
    $script:GuiNumBuf = ''
    $script:GuiNumDue = $null
    if ($n -ge 1 -and $n -le $script:GuiPageKeys.Count) { Invoke-GuiKey $script:GuiPageKeys[$n - 1] }
}

function script:Add-GuiNumberKey {
    # Number keys start the numbered cards. With ten or more cards a second digit is waited for (0.7 s); with fewer it starts at once.
    param([int]$Digit)
    $count = $script:GuiPageKeys.Count
    if ($count -eq 0) { return $false }
    if ($script:GuiNumDue -and (Get-Date) -gt $script:GuiNumDue.AddSeconds(1)) { $script:GuiNumBuf = '' }
    $buf = [string]$script:GuiNumBuf + [string]$Digit
    $n = [int]$buf
    if ($n -gt $count -or $n -lt 1) { $buf = [string]$Digit; $n = $Digit }
    if ($n -lt 1 -or $n -gt $count) { $script:GuiNumBuf = ''; $script:GuiNumDue = $null; return $true }
    $script:GuiNumBuf = $buf
    if ($n * 10 -gt $count) { Complete-GuiNumberKey }
    else { $script:GuiNumDue = (Get-Date).AddMilliseconds(700) }
    return $true
}

function script:Show-GuiKeyHelp {
    Add-GuiLogLine 'Info' 'KEYBOARD  1-9 start the numbered cards (two digits for 10 and up).  Tab / Shift+Tab and the arrow keys move around, Enter or Space presses.'
    Add-GuiLogLine 'Info' 'KEYBOARD  Ctrl+1..9 open the entries on the left (Ctrl+1 = Home).  F6 jumps between the left list and the page.  Esc or Backspace = back.  H = Home.  F5 = refresh checks.  M = menu.'
    Add-GuiLogLine 'Info' 'KEYBOARD  Tick lists: Space or Enter ticks,  Ctrl+A all,  Ctrl+N none,  Ctrl+D defaults,  Ctrl+Enter starts.'
    Add-GuiLogLine 'Info' 'KEYBOARD  / or Ctrl+F = search all tools (on the Apps tab: search winget).  N = notifications.  I = system information.  D = disk health.'
    Add-GuiLogLine 'Info' 'KEYBOARD  Apps tab: / or Ctrl+F opens the search, Space or Enter pins an app, Ctrl+Enter installs the pinned apps, Esc closes the search.'
    Add-GuiLogLine 'Info' 'KEYBOARD  R = retry failed items,  K = post-setup checklist,  L = system check,  W = apps (winget),  C = compact / comfortable layout,  E = the Extra tab (your own tools).'
}

function script:Invoke-GuiKeyDown {
    # The window's one keyboard handler. Returns $true when it used the key.
    param($Key)
    $w = $script:GuiWindow
    $name = $Key.ToString()
    $mods = [Windows.Input.Keyboard]::Modifiers
    $ctrl = $mods.HasFlag([Windows.Input.ModifierKeys]::Control)
    $alt = $mods.HasFlag([Windows.Input.ModifierKeys]::Alt)
    $focus = [Windows.Input.Keyboard]::FocusedElement
    if ($focus -is [Windows.Controls.Primitives.TextBoxBase] -and (-not $focus.IsReadOnly -or $ctrl -or $name -match '^[A-Z]$')) { return $false }     # typing / copying in a text box is left alone
    $side = $w.FindName('Sidebar')

    if ($name -match '^(D|NumPad)([0-9])$' -and -not $alt) {
        if ($ctrl) {                                                   # Ctrl+number = the entries on the left
            $d = [int]$Matches[2]
            if ($d -ge 1) {
                $buttons = New-Object System.Collections.ArrayList
                for ($i = 0; $i -lt $side.Children.Count; $i++) { if ($side.Children[$i] -is [Windows.Controls.Button]) { [void]$buttons.Add($side.Children[$i]) } }
                if ($d -le $buttons.Count) { [void]$buttons[$d - 1].Focus(); Invoke-GuiButton $buttons[$d - 1] }
            }
            return $true
        }
        return (Add-GuiNumberKey ([int]$Matches[2]))
    }
    if ($name -eq 'F1') { Show-GuiKeyHelp; return $true }
    if (($name -eq 'F' -and $ctrl) -or ($name -eq 'OemQuestion' -and -not $ctrl -and -not $alt)) {
        if ($script:GuiAppsOn) { Set-GuiAppSearchOpen $true } else { Set-GuiSearchOpen $true }           # on the Apps tab the winget search; everywhere else the search of all tools
        return $true
    }
    if (-not $ctrl -and -not $alt -and $name -eq 'N') { Show-GuiNotifications; return $true }
    if (-not $ctrl -and -not $alt -and $name -eq 'I') { Show-GuiSystemInfo; return $true }
    if (-not $ctrl -and -not $alt -and $name -eq 'D') { Show-GuiDiskHealth; return $true }
    if ($name -eq 'E' -and -not $alt) {                                # E or Ctrl+E = the Extra tab
        if ($script:GuiExtraKey) { Invoke-GuiNav $script:GuiExtraKey } else { Add-GuiLogLine 'Info' 'There is no Extra tab - add your own tools in extra.json.' }
        return $true
    }
    if (-not $ctrl -and -not $alt) {
        if ($name -eq 'R') { if ($script:GuiRetry.Count -gt 0) { Invoke-GuiRetry } else { Add-GuiLogLine 'Info' 'Nothing failed - nothing to retry.' }; return $true }
        if ($name -eq 'K') { Show-GuiChecklist -Fresh; return $true }
        if ($name -eq 'L') { Show-GuiLaptop; return $true }
        if ($name -eq 'W') { Show-GuiApps; return $true }
        if ($name -eq 'C') { Set-GuiCompact (-not $script:GuiCompact); return $true }
    }
    if ($name -eq 'F5') { if ($script:GuiHome -and -not (Test-GuiHealthRunning)) { Start-GuiHealth }; return $true }
    if ($name -eq 'F6') {
        if (Test-GuiInside $focus $side) { Set-GuiPageFocus } else { [void]$side.MoveFocus((New-Object Windows.Input.TraversalRequest ([Windows.Input.FocusNavigationDirection]::First))) }
        return $true
    }
    if ($name -eq 'Escape' -or $name -eq 'Back' -or ($name -eq 'Left' -and $alt)) {
        $script:GuiNumBuf = ''; $script:GuiNumDue = $null
        $dp = $w.FindName('DetailPopup')
        if ($dp -and $dp.IsOpen) { $dp.IsOpen = $false; return $true }
        if ($script:GuiSearchOpen) { Set-GuiSearchOpen $false; return $true }
        if ($script:GuiAppsOn -and $script:GuiAppSearchOpen) { Set-GuiAppSearchOpen $false; return $true }
        if ($w.FindName('BackBtn').Visibility -eq 'Visible') { Invoke-GuiBack; return $true }
        return $false
    }
    if ($ctrl -or $alt) {
        $tickPage = ($script:GuiApplyBtn -and $script:GuiApplyBtn.IsVisible)
        if ($tickPage -and $ctrl) {
            if ($name -eq 'A') { Invoke-GuiButton $script:GuiBtnAll; return $true }
            if ($name -eq 'N') { Invoke-GuiButton $script:GuiBtnNone; return $true }
            if ($name -eq 'D') { Invoke-GuiButton $script:GuiBtnDefaults; return $true }
            if ($name -eq 'Return') { Invoke-GuiButton $script:GuiApplyBtn; return $true }
        }
        return $false
    }
    if ($name -eq 'H') { Invoke-GuiButton $script:GuiNav['__HOME']; return $true }
    if ($name -eq 'M') {
        $w.FindName('MainMenuPopup').IsOpen = $true
        $script:GuiFocusMenu = $true
        return $true
    }
    if ($name -eq 'Return' -and $focus -is [Windows.Controls.CheckBox]) { $focus.IsChecked = -not [bool]$focus.IsChecked; return $true }
    if ($name -match '^(Up|Down|Left|Right)$') {
        $dir = [Windows.Input.FocusNavigationDirection]$name
        if ($focus -is [Windows.Controls.Button] -or $focus -is [Windows.Controls.CheckBox]) {
            [void]$focus.MoveFocus((New-Object Windows.Input.TraversalRequest $dir))
            return $true
        }
        if ($null -eq $focus -or $focus -is [Windows.Window]) {
            [void]$side.MoveFocus((New-Object Windows.Input.TraversalRequest ([Windows.Input.FocusNavigationDirection]::First)))
            return $true
        }
    }
    return $false
}

function script:Update-GuiRetry {
    # Keeps the list of failed items up to date after a run. Returns the keys that failed in this run.
    param($Job, [string]$Code, [string[]]$Failed)
    $tried = New-Object System.Collections.ArrayList
    $group = ''
    if ($Job.Key -eq 'WINGETAPPS') {
        foreach ($id in (([string]$Job.Args) -split ',')) { if ($id.Trim()) { [void]$tried.Add('WG:' + $id.Trim()) } }
    } elseif ($Job.Key -eq 'SELECTION') {
        $parts = ([string]$Job.Args) -split '\|', 2
        $group = $parts[0].Trim().ToUpper()
        if ($parts.Count -gt 1) { foreach ($k in ($parts[1] -split ',')) { if ($k.Trim()) { [void]$tried.Add($k.Trim().ToUpper()) } } }
    } elseif ($script:Catalog.Contains($Job.Key) -and (Get-ToolType $script:Catalog[$Job.Key]) -eq 'group') {
        $group = [string]$Job.Key
        foreach ($k in @($script:GuiRetry.Keys)) { if ([string]$script:GuiRetry[$k].Group -eq $group) { [void]$tried.Add([string]$k) } }
    } else { [void]$tried.Add([string]$Job.Key) }
    $failedList = New-Object System.Collections.ArrayList
    foreach ($k in @($Failed)) { if ($k) { [void]$failedList.Add([string]$k) } }
    if (-not $group -and $Code -ne '0' -and $failedList.Count -eq 0 -and $tried.Count -gt 0) { [void]$failedList.Add([string]$tried[0]) }   # a single tool whose helper stopped
    foreach ($k in $tried) { if ($failedList -notcontains $k) { $script:GuiRetry.Remove($k) } }
    foreach ($k in $failedList) {
        $label = $k
        if ($k -like 'WG:*') {
            $wid = $k.Substring(3)
            $label = $wid
            if ($script:GuiAppPins.Contains($wid)) { $label = [string]$script:GuiAppPins[$wid] }
            $script:GuiRetry[$k] = @{ Group = ''; StartKey = 'WINGETAPPS'; Args = $wid; Label = $label }
            continue
        }
        if ($script:Catalog.Contains($k)) { $label = [string]$script:Catalog[$k].Name }
        $script:GuiRetry[$k] = @{ Group = $group; Args = [string]$Job.Args; Label = $label }
    }
    return $failedList.ToArray()
}

function script:Invoke-GuiRetry {
    # Runs only the items that failed, again.
    if ($script:GuiRetry.Count -eq 0) { Add-GuiLogLine 'Info' 'Nothing failed - nothing to retry.'; return }
    $byGroup = [ordered]@{}
    $singles = New-Object System.Collections.ArrayList
    $wingetIds = New-Object System.Collections.ArrayList
    foreach ($k in @($script:GuiRetry.Keys)) {
        $e = $script:GuiRetry[$k]
        if ($e.StartKey -eq 'WINGETAPPS') { [void]$wingetIds.Add([string]$e.Args) }
        elseif ($e.Group) {
            if (-not $byGroup.Contains($e.Group)) { $byGroup[$e.Group] = New-Object System.Collections.ArrayList }
            [void]$byGroup[$e.Group].Add([string]$k)
        } else { [void]$singles.Add(@([string]$k, [string]$e.Args)) }
    }
    foreach ($g in @($byGroup.Keys)) { Start-GuiAction 'SELECTION' ('{0}|{1}' -f $g, ($byGroup[$g].ToArray() -join ',')) }
    foreach ($s in $singles) { Start-GuiAction ([string]$s[0]) ([string]$s[1]) }
    if ($wingetIds.Count -gt 0) { Start-GuiAction 'WINGETAPPS' ($wingetIds.ToArray() -join ',') }
}

function script:Invoke-GuiHomeAction {
    # A button in the "needs attention" list.
    param([string]$Tag)
    if ($Tag -eq '__RETRY') { Invoke-GuiRetry }
    elseif ($Tag -eq '__DEVMGR') { try { Start-Process 'devmgmt.msc' } catch { Add-GuiLogLine 'Warn' ('Could not open Device Manager: ' + $_.Exception.Message) } }
    else { Open-GuiFromHome $Tag }
}

function script:Invoke-GuiAlert {
    # A long job has ended: a sound, and the taskbar button turns green (all fine) or red (something failed) until the window is used.
    param([bool]$Ok, [double]$Seconds)
    if (-not $script:GuiAlerts -or $Seconds -lt 8) { return }
    try { if ($Ok) { [System.Media.SystemSounds]::Asterisk.Play() } else { [System.Media.SystemSounds]::Exclamation.Play() } } catch { }
    try {
        $w = $script:GuiWindow
        if (-not $w.IsActive -and $w.TaskbarItemInfo) {
            $w.TaskbarItemInfo.ProgressValue = 1.0
            if ($Ok) { $w.TaskbarItemInfo.ProgressState = 'Normal' } else { $w.TaskbarItemInfo.ProgressState = 'Error' }
            $script:GuiAlertPending = $true
        }
    } catch { }
}

function script:Set-GuiTileClick {
    # A tile opens its details when it is clicked.
    param($Tile, [string]$Kind)
    $Tile.Tag = $Kind
    $Tile.Cursor = [Windows.Input.Cursors]::Hand
    $Tile.Add_MouseLeftButtonUp({ param($s, $e) try { Show-GuiTileDetail $s } catch { Write-Log ('Tile details: ' + $_.Exception.Message) 'WARN' } })
}

function script:Show-GuiDetail {
    # A small themed pop-up under a tile.
    param($Target, [string]$Title, $Lines)
    $w = $script:GuiWindow
    $pop = $w.FindName('DetailPopup')
    $stack = $w.FindName('DetailStack')
    $pop.IsOpen = $false
    $stack.Children.Clear()
    $h = New-Object Windows.Controls.TextBlock
    $h.Text = $Title.ToUpper()
    $h.FontSize = 11
    $h.FontWeight = [Windows.FontWeights]::SemiBold
    $h.Margin = New-Object Windows.Thickness 0, 0, 0, 6
    $h.SetResourceReference([Windows.Controls.TextBlock]::ForegroundProperty, 'Accent')
    [void]$stack.Children.Add($h)
    foreach ($line in @($Lines)) {
        $l = New-Object Windows.Controls.TextBlock
        $l.Text = [string]$line
        $l.FontSize = 12.5
        $l.TextWrapping = 'Wrap'
        $l.Margin = New-Object Windows.Thickness 0, 0, 0, 3
        $l.SetResourceReference([Windows.Controls.TextBlock]::ForegroundProperty, 'Text')
        [void]$stack.Children.Add($l)
    }
    $pop.PlacementTarget = $Target
    $pop.IsOpen = $true
}

function script:Show-GuiTileDetail {
    param($Tile)
    $kind = [string]$Tile.Tag
    $map = $script:GuiSysMap
    $lines = New-Object System.Collections.ArrayList
    $add = { param($x) if ($x) { [void]$lines.Add([string]$x) } }
    switch ($kind) {
        'cpu' {
            foreach ($lab in @('Processor', 'Graphics', 'Motherboard', 'BIOS')) { if ($map.Contains($lab)) { & $add ('{0}: {1}' -f $lab, $map[$lab]) } }
        }
        { $_ -eq 'ram' -or $_ -eq 'RAM slots' } {
            $h = Get-GuiHealth 'H.RAM';      if ($h) { & $add ('In use now: ' + $h.Text) }
            $h = Get-GuiHealth 'H.RamInfo';  if ($h) { & $add ('Type: ' + (($h.Text -split '\|')[1])) }
            $rv = Get-GuiRamView
            if ($rv) {
                & $add $rv.Value
                & $add $rv.Line1
                if ($rv.Line2) { & $add $rv.Line2 }
                if ($rv.Max) { & $add ('The board supports up to ' + $rv.Max) }
                foreach ($m in @($rv.Detail)) { & $add ('   ' + $m) }
                if ($rv.Note) { & $add $rv.Note }
            }
        }
        'Display' {
            $dv = Get-GuiDisplayView
            if ($dv) {
                & $add ('Resolution: {0} x {1}   {2}' -f $dv.Width, $dv.Height, $dv.Kind)
                if ($dv.Monitor) { & $add ('Screen: ' + $dv.Monitor) }
                & $add ('Graphics: ' + $dv.Gpu)
                & $add ('Refresh rate now: {0} Hz  (so at most {0} frames per second are shown)' -f $dv.Hz)
                if ($dv.Rates) { & $add ('Refresh rates at this resolution: ' + ($dv.Rates -replace ',', ', ') + ' Hz') } else { & $add $dv.RateLine }
                if ($dv.AllRates -and $dv.AllRates -ne $dv.Rates) { & $add ('All rates, any resolution: ' + ($dv.AllRates -replace ',', ', ') + ' Hz') }
                if ($dv.ExtraLine) { & $add $dv.ExtraLine }
            }
            & $add 'A higher refresh rate looks smoother but needs more power from the graphics card and the battery.'
            & $add 'Change it in Settings > System > Display > Advanced display.'
        }
        { $_ -eq 'disk' -or $_ -eq 'Storage' } {
            $h = Get-GuiHealth 'H.Disks'
            if ($h) { foreach ($d in ($h.Text -split ' ;; ')) { & $add $d } }
            $h = Get-GuiHealth 'H.Disk';     if ($h) { & $add ('System drive: ' + $h.Text) }
            if ($script:GuiDiskMap -and $script:GuiDiskMap.Count -gt 1) { & $add 'Health of each drive:'; foreach ($dl in @(Get-GuiDiskLines -Short)) { & $add ('   ' + $dl) } }
            & $add 'Press D (or the menu) for the full disk health page.'
        }
        'net' {
            $m = Read-GuiMonitor
            if ($m.ContainsKey('nic')) { & $add ('Adapter: ' + $m['nic']) }
            if ($m.ContainsKey('mac')) { & $add ('MAC address: ' + $m['mac']) }
            if ($script:GuiSysMap.Contains('Network adapters')) { & $add 'All network adapters:'; foreach ($na in (([string]$script:GuiSysMap['Network adapters']) -split ' / ')) { & $add ('   ' + $na) } }
            if ($m.ContainsKey('lip')) { & $add ('Local address: ' + $m['lip']) }
            if ($m.ContainsKey('ext')) { & $add ('Public address: ' + $m['ext']) }
            $h = Get-GuiHealth 'H.Net';      if ($h) { & $add ('Internet: ' + $h.Text) }
        }
        { $_ -eq 'bat' } {
            $h = Get-GuiHealth 'H.Battery'
            if ($h) {
                $b = $h.Text -split '\|', 2
                if ($h.Pct -ge 0) { & $add ('Health: {0}% of the original capacity' -f $h.Pct) }
                if ($b[0]) { & $add ('Type: ' + $b[0]) }
                if ($b.Count -gt 1) { & $add $b[1] }
            }
            $h = Get-GuiHealth 'H.BatCycles'; if ($h) { & $add ('Charge cycles: ' + $h.Text) }
        }
        'def' {
            $st = [string]$script:GuiDefState
            if ($st -eq 'on') { & $add 'Real-time protection: ON' } elseif ($st -eq 'off') { & $add 'Real-time protection: OFF' }
            elseif ($st -eq 'other') { & $add 'Another antivirus is in charge; Windows Defender is passive.' }
            elseif ($st -eq 'none') { & $add 'Windows Defender is not available on this PC.' }
            if ($script:GuiDefTamper -eq '1') { & $add 'Tamper Protection: on (Windows will not let a script switch real-time protection off)' }
            elseif ($script:GuiDefTamper -eq '0') { & $add 'Tamper Protection: off' }
            $h = Get-GuiHealth 'C.Defender'; if ($h) { & $add ('Antivirus: ' + $h.Text) }
            & $add 'Use the switch on the tile, or the Defender cards in the Tweaks menu.'
        }
        'Windows licence' { $h = Get-GuiHealth 'H.Activation'; if ($h) { & $add $h.Text } }
        'Winget'          { $h = Get-GuiHealth 'H.Winget';     if ($h) { & $add $h.Text } }
        'Restart' {
            $h = Get-GuiHealth 'H.Reboot'; if ($h) { & $add $h.Text }
            $h = Get-GuiHealth 'H.Uptime'; if ($h) { & $add ('Up for ' + $h.Text) }
        }
        'Drivers' {
            $h = Get-GuiHealth 'H.Drivers'
            if ($h -and $h.Pct -eq 0) { & $add 'Every device has a working driver.' }
            elseif ($h) {
                & $add ('{0} device(s) without a working driver:' -f $h.Pct)
                foreach ($d in ($h.Text -split ' ;; ')) { & $add ('   ' + $d) }
                & $add 'Run Windows Update first, then the maker''s driver for what is left (the VEN / DEV numbers identify the chip).'
            }
        }
        'Drive slots' {
            $h = Get-GuiHealth 'H.Ports'
            if ($h) {
                $pp = $h.Text -split '\|'
                if ([int]$pp[0] -gt 0) { & $add ('SATA ports (BIOS list): {0}, in use {1}, empty {2}' -f $pp[0], $pp[1], ([int]$pp[0] - [int]$pp[1])) } else { & $add ('SATA drives in use: {0}   (the BIOS does not list the ports)' -f $pp[1]) }
                if ([int]$pp[2] -gt 0) { & $add ('M.2 slots (BIOS list): {0}, in use {1}, free {2}' -f $pp[2], $pp[4], $pp[3]) } else { & $add 'M.2 slots: not listed by this BIOS' }
                if ([int]$pp[5] -gt 0) { & $add ('PCIe slots (BIOS list): {0}, free {1}' -f $pp[5], $pp[6]) }
                & $add 'Windows cannot see an empty SATA or M.2 socket by itself - check the board manual to be sure.'
            }
        }
    }
    if ($lines.Count -eq 0) { & $add 'No details yet - they appear when the PC check has finished (press Refresh).' }
    $title = $kind
    if ($kind -eq 'cpu') { $title = 'Processor' } elseif ($kind -eq 'ram') { $title = 'Memory' } elseif ($kind -eq 'disk') { $title = 'Disks' } elseif ($kind -eq 'net') { $title = 'Network' } elseif ($kind -eq 'bat') { $title = 'Battery' } elseif ($kind -eq 'def') { $title = 'Defender' }
    Show-GuiDetail $Tile $title $lines.ToArray()
}

function script:Get-GuiChecklistItems {
    # The checklist, as @(label, state, text) rows. state 1 = fine, 0 = look at it, 2 = information, -1 = not known (yet).
    $items = New-Object System.Collections.ArrayList
    $fromRow = {
        param($Label, $Row, $Wait)
        $r = Get-GuiHealth $Row
        if ($r) { [void]$items.Add(@($Label, [int]$r.Pct, [string]$r.Text)) }
        else { [void]$items.Add(@($Label, -1, $Wait)) }
    }
    $h = Get-GuiHealth 'H.Activation'
    if ($h) { if ($h.Pct -eq 1) { [void]$items.Add(@('Windows licence', 1, ('Activated  (' + $h.Text + ')'))) } else { [void]$items.Add(@('Windows licence', 0, 'Not activated')) } }
    else { [void]$items.Add(@('Windows licence', -1, 'checking ...')) }
    & $fromRow 'Windows updates' 'C.Updates' 'checking ...'
    $h = Get-GuiHealth 'H.Reboot'
    if ($h) { if ($h.Pct -eq 1) { [void]$items.Add(@('Restart', 0, 'A restart is waiting')) } else { [void]$items.Add(@('Restart', 1, 'Nothing waiting')) } }
    $h = Get-GuiHealth 'H.Drivers'
    if ($h) {
        if ($h.Pct -eq 0) { [void]$items.Add(@('Drivers', 1, 'Every device has a working driver')) }
        else { [void]$items.Add(@('Drivers', 0, ('{0} device(s) without a driver: {1}' -f $h.Pct, ($h.Text -replace ' ;; ', ', ')))) }
    } else { [void]$items.Add(@('Drivers', -1, 'checking ...')) }
    & $fromRow 'Antivirus' 'C.Defender' 'checking ...'
    & $fromRow 'BitLocker' 'C.BitLocker' 'checking ...'
    $h = Get-GuiHealth 'H.Net';     if ($h) { if ($h.Pct -ge 0) { [void]$items.Add(@('Internet', 1, $h.Text)) } else { [void]$items.Add(@('Internet', 0, $h.Text)) } }
    $bs = Get-GuiBuildStatus
    if ($bs) { [void]$items.Add(@('Windows build', [int]$bs.Level, $bs.Detail)) }
    $h = Get-GuiHealth 'H.Winget';  if ($h) { if ($h.Pct -eq 1) { [void]$items.Add(@('Winget', 1, $h.Text)) } else { [void]$items.Add(@('Winget', 0, $h.Text)) } }
    $h = Get-GuiHealth 'H.Disk';    if ($h) { if ($h.Pct -lt 90) { [void]$items.Add(@('System drive space', 1, $h.Text)) } else { [void]$items.Add(@('System drive space', 0, ('Almost full: ' + $h.Text))) } }
    $h = Get-GuiHealth 'H.Battery'
    if ($h -and $h.Pct -ge 0) {
        $txt = ('{0}% of the original capacity' -f $h.Pct)
        $hc = Get-GuiHealth 'H.BatCycles'
        if ($hc -and $hc.Pct -gt 0) { $txt += ('   ({0} charge cycles)' -f $hc.Pct) }
        if ($h.Pct -ge 60) { [void]$items.Add(@('Battery health', 1, $txt)) } else { [void]$items.Add(@('Battery health', 0, $txt)) }
    }
    & $fromRow 'Power plan' 'C.Power' 'checking ...'
    & $fromRow 'Time zone' 'C.Time' 'checking ...'
    & $fromRow 'Default browser' 'C.Browser' 'checking ...'
    & $fromRow 'PC name' 'C.Name' 'checking ...'
    return $items.ToArray()
}

function script:Start-GuiDisplayModes {
    # Reads which refresh rates the screen offers (a small background helper; Home never waits for it).
    for ($i = 0; $i -lt $script:GuiJobs.Count; $i++) { if ($script:GuiJobs[$i].Key -eq 'DISPLAY') { return } }
    $file = Join-Path $script:WorkDir 'display.txt'
    Remove-Item -LiteralPath $file -Force -ErrorAction SilentlyContinue
    Start-GuiAction 'DISPLAY' $file -Silent -JsonPath $file
}

function script:Start-GuiChecklist {
    # Starts (or restarts) the helper that reads the checklist items. It writes the file after every item.
    foreach ($k in @($script:GuiSysMap.Keys)) { if (([string]$k).StartsWith('C.')) { $script:GuiSysMap.Remove($k) } }
    $running = $false
    for ($i = 0; $i -lt $script:GuiJobs.Count; $i++) { if ($script:GuiJobs[$i].Key -eq 'CHECKLIST') { $running = $true } }
    if ($running) { return }
    $file = Join-Path $script:WorkDir 'checklist.txt'
    Remove-Item -LiteralPath $file -Force -ErrorAction SilentlyContinue
    Start-GuiAction 'CHECKLIST' $file -Silent -JsonPath $file
}

function script:Show-GuiChecklist {
    param([switch]$Redraw, [switch]$Fresh)
    $w = $script:GuiWindow
    $page = $w.FindName('Page')
    if (-not $Redraw) {
        if ($script:GuiHome) { $script:GuiStack.Push('__HOME') } elseif (-not $script:GuiChecklistOn) { $script:GuiStack.Push($script:GuiMenuKey) }
        Start-GuiChecklist
    } elseif ($Fresh) { Start-GuiChecklist }
    $script:GuiHome = $false
    Stop-GuiMonitor
    $script:GuiAppsOn = $false
    $script:GuiLapOn = $false
    $script:GuiChecklistOn = $true
    $script:GuiPageKeys = New-Object Collections.Generic.List[string]
    $script:GuiMenuKey = ''
    $page.Children.Clear()
    Set-GuiPageTitle 'Post-setup checklist' 'checklist'
    $w.FindName('BackBtn').Visibility = 'Visible'

    $items = @(Get-GuiChecklistItems)
    $waiting = (-not $script:GuiSysMap.Contains('C.Done'))
    $intro = New-Object Windows.Controls.TextBlock
    if ($waiting) { $intro.Text = 'Reading the checks - the list fills in as the answers arrive (Windows Update is the slow one).' }
    else { $intro.Text = 'All checks have been read. A ! marks something worth a look.' }
    $intro.FontSize = 12.5
    $intro.TextWrapping = 'Wrap'
    $intro.Margin = New-Object Windows.Thickness 0, 2, 0, 8
    $intro.SetResourceReference([Windows.Controls.TextBlock]::ForegroundProperty, 'Dim')
    [void]$page.Children.Add($intro)

    $bar = New-Object Windows.Controls.WrapPanel
    $bar.Margin = New-Object Windows.Thickness 0, 0, 0, 8
    $newBtn = {
        param($text)
        $b = New-Object Windows.Controls.Button
        $b.Style = $script:GuiWindow.FindResource('NavBtn')
        $b.Content = $text
        $b.Padding = New-Object Windows.Thickness 14, 6, 14, 6
        $b.Margin = New-Object Windows.Thickness 0, 0, 8, 6
        $b
    }
    $again = & $newBtn 'Check again'
    $again.Add_Click({ Show-GuiChecklist -Redraw -Fresh })
    $wu = & $newBtn 'Open Windows Update'
    $wu.Add_Click({ try { Start-Process 'ms-settings:windowsupdate' } catch { Add-GuiLogLine 'Warn' ('Could not open Windows Update: ' + $_.Exception.Message) } })
    $dm = & $newBtn 'Open Device Manager'
    $dm.Add_Click({ try { Start-Process 'devmgmt.msc' } catch { Add-GuiLogLine 'Warn' ('Could not open Device Manager: ' + $_.Exception.Message) } })
    $cp = & $newBtn 'Copy checklist'
    $cp.Add_Click({ param($sender, $e) $txt = ((@(Get-GuiChecklistItems) | ForEach-Object { '{0,-20} {1}' -f $_[0], $_[2] }) -join "`r`n"); if (Set-GuiClipboard $txt) { Show-GuiCopied $sender 'Copy checklist' } })
    foreach ($b in @($again, $wu, $dm, $cp)) { [void]$bar.Children.Add($b) }
    [void]$page.Children.Add($bar)

    foreach ($it in $items) {
        $state = [int]$it[1]
        $mark = '[..]'; $role = 'Dim'
        if ($state -eq 1) { $mark = '[OK]'; $role = 'Good' } elseif ($state -eq 0) { $mark = '[ ! ]'; $role = 'Warn' } elseif ($state -eq 2) { $mark = '[ i ]'; $role = 'Dim' }
        $row = New-Object Windows.Controls.Border
        $row.CornerRadius = New-Object Windows.CornerRadius 10
        $row.Padding = New-Object Windows.Thickness 12, 8, 12, 8
        $row.Margin = New-Object Windows.Thickness 0, 0, 0, 5
        $row.SetResourceReference([Windows.Controls.Border]::BackgroundProperty, 'Card')
        $dock = New-Object Windows.Controls.DockPanel
        $m = New-Object Windows.Controls.TextBlock
        $m.Text = $mark
        $m.Width = 44
        $m.FontFamily = New-Object Windows.Media.FontFamily 'Consolas'
        $m.FontWeight = [Windows.FontWeights]::Bold
        $m.VerticalAlignment = 'Top'
        $m.SetResourceReference([Windows.Controls.TextBlock]::ForegroundProperty, $role)
        [Windows.Controls.DockPanel]::SetDock($m, 'Left')
        [void]$dock.Children.Add($m)
        $nm = New-Object Windows.Controls.TextBlock
        $nm.Text = [string]$it[0]
        $nm.Width = 150
        $nm.FontWeight = [Windows.FontWeights]::SemiBold
        $nm.VerticalAlignment = 'Top'
        $nm.SetResourceReference([Windows.Controls.TextBlock]::ForegroundProperty, 'Text')
        [Windows.Controls.DockPanel]::SetDock($nm, 'Left')
        [void]$dock.Children.Add($nm)
        $tx = New-Object Windows.Controls.TextBlock
        $tx.Text = (([string]$it[2]) -replace ' ;; ', ',  ')
        $tx.TextWrapping = 'Wrap'
        $tx.SetResourceReference([Windows.Controls.TextBlock]::ForegroundProperty, $role)
        if ($state -eq 1 -or $state -eq 2) { $tx.SetResourceReference([Windows.Controls.TextBlock]::ForegroundProperty, 'Text') }
        [void]$dock.Children.Add($tx)
        $row.Child = $dock
        [void]$page.Children.Add($row)
    }
}

function script:New-GuiToneWav {
    # A short 440 Hz tone, in the left speaker, the right speaker, or both (a small stereo WAV made in memory).
    param([string]$Channel)
    $rate = 22050
    $n = [int]($rate * 0.9)
    $data = New-Object 'byte[]' ($n * 4)
    for ($i = 0; $i -lt $n; $i++) {
        $env = 1.0
        if ($i -lt 1500) { $env = $i / 1500.0 } elseif ($i -gt ($n - 1500)) { $env = ($n - $i) / 1500.0 }
        $s = [int](14000 * $env * [Math]::Sin(2 * [Math]::PI * 440 * $i / $rate))
        $l = 0; $r = 0
        if ($Channel -ne 'Right') { $l = $s }
        if ($Channel -ne 'Left') { $r = $s }
        $o = $i * 4
        $data[$o] = $l -band 0xFF
        $data[$o + 1] = ($l -shr 8) -band 0xFF
        $data[$o + 2] = $r -band 0xFF
        $data[$o + 3] = ($r -shr 8) -band 0xFF
    }
    $ms = New-Object IO.MemoryStream
    $bw = New-Object IO.BinaryWriter $ms
    $bw.Write([Text.Encoding]::ASCII.GetBytes('RIFF'))
    $bw.Write([int](36 + $data.Length))
    $bw.Write([Text.Encoding]::ASCII.GetBytes('WAVE'))
    $bw.Write([Text.Encoding]::ASCII.GetBytes('fmt '))
    $bw.Write([int]16)
    $bw.Write([int16]1)
    $bw.Write([int16]2)
    $bw.Write([int]$rate)
    $bw.Write([int]($rate * 4))
    $bw.Write([int16]4)
    $bw.Write([int16]16)
    $bw.Write([Text.Encoding]::ASCII.GetBytes('data'))
    $bw.Write([int]$data.Length)
    $bw.Write($data)
    $bw.Flush()
    return $ms.ToArray()
}

function script:Start-GuiTone {
    param([string]$Channel)
    try {
        if (-not $script:GuiToneCache.Contains($Channel)) { $script:GuiToneCache[$Channel] = New-GuiToneWav $Channel }
        $stream = New-Object IO.MemoryStream -ArgumentList (, [byte[]]$script:GuiToneCache[$Channel])
        $script:GuiPlayer = New-Object System.Media.SoundPlayer $stream
        $script:GuiPlayer.Play()
    } catch { Add-GuiLogLine 'Warn' ('Could not play the test tone: ' + $_.Exception.Message) }
}

function script:Set-GuiLapVerdict {
    param([string]$Key, [string]$Verdict)
    if ([string]$script:GuiLapVerdict[$Key] -eq $Verdict) { $script:GuiLapVerdict.Remove($Key) } else { $script:GuiLapVerdict[$Key] = $Verdict }
    if ($script:GuiLapOn) { Show-GuiLaptop -Redraw }
}

function script:Show-GuiScreenTest {
    # Full-screen colours to spot dead pixels, stuck pixels, patches and backlight bleed. Click / Space / arrows = next colour, Esc = close.
    $win = New-Object Windows.Window
    $win.WindowStyle = 'None'
    $win.WindowState = 'Maximized'
    $win.Topmost = $true
    $win.ResizeMode = 'NoResize'
    $colors = @('#000000', '#FFFFFF', '#FF0000', '#00FF00', '#0000FF', '#808080')
    $state = @{ Index = 0 }
    $win.Background = New-Object Windows.Media.SolidColorBrush ([Windows.Media.Color][Windows.Media.ColorConverter]::ConvertFromString($colors[0]))
    $hint = New-Object Windows.Controls.TextBlock
    $hint.Text = 'Click or Space = next colour    Esc = close'
    $hint.FontSize = 16
    $hint.Margin = New-Object Windows.Thickness 20
    $hint.HorizontalAlignment = 'Left'
    $hint.VerticalAlignment = 'Top'
    $hint.Foreground = [Windows.Media.Brushes]::Gray
    $win.Content = $hint
    $next = {
        $state.Index = ($state.Index + 1) % $colors.Count
        $win.Background = New-Object Windows.Media.SolidColorBrush ([Windows.Media.Color][Windows.Media.ColorConverter]::ConvertFromString($colors[$state.Index]))
        $hint.Visibility = 'Collapsed'
    }.GetNewClosure()
    $win.Add_MouseLeftButtonDown($next)
    $win.Add_KeyDown({
        param($s, $e)
        if ($e.Key -eq 'Escape') { $s.Close() }
        elseif ($e.Key -eq 'Space' -or $e.Key -eq 'Right' -or $e.Key -eq 'Down' -or $e.Key -eq 'Return') { & $next }
    }.GetNewClosure())
    [void]$win.ShowDialog()
}

function script:Show-GuiKeyboardTest {
    # Every key pressed turns green. Smarter bits: click a key to say "this laptop has no such key", one switch for a missing numpad, a big readout of the last key,
    # the keys held together (ghosting), and a warning for a key that "chatters" (registers twice for one press).
    $w = $script:GuiWindow
    $win = New-Object Windows.Window
    $win.Title = 'Keyboard test'
    $win.Owner = $w
    $win.WindowStartupLocation = 'CenterOwner'
    $win.Width = 1010
    $win.Height = 610
    $win.ResizeMode = 'NoResize'
    $win.Background = $w.FindResource('Bg')
    $unit = 42
    $layout = @(
        @('Escape:Esc:1.3', 'F1:F1:1', 'F2:F2:1', 'F3:F3:1', 'F4:F4:1', 'F5:F5:1', 'F6:F6:1', 'F7:F7:1', 'F8:F8:1', 'F9:F9:1', 'F10:F10:1', 'F11:F11:1', 'F12:F12:1', 'Snapshot:PrtSc:1.2', 'Insert:Ins:1', 'Delete:Del:1', 'Home:Home:1', 'End:End:1', 'PageUp:PgUp:1', 'Next:PgDn:1'),
        @('Oem3:`:1', 'D1:1:1', 'D2:2:1', 'D3:3:1', 'D4:4:1', 'D5:5:1', 'D6:6:1', 'D7:7:1', 'D8:8:1', 'D9:9:1', 'D0:0:1', 'OemMinus:-:1', 'OemPlus:=:1', 'Back:Bksp:2'),
        @('Tab:Tab:1.5', 'Q:Q:1', 'W:W:1', 'E:E:1', 'R:R:1', 'T:T:1', 'Y:Y:1', 'U:U:1', 'I:I:1', 'O:O:1', 'P:P:1', 'OemOpenBrackets:[:1', 'Oem6:]:1', 'Oem5:\:1.5'),
        @('Capital:Caps:1.8', 'A:A:1', 'S:S:1', 'D:D:1', 'F:F:1', 'G:G:1', 'H:H:1', 'J:J:1', 'K:K:1', 'L:L:1', 'Oem1:;:1', 'Oem7:'':1', 'Return:Enter:2.2'),
        @('LeftShift:Shift:2.3', 'Z:Z:1', 'X:X:1', 'C:C:1', 'V:V:1', 'B:B:1', 'N:N:1', 'M:M:1', 'OemComma:,:1', 'OemPeriod:.:1', 'OemQuestion:/:1', 'RightShift:Shift:2.7'),
        @('LeftCtrl:Ctrl:1.3', 'LWin:Win:1.1', 'LeftAlt:Alt:1.2', 'Space:Space:5.6', 'RightAlt:Alt:1.2', 'Apps:Menu:1.1', 'RightCtrl:Ctrl:1.3', 'Left:<:1', 'Up:^:1', 'Down:v:1', 'Right:>:1')
    )
    $numpad = @(
        @('NumLock:Num:1', 'Divide:/:1', 'Multiply:*:1', 'Subtract:-:1'),
        @('NumPad7:7:1', 'NumPad8:8:1', 'NumPad9:9:1', 'Add:+:1'),
        @('NumPad4:4:1', 'NumPad5:5:1', 'NumPad6:6:1'),
        @('NumPad1:1:1', 'NumPad2:2:1', 'NumPad3:3:1'),
        @('NumPad0:0:2', 'Decimal:.:1')
    )
    $canvas = New-Object Windows.Controls.Canvas
    $canvas.Width = 990
    $canvas.Height = 272
    $canvas.Margin = New-Object Windows.Thickness 8, 8, 0, 0
    $tiles = @{}
    $names = @{}
    $numCodes = New-Object System.Collections.ArrayList
    $cardBrush = $w.FindResource('Card')
    $textBrush = $w.FindResource('Text')
    $dimBrush = $w.FindResource('Dim')
    $green = $w.FindResource('Good')
    $amber = $w.FindResource('Warn')
    $bgBrush = $w.FindResource('Bg')
    $accent = $w.FindResource('Accent')
    $state = @{ Done = 0; Total = 0; MaxHeld = 0; Last = '-'; Numpad = $true }
    $held = New-Object System.Collections.ArrayList
    $downAt = @{}
    $upAt = @{}
    $chatter = New-Object System.Collections.ArrayList
    $isNum = $false
    $addKey = {
        param($Spec, $X, $Row)
        $f = $Spec -split ':', 3
        $code = [int][Windows.Input.Key]$f[0]
        $wd = [double]$f[2]
        $b = New-Object Windows.Controls.Border
        $b.Width = $wd * $unit - 4
        $b.Height = $unit - 4
        $b.CornerRadius = New-Object Windows.CornerRadius 6
        $b.Background = $cardBrush
        $b.Cursor = [Windows.Input.Cursors]::Hand
        $b.ToolTip = 'Click to say this key does not exist on this keyboard (click again to undo)'
        $b.Tag = ''
        $tb = New-Object Windows.Controls.TextBlock
        $tb.Text = $f[1]
        $tb.FontSize = 12
        $tb.HorizontalAlignment = 'Center'
        $tb.VerticalAlignment = 'Center'
        $tb.Foreground = $textBrush
        $b.Child = $tb
        [Windows.Controls.Canvas]::SetLeft($b, $X * $unit)
        [Windows.Controls.Canvas]::SetTop($b, $Row * $unit)
        [void]$canvas.Children.Add($b)
        $tiles[$code] = $b
        $names[$code] = $f[1]
        if ($isNum) { [void]$numCodes.Add($code) }
        $X + $wd
    }
    for ($r = 0; $r -lt $layout.Count; $r++) {
        $x = 0.0
        $rowTop = $r
        if ($r -gt 0) { $rowTop = $r + 0.4 }
        foreach ($spec in $layout[$r]) {
            if ($r -eq 0 -and $spec -like 'Snapshot*') { $x += 0.3 }
            if ($r -eq 5 -and $spec -like 'Left:*') { $x += 0.2 }
            $x = & $addKey $spec $x $rowTop
        }
    }
    $isNum = $true
    for ($r = 0; $r -lt $numpad.Count; $r++) {
        $x = 18.2
        foreach ($spec in $numpad[$r]) { $x = & $addKey $spec $x ($r + 1.4) }
    }
    $state.Total = $tiles.Count

    $big = New-Object Windows.Controls.TextBlock
    $big.FontSize = 30
    $big.FontWeight = [Windows.FontWeights]::Bold
    $big.Foreground = $accent
    $big.Text = 'Press a key'
    $heldTx = New-Object Windows.Controls.TextBlock
    $heldTx.FontSize = 13
    $heldTx.Foreground = $textBrush
    $heldTx.Margin = New-Object Windows.Thickness 0, 2, 0, 0
    $bar = New-Object Windows.Controls.ProgressBar
    $bar.Height = 8
    $bar.Minimum = 0
    $bar.Maximum = 100
    $bar.Margin = New-Object Windows.Thickness 0, 8, 0, 4
    $bar.BorderThickness = New-Object Windows.Thickness 0
    $bar.Foreground = $green
    $bar.Background = $cardBrush
    $info = New-Object Windows.Controls.TextBlock
    $info.FontSize = 13
    $info.TextWrapping = 'Wrap'
    $info.Foreground = $textBrush
    $warnTx = New-Object Windows.Controls.TextBlock
    $warnTx.FontSize = 12.5
    $warnTx.TextWrapping = 'Wrap'
    $warnTx.Foreground = $amber
    $note = New-Object Windows.Controls.TextBlock
    $note.FontSize = 11.5
    $note.TextWrapping = 'Wrap'
    $note.Foreground = $dimBrush
    $note.Margin = New-Object Windows.Thickness 0, 4, 0, 0
    $note.Text = 'Press every key. Keys the keyboard does not have: click them to cross them out (or use the numpad switch). Fn cannot be seen by Windows. The Windows key may open Start - press Esc to carry on.'

    $ui = @{ Ok = $null }
    $refresh = {
        $missing = New-Object System.Collections.ArrayList
        $total = 0
        foreach ($k in @($tiles.Keys)) {
            $tag = [string]$tiles[$k].Tag
            if ($tag -eq 'skip') { continue }
            $total++
            if ($tag -ne 'x' -and $tag -ne 'chat') { [void]$missing.Add([string]$names[$k]) }
        }
        $done = $total - $missing.Count
        $state.Done = $done
        $state.Total = $total
        if ($total -gt 0) { $bar.Value = 100.0 * $done / $total } else { $bar.Value = 0 }
        if ($missing.Count -eq 0) {
            $info.Text = ('All {0} keys work.' -f $total)
            $info.Foreground = $green
            if ($ui.Ok) { $ui.Ok.Background = $green; $ui.Ok.Foreground = $bgBrush }
        } else {
            $shown = ($missing.ToArray() | Select-Object -First 24) -join '  '
            $info.Text = ('{0} of {1} keys pressed.   Still to press: {2}' -f $done, $total, $shown)
            $info.Foreground = $textBrush
        }
        if ($chatter.Count -gt 0) { $warnTx.Text = ('Warning - these keys registered twice for one press (worn or dirty): ' + (($chatter.ToArray()) -join ' ')) } else { $warnTx.Text = '' }
        $heldTx.Text = ('Held together now: {0}      Most at once so far: {1}' -f ($(if ($held.Count -gt 0) { $held.ToArray() -join ' + ' } else { '-' })), $state.MaxHeld)
    }.GetNewClosure()

    foreach ($code in @($tiles.Keys)) {
        $tiles[$code].Add_MouseLeftButtonDown({
            param($s, $e)
            if ([string]$s.Tag -eq 'skip') { $s.Tag = ''; $s.Opacity = 1.0; $s.Child.TextDecorations = $null }
            elseif ([string]$s.Tag -eq '') { $s.Tag = 'skip'; $s.Opacity = 0.35; $s.Child.TextDecorations = [Windows.TextDecorations]::Strikethrough }
            & $refresh
        }.GetNewClosure())
    }

    $onDown = {
        param($s, $e)
        $k = $e.Key
        if ($k -eq [Windows.Input.Key]::System) { $k = $e.SystemKey }
        if ($k -eq [Windows.Input.Key]::ImeProcessed) { $k = $e.ImeProcessedKey }
        $e.Handled = $true
        $code = [int]$k
        if (-not $tiles.ContainsKey($code)) { $big.Text = $k.ToString(); return }
        if ($e.IsRepeat) { return }                                           # holding a key down is not a second press
        $now = [Environment]::TickCount
        $label = [string]$names[$code]
        $big.Text = $label
        if ($held -notcontains $label) { [void]$held.Add($label) }
        if ($held.Count -gt $state.MaxHeld) { $state.MaxHeld = $held.Count }
        $tile = $tiles[$code]
        if ($upAt.ContainsKey($code) -and ($now - [int]$upAt[$code]) -lt 35 -and [string]$tile.Tag -ne 'skip') {       # a second "press" within 35 ms of the release: contact bounce
            if ($chatter -notcontains $label) { [void]$chatter.Add($label) }
            $tile.Tag = 'chat'
            $tile.Background = $amber
            $tile.Child.Foreground = $bgBrush
        } elseif ([string]$tile.Tag -eq '' ) {
            $tile.Tag = 'x'
            $tile.Background = $green
            $tile.Child.Foreground = $bgBrush
        } elseif ([string]$tile.Tag -eq 'skip') {
            $tile.Tag = 'x'; $tile.Opacity = 1.0; $tile.Child.TextDecorations = $null
            $tile.Background = $green
            $tile.Child.Foreground = $bgBrush
        }
        & $refresh
    }.GetNewClosure()
    $onUp = {
        param($s, $e)
        $k = $e.Key
        if ($k -eq [Windows.Input.Key]::System) { $k = $e.SystemKey }
        $e.Handled = $true
        $code = [int]$k
        if (-not $tiles.ContainsKey($code)) { return }
        $label = [string]$names[$code]
        $upAt[$code] = [Environment]::TickCount
        [void]$held.Remove($label)
        if ($code -eq [int][Windows.Input.Key]::Snapshot -and [string]$tiles[$code].Tag -eq '') {        # Print Screen only reports on release
            $tiles[$code].Tag = 'x'
            $tiles[$code].Background = $green
            $tiles[$code].Child.Foreground = $bgBrush
        }
        & $refresh
    }.GetNewClosure()
    $win.Add_PreviewKeyDown($onDown)
    $win.Add_PreviewKeyUp($onUp)

    $mkBtn = {
        param($text)
        $b = New-Object Windows.Controls.Button
        $b.Style = $w.FindResource('NavBtn')
        $b.Content = $text
        $b.Padding = New-Object Windows.Thickness 14, 7, 14, 7
        $b.Margin = New-Object Windows.Thickness 0, 0, 8, 0
        $b.Focusable = $false                                              # keys must reach the test, not press this button
        $b
    }
    $okBtn = & $mkBtn 'All keys work'
    $ui.Ok = $okBtn
    $badBtn = & $mkBtn 'Some keys fail'
    $numBtn = & $mkBtn 'This keyboard has no numpad'
    $resetBtn = & $mkBtn 'Start over'
    $closeBtn = & $mkBtn 'Close'
    $numBtn.Add_Click({
        param($s, $e)
        $state.Numpad = -not $state.Numpad
        foreach ($code in @($numCodes.ToArray())) {
            $tile = $tiles[$code]
            if (-not $state.Numpad) { if ([string]$tile.Tag -ne 'x') { $tile.Tag = 'skip'; $tile.Opacity = 0.35; $tile.Child.TextDecorations = [Windows.TextDecorations]::Strikethrough } }
            else { if ([string]$tile.Tag -eq 'skip') { $tile.Tag = ''; $tile.Opacity = 1.0; $tile.Child.TextDecorations = $null } }
        }
        if ($state.Numpad) { $s.Content = 'This keyboard has no numpad' } else { $s.Content = 'Numpad: not on this keyboard (click to undo)' }
        & $refresh
    }.GetNewClosure())
    $resetBtn.Add_Click({
        foreach ($code in @($tiles.Keys)) {
            $tile = $tiles[$code]
            $tile.Tag = ''; $tile.Opacity = 1.0; $tile.Background = $cardBrush; $tile.Child.Foreground = $textBrush; $tile.Child.TextDecorations = $null
        }
        $chatter.Clear(); $held.Clear(); $state.MaxHeld = 0; $state.Numpad = $true
        $numBtn.Content = 'This keyboard has no numpad'
        $okBtn.Background = $w.FindResource('Card'); $okBtn.Foreground = $textBrush
        $big.Text = 'Press a key'
        & $refresh
    }.GetNewClosure())
    $okBtn.Add_Click({
        $note2 = ('{0} of {1} keys pressed, most at once: {2}' -f $state.Done, $state.Total, $state.MaxHeld)
        if ($chatter.Count -gt 0) { $note2 += ('. Keys that registered twice: ' + ($chatter.ToArray() -join ' ')) }
        $script:GuiLapNote['keyboard'] = $note2
        $script:GuiLapVerdict['keyboard'] = 'pass'
        $win.Close()
    }.GetNewClosure())
    $badBtn.Add_Click({
        $missing = New-Object System.Collections.ArrayList
        foreach ($k in @($tiles.Keys)) { $tag = [string]$tiles[$k].Tag; if ($tag -ne 'x' -and $tag -ne 'skip' -and $tag -ne 'chat') { [void]$missing.Add([string]$names[$k]) } }
        $note2 = ('{0} of {1} keys pressed. Not working: {2}' -f $state.Done, $state.Total, (($missing.ToArray() | Select-Object -First 25) -join ' '))
        if ($chatter.Count -gt 0) { $note2 += ('. Registered twice: ' + ($chatter.ToArray() -join ' ')) }
        $script:GuiLapNote['keyboard'] = $note2
        $script:GuiLapVerdict['keyboard'] = 'fail'
        $win.Close()
    }.GetNewClosure())
    $closeBtn.Add_Click({ $win.Close() }.GetNewClosure())

    $buttons = New-Object Windows.Controls.StackPanel
    $buttons.Orientation = 'Horizontal'
    $buttons.Margin = New-Object Windows.Thickness 0, 8, 0, 0
    foreach ($b in @($okBtn, $badBtn, $numBtn, $resetBtn, $closeBtn)) { [void]$buttons.Children.Add($b) }
    $panel = New-Object Windows.Controls.StackPanel
    $panel.Margin = New-Object Windows.Thickness 14, 10, 14, 10
    foreach ($c in @($big, $heldTx, $bar, $info, $warnTx, $canvas, $buttons, $note)) { [void]$panel.Children.Add($c) }
    $win.Content = $panel
    & $refresh
    [void]$win.ShowDialog()
    if ($script:GuiLapOn) { Show-GuiLaptop -Redraw }
}

function script:Start-GuiLaptopChecks {
    foreach ($k in @($script:GuiSysMap.Keys)) { if (([string]$k).StartsWith('L.')) { $script:GuiSysMap.Remove($k) } }
    for ($i = 0; $i -lt $script:GuiJobs.Count; $i++) { if ($script:GuiJobs[$i].Key -eq 'LAPTEST') { return } }
    $file = Join-Path $script:WorkDir 'laptop.txt'
    Remove-Item -LiteralPath $file -Force -ErrorAction SilentlyContinue
    Start-GuiAction 'LAPTEST' $file -Silent -JsonPath $file
}

function script:Get-GuiIconPath {
    # Icons: Material Design Icons (Pictogrammers, Apache-2.0), 24x24 outlines. See THIRD-PARTY-NOTICES.md.
    param([string]$Key)
    if (-not $script:GuiIconPaths) {
        $script:GuiIconPaths = @{
            'home' = 'M10,20V14H14V20H19V12H22L12,3L2,12H5V20H10Z'
            'apps' = 'M21,16.5C21,16.88 20.79,17.21 20.47,17.38L12.57,21.82C12.41,21.94 12.21,22 12,22C11.79,22 11.59,21.94 11.43,21.82L3.53,17.38C3.21,17.21 3,16.88 3,16.5V7.5C3,7.12 3.21,6.79 3.53,6.62L11.43,2.18C11.59,2.06 11.79,2 12,2C12.21,2 12.41,2.06 12.57,2.18L20.47,6.62C20.79,6.79 21,7.12 21,7.5V16.5M12,4.15L10.11,5.22L16,8.61L17.96,7.5L12,4.15M6.04,7.5L12,10.85L13.96,9.75L8.08,6.35L6.04,7.5M5,15.91L11,19.29V12.58L5,9.21V15.91M19,15.91V9.21L13,12.58V19.29L19,15.91Z'
            'check' = 'M12 2C6.5 2 2 6.5 2 12S6.5 22 12 22 22 17.5 22 12 17.5 2 12 2M10 17L5 12L6.41 10.59L10 14.17L17.59 6.58L19 8L10 17Z'
            'checklist' = 'M10,17L6,13L7.41,11.59L10,14.17L16.59,7.58L18,9M12,3A1,1 0 0,1 13,4A1,1 0 0,1 12,5A1,1 0 0,1 11,4A1,1 0 0,1 12,3M19,3H14.82C14.4,1.84 13.3,1 12,1C10.7,1 9.6,1.84 9.18,3H5A2,2 0 0,0 3,5V19A2,2 0 0,0 5,21H19A2,2 0 0,0 21,19V5A2,2 0 0,0 19,3Z'
            'report' = 'M17,9H7V7H17M17,13H7V11H17M14,17H7V15H14M12,3A1,1 0 0,1 13,4A1,1 0 0,1 12,5A1,1 0 0,1 11,4A1,1 0 0,1 12,3M19,3H14.82C14.4,1.84 13.3,1 12,1C10.7,1 9.6,1.84 9.18,3H5A2,2 0 0,0 3,5V19A2,2 0 0,0 5,21H19A2,2 0 0,0 21,19V5A2,2 0 0,0 19,3Z'
            'save' = 'M15,9H5V5H15M12,19A3,3 0 0,1 9,16A3,3 0 0,1 12,13A3,3 0 0,1 15,16A3,3 0 0,1 12,19M17,3H5C3.89,3 3,3.9 3,5V19A2,2 0 0,0 5,21H19A2,2 0 0,0 21,19V7L17,3Z'
            'key' = 'M22,18V22H18V19H15V16H12L9.74,13.74C9.19,13.91 8.61,14 8,14A6,6 0 0,1 2,8A6,6 0 0,1 8,2A6,6 0 0,1 14,8C14,8.61 13.91,9.19 13.74,9.74L22,18M7,5A2,2 0 0,0 5,7A2,2 0 0,0 7,9A2,2 0 0,0 9,7A2,2 0 0,0 7,5Z'
            'driver' = 'M20.5,11H19V7C19,5.89 18.1,5 17,5H13V3.5A2.5,2.5 0 0,0 10.5,1A2.5,2.5 0 0,0 8,3.5V5H4A2,2 0 0,0 2,7V10.8H3.5C5,10.8 6.2,12 6.2,13.5C6.2,15 5,16.2 3.5,16.2H2V20A2,2 0 0,0 4,22H7.8V20.5C7.8,19 9,17.8 10.5,17.8C12,17.8 13.2,19 13.2,20.5V22H17A2,2 0 0,0 19,20V16H20.5A2.5,2.5 0 0,0 23,13.5A2.5,2.5 0 0,0 20.5,11Z'
            'refresh' = 'M17.65,6.35C16.2,4.9 14.21,4 12,4A8,8 0 0,0 4,12A8,8 0 0,0 12,20C15.73,20 18.84,17.45 19.73,14H17.65C16.83,16.33 14.61,18 12,18A6,6 0 0,1 6,12A6,6 0 0,1 12,6C13.66,6 15.14,6.69 16.22,7.78L13,11H20V4L17.65,6.35Z'
            'broom' = 'M19.36,2.72L20.78,4.14L15.06,9.85C16.13,11.39 16.28,13.24 15.38,14.44L9.06,8.12C10.26,7.22 12.11,7.37 13.65,8.44L19.36,2.72M5.93,17.57C3.92,15.56 2.69,13.16 2.35,10.92L7.23,8.83L14.67,16.27L12.58,21.15C10.34,20.81 7.94,19.58 5.93,17.57Z'
            'shield' = 'M10,17L6,13L7.41,11.59L10,14.17L16.59,7.58L18,9M12,1L3,5V11C3,16.55 6.84,21.74 12,23C17.16,21.74 21,16.55 21,11V5L12,1Z'
            'doc' = 'M13,9H18.5L13,3.5V9M6,2H14L20,8V20A2,2 0 0,1 18,22H6C4.89,22 4,21.1 4,20V4C4,2.89 4.89,2 6,2M15,18V16H6V18H15M18,14V12H6V14H18Z'
            'web' = 'M17.9,17.39C17.64,16.59 16.89,16 16,16H15V13A1,1 0 0,0 14,12H8V10H10A1,1 0 0,0 11,9V7H13A2,2 0 0,0 15,5V4.59C17.93,5.77 20,8.64 20,12C20,14.08 19.2,15.97 17.9,17.39M11,19.93C7.05,19.44 4,16.08 4,12C4,11.38 4.08,10.78 4.21,10.21L9,15V16A2,2 0 0,0 11,18M12,2A10,10 0 0,0 2,12A10,10 0 0,0 12,22A10,10 0 0,0 22,12A10,10 0 0,0 12,2Z'
            'wifi' = 'M12,21L15.6,16.2C14.6,15.45 13.35,15 12,15C10.65,15 9.4,15.45 8.4,16.2L12,21M12,3C7.95,3 4.21,4.34 1.2,6.6L3,9C5.5,7.12 8.62,6 12,6C15.38,6 18.5,7.12 21,9L22.8,6.6C19.79,4.34 16.05,3 12,3M12,9C9.3,9 6.81,9.89 4.8,11.4L6.6,13.8C8.1,12.67 9.97,12 12,12C14.03,12 15.9,12.67 17.4,13.8L19.2,11.4C17.19,9.89 14.7,9 12,9Z'
            'battery' = 'M16.67,4H15V2H9V4H7.33A1.33,1.33 0 0,0 6,5.33V20.67C6,21.4 6.6,22 7.33,22H16.67A1.33,1.33 0 0,0 18,20.67V5.33C18,4.6 17.4,4 16.67,4Z'
            'disk' = 'M6,2H18A2,2 0 0,1 20,4V20A2,2 0 0,1 18,22H6A2,2 0 0,1 4,20V4A2,2 0 0,1 6,2M12,4A6,6 0 0,0 6,10C6,13.31 8.69,16 12.1,16L11.22,13.77C10.95,13.29 11.11,12.68 11.59,12.4L12.45,11.9C12.93,11.63 13.54,11.79 13.82,12.27L15.74,14.69C17.12,13.59 18,11.9 18,10A6,6 0 0,0 12,4M12,9A1,1 0 0,1 13,10A1,1 0 0,1 12,11A1,1 0 0,1 11,10A1,1 0 0,1 12,9M7,18A1,1 0 0,0 6,19A1,1 0 0,0 7,20A1,1 0 0,0 8,19A1,1 0 0,0 7,18M12.09,13.27L14.58,19.58L17.17,18.08L12.95,12.77L12.09,13.27Z'
            'ram' = 'M17,17H7V7H17M21,11V9H19V7C19,5.89 18.1,5 17,5H15V3H13V5H11V3H9V5H7C5.89,5 5,5.89 5,7V9H3V11H5V13H3V15H5V17A2,2 0 0,0 7,19H9V21H11V19H13V21H15V19H17A2,2 0 0,0 19,17V15H21V13H19V11M13,13H11V11H13M15,9H9V15H15V9Z'
            'cpu' = 'M6,4H18V5H21V7H18V9H21V11H18V13H21V15H18V17H21V19H18V20H6V19H3V17H6V15H3V13H6V11H3V9H6V7H3V5H6V4M11,15V18H12V15H11M13,15V18H14V15H13M15,15V18H16V15H15Z'
            'screen' = 'M21,16H3V4H21M21,2H3C1.89,2 1,2.89 1,4V16A2,2 0 0,0 3,18H10V20H8V22H16V20H14V18H21A2,2 0 0,0 23,16V4C23,2.89 22.1,2 21,2Z'
            'camera' = 'M4,4H7L9,2H15L17,4H20A2,2 0 0,1 22,6V18A2,2 0 0,1 20,20H4A2,2 0 0,1 2,18V6A2,2 0 0,1 4,4M12,7A5,5 0 0,0 7,12A5,5 0 0,0 12,17A5,5 0 0,0 17,12A5,5 0 0,0 12,7M12,9A3,3 0 0,1 15,12A3,3 0 0,1 12,15A3,3 0 0,1 9,12A3,3 0 0,1 12,9Z'
            'sound' = 'M14,3.23V5.29C16.89,6.15 19,8.83 19,12C19,15.17 16.89,17.84 14,18.7V20.77C18,19.86 21,16.28 21,12C21,7.72 18,4.14 14,3.23M16.5,12C16.5,10.23 15.5,8.71 14,7.97V16C15.5,15.29 16.5,13.76 16.5,12M3,9V15H7L12,20V4L7,9H3Z'
            'keyboard' = 'M19,10H17V8H19M19,13H17V11H19M16,10H14V8H16M16,13H14V11H16M16,17H8V15H16M7,10H5V8H7M7,13H5V11H7M8,11H10V13H8M8,8H10V10H8M11,11H13V13H11M11,8H13V10H11M20,5H4C2.89,5 2,5.89 2,7V17A2,2 0 0,0 4,19H20A2,2 0 0,0 22,17V7C22,5.89 21.1,5 20,5Z'
            'bluetooth' = 'M14.88,16.29L13,18.17V14.41M13,5.83L14.88,7.71L13,9.58M17.71,7.71L12,2H11V9.58L6.41,5L5,6.41L10.59,12L5,17.58L6.41,19L11,14.41V22H12L17.71,16.29L13.41,12L17.71,7.71Z'
            'printer' = 'M18,3H6V7H18M19,12A1,1 0 0,1 18,11A1,1 0 0,1 19,10A1,1 0 0,1 20,11A1,1 0 0,1 19,12M16,19H8V14H16M19,8H5A3,3 0 0,0 2,11V17H6V21H18V17H22V11A3,3 0 0,0 19,8Z'
            'user' = 'M12,4A4,4 0 0,1 16,8A4,4 0 0,1 12,12A4,4 0 0,1 8,8A4,4 0 0,1 12,4M12,14C16.42,14 20,15.79 20,18V20H4V18C4,15.79 7.58,14 12,14Z'
            'zip' = 'M14,17H12V15H10V13H12V15H14M14,9H12V11H14V13H12V11H10V9H12V7H10V5H12V7H14M19,3H5C3.89,3 3,3.89 3,5V19A2,2 0 0,0 5,21H19A2,2 0 0,0 21,19V5C21,3.89 20.1,3 19,3Z'
            'pdf' = 'M19 3H5C3.9 3 3 3.9 3 5V19C3 20.1 3.9 21 5 21H19C20.1 21 21 20.1 21 19V5C21 3.9 20.1 3 19 3M9.5 11.5C9.5 12.3 8.8 13 8 13H7V15H5.5V9H8C8.8 9 9.5 9.7 9.5 10.5V11.5M14.5 13.5C14.5 14.3 13.8 15 13 15H10.5V9H13C13.8 9 14.5 9.7 14.5 10.5V13.5M18.5 10.5H17V11.5H18.5V13H17V15H15.5V9H18.5V10.5M12 10.5H13V13.5H12V10.5M7 10.5H8V11.5H7V10.5Z'
            'media' = 'M10,16.5V7.5L16,12M12,2A10,10 0 0,0 2,12A10,10 0 0,0 12,22A10,10 0 0,0 22,12A10,10 0 0,0 12,2Z'
            'game' = 'M7,6H17A6,6 0 0,1 23,12A6,6 0 0,1 17,18C15.22,18 13.63,17.23 12.53,16H11.47C10.37,17.23 8.78,18 7,18A6,6 0 0,1 1,12A6,6 0 0,1 7,6M6,9V11H4V13H6V15H8V13H10V11H8V9H6M15.5,12A1.5,1.5 0 0,0 14,13.5A1.5,1.5 0 0,0 15.5,15A1.5,1.5 0 0,0 17,13.5A1.5,1.5 0 0,0 15.5,12M18.5,9A1.5,1.5 0 0,0 17,10.5A1.5,1.5 0 0,0 18.5,12A1.5,1.5 0 0,0 20,10.5A1.5,1.5 0 0,0 18.5,9Z'
            'remote' = 'M3,2A2,2 0 0,0 1,4V16C1,17.11 1.9,18 3,18H10V20H8V22H16V20H14V18H21A2,2 0 0,0 23,16V4A2,2 0 0,0 21,2M3,4H21V16H3M15,5L11.5,8.5L15,12L16.4,10.6L14.3,8.5L16.4,6.4M9,8L7.6,9.4L9.7,11.5L7.6,13.6L9,15L12.5,11.5'
            'log' = 'M14,17H7V15H14M17,13H7V11H17M17,9H7V7H17M19,3H5C3.89,3 3,3.89 3,5V19A2,2 0 0,0 5,21H19A2,2 0 0,0 21,19V5C21,3.89 20.1,3 19,3Z'
            'theme' = 'M17.5,12A1.5,1.5 0 0,1 16,10.5A1.5,1.5 0 0,1 17.5,9A1.5,1.5 0 0,1 19,10.5A1.5,1.5 0 0,1 17.5,12M14.5,8A1.5,1.5 0 0,1 13,6.5A1.5,1.5 0 0,1 14.5,5A1.5,1.5 0 0,1 16,6.5A1.5,1.5 0 0,1 14.5,8M9.5,8A1.5,1.5 0 0,1 8,6.5A1.5,1.5 0 0,1 9.5,5A1.5,1.5 0 0,1 11,6.5A1.5,1.5 0 0,1 9.5,8M6.5,12A1.5,1.5 0 0,1 5,10.5A1.5,1.5 0 0,1 6.5,9A1.5,1.5 0 0,1 8,10.5A1.5,1.5 0 0,1 6.5,12M12,3A9,9 0 0,0 3,12A9,9 0 0,0 12,21A1.5,1.5 0 0,0 13.5,19.5C13.5,19.11 13.35,18.76 13.11,18.5C12.88,18.23 12.73,17.88 12.73,17.5A1.5,1.5 0 0,1 14.23,16H16A5,5 0 0,0 21,11C21,6.58 16.97,3 12,3Z'
            'console' = 'M20,19V7H4V19H20M20,3A2,2 0 0,1 22,5V19A2,2 0 0,1 20,21H4A2,2 0 0,1 2,19V5C2,3.89 2.9,3 4,3H20M13,17V15H18V17H13M9.58,13L5.57,9H8.4L11.7,12.3C12.09,12.69 12.09,13.33 11.7,13.72L8.42,17H5.59L9.58,13Z'
            'tweak' = 'M22.7,19L13.6,9.9C14.5,7.6 14,4.9 12.1,3C10.1,1 7.1,0.6 4.7,1.7L9,6L6,9L1.6,4.7C0.4,7.1 0.9,10.1 2.9,12.1C4.8,14 7.5,14.5 9.8,13.6L18.9,22.7C19.3,23.1 19.9,23.1 20.3,22.7L22.6,20.4C23.1,20 23.1,19.3 22.7,19Z'
            'diag' = 'M19,8C19.56,8 20,8.43 20,9A1,1 0 0,1 19,10C18.43,10 18,9.55 18,9C18,8.43 18.43,8 19,8M2,2V11C2,13.96 4.19,16.5 7.14,16.91C7.76,19.92 10.42,22 13.5,22A6.5,6.5 0 0,0 20,15.5V11.81C21.16,11.39 22,10.29 22,9A3,3 0 0,0 19,6A3,3 0 0,0 16,9C16,10.29 16.84,11.4 18,11.81V15.41C18,17.91 16,19.91 13.5,19.91C11.5,19.91 9.82,18.7 9.22,16.9C12,16.3 14,13.8 14,11V2H10V5H12V11A4,4 0 0,1 8,15A4,4 0 0,1 4,11V5H6V2H2Z'
            'rocket' = 'M13.13 22.19L11.5 18.36C13.07 17.78 14.54 17 15.9 16.09L13.13 22.19M5.64 12.5L1.81 10.87L7.91 8.1C7 9.46 6.22 10.93 5.64 12.5M21.61 2.39C21.61 2.39 16.66 .269 11 5.93C8.81 8.12 7.5 10.53 6.65 12.64C6.37 13.39 6.56 14.21 7.11 14.77L9.24 16.89C9.79 17.45 10.61 17.63 11.36 17.35C13.5 16.53 15.88 15.19 18.07 13C23.73 7.34 21.61 2.39 21.61 2.39M14.54 9.46C13.76 8.68 13.76 7.41 14.54 6.63S16.59 5.85 17.37 6.63C18.14 7.41 18.15 8.68 17.37 9.46C16.59 10.24 15.32 10.24 14.54 9.46M8.88 16.53L7.47 15.12L8.88 16.53M6.24 22L9.88 18.36C9.54 18.27 9.21 18.12 8.91 17.91L4.83 22H6.24M2 22H3.41L8.18 17.24L6.76 15.83L2 20.59V22M2 19.17L6.09 15.09C5.88 14.79 5.73 14.47 5.64 14.12L2 17.76V19.17Z'
            'temp' = 'M15 13V5A3 3 0 0 0 9 5V13A5 5 0 1 0 15 13M12 4A1 1 0 0 1 13 5V8H11V5A1 1 0 0 1 12 4Z'
            'folder' = 'M10,4H4C2.89,4 2,4.89 2,6V18A2,2 0 0,0 4,20H20A2,2 0 0,0 22,18V8C22,6.89 21.1,6 20,6H12L10,4Z'
            'dot' = 'M12,8A4,4 0 0,0 8,12A4,4 0 0,0 12,16A4,4 0 0,0 16,12A4,4 0 0,0 12,8Z'
            'laptop' = 'M4,6H20V16H4M20,18A2,2 0 0,0 22,16V6C22,4.89 21.1,4 20,4H4C2.89,4 2,4.89 2,6V16A2,2 0 0,0 4,18H0V20H24V18H20Z'
            'desktop' = 'M8,2H16A2,2 0 0,1 18,4V20A2,2 0 0,1 16,22H8A2,2 0 0,1 6,20V4A2,2 0 0,1 8,2M8,4V6H16V4H8M16,8H8V10H16V8M16,18H14V20H16V18Z'
            'touchpad' = 'M13.64,21.97C13.14,22.21 12.54,22 12.31,21.5L10.13,16.76L7.62,18.78C7.45,18.92 7.24,19 7,19A1,1 0 0,1 6,18V3A1,1 0 0,1 7,2C7.24,2 7.47,2.09 7.64,2.23L7.65,2.22L19.14,11.86C19.57,12.22 19.62,12.85 19.27,13.27C19.12,13.45 18.91,13.57 18.7,13.61L15.54,14.23L17.74,18.96C18,19.46 17.76,20.05 17.26,20.28L13.64,21.97Z'
            'ports' = 'M16,7V3H14V7H10V3H8V7H8C7,7 6,8 6,9V14.5L9.5,18V21H14.5V18L18,14.5V9C18,8 17,7 16,7Z'
            'search' = 'M9.5,3A6.5,6.5 0 0,1 16,9.5C16,11.11 15.41,12.59 14.44,13.73L14.71,14H15.5L20.5,19L19,20.5L14,15.5V14.71L13.73,14.44C12.59,15.41 11.11,16 9.5,16A6.5,6.5 0 0,1 3,9.5A6.5,6.5 0 0,1 9.5,3M9.5,5C7,5 5,7 5,9.5C5,12 7,14 9.5,14C12,14 14,12 14,9.5C14,7 12,5 9.5,5Z'
            'windows' = 'M3,12V6.75L9,5.43V11.91L3,12M20,3V11.75L10,11.9V5.21L20,3M3,13L9,13.09V19.9L3,18.75V13M20,13.25V22L10,20.09V13.1L20,13.25Z'
            'download' = 'M5,20H19V18H5M19,9H15V3H9V9H5L12,16L19,9Z'
            'update' = 'M21,10.12H14.22L16.96,7.3C14.23,4.6 9.81,4.5 7.08,7.2C4.35,9.91 4.35,14.28 7.08,17C9.81,19.7 14.23,19.7 16.96,17C18.32,15.65 19,14.08 19,12.1H21C21,14.08 20.12,16.65 18.36,18.39C14.85,21.87 9.15,21.87 5.64,18.39C2.14,14.92 2.11,9.28 5.62,5.81C9.13,2.34 14.76,2.34 18.27,5.81L21,3V10.12M12.5,8V12.25L16,14.33L15.28,15.54L11,13V8H12.5Z'
            'dleft' = 'M14,7L9,12L14,17V7Z'
            'dright' = 'M10,17L15,12L10,7V17Z'
            'ddown' = 'M7,10L12,15L17,10H7Z'
            'hide' = 'M11.83,9L15,12.16C15,12.11 15,12.05 15,12A3,3 0 0,0 12,9C11.94,9 11.89,9 11.83,9M7.53,9.8L9.08,11.35C9.03,11.56 9,11.77 9,12A3,3 0 0,0 12,15C12.22,15 12.44,14.97 12.65,14.92L14.2,16.47C13.53,16.8 12.79,17 12,17A5,5 0 0,1 7,12C7,11.21 7.2,10.47 7.53,9.8M2,4.27L4.28,6.55L4.73,7C3.08,8.3 1.78,10 1,12C2.73,16.39 7,19.5 12,19.5C13.55,19.5 15.03,19.2 16.38,18.66L16.81,19.08L19.73,22L21,20.73L3.27,3M12,7A5,5 0 0,1 17,12C17,12.64 16.87,13.26 16.64,13.82L19.57,16.75C21.07,15.5 22.27,13.86 23,12C21.27,7.61 17,4.5 12,4.5C10.6,4.5 9.26,4.75 8,5.2L10.17,7.35C10.74,7.13 11.35,7 12,7Z'
            'cog' = 'M12,15.5A3.5,3.5 0 0,1 8.5,12A3.5,3.5 0 0,1 12,8.5A3.5,3.5 0 0,1 15.5,12A3.5,3.5 0 0,1 12,15.5M19.43,12.97C19.47,12.65 19.5,12.33 19.5,12C19.5,11.67 19.47,11.34 19.43,11L21.54,9.37C21.73,9.22 21.78,8.95 21.66,8.73L19.66,5.27C19.54,5.05 19.27,4.96 19.05,5.05L16.56,6.05C16.04,5.66 15.5,5.32 14.87,5.07L14.5,2.42C14.46,2.18 14.25,2 14,2H10C9.75,2 9.54,2.18 9.5,2.42L9.13,5.07C8.5,5.32 7.96,5.66 7.44,6.05L4.95,5.05C4.73,4.96 4.46,5.05 4.34,5.27L2.34,8.73C2.21,8.95 2.27,9.22 2.46,9.37L4.57,11C4.53,11.34 4.5,11.67 4.5,12C4.5,12.33 4.53,12.65 4.57,12.97L2.46,14.63C2.27,14.78 2.21,15.05 2.34,15.27L4.34,18.73C4.46,18.95 4.73,19.03 4.95,18.95L7.44,17.94C7.96,18.34 8.5,18.68 9.13,18.93L9.5,21.58C9.54,21.82 9.75,22 10,22H14C14.25,22 14.46,21.82 14.5,21.58L14.87,18.93C15.5,18.67 16.04,18.34 16.56,17.94L19.05,18.95C19.27,19.03 19.54,18.95 19.66,18.73L21.66,15.27C21.78,15.05 21.73,14.78 21.54,14.63L19.43,12.97Z'
            'bell' = 'M21,19V20H3V19L5,17V11C5,7.9 7.03,5.17 10,4.29C10,4.19 10,4.1 10,4A2,2 0 0,1 12,2A2,2 0 0,1 14,4C14,4.1 14,4.19 14,4.29C16.97,5.17 19,7.9 19,11V17L21,19M14,21A2,2 0 0,1 12,23A2,2 0 0,1 10,21M19.75,3.19L18.33,4.61C20.04,6.3 21,8.6 21,11H23C23,8.07 21.84,5.25 19.75,3.19M1,11H3C3,8.6 3.96,6.3 5.67,4.61L4.25,3.19C2.16,5.25 1,8.07 1,11Z'
            'belloff' = 'M20.84,22.73L18.11,20H3V19L5,17V11C5,9.86 5.29,8.73 5.83,7.72L1.11,3L2.39,1.73L22.11,21.46L20.84,22.73M19,15.8V11C19,7.9 16.97,5.17 14,4.29C14,4.19 14,4.1 14,4A2,2 0 0,0 12,2A2,2 0 0,0 10,4C10,4.1 10,4.19 10,4.29C9.39,4.47 8.8,4.74 8.26,5.09L19,15.8M12,23A2,2 0 0,0 14,21H10A2,2 0 0,0 12,23Z'
            'layoutc' = 'M3,19H9V12H3V19M10,19H22V12H10V19M3,5V11H22V5H3Z'
            'layoutm' = 'M21 3H3C2.4 3 2 3.4 2 4V10C2 10.6 2.4 11 3 11H21C21.6 11 22 10.6 22 10V4C22 3.4 21.6 3 21 3M21 13H3C2.4 13 2 13.4 2 14V20C2 20.6 2.4 21 3 21H21C21.6 21 22 20.6 22 20V14C22 13.4 21.6 13 21 13Z'
            'clearlog' = 'M15,16H19V18H15V16M15,8H22V10H15V8M15,12H21V14H15V12M3,18A2,2 0 0,0 5,20H11A2,2 0 0,0 13,18V8H3V18M14,5H11L10,4H6L5,5H2V7H14V5Z'
            'info' = 'M13,9H11V7H13M13,17H11V11H13M12,2A10,10 0 0,0 2,12A10,10 0 0,0 12,22A10,10 0 0,0 22,12A10,10 0 0,0 12,2Z'
            'copy' = 'M19,21H8V7H19M19,5H8A2,2 0 0,0 6,7V21A2,2 0 0,0 8,23H19A2,2 0 0,0 21,21V7A2,2 0 0,0 19,5M16,1H4A2,2 0 0,0 2,3V17H4V3H16V1Z'
            'back' = 'M20,9V15H12V19.84L4.16,12L12,4.16V9H20Z'
            'barcode' = 'M2,6H4V18H2V6M5,6H6V18H5V6M7,6H10V18H7V6M11,6H12V18H11V6M14,6H16V18H14V6M17,6H20V18H17V6M21,6H22V18H21V6Z'
            'folderopen' = 'M19,20H4C2.89,20 2,19.1 2,18V6C2,4.89 2.89,4 4,4H10L12,6H19A2,2 0 0,1 21,8H21L4,8V18L6.14,10H23.21L20.93,18.5C20.7,19.37 19.92,20 19,20Z'
            'license' = 'M9 10A3.04 3.04 0 0 1 12 7A3.04 3.04 0 0 1 15 10A3.04 3.04 0 0 1 12 13A3.04 3.04 0 0 1 9 10M12 19L16 20V16.92A7.54 7.54 0 0 1 12 18A7.54 7.54 0 0 1 8 16.92V20M12 4A5.78 5.78 0 0 0 7.76 5.74A5.78 5.78 0 0 0 6 10A5.78 5.78 0 0 0 7.76 14.23A5.78 5.78 0 0 0 12 16A5.78 5.78 0 0 0 16.24 14.23A5.78 5.78 0 0 0 18 10A5.78 5.78 0 0 0 16.24 5.74A5.78 5.78 0 0 0 12 4M20 10A8.04 8.04 0 0 1 19.43 12.8A7.84 7.84 0 0 1 18 15.28V23L12 21L6 23V15.28A7.9 7.9 0 0 1 4 10A7.68 7.68 0 0 1 6.33 4.36A7.73 7.73 0 0 1 12 2A7.73 7.73 0 0 1 17.67 4.36A7.68 7.68 0 0 1 20 10Z'
            'about' = 'M12 22C17.5 22 22 17.5 22 12C22 6.5 17.5 2 12 2C6.5 2 2 6.5 2 12C2 17.5 6.5 22 12 22M12.3 7.29C12.5 7.11 12.74 7 13 7C13.27 7 13.5 7.11 13.71 7.29C13.9 7.5 14 7.74 14 8C14 8.27 13.9 8.5 13.71 8.71C13.5 8.9 13.27 9 13 9C12.74 9 12.5 8.9 12.3 8.71C12.11 8.5 12 8.27 12 8C12 7.74 12.11 7.5 12.3 7.29M9.8 11.97C9.8 11.97 11.97 10.25 12.76 10.18C13.5 10.12 13.35 10.97 13.28 11.41L13.27 11.47C13.13 12 12.96 12.64 12.79 13.25C12.41 14.64 12.04 16 12.13 16.25C12.23 16.59 12.85 16.16 13.3 15.86C13.36 15.82 13.41 15.78 13.46 15.75C13.46 15.75 13.54 15.67 13.62 15.78C13.64 15.81 13.66 15.84 13.68 15.86C13.77 16 13.82 16.05 13.7 16.13L13.66 16.15C13.44 16.3 12.5 16.96 12.12 17.2C11.71 17.47 10.14 18.37 10.38 16.62C10.59 15.39 10.87 14.33 11.09 13.5C11.5 12 11.68 11.32 10.76 11.91C10.39 12.13 10.17 12.27 10.04 12.36C9.93 12.44 9.92 12.44 9.85 12.31L9.82 12.25L9.77 12.17C9.7 12.07 9.7 12.06 9.8 11.97Z'
            'notif' = 'M21,19V20H3V19L5,17V11C5,7.9 7.03,5.17 10,4.29C10,4.19 10,4.1 10,4A2,2 0 0,1 12,2A2,2 0 0,1 14,4C14,4.1 14,4.19 14,4.29C16.97,5.17 19,7.9 19,11V17L21,19M14,21A2,2 0 0,1 12,23A2,2 0 0,1 10,21'
            'pin' = 'M16,12V4H17V2H7V4H8V12L6,14V16H11.2V22H12.8V16H18V14L16,12Z'
            'close' = 'M20 6.91L17.09 4L12 9.09L6.91 4L4 6.91L9.09 12L4 17.09L6.91 20L12 14.91L17.09 20L20 17.09L14.91 12L20 6.91Z'
            'alert' = 'M13 14H11V9H13M13 18H11V16H13M1 21H23L12 2L1 21Z'
            'error' = 'M13,13H11V7H13M13,17H11V15H13M12,2A10,10 0 0,0 2,12A10,10 0 0,0 12,22A10,10 0 0,0 22,12A10,10 0 0,0 12,2Z'
            'copyall' = 'M20 3H16.8C16.4 1.8 15.3 1 14 1C12.7 1 11.6 1.8 11.2 3H8C6.9 3 6 3.9 6 5V17C6 18.1 6.9 19 8 19H20C21.1 19 22 18.1 22 17V5C22 3.9 21.1 3 20 3M14 3C14.6 3 15 3.5 15 4C15 4.5 14.5 5 14 5C13.5 5 13 4.5 13 4C13 3.5 13.4 3 14 3M16 14H9V12H16M19 10H9V8H19M4 21H18V23H4C2.9 23 2 22.1 2 21V7H4'
            'sysinfo' = 'M21,16V4H3V16H21M21,2A2,2 0 0,1 23,4V16A2,2 0 0,1 21,18H14V20H16V22H8V20H10V18H3C1.89,18 1,17.1 1,16V4C1,2.89 1.89,2 3,2H21M5,6H14V11H5V6M15,6H19V8H15V6M19,9V14H15V9H19M5,12H9V14H5V12M10,12H14V14H10V12Z'
            'lan' = 'M10,2C8.89,2 8,2.89 8,4V7C8,8.11 8.89,9 10,9H11V11H2V13H6V15H5C3.89,15 3,15.89 3,17V20C3,21.11 3.89,22 5,22H9C10.11,22 11,21.11 11,20V17C11,15.89 10.11,15 9,15H8V13H16V15H15C13.89,15 13,15.89 13,17V20C13,21.11 13.89,22 15,22H19C20.11,22 21,21.11 21,20V17C21,15.89 20.11,15 19,15H18V13H22V11H13V9H14C15.11,9 16,8.11 16,7V4C16,2.89 15.11,2 14,2H10M10,4H14V7H10V4M5,17H9V20H5V17M15,17H19V20H15V17Z'
            'mac' = 'M7,15H9V18H11V15H13V18H15V15H17V18H19V9H15V6H9V9H5V18H7V15M4.38,3H19.63C20.94,3 22,4.06 22,5.38V19.63A2.37,2.37 0 0,1 19.63,22H4.38C3.06,22 2,20.94 2,19.63V5.38C2,4.06 3.06,3 4.38,3Z'
        }
    }
    if ($script:GuiIconPaths.ContainsKey($Key)) { return [string]$script:GuiIconPaths[$Key] }
    return ''
}

function script:Resolve-GuiIcon {
    # Picks an icon key from a name. $Fallback is used when nothing fits ('' = no icon).
    param([string]$Name, [string]$Fallback = '')
    if (-not $script:GuiIconRules) {
        $script:GuiIconRules = @(
            @('memtest|mem test|ram test|memory test|memory diag', 'ram'), @('\b365\b|office|word|excel|outlook|powerpoint', 'doc'),
            @('showkey|keyplus|oemkey|product key', 'key'), @('connection|network|wi-?fi|internet|dns|speed test|ping', 'wifi'),
            @('file repair|sfc|dism|titus|winutil|utility', 'tweak'),
            @('^home$', 'home'), @('system check', 'check'), @('checklist', 'checklist'), @('report|copy', 'report'), @('save', 'save'),
            @('apps|winget|installer|store', 'apps'), @('licen|activat|serial|oem|\bkeys?\b', 'key'), @('driver', 'driver'),
            @('restart|reload|refresh', 'refresh'), @('update', 'update'), @('debloat|clean|clear|remove|uninstall', 'broom'),
            @('secur|antivirus|defender|firewall|bitlocker|privacy|virus', 'shield'), @('office|word|excel|outlook', 'doc'),
            @('network|wi-?fi|internet|dns|speed|ping|ip ', 'wifi'), @('browser|chrome|firefox|edge|opera', 'web'),
            @('battery|power', 'battery'), @('disk|drive|storage|partition|backup|restore|recover|ssd|hdd', 'disk'),
            @('memory|ram', 'ram'), @('cpu|processor', 'cpu'), @('gpu|graphics|nvidia|display|screen|monitor|lcd', 'screen'),
            @('camera|webcam', 'camera'), @('sound|audio|speaker|volume|\bmic\b', 'sound'), @('keyboard|aquakey', 'keyboard'),
            @('bluetooth', 'bluetooth'), @('print', 'printer'), @('user|account|admin|password|lusrmgr', 'user'),
            @('zip|rar|archive', 'zip'), @('pdf|reader|acrobat', 'pdf'), @('media|video|player|vlc|music|photo', 'media'),
            @('game|steam|xbox', 'game'), @('remote|anydesk|teamviewer', 'remote'), @('\blogs?\b', 'log'), @('theme|colour|color', 'theme'),
            @('text menu', 'console'), @('tweak|setting|custom|optimi|tune|config', 'tweak'), @('diagnos|test|check|health|info|monitor|benchmark', 'diag'),
            @('one.?click|setup|install|ninite|full', 'rocket'), @('windows|win\d', 'windows'), @('\btemp', 'temp')
        )
    }
    $n = $Name.ToLower()
    foreach ($r in $script:GuiIconRules) { if ($n -match $r[0]) { return [string]$r[1] } }
    return $Fallback
}

function script:Get-GuiToolIconKey {
    # The icon key for a catalogue entry: its own "Icon" field if it has one, otherwise picked from its name.
    param([string]$Key, [string]$Fallback = 'dot')
    $t = $script:Catalog[$Key]
    if (-not $t) { return $Fallback }
    $own = [string](Get-Prop $t 'Icon' '')
    if ($own) { return $own }
    return (Resolve-GuiIcon ([string]$t.Name) $Fallback)
}

function script:Set-GuiPageTitle {
    param([string]$Text, [string]$Key)
    Set-GuiIconText ($script:GuiWindow.FindName('PageTitle')) $Text $Key 24 'Group'
}

function script:New-GuiIconShape {
    # A crisp vector icon (follows the theme colour). Role = a theme brush name, or 'White'.
    param([string]$Key, [double]$Size = 15, [string]$Role = 'Group')
    if (-not $Key) { return $null }
    if (-not $script:GuiIconGeo) { $script:GuiIconGeo = @{} }
    if (-not $script:GuiIconGeo.ContainsKey($Key)) {
        $d = Get-GuiIconPath $Key
        if (-not $d) { return $null }
        try { $g = [Windows.Media.Geometry]::Parse($d); $g.Freeze(); $script:GuiIconGeo[$Key] = $g } catch { return $null }
    }
    $path = New-Object Windows.Shapes.Path
    $path.Data = $script:GuiIconGeo[$Key]
    $path.Width = 24; $path.Height = 24
    if ($Key -eq 'dot') { $path.Stretch = 'Fill' } else { $path.Stretch = 'Uniform' }       # keep each icon's own proportions (Fill squashed wide or tall ones into fat or slim shapes)
    if ($Role -eq 'White') { $path.Fill = [Windows.Media.Brushes]::White }
    elseif ($Role -match '^#[0-9A-Fa-f]{6}$') { $path.Fill = (New-Object Windows.Media.BrushConverter).ConvertFromString($Role) }
    else { $path.SetResourceReference([Windows.Shapes.Shape]::FillProperty, $Role) }
    $vb = New-Object Windows.Controls.Viewbox
    $vb.Width = $Size; $vb.Height = $Size
    $vb.Stretch = 'Uniform'
    $vb.Margin = New-Object Windows.Thickness 0, 0, 7, 0
    $vb.Child = $path
    return $vb
}

function script:Set-GuiIconText {
    # Fills a TextBlock with "icon  text" (the icon sits in the text, so wrapping and trimming still work).
    param($TextBlock, [string]$Text, [string]$Key, [double]$Size = 15, [string]$Role = 'Group')
    $TextBlock.Inlines.Clear()
    $shape = New-GuiIconShape $Key $Size $Role
    if ($shape) {
        $c = New-Object Windows.Documents.InlineUIContainer $shape
        $c.BaselineAlignment = 'Center'
        [void]$TextBlock.Inlines.Add($c)
    }
    [void]$TextBlock.Inlines.Add((New-Object Windows.Documents.Run $Text))
}

function script:New-GuiIconBlock {
    # A label for a button: icon, then text.
    param([string]$Text, [string]$Key, [double]$Size = 15, [string]$Role = 'Group')
    $tb = New-Object Windows.Controls.TextBlock
    $tb.TextTrimming = 'CharacterEllipsis'
    $tb.VerticalAlignment = 'Center'
    Set-GuiIconText $tb $Text $Key $Size $Role
    return $tb
}

function script:Get-GuiLapKind {
    # laptop / desktop / pc, or '' while it is still being read
    $h = Get-GuiHealth 'L.Kind'
    if ($h) { return ([string]$h.Text).Trim() }
    return ''
}

function script:Get-GuiLapNoun {
    $k = Get-GuiLapKind
    if ($k -eq 'laptop') { return 'laptop' }
    if ($k -eq 'desktop') { return 'desktop' }
    if ($k -eq 'pc') { return 'PC' }
    return 'computer'
}

function script:Get-GuiLapIcon {
    # The icon key for each System Check test.
    param([string]$Key)
    switch ($Key) {
        'auto' { return 'search' }
        'model' { if ((Get-GuiLapKind) -eq 'laptop') { return 'laptop' } else { return 'desktop' } }
        'diskcount' { return 'disk' }
        'disks' { return 'disk' }
        'ram' { return 'ram' }
        'cpu' { return 'cpu' }
        'screen' { return 'screen' }
        'keyboard' { return 'keyboard' }
        'touchpad' { return 'touchpad' }
        'camera' { return 'camera' }
        'wifi' { return 'wifi' }
        'bluetooth' { return 'bluetooth' }
        'sound' { return 'sound' }
        'battery' { return 'battery' }
        'ports' { return 'ports' }
        'result' { return 'checklist' }
    }
    return ''
}

function script:Get-GuiLaptopItems {
    # The test list. State: 1 fine, 0 problem, 2 information, 3 still to check by eye or ear, -1 still reading.
    $items = New-Object System.Collections.ArrayList
    $rowOf = {
        param($Label)
        $h = Get-GuiHealth $Label
        if ($h) { @([int]$h.Pct, [string]($h.Text -replace ' ;; ', "`n")) } else { @(-1, 'checking ...') }
    }
    $new = {
        param($Key, $Name, $Auto, $Text, $Manual, $Actions)
        $state = [int]$Auto
        $v = [string]$script:GuiLapVerdict[$Key]
        if ($Manual) {
            if ($v -eq 'skip') { $state = 4 } elseif ($v -eq 'pass') { $state = 1 } elseif ($v -eq 'fail') { $state = 0 } elseif ($state -ne 0 -and $state -ne -1) { $state = 3 }
        }
        $txt = [string]$Text
        if ($script:GuiLapNote.Contains($Key) -and $script:GuiLapNote[$Key]) { $txt += ("`n" + [string]$script:GuiLapNote[$Key]) }
        [void]$items.Add(@{ Key = $Key; Name = $Name; State = $state; Text = $txt; Manual = [bool]$Manual; Actions = @($Actions); Verdict = $v })
    }
    $tool = {
        param($Key, $Caption)
        if ($script:Catalog.Contains($Key)) { @(@{ Text = $Caption; Do = [scriptblock]::Create("Invoke-GuiKey '" + $Key + "'") }) } else { @() }
    }

    $r = & $rowOf 'L.Model'
    $noun = Get-GuiLapNoun
    $isDesk = ((Get-GuiLapKind) -ne 'laptop' -and (Get-GuiLapKind) -ne '')
    & $new 'model' ('This ' + $noun) $r[0] $r[1] $false @()

    $r = & $rowOf 'L.DiskCount'
    & $new 'diskcount' 'Hard drives fitted' $r[0] $r[1] $false @()
    $r = & $rowOf 'L.Disks'
    & $new 'disks' 'Hard drive health' $r[0] $r[1] $false @()

    $r = & $rowOf 'L.Ram'
    & $new 'ram' 'RAM (memory)' $r[0] $r[1] $false (& $tool 'MEMTEST' 'Memory test (MemTest64)')
    $r = & $rowOf 'L.Cpu'
    & $new 'cpu' 'Processor and graphics' $r[0] $r[1] $false @()

    $dtext = 'Look for dead pixels, patches, lines and flicker on the colour test.'
    $h = Get-GuiHealth 'H.Display'
    if ($h) { $dp = $h.Text -split '\|'; $dtext = ('{0} x {1} at {2} Hz.  ' -f $dp[0], $dp[1], $h.Pct) + $dtext }
    $acts = New-Object System.Collections.ArrayList
    [void]$acts.Add(@{ Text = 'Colour test'; Do = { Show-GuiScreenTest } })
    foreach ($a in @(& $tool 'LCDTEST' 'LCDtest')) { [void]$acts.Add($a) }
    & $new 'screen' 'Screen' 2 $dtext $true $acts.ToArray()

    $acts = New-Object System.Collections.ArrayList
    [void]$acts.Add(@{ Text = 'Keyboard test'; Do = { Show-GuiKeyboardTest } })
    foreach ($a in @(& $tool 'AQUAKEY' 'AquaKeyTest')) { [void]$acts.Add($a) }
    & $new 'keyboard' 'Keyboard' 2 'Press every key - each one turns green on the test.' $true $acts.ToArray()

    & $new 'touchpad' 'Touchpad' 2 'Move, left and right click, two-finger scroll, tap to click.' $true @()

    $r = & $rowOf 'L.Camera'
    $acts = New-Object System.Collections.ArrayList
    [void]$acts.Add(@{ Text = 'Open camera'; Do = { try { Start-Process 'microsoft.windows.camera:' } catch { Add-GuiLogLine 'Warn' 'The Windows Camera app could not be opened.' } } })
    foreach ($a in @(& $tool 'CAMERA' 'Camera.exe')) { [void]$acts.Add($a) }
    & $new 'camera' 'Camera' $r[0] $r[1] $true $acts.ToArray()

    $r = & $rowOf 'L.Wifi'
    if ($isDesk -and $r[0] -eq 0) { $r[0] = 2; $r[1] = [string]$r[1] + '  (many desktops have none - not a fault)' }
    & $new 'wifi' 'Wi-Fi' $r[0] $r[1] $false @(@{ Text = 'Wi-Fi settings'; Do = { Start-Process 'ms-settings:network-wifi' } })
    $r = & $rowOf 'L.Bluetooth'
    if ($isDesk -and $r[0] -eq 0) { $r[0] = 2; $r[1] = [string]$r[1] + '  (many desktops have none - not a fault)' }
    & $new 'bluetooth' 'Bluetooth' $r[0] $r[1] $false @(@{ Text = 'Bluetooth settings'; Do = { Start-Process 'ms-settings:bluetooth' } })

    $r = & $rowOf 'L.Sound'
    $acts = @(
        @{ Text = 'Left'; Do = { Start-GuiTone 'Left' } },
        @{ Text = 'Right'; Do = { Start-GuiTone 'Right' } },
        @{ Text = 'Both'; Do = { Start-GuiTone 'Both' } }
    )
    & $new 'sound' 'Sound and speakers' $r[0] ($r[1] + "`nPlay the test tone: it must come only from the left speaker, then only from the right (headphones unplugged).") $true $acts

    $hb = Get-GuiHealth 'H.Battery'
    $auto = -1; $btxt = 'checking ...'
    if ($hb) {
        $hc = Get-GuiHealth 'H.BatCycles'
        $bp = $hb.Text -split '\|', 2
        if ($hb.Pct -eq -1) { if ($isDesk) { $auto = 2; $btxt = 'No battery - normal for a desktop' } else { $auto = 0; $btxt = 'No battery found' } }
        elseif ($hb.Pct -eq -2) { $auto = 2; $btxt = 'The battery does not report its capacity to Windows' }
        else {
            $btxt = ('{0}% of the original capacity' -f $hb.Pct)
            if ($bp.Count -ge 1 -and $bp[0]) { $btxt += ('   -   ' + $bp[0]) }
            if ($hc -and $hc.Pct -gt 0) { $btxt += ('   -   {0} charge cycles' -f $hc.Pct) }
            if ($hb.Pct -ge 60) { $auto = 1 } else { $auto = 0; $btxt += '   -   worn' }
        }
    }
    & $new 'battery' 'Battery' $auto $btxt $false (& $tool 'BATTERY' 'BatteryInfoView')

    & $new 'ports' 'Ports and charger' 2 'USB ports, HDMI, headphone jack, card reader and the charger: plug something into each.' $true @()
    return $items.ToArray()
}

function script:Get-GuiLaptopReport {
    $items = @(Get-GuiLaptopItems)
    $o = New-Object System.Collections.ArrayList
    [void]$o.Add('SYSTEM CHECK REPORT')
    [void]$o.Add(('Date: ' + (Get-Date).ToString('yyyy-MM-dd HH:mm')))
    [void]$o.Add('')
    $pass = 0; $fail = 0; $todo = 0; $skip = 0
    foreach ($it in $items) {
        $tag = 'INFO'
        if ($it.State -eq 1) { $tag = 'PASS'; $pass++ } elseif ($it.State -eq 0) { $tag = 'FAIL'; $fail++ } elseif ($it.State -eq 4) { $tag = 'SKIPPED'; $skip++ } elseif ($it.State -eq 3 -or $it.State -eq -1) { $tag = 'NOT CHECKED'; $todo++ }
        $first = $true
        foreach ($ln in @(([string]$it.Text) -split "`n")) {
            if ($first) { [void]$o.Add(('{0,-12} {1,-22} {2}' -f $tag, $it.Name, $ln)); $first = $false }
            else { [void]$o.Add(('{0,-12} {1,-22} {2}' -f '', '', $ln)) }
        }
    }
    [void]$o.Add('')
    if ($fail -gt 0) { [void]$o.Add(('RESULT: {0} problem(s) found, {1} passed, {2} skipped, {3} not checked.' -f $fail, $pass, $skip, $todo)) }
    elseif ($todo -gt 0) { [void]$o.Add(('RESULT: no problems so far, {0} passed, {1} skipped, {2} not checked yet.' -f $pass, $skip, $todo)) }
    elseif ($skip -gt 0) { [void]$o.Add(('RESULT: no problems found, {0} passed, {1} skipped.' -f $pass, $skip)) }
    else { [void]$o.Add(('RESULT: all {0} checks passed.' -f $pass)) }
    return ($o.ToArray() -join "`r`n")
}

function script:Save-GuiLaptopReport {
    try {
        $dlg = New-Object Microsoft.Win32.SaveFileDialog
        $dlg.Title = 'Save the test report'
        $dlg.Filter = 'Text file (*.txt)|*.txt'
        $dlg.FileName = ('System-check-{0}-{1}.txt' -f $env:COMPUTERNAME, (Get-Date).ToString('yyyyMMdd-HHmm'))
        $dlg.InitialDirectory = [Environment]::GetFolderPath('Desktop')
        if ($dlg.ShowDialog($script:GuiWindow) -eq $true) {
            [IO.File]::WriteAllText($dlg.FileName, (Get-GuiLaptopReport), (New-Object Text.UTF8Encoding($true)))
            Add-GuiLogLine 'Good' ('Test report saved: ' + $dlg.FileName)
        }
    } catch { Add-GuiLogLine 'Bad' ('Could not save the report: ' + $_.Exception.Message) }
}

function script:Get-GuiLapSteps {
    # The guided test: plain words, one thing at a time.
    $noun = Get-GuiLapNoun
    return @(
        @{ Id = 'auto'; Short = 'Automatic check'; Title = 'Automatic check'
           Text = 'Windows is reading the ' + $noun + ' by itself: hard drive, RAM, Wi-Fi, Bluetooth, battery and more. You do not have to do anything here.' },
        @{ Id = 'screen'; Key = 'screen'; Short = 'Screen'; Title = 'Check the screen'
           Text = 'Press the button. The whole screen turns black, white, red, green and blue, one after the other (click to change the colour, Esc to finish). Look closely at every colour.'
           Good = 'Every colour is even and clean.'; Bad = 'Tiny dots that stay dark or bright, lines, dark patches or flickering.'
           Actions = @(@{ Text = 'Start the screen test'; Do = { Show-GuiScreenTest } }) },
        @{ Id = 'keyboard'; Key = 'keyboard'; Short = 'Keyboard'; Title = 'Check the keyboard'
           Text = 'Press the button, then press every key on the keyboard. Each key you press turns green on the screen. Keys that this keyboard does not have can be crossed out by clicking them.'
           Good = 'Every key turns green once when pressed.'; Bad = 'A key that does nothing, or one that types twice (the test warns you).'
           Actions = @(@{ Text = 'Start the keyboard test'; Do = { Show-GuiKeyboardTest } }) },
        @{ Id = 'touchpad'; Key = 'touchpad'; Short = 'Touchpad'; Title = 'Check the touchpad'
           Text = 'Move the pointer with the touchpad. Click on the left and right side. Scroll with two fingers. Tap once to click.'
           Good = 'The pointer moves smoothly and every click works.'; Bad = 'The pointer jumps or sticks, or a click does nothing.'
           Actions = @() },
        @{ Id = 'camera'; Key = 'camera'; Short = 'Camera'; Title = 'Check the camera'
           Text = 'Press the button to open the camera. You should see a clear live picture of yourself. Cover the lens with a finger - the picture should go dark.'
           Good = 'A clear, live picture.'; Bad = 'Black picture, error message, or a blurry picture.'
           Actions = @(@{ Text = 'Open the camera'; Do = { try { Start-Process 'microsoft.windows.camera:' } catch { Add-GuiLogLine 'Warn' 'The Windows Camera app could not be opened.' } } }) },
        @{ Id = 'sound'; Key = 'sound'; Short = 'Sound'; Title = 'Check the speakers'
           Text = 'Unplug any headphones and turn the volume up a little. Press Left - the tone must come ONLY from the left speaker. Press Right - ONLY from the right. Press Both - from both.'
           Good = 'Each speaker plays on its own, clear and without crackling.'; Bad = 'One speaker is silent, the sides are swapped, or the sound crackles.'
           Actions = @(@{ Text = 'Play Left'; Do = { Start-GuiTone 'Left' } }, @{ Text = 'Play Right'; Do = { Start-GuiTone 'Right' } }, @{ Text = 'Play Both'; Do = { Start-GuiTone 'Both' } }) },
        @{ Id = 'ports'; Key = 'ports'; Short = 'Ports'; Title = 'Check the ports and charger'
           Text = 'Plug a USB stick into every USB port and check it appears. Try HDMI and the headphone jack if the ' + $noun + ' has them. Plug in the charger - the battery icon should show that it is charging.'
           Good = 'Everything you plugged in is recognised.'; Bad = 'A port does nothing, or the charger is not recognised.'
           Actions = @() },
        @{ Id = 'result'; Short = 'Result'; Title = 'Result' }
    )
}

function script:Get-GuiLapStepState {
    # 1 fine, 0 problem, 3 not done yet, 4 skipped, -1 still reading, 2 neutral
    param($Step, $Items)
    if ($Step.Id -eq 'auto') {
        if (-not $script:GuiSysMap.Contains('L.Done')) { return -1 }
        foreach ($it in $Items) { if (-not $it.Manual -and $it.State -eq 0) { return 0 } }
        return 1
    }
    if ($Step.Id -eq 'result') { return 2 }
    $v = [string]$script:GuiLapVerdict[$Step.Key]
    if ($v -eq 'pass') { return 1 }
    if ($v -eq 'fail') { return 0 }
    if ($v -eq 'skip') { return 4 }
    return 3
}

function script:Set-GuiLapStep {
    param([int]$Index)
    $steps = @(Get-GuiLapSteps)
    if ($Index -lt 0) { $Index = 0 }
    if ($Index -ge $steps.Count) { $Index = $steps.Count - 1 }
    $script:GuiLapStep = $Index
    Show-GuiLaptop -Redraw
}

function script:Show-GuiLaptop {
    # The laptop pre-delivery test. The guided view walks through it one step at a time in plain words; "Technical details" shows the whole list at once.
    param([switch]$Redraw, [switch]$Fresh)
    $w = $script:GuiWindow
    $page = $w.FindName('Page')
    if (-not $Redraw -and -not $script:GuiLapOn) { $script:GuiStack.Clear() }
    if ($Fresh -or -not $script:GuiLapTried) { $script:GuiLapTried = $true; Start-GuiLaptopChecks }
    $script:GuiHome = $false
    Stop-GuiMonitor
    $script:GuiChecklistOn = $false
    $script:GuiAppsOn = $false
    $script:GuiLapOn = $true
    $script:GuiPageKeys = New-Object Collections.Generic.List[string]
    $script:GuiMenuKey = ''
    $script:GuiApplyBtn = $null; $script:GuiBtnAll = $null; $script:GuiBtnDefaults = $null; $script:GuiBtnNone = $null
    $page.Children.Clear()
    Set-GuiPageTitle 'System Check' 'check'
    $w.FindName('BackBtn').Visibility = 'Collapsed'
    foreach ($navKey in @($script:GuiNav.Keys)) {
        $role = 'Card'
        if ($navKey -eq '__LAPTOP') { $role = 'CardHover' }
        $script:GuiNav[$navKey].SetResourceReference([Windows.Controls.Control]::BackgroundProperty, $role)
    }
    if ($script:GuiLapView -eq 'list') { Show-GuiLaptopList } else { Show-GuiLaptopWizard }
}

function script:Show-GuiLaptopWizard {
    $w = $script:GuiWindow
    $page = $w.FindName('Page')
    $items = @(Get-GuiLaptopItems)
    $steps = @(Get-GuiLapSteps)
    $idx = [int]$script:GuiLapStep
    if ($idx -lt 0) { $idx = 0 }
    if ($idx -ge $steps.Count) { $idx = $steps.Count - 1 }
    $step = $steps[$idx]
    $lastIdx = $steps.Count - 1

    $newText = {
        param([string]$Text, [double]$Size, [string]$Role, [bool]$Bold)
        $x = New-Object Windows.Controls.TextBlock
        $x.Text = $Text
        $x.FontSize = $Size
        $x.TextWrapping = 'Wrap'
        if ($Bold) { $x.FontWeight = [Windows.FontWeights]::SemiBold }
        $x.SetResourceReference([Windows.Controls.TextBlock]::ForegroundProperty, $Role)
        $x
    }
    $newBtn = {
        param([string]$Text, [string]$Style, [double]$Size)
        $b = New-Object Windows.Controls.Button
        $b.Style = $script:GuiWindow.FindResource($Style)
        $b.Content = $Text
        $b.FontSize = $Size
        $b.Padding = New-Object Windows.Thickness 16, 8, 16, 8
        $b.Margin = New-Object Windows.Thickness 0, 0, 8, 8
        $b
    }
    # one line: a coloured lead word, then plain text
    $newLead = {
        param([string]$Lead, [string]$LeadRole, [string]$Text)
        $x = New-Object Windows.Controls.TextBlock
        $x.TextWrapping = 'Wrap'
        $x.FontSize = 13
        $r1 = New-Object Windows.Documents.Run ($Lead + '  ')
        $r1.FontWeight = [Windows.FontWeights]::SemiBold
        $r1.SetResourceReference([Windows.Documents.TextElement]::ForegroundProperty, $LeadRole)
        $r2 = New-Object Windows.Documents.Run $Text
        $r2.SetResourceReference([Windows.Documents.TextElement]::ForegroundProperty, 'Text')
        [void]$x.Inlines.Add($r1)
        [void]$x.Inlines.Add($r2)
        $x
    }

    # ---- counts ----
    $stateOf = @{}
    $done = 0; $nFail = 0; $nSkip = 0
    for ($i = 0; $i -lt $lastIdx; $i++) {
        $s = Get-GuiLapStepState $steps[$i] $items
        $stateOf[$i] = $s
        if ($s -eq 1 -or $s -eq 0 -or $s -eq 4) { $done++ }
        if ($s -eq 0) { $nFail++ }
        if ($s -eq 4) { $nSkip++ }
    }

    # ---- top: one quiet line and a thin bar ----
    $line = ('{0} of {1} done' -f $done, $lastIdx)
    if ($nFail -gt 0) { $line += ('  .  {0} problem(s)' -f $nFail) }
    if ($nSkip -gt 0) { $line += ('  .  {0} skipped' -f $nSkip) }
    $topT = & $newText $line 12 'Dim' $false
    $topT.Margin = New-Object Windows.Thickness 2, 0, 0, 6
    [void]$page.Children.Add($topT)
    $bar = New-Object Windows.Controls.ProgressBar
    $bar.Minimum = 0
    $bar.Maximum = [double]$lastIdx
    $bar.Value = [double]$done
    $bar.Height = 3
    $bar.Margin = New-Object Windows.Thickness 0, 0, 0, 12
    $bar.BorderThickness = New-Object Windows.Thickness 0
    $bar.SetResourceReference([Windows.Controls.Control]::ForegroundProperty, 'Accent')
    $bar.SetResourceReference([Windows.Controls.Control]::BackgroundProperty, 'Card')
    [void]$page.Children.Add($bar)

    # ---- two columns ----
    $grid = New-Object Windows.Controls.Grid
    $c1 = New-Object Windows.Controls.ColumnDefinition
    $c1.Width = New-Object Windows.GridLength 190
    $c2 = New-Object Windows.Controls.ColumnDefinition
    $c2.Width = New-Object Windows.GridLength 1, ([Windows.GridUnitType]::Star)
    [void]$grid.ColumnDefinitions.Add($c1)
    [void]$grid.ColumnDefinitions.Add($c2)

    $side = New-Object Windows.Controls.StackPanel
    $side.VerticalAlignment = 'Top'
    for ($i = 0; $i -lt $steps.Count; $i++) {
        $st = 2
        if ($i -lt $lastIdx) { $st = [int]$stateOf[$i] }
        $isCur = ($i -eq $idx)
        $drole = 'Dim'; $dop = 0.35
        $word = 'not done yet'
        if ($st -eq 1) { $drole = 'Good'; $dop = 1; $word = 'works' }
        elseif ($st -eq 0) { $drole = 'Warn'; $dop = 1; $word = 'problem' }
        elseif ($st -eq 4) { $dop = 0.8; $word = 'skipped' }
        elseif ($st -eq 2) { $dop = 0; $word = '' }
        $b = New-Object Windows.Controls.Button
        $b.Style = $w.FindResource('NavBtn')
        $b.HorizontalContentAlignment = 'Stretch'
        $b.Padding = New-Object Windows.Thickness 12, 9, 12, 9
        $b.Margin = New-Object Windows.Thickness 0, 0, 0, 4
        $b.Tag = $i
        $b.ToolTip = ([string]$steps[$i].Title + $(if ($word) { ' - ' + $word } else { '' }))
        if ($isCur) { $b.SetResourceReference([Windows.Controls.Control]::BackgroundProperty, 'CardHover') }
        $dock = New-Object Windows.Controls.DockPanel
        $dot = New-Object Windows.Controls.Border
        $dot.Width = 9; $dot.Height = 9
        $dot.CornerRadius = New-Object Windows.CornerRadius 5
        $dot.Opacity = $dop
        $dot.VerticalAlignment = 'Center'
        $dot.SetResourceReference([Windows.Controls.Border]::BackgroundProperty, $drole)
        [Windows.Controls.DockPanel]::SetDock($dot, 'Right')
        [void]$dock.Children.Add($dot)
        $sn = & $newText '' 13.5 'Text' $isCur
        Set-GuiIconText $sn ([string]$steps[$i].Short) (Get-GuiLapIcon ([string]$steps[$i].Id)) 16 'Group'
        $sn.TextWrapping = 'NoWrap'
        $sn.TextTrimming = 'CharacterEllipsis'
        [void]$dock.Children.Add($sn)
        $b.Content = $dock
        $b.Add_Click({ param($sender, $e) Set-GuiLapStep ([int]$sender.Tag) })
        [void]$side.Children.Add($b)
    }
    [Windows.Controls.Grid]::SetColumn($side, 0)
    [void]$grid.Children.Add($side)

    # ---- the current step ----
    $card = New-Object Windows.Controls.Border
    $card.CornerRadius = New-Object Windows.CornerRadius 12
    $card.Padding = New-Object Windows.Thickness 22, 18, 22, 14
    $card.Margin = New-Object Windows.Thickness 12, 0, 0, 0
    $card.MaxWidth = 720
    $card.HorizontalAlignment = 'Stretch'
    $card.SetResourceReference([Windows.Controls.Border]::BackgroundProperty, 'Card')
    $stack = New-Object Windows.Controls.StackPanel
    $card.Child = $stack
    [Windows.Controls.Grid]::SetColumn($card, 1)

    if ($step.Id -eq 'result') { [void]$stack.Children.Add((& $newText 'RESULT' 11 'Group' $true)) }
    else { [void]$stack.Children.Add((& $newText ('STEP {0} OF {1}' -f ($idx + 1), $lastIdx) 11 'Group' $true)) }
    $title = & $newText '' 21 'Text' $true
    Set-GuiIconText $title ([string]$step.Title) (Get-GuiLapIcon ([string]$step.Id)) 24 'Group'
    $title.Margin = New-Object Windows.Thickness 0, 2, 0, 8
    [void]$stack.Children.Add($title)

    $addRow = {
        param($Parent, $Mark, $MarkRole, $Name, $Text, $TextRole, $IconKey)
        $row = New-Object Windows.Controls.DockPanel
        $row.Margin = New-Object Windows.Thickness 0, 0, 0, 9
        $m = & $newText $Mark 12 $MarkRole $true
        $m.FontFamily = New-Object Windows.Media.FontFamily 'Consolas'
        $m.Width = 54
        $m.VerticalAlignment = 'Top'
        [Windows.Controls.DockPanel]::SetDock($m, 'Left')
        [void]$row.Children.Add($m)
        $both = New-Object Windows.Controls.StackPanel
        $nameTb = & $newText '' 13 'Text' $true
        Set-GuiIconText $nameTb $Name $IconKey 15 'Group'
        [void]$both.Children.Add($nameTb)
        $tt = & $newText $Text 12 $TextRole $false
        $tt.Margin = New-Object Windows.Thickness 0, 1, 0, 0
        if ($TextRole -eq 'Text') { $tt.SetResourceReference([Windows.Controls.TextBlock]::ForegroundProperty, 'Dim') }
        [void]$both.Children.Add($tt)
        [void]$row.Children.Add($both)
        [void]$Parent.Children.Add($row)
    }

    if ($step.Id -eq 'auto') {
        $isDone = $script:GuiSysMap.Contains('L.Done')
        $txt = & $newText ([string]$step.Text) 13.5 'Text' $false
        $txt.Margin = New-Object Windows.Thickness 0, 0, 0, 12
        [void]$stack.Children.Add($txt)
        if (-not $isDone) {
            $pb = New-Object Windows.Controls.ProgressBar
            $pb.IsIndeterminate = $true
            $pb.Height = 3
            $pb.BorderThickness = New-Object Windows.Thickness 0
            $pb.Margin = New-Object Windows.Thickness 0, 0, 0, 12
            $pb.SetResourceReference([Windows.Controls.Control]::ForegroundProperty, 'Accent')
            $pb.SetResourceReference([Windows.Controls.Control]::BackgroundProperty, 'CardHover')
            [void]$stack.Children.Add($pb)
        }
        foreach ($it in $items) {
            if ($it.Manual) { continue }
            $mark = '[ .. ]'; $mrole = 'Dim'; $trole = 'Text'
            if ($it.State -eq 1) { $mark = '[ OK ]'; $mrole = 'Good' } elseif ($it.State -eq 0) { $mark = '[FAIL]'; $mrole = 'Warn'; $trole = 'Warn' } elseif ($it.State -eq 2) { $mark = '[ i ]' }
            & $addRow $stack $mark $mrole ([string]$it.Name) ([string]$it.Text) $trole (Get-GuiLapIcon ([string]$it.Key))
        }
    }
    elseif ($step.Id -eq 'result') {
        $pass = 0; $fail = 0; $todo = 0; $skip = 0
        foreach ($it in $items) {
            if ($it.State -eq 1) { $pass++ } elseif ($it.State -eq 0) { $fail++ } elseif ($it.State -eq 4) { $skip++ } elseif ($it.State -eq 3 -or $it.State -eq -1) { $todo++ }
        }
        $role = 'Text'
        if ($fail -gt 0) { $head = ('{0} problem(s) found' -f $fail); $role = 'Warn' }
        elseif ($todo -gt 0) { $head = ('No problems so far - {0} test(s) not done yet' -f $todo) }
        elseif ($skip -gt 0) { $head = 'No problems found'; $role = 'Good' }
        else { $head = 'All checks passed - ready to hand over'; $role = 'Good' }
        $hd = & $newText $head 16 $role $true
        [void]$stack.Children.Add($hd)
        $sum = & $newText ('{0} passed  .  {1} problem(s)  .  {2} skipped  .  {3} not done' -f $pass, $fail, $skip, $todo) 12 'Dim' $false
        $sum.Margin = New-Object Windows.Thickness 0, 2, 0, 6
        [void]$stack.Children.Add($sum)

        $groups = @(
            @{ Label = 'PROBLEMS'; Test = { param($s) $s -eq 0 }; Mark = '[FAIL]'; Role = 'Warn' },
            @{ Label = 'NOT DONE YET'; Test = { param($s) $s -eq 3 -or $s -eq -1 }; Mark = '[ ? ]'; Role = 'Accent' },
            @{ Label = 'SKIPPED'; Test = { param($s) $s -eq 4 }; Mark = '[skip]'; Role = 'Dim' },
            @{ Label = 'PASSED'; Test = { param($s) $s -eq 1 }; Mark = '[ OK ]'; Role = 'Good' }
        )
        foreach ($g in $groups) {
            $sel = @($items | Where-Object { & $g.Test $_.State })
            if ($sel.Count -eq 0) { continue }
            $gl = & $newText $g.Label 10.5 'Group' $true
            $gl.Margin = New-Object Windows.Thickness 0, 10, 0, 5
            [void]$stack.Children.Add($gl)
            foreach ($it in $sel) { & $addRow $stack $g.Mark $g.Role ([string]$it.Name) ([string]$it.Text) 'Text' (Get-GuiLapIcon ([string]$it.Key)) }
        }
        $acts = New-Object Windows.Controls.WrapPanel
        $acts.Margin = New-Object Windows.Thickness 0, 12, 0, 0
        $cp = & $newBtn 'Copy the report' 'PrimaryBtn' 13
        $cp.Add_Click({ param($sender, $e) if (Set-GuiClipboard (Get-GuiLaptopReport)) { Show-GuiCopied $sender 'Copy the report' } })
        $sv = & $newBtn 'Save the report...' 'NavBtn' 13
        $sv.Add_Click({ Save-GuiLaptopReport })
        $again = & $newBtn 'Start again' 'NavBtn' 13
        $again.Add_Click({ $script:GuiLapVerdict.Clear(); $script:GuiLapNote.Clear(); $script:GuiLapStep = 0; Show-GuiLaptop -Redraw -Fresh })
        foreach ($b in @($cp, $sv, $again)) { [void]$acts.Children.Add($b) }
        [void]$stack.Children.Add($acts)
    }
    else {
        $txt = & $newText ([string]$step.Text) 13.5 'Text' $false
        $txt.Margin = New-Object Windows.Thickness 0, 0, 0, 10
        [void]$stack.Children.Add($txt)
        if ($step.Good) {
            $l1 = & $newLead 'Fine if' 'Good' ([string]$step.Good)
            $l1.Margin = New-Object Windows.Thickness 0, 0, 0, 3
            [void]$stack.Children.Add($l1)
            $l2 = & $newLead 'Problem if' 'Warn' ([string]$step.Bad)
            $l2.Margin = New-Object Windows.Thickness 0, 0, 0, 12
            [void]$stack.Children.Add($l2)
        }
        # what Windows found by itself for this part (camera, sound)
        foreach ($it in $items) {
            if ($it.Key -eq $step.Key -and $it.Manual -and $it.Text -and ($step.Id -eq 'camera' -or $step.Id -eq 'sound' -or $step.Id -eq 'keyboard' -or $step.Id -eq 'screen')) {
                $role = 'Dim'
                $lines = @(([string]$it.Text) -split "`n")
                $shown = $lines[0]
                if ($step.Id -eq 'camera' -or $step.Id -eq 'sound') { $shown = ('Windows found: ' + (($lines | Select-Object -First 2) -join ' / ')) }
                if ($it.State -eq 0 -and ($step.Id -eq 'camera' -or $step.Id -eq 'sound')) { $role = 'Warn' }
                if ($step.Id -eq 'keyboard' -or $step.Id -eq 'screen') { if ($lines.Count -gt 1) { $shown = ($lines | Select-Object -Skip 1) -join ' ' } else { $shown = '' } }
                if ($shown) {
                    $nt = & $newText $shown 12 $role $false
                    $nt.Margin = New-Object Windows.Thickness 0, 0, 0, 10
                    [void]$stack.Children.Add($nt)
                }
            }
        }
        if (@($step.Actions).Count -gt 0) {
            $acts = New-Object Windows.Controls.WrapPanel
            $acts.Margin = New-Object Windows.Thickness 0, 0, 0, 4
            foreach ($act in @($step.Actions)) {
                $ab = & $newBtn ([string]$act.Text) 'PrimaryBtn' 13.5
                $ab.Tag = $act.Do
                $ab.Add_Click({ param($sender, $e) try { & $sender.Tag } catch { Add-GuiLogLine 'Warn' ('That could not be started: ' + $_.Exception.Message) } })
                [void]$acts.Children.Add($ab)
            }
            [void]$stack.Children.Add($acts)
        }

        # ---- the answer ----
        $sep = New-Object Windows.Controls.Border
        $sep.Height = 1
        $sep.Margin = New-Object Windows.Thickness 0, 6, 0, 12
        $sep.SetResourceReference([Windows.Controls.Border]::BackgroundProperty, 'CardHover')
        [void]$stack.Children.Add($sep)
        $verdicts = New-Object Windows.Controls.WrapPanel
        $cur = [string]$script:GuiLapVerdict[$step.Key]
        $okB = & $newBtn 'It works' 'PrimaryBtn' 13.5
        $okB.Tag = ($step.Key + ':pass')
        $badB = & $newBtn 'Problem' 'NavBtn' 13.5
        $badB.SetResourceReference([Windows.Controls.Control]::ForegroundProperty, 'Warn')
        $badB.Tag = ($step.Key + ':fail')
        $skB = & $newBtn 'Skip' 'NavBtn' 13.5
        $skB.SetResourceReference([Windows.Controls.Control]::ForegroundProperty, 'Dim')
        $skB.Tag = ($step.Key + ':skip')
        $skB.ToolTip = 'Not needed, or the customer does not want it tested. It is listed as skipped in the report.'
        $pick = { param($sender, $e) $bits = ([string]$sender.Tag) -split ':'; $script:GuiLapVerdict[$bits[0]] = $bits[1]; Set-GuiLapStep ([int]$script:GuiLapStep + 1) }
        $okB.Add_Click($pick)
        $badB.Add_Click($pick)
        $skB.Add_Click($pick)
        [void]$verdicts.Children.Add($okB)
        [void]$verdicts.Children.Add($badB)
        [void]$verdicts.Children.Add($skB)
        [void]$stack.Children.Add($verdicts)
        $hint = 'Not sure, or not needed? Skip it - you can come back any time.'
        if ($cur) {
            $said = 'a problem'
            if ($cur -eq 'pass') { $said = 'works' } elseif ($cur -eq 'skip') { $said = 'skipped' }
            $hint = 'Marked as: ' + $said
            if ($script:GuiLapNote.Contains($step.Key) -and $script:GuiLapNote[$step.Key]) { $hint += ('  -  ' + [string]$script:GuiLapNote[$step.Key]) }
        }
        [void]$stack.Children.Add((& $newText $hint 11.5 'Dim' $false))
    }

    # ---- back / next ----
    $nav = New-Object Windows.Controls.DockPanel
    $nav.Margin = New-Object Windows.Thickness 12, 10, 0, 0
    $nav.MaxWidth = 720
    $nav.HorizontalAlignment = 'Stretch'
    $detail = & $newBtn 'Technical details' 'NavBtn' 12
    $detail.Margin = New-Object Windows.Thickness 0, 0, 0, 0
    $detail.SetResourceReference([Windows.Controls.Control]::ForegroundProperty, 'Dim')
    $detail.Add_Click({ $script:GuiLapView = 'list'; Show-GuiLaptop -Redraw })
    [Windows.Controls.DockPanel]::SetDock($detail, 'Right')
    [void]$nav.Children.Add($detail)
    if ($idx -gt 0) {
        $back = & $newBtn 'Back' 'NavBtn' 12.5
        [Windows.Controls.DockPanel]::SetDock($back, 'Left')
        [void]$nav.Children.Add($back)
        $back.Add_Click({ Set-GuiLapStep ([int]$script:GuiLapStep - 1) })
    }
    if ($idx -lt $lastIdx) {
        $nextText = 'Next'
        if ($step.Id -eq 'auto') { $nextText = 'Continue' }
        $next = & $newBtn $nextText 'NavBtn' 12.5
        $next.Add_Click({ Set-GuiLapStep ([int]$script:GuiLapStep + 1) })
        [Windows.Controls.DockPanel]::SetDock($next, 'Left')
        [void]$nav.Children.Add($next)
        if ($step.Id -ne 'auto') {
            $rest = & $newBtn 'Skip all the rest' 'NavBtn' 12
            $rest.SetResourceReference([Windows.Controls.Control]::ForegroundProperty, 'Dim')
            $rest.ToolTip = 'Marks every test you have not answered yet as skipped and shows the result.'
            $rest.Add_Click({
                foreach ($sp in @(Get-GuiLapSteps)) {
                    if ($sp.Key -and -not [string]$script:GuiLapVerdict[$sp.Key]) { $script:GuiLapVerdict[$sp.Key] = 'skip' }
                }
                Set-GuiLapStep 99
            })
            [Windows.Controls.DockPanel]::SetDock($rest, 'Left')
            [void]$nav.Children.Add($rest)
        }
    }
    $holder = New-Object Windows.Controls.StackPanel
    [void]$holder.Children.Add($nav)
    [Windows.Controls.Grid]::SetColumn($holder, 1)
    [Windows.Controls.Grid]::SetRow($holder, 1)
    $rd = New-Object Windows.Controls.RowDefinition
    $rd.Height = [Windows.GridLength]::Auto
    $rd2 = New-Object Windows.Controls.RowDefinition
    $rd2.Height = [Windows.GridLength]::Auto
    [void]$grid.RowDefinitions.Add($rd)
    [void]$grid.RowDefinitions.Add($rd2)
    [void]$grid.Children.Add($card)
    [void]$grid.Children.Add($holder)
    [void]$page.Children.Add($grid)
    Start-GuiFadeIn $card 0
}

function script:Show-GuiLaptopList {
    $w = $script:GuiWindow
    $page = $w.FindName('Page')
    $items = @(Get-GuiLaptopItems)
    $pass = 0; $fail = 0; $todo = 0
    foreach ($it in $items) {
        if ($it.State -eq 1) { $pass++ } elseif ($it.State -eq 0) { $fail++ } elseif ($it.State -eq 3 -or $it.State -eq -1) { $todo++ }
    }
    $hero = New-Object Windows.Controls.Border
    $hero.CornerRadius = New-Object Windows.CornerRadius 12
    $hero.Padding = New-Object Windows.Thickness 16, 12, 16, 12
    $hero.Margin = New-Object Windows.Thickness 0, 0, 0, 10
    $hero.SetResourceReference([Windows.Controls.Border]::BackgroundProperty, 'Card')
    $hs = New-Object Windows.Controls.StackPanel
    $hl = New-Object Windows.Controls.TextBlock
    $hl.Text = 'SYSTEM CHECK - ALL DETAILS'
    $hl.FontSize = 10
    $hl.FontWeight = [Windows.FontWeights]::SemiBold
    $hl.SetResourceReference([Windows.Controls.TextBlock]::ForegroundProperty, 'Group')
    [void]$hs.Children.Add($hl)
    $ht = New-Object Windows.Controls.TextBlock
    $ht.FontSize = 15
    $ht.FontWeight = [Windows.FontWeights]::SemiBold
    $ht.TextWrapping = 'Wrap'
    $role = 'Text'
    if ($fail -gt 0) { $ht.Text = ('{0} problem(s) found   -   {1} passed   -   {2} still to check' -f $fail, $pass, $todo); $role = 'Warn' }
    elseif ($todo -gt 0) { $ht.Text = ('{0} passed   -   {1} still to check' -f $pass, $todo) }
    else { $ht.Text = ('All {0} checks passed - ready to hand over' -f $pass); $role = 'Good' }
    $ht.SetResourceReference([Windows.Controls.TextBlock]::ForegroundProperty, $role)
    [void]$hs.Children.Add($ht)
    $hi = New-Object Windows.Controls.TextBlock
    $hi.Text = 'The list fills in by itself. For screen, keyboard, touchpad, camera, sound and ports use the buttons, then mark Pass or Fail.'
    $hi.FontSize = 11.5
    $hi.TextWrapping = 'Wrap'
    $hi.Margin = New-Object Windows.Thickness 0, 3, 0, 0
    $hi.SetResourceReference([Windows.Controls.TextBlock]::ForegroundProperty, 'Dim')
    [void]$hs.Children.Add($hi)
    $hero.Child = $hs
    [void]$page.Children.Add($hero)

    $bar = New-Object Windows.Controls.WrapPanel
    $bar.Margin = New-Object Windows.Thickness 0, 0, 0, 8
    $newBtn = {
        param($text)
        $b = New-Object Windows.Controls.Button
        $b.Style = $script:GuiWindow.FindResource('NavBtn')
        $b.Content = $text
        $b.Padding = New-Object Windows.Thickness 14, 6, 14, 6
        $b.Margin = New-Object Windows.Thickness 0, 0, 8, 6
        $b
    }
    $again = & $newBtn 'Check again'
    $again.Add_Click({ Show-GuiLaptop -Redraw -Fresh })
    $cp = & $newBtn 'Copy report'
    $cp.Add_Click({ param($sender, $e) if (Set-GuiClipboard (Get-GuiLaptopReport)) { Show-GuiCopied $sender 'Copy report' } })
    $sv = & $newBtn 'Save report...'
    $sv.Add_Click({ Save-GuiLaptopReport })
    $rs = & $newBtn 'Clear my marks'
    $rs.Add_Click({ $script:GuiLapVerdict.Clear(); $script:GuiLapNote.Clear(); Show-GuiLaptop -Redraw })
    $gd = & $newBtn 'Guided test'
    $gd.Add_Click({ $script:GuiLapView = 'wizard'; Show-GuiLaptop -Redraw })
    foreach ($b in @($gd, $again, $cp, $sv, $rs)) { [void]$bar.Children.Add($b) }
    [void]$page.Children.Add($bar)

    foreach ($it in $items) {
        $state = [int]$it.State
        $mark = '[ .. ]'; $mrole = 'Dim'; $trole = 'Text'
        if ($state -eq 1) { $mark = '[ OK ]'; $mrole = 'Good' }
        elseif ($state -eq 0) { $mark = '[FAIL]'; $mrole = 'Warn'; $trole = 'Warn' }
        elseif ($state -eq 2) { $mark = '[ i ]'; $mrole = 'Dim' }
        elseif ($state -eq 3) { $mark = '[ ? ]'; $mrole = 'Accent' }
        elseif ($state -eq 4) { $mark = '[skip]'; $mrole = 'Dim' }
        $row = New-Object Windows.Controls.Border
        $row.CornerRadius = New-Object Windows.CornerRadius 10
        $row.Padding = New-Object Windows.Thickness 12, 9, 12, 9
        $row.Margin = New-Object Windows.Thickness 0, 0, 0, 6
        $row.SetResourceReference([Windows.Controls.Border]::BackgroundProperty, 'Card')
        $dock = New-Object Windows.Controls.DockPanel
        $m = New-Object Windows.Controls.TextBlock
        $m.Text = $mark
        $m.Width = 56
        $m.FontFamily = New-Object Windows.Media.FontFamily 'Consolas'
        $m.FontWeight = [Windows.FontWeights]::Bold
        $m.VerticalAlignment = 'Top'
        $m.SetResourceReference([Windows.Controls.TextBlock]::ForegroundProperty, $mrole)
        [Windows.Controls.DockPanel]::SetDock($m, 'Left')
        [void]$dock.Children.Add($m)
        $nm = New-Object Windows.Controls.TextBlock
        Set-GuiIconText $nm ([string]$it.Name) (Get-GuiLapIcon ([string]$it.Key)) 15 'Group'
        $nm.Width = 170
        $nm.FontWeight = [Windows.FontWeights]::SemiBold
        $nm.VerticalAlignment = 'Top'
        $nm.SetResourceReference([Windows.Controls.TextBlock]::ForegroundProperty, 'Text')
        [Windows.Controls.DockPanel]::SetDock($nm, 'Left')
        [void]$dock.Children.Add($nm)

        $right = New-Object Windows.Controls.WrapPanel
        $right.MaxWidth = 330
        $right.HorizontalAlignment = 'Right'
        $right.Margin = New-Object Windows.Thickness 10, 0, 0, 0
        foreach ($act in @($it.Actions)) {
            if (-not $act -or -not $act.Text) { continue }
            $ab = New-Object Windows.Controls.Button
            $ab.Style = $w.FindResource('NavBtn')
            $ab.Content = [string]$act.Text
            $ab.Padding = New-Object Windows.Thickness 10, 3, 10, 3
            $ab.FontSize = 11.5
            $ab.Margin = New-Object Windows.Thickness 4, 0, 0, 4
            $ab.Tag = $act.Do
            $ab.Add_Click({ param($sender, $e) try { & $sender.Tag } catch { Add-GuiLogLine 'Warn' ('That could not be started: ' + $_.Exception.Message) } })
            [void]$right.Children.Add($ab)
        }
        if ($it.Manual) {
            foreach ($vv in @('pass', 'fail', 'skip')) {
                $vb = New-Object Windows.Controls.Button
                $vb.Style = $w.FindResource('NavBtn')
                if ($vv -eq 'pass') { $vb.Content = 'Pass' } elseif ($vv -eq 'fail') { $vb.Content = 'Fail' } else { $vb.Content = 'Skip' }
                $vb.Padding = New-Object Windows.Thickness 10, 3, 10, 3
                $vb.FontSize = 11.5
                $vb.Margin = New-Object Windows.Thickness 4, 0, 0, 4
                $vb.Tag = ($it.Key + ':' + $vv)
                if ($it.Verdict -eq $vv) {
                    if ($vv -eq 'pass') { $vb.SetResourceReference([Windows.Controls.Control]::BackgroundProperty, 'Good') } elseif ($vv -eq 'fail') { $vb.SetResourceReference([Windows.Controls.Control]::BackgroundProperty, 'Warn') } else { $vb.SetResourceReference([Windows.Controls.Control]::BackgroundProperty, 'Accent') }
                    $vb.SetResourceReference([Windows.Controls.Control]::ForegroundProperty, 'Bg')
                }
                $vb.Add_Click({ param($sender, $e) $bits = ([string]$sender.Tag) -split ':'; Set-GuiLapVerdict $bits[0] $bits[1] })
                [void]$right.Children.Add($vb)
            }
        }
        [Windows.Controls.DockPanel]::SetDock($right, 'Right')
        [void]$dock.Children.Add($right)

        $tx = New-Object Windows.Controls.TextBlock
        $tx.Text = [string]$it.Text
        $tx.TextWrapping = 'Wrap'
        $tx.VerticalAlignment = 'Top'
        $tx.SetResourceReference([Windows.Controls.TextBlock]::ForegroundProperty, $trole)
        [void]$dock.Children.Add($tx)
        $row.Child = $dock
        [void]$page.Children.Add($row)
    }
}

function script:Get-GuiReportText {
    # The handover report: this PC, its health, what ran in this session, and what still needs doing.
    $o = New-Object System.Collections.ArrayList
    $add = { param($x) [void]$o.Add([string]$x) }
    & $add ('HANDOVER REPORT   -   ' + [string]$script:Config.Title)
    & $add ('Created: ' + (Get-Date).ToString('yyyy-MM-dd HH:mm'))
    & $add ''
    & $add 'THIS PC'
    foreach ($label in @($script:GuiSysMap.Keys)) {
        $name = [string]$label
        if ($name.StartsWith('H.') -or $name.StartsWith('C.')) { continue }
        & $add ('  {0,-16}: {1}' -f $name, (([string]$script:GuiSysMap[$label]) -replace '\s*\r?\n\s*', ', '))
    }
    & $add ''
    & $add 'HARDWARE'
    $h = Get-GuiHealth 'H.Storage'
    if ($h) {
        $b = $h.Text -split '\|'
        & $add ('  Storage         : {0} in {1} internal disk(s)  -  SSD {2}, HDD {3}, other {4}, NVMe {5}, USB {6}' -f $b[6], $h.Pct, $b[0], $b[1], $b[2], $b[3], $b[5])
    }
    $h = Get-GuiHealth 'H.Disks'
    if ($h) { foreach ($d in ($h.Text -split ' ;; ')) { & $add ('      ' + $d) } }
    if ($script:GuiDiskMap -and $script:GuiDiskMap.Count -gt 1) { & $add '  Disk health     :'; foreach ($dl in @(Get-GuiDiskLines)) { & $add ('      ' + $dl) } }
    else { & $add '  Disk health     : not checked yet (menu > Disk health, key D)' }
    $rv = Get-GuiRamView
    if ($rv) {
        & $add ('  RAM slots       : {0}  -  {1}  -  {2}' -f $rv.Installed, $rv.Value, $rv.Line1)
        if ($rv.Line2) { & $add ('                    ' + $rv.Line2) }
        foreach ($m in @($rv.Detail)) { & $add ('      ' + $m) }
    }
    $h = Get-GuiHealth 'H.Display'
    if ($h) {
        $dp = $h.Text -split '\|'
        $line = ('  Display         : {0} x {1} at {2} Hz' -f $dp[0], $dp[1], $h.Pct)
        $hm = Get-GuiHealth 'H.DisplayModes'
        if ($hm) { $mp = $hm.Text -split '\|'; if ($mp.Count -ge 3 -and $mp[2]) { $line += ('  (can use ' + ($mp[2] -replace ',', ' / ') + ' Hz)') } }
        & $add $line
    }
    $h = Get-GuiHealth 'H.Ports'
    if ($h) {
        $pp = $h.Text -split '\|'
        if ([int]$pp[0] -gt 0) { & $add ('  SATA ports      : {0}, in use {1}, empty {2}  (as listed by the BIOS)' -f $pp[0], $pp[1], ([int]$pp[0] - [int]$pp[1])) }
        else { & $add ('  SATA drives     : {0} in use  (the BIOS does not list the ports)' -f $pp[1]) }
        if ([int]$pp[2] -gt 0) { & $add ('  M.2 slots       : {0}, in use {1}, free {2}  (as listed by the BIOS)' -f $pp[2], $pp[4], $pp[3]) }
    }
    $h = Get-GuiHealth 'H.Battery'
    if ($h) {
        if ($h.Pct -ge 0) {
            $line = ('  Battery         : {0}% of its original capacity' -f $h.Pct)
            $hc = Get-GuiHealth 'H.BatCycles'
            if ($hc -and $hc.Pct -gt 0) { $line += ('; {0} charge cycles' -f $hc.Pct) }
            & $add $line
        } elseif ($h.Pct -eq -1) { & $add '  Battery         : none (desktop PC)' }
        else { & $add '  Battery         : capacity not reported by this battery' }
    }
    & $add ''
    & $add 'CHECKS'
    foreach ($it in @(Get-GuiChecklistItems)) {
        $mark = '[..]'
        if ([int]$it[1] -eq 1) { $mark = '[OK]' } elseif ([int]$it[1] -eq 0) { $mark = '[ !]' } elseif ([int]$it[1] -eq 2) { $mark = '[ i]' }
        & $add ('  {0} {1,-20} {2}' -f $mark, $it[0], (([string]$it[2]) -replace ' ;; ', ', '))
    }
    & $add ''
    & $add 'SETUP IN THIS SESSION'
    if ($script:GuiHistory.Count -eq 0) { & $add '  Nothing was run from this window.' }
    for ($i = 0; $i -lt $script:GuiHistory.Count; $i++) {
        $item = $script:GuiHistory[$i]
        $nFailed = 0
        if ($item.Failed) { $nFailed = @($item.Failed).Count }
        $verdict = 'done'
        if ($nFailed -gt 0) { $verdict = ('done, but failed: ' + ((@($item.Failed) | ForEach-Object { if ($script:Catalog.Contains($_)) { [string]$script:Catalog[$_].Name } else { $_ } }) -join ', ')) }
        elseif ([string]$item.Code -ne '0') { $verdict = ('stopped (code {0})' -f $item.Code) }
        & $add ('  {0}  {1}   {2}' -f ([datetime]$item.At).ToString('HH:mm'), [string]$item.Label, $verdict)
    }
    if ($script:GuiRetry.Count -gt 0) {
        & $add ''
        & $add 'STILL FAILING (not installed)'
        foreach ($k in @($script:GuiRetry.Keys)) { & $add ('  - ' + [string]$script:GuiRetry[$k].Label) }
    }
    & $add ''
    return ($o.ToArray() -join "`r`n")
}

function script:Save-GuiReport {
    try {
        $dlg = New-Object Microsoft.Win32.SaveFileDialog
        $dlg.Title = 'Save the handover report'
        $dlg.Filter = 'Text file (*.txt)|*.txt'
        $dlg.FileName = ('Handover-{0}-{1}.txt' -f $env:COMPUTERNAME, (Get-Date).ToString('yyyyMMdd-HHmm'))
        $dlg.InitialDirectory = [Environment]::GetFolderPath('Desktop')
        if ($dlg.ShowDialog($script:GuiWindow) -eq $true) {
            [IO.File]::WriteAllText($dlg.FileName, (Get-GuiReportText), (New-Object Text.UTF8Encoding($true)))
            Add-GuiLogLine 'Good' ('Report saved: ' + $dlg.FileName)
        }
    } catch { Add-GuiLogLine 'Bad' ('Could not save the report: ' + $_.Exception.Message) }
}

function script:Set-GuiCompact {
    # Compact layout on or off: smaller cards, no card descriptions, tighter left list. Lists with ticks keep their ticks and use it next time.
    param([bool]$On)
    $script:GuiCompact = $On
    $text = 'Layout: Comfortable'
    if ($On) { $text = 'Layout: Compact' }
    Set-GuiLayoutSwitch $On
    Build-GuiSidebar
    if ($script:GuiChecklistOn) { Show-GuiChecklist -Redraw }
    elseif ($script:GuiLapOn) { Show-GuiLaptop -Redraw }
    elseif ($script:GuiAppsOn) { Show-GuiApps -Redraw }
    elseif ($script:GuiHome) { Show-GuiHome }
    elseif (Restore-GuiMarkerPage (Get-GuiPageMarker)) { }
    elseif ($script:GuiApplyBtn -and $script:GuiApplyBtn.IsVisible) { }
    else { Show-GuiPage $script:GuiMenuKey }
}

function script:Get-GuiAppDefaults {
    # The built-in list of common apps (winget ids). Your own list in winget-apps.json replaces it when it can be loaded.
    $d = [ordered]@{}
    $d['Browsers'] = @(@('Google.Chrome', 'Google Chrome'), @('Mozilla.Firefox', 'Mozilla Firefox'), @('Brave.Brave', 'Brave'), @('Opera.Opera', 'Opera'))
    $d['Everyday'] = @(@('7zip.7zip', '7-Zip'), @('RARLab.WinRAR', 'WinRAR'), @('VideoLAN.VLC', 'VLC media player'), @('Notepad++.Notepad++', 'Notepad++'), @('Adobe.Acrobat.Reader.64-bit', 'Adobe Acrobat Reader'), @('voidtools.Everything', 'Everything (file search)'), @('Zoom.Zoom', 'Zoom'), @('Telegram.TelegramDesktop', 'Telegram'), @('Spotify.Spotify', 'Spotify'))
    $d['Remote and support'] = @(@('AnyDeskSoftwareGmbH.AnyDesk', 'AnyDesk'), @('TeamViewer.TeamViewer', 'TeamViewer'), @('RustDesk.RustDesk', 'RustDesk'), @('Microsoft.PowerToys', 'PowerToys'))
    $d['Runtimes'] = @(@('Microsoft.VCRedist.2015+.x64', 'Visual C++ 2015-2022 (x64)'), @('Microsoft.VCRedist.2015+.x86', 'Visual C++ 2015-2022 (x86)'), @('Microsoft.DotNet.DesktopRuntime.8', '.NET Desktop Runtime 8'), @('Oracle.JavaRuntimeEnvironment', 'Java Runtime'))
    $d['Hardware tools'] = @(@('CPUID.CPU-Z', 'CPU-Z'), @('REALiX.HWiNFO', 'HWiNFO'), @('CrystalDewWorld.CrystalDiskInfo', 'CrystalDiskInfo'), @('CrystalDewWorld.CrystalDiskMark', 'CrystalDiskMark'), @('TechPowerUp.GPU-Z', 'GPU-Z'))
    $d['Developer and media'] = @(@('Microsoft.VisualStudioCode', 'Visual Studio Code'), @('Git.Git', 'Git'), @('Python.Python.3.12', 'Python 3.12'), @('OBSProject.OBSStudio', 'OBS Studio'))
    return $d
}

function script:Import-GuiAppList {
    # winget-apps.json:  { "Category": [ { "Id": "Vendor.App", "Name": "Shown name" }, ... ], ... }
    param([string]$Json)
    $obj = $Json.TrimStart([char]0xFEFF) | ConvertFrom-Json
    $list = [ordered]@{}
    foreach ($prop in $obj.PSObject.Properties) {
        $items = New-Object System.Collections.ArrayList
        foreach ($it in @($prop.Value)) {
            $id = [string]$it.Id
            if ($id -notmatch '^[A-Za-z0-9][A-Za-z0-9._+\-]*$') { continue }
            $nm = [string]$it.Name
            if (-not $nm) { $nm = $id }
            [void]$items.Add(@($id, $nm))
        }
        if ($items.Count -gt 0) { $list[[string]$prop.Name] = $items.ToArray() }
    }
    if ($list.Count -gt 0) { $script:GuiAppList = $list }
}

function script:Start-GuiAppListFetch {
    # Your own lists, in the background: the common apps (AppList) and your favourites (FavouritesList). The page shows the built-in list until they arrive.
    if ($script:GuiAppListTried) { return }
    $script:GuiAppListTried = $true
    foreach ($pair in @(@('List', 'AppList'), @('Fav', 'FavouritesList'), @('Index', 'AppIndex'))) {
        try {
            $url = [string](Get-Prop $script:Config $pair[1] '')
            if (-not $url) { continue }
            $url = Expand-Vars $url
            if ($pair[0] -ne 'Index') { $url = Add-CacheBuster $url }
            $client = New-Object Net.WebClient
            $client.Encoding = [Text.Encoding]::UTF8
            $script:GuiAppTasks[$pair[0]] = $client.DownloadStringTaskAsync([uri]$url)
        } catch { Write-Log ('App list: ' + $_.Exception.Message) 'WARN' }
    }
}

function script:Import-GuiAppFavourites {
    # { "Favourites": [ { "Id": "Vendor.App", "Name": "Shown name" }, ... ] }  -  these are pinned when the tab opens (once per window).
    param([string]$Json, [bool]$PinAll = $false)
    $obj = $Json.TrimStart([char]0xFEFF) | ConvertFrom-Json
    $items = New-Object System.Collections.ArrayList
    foreach ($prop in $obj.PSObject.Properties) {
        foreach ($it in @($prop.Value)) {
            $id = [string]$it.Id
            if ($id -notmatch '^[A-Za-z0-9][A-Za-z0-9._+\-]*$') { continue }
            $nm = [string]$it.Name
            if (-not $nm) { $nm = $id }
            [void]$items.Add(@($id, $nm))
            if ($PinAll -or -not $script:GuiAppAuto.Contains($id)) { $script:GuiAppAuto[$id] = $true; $script:GuiAppPins[$id] = $nm }
        }
    }
    $script:GuiAppFav = $items.ToArray()
}

function script:Update-GuiAppTasks {
    # Called from the window timer: picks up a finished download of the lists.
    $changed = $false
    foreach ($name in @('List', 'Fav', 'Index')) {
        $task = $script:GuiAppTasks[$name]
        if (-not $task -or -not $task.IsCompleted) { continue }
        $script:GuiAppTasks[$name] = $null
        try {
            if (-not $task.IsFaulted -and -not $task.IsCanceled) {
                if ($name -eq 'List') { Import-GuiAppList ([string]$task.Result); $changed = $true }
                elseif ($name -eq 'Fav') { Import-GuiAppFavourites ([string]$task.Result); $changed = $true }
                else { Import-GuiAppOnline ([string]$task.Result) }
            }
        } catch { Write-Log ('App list: ' + $_.Exception.Message) 'WARN' }
    }
    if ($changed -and $script:GuiAppsOn) { try { Show-GuiApps -Redraw } catch { Write-Log ('Apps refresh: ' + $_.Exception.Message) 'WARN' } }
}

function script:Import-GuiAppIndex {
    # What winget showed during this session (kept in memory only: a PC is set up once, so nothing is saved on it).
    if ($script:GuiAppIndex) { return }
    $script:GuiAppIndex = @{ Apps = @{}; Queries = @{}; Icons = @{} }
}

function script:Get-GuiNowSeconds {
    return [long][Math]::Floor(((Get-Date).ToUniversalTime() - (New-Object DateTime 1970, 1, 1)).TotalSeconds)
}

function script:Import-GuiAppOnline {
    # The online app list (apps-index.tsv in your repository, rebuilt every week): Id <TAB> Name <TAB> website. Searching it needs no winget call at all.
    param([string]$Text)
    $ids = New-Object 'System.Collections.Generic.List[string]'
    $names = New-Object 'System.Collections.Generic.List[string]'
    $hay = New-Object 'System.Collections.Generic.List[string]'
    $dom = @{}
    if (-not $script:GuiAppNoHome) { $script:GuiAppNoHome = @{} }
    foreach ($line in $Text.Split("`n")) {
        if (-not $line -or $line.StartsWith('#')) { continue }
        $f = $line.TrimEnd("`r").Split("`t")
        if ($f.Count -lt 2 -or -not $f[0]) { continue }
        $ids.Add($f[0])
        $names.Add($f[1])
        $hay.Add(($f[0] + ' ' + $f[1]).ToLower())
        if ($f.Count -gt 2 -and $f[2]) {
            if ($f[2] -eq '-') { $script:GuiAppNoHome[$f[0]] = $true } else { $dom[$f[0]] = $f[2] }
        }
    }
    if ($ids.Count -gt 0) {
        $script:GuiAppOnline = @{ Ids = $ids; Names = $names; Hay = $hay; Dom = $dom }
        Write-Log ('Online app list: {0} apps' -f $ids.Count)
    }
}

function script:Find-GuiAppIndex {
    # Searches the online list (instant): every word must be in the app's name or id. Exact and "starts with" matches come first. Sets GuiAppLocal.
    param([string]$Query)
    $words = @(($Query.ToLower() -split '\s+') | Where-Object { $_ })
    $rows = New-Object System.Collections.ArrayList
    $on = $script:GuiAppOnline
    if ($on -and $words.Count -gt 0) {
        $found = New-Object System.Collections.ArrayList
        $first = [string]$words[0]
        $whole = ($words -join ' ')
        $n = $on.Ids.Count
        for ($i = 0; $i -lt $n; $i++) {
            $h = $on.Hay[$i]
            $ok = $true
            foreach ($wd in $words) { if (-not $h.Contains($wd)) { $ok = $false; break } }
            if (-not $ok) { continue }
            $nm = $on.Names[$i].ToLower()
            $score = 4
            if ($nm -eq $whole) { $score = 0 }
            elseif ($nm.StartsWith($first)) { $score = 1 }
            elseif ($on.Ids[$i].ToLower().StartsWith($first)) { $score = 2 }
            elseif ($nm.Contains(' ' + $first)) { $score = 3 }
            [void]$found.Add(@($score, $nm.Length, $i))
            if ($found.Count -ge 2000) { break }
        }
        $top = @($found | Sort-Object @{ Expression = { $_[0] } }, @{ Expression = { $_[1] } } | Select-Object -First 30)
        foreach ($t in $top) { [void]$rows.Add(@([string]$on.Ids[[int]$t[2]], [string]$on.Names[[int]$t[2]], '', 'winget')) }
    }
    $script:GuiAppLocal = $rows.ToArray()
}

function script:Start-GuiAppHomes {
    # Finds the website of apps we do not know yet (winget has it in each app's details), in the background. The icon comes from that site.
    param([string[]]$Ids)
    if ([string](Get-Prop $script:Config 'AppIcons' 'On') -eq 'Off') { return }
    if ($script:GuiAppHomeBusy -and $script:GuiAppHomeAt -and (((Get-Date) - $script:GuiAppHomeAt).TotalSeconds -lt 90)) { return }
    Import-GuiAppIndex
    if (-not $script:GuiAppNoHome) { $script:GuiAppNoHome = @{} }
    $need = New-Object System.Collections.ArrayList
    foreach ($id in $Ids) {
        if ($id -notmatch '^[A-Za-z0-9][A-Za-z0-9._+\-]*$') { continue }
        if ($script:GuiAppNoHome.ContainsKey($id)) { continue }
        if (Get-GuiAppDomain $id) { continue }
        if (-not $need.Contains($id)) { [void]$need.Add($id) }
        if ($need.Count -ge 8) { break }
    }
    if ($need.Count -eq 0) { return }
    $file = Join-Path $script:WorkDir 'apphomes.txt'
    Remove-Item -LiteralPath $file -Force -ErrorAction SilentlyContinue
    $script:GuiAppHomeBusy = $true
    $script:GuiAppHomeAt = Get-Date
    $script:GuiAppHomeIds = $need.ToArray()
    Start-GuiAction 'WINGETHOME' ($file + '|' + ($need -join ',')) -Silent -JsonPath $file
}

function script:Import-GuiAppHomes {
    param([string]$Path)
    $script:GuiAppHomeBusy = $false
    Import-GuiAppIndex
    if (-not $script:GuiAppNoHome) { $script:GuiAppNoHome = @{} }
    $got = @{}
    if ($Path -and (Test-Path -LiteralPath $Path)) {
        foreach ($line in [IO.File]::ReadAllLines($Path, [Text.Encoding]::UTF8)) {
            $cut = $line.IndexOf("`t")
            if ($cut -lt 1) { continue }
            $id = $line.Substring(0, $cut)
            $url = $line.Substring($cut + 1).Trim()
            $hostName = ''
            try { if ($url) { $hostName = ([uri]$url).Host } } catch { $hostName = '' }
            $hostName = $hostName -replace '^www\.', ''
            if ($hostName -and $hostName -notmatch '(^|\.)(github\.com|gitlab\.com|sourceforge\.net|bitbucket\.org|codeberg\.org)$') {
                $script:GuiAppIndex.Icons[$id] = $hostName
                $got[$id] = $true
            }
        }
    }
    foreach ($id in @($script:GuiAppHomeIds)) { if (-not $got.ContainsKey($id)) { $script:GuiAppNoHome[$id] = $true } }
    if ($got.Count -gt 0 -and $script:GuiAppsOn) { $script:GuiAppsDirty = $true }
}

function script:Import-GuiAppResults {
    param([string]$Path)
    $script:GuiAppSearching = $false
    $script:GuiAppResults = @()
    if (-not $Path -or -not (Test-Path -LiteralPath $Path)) { $script:GuiAppStatus = 'No answer from winget.'; return }
    $list = New-Object System.Collections.ArrayList
    $status = ''
    foreach ($line in [IO.File]::ReadAllLines($Path, [Text.Encoding]::UTF8)) {
        $cut = $line.IndexOf("`t")
        if ($cut -lt 1) { continue }
        $id = $line.Substring(0, $cut)
        $rest = $line.Substring($cut + 1)
        if ($id -eq 'ERROR') { $status = $rest; continue }
        $bits = $rest -split '\|', 3
        $ver = ''; $src = ''
        if ($bits.Count -gt 1) { $ver = $bits[1] }
        if ($bits.Count -gt 2) { $src = $bits[2] }
        [void]$list.Add(@($id, $bits[0], $ver, $src))
    }
    $script:GuiAppResults = $list.ToArray()
    if ($list.Count -gt 0) {
        $script:GuiAppStatus = ('{0} result(s). Tick the ones you want to pin.' -f $list.Count)
        try {                                                          # remember them: the next search of the same words answers at once
            Import-GuiAppIndex
            $qrow = New-Object System.Collections.ArrayList
            [void]$qrow.Add([string](Get-GuiNowSeconds))
            foreach ($r in $script:GuiAppResults) { $script:GuiAppIndex.Apps[[string]$r[0]] = @([string]$r[1], [string]$r[2], [string]$r[3]); [void]$qrow.Add([string]$r[0]) }
            if ($script:GuiAppLastQuery) { $script:GuiAppIndex.Queries[[string]$script:GuiAppLastQuery] = $qrow.ToArray() }
            Start-GuiAppHomes @($script:GuiAppResults | ForEach-Object { [string]$_[0] })
        } catch { Write-Log ('App index: ' + $_.Exception.Message) 'WARN' }
    } elseif (@($script:GuiAppLocal).Count -gt 0) {
        $script:GuiAppResults = @($script:GuiAppLocal)
        $script:GuiAppStatus = ('winget found nothing new - showing {0} app(s) from the online app list.' -f @($script:GuiAppLocal).Count)
    } else { $script:GuiAppStatus = $status }
}

function script:Start-GuiAppSearch {
    $q = ([string]$script:GuiAppQuery).Trim()
    if (-not $q) { $script:GuiAppStatus = 'Type the name of an app first.'; Show-GuiApps -Redraw; return }
    if ($script:GuiAppSearching) { return }
    $qk = $q.ToLower()
    $script:GuiAppLastQuery = $qk
    Import-GuiAppIndex
    Find-GuiAppIndex $q
    if (@($script:GuiAppLocal).Count -gt 0 -and $script:GuiAppServed -ne $qk) {         # the online list knows it: answer at once, no winget call
        $script:GuiAppServed = $qk
        $script:GuiAppResults = @($script:GuiAppLocal)
        $script:GuiAppStatus = ('{0} result(s) from the online app list. Search again to ask winget live.' -f @($script:GuiAppLocal).Count)
        Start-GuiAppHomes @($script:GuiAppResults | ForEach-Object { [string]$_[0] })
        Show-GuiApps -Redraw
        return
    }
    $entry = $null
    if ($script:GuiAppIndex.Queries.ContainsKey($qk)) { $entry = @($script:GuiAppIndex.Queries[$qk]) }
    if ($entry -and $entry.Count -gt 1 -and $script:GuiAppServed -ne $qk) {            # asked winget about it earlier in this session
        $cached = New-Object System.Collections.ArrayList
        for ($i = 1; $i -lt $entry.Count; $i++) {
            $cid = [string]$entry[$i]
            if ($script:GuiAppIndex.Apps.ContainsKey($cid)) {
                $v = @($script:GuiAppIndex.Apps[$cid])
                $ver = ''; $src = ''
                if ($v.Count -gt 1) { $ver = [string]$v[1] }
                if ($v.Count -gt 2) { $src = [string]$v[2] }
                [void]$cached.Add(@($cid, [string]$v[0], $ver, $src))
            }
        }
        if ($cached.Count -gt 0) {
            $script:GuiAppServed = $qk
            $script:GuiAppResults = $cached.ToArray()
            $script:GuiAppStatus = ('{0} result(s) from earlier in this session. Search again to ask winget afresh.' -f $cached.Count)
            Show-GuiApps -Redraw
            return
        }
    }
    $script:GuiAppServed = ''
    $file = Join-Path $script:WorkDir 'appsearch.txt'
    Remove-Item -LiteralPath $file -Force -ErrorAction SilentlyContinue
    $script:GuiAppSearching = $true
    $script:GuiAppResults = @($script:GuiAppLocal)
    if (@($script:GuiAppLocal).Count -gt 0) { $script:GuiAppStatus = ('Asking winget about "{0}" ... these {1} are from the online app list.' -f $q, @($script:GuiAppLocal).Count) }
    else { $script:GuiAppStatus = ('Searching for "{0}" ...' -f $q) }
    $srcPick = [string](Get-Prop $script:Config 'AppsSource' 'winget')
    if ($srcPick -notmatch '^[A-Za-z0-9]+$') { $srcPick = 'winget' }
    Start-GuiAction 'WINGETSEARCH' ($file + '|' + $srcPick + '|' + $q) -Silent -JsonPath $file
    Show-GuiApps -Redraw
}

function script:Start-GuiFadeIn {
    # A short fade-in (used when the Apps tab opens and when the search panel appears).
    param($Element, [int]$DelayMs = 0)
    try {
        $a = New-Object Windows.Media.Animation.DoubleAnimation
        $a.From = 0.0
        $a.To = 1.0
        $a.Duration = New-Object Windows.Duration ([TimeSpan]::FromMilliseconds(240))
        $a.BeginTime = [TimeSpan]::FromMilliseconds($DelayMs)
        $Element.BeginAnimation([Windows.UIElement]::OpacityProperty, $a)
    } catch { }
}

function script:Test-GuiAppsRunning {
    for ($i = 0; $i -lt $script:GuiJobs.Count; $i++) { if ($script:GuiJobs[$i].Key -eq 'WINGETAPPS') { return $true } }
    return $false
}

function script:Update-GuiAppsBar {
    # The pinned bar at the top, updated in place (a tick, install progress).
    if (-not $script:GuiAppsBarText -or -not $script:GuiAppsInstallBtn) { return }
    $n = $script:GuiAppPins.Count
    $running = Test-GuiAppsRunning
    if ($running) {
        $text = 'Installing ...'
        if ($script:GuiAppProgress) { $text = ('Installing  ' + $script:GuiAppProgress) }
        $script:GuiAppsBarText.Text = $text
        $script:GuiAppsInstallBtn.ToolTip = 'Installing ...'
        $script:GuiAppsInstallBtn.IsEnabled = $false
        $script:GuiAppsClearBtn.IsEnabled = $false
        if ($script:GuiAppsProg) { $script:GuiAppsProg.Visibility = 'Visible' }
        return
    }
    if ($script:GuiAppsProg) { $script:GuiAppsProg.Visibility = 'Collapsed' }
    if ($n -eq 0) { $script:GuiAppsBarText.Text = 'Nothing pinned yet. Pin the apps you want (click a tile), then install them all together.' }
    else {
        $names = New-Object System.Collections.ArrayList
        foreach ($k in @($script:GuiAppPins.Keys)) { [void]$names.Add([string]$script:GuiAppPins[$k]) }
        $text = ($names.ToArray() -join ',  ')
        if ($text.Length -gt 170) { $text = $text.Substring(0, 167) + '...' }
        $script:GuiAppsBarText.Text = ('{0} pinned:  {1}' -f $n, $text)
    }
    $script:GuiAppsInstallBtn.ToolTip = ('Install pinned ({0})  (Ctrl+Enter)' -f $n)
    $script:GuiAppsInstallBtn.IsEnabled = ($n -gt 0)
    $script:GuiAppsClearBtn.IsEnabled = ($n -gt 0)
    if ($script:GuiAppsCopyBtn) { $script:GuiAppsCopyBtn.IsEnabled = ($n -gt 0); $script:GuiAppsSaveBtn.IsEnabled = ($n -gt 0) }
}

function script:Invoke-GuiAppsInstall {
    if ($script:GuiAppPins.Count -eq 0) { Add-GuiLogLine 'Warn' 'Nothing is pinned yet.'; return }
    if (Test-GuiAppsRunning) { Add-GuiLogLine 'Warn' 'An install is already running - wait for it to finish.'; return }
    $ids = New-Object System.Collections.ArrayList
    foreach ($k in @($script:GuiAppPins.Keys)) { [void]$ids.Add([string]$k) }
    $script:GuiAppState = @{}
    $script:GuiAppProgress = ''
    foreach ($id in $ids) { Set-GuiAppState $id 'queued' }
    Start-GuiAction 'WINGETAPPS' ($ids.ToArray() -join ',')
    Update-GuiAppsBar
}

function script:Set-GuiAppTileLook {
    param($Btn, [bool]$Pinned)
    $info = $Btn.Tag
    if ($Pinned) {
        $info.Star.Text = [string][char]0x2605
        $info.Star.SetResourceReference([Windows.Controls.TextBlock]::ForegroundProperty, 'Accent')
        $Btn.SetResourceReference([Windows.Controls.Control]::BackgroundProperty, 'CardHover')
        $Btn.SetResourceReference([Windows.Controls.Control]::BorderBrushProperty, 'Accent')
    } else {
        $info.Star.Text = [string][char]0x2606
        $info.Star.SetResourceReference([Windows.Controls.TextBlock]::ForegroundProperty, 'Dim')
        $Btn.SetResourceReference([Windows.Controls.Control]::BackgroundProperty, 'Card')
        $Btn.SetResourceReference([Windows.Controls.Control]::BorderBrushProperty, 'CardHover')
    }
}

function script:Set-GuiAppState {
    # queued / installing / done / failed - shown on every tile of that app.
    param([string]$Id, [string]$State)
    $script:GuiAppState[$Id] = $State
    if (-not $script:GuiAppTiles.Contains($Id)) { return }
    foreach ($b in @($script:GuiAppTiles[$Id])) {
        $tb = $b.Tag.State
        $role = 'Dim'
        if ($State -eq 'queued') { $tb.Text = 'Waiting ...' }
        elseif ($State -eq 'installing') { $tb.Text = 'Installing ...'; $role = 'Accent' }
        elseif ($State -eq 'done') { $tb.Text = 'Installed'; $role = 'Good' }
        else { $tb.Text = 'Failed - see Live activity'; $role = 'Warn' }
        $tb.SetResourceReference([Windows.Controls.TextBlock]::ForegroundProperty, $role)
        $tb.Visibility = 'Visible'
    }
}

function script:Update-GuiAppState {
    # Reads the helper's progress lines ("[2/5] Installing X ...", "X: done.", "X: failed (code N).").
    param([string]$Line)
    $m = [regex]::Match($Line, '\[(\d+)/(\d+)\] Installing (\S+) \.\.\.')
    if ($m.Success) {
        $id = $m.Groups[3].Value
        $name = $id
        if ($script:GuiAppPins.Contains($id)) { $name = [string]$script:GuiAppPins[$id] }
        $script:GuiAppProgress = ('{0} of {1}  -  {2}' -f $m.Groups[1].Value, $m.Groups[2].Value, $name)
        Set-GuiAppState $id 'installing'
        Update-GuiAppsBar
        return
    }
    $m = [regex]::Match($Line, '(?:^|\|)(\S+): done\.')
    if ($m.Success) { Set-GuiAppState $m.Groups[1].Value 'done'; return }
    $m = [regex]::Match($Line, '(?:^|\|)(\S+): failed \(code')
    if ($m.Success) { Set-GuiAppState $m.Groups[1].Value 'failed' }
}

function script:Switch-GuiAppPin {
    param($Btn)
    $info = $Btn.Tag
    $pin = (-not $script:GuiAppPins.Contains($info.Id))
    if ($pin) { $script:GuiAppPins[$info.Id] = $info.Name } else { $script:GuiAppPins.Remove($info.Id) }
    foreach ($b in @($script:GuiAppTiles[$info.Id])) { Set-GuiAppTileLook $b $pin }
    Update-GuiAppsBar
}

function script:Get-GuiAppDomain {
    # Where an app's own icon can be found: its website. A curated list first, then a guess from the publisher name.
    param([string]$Id)
    if (-not $script:GuiAppDomains) {
        $script:GuiAppDomains = @{
            'google.chrome' = 'https://www.google.com/chrome/'; 'mozilla.firefox' = 'firefox.com'; 'brave.brave' = 'brave.com'; 'opera.opera' = 'opera.com'
            '7zip.7zip' = '7-zip.org'; 'rarlab.winrar' = 'win-rar.com'; 'videolan.vlc' = 'videolan.org'; 'notepad++.notepad++' = 'notepad-plus-plus.org'
            'adobe.acrobat.reader.64-bit' = 'adobe.com'; 'voidtools.everything' = 'voidtools.com'; 'zoom.zoom' = 'zoom.us'; 'telegram.telegramdesktop' = 'telegram.org'
            'spotify.spotify' = 'spotify.com'; 'anydesksoftwaregmbh.anydesk' = 'anydesk.com'; 'teamviewer.teamviewer' = 'teamviewer.com'; 'rustdesk.rustdesk' = 'rustdesk.com'
            'microsoft.powertoys' = 'https://github.com/microsoft/PowerToys'; 'cpuid.cpu-z' = 'cpuid.com'; 'realix.hwinfo' = 'hwinfo.com'
            'crystaldewworld.crystaldiskinfo' = 'crystalmark.info'; 'crystaldewworld.crystaldiskmark' = 'crystalmark.info'; 'techpowerup.gpu-z' = 'techpowerup.com'
            'microsoft.visualstudiocode' = 'code.visualstudio.com'; 'git.git' = 'git-scm.com'; 'obsproject.obsstudio' = 'obsproject.com'; 'oracle.javaruntimeenvironment' = 'java.com'
        }
        $script:GuiAppPublishers = @{
            'microsoft' = 'microsoft.com'; 'google' = 'google.com'; 'mozilla' = 'mozilla.org'; 'adobe' = 'adobe.com'; 'oracle' = 'oracle.com'; 'apple' = 'apple.com'
            'valve' = 'steampowered.com'; 'discord' = 'discord.com'; 'slack' = 'slack.com'; 'notion' = 'notion.so'; 'dropbox' = 'dropbox.com'; 'jetbrains' = 'jetbrains.com'
            'github' = 'github.com'; 'python' = 'python.org'; 'openjs' = 'nodejs.org'; 'nvidia' = 'nvidia.com'; 'amd' = 'amd.com'; 'intel' = 'intel.com'
            'logitech' = 'logitech.com'; 'qbittorrent' = 'qbittorrent.org'; 'audacity' = 'audacityteam.org'; 'gimp' = 'gimp.org'; 'inkscape' = 'inkscape.org'
            'thedocumentfoundation' = 'libreoffice.org'; 'whatsapp' = 'whatsapp.com'; 'openwhispersystems' = 'signal.org'; 'putty' = 'putty.org'; 'winscp' = 'winscp.net'
            'filezilla' = 'filezilla-project.org'; 'sumatrapdf' = 'sumatrapdfreader.org'; 'foxit' = 'foxit.com'; 'malwarebytes' = 'malwarebytes.com'; 'avast' = 'avast.com'
            'bitdefender' = 'bitdefender.com'; 'eset' = 'eset.com'; 'kaspersky' = 'kaspersky.com'; 'figma' = 'figma.com'; 'postman' = 'postman.com'; 'docker' = 'docker.com'
            'wireshark' = 'wireshark.org'; 'nextcloud' = 'nextcloud.com'; 'obsidian' = 'obsidian.md'; 'canonical' = 'ubuntu.com'; 'vmware' = 'vmware.com'
            'epicgames' = 'epicgames.com'; 'ubisoft' = 'ubisoft.com'; 'blizzard' = 'blizzard.com'; 'eaplayer' = 'ea.com'; 'hp' = 'hp.com'; 'dell' = 'dell.com'; 'lenovo' = 'lenovo.com'
            'realtek' = 'realtek.com'; 'asus' = 'asus.com'; 'razer' = 'razer.com'; 'corsair' = 'corsair.com'; 'steelseries' = 'steelseries.com'; 'sandboxie' = 'sandboxie-plus.com'
        }
    }
    $k = $Id.ToLower()
    Import-GuiAppIndex
    if ($script:GuiAppIndex.Icons.ContainsKey($Id)) { return [string]$script:GuiAppIndex.Icons[$Id] }     # found live this session (winget show)
    if ($script:GuiAppDomains.ContainsKey($k)) { return [string]$script:GuiAppDomains[$k] }
    if ($script:GuiAppOnline -and $script:GuiAppOnline.Dom.ContainsKey($Id)) { return [string]$script:GuiAppOnline.Dom[$Id] }     # the website listed in the online app list
    $pub = ($k -split '\.')[0]
    if ($script:GuiAppPublishers.ContainsKey($pub)) { return [string]$script:GuiAppPublishers[$pub] }
    return ''                                                                                           # unknown: the lookup in the background finds it, the letter shows until then
}

function script:Add-GuiAppIcon {
    # Shows the app's own icon on top of its coloured letter. Loads in the background; stays on the letter when offline or unknown.
    param([string]$Domain, $Image, $Letter, $Badge)
    if (-not $Domain -or [string](Get-Prop $script:Config 'AppIcons' 'On') -eq 'Off') { return }
    if (-not $script:GuiIconCache) { $script:GuiIconCache = @{}; $script:GuiIconSubs = @{} }
    $cache = $script:GuiIconCache
    $subs = $script:GuiIconSubs
    $white = [Windows.Media.Brushes]::White
    $show = {
        param($Img, $Let, $Bdg, $Bi)
        $Img.Source = $Bi
        $Img.Visibility = 'Visible'
        $Let.Visibility = 'Collapsed'
        $Bdg.Background = [Windows.Media.Brushes]::White
    }
    if ($cache.ContainsKey($Domain)) {
        $bi = $cache[$Domain]
        if (-not $bi) { return }
        if (-not $bi.IsDownloading) { & $show $Image $Letter $Badge $bi; return }
        if (-not $subs.ContainsKey($Domain)) { $subs[$Domain] = New-Object System.Collections.ArrayList }
        [void]$subs[$Domain].Add(@($Image, $Letter, $Badge))
        return
    }
    try {
        $url = $Domain
        if ($url -notmatch '^https?://') { $url = 'https://' + $url }
        $bi = New-Object Windows.Media.Imaging.BitmapImage
        $bi.BeginInit()
        $bi.UriSource = New-Object Uri ('https://www.google.com/s2/favicons?sz=64&domain_url=' + [Uri]::EscapeDataString($url))
        $bi.CacheOption = 'OnLoad'
        $bi.EndInit()
    } catch { $cache[$Domain] = $null; return }
    $cache[$Domain] = $bi
    $subs[$Domain] = New-Object System.Collections.ArrayList
    [void]$subs[$Domain].Add(@($Image, $Letter, $Badge))
    $dom = $Domain
    $bi.Add_DownloadCompleted({
        param($sender, $e)
        if ($sender.PixelWidth -lt 24) { $cache[$dom] = $null; $subs.Remove($dom); return }       # a tiny picture is the service's blank placeholder: keep the letter
        foreach ($x in @($subs[$dom])) { & $show $x[0] $x[1] $x[2] $sender }
        $subs.Remove($dom)
    }.GetNewClosure())
    $bi.Add_DownloadFailed({
        param($sender, $e)
        $cache[$dom] = $null
        $subs.Remove($dom)
    }.GetNewClosure())
    if (-not $bi.IsDownloading) { foreach ($x in @($subs[$Domain])) { & $show $x[0] $x[1] $x[2] $bi }; $subs.Remove($Domain) }
}

function script:New-GuiAppTile {
    # One app as a tile: coloured letter, name, id and a star. Click (or Space / Enter) pins or unpins it.
    param([string]$Id, [string]$Name, [string]$Sub)
    $btn = New-Object Windows.Controls.Button
    $btn.Style = $script:GuiWindow.FindResource('CardBtn')
    $btn.Width = 262
    $btn.Margin = New-Object Windows.Thickness 0, 0, 10, 10
    $btn.Padding = New-Object Windows.Thickness 10, 8, 10, 8
    if ($script:GuiCompact) { $btn.Width = 214; $btn.Margin = New-Object Windows.Thickness 0, 0, 8, 8; $btn.Padding = New-Object Windows.Thickness 8, 5, 8, 5 }
    $btn.HorizontalContentAlignment = 'Stretch'
    $dock = New-Object Windows.Controls.DockPanel

    $palette = @('#8B5CF6', '#22D3EE', '#34D399', '#FBBF24', '#F87171', '#60A5FA', '#F472B6', '#A3E635')
    $sum = 0
    foreach ($ch in $Id.ToCharArray()) { $sum += [int]$ch }
    $color = [Windows.Media.Color][Windows.Media.ColorConverter]::ConvertFromString($palette[$sum % $palette.Count])
    $badge = New-Object Windows.Controls.Border
    $badge.Width = 38; $badge.Height = 38
    $badge.CornerRadius = New-Object Windows.CornerRadius 10
    $badge.Margin = New-Object Windows.Thickness 0, 0, 10, 0
    $badge.VerticalAlignment = 'Center'
    $badge.Background = New-Object Windows.Media.SolidColorBrush $color
    $letter = New-Object Windows.Controls.TextBlock
    $first = '?'
    foreach ($ch in $Name.ToCharArray()) { if ([char]::IsLetterOrDigit($ch)) { $first = [string]$ch; break } }
    $letter.Text = $first.ToUpper()
    $letter.FontSize = 17
    $letter.FontWeight = [Windows.FontWeights]::Bold
    $letter.HorizontalAlignment = 'Center'
    $letter.VerticalAlignment = 'Center'
    $letter.SetResourceReference([Windows.Controls.TextBlock]::ForegroundProperty, 'Bg')
    $iconImg = New-Object Windows.Controls.Image
    $iconImg.Width = 26; $iconImg.Height = 26
    $iconImg.Stretch = 'Uniform'
    $iconImg.Visibility = 'Collapsed'
    [Windows.Media.RenderOptions]::SetBitmapScalingMode($iconImg, 'HighQuality')
    $badgeGrid = New-Object Windows.Controls.Grid
    [void]$badgeGrid.Children.Add($letter)
    [void]$badgeGrid.Children.Add($iconImg)
    $badge.Child = $badgeGrid
    [Windows.Controls.DockPanel]::SetDock($badge, 'Left')
    [void]$dock.Children.Add($badge)
    Add-GuiAppIcon (Get-GuiAppDomain $Id) $iconImg $letter $badge

    $star = New-Object Windows.Controls.TextBlock
    $star.FontSize = 19
    $star.VerticalAlignment = 'Center'
    $star.Margin = New-Object Windows.Thickness 8, 0, 0, 0
    [Windows.Controls.DockPanel]::SetDock($star, 'Right')
    [void]$dock.Children.Add($star)

    $stack = New-Object Windows.Controls.StackPanel
    $stack.VerticalAlignment = 'Center'
    $nameTb = New-Object Windows.Controls.TextBlock
    $nameTb.Text = $Name
    $nameTb.FontWeight = [Windows.FontWeights]::SemiBold
    $nameTb.TextTrimming = 'CharacterEllipsis'
    $nameTb.SetResourceReference([Windows.Controls.TextBlock]::ForegroundProperty, 'Text')
    [void]$stack.Children.Add($nameTb)
    $subTb = New-Object Windows.Controls.TextBlock
    $subTb.Text = $Sub
    $subTb.FontSize = 11
    $subTb.TextTrimming = 'CharacterEllipsis'
    $subTb.SetResourceReference([Windows.Controls.TextBlock]::ForegroundProperty, 'Dim')
    [void]$stack.Children.Add($subTb)
    $stateTb = New-Object Windows.Controls.TextBlock
    $stateTb.FontSize = 11
    $stateTb.FontWeight = [Windows.FontWeights]::SemiBold
    $stateTb.Visibility = 'Collapsed'
    [void]$stack.Children.Add($stateTb)
    [void]$dock.Children.Add($stack)
    $btn.Content = $dock
    $btn.ToolTip = ($Id + '   -   click to pin / unpin')
    $btn.Tag = @{ Id = $Id; Name = $Name; Star = $star; State = $stateTb }
    if (-not $script:GuiAppTiles.Contains($Id)) { $script:GuiAppTiles[$Id] = New-Object System.Collections.ArrayList }
    [void]$script:GuiAppTiles[$Id].Add($btn)
    Set-GuiAppTileLook $btn ($script:GuiAppPins.Contains($Id))
    if ($script:GuiAppState.Contains($Id)) { Set-GuiAppState $Id ([string]$script:GuiAppState[$Id]) }
    $btn.Add_Click({ param($s, $e) Switch-GuiAppPin $s })
    return $btn
}

function script:Set-GuiAppSearchOpen {
    param([bool]$On)
    $script:GuiAppSearchOpen = $On
    $p = $script:GuiAppSearchPanel
    if (-not $p) { return }
    try {
        if ($On) {
            $p.Visibility = 'Visible'
            Start-GuiFadeIn $p 0
            $p.UpdateLayout()
            [void]$script:GuiAppsBox.Focus()
        } else {
            $p.Visibility = 'Collapsed'
            if ($script:GuiAppsSearchBtn) { [void]$script:GuiAppsSearchBtn.Focus() }
        }
    } catch { }
}

function script:Get-GuiAppsJson {
    # The pinned apps as a small list file (the format of my-apps.json).
    $items = New-Object System.Collections.ArrayList
    foreach ($k in @($script:GuiAppPins.Keys)) { [void]$items.Add([ordered]@{ Id = [string]$k; Name = [string]$script:GuiAppPins[$k] }) }
    $obj = [ordered]@{ _help = 'My favourite apps for the Apps (winget) tab. Upload this file to your repository as my-apps.json and these apps are pinned every time the tab opens.'; Favourites = $items.ToArray() }
    return ($obj | ConvertTo-Json -Depth 5)
}

function script:Save-GuiAppsFile {
    try {
        $dlg = New-Object Microsoft.Win32.SaveFileDialog
        $dlg.Title = 'Save the pinned apps'
        $dlg.Filter = 'App list (*.json)|*.json'
        $dlg.FileName = 'my-apps.json'
        $dlg.InitialDirectory = [Environment]::GetFolderPath('Desktop')
        if ($dlg.ShowDialog($script:GuiWindow) -eq $true) {
            [IO.File]::WriteAllText($dlg.FileName, (Get-GuiAppsJson), (New-Object Text.UTF8Encoding($false)))
            Add-GuiLogLine 'Good' ('Saved: {0}  -  upload it to your repository as my-apps.json to pin these apps every time (or use Load list... from a USB stick).' -f $dlg.FileName)
        }
    } catch { Add-GuiLogLine 'Bad' ('Could not save the list: ' + $_.Exception.Message) }
}

function script:Import-GuiAppsFile {
    try {
        $dlg = New-Object Microsoft.Win32.OpenFileDialog
        $dlg.Title = 'Load an app list'
        $dlg.Filter = 'App list (*.json)|*.json|All files (*.*)|*.*'
        if ($dlg.ShowDialog($script:GuiWindow) -eq $true) {
            Import-GuiAppFavourites ([IO.File]::ReadAllText($dlg.FileName)) $true
            Add-GuiLogLine 'Good' ('Loaded {0} app(s) from {1} and pinned them.' -f @($script:GuiAppFav).Count, $dlg.FileName)
            if ($script:GuiAppsOn) { Show-GuiApps -Redraw }
        }
    } catch { Add-GuiLogLine 'Bad' ('Could not load the list: ' + $_.Exception.Message) }
}

function script:Show-GuiApps {
    # The Apps tab: search winget (behind the magnifier), pin apps as tiles, install the pinned ones together.
    param([switch]$Redraw)
    $w = $script:GuiWindow
    $page = $w.FindName('Page')
    $hadFocus = $false
    if ($Redraw -and $script:GuiAppsBox) { try { $hadFocus = $script:GuiAppsBox.IsKeyboardFocusWithin } catch { } }
    $script:GuiHome = $false
    Stop-GuiMonitor
    $script:GuiChecklistOn = $false
    $script:GuiAppsOn = $true
    $script:GuiLapOn = $false
    $script:GuiPageKeys = New-Object Collections.Generic.List[string]
    $script:GuiMenuKey = ''
    if (-not $Redraw) { $script:GuiStack.Clear() }
    $script:GuiAppTiles = @{}
    Start-GuiAppListFetch
    $animate = (-not $Redraw)
    $page.Children.Clear()
    Set-GuiPageTitle 'Apps (winget)' 'apps'
    $w.FindName('BackBtn').Visibility = 'Collapsed'
    foreach ($navKey in @($script:GuiNav.Keys)) {
        $role = 'Card'
        if ($navKey -eq '__APPS') { $role = 'CardHover' }
        $script:GuiNav[$navKey].SetResourceReference([Windows.Controls.Control]::BackgroundProperty, $role)
    }

    $h = Get-GuiHealth 'H.Winget'
    if ($h -and $h.Pct -ne 1) {
        $row = New-Object Windows.Controls.DockPanel
        $row.Margin = New-Object Windows.Thickness 0, 0, 0, 8
        if ($script:Catalog.Contains('WINGET')) {
            $fix = New-Object Windows.Controls.Button
            $fix.Style = $w.FindResource('NavBtn')
            $fix.Content = 'Install or repair winget'
            $fix.Padding = New-Object Windows.Thickness 12, 4, 12, 4
            $fix.FontSize = 12
            $fix.Margin = New-Object Windows.Thickness 14, 0, 0, 0
            $fix.Add_Click({ Open-GuiFromHome 'WINGET' })
            [Windows.Controls.DockPanel]::SetDock($fix, 'Right')
            [void]$row.Children.Add($fix)
        }
        $warn = New-Object Windows.Controls.TextBlock
        $warn.Text = '!  winget is not ready on this PC - installs will fail until it is.'
        $warn.VerticalAlignment = 'Center'
        $warn.SetResourceReference([Windows.Controls.TextBlock]::ForegroundProperty, 'Warn')
        [void]$row.Children.Add($warn)
        [void]$page.Children.Add($row)
    }

    # ---- the pinned bar ----
    $hero = New-Object Windows.Controls.Border
    $hero.CornerRadius = New-Object Windows.CornerRadius 12
    $hero.Padding = New-Object Windows.Thickness 16, 12, 16, 12
    $hero.Margin = New-Object Windows.Thickness 0, 0, 0, 10
    $hero.SetResourceReference([Windows.Controls.Border]::BackgroundProperty, 'Card')
    $dock = New-Object Windows.Controls.DockPanel
    $clear = New-Object Windows.Controls.Button
    $clear.Style = $w.FindResource('NavBtn')
    Set-GuiButtonIcon $clear 'clearlog' 'Group' 18
    $clear.ToolTip = 'Un-pin everything  (Ctrl+N)'
    $clear.Padding = New-Object Windows.Thickness 10, 8, 10, 8
    $clear.Margin = New-Object Windows.Thickness 8, 0, 0, 0
    $clear.VerticalAlignment = 'Center'
    [Windows.Controls.DockPanel]::SetDock($clear, 'Right')
    $install = New-Object Windows.Controls.Button
    $install.Style = $w.FindResource('PrimaryBtn')
    $install.FontSize = 13.5
    $install.Padding = New-Object Windows.Thickness 14, 9, 14, 9
    $install.Margin = New-Object Windows.Thickness 12, 0, 0, 0
    Set-GuiButtonIcon $install 'download' 'White' 20
    $install.ToolTip = 'Install pinned  (Ctrl+Enter)'
    $install.VerticalAlignment = 'Center'
    [Windows.Controls.DockPanel]::SetDock($install, 'Right')
    [void]$dock.Children.Add($clear)
    [void]$dock.Children.Add($install)
    $heroText = New-Object Windows.Controls.StackPanel
    $heroText.VerticalAlignment = 'Center'
    $heroLabel = New-Object Windows.Controls.TextBlock
    $heroLabel.Text = 'READY TO INSTALL'
    $heroLabel.FontSize = 10
    $heroLabel.FontWeight = [Windows.FontWeights]::SemiBold
    $heroLabel.SetResourceReference([Windows.Controls.TextBlock]::ForegroundProperty, 'Group')
    [void]$heroText.Children.Add($heroLabel)
    $barText = New-Object Windows.Controls.TextBlock
    $barText.TextWrapping = 'Wrap'
    $barText.FontSize = 13.5
    $barText.Margin = New-Object Windows.Thickness 0, 2, 0, 0
    $barText.SetResourceReference([Windows.Controls.TextBlock]::ForegroundProperty, 'Text')
    [void]$heroText.Children.Add($barText)
    $prog = New-Object Windows.Controls.ProgressBar
    $prog.IsIndeterminate = $true
    $prog.Height = 3
    $prog.BorderThickness = New-Object Windows.Thickness 0
    $prog.Margin = New-Object Windows.Thickness 0, 8, 0, 0
    $prog.Visibility = 'Collapsed'
    $prog.SetResourceReference([Windows.Controls.Control]::ForegroundProperty, 'Accent')
    $prog.SetResourceReference([Windows.Controls.Control]::BackgroundProperty, 'CardHover')
    [void]$heroText.Children.Add($prog)
    [void]$dock.Children.Add($heroText)
    $hero.Child = $dock
    [void]$page.Children.Add($hero)
    $script:GuiAppsBarText = $barText
    $script:GuiAppsInstallBtn = $install
    $script:GuiAppsClearBtn = $clear
    $script:GuiAppsProg = $prog
    $install.Add_Click({ Invoke-GuiAppsInstall })
    $clear.Add_Click({ $script:GuiAppPins.Clear(); Show-GuiApps -Redraw })
    $script:GuiApplyBtn = $install                       # Ctrl+Enter installs, Ctrl+N clears (the tick-list keys)
    $script:GuiBtnAll = $null; $script:GuiBtnDefaults = $null; $script:GuiBtnNone = $clear

    # ---- toolbar: the magnifier opens the search; the lists can be saved, loaded or copied ----
    $tools = New-Object Windows.Controls.WrapPanel
    $tools.Margin = New-Object Windows.Thickness 0, 0, 0, 8
    $newTool = {
        param($text, $tip)
        $b = New-Object Windows.Controls.Button
        $b.Style = $script:GuiWindow.FindResource('NavBtn')
        $b.Content = $text
        $b.ToolTip = $tip
        $b.Padding = New-Object Windows.Thickness 14, 6, 14, 6
        $b.Margin = New-Object Windows.Thickness 0, 0, 8, 6
        $b
    }
    $newIcon = {
        param($key, $tip)
        $b = & $newTool '' $tip
        Set-GuiButtonIcon $b $key 'Group' 18
        $b.Padding = New-Object Windows.Thickness 10, 8, 10, 8
        $b
    }
    $searchBtn = & $newIcon 'search' 'Search winget for any app  ( / or Ctrl+F )'
    $searchBtn.Add_Click({ Set-GuiAppSearchOpen (-not $script:GuiAppSearchOpen) })
    $saveBtn = & $newIcon 'save' 'Save the pinned apps as my-apps.json (upload it to your repository to pin them every time, or keep it on a USB stick)'
    $saveBtn.Add_Click({ Save-GuiAppsFile })
    $loadBtn = & $newIcon 'folderopen' 'Load a saved list (for example from a USB stick) and pin its apps'
    $loadBtn.Add_Click({ Import-GuiAppsFile })
    $copyBtn = & $newIcon 'copy' 'Copy the pinned apps as a list you can paste into your repository'
    $copyBtn.Add_Click({ param($sender, $e) if (Set-GuiClipboard (Get-GuiAppsJson)) { Show-GuiCopied $sender '' } })
    foreach ($b in @($searchBtn, $saveBtn, $loadBtn, $copyBtn)) { [void]$tools.Children.Add($b) }
    [void]$page.Children.Add($tools)
    $script:GuiAppsSearchBtn = $searchBtn
    $script:GuiAppsSaveBtn = $saveBtn
    $script:GuiAppsCopyBtn = $copyBtn
    Update-GuiAppsBar

    # ---- the search panel (hidden until the magnifier is used) ----
    $panel = New-Object Windows.Controls.Border
    $panel.CornerRadius = New-Object Windows.CornerRadius 20
    $panel.Padding = New-Object Windows.Thickness 14, 6, 8, 6
    $panel.Margin = New-Object Windows.Thickness 0, 0, 0, 10
    $panel.BorderThickness = New-Object Windows.Thickness 1
    $panel.SetResourceReference([Windows.Controls.Border]::BackgroundProperty, 'Card')
    $panel.SetResourceReference([Windows.Controls.Border]::BorderBrushProperty, 'Accent')
    if ($script:GuiAppSearchOpen) { $panel.Visibility = 'Visible' } else { $panel.Visibility = 'Collapsed' }
    $pstack = New-Object Windows.Controls.StackPanel
    $searchRow = New-Object Windows.Controls.DockPanel
    $closeBtn = New-Object Windows.Controls.Button
    $closeBtn.Style = $w.FindResource('NavBtn')
    Set-GuiButtonIcon $closeBtn 'close' 'Dim' 16
    $closeBtn.Padding = New-Object Windows.Thickness 8, 7, 8, 7
    $closeBtn.Margin = New-Object Windows.Thickness 2, 0, 0, 0
    $closeBtn.ToolTip = 'Close the search (Esc)'
    [Windows.Controls.DockPanel]::SetDock($closeBtn, 'Right')
    $pinId = New-Object Windows.Controls.Button
    $pinId.Style = $w.FindResource('NavBtn')
    Set-GuiButtonIcon $pinId 'pin' 'Group' 17
    $pinId.Padding = New-Object Windows.Thickness 8, 7, 8, 7
    $pinId.Margin = New-Object Windows.Thickness 4, 0, 0, 0
    $pinId.ToolTip = 'Pin by id: you know the exact winget id (for example Google.Chrome)? Type it here and pin it without searching'
    [Windows.Controls.DockPanel]::SetDock($pinId, 'Right')
    $go = New-Object Windows.Controls.Button
    $go.Style = $w.FindResource('PrimaryBtn')
    $go.FontSize = 13
    Set-GuiButtonIcon $go 'search' 'White' 17
    $go.ToolTip = 'Search winget  (Enter)'
    $go.Padding = New-Object Windows.Thickness 12, 7, 12, 7
    $go.Margin = New-Object Windows.Thickness 8, 0, 0, 0
    [Windows.Controls.DockPanel]::SetDock($go, 'Right')
    [void]$searchRow.Children.Add($closeBtn)
    [void]$searchRow.Children.Add($pinId)
    [void]$searchRow.Children.Add($go)
    $lead = New-GuiIconShape 'search' 18 'Accent'
    if ($lead) { $lead.Margin = New-Object Windows.Thickness 0, 0, 10, 0; $lead.VerticalAlignment = 'Center'; [Windows.Controls.DockPanel]::SetDock($lead, 'Left'); [void]$searchRow.Children.Add($lead) }
    $box = New-Object Windows.Controls.TextBox
    $box.Style = $w.FindResource('PillBox')
    $box.Text = [string]$script:GuiAppQuery
    $box.FontSize = 14
    $box.VerticalContentAlignment = 'Center'
    $box.VerticalAlignment = 'Center'
    $box.ToolTip = 'Search winget by name, then press Enter'
    $box.SetResourceReference([Windows.Controls.Control]::ForegroundProperty, 'Text')
    $box.SetResourceReference([Windows.Controls.Primitives.TextBoxBase]::CaretBrushProperty, 'Accent')
    [void]$searchRow.Children.Add($box)
    [void]$pstack.Children.Add($searchRow)
    $hint = New-Object Windows.Controls.TextBlock
    $hint.Text = 'Enter searches winget. Pin results by clicking them. Know the exact id (Vendor.App)? Type it and press Pin id.'
    $hint.FontSize = 11.5
    $hint.Margin = New-Object Windows.Thickness 2, 6, 0, 0
    $hint.TextWrapping = 'Wrap'
    $hint.SetResourceReference([Windows.Controls.TextBlock]::ForegroundProperty, 'Dim')
    [void]$pstack.Children.Add($hint)
    if ($script:GuiAppStatus) {
        $stt = New-Object Windows.Controls.TextBlock
        $stt.Text = [string]$script:GuiAppStatus
        $stt.FontSize = 12
        $stt.Margin = New-Object Windows.Thickness 2, 4, 0, 0
        $stt.TextWrapping = 'Wrap'
        $stt.SetResourceReference([Windows.Controls.TextBlock]::ForegroundProperty, 'Accent')
        [void]$pstack.Children.Add($stt)
    }
    $panel.Child = $pstack
    [void]$page.Children.Add($panel)
    $script:GuiAppSearchPanel = $panel
    $script:GuiAppsBox = $box
    $box.Add_TextChanged({ param($s, $e) $script:GuiAppQuery = [string]$s.Text })
    $box.Add_KeyDown({
        param($s, $e)
        if ($e.Key -eq 'Return') { $e.Handled = $true; Start-GuiAppSearch }
        elseif ($e.Key -eq 'Escape') { $e.Handled = $true; Set-GuiAppSearchOpen $false }
    })
    $go.Add_Click({ Start-GuiAppSearch })
    $closeBtn.Add_Click({ Set-GuiAppSearchOpen $false })
    $pinId.Add_Click({
        $q = ([string]$script:GuiAppQuery).Trim()
        if ($q -notmatch '^[A-Za-z0-9][A-Za-z0-9._+\-]*\.[A-Za-z0-9._+\-]+$') { $script:GuiAppStatus = 'That does not look like a winget id (it looks like Vendor.App). Use Search instead.'; Show-GuiApps -Redraw; return }
        $known = $false
        foreach ($x in @($script:GuiAppExtra)) { if ([string]$x[0] -eq $q) { $known = $true } }
        if (-not $known) { [void]$script:GuiAppExtra.Add(@($q, $q)) }
        $script:GuiAppPins[$q] = $q
        $script:GuiAppStatus = ('Pinned {0}. It is checked when it installs - a wrong id shows up as failed.' -f $q)
        Show-GuiApps -Redraw
    })

    # ---- the tiles ----
    $tileIndex = 0
    $addGrid = {
        param($Title, $Items, $WithSub)
        if (@($Items).Count -eq 0) { return }
        Add-GuiHomeHeading $page $Title
        $wrap = New-Object Windows.Controls.WrapPanel
        foreach ($it in @($Items)) {
            $sub = [string]$it[0]
            if ($WithSub -and $it.Count -gt 2 -and $it[2]) { $sub += ('   v' + $it[2]) }
            if ($WithSub -and $it.Count -gt 3 -and $it[3]) { $sub += ('   ' + $it[3]) }
            $tile = New-GuiAppTile ([string]$it[0]) ([string]$it[1]) $sub
            if ($animate) { $tile.Opacity = 0.0; Start-GuiFadeIn $tile ([Math]::Min($script:GuiAppTileN * 14, 420)); $script:GuiAppTileN++ }
            [void]$wrap.Children.Add($tile)
        }
        [void]$page.Children.Add($wrap)
    }
    $script:GuiAppTileN = 0
    if (@($script:GuiAppResults).Count -gt 0) {
        & $addGrid 'SEARCH RESULTS' $script:GuiAppResults $true
    }
    if ($script:GuiAppExtra.Count -gt 0) { & $addGrid 'ADDED BY ID' $script:GuiAppExtra.ToArray() $false }
    if (@($script:GuiAppFav).Count -gt 0) { & $addGrid 'MY FAVOURITES' $script:GuiAppFav $false }
    $catalog = $script:GuiAppList
    if (-not $catalog) { $catalog = Get-GuiAppDefaults }
    foreach ($cat in @($catalog.Keys)) { & $addGrid ([string]$cat).ToUpper() $catalog[$cat] $false }
    if ($animate) { Start-GuiFadeIn $hero 0; Start-GuiFadeIn $tools 60 }
    if ($hadFocus) { try { [void]$box.Focus(); $box.CaretIndex = $box.Text.Length } catch { } }
    if (-not $script:GuiAppWarmed) {                                       # once per window: winget's list is brought up to date now, not at the first search
        $script:GuiAppWarmed = $true
        try { Start-GuiAction 'WINGETWARM' '' -Silent } catch { }
    }
    if (-not $Redraw) {                                                    # every time the tab is opened: the next few apps without a known website
        $homeIds = New-Object System.Collections.ArrayList
        foreach ($cat in @($catalog.Keys)) { foreach ($it in @($catalog[$cat])) { [void]$homeIds.Add([string]$it[0]) } }
        foreach ($it in @($script:GuiAppFav)) { [void]$homeIds.Add([string]$it[0]) }
        Start-GuiAppHomes $homeIds.ToArray()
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
        $icRole = 'Group'
        if ($styleName -eq 'PrimaryBtn') { $icRole = 'White' }
        $b.Content = (New-GuiIconBlock ([string]$script:Catalog[$key].Name) (Get-GuiToolIconKey $key 'folder') 17 $icRole)
        $b.Tag = $key
        $b.Margin = New-Object Windows.Thickness 0, 0, 0, 8
        $b.HorizontalContentAlignment = 'Left'
        if ($script:GuiCompact) { $b.Padding = New-Object Windows.Thickness 12, 6, 12, 6; $b.Margin = New-Object Windows.Thickness 0, 0, 0, 5 }
        $b.Add_Click({ param($sender, $e) Invoke-GuiNav ([string]$sender.Tag) })
        $b
    }

    $homeBtn = New-Object Windows.Controls.Button
    $homeBtn.Style = $script:GuiWindow.FindResource('NavBtn')
    $homeBtn.Content = (New-GuiIconBlock 'Home' 'home' 17 'Group')
    $homeBtn.Tag = '__HOME'
    $homeBtn.Margin = New-Object Windows.Thickness 0, 0, 0, 8
    $homeBtn.HorizontalContentAlignment = 'Left'
    if ($script:GuiCompact) { $homeBtn.Padding = New-Object Windows.Thickness 12, 6, 12, 6; $homeBtn.Margin = New-Object Windows.Thickness 0, 0, 0, 5 }
    $homeBtn.ToolTip = 'Dashboard: PC health, quick start, this session'
    $homeBtn.Add_Click({
        Show-GuiHome
        if (-not $script:GuiHealthAt -or ((Get-Date) - [datetime]$script:GuiHealthAt).TotalSeconds -gt 60) { if ($script:GuiSysMap.Contains('H.Net')) { Start-GuiHealth } }
    })
    $script:GuiNav['__HOME'] = $homeBtn
    [void]$side.Children.Add($homeBtn)
    $appsBtn = New-Object Windows.Controls.Button
    $appsBtn.Style = $script:GuiWindow.FindResource('NavBtn')
    $appsBtn.Content = (New-GuiIconBlock 'Apps (winget)' 'apps' 17 'Group')
    $appsBtn.Tag = '__APPS'
    $appsBtn.Margin = New-Object Windows.Thickness 0, 0, 0, 8
    $appsBtn.HorizontalContentAlignment = 'Left'
    $appsBtn.ToolTip = 'Search winget, pin apps, install them together (key W)'
    if ($script:GuiCompact) { $appsBtn.Padding = New-Object Windows.Thickness 12, 6, 12, 6; $appsBtn.Margin = New-Object Windows.Thickness 0, 0, 0, 5 }
    $appsBtn.Add_Click({ Show-GuiApps })
    $script:GuiNav['__APPS'] = $appsBtn
    [void]$side.Children.Add($appsBtn)
    $lapBtn = New-Object Windows.Controls.Button
    $lapBtn.Style = $script:GuiWindow.FindResource('NavBtn')
    $lapBtn.Content = (New-GuiIconBlock 'System Check' 'check' 17 'Group')
    $lapBtn.Tag = '__LAPTOP'
    $lapBtn.Margin = New-Object Windows.Thickness 0, 0, 0, 8
    $lapBtn.HorizontalContentAlignment = 'Left'
    $lapBtn.ToolTip = 'Check a PC or laptop step by step: drives, memory, screen, keyboard, camera, Wi-Fi, Bluetooth, sound, battery (key L)'
    if ($script:GuiCompact) { $lapBtn.Padding = New-Object Windows.Thickness 12, 6, 12, 6; $lapBtn.Margin = New-Object Windows.Thickness 0, 0, 0, 5 }
    $lapBtn.Add_Click({ Show-GuiLaptop })
    $script:GuiNav['__LAPTOP'] = $lapBtn
    [void]$side.Children.Add($lapBtn)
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
    $script:GuiExtraKey = ''                                         # the Extra tab (your own tools): key E opens it
    foreach ($mk in $menuKeys) { if (([string]$script:Catalog[$mk].Name) -match 'extra|my tools|custom|own') { $script:GuiExtraKey = $mk; break } }
    if (-not $script:GuiExtraKey) { foreach ($mk in $menuKeys) { if ([string](Get-Prop $script:Catalog[$mk] 'Origin' '') -eq 'local') { $script:GuiExtraKey = $mk; break } } }

    # a small Ctrl+number hint on the first nine entries (the keys are handled in the window's key handler)
    $n = 0
    for ($i = 0; $i -lt $side.Children.Count; $i++) {
        $child = $side.Children[$i]
        if ($child -isnot [Windows.Controls.Button]) { continue }
        $n++
        $isExtra = ($script:GuiExtraKey -and [string]$child.Tag -eq $script:GuiExtraKey)
        if ($n -gt 9 -and -not $isExtra) { continue }
        $dock = New-Object Windows.Controls.DockPanel
        $hint = New-Object Windows.Controls.TextBlock
        if ($isExtra) { $hint.Text = 'E' } else { $hint.Text = ('Ctrl+' + $n) }
        $hint.FontSize = 10
        $hint.Opacity = 0.55
        $hint.VerticalAlignment = 'Center'
        $hint.Margin = New-Object Windows.Thickness 8, 0, 0, 0
        [Windows.Controls.DockPanel]::SetDock($hint, 'Right')
        if ($child.Content -is [Windows.Controls.TextBlock]) { $label = $child.Content; $child.Content = $null }
        else {
            $label = New-Object Windows.Controls.TextBlock
            $label.Text = [string]$child.Content
            $label.TextTrimming = 'CharacterEllipsis'
        }
        [void]$dock.Children.Add($hint)
        [void]$dock.Children.Add($label)
        $child.Content = $dock
    }
}

# ============================================================================
# 3a. SMALL HELPERS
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
    # Flips a button to "Copied!" (or, for an icon-only button, to a tick) for a moment.
    param($Button, [string]$Original)
    $keep = $Button.Content
    if ($keep -is [Windows.Controls.Viewbox]) {
        $size = [double]$keep.Width
        if ($size -lt 8) { $size = 16 }
        $tick = New-GuiIconShape 'check' $size 'Good'
        if ($tick) { $tick.Margin = New-Object Windows.Thickness 0; $Button.Content = $tick }
    } else {
        $Button.Content = (New-GuiIconBlock 'Copied!' 'check' 15 'Good')
    }
    $timer = New-Object Windows.Threading.DispatcherTimer
    $timer.Interval = [TimeSpan]::FromMilliseconds(1400)
    $timer.Add_Tick({ param($s, $e) $s.Stop(); $Button.Content = $keep }.GetNewClosure())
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

# ============================================================================
# 3b. SYSTEM INFORMATION IN THE TITLE BAR  (fills in as the helper finishes each stage)
# ============================================================================
function script:Import-GuiSysInfoRows {
    # Reads one details file (one "Label<TAB>Value" per line) into the details we know so far.
    # Returns $true when something was read. (Plain text on purpose: no JSON array quirks in Windows PowerShell 5.1.)
    param([string]$Path)
    $lines = $null
    try { $lines = [IO.File]::ReadAllLines($Path, [Text.Encoding]::UTF8) } catch { return $false }      # still being written: next refresh
    $got = $false
    for ($i = 0; $i -lt $lines.Length; $i++) {
        $cut = $lines[$i].IndexOf("`t")
        if ($cut -lt 1) { continue }
        $script:GuiSysMap[$lines[$i].Substring(0, $cut).Trim()] = $lines[$i].Substring($cut + 1).Trim()
        $got = $true
    }
    return $got
}

function script:Show-GuiSysTiles {
    # Draws the little label/value tiles under the title from what is known so far.
    $panel = $script:GuiWindow.FindName('InfoPanel')
    $panel.Children.Clear()
    $labels = @('Model', 'Serial number', 'Processor', 'Memory', 'Storage', 'Graphics', 'Windows', 'Version')
    if ($script:GuiInfoMode -eq 'Compact') { $labels = @('Model', 'Serial number', 'Memory', 'Windows') }      # one short row
    if ($script:GuiInfoMode -eq 'Compact') { $panel.MaxHeight = 42 } else { $panel.MaxHeight = [double]::PositiveInfinity }
    $panel.ClipToBounds = $true
    foreach ($label in $labels) {
        if (-not $script:GuiSysMap.Contains($label)) { continue }
        $value = ([string]$script:GuiSysMap[$label]) -replace '\s*\r?\n\s*', ' / '
        try {
            $tile = New-Object Windows.Controls.Border
            $tile.CornerRadius = New-Object Windows.CornerRadius 8
            $tile.Padding = New-Object Windows.Thickness 10, 4, 10, 4
            $tile.Margin = New-Object Windows.Thickness 0, 6, 8, 0
            $tile.ToolTip = ('{0}: {1}' -f $label, $value)
            $tile.SetResourceReference([Windows.Controls.Border]::BackgroundProperty, 'Card')
            $line = New-Object Windows.Controls.StackPanel
            $line.Orientation = 'Horizontal'

            $name = New-Object Windows.Controls.TextBlock
            $chipIcons = @{ 'Model' = 'laptop'; 'Serial number' = 'barcode'; 'Processor' = 'cpu'; 'Memory' = 'ram'; 'Storage' = 'disk'; 'Graphics' = 'screen'; 'Windows' = 'windows'; 'Version' = 'tweak' }
            Set-GuiIconText $name ($label + '  ') ([string]$chipIcons[$label]) 14 'Group'
            $name.FontSize = 11
            $name.VerticalAlignment = 'Center'
            $name.SetResourceReference([Windows.Controls.TextBlock]::ForegroundProperty, 'Dim')

            $text = New-Object Windows.Controls.TextBlock
            $text.Text = $value
            $text.FontSize = 12.5
            $text.MaxWidth = 330
            $text.TextTrimming = 'CharacterEllipsis'
            $text.VerticalAlignment = 'Center'
            $chipBuild = $null
            if ($label -eq 'Version') { $chipBuild = Get-GuiBuildStatus }
            if ($chipBuild) {
                $tile.ToolTip = ('{0}: {1}{2}{3}: {4}' -f $label, $value, [Environment]::NewLine, $chipBuild.Short, $chipBuild.Detail)
                if ($chipBuild.Level -eq 0) { $text.Text = ($value + '   ->  ' + $(if ($chipBuild.Newest) { $chipBuild.Newest } else { $chipBuild.NewestOs })) }
            }
            if ($chipBuild -and $chipBuild.Level -eq 0) {
                $text.FontWeight = [Windows.FontWeights]::SemiBold
                $text.SetResourceReference([Windows.Controls.TextBlock]::ForegroundProperty, 'Warn')
            } elseif ($label -eq 'Serial number') {
                $text.FontWeight = [Windows.FontWeights]::Bold
                $text.SetResourceReference([Windows.Controls.TextBlock]::ForegroundProperty, 'Accent')
            } else {
                $text.SetResourceReference([Windows.Controls.TextBlock]::ForegroundProperty, 'Text')
            }
            [void]$line.Children.Add($name)
            [void]$line.Children.Add($text)
            if ($label -eq 'Serial number' -and $value -and $value -ne 'N/A') {              # the copy icon sits right beside the serial number
                $cb = New-Object Windows.Controls.Button
                $cb.Style = $script:GuiWindow.FindResource('SegBtn')
                $cb.Width = 26; $cb.Height = 22
                $cb.Margin = New-Object Windows.Thickness 6, 0, -4, 0
                $cb.ToolTip = 'Copy the serial number'
                Set-GuiButtonIcon $cb 'copy' 'Accent' 14
                $cb.Add_Click({ param($sender, $e) if (Set-GuiClipboard $script:GuiSerial) { Show-GuiCopied $sender '' } })
                [void]$line.Children.Add($cb)
            }
            $tile.Child = $line
            [void]$panel.Children.Add($tile)
        } catch { Write-Log ('Tile {0}: {1}' -f $label, $_.Exception.Message) 'WARN' }
    }
    if ($script:GuiSysPending -and $script:GuiInfoMode -ne 'Compact') {
        $more = New-Object Windows.Controls.TextBlock
        $more.Text = 'more details loading...'
        $more.FontSize = 11.5
        $more.Margin = New-Object Windows.Thickness 2, 12, 0, 0
        $more.SetResourceReference([Windows.Controls.TextBlock]::ForegroundProperty, 'Dim')
        [void]$panel.Children.Add($more)
    }

    $script:GuiSerial = ''
    if ($script:GuiSysMap.Contains('Serial number')) { $script:GuiSerial = [string]$script:GuiSysMap['Serial number'] }
    $script:GuiAllText = (($script:GuiSysMap.Keys | Where-Object { -not ([string]$_).StartsWith('H.') } | ForEach-Object { '{0,-14}: {1}' -f $_, (([string]$script:GuiSysMap[$_]) -replace '\s*\r?\n\s*', ', ') }) -join "`r`n")
    if ($script:GuiHome) { try { Show-GuiHome } catch { Write-Log ('Home refresh: ' + $_.Exception.Message) 'WARN' } }
    elseif (Test-GuiPageIs '__SYS') { try { Show-GuiSystemInfo } catch { Write-Log ('System information refresh: ' + $_.Exception.Message) 'WARN' } }
}

function script:Update-GuiSysInfoFiles {
    # Looks (cheaply) for the two files the helper writes: the quick facts first, the slower ones after.
    param($Job)
    if (-not $Job.Got1 -and (Test-Path -LiteralPath $Job.Json)) {
        if (Import-GuiSysInfoRows $Job.Json) { $Job.Got1 = $true; Show-GuiSysTiles }
    }
    if (-not $Job.Got3 -and (Test-Path -LiteralPath ($Job.Json + '.3'))) {
        if (Import-GuiSysInfoRows ($Job.Json + '.3')) { $Job.Got3 = $true; $script:GuiHealthAt = Get-Date; if ($script:GuiHome) { Show-GuiHome } elseif (Test-GuiPageIs '__SYS') { Show-GuiSystemInfo } }
    }
    if (-not $Job.Got2 -and (Test-Path -LiteralPath ($Job.Json + '.2'))) {
        if (Import-GuiSysInfoRows ($Job.Json + '.2')) { $Job.Got2 = $true; $script:GuiSysPending = $false; Show-GuiSysTiles }
    }
}

function script:Start-GuiSysInfo {
    $json = Join-Path $script:WorkDir 'sysinfo.json'
    foreach ($f in @($json, ($json + '.2'), ($json + '.3'))) { Remove-Item -LiteralPath $f -Force -ErrorAction SilentlyContinue }
    $script:GuiSysMap = [ordered]@{}
    $script:GuiDispTried = $false
    $script:GuiSysPending = $true
    Show-GuiInfoNote 'Reading this PC''s details...'
    Start-GuiAction 'SYSINFO' $json -Silent -JsonPath $json
}

# ============================================================================
# 3e. RELOAD  (picks up tools you just added to the repo, without closing the window)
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
        Stop-GuiWarmWorker                                    # the waiting helper still has the old lists
        $script:GuiWorker = New-GuiWorker
        $script:GuiWarmDue = Get-Date                         # a fresh one is started by the next refresh
        Build-GuiSidebar
        $script:GuiStack.Clear()
        if ($script:GuiHome) { Show-GuiHome } else { Show-GuiPage $script:GuiRoot }
        Set-GuiIconText ($script:GuiWindow.FindName('SubText')) ('{0}   |   {1} tools' -f (Get-OsLabel), $script:Catalog.Count) 'windows' 14 'Dim'
        Add-GuiLogLine 'Good' ('Lists reloaded - {0} tools.' -f $script:Catalog.Count)
        Add-GuiNotice 'Good' ('Tool lists reloaded - {0} tools.' -f $script:Catalog.Count)
        if ($script:CatalogProblems) { foreach ($problem in @($script:CatalogProblems)) { Add-GuiLogLine 'Warn' $problem } }
    } catch { Add-GuiLogLine 'Bad' ('Reload failed: ' + $_.Exception.Message) }
}

# ============================================================================
# 3f. WHERE THE LIVE ACTIVITY PANEL SITS  (right / left / bottom / hidden)
# ============================================================================
function script:Move-GuiKnob {
    # Slides a switch knob or pill to X (and lights or dims its track when a track is given).
    param([string]$Track, [string]$Thumb, [double]$X, [bool]$Lit, [bool]$Animate = $true)
    $w = $script:GuiWindow
    if (-not $w) { return }
    $k = $w.FindName($Thumb)
    if (-not $k) { return }
    if ($Track) {
        $t = $w.FindName($Track)
        if ($t) {
            if ($Lit) { $t.SetResourceReference([Windows.Controls.Border]::BackgroundProperty, 'Grad') }
            else { $t.SetResourceReference([Windows.Controls.Border]::BackgroundProperty, 'Dim') }
        }
    }
    if ($Animate) {
        $anim = New-Object Windows.Media.Animation.DoubleAnimation
        $anim.To = $X
        $anim.Duration = [TimeSpan]::FromMilliseconds(180)
        $anim.EasingFunction = New-Object Windows.Media.Animation.CubicEase
        $k.BeginAnimation([Windows.Media.TranslateTransform]::XProperty, $anim)
    } else {
        $k.BeginAnimation([Windows.Media.TranslateTransform]::XProperty, $null)
        $k.X = $X
    }
}
function script:Set-GuiQuickTile {
    # A quick-settings tile: an icon that lights up (gradient) when the setting is on, and a hover text.
    param([string]$Name, [string]$Icon, [bool]$On, [string]$Tip)
    $w = $script:GuiWindow
    if (-not $w) { return }
    $b = $w.FindName($Name)
    if (-not $b) { return }
    $role = 'Group'
    if ($On) { $role = 'White' }
    $shape = New-GuiIconShape $Icon 20 $role
    if ($shape) { $shape.Margin = New-Object Windows.Thickness 0; $b.Content = $shape }
    if ($On) { $b.SetResourceReference([Windows.Controls.Control]::BackgroundProperty, 'Grad') }
    else { $b.SetResourceReference([Windows.Controls.Control]::BackgroundProperty, 'Card') }
    $b.ToolTip = $Tip
}
function script:Set-GuiLayoutSwitch {
    # Layout tile: lit = Compact.
    param([bool]$On, [bool]$Animate = $true)
    if ($On) {
        Set-GuiQuickTile 'MenuLayoutSwitch' 'layoutc' $true 'Layout: Compact (on). Smaller cards, no card descriptions, a tighter list on the left. Click for Comfortable. Key C.'
    } else {
        Set-GuiQuickTile 'MenuLayoutSwitch' 'layoutm' $false 'Layout: Comfortable (off). Bigger cards with their descriptions. Click for Compact: smaller cards, no descriptions, a tighter list. Key C.'
    }
}
function script:Set-GuiAlertsSwitch {
    # Alerts tile (a bell): lit = on.
    param([bool]$On, [bool]$Animate = $true)
    if ($On) {
        Set-GuiQuickTile 'MenuAlertsSwitch' 'bell' $true 'Alerts are on. When a job that took 8 seconds or longer ends, a sound plays and, if this window is in the background, the taskbar button turns green (all fine) or red (a failure). Click to turn off.'
    } else {
        Set-GuiQuickTile 'MenuAlertsSwitch' 'belloff' $false 'Alerts are off. Click to get a sound and a green or red taskbar button when a long job ends.'
    }
}
function script:Set-GuiMenuIcon {
    # The menu button: three bars that fold into a cross while the menu is open, and back.
    param([bool]$Open)
    $w = $script:GuiWindow
    $ease = New-Object Windows.Media.Animation.CubicEase
    $ease.EasingMode = 'EaseOut'
    $anim = {
        param($Target, $Prop, [double]$To, [int]$Ms)
        if (-not $Target) { return }
        $a = New-Object Windows.Media.Animation.DoubleAnimation
        $a.To = $To
        $a.Duration = New-Object Windows.Duration ([TimeSpan]::FromMilliseconds($Ms))
        $a.EasingFunction = $ease
        $Target.BeginAnimation($Prop, $a)
    }
    $y = 0.0; $ang = 0.0; $sx = 1.0
    if ($Open) { $y = 6.8; $ang = 45.0; $sx = 0.0 }
    & $anim $w.FindName('MenuT1') ([Windows.Media.TranslateTransform]::YProperty) $y 260
    & $anim $w.FindName('MenuR1') ([Windows.Media.RotateTransform]::AngleProperty) $ang 260
    & $anim $w.FindName('MenuT3') ([Windows.Media.TranslateTransform]::YProperty) (-$y) 260
    & $anim $w.FindName('MenuR3') ([Windows.Media.RotateTransform]::AngleProperty) (-$ang) 260
    & $anim $w.FindName('MenuS2') ([Windows.Media.ScaleTransform]::ScaleXProperty) $sx 200
}

function script:Set-GuiMenuHover {
    # The middle bar of the menu button stretches while the pointer is over it.
    param([bool]$Over)
    $bar = $script:GuiWindow.FindName('MenuBar2')
    if (-not $bar) { return }
    $a = New-Object Windows.Media.Animation.DoubleAnimation
    if ($Over) { $a.To = 20.0 } else { $a.To = 13.0 }
    $a.Duration = New-Object Windows.Duration ([TimeSpan]::FromMilliseconds(160))
    $bar.BeginAnimation([Windows.FrameworkElement]::WidthProperty, $a)
}

function script:Set-GuiMenuOpened {
    # The menu slides down and fades in; the sliding choices jump to their place first.
    $w = $script:GuiWindow
    $panel = $w.FindName('MenuPanel')
    $tr = $w.FindName('MenuPanelT')
    if (-not $panel -or -not $tr) { return }
    $ease = New-Object Windows.Media.Animation.CubicEase
    $ease.EasingMode = 'EaseOut'
    $a = New-Object Windows.Media.Animation.DoubleAnimation
    $a.From = 0.0; $a.To = 1.0
    $a.Duration = New-Object Windows.Duration ([TimeSpan]::FromMilliseconds(180))
    $panel.BeginAnimation([Windows.UIElement]::OpacityProperty, $a)
    $b = New-Object Windows.Media.Animation.DoubleAnimation
    $b.From = -10.0; $b.To = 0.0
    $b.Duration = New-Object Windows.Duration ([TimeSpan]::FromMilliseconds(240))
    $b.EasingFunction = $ease
    $tr.BeginAnimation([Windows.Media.TranslateTransform]::YProperty, $b)
}

function script:Set-GuiInfoMode {
    # How much of the PC details sits under the title: Compact (one short row), Full (every detail) or Hidden.
    param([string]$Mode)
    if (@('Compact', 'Full', 'Hidden') -notcontains $Mode) { $Mode = 'Compact' }
    $script:GuiInfoMode = $Mode
    $w = $script:GuiWindow
    if ($Mode -eq 'Hidden') { $w.FindName('InfoRow').Visibility = 'Collapsed' } else { $w.FindName('InfoRow').Visibility = 'Visible' }
    $idx = [array]::IndexOf(@('Compact', 'Full', 'Hidden'), $Mode)
    $tip = 'PC details under the title: ' + $Mode + '.  Compact = one short row.  Full = every detail.  Hidden = nothing.  Tap the one you want.'
    $steps = @{ MenuInfo = 94.0; TitleInfo = 64.0 }
    foreach ($pre in 'MenuInfo', 'TitleInfo') {
        Move-GuiKnob '' ($pre + 'ThumbT') ([double]($idx * $steps[$pre])) $true
        for ($li = 0; $li -lt 3; $li++) {
            $lab = $w.FindName($pre + 'L' + $li)
            if (-not $lab) { continue }
            $role = 'Text'
            if ($li -eq $idx) { $role = 'White' }
            Set-GuiIconOnly $lab ([string]@('layoutc', 'layoutm', 'hide')[$li]) 18 $role
        }
    }
    $w.FindName('MenuInfoSwitch').ToolTip = $tip
    $w.FindName('InfoModeBtn').ToolTip = $tip
    if ($script:GuiSysMap -and $script:GuiSysMap.Count -gt 0) { Show-GuiSysTiles }
}

function script:Set-GuiDpad {
    # The gamepad-style arrows for the activity panel: the chosen one lights up.
    param([string]$Position)
    $w = $script:GuiWindow
    if (-not $w) { return }
    $map = @(@('Left', 'MenuActLeft', 'dleft'), @('Right', 'MenuActRight', 'dright'), @('Bottom', 'MenuActBottom', 'ddown'), @('Hidden', 'MenuActHidden', 'hide'))
    foreach ($m in $map) {
        $b = $w.FindName([string]$m[1])
        if (-not $b) { continue }
        $on = ($Position -eq [string]$m[0])
        $role = 'Text'
        if ($on) { $role = 'White' }
        $shape = New-GuiIconShape ([string]$m[2]) 13 $role
        if ($shape) { $shape.Margin = New-Object Windows.Thickness 0; $b.Content = $shape }
        if ($on) { $b.SetResourceReference([Windows.Controls.Control]::BackgroundProperty, 'Grad') }
        else { $b.SetResourceReference([Windows.Controls.Control]::BackgroundProperty, 'Card') }
    }
    $lab = $w.FindName('DpadLabel')
    if ($lab) {
        if ($Position -eq 'Hidden') { $lab.Text = 'Activity panel: hidden' } else { $lab.Text = ('Activity panel: ' + $Position.ToLower()) }
    }
}

function script:Set-GuiActivityPosition {
    param([string]$Position)
    $w = $script:GuiWindow
    $grid = $w.FindName('BodyGrid')
    $panel = $w.FindName('ActivityPanel')
    $cols = $grid.ColumnDefinitions
    $rows = $grid.RowDefinitions
    $splitLeft = $w.FindName('SplitLeft'); $splitRight = $w.FindName('SplitRight'); $splitBottom = $w.FindName('SplitBottom')

    # close everything first, then open the one place that is wanted
    foreach ($i in 1, 2, 4, 5) { $cols[$i].Width = [Windows.GridLength]::new(0); $cols[$i].MinWidth = 0 }
    $rows[1].Height = [Windows.GridLength]::new(0)
    $rows[2].Height = [Windows.GridLength]::new(0)
    $rows[2].MinHeight = 0
    foreach ($splitter in @($splitLeft, $splitRight, $splitBottom)) { $splitter.Visibility = 'Collapsed' }
    $panel.Visibility = 'Visible'

    switch ($Position) {
        'Left' {
            $cols[1].Width = [Windows.GridLength]::new(440); $cols[1].MinWidth = 240; $cols[2].Width = [Windows.GridLength]::new(6)
            [Windows.Controls.Grid]::SetColumn($panel, 1); [Windows.Controls.Grid]::SetRow($panel, 0)
            [Windows.Controls.Grid]::SetColumnSpan($panel, 1); [Windows.Controls.Grid]::SetRowSpan($panel, 1)
            $splitLeft.Visibility = 'Visible'
        }
        'Bottom' {
            $rows[1].Height = [Windows.GridLength]::new(6); $rows[2].Height = [Windows.GridLength]::new(230); $rows[2].MinHeight = 110
            [Windows.Controls.Grid]::SetColumn($panel, 0); [Windows.Controls.Grid]::SetRow($panel, 2)
            [Windows.Controls.Grid]::SetColumnSpan($panel, 6); [Windows.Controls.Grid]::SetRowSpan($panel, 1)
            $splitBottom.Visibility = 'Visible'
        }
        'Hidden' { $panel.Visibility = 'Collapsed' }
        default {
            $Position = 'Right'
            $cols[4].Width = [Windows.GridLength]::new(6); $cols[5].Width = [Windows.GridLength]::new(470); $cols[5].MinWidth = 260
            [Windows.Controls.Grid]::SetColumn($panel, 5); [Windows.Controls.Grid]::SetRow($panel, 0)
            [Windows.Controls.Grid]::SetColumnSpan($panel, 1); [Windows.Controls.Grid]::SetRowSpan($panel, 3)
            $splitRight.Visibility = 'Visible'
        }
    }
    $script:GuiActivityPos = $Position
    Set-GuiDpad $Position
    try { Update-GuiLayoutForSize } catch { }
}

# ============================================================================
# 3d. TICK-BOX PAGES  (the one-click setup, and entries with "Options" such as the Windows settings)
# ============================================================================
function script:Update-GuiOptionCount {
    $count = 0
    for ($i = 0; $i -lt $script:GuiOptionBoxes.Count; $i++) { if ($script:GuiOptionBoxes[$i].Box.IsChecked) { $count++ } }
    if ($script:GuiOptionIsGroup) { $script:GuiApplyBtn.Content = ('Start selected ({0})' -f $count) }
    else { $script:GuiApplyBtn.Content = ('Apply selected ({0})' -f $count) }
    $script:GuiApplyBtn.IsEnabled = ($count -gt 0)
}

function script:Set-GuiPickExclusive {
    # Tools that share a "Pick" name (the Office versions) are alternatives: ticking one unticks the others.
    param($Box)
    $pick = ''
    for ($i = 0; $i -lt $script:GuiOptionBoxes.Count; $i++) { if ([object]::ReferenceEquals($script:GuiOptionBoxes[$i].Box, $Box)) { $pick = [string]$script:GuiOptionBoxes[$i].Pick } }
    if (-not $pick) { return }
    for ($i = 0; $i -lt $script:GuiOptionBoxes.Count; $i++) {
        $entry = $script:GuiOptionBoxes[$i]
        if (-not [object]::ReferenceEquals($entry.Box, $Box) -and [string]$entry.Pick -eq $pick -and $entry.Box.IsChecked) { $entry.Box.IsChecked = $false }
    }
}

function script:Add-GuiOptionRow {
    # One tick-box card. $Value = the argument (settings page) or the tool key (one-click page) it stands for.
    param($Page, [string]$Name, [string]$Desc, [string]$Value, [bool]$Checked, [string]$Pick = '')
    $card = New-Object Windows.Controls.Border
    $card.CornerRadius = New-Object Windows.CornerRadius 10
    $card.Padding = New-Object Windows.Thickness 14, 9, 14, 9
    $card.Margin = New-Object Windows.Thickness 0, 0, 0, 7
    if ($script:GuiCompact) { $card.Padding = New-Object Windows.Thickness 12, 4, 12, 4; $card.Margin = New-Object Windows.Thickness 0, 0, 0, 4 }
    $card.SetResourceReference([Windows.Controls.Border]::BackgroundProperty, 'Card')

    $box = New-Object Windows.Controls.CheckBox
    $box.Style = $script:GuiWindow.FindResource('TickBox')
    $box.IsChecked = $Checked

    $stack = New-Object Windows.Controls.StackPanel
    $title = New-Object Windows.Controls.TextBlock
    Set-GuiIconText $title $Name (Resolve-GuiIcon $Name 'dot') 16 'Group'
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
    $box.Add_GotKeyboardFocus({ param($s, $e) try { $s.Parent.SetResourceReference([Windows.Controls.Border]::BackgroundProperty, 'CardHover') } catch { } })
    $box.Add_LostKeyboardFocus({ param($s, $e) try { $s.Parent.SetResourceReference([Windows.Controls.Border]::BackgroundProperty, 'Card') } catch { } })
    $box.Add_Checked({ param($s, $e) Set-GuiPickExclusive $s; Update-GuiOptionCount })
    $box.Add_Unchecked({ Update-GuiOptionCount })
    [void]$script:GuiOptionBoxes.Add(@{ Box = $box; Value = $Value; Default = $Checked; Pick = $Pick })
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
    $script:GuiHome = $false
    $script:GuiChecklistOn = $false
    $script:GuiAppsOn = $false
    $script:GuiLapOn = $false
    Stop-GuiMonitor
    $script:GuiPageKeys = New-Object Collections.Generic.List[string]     # number keys do nothing here
    $script:GuiMenuKey = ''
    $script:GuiOptionBoxes = New-Object System.Collections.ArrayList
    $script:GuiOptionIsGroup = $isGroup
    Set-GuiPageTitle ([string]$tool.Name) (Get-GuiToolIconKey $Key 'tweak')
    $w.FindName('BackBtn').Visibility = 'Visible'

    if ($isGroup) {
        $intro = New-Object Windows.Controls.TextBlock
        $intro.Text = 'Tools in the same step start together; the next step starts when the one before has finished (shown after each name). Untick what you do not need, tick extras, then press Start.'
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
    $defaults.Add_Click({ for ($i = 0; $i -lt $script:GuiOptionBoxes.Count; $i++) { $script:GuiOptionBoxes[$i].Box.IsChecked = $script:GuiOptionBoxes[$i].Default } })
    $all = & $newButton 'Select all' 'NavBtn'
    $all.Add_Click({ for ($i = 0; $i -lt $script:GuiOptionBoxes.Count; $i++) { if (-not $script:GuiOptionBoxes[$i].Pick) { $script:GuiOptionBoxes[$i].Box.IsChecked = $true } } })   # alternatives (Office versions) stay as they are
    $none = & $newButton 'Select none' 'NavBtn'
    $none.Add_Click({ for ($i = 0; $i -lt $script:GuiOptionBoxes.Count; $i++) { $script:GuiOptionBoxes[$i].Box.IsChecked = $false } })
    $apply = & $newButton 'Start' 'PrimaryBtn'
    $apply.FontSize = 13.5
    $apply.Padding = New-Object Windows.Thickness 20, 8, 20, 8
    $apply.Tag = @{ Key = $Key; IsGroup = $isGroup }
    $apply.Add_Click({
        param($sender, $e)
        $info = $sender.Tag
        $values = New-Object System.Collections.ArrayList
        for ($i = 0; $i -lt $script:GuiOptionBoxes.Count; $i++) {
            if ($script:GuiOptionBoxes[$i].Box.IsChecked) { [void]$values.Add([string]$script:GuiOptionBoxes[$i].Value) }
        }
        if ($values.Count -eq 0) { Add-GuiLogLine 'Warn' 'Nothing is ticked.'; return }
        $parts = [string[]]$values.ToArray()
        if ($info.IsGroup) { Start-GuiAction 'SELECTION' ('{0}|{1}' -f $info.Key, [string]::Join(',', $parts)) }
        else { Start-GuiAction ([string]$info.Key) ([string]::Join(' ', $parts)) }
    })
    $script:GuiApplyBtn = $apply
    $script:GuiBtnDefaults = $defaults; $script:GuiBtnAll = $all; $script:GuiBtnNone = $none
    [void]$bar.Children.Add($defaults); [void]$bar.Children.Add($all); [void]$bar.Children.Add($none)
    if ($isGroup) {
        $now = & $newButton 'Run defaults now' 'NavBtn'
        $now.Tag = $Key
        $now.Add_Click({ param($sender, $e) Start-GuiAction ([string]$sender.Tag) })
        [void]$bar.Children.Add($now)
    }
    [void]$bar.Children.Add($apply)
    [void]$page.Children.Add($bar)

    if ($isGroup) {
        # the one-click setup: every tool, one section per menu, defaults pre-ticked (same list as the text menu)
        $lastGroup = $null
        foreach ($opt in @(Get-OneClickOptions $Key)) {
            if ($opt.Group -ne $lastGroup) { Add-GuiOptionHeading $page ([string]$opt.Group); $lastGroup = $opt.Group }
            Add-GuiOptionRow $page ([string]$opt.Name) ([string]$opt.Desc) ([string]$opt.Key) ([bool]$opt.Checked) ([string]$opt.Pick)
        }
    } else {
        # an entry with its own "Options" (the Windows settings): each tick becomes an argument
        $groups = [ordered]@{}
        foreach ($option in @($tool.Options)) {
            $g = [string](Get-Prop $option 'Group' 'Options')
            if (-not $groups.Contains($g)) { $groups[$g] = New-Object System.Collections.ArrayList }
            [void]$groups[$g].Add($option)
        }
        foreach ($g in $groups.Keys) {
            Add-GuiOptionHeading $page $g
            for ($k = 0; $k -lt $groups[$g].Count; $k++) {
                $option = $groups[$g][$k]
                $value = [string](Get-Prop $option 'Arg' '')
                Add-GuiOptionRow $page ([string](Get-Prop $option 'Name' $value)) ([string](Get-Prop $option 'Desc' '')) $value ([bool](Get-Prop $option 'Checked' $true))
            }
        }
    }
    Update-GuiOptionCount
}

# ============================================================================
# 4. THE WINDOW
# ============================================================================
# ============================================================================
# 3g. PAGES INSIDE THE WINDOW  (notifications, search results, system information, licence, about)
#     and the little helpers they share. None of them runs anything in the background: they only draw what is already known.
# ============================================================================
function script:Set-GuiButtonIcon {
    # Puts only an icon on a button (the words go in its tooltip).
    param($Button, [string]$Key, [string]$Role = 'Group', [double]$Size = 18)
    $shape = New-GuiIconShape $Key $Size $Role
    if ($shape) { $shape.Margin = New-Object Windows.Thickness 0; $Button.Content = $shape }
}

function script:Set-GuiIconOnly {
    # A text block that shows just an icon, centred (no gap on the right).
    param($TextBlock, [string]$Key, [double]$Size = 18, [string]$Role = 'Group')
    $TextBlock.Inlines.Clear()
    $shape = New-GuiIconShape $Key $Size $Role
    if (-not $shape) { return }
    $shape.Margin = New-Object Windows.Thickness 0
    $c = New-Object Windows.Documents.InlineUIContainer $shape
    $c.BaselineAlignment = 'Center'
    [void]$TextBlock.Inlines.Add($c)
}

function script:New-GuiIconButton {
    # A button with only an icon. Style: NavBtn (quiet) or PrimaryBtn (the coloured one).
    param([string]$Key, [string]$Tip, [double]$Size = 18, [string]$Role = 'Group', [string]$Style = 'NavBtn')
    $b = New-Object Windows.Controls.Button
    $b.Style = $script:GuiWindow.FindResource($Style)
    Set-GuiButtonIcon $b $Key $Role $Size
    $b.ToolTip = $Tip
    $b.Padding = New-Object Windows.Thickness 10, 7, 10, 7
    $b.HorizontalContentAlignment = 'Center'
    return $b
}

function script:Open-GuiLink {
    param([string]$Url)
    try { Start-Process -FilePath $Url } catch { Add-GuiLogLine 'Warn' ('Could not open ' + $Url + ' : ' + $_.Exception.Message) }
}

function script:Get-GuiPageMarker {
    # The pages made here start with an empty marker; this tells which one is showing ('' for any other page).
    try {
        $page = $script:GuiWindow.FindName('Page')
        if ($page.Children.Count -gt 0) { return [string]$page.Children[0].Tag }
    } catch { }
    return ''
}

function script:Test-GuiPageIs {
    param([string]$Marker)
    return ((Get-GuiPageMarker) -eq $Marker)
}

function script:Enter-GuiInfoPage {
    # The common start of these pages: the flags of the other pages are switched off, the page is cleared and titled.
    param([string]$Title, [string]$Icon, [string]$Marker)
    $w = $script:GuiWindow
    $script:GuiHome = $false
    $script:GuiChecklistOn = $false
    $script:GuiAppsOn = $false
    $script:GuiLapOn = $false
    Stop-GuiMonitor
    $script:GuiStack.Clear()
    $script:GuiMenuKey = [string]$script:GuiRoot
    $script:GuiPageKeys = New-Object Collections.Generic.List[string]
    $page = $w.FindName('Page')
    $page.Children.Clear()
    $mark = New-Object Windows.Controls.Border
    $mark.Height = 0
    $mark.Tag = $Marker
    [void]$page.Children.Add($mark)
    Set-GuiPageTitle $Title $Icon
    $w.FindName('BackBtn').Visibility = 'Collapsed'
    foreach ($navKey in @($script:GuiNav.Keys)) { $script:GuiNav[$navKey].SetResourceReference([Windows.Controls.Control]::BackgroundProperty, 'Card') }
    return $page
}

function script:Restore-GuiMarkerPage {
    # Draws the page with this marker again. Returns $true when the marker was one of ours.
    param([string]$Marker)
    switch ($Marker) {
        '__SYS'    { Show-GuiSystemInfo; return $true }
        '__DISKS'  { Show-GuiDiskHealth; return $true }
        '__NOTES'  { Show-GuiNotifications; return $true }
        '__LIC'    { Show-GuiLicense; return $true }
        '__ABOUT'  { Show-GuiAbout; return $true }
        '__SEARCH' { Show-GuiSearchResults; return $true }
    }
    return $false
}

function script:Add-GuiInfoCard {
    # A rounded card with a small heading; returns the panel to put the rows in.
    param($Page, [string]$Title, [string]$Icon)
    $card = New-Object Windows.Controls.Border
    $card.CornerRadius = New-Object Windows.CornerRadius 12
    $card.Padding = New-Object Windows.Thickness 16, 12, 16, 10
    $card.Margin = New-Object Windows.Thickness 0, 0, 0, 10
    $card.SetResourceReference([Windows.Controls.Border]::BackgroundProperty, 'Card')
    $stack = New-Object Windows.Controls.StackPanel
    $head = New-Object Windows.Controls.TextBlock
    Set-GuiIconText $head $Title $Icon 16 'Group'
    $head.FontSize = 11.5
    $head.FontWeight = [Windows.FontWeights]::SemiBold
    $head.Margin = New-Object Windows.Thickness 0, 0, 0, 6
    $head.SetResourceReference([Windows.Controls.TextBlock]::ForegroundProperty, 'Group')
    [void]$stack.Children.Add($head)
    $card.Child = $stack
    [void]$Page.Children.Add($card)
    return $stack
}

function script:Add-GuiInfoRow {
    # "Label   value   [copy]" - the copy icon copies just that value.
    param($Parent, [string]$Label, [string]$Value, [bool]$Copy = $true)
    if (-not $Value) { return }
    $g = New-Object Windows.Controls.Grid
    $g.Margin = New-Object Windows.Thickness 0, 3, 0, 3
    $c0 = New-Object Windows.Controls.ColumnDefinition
    $c0.Width = New-Object Windows.GridLength 150
    $c1 = New-Object Windows.Controls.ColumnDefinition
    $c1.Width = New-Object Windows.GridLength 1, ([Windows.GridUnitType]::Star)
    $c2 = New-Object Windows.Controls.ColumnDefinition
    $c2.Width = [Windows.GridLength]::Auto
    [void]$g.ColumnDefinitions.Add($c0); [void]$g.ColumnDefinitions.Add($c1); [void]$g.ColumnDefinitions.Add($c2)
    $name = New-Object Windows.Controls.TextBlock
    $name.Text = $Label
    $name.FontSize = 12.5
    $name.Margin = New-Object Windows.Thickness 0, 2, 8, 0
    $name.VerticalAlignment = 'Top'
    $name.SetResourceReference([Windows.Controls.TextBlock]::ForegroundProperty, 'Dim')
    [Windows.Controls.Grid]::SetColumn($name, 0)
    [void]$g.Children.Add($name)
    $val = New-Object Windows.Controls.TextBlock
    $val.Text = $Value
    $val.FontSize = 13.5
    $val.TextWrapping = 'Wrap'
    $val.VerticalAlignment = 'Top'
    $val.SetResourceReference([Windows.Controls.TextBlock]::ForegroundProperty, 'Text')
    [Windows.Controls.Grid]::SetColumn($val, 1)
    [void]$g.Children.Add($val)
    if ($Copy) {
        $cb = New-Object Windows.Controls.Button
        $cb.Style = $script:GuiWindow.FindResource('SegBtn')
        $cb.Width = 28; $cb.Height = 24
        $cb.VerticalAlignment = 'Top'
        $cb.Tag = $Value
        $cb.ToolTip = ('Copy: ' + $Label)
        Set-GuiButtonIcon $cb 'copy' 'Dim' 14
        $cb.Add_Click({ param($sender, $e) if (Set-GuiClipboard ([string]$sender.Tag)) { Show-GuiCopied $sender '' } })
        [Windows.Controls.Grid]::SetColumn($cb, 2)
        [void]$g.Children.Add($cb)
    }
    [void]$Parent.Children.Add($g)
}

function script:Add-GuiPageText {
    # A paragraph of plain text on a page.
    param($Parent, [string]$Text, [double]$Size = 13.5, [string]$Role = 'Text', [double]$Top = 0, [double]$Bottom = 6)
    $t = New-Object Windows.Controls.TextBlock
    $t.Text = $Text
    $t.FontSize = $Size
    $t.TextWrapping = 'Wrap'
    $t.Margin = New-Object Windows.Thickness 0, $Top, 0, $Bottom
    $t.SetResourceReference([Windows.Controls.TextBlock]::ForegroundProperty, $Role)
    [void]$Parent.Children.Add($t)
}

# ---------------------------------------------------------------- notices: a 3-second pop-up, and the Notifications page that keeps them
function script:Get-GuiNoticeLook {
    param([string]$Kind)
    switch ($Kind) {
        'Good' { return @('Good', 'check') }
        'Warn' { return @('Warn', 'alert') }
        'Bad'  { return @('Bad', 'error') }
    }
    return @('Accent', 'info')
}

function script:Update-GuiToasts {
    # Every 300 ms while a pop-up is on screen: fade out the ones that are 3 seconds old, remove the faded ones, stop when none is left.
    $panel = $script:GuiWindow.FindName('ToastHost')
    $now = Get-Date
    for ($i = $panel.Children.Count - 1; $i -ge 0; $i--) {
        $c = $panel.Children[$i]
        if (-not ($c.Tag -is [datetime])) { $panel.Children.RemoveAt($i); continue }
        if ($c.Uid -eq 'fading') {
            if ($now -ge $c.Tag) { $panel.Children.RemoveAt($i) }
        } elseif ($now -ge $c.Tag) {
            $c.Uid = 'fading'
            $a = New-Object Windows.Media.Animation.DoubleAnimation
            $a.From = 1.0; $a.To = 0.0
            $a.Duration = New-Object Windows.Duration ([TimeSpan]::FromMilliseconds(250))
            $c.BeginAnimation([Windows.UIElement]::OpacityProperty, $a)
            $c.Tag = $now.AddMilliseconds(380)
        }
    }
    if ($panel.Children.Count -eq 0 -and $script:GuiToastTimer) { $script:GuiToastTimer.Stop() }
}

function script:Show-GuiToast {
    # The small pop-up in the corner of the page. It cannot be clicked, never takes the keyboard focus and goes away by itself.
    param([string]$Kind, [string]$Text)
    $panel = $script:GuiWindow.FindName('ToastHost')
    if (-not $panel) { return }
    $look = Get-GuiNoticeLook $Kind
    $role = [string]$look[0]
    $card = New-Object Windows.Controls.Border
    $card.CornerRadius = New-Object Windows.CornerRadius 12
    $card.Padding = New-Object Windows.Thickness 12, 9, 16, 9
    $card.Margin = New-Object Windows.Thickness 0, 6, 0, 0
    $card.BorderThickness = New-Object Windows.Thickness 1
    $card.HorizontalAlignment = 'Right'
    $card.SetResourceReference([Windows.Controls.Border]::BackgroundProperty, 'Panel')
    $card.SetResourceReference([Windows.Controls.Border]::BorderBrushProperty, $role)
    $row = New-Object Windows.Controls.StackPanel
    $row.Orientation = 'Horizontal'
    $icon = New-GuiIconShape ([string]$look[1]) 18 $role
    if ($icon) { $icon.Margin = New-Object Windows.Thickness 0, 0, 10, 0; $icon.VerticalAlignment = 'Center'; [void]$row.Children.Add($icon) }
    $tb = New-Object Windows.Controls.TextBlock
    $tb.Text = $Text
    $tb.TextWrapping = 'Wrap'
    $tb.MaxWidth = 330
    $tb.FontSize = 13
    $tb.VerticalAlignment = 'Center'
    $tb.SetResourceReference([Windows.Controls.TextBlock]::ForegroundProperty, 'Text')
    [void]$row.Children.Add($tb)
    $card.Child = $row
    $card.Tag = (Get-Date).AddSeconds(3)
    [void]$panel.Children.Add($card)
    while ($panel.Children.Count -gt 3) { $panel.Children.RemoveAt(0) }
    Start-GuiFadeIn $card 0
    if (-not $script:GuiToastTimer) {
        $t = New-Object Windows.Threading.DispatcherTimer
        $t.Interval = [TimeSpan]::FromMilliseconds(300)
        $t.Add_Tick({ try { Update-GuiToasts } catch { } })
        $script:GuiToastTimer = $t
    }
    if (-not $script:GuiToastTimer.IsEnabled) { $script:GuiToastTimer.Start() }
}

function script:Update-GuiNoticeDot {
    $w = $script:GuiWindow
    $dot = $w.FindName('NotifDot')
    $n = [int]$script:GuiNotesUnread
    if ($dot) { if ($n -gt 0) { $dot.Visibility = 'Visible' } else { $dot.Visibility = 'Collapsed' } }
    $tip = 'Notifications (N)'
    if ($n -gt 0) { $tip = ('Notifications (N) - {0} new' -f $n) }
    foreach ($nm in 'NotifBtn', 'MenuNotifBtn') { $b = $w.FindName($nm); if ($b) { $b.ToolTip = $tip } }
}

function script:Add-GuiNotice {
    # A message for the person: it pops up for 3 seconds (when Alerts is on) and is always kept in the Notifications page.
    param([string]$Kind, [string]$Text)
    try {
        if (-not $script:GuiNotes) { $script:GuiNotes = New-Object System.Collections.ArrayList }
        [void]$script:GuiNotes.Add(@{ At = (Get-Date); Kind = $Kind; Text = $Text })
        while ($script:GuiNotes.Count -gt 200) { $script:GuiNotes.RemoveAt(0) }
        if (Test-GuiPageIs '__NOTES') { Show-GuiNotifications }
        else { $script:GuiNotesUnread = [int]$script:GuiNotesUnread + 1; Update-GuiNoticeDot }
        if ($script:GuiAlerts) { Show-GuiToast $Kind $Text }
    } catch { Write-Log ('Notice: ' + $_.Exception.Message) 'WARN' }
}

function script:Get-GuiJobNotice {
    # The one-line message for a tool that has just finished.
    param($Job, [string]$Code, $Failed)
    $name = [string]$Job.Label
    if ($name -eq 'the selected tools') { $name = 'Selected tools' }
    elseif ($name.Length -gt 0) { $name = $name.Substring(0, 1).ToUpper() + $name.Substring(1) }
    $secs = ((Get-Date) - $Job.Started).TotalSeconds
    $took = ''
    if ($secs -ge 60) { $took = ('{0}m {1:00}s' -f [int][Math]::Floor($secs / 60), [int]($secs % 60)) }
    elseif ($secs -ge 3) { $took = ('{0}s' -f [int]$secs) }
    $failedCount = @($Failed).Count
    if ($Code -eq '0' -and $failedCount -eq 0) {
        $t = $name + ' finished'
        if ($took) { $t += ' (took ' + $took + ')' }
        return $t
    }
    if ($failedCount -gt 0) { return ('{0} finished - {1} item(s) failed' -f $name, $failedCount) }
    return ('{0} finished with a problem (code {1})' -f $name, $Code)
}

function script:Show-GuiNotifications {
    $page = Enter-GuiInfoPage 'Notifications' 'notif' '__NOTES'
    $script:GuiNotesUnread = 0
    Update-GuiNoticeDot
    $notes = $script:GuiNotes
    $count = 0
    if ($notes) { $count = $notes.Count }
    $bar = New-Object Windows.Controls.DockPanel
    $bar.Margin = New-Object Windows.Thickness 0, 0, 0, 10
    $clear = New-Object Windows.Controls.Button
    $clear.Style = $script:GuiWindow.FindResource('NavBtn')
    $clear.Content = (New-GuiIconBlock 'Clear all' 'clearlog' 16 'Group')
    $clear.Padding = New-Object Windows.Thickness 12, 6, 12, 6
    $clear.ToolTip = 'Remove every notification from this list'
    $clear.IsEnabled = ($count -gt 0)
    [Windows.Controls.DockPanel]::SetDock($clear, 'Right')
    $clear.Add_Click({ if ($script:GuiNotes) { $script:GuiNotes.Clear() }; Show-GuiNotifications })
    [void]$bar.Children.Add($clear)
    $info = New-Object Windows.Controls.TextBlock
    $info.VerticalAlignment = 'Center'
    $info.FontSize = 13
    $info.SetResourceReference([Windows.Controls.TextBlock]::ForegroundProperty, 'Dim')
    if ($count -eq 0) { $info.Text = 'Nothing yet. A message appears here after its pop-up has gone away (finished tools, reloads, problems).' }
    else { $info.Text = ('{0} notification(s), newest first' -f $count) }
    $info.TextWrapping = 'Wrap'
    [void]$bar.Children.Add($info)
    [void]$page.Children.Add($bar)
    for ($i = $count - 1; $i -ge 0; $i--) {
        $n = $notes[$i]
        $look = Get-GuiNoticeLook ([string]$n.Kind)
        $role = [string]$look[0]
        $row = New-Object Windows.Controls.Border
        $row.CornerRadius = New-Object Windows.CornerRadius 10
        $row.Padding = New-Object Windows.Thickness 12, 8, 12, 8
        $row.Margin = New-Object Windows.Thickness 0, 0, 0, 6
        $row.SetResourceReference([Windows.Controls.Border]::BackgroundProperty, 'Card')
        $g = New-Object Windows.Controls.Grid
        $c0 = New-Object Windows.Controls.ColumnDefinition; $c0.Width = [Windows.GridLength]::Auto
        $c1 = New-Object Windows.Controls.ColumnDefinition; $c1.Width = New-Object Windows.GridLength 1, ([Windows.GridUnitType]::Star)
        $c2 = New-Object Windows.Controls.ColumnDefinition; $c2.Width = [Windows.GridLength]::Auto
        [void]$g.ColumnDefinitions.Add($c0); [void]$g.ColumnDefinitions.Add($c1); [void]$g.ColumnDefinitions.Add($c2)
        $icon = New-GuiIconShape ([string]$look[1]) 18 $role
        if ($icon) { $icon.Margin = New-Object Windows.Thickness 0, 0, 10, 0; $icon.VerticalAlignment = 'Center'; [Windows.Controls.Grid]::SetColumn($icon, 0); [void]$g.Children.Add($icon) }
        $msg = New-Object Windows.Controls.TextBlock
        $msg.Text = [string]$n.Text
        $msg.TextWrapping = 'Wrap'
        $msg.VerticalAlignment = 'Center'
        $msg.SetResourceReference([Windows.Controls.TextBlock]::ForegroundProperty, 'Text')
        [Windows.Controls.Grid]::SetColumn($msg, 1)
        [void]$g.Children.Add($msg)
        $when = New-Object Windows.Controls.TextBlock
        $when.Text = ([datetime]$n.At).ToString('HH:mm:ss')
        $when.FontSize = 12
        $when.Margin = New-Object Windows.Thickness 12, 0, 0, 0
        $when.VerticalAlignment = 'Center'
        $when.SetResourceReference([Windows.Controls.TextBlock]::ForegroundProperty, 'Dim')
        [Windows.Controls.Grid]::SetColumn($when, 2)
        [void]$g.Children.Add($when)
        $row.Child = $g
        [void]$page.Children.Add($row)
    }
}

# ---------------------------------------------------------------- search: one icon in the title bar that opens up
function script:Get-GuiSearchMatches {
    # Every tool whose name, description, group or key holds all the words typed. Best matches first.
    param([string]$Query)
    $q = $Query.Trim().ToLower()
    $tokens = @($q -split '\s+' | Where-Object { $_ })
    $found = New-Object System.Collections.ArrayList
    if ($tokens.Count -eq 0) { return @() }
    foreach ($key in @($script:Catalog.Keys)) {
        $tool = $script:Catalog[$key]
        $name = ([string]$tool.Name).ToLower()
        $desc = ([string](Get-Prop $tool 'Desc' '')).ToLower()
        $grp = ([string](Get-Prop $tool 'Group' '')).ToLower()
        $hay = $name + ' ' + $desc + ' ' + $grp + ' ' + ([string]$key).ToLower()
        $all = $true
        foreach ($t in $tokens) { if ($hay.IndexOf($t) -lt 0) { $all = $false; break } }
        if (-not $all) { continue }
        $score = 20
        if ($name -eq $q) { $score = 100 }
        elseif ($name.StartsWith($q)) { $score = 90 }
        elseif ($name.Contains($q)) { $score = 70 }
        else {
            $inName = $true
            foreach ($t in $tokens) { if ($name.IndexOf($t) -lt 0) { $inName = $false } }
            if ($inName) { $score = 50 } elseif ($grp.Contains($q)) { $score = 30 }
        }
        [void]$found.Add(@{ Key = [string]$key; Score = $score; Name = $name })
    }
    return @($found | Sort-Object @{ Expression = { $_.Score }; Descending = $true }, @{ Expression = { $_.Name } })
}

function script:Show-GuiSearchResults {
    param([string]$Query = '')
    $w = $script:GuiWindow
    if (-not $Query) { $Query = ([string]$w.FindName('SearchText').Text).Trim() }
    $page = Enter-GuiInfoPage 'Search' 'search' '__SEARCH'
    $hits = @(Get-GuiSearchMatches $Query)
    $shown = [Math]::Min($hits.Count, 36)
    $head = New-Object Windows.Controls.TextBlock
    $head.FontSize = 13
    $head.Margin = New-Object Windows.Thickness 0, 0, 0, 10
    $head.SetResourceReference([Windows.Controls.TextBlock]::ForegroundProperty, 'Dim')
    if ($hits.Count -eq 0) { $head.Text = ('No tool matches "{0}". Try fewer or different words.' -f $Query) }
    elseif ($hits.Count -gt $shown) { $head.Text = ('{0} tools match "{1}" - the first {2} are shown. Type more to narrow it down.' -f $hits.Count, $Query, $shown) }
    else { $head.Text = ('{0} tool(s) match "{1}"' -f $hits.Count, $Query) }
    [void]$page.Children.Add($head)
    if ($shown -gt 0) {
        $wrap = New-Object Windows.Controls.WrapPanel
        for ($i = 0; $i -lt $shown; $i++) {
            $key = [string]$hits[$i].Key
            $script:GuiPageKeys.Add($key)
            [void]$wrap.Children.Add((New-GuiCard $key ($i + 1)))
        }
        [void]$page.Children.Add($wrap)
    }
    # the setup's own pages, and a winget search for the same words
    $tokens = @($Query.ToLower() -split '\s+' | Where-Object { $_ })
    $pages = @(
        @('__HOME', 'Home', 'home', 'dashboard pc health quick start'),
        @('__APPS', 'Apps (winget)', 'apps', 'winget apps install pin'),
        @('__LAP', 'System Check', 'check', 'laptop test screen keyboard battery camera wifi bluetooth sound'),
        @('__CHECK', 'Post-setup checklist', 'checklist', 'checklist after setup'),
        @('__SYS', 'System information', 'sysinfo', 'serial model cpu processor codename ram memory storage graphics bios windows'),
        @('__DISKS', 'Disk health', 'disk', 'disk drive health smart ssd hdd nvme temperature wear bad sectors hours'),
        @('__NOTES', 'Notifications', 'notif', 'messages alerts history'),
        @('__LIC', 'Licence', 'license', 'license licence copyright terms'),
        @('__ABOUT', 'About', 'about', 'version author website github')
    )
    $extra = New-Object System.Collections.ArrayList
    foreach ($p in $pages) {
        $hay = (([string]$p[1]) + ' ' + ([string]$p[3])).ToLower()
        $all = $true
        foreach ($t in $tokens) { if ($hay.IndexOf($t) -lt 0) { $all = $false; break } }
        if ($all -and $tokens.Count -gt 0) { [void]$extra.Add($p) }
    }
    [void]$extra.Add(@('__WGSEARCH', ('Search winget for "{0}"' -f $Query), 'search', ''))
    Add-GuiHomeHeading $page 'PAGES AND APPS'
    $wrap2 = New-Object Windows.Controls.WrapPanel
    foreach ($p in $extra) {
        $b = New-Object Windows.Controls.Button
        $b.Style = $w.FindResource('NavBtn')
        $b.Content = (New-GuiIconBlock ([string]$p[1]) ([string]$p[2]) 17 'Group')
        $b.Tag = [string]$p[0]
        $b.Padding = New-Object Windows.Thickness 14, 8, 14, 8
        $b.Margin = New-Object Windows.Thickness 0, 0, 10, 8
        $b.Add_Click({ param($sender, $e) Invoke-GuiPageTag ([string]$sender.Tag) })
        [void]$wrap2.Children.Add($b)
    }
    [void]$page.Children.Add($wrap2)
}

function script:Invoke-GuiPageTag {
    # A page button in the search results: close the search, then go there.
    param([string]$Tag)
    $q = ([string]$script:GuiWindow.FindName('SearchText').Text).Trim()
    Set-GuiSearchOpen $false $false
    switch ($Tag) {
        '__HOME'     { Show-GuiHome }
        '__APPS'     { Show-GuiApps }
        '__LAP'      { Show-GuiLaptop }
        '__CHECK'    { Show-GuiChecklist -Fresh }
        '__SYS'      { Show-GuiSystemInfo }
        '__DISKS'    { Show-GuiDiskHealth }
        '__NOTES'    { Show-GuiNotifications }
        '__LIC'      { Show-GuiLicense }
        '__ABOUT'    { Show-GuiAbout }
        '__WGSEARCH' { $script:GuiAppQuery = $q; $script:GuiAppSearchOpen = $true; Show-GuiApps; Start-GuiAppSearch }
    }
}

function script:Restore-GuiSearchReturn {
    # The search was closed (or emptied): the page that was open before comes back.
    $r = $script:GuiSearchReturn
    if (-not $r) { Show-GuiHome; return }
    if ($r.Marker -and $r.Marker -ne '__SEARCH' -and (Restore-GuiMarkerPage ([string]$r.Marker))) { return }
    if ($r.Home) { Show-GuiHome }
    elseif ($r.Apps) { Show-GuiApps -Redraw }
    elseif ($r.Lap) { Show-GuiLaptop -Redraw }
    elseif ($r.Check) { Show-GuiChecklist -Redraw }
    else { Show-GuiPage ([string]$r.Menu) }
}

function script:Update-GuiSearch {
    # Runs a moment after the last key typed in the search box.
    $q = ([string]$script:GuiWindow.FindName('SearchText').Text).Trim()
    if (-not $q) { if (Test-GuiPageIs '__SEARCH') { Restore-GuiSearchReturn }; return }
    Show-GuiSearchResults $q
}

function script:Start-GuiSearchDelay {
    if (-not $script:GuiSearchTimer) {
        $t = New-Object Windows.Threading.DispatcherTimer
        $t.Interval = [TimeSpan]::FromMilliseconds(150)
        $t.Add_Tick({ $script:GuiSearchTimer.Stop(); try { Update-GuiSearch } catch { Write-Log ('Search: ' + $_.Exception.Message) 'WARN' } })
        $script:GuiSearchTimer = $t
    }
    $script:GuiSearchTimer.Stop()
    $script:GuiSearchTimer.Start()
}

function script:Set-GuiSearchOpen {
    # The magnifier in the title bar grows into a search box (and shrinks back).
    param([bool]$On, [bool]$Restore = $true)
    $w = $script:GuiWindow
    $pill = $w.FindName('SearchPill')
    $text = $w.FindName('SearchText')
    $close = $w.FindName('SearchCloseBtn')
    if (-not $pill -or -not $text) { return }
    if ($On -eq [bool]$script:GuiSearchOpen) {
        if ($On) { [void]$text.Focus(); $text.SelectAll() }
        return
    }
    $script:GuiSearchOpen = $On
    $from = [double]$pill.Width
    if ($On) {
        $script:GuiSearchReturn = @{ Marker = (Get-GuiPageMarker); Home = [bool]$script:GuiHome; Apps = [bool]$script:GuiAppsOn; Check = [bool]$script:GuiChecklistOn; Lap = [bool]$script:GuiLapOn; Menu = [string]$script:GuiMenuKey }
        $to = [Math]::Max(190.0, [Math]::Min(360.0, [double]$w.ActualWidth - 760.0))
        $text.Text = ''
        $text.Visibility = 'Visible'
        $close.Visibility = 'Visible'
        $pill.SetResourceReference([Windows.Controls.Border]::BorderBrushProperty, 'Accent')
    } else {
        $to = 40.0
        if ($script:GuiSearchTimer) { $script:GuiSearchTimer.Stop() }
        $text.Visibility = 'Collapsed'
        $close.Visibility = 'Collapsed'
        $pill.BorderBrush = [Windows.Media.Brushes]::Transparent
    }
    $pill.Width = $to
    try {
        $a = New-Object Windows.Media.Animation.DoubleAnimation
        $a.From = $from; $a.To = $to
        $a.Duration = New-Object Windows.Duration ([TimeSpan]::FromMilliseconds(160))
        $a.FillBehavior = [Windows.Media.Animation.FillBehavior]::Stop
        $pill.BeginAnimation([Windows.FrameworkElement]::WidthProperty, $a)
    } catch { }
    if ($On) { try { $pill.UpdateLayout(); [void]$text.Focus() } catch { } }
    else {
        if ($Restore -and (Test-GuiPageIs '__SEARCH')) { Restore-GuiSearchReturn }
        $text.Text = ''
    }
}

# ---------------------------------------------------------------- system information, inside the window
# ============================================================================
# DISK HEALTH  (menu > Disk health, or the D key)
# The drives are read by a helper in the background (SATA SMART, the NVMe health log and the counters Windows keeps). Nothing is written to a drive.
# ============================================================================
function script:Import-GuiDiskRows {
    param([string]$Path)
    $lines = $null
    try { $lines = [IO.File]::ReadAllLines($Path, [Text.Encoding]::UTF8) } catch { return $false }
    $map = [ordered]@{}
    for ($i = 0; $i -lt $lines.Length; $i++) {
        $cut = $lines[$i].IndexOf("`t")
        if ($cut -lt 1) { continue }
        $map[$lines[$i].Substring(0, $cut).Trim()] = $lines[$i].Substring($cut + 1).Trim()
    }
    if ($map.Count -eq 0) { return $false }
    $script:GuiDiskMap = $map
    $script:GuiDiskAt = Get-Date
    return $true
}

function script:Start-GuiDiskScan {
    if ($script:GuiDiskBusy) { return }
    $file = Join-Path $script:WorkDir 'disks.json'
    Remove-Item -LiteralPath $file -Force -ErrorAction SilentlyContinue
    $script:GuiDiskBusy = $true
    Start-GuiAction 'DISKS' $file -Silent -JsonPath $file
}

function script:Get-GuiDiskNumbers {
    $nums = New-Object System.Collections.ArrayList
    if ($script:GuiDiskMap) {
        foreach ($k in @($script:GuiDiskMap.Keys)) { if (([string]$k) -match '^D\.(\d+)\.Kind$') { [void]$nums.Add([int]$Matches[1]) } }
    }
    return @($nums | Sort-Object)
}

function script:Get-GuiDiskValue {
    param([int]$N, [string]$Field)
    $k = 'D.{0}.{1}' -f $N, $Field
    if ($script:GuiDiskMap -and $script:GuiDiskMap.Contains($k)) { return [string]$script:GuiDiskMap[$k] }
    return ''
}

function script:Get-GuiDiskLook {
    # @(theme colour, words) for a verdict
    param([string]$Verdict)
    switch ($Verdict) {
        'Good' { return @('Good', 'Good') }
        'OK'   { return @('Good', 'OK (basic check)') }
        'Fair' { return @('Warn', 'Fair - keep an eye on it') }
        'Poor' { return @('Bad', 'Poor - replace soon') }
        'Bad'  { return @('Bad', 'Bad - replace now') }
    }
    return @('Dim', 'Not readable')
}

function script:Get-GuiDiskLines {
    # Plain text, one line per drive (and the problems under it). Used by Copy and by the handover report.
    param([switch]$Short)
    $out = New-Object System.Collections.ArrayList
    foreach ($n in (Get-GuiDiskNumbers)) {
        $look = Get-GuiDiskLook (Get-GuiDiskValue $n 'Verdict')
        $score = Get-GuiDiskValue $n 'Score'
        $line = 'Disk {0}: {1} ({2}, {3}) - {4}' -f $n, (Get-GuiDiskValue $n 'Model'), (Get-GuiDiskValue $n 'Size'), (Get-GuiDiskValue $n 'Kind'), $look[1]
        if ($score) { $line += (' ' + $score + '%') }
        $bits = @()
        $t = Get-GuiDiskValue $n 'Temp'; if ($t) { $bits += ($t + ' C') }
        $hrs = Get-GuiDiskValue $n 'Hours'; if ($hrs) { $bits += ($hrs + ' h powered on') }
        $life = Get-GuiDiskValue $n 'Life'; if ($life) { $bits += ('life ' + $life) }
        if ($bits.Count -gt 0) { $line += ('  |  ' + ($bits -join ', ')) }
        [void]$out.Add($line)
        if (-not $Short) {
            foreach ($note in ((Get-GuiDiskValue $n 'Notes') -split ' ;; ')) {
                if ($note -like 'bad|*' -or $note -like 'warn|*') { [void]$out.Add('    ! ' + $note.Substring($note.IndexOf('|') + 1)) }
            }
        }
    }
    return @($out)
}

function script:Add-GuiSmartTable {
    # The SMART attributes as a small table (hidden until the button above it is pressed).
    param($Parent, [string]$Text)
    $panel = New-Object Windows.Controls.StackPanel
    $panel.Visibility = 'Collapsed'
    $panel.Margin = New-Object Windows.Thickness 0, 6, 0, 2
    $widths = @(44, 0, 62, 62, 62, 120)
    $makeRow = {
        param($Cells, [string]$Role, [bool]$Head)
        $g = New-Object Windows.Controls.Grid
        $g.Margin = New-Object Windows.Thickness 0, 1, 0, 1
        for ($c = 0; $c -lt 6; $c++) {
            $cd = New-Object Windows.Controls.ColumnDefinition
            if ($widths[$c] -eq 0) { $cd.Width = New-Object Windows.GridLength 1, ([Windows.GridUnitType]::Star) } else { $cd.Width = New-Object Windows.GridLength $widths[$c] }
            [void]$g.ColumnDefinitions.Add($cd)
            $tb = New-Object Windows.Controls.TextBlock
            $tb.Text = [string]$Cells[$c]
            $tb.FontSize = 12
            $tb.TextTrimming = 'CharacterEllipsis'
            if ($c -ge 2) { $tb.TextAlignment = 'Right'; $tb.Margin = New-Object Windows.Thickness 0, 0, 6, 0 }
            if ($Head) { $tb.FontWeight = [Windows.FontWeights]::SemiBold }
            $tb.SetResourceReference([Windows.Controls.TextBlock]::ForegroundProperty, $Role)
            [Windows.Controls.Grid]::SetColumn($tb, $c)
            [void]$g.Children.Add($tb)
        }
        return $g
    }
    [void]$panel.Children.Add((& $makeRow @('ID', 'Attribute', 'Value', 'Worst', 'Limit', 'Raw') 'Dim' $true))
    foreach ($entry in ($Text -split ' ;; ')) {
        $f = $entry -split '\|'
        if ($f.Count -lt 7) { continue }
        $role = 'Text'
        if ($f[6] -eq 'bad') { $role = 'Bad' } elseif ($f[6] -eq 'warn') { $role = 'Warn' }
        [void]$panel.Children.Add((& $makeRow @($f[0], $f[1], $f[2], $f[3], $f[4], $f[5]) $role $false))
    }
    $hint = New-Object Windows.Controls.TextBlock
    $hint.Text = 'Value, Worst and Limit are the drive''s own scores (higher is better): the drive counts as failing when Value falls to the Limit. Raw is the counter as the drive reports it. Orange or red lines are the ones to look at.'
    $hint.FontSize = 11.5
    $hint.TextWrapping = 'Wrap'
    $hint.Margin = New-Object Windows.Thickness 0, 6, 0, 0
    $hint.SetResourceReference([Windows.Controls.TextBlock]::ForegroundProperty, 'Dim')
    [void]$panel.Children.Add($hint)
    $btn = New-Object Windows.Controls.Button
    $btn.Style = $script:GuiWindow.FindResource('SegBtn')
    $btn.HorizontalAlignment = 'Left'
    $btn.Padding = New-Object Windows.Thickness 12, 5, 12, 5
    $btn.Margin = New-Object Windows.Thickness 0, 8, 0, 0
    $count = @($Text -split ' ;; ').Count
    $btn.Content = ('Show SMART details ({0})' -f $count)
    $btn.Tag = @{ Panel = $panel; Count = $count }
    $btn.Add_Click({
        param($sender, $e)
        $info = $sender.Tag
        if ($info.Panel.Visibility -eq 'Visible') { $info.Panel.Visibility = 'Collapsed'; $sender.Content = ('Show SMART details ({0})' -f $info.Count) }
        else { $info.Panel.Visibility = 'Visible'; $sender.Content = 'Hide SMART details' }
    })
    [void]$Parent.Children.Add($btn)
    [void]$Parent.Children.Add($panel)
}

function script:Show-GuiDiskHealth {
    $w = $script:GuiWindow
    $page = Enter-GuiInfoPage 'Disk health' 'disk' '__DISKS'
    $have = ($script:GuiDiskMap -and $script:GuiDiskMap.Count -gt 0)
    if (-not $have -and -not $script:GuiDiskBusy) { Start-GuiDiskScan }
    $bar = New-Object Windows.Controls.DockPanel
    $bar.Margin = New-Object Windows.Thickness 0, 0, 0, 10
    $refresh = New-GuiIconButton 'refresh' 'Read the drives again' 18
    $refresh.Margin = New-Object Windows.Thickness 8, 0, 0, 0
    [Windows.Controls.DockPanel]::SetDock($refresh, 'Right')
    $refresh.Add_Click({ Start-GuiDiskScan; Show-GuiDiskHealth })
    $copyAll = New-GuiIconButton 'copyall' 'Copy the disk health as plain text' 18
    [Windows.Controls.DockPanel]::SetDock($copyAll, 'Right')
    $copyAll.IsEnabled = $have
    $copyAll.Add_Click({ param($sender, $e) if (Set-GuiClipboard ((Get-GuiDiskLines) -join "`r`n")) { Show-GuiCopied $sender '' } })
    [void]$bar.Children.Add($refresh)
    [void]$bar.Children.Add($copyAll)
    $state = New-Object Windows.Controls.TextBlock
    $state.VerticalAlignment = 'Center'
    $state.FontSize = 13
    $state.TextWrapping = 'Wrap'
    $state.SetResourceReference([Windows.Controls.TextBlock]::ForegroundProperty, 'Dim')
    if ($script:GuiDiskBusy) { $state.Text = 'Reading the drives ... (a few seconds)' }
    elseif ($have) { $state.Text = 'The health percentage is this tool''s own estimate from what each drive reports.' }
    [void]$bar.Children.Add($state)
    [void]$page.Children.Add($bar)

    $nums = @(Get-GuiDiskNumbers)
    if ($nums.Count -eq 0 -and -not $script:GuiDiskBusy) {
        Add-GuiPageText $page 'Windows did not list any drive, or the drives could not be read. Press the refresh icon to try again.' 13.5 'Dim'
        return
    }
    foreach ($n in $nums) {
        $look = Get-GuiDiskLook (Get-GuiDiskValue $n 'Verdict')
        $model = Get-GuiDiskValue $n 'Model'
        if (-not $model) { $model = 'Unnamed drive' }
        $stack = Add-GuiInfoCard $page ('Disk {0}   -   {1}' -f $n, $model) 'disk'

        $head = New-Object Windows.Controls.StackPanel
        $head.Orientation = 'Horizontal'
        $head.Margin = New-Object Windows.Thickness 0, 0, 0, 8
        $badge = New-Object Windows.Controls.Border
        $badge.CornerRadius = New-Object Windows.CornerRadius 8
        $badge.Padding = New-Object Windows.Thickness 12, 4, 12, 4
        $badge.SetResourceReference([Windows.Controls.Border]::BackgroundProperty, [string]$look[0])
        $bt = New-Object Windows.Controls.TextBlock
        $bt.Text = [string]$look[1]
        $score = Get-GuiDiskValue $n 'Score'
        if ($score) { $bt.Text = ('{0}   {1}%' -f $look[1], $score) }
        $bt.FontSize = 15
        $bt.FontWeight = [Windows.FontWeights]::Bold
        $bt.Foreground = [Windows.Media.Brushes]::White
        $badge.Child = $bt
        [void]$head.Children.Add($badge)
        $src = New-Object Windows.Controls.TextBlock
        $src.Text = ('Read from: ' + (Get-GuiDiskValue $n 'Source'))
        $src.FontSize = 12
        $src.VerticalAlignment = 'Center'
        $src.Margin = New-Object Windows.Thickness 12, 0, 0, 0
        $src.SetResourceReference([Windows.Controls.TextBlock]::ForegroundProperty, 'Dim')
        [void]$head.Children.Add($src)
        [void]$stack.Children.Add($head)

        $notes = Get-GuiDiskValue $n 'Notes'
        foreach ($note in ($notes -split ' ;; ')) {
            $cut = $note.IndexOf('|')
            if ($cut -lt 1) { continue }
            $sev = $note.Substring(0, $cut)
            $icon = 'info'; $role = 'Dim'
            if ($sev -eq 'bad') { $icon = 'error'; $role = 'Bad' } elseif ($sev -eq 'warn') { $icon = 'alert'; $role = 'Warn' } elseif ($sev -eq 'ok') { $icon = 'check'; $role = 'Good' }
            $tb = New-Object Windows.Controls.TextBlock
            Set-GuiIconText $tb $note.Substring($cut + 1) $icon 15 $role
            $tb.FontSize = 13
            $tb.TextWrapping = 'Wrap'
            $tb.Margin = New-Object Windows.Thickness 0, 2, 0, 2
            $tb.SetResourceReference([Windows.Controls.TextBlock]::ForegroundProperty, 'Text')
            [void]$stack.Children.Add($tb)
        }

        $facts = New-Object Windows.Controls.StackPanel
        $facts.Margin = New-Object Windows.Thickness 0, 8, 0, 0
        Add-GuiInfoRow $facts 'Type' (((Get-GuiDiskValue $n 'Kind') + '   ' + (Get-GuiDiskValue $n 'Size')).Trim()) $false
        Add-GuiInfoRow $facts 'Serial number' (Get-GuiDiskValue $n 'Serial')
        Add-GuiInfoRow $facts 'Firmware' (Get-GuiDiskValue $n 'Firmware') $false
        Add-GuiInfoRow $facts 'Connected by' (Get-GuiDiskValue $n 'Bus') $false
        $t = Get-GuiDiskValue $n 'Temp'; if ($t) { Add-GuiInfoRow $facts 'Temperature' ($t + ' C') $false }
        $hrs = Get-GuiDiskValue $n 'Hours'
        if ($hrs) { Add-GuiInfoRow $facts 'Powered on' ('{0} hours  (about {1} days)' -f $hrs, [int]([double]$hrs / 24)) $false }
        Add-GuiInfoRow $facts 'Life left' (Get-GuiDiskValue $n 'Life') $false
        Add-GuiInfoRow $facts 'Data written' (Get-GuiDiskValue $n 'Written') $false
        Add-GuiInfoRow $facts 'Data read' (Get-GuiDiskValue $n 'Read') $false
        Add-GuiInfoRow $facts 'Power cycles' (Get-GuiDiskValue $n 'Cycles') $false
        Add-GuiInfoRow $facts 'Unsafe shutdowns' (Get-GuiDiskValue $n 'Unsafe') $false
        Add-GuiInfoRow $facts 'Media errors' (Get-GuiDiskValue $n 'Media') $false
        Add-GuiInfoRow $facts 'Spare capacity' (Get-GuiDiskValue $n 'Spare') $false
        Add-GuiInfoRow $facts 'Windows status' (Get-GuiDiskValue $n 'Win') $false
        [void]$stack.Children.Add($facts)
        $smart = Get-GuiDiskValue $n 'Smart'
        if ($smart) { Add-GuiSmartTable $stack $smart }
    }
    Add-GuiPageText $page 'The percentage is an estimate made by this tool from SMART, the NVMe health log and Windows'' own counters, so it is not the same number other disk programs show. Drives in USB cases or behind a RAID controller often hide their data. Nothing here writes to a drive.' 12 'Dim' 4 10
}

function script:Show-GuiSystemInfo {
    $w = $script:GuiWindow
    $page = Enter-GuiInfoPage 'System information' 'sysinfo' '__SYS'
    $map = $script:GuiSysMap
    $bar = New-Object Windows.Controls.DockPanel
    $bar.Margin = New-Object Windows.Thickness 0, 0, 0, 10
    $refresh = New-GuiIconButton 'refresh' 'Read the details again' 18
    $refresh.Margin = New-Object Windows.Thickness 8, 0, 0, 0
    [Windows.Controls.DockPanel]::SetDock($refresh, 'Right')
    $refresh.Add_Click({ Start-GuiSysInfo; Show-GuiSystemInfo })
    $copyAll = New-GuiIconButton 'copyall' 'Copy everything as plain text' 18
    [Windows.Controls.DockPanel]::SetDock($copyAll, 'Right')
    $copyAll.IsEnabled = ($map -and $map.Count -gt 0)
    $copyAll.Add_Click({ param($sender, $e) if (Set-GuiClipboard $script:GuiAllText) { Show-GuiCopied $sender '' } })
    [void]$bar.Children.Add($refresh)
    [void]$bar.Children.Add($copyAll)
    $state = New-Object Windows.Controls.TextBlock
    $state.VerticalAlignment = 'Center'
    $state.FontSize = 13
    $state.TextWrapping = 'Wrap'
    $state.SetResourceReference([Windows.Controls.TextBlock]::ForegroundProperty, 'Dim')
    if (-not $map -or $map.Count -eq 0) { $state.Text = 'Reading this PC''s details ...' }
    elseif ($script:GuiSysPending) { $state.Text = 'More details are still loading ...' }
    else { $state.Text = 'Every detail of this PC. The icon next to a line copies that line.' }
    [void]$bar.Children.Add($state)
    [void]$page.Children.Add($bar)
    if (-not $map -or $map.Count -eq 0) { return }

    $get = { param($k) if ($map.Contains($k)) { ([string]$map[$k]).Trim() } else { '' } }
    $lines = { param($v) ($v -replace '\s+/\s+', "`n") }
    $sections = @(
        @('THIS PC', 'laptop', @('Computer name', 'Model', 'Serial number', 'BIOS', 'Boot mode', 'Secure Boot', 'TPM', 'Motherboard')),
        @('PROCESSOR', 'cpu', @('Processor', 'Codename', 'Max speed', 'Cache', 'Socket', 'Virtualization')),
        @('MEMORY', 'ram', @('Memory', '@RAMNOW', '@RAMSLOTS')),
        @('STORAGE', 'disk', @('Storage', '@DISK')),
        @('GRAPHICS AND SCREEN', 'screen', @('Graphics', '@SCREEN')),
        @('WINDOWS', 'windows', @('Windows', 'Version', '@BUILD', 'Installed', 'Last boot', '@UPTIME', 'User', 'Domain', 'Time zone')),
        @('NETWORK AND BATTERY', 'wifi', @('@NET', '@ADAPTERS', '@BATTERY'))
    )
    foreach ($sec in $sections) {
        $rows = New-Object System.Collections.ArrayList          # label, value pairs for this card
        foreach ($label in @($sec[2])) {
            $label = [string]$label
            switch ($label) {
                '@RAMNOW'   { $h = Get-GuiHealth 'H.RAM'; if ($h) { [void]$rows.Add(@('In use now', [string]$h.Text)) } }
                '@RAMSLOTS' { $rv = Get-GuiRamView; if ($rv) { [void]$rows.Add(@('Slots', [string]$rv.Value)); if ($rv.Line2) { [void]$rows.Add(@('', [string]$rv.Line2)) } } }
                '@DISK'     { $h = Get-GuiHealth 'H.Disk'; if ($h) { [void]$rows.Add(@('System drive', [string]$h.Text)) } }
                '@SCREEN'   {
                    $dv = Get-GuiDisplayView
                    if ($dv) {
                        $scr = ('{0} x {1}   {2} Hz' -f $dv.Width, $dv.Height, $dv.Hz)
                        if ($dv.Kind) { $scr += ('   ' + $dv.Kind) }
                        [void]$rows.Add(@('Screen', $scr))
                        if ($dv.Monitor) { [void]$rows.Add(@('Monitor', [string]$dv.Monitor)) }
                        if ($dv.ExtraLine) { [void]$rows.Add(@('Scaling and colour', [string]$dv.ExtraLine)) }
                        if ($dv.RateLine) { [void]$rows.Add(@('Refresh rates', [string]$dv.RateLine)) }
                    }
                }
                '@UPTIME'   { $h = Get-GuiHealth 'H.Uptime'; if ($h) { [void]$rows.Add(@('Running for', ([string]$h.Text -replace '^Up\s*', ''))) } }
                '@NET'      { $h = Get-GuiHealth 'H.Net'; if ($h) { [void]$rows.Add(@('Internet', [string]$h.Text)) } }
                '@BUILD'    {
                    $bs = Get-GuiBuildStatus
                    if ($bs) {
                        [void]$rows.Add(@('Build check', ('{0}   {1}' -f $bs.Short, $bs.Detail).Trim()))
                        if ($bs.Newest) { [void]$rows.Add(@('Latest for this version', [string]$bs.Newest)) }
                        [void]$rows.Add(@(('Newest ' + $bs.OsName), [string]$bs.NewestOs))
                    } elseif (-not $script:GuiBuilds) { [void]$rows.Add(@('Build check', 'Loading the newest build list ...')) }
                }
                '@ADAPTERS' {
                    $adText = & $get 'Network adapters'
                    $ai = 0
                    foreach ($na in @($adText -split '\s+/\s+' | Where-Object { $_ })) { $ai++; [void]$rows.Add(@(('Adapter ' + $ai), [string]$na)) }
                    $mm = Read-GuiMonitor
                    if ($mm.ContainsKey('mac') -and $mm.ContainsKey('nic')) { [void]$rows.Add(@('In use now', ('{0}   MAC {1}' -f $mm['nic'], $mm['mac']))) }
                }
                '@BATTERY'  {
                    $h = Get-GuiHealth 'H.Battery'
                    if ($h) {
                        $bp = ([string]$h.Text) -split '\|', 2
                        if ([int]$h.Pct -ge 0) { [void]$rows.Add(@('Battery health', ('{0} %   {1}' -f [int]$h.Pct, [string]$bp[0]).Trim())); if ($bp.Count -gt 1 -and $bp[1]) { [void]$rows.Add(@('', [string]$bp[1])) } }
                        elseif ($bp.Count -gt 1) { [void]$rows.Add(@('Battery', [string]$bp[1])) }
                    }
                }
                default {
                    $v = & $get $label
                    if ($v) {
                        if ($label -eq 'Storage' -or $label -eq 'Graphics') { $v = & $lines $v }
                        [void]$rows.Add(@($label, $v))
                    }
                }
            }
        }
        if ($rows.Count -eq 0) { continue }
        $card = Add-GuiInfoCard $page ([string]$sec[0]) ([string]$sec[1])
        foreach ($r in $rows) { Add-GuiInfoRow $card ([string]$r[0]) ([string]$r[1]) ([bool]([string]$r[0])) }
    }
}

# ---------------------------------------------------------------- licence and about
function script:Show-GuiLicense {
    $page = Enter-GuiInfoPage 'Licence' 'license' '__LIC'
    $repo = [string](Get-Prop $script:Config 'RepoUrl' 'https://github.com/BlueStreak79/Setup-v2.0')
    $card = Add-GuiInfoCard $page 'BLUE''S SETUP - USE-ONLY LICENCE' 'license'
    Add-GuiPageText $card 'Copyright (c) 2026 Mustafa Merchant. All rights reserved.' 15 'Text' 0 8
    Add-GuiPageText $card 'In short:' 12 'Dim' 0 4
    Add-GuiPageText $card '- You may run it, unchanged, as published by the copyright holder, for your own use on computers you are allowed to work on. Running it from the owner''s own link is the intended way.' 13.5 'Text' 0 4
    Add-GuiPageText $card '- You may not copy it, change it, merge it with other software, or publish, upload, host, share, sell or hand out any part of it, remove its notice or name, or present it as your own - unless the copyright holder agrees in writing.' 13.5 'Text' 0 4
    Add-GuiPageText $card '- The programs it starts (Ninite, Microsoft tools and others) belong to their makers and have their own terms. They are not covered by this licence.' 13.5 'Text' 0 4
    Add-GuiPageText $card '- It is provided as it is, without any warranty. It changes system settings and installs or removes programs, so use it at your own risk.' 13.5 'Text' 0 10
    Add-GuiPageText $card 'This is a summary. The full text in the repository is what applies.' 12 'Dim' 0 4
    $row = New-Object Windows.Controls.WrapPanel
    $links = @(@('Read the full licence', 'license', ($repo + '/blob/main/LICENSE')), @('Third-party notices', 'doc', ($repo + '/blob/main/THIRD-PARTY-NOTICES.md')))
    foreach ($l in $links) {
        $b = New-Object Windows.Controls.Button
        $b.Style = $script:GuiWindow.FindResource('NavBtn')
        $b.Content = (New-GuiIconBlock ([string]$l[0]) ([string]$l[1]) 17 'Group')
        $b.Tag = [string]$l[2]
        $b.Padding = New-Object Windows.Thickness 14, 8, 14, 8
        $b.Margin = New-Object Windows.Thickness 0, 0, 10, 6
        $b.ToolTip = [string]$l[2]
        $b.Add_Click({ param($sender, $e) Open-GuiLink ([string]$sender.Tag) })
        [void]$row.Children.Add($b)
    }
    [void]$card.Children.Add($row)
}

function script:Show-GuiAbout {
    $page = Enter-GuiInfoPage 'About' 'about' '__ABOUT'
    $repo = [string](Get-Prop $script:Config 'RepoUrl' 'https://github.com/BlueStreak79/Setup-v2.0')
    $site = [string](Get-Prop $script:Config 'WebsiteUrl' 'https://bluestreak79.github.io/Setup-v2.0/')
    $card = Add-GuiInfoCard $page ([string]$script:Config.Title).ToUpper() 'cog'
    Add-GuiPageText $card 'Sets up freshly formatted Windows 10 and 11 PCs in a few clicks. Everything runs from GitHub: nothing is installed on the PC, and what it downloads is deleted when the window closes.' 13.5 'Text' 0 10
    Add-GuiInfoRow $card 'Made by' 'Mustafa Merchant' $false
    Add-GuiInfoRow $card 'Tools' ('{0} tools   (lists: {1})' -f $script:Catalog.Count, $script:CatalogState) $false
    Add-GuiInfoRow $card 'This PC' (Get-OsLabel) $false
    Add-GuiInfoRow $card 'PowerShell' ([string]$PSVersionTable.PSVersion) $false
    Add-GuiInfoRow $card 'Log folder' (Join-Path $script:AppFolder 'logs') $true
    $row = New-Object Windows.Controls.WrapPanel
    $row.Margin = New-Object Windows.Thickness 0, 8, 0, 0
    $links = @(@('Website', 'web', $site), @('GitHub', 'doc', $repo), @('Licence', 'license', '__LIC'))
    foreach ($l in $links) {
        $b = New-Object Windows.Controls.Button
        $b.Style = $script:GuiWindow.FindResource('NavBtn')
        $b.Content = (New-GuiIconBlock ([string]$l[0]) ([string]$l[1]) 17 'Group')
        $b.Tag = [string]$l[2]
        $b.Padding = New-Object Windows.Thickness 14, 8, 14, 8
        $b.Margin = New-Object Windows.Thickness 0, 0, 10, 6
        $b.Add_Click({ param($sender, $e) if ([string]$sender.Tag -eq '__LIC') { Show-GuiLicense } else { Open-GuiLink ([string]$sender.Tag) } })
        [void]$row.Children.Add($b)
    }
    [void]$card.Children.Add($row)
}

# ---------------------------------------------------------------- fitting the window to the screen
function script:Update-GuiLayoutForSize {
    # Keeps the three columns usable on small screens: a narrower left list, and an activity panel that never pushes the page out.
    $w = $script:GuiWindow
    if (-not $w) { return }
    $ww = [double]$w.ActualWidth
    $hh = [double]$w.ActualHeight
    if ($ww -lt 100 -or $hh -lt 100) { return }
    $grid = $w.FindName('BodyGrid')
    $cols = $grid.ColumnDefinitions
    $side = 250.0
    $pageMin = 380.0
    if ($ww -lt 1000) { $side = 206.0; $pageMin = 300.0 }
    if ([double]$cols[0].Width.Value -ne $side) { $cols[0].Width = [Windows.GridLength]::new($side) }
    if ([double]$cols[3].MinWidth -ne $pageMin) { $cols[3].MinWidth = $pageMin }
    $room = [Math]::Max(200.0, $ww - $side - $pageMin - 12.0)
    foreach ($ci in 1, 5) {
        $gl = $cols[$ci].Width
        if ($gl.IsAbsolute -and $gl.Value -gt 0 -and $gl.Value -gt $room) {
            $cols[$ci].MinWidth = [Math]::Min([double]$cols[$ci].MinWidth, $room)
            $cols[$ci].Width = [Windows.GridLength]::new($room)
        }
    }
    $rows = $grid.RowDefinitions
    $rh = [double]$rows[2].Height.Value
    if ($rh -gt 0 -and $rh -gt $hh * 0.45) { $rows[2].Height = [Windows.GridLength]::new([Math]::Max(110.0, [Math]::Floor($hh * 0.4))) }
}

function script:Set-GuiWindowFit {
    # Sizes the window to the usable part of the screen (above the taskbar) and centres it.
    $w = $script:GuiWindow
    $area = [Windows.SystemParameters]::WorkArea
    $w.MaxWidth = $area.Width
    $w.MaxHeight = $area.Height
    $w.MinWidth = [Math]::Min(900.0, $area.Width)
    $w.MinHeight = [Math]::Min(560.0, $area.Height)
    if ([string]$w.WindowState -eq 'Normal') {
        $w.Width = [Math]::Min(1200.0, [Math]::Floor($area.Width * 0.94))
        $w.Height = [Math]::Min(820.0, [Math]::Floor($area.Height * 0.94))
        $w.Left = $area.Left + [Math]::Floor(($area.Width - $w.Width) / 2)
        $w.Top = $area.Top + [Math]::Floor(($area.Height - $w.Height) / 2)
    }
    $script:GuiAreaKey = ('{0},{1},{2},{3}' -f [int]$area.Left, [int]$area.Top, [int]$area.Width, [int]$area.Height)
    try { Update-GuiLayoutForSize } catch { }
}

function script:Update-GuiDisplayFit {
    # Runs on every refresh (4 times a second) and costs one comparison: when the usable screen area has changed (a graphics driver
    # was installed, the resolution or the scaling was changed, a monitor was plugged in or out) the window is fitted to it at once.
    $w = $script:GuiWindow
    if (-not $w) { return }
    $area = [Windows.SystemParameters]::WorkArea
    $key = ('{0},{1},{2},{3}' -f [int]$area.Left, [int]$area.Top, [int]$area.Width, [int]$area.Height)
    if ($key -eq $script:GuiAreaKey) { return }
    Set-GuiWindowFit
    Write-Log ('Screen changed: usable area is now {0} x {1}; the window was fitted to it.' -f [int]$area.Width, [int]$area.Height) 'INFO'
}

# ---------------------------------------------------------------- is Windows on the newest build?
function script:Start-GuiBuildFetch {
    # Downloads windows-builds.json (your repository, refreshed daily by GitHub) in the background. Nothing waits for it.
    if ($script:GuiBuildTried) { return }
    $script:GuiBuildTried = $true
    try {
        $url = [string](Get-Prop $script:Config 'BuildList' '{Base}/windows-builds.json')
        if (-not $url) { return }
        $url = Add-CacheBuster (Expand-Vars $url)
        $client = New-Object Net.WebClient
        $client.Encoding = [Text.Encoding]::UTF8
        $script:GuiBuildTask = $client.DownloadStringTaskAsync([uri]$url)
    } catch { Write-Log ('Build list: ' + $_.Exception.Message) 'WARN' }
}

function script:Update-GuiBuildTask {
    # Called from the window timer: picks up the finished download.
    $task = $script:GuiBuildTask
    if (-not $task -or -not $task.IsCompleted) { return }
    $script:GuiBuildTask = $null
    try {
        if ($task.IsFaulted -or $task.IsCanceled) { Write-Log 'Build list: could not be downloaded (offline?).' 'WARN'; return }
        $obj = ([string]$task.Result).TrimStart([char]0xFEFF) | ConvertFrom-Json
        $map = @{}
        foreach ($prop in $obj.Builds.PSObject.Properties) {
            $b = [string]$prop.Value.Build
            if ($b -match '^\d{5}\.\d+$') { $map[[string]$prop.Name] = @{ Name = [string]$prop.Value.Name; Build = $b; Kb = [string]$prop.Value.Kb; Date = [string]$prop.Value.Date } }
        }
        if ($map.Count -eq 0) { return }
        $script:GuiBuilds = @{ Map = $map; Latest10 = [string]$obj.Latest.'10'; Latest11 = [string]$obj.Latest.'11'; Updated = [string]$obj.Updated }
        Write-Log ('Build list: {0} versions (updated {1})' -f $map.Count, $script:GuiBuilds.Updated)
        if ($script:GuiHome) { Show-GuiHome }
        elseif (Test-GuiPageIs '__SYS') { Show-GuiSystemInfo }
        if ($script:GuiSysMap -and $script:GuiSysMap.Count -gt 0) { Show-GuiSysTiles }
    } catch { Write-Log ('Build list: ' + $_.Exception.Message) 'WARN' }
}

function script:Get-GuiBuildStatus {
    # Compares this PC's build with the newest one. Returns $null until both are known, otherwise
    #   Level 1 = up to date, 0 = an update is available (or the version is old), 2 = up to date but a newer version of Windows exists
    #   Short (a word or two), Detail (one line), Current, Newest (for this version), NewestOs (newest Windows 10 / 11 build)
    $b = $script:GuiBuilds
    if (-not $b -or -not $script:GuiSysMap -or -not $script:GuiSysMap.Contains('Version')) { return $null }
    if (([string]$script:GuiSysMap['Version']) -notmatch 'build (\d{5})\.(\d+)') { return $null }
    $major = [string]$Matches[1]
    $rev = [int]$Matches[2]
    $current = '{0}.{1}' -f $major, $rev
    $osName = 'Windows 10'; $newestOs = [string]$b.Latest10
    if ([int]$major -ge 22000) { $osName = 'Windows 11'; $newestOs = [string]$b.Latest11 }
    if (-not $newestOs) { return $null }
    $osMajor = ($newestOs -split '\.')[0]
    $r = @{ Current = $current; NewestOs = $newestOs; OsName = $osName; Newest = ''; Level = 1; Short = 'Up to date'; Detail = '' }
    if ($b.Map.ContainsKey($major)) {
        $newest = [string]$b.Map[$major].Build
        $r.Newest = $newest
        $newestRev = [int](($newest -split '\.')[1])
        $kb = [string]$b.Map[$major].Kb
        $vname = [string]$b.Map[$major].Name
        if ($rev -lt $newestRev) {
            $r.Level = 0; $r.Short = 'Update available'
            $r.Detail = ('This PC {0}  ->  latest {1}' -f $current, $newest)
            if ($kb) { $r.Detail += ('  ({0})' -f $kb) }
            if ($major -ne $osMajor) { $r.Detail += ('.  Newest {0}: {1}' -f $osName, $newestOs) }
        } elseif ($major -ne $osMajor) {
            $r.Level = 2; $r.Short = 'Latest for its version'
            $r.Detail = ('{0} is the latest for {1}.  Newest {2}: {3}' -f $current, $vname, $osName, $newestOs)
        } else {
            $r.Detail = ('{0} is the latest {1} build' -f $current, $osName)
        }
    } else {
        $r.Level = 0; $r.Short = 'Old version'
        $r.Detail = ('Build {0} is not a current {1} version.  Newest {1}: {2}' -f $current, $osName, $newestOs)
    }
    return $r
}

$script:GuiXaml = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        xmlns:sys="clr-namespace:System;assembly=mscorlib"
        Title="Setup" Width="1180" Height="800" MinWidth="900" MinHeight="560"
        WindowStartupLocation="CenterScreen" Background="{DynamicResource Bg}"
        FontFamily="Segoe UI" FontSize="14" UseLayoutRounding="True"
        Stylus.IsPressAndHoldEnabled="False" Stylus.IsFlicksEnabled="False">
  <Window.Resources>
    <sys:Double x:Key="RingOn">0</sys:Double>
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

    <Style x:Key="SegBtn" TargetType="Button">
      <Setter Property="FocusVisualStyle" Value="{x:Null}"/>
      <Setter Property="Background" Value="Transparent"/>
      <Setter Property="Foreground" Value="{DynamicResource Text}"/>
      <Setter Property="FontSize" Value="12.5"/>
      <Setter Property="Cursor" Value="Hand"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="Button">
            <Grid>
              <Border x:Name="Box" Background="{TemplateBinding Background}" CornerRadius="8"/>
              <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center"/>
              <Border x:Name="Ring" CornerRadius="8" BorderThickness="2" BorderBrush="{DynamicResource Accent}" Opacity="{DynamicResource RingOn}" Visibility="Collapsed" IsHitTestVisible="False"/>
            </Grid>
            <ControlTemplate.Triggers>
              <Trigger Property="IsKeyboardFocused" Value="True">
                <Setter TargetName="Ring" Property="Visibility" Value="Visible"/>
              </Trigger>
              <Trigger Property="IsMouseOver" Value="True">
                <Setter TargetName="Box" Property="Background" Value="#22808080"/>
              </Trigger>
            </ControlTemplate.Triggers>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>
    <Style x:Key="NavBtn" TargetType="Button">
      <Setter Property="FocusVisualStyle" Value="{x:Null}"/>
      <Setter Property="Background" Value="{DynamicResource Card}"/>
      <Setter Property="Foreground" Value="{DynamicResource Text}"/>
      <Setter Property="Padding" Value="16,11"/>
      <Setter Property="Cursor" Value="Hand"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="Button">
            <Grid>
              <Border x:Name="Box" Background="{TemplateBinding Background}" CornerRadius="10" Padding="{TemplateBinding Padding}">
                <ContentPresenter HorizontalAlignment="{TemplateBinding HorizontalContentAlignment}" VerticalAlignment="Center"/>
              </Border>
              <Border x:Name="Ring" CornerRadius="10" BorderThickness="2" BorderBrush="{DynamicResource Accent}" Opacity="{DynamicResource RingOn}" Visibility="Collapsed" IsHitTestVisible="False"/>
            </Grid>
            <ControlTemplate.Triggers>
              <Trigger Property="IsKeyboardFocused" Value="True">
                <Setter TargetName="Ring" Property="Visibility" Value="Visible"/>
              </Trigger>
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
      <Setter Property="FocusVisualStyle" Value="{x:Null}"/>
      <Setter Property="Background" Value="{DynamicResource Grad}"/>
      <Setter Property="Foreground" Value="White"/>
      <Setter Property="FontSize" Value="16"/>
      <Setter Property="FontWeight" Value="Bold"/>
      <Setter Property="Padding" Value="16,15"/>
      <Setter Property="Cursor" Value="Hand"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="Button">
            <Grid>
              <Border x:Name="Box" Background="{TemplateBinding Background}" CornerRadius="12" Padding="{TemplateBinding Padding}">
                <ContentPresenter HorizontalAlignment="{TemplateBinding HorizontalContentAlignment}" VerticalAlignment="Center"/>
              </Border>
              <Border x:Name="Ring" CornerRadius="12" BorderThickness="2" BorderBrush="{DynamicResource Accent}" Opacity="{DynamicResource RingOn}" Visibility="Collapsed" IsHitTestVisible="False"/>
            </Grid>
            <ControlTemplate.Triggers>
              <Trigger Property="IsKeyboardFocused" Value="True">
                <Setter TargetName="Ring" Property="Visibility" Value="Visible"/>
              </Trigger>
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
      <Setter Property="FocusVisualStyle" Value="{x:Null}"/>
      <Setter Property="Background" Value="{DynamicResource Card}"/>
      <Setter Property="Foreground" Value="{DynamicResource Text}"/>
      <Setter Property="BorderBrush" Value="{DynamicResource CardHover}"/>
      <Setter Property="BorderThickness" Value="1"/>
      <Setter Property="Padding" Value="14,12"/>
      <Setter Property="Cursor" Value="Hand"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="Button">
            <Grid>
              <Border x:Name="Box" Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}"
                      BorderThickness="{TemplateBinding BorderThickness}" CornerRadius="12" Padding="{TemplateBinding Padding}">
                <ContentPresenter VerticalAlignment="Center"/>
              </Border>
              <Border x:Name="Ring" CornerRadius="12" BorderThickness="2" BorderBrush="{DynamicResource Accent}" Opacity="{DynamicResource RingOn}" Visibility="Collapsed" IsHitTestVisible="False"/>
            </Grid>
            <ControlTemplate.Triggers>
              <Trigger Property="IsKeyboardFocused" Value="True">
                <Setter TargetName="Ring" Property="Visibility" Value="Visible"/>
              </Trigger>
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
      <Setter Property="FocusVisualStyle" Value="{x:Null}"/>
      <Setter Property="Foreground" Value="{DynamicResource Text}"/>
      <Setter Property="Cursor" Value="Hand"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="CheckBox">
            <StackPanel Orientation="Horizontal" Background="Transparent">
              <Grid VerticalAlignment="Center">
                <Border x:Name="Box" Width="24" Height="24" CornerRadius="7" BorderThickness="2"
                        Background="{DynamicResource Bg}" BorderBrush="{DynamicResource Dim}" VerticalAlignment="Center">
                  <Path x:Name="Tick" Data="M 4,12 L 9,17 L 19,6" Stroke="{DynamicResource Bg}" StrokeThickness="2.8"
                        StrokeStartLineCap="Round" StrokeEndLineCap="Round" StrokeLineJoin="Round" Visibility="Collapsed"/>
                </Border>
                <Border x:Name="Ring" Margin="-4" CornerRadius="10" BorderThickness="2" BorderBrush="{DynamicResource Accent}" Opacity="{DynamicResource RingOn}" Visibility="Collapsed" IsHitTestVisible="False"/>
              </Grid>
              <ContentPresenter Margin="14,0,0,0" VerticalAlignment="Center"/>
            </StackPanel>
            <ControlTemplate.Triggers>
              <Trigger Property="IsKeyboardFocused" Value="True">
                <Setter TargetName="Ring" Property="Visibility" Value="Visible"/>
              </Trigger>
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

    <!-- A text box without its own frame: the rounded frame is drawn by the control around it (the search bars). -->
    <Style x:Key="PillBox" TargetType="TextBox">
      <Setter Property="FocusVisualStyle" Value="{x:Null}"/>
      <Setter Property="Foreground" Value="{DynamicResource Text}"/>
      <Setter Property="Background" Value="Transparent"/>
      <Setter Property="CaretBrush" Value="{DynamicResource Accent}"/>
      <Setter Property="BorderThickness" Value="0"/>
      <Setter Property="Padding" Value="0"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="TextBox">
            <ScrollViewer x:Name="PART_ContentHost" Background="Transparent" Focusable="False" HorizontalScrollBarVisibility="Hidden" VerticalScrollBarVisibility="Hidden"/>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>

    <!-- Scroll bars: slim and quiet at rest, wider and lit up in the theme's accent colour when the mouse is near.
         Every colour is a theme brush, so it changes with the theme. Applies to every scroll bar in the window. -->
    <Style x:Key="ScrollPage" TargetType="RepeatButton">
      <Setter Property="Focusable" Value="False"/>
      <Setter Property="IsTabStop" Value="False"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="RepeatButton">
            <Border Background="Transparent"/>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>

    <ControlTemplate x:Key="ScrollThumbTemplate" TargetType="Thumb">
      <Border x:Name="Bar" CornerRadius="5" Background="{DynamicResource Dim}" Opacity="0.55"/>
      <ControlTemplate.Triggers>
        <Trigger Property="IsMouseOver" Value="True">
          <Setter TargetName="Bar" Property="Background" Value="{DynamicResource Accent}"/>
          <Setter TargetName="Bar" Property="Opacity" Value="1"/>
        </Trigger>
        <Trigger Property="IsDragging" Value="True">
          <Setter TargetName="Bar" Property="Background" Value="{DynamicResource Grad}"/>
          <Setter TargetName="Bar" Property="Opacity" Value="1"/>
        </Trigger>
      </ControlTemplate.Triggers>
    </ControlTemplate>

    <ControlTemplate x:Key="ScrollVertical" TargetType="ScrollBar">
      <Grid Background="Transparent">
        <Border x:Name="Rail" CornerRadius="5" Margin="5,0" Background="{DynamicResource CardHover}" Opacity="0"/>
        <Track x:Name="PART_Track" IsDirectionReversed="True">
          <Track.DecreaseRepeatButton>
            <RepeatButton Style="{StaticResource ScrollPage}" Command="ScrollBar.PageUpCommand"/>
          </Track.DecreaseRepeatButton>
          <Track.Thumb>
            <Thumb x:Name="TheThumb" Margin="4,0" MinHeight="32" Template="{StaticResource ScrollThumbTemplate}"/>
          </Track.Thumb>
          <Track.IncreaseRepeatButton>
            <RepeatButton Style="{StaticResource ScrollPage}" Command="ScrollBar.PageDownCommand"/>
          </Track.IncreaseRepeatButton>
        </Track>
      </Grid>
      <ControlTemplate.Triggers>
        <Trigger Property="IsMouseOver" Value="True">
          <Setter TargetName="TheThumb" Property="Margin" Value="1,0"/>
          <Setter TargetName="Rail" Property="Margin" Value="2,0"/>
          <Setter TargetName="Rail" Property="Opacity" Value="0.6"/>
        </Trigger>
        <Trigger Property="IsEnabled" Value="False">
          <Setter Property="Opacity" Value="0.3"/>
        </Trigger>
      </ControlTemplate.Triggers>
    </ControlTemplate>

    <ControlTemplate x:Key="ScrollHorizontal" TargetType="ScrollBar">
      <Grid Background="Transparent">
        <Border x:Name="Rail" CornerRadius="5" Margin="0,5" Background="{DynamicResource CardHover}" Opacity="0"/>
        <Track x:Name="PART_Track">
          <Track.DecreaseRepeatButton>
            <RepeatButton Style="{StaticResource ScrollPage}" Command="ScrollBar.PageLeftCommand"/>
          </Track.DecreaseRepeatButton>
          <Track.Thumb>
            <Thumb x:Name="TheThumb" Margin="0,4" MinWidth="32" Template="{StaticResource ScrollThumbTemplate}"/>
          </Track.Thumb>
          <Track.IncreaseRepeatButton>
            <RepeatButton Style="{StaticResource ScrollPage}" Command="ScrollBar.PageRightCommand"/>
          </Track.IncreaseRepeatButton>
        </Track>
      </Grid>
      <ControlTemplate.Triggers>
        <Trigger Property="IsMouseOver" Value="True">
          <Setter TargetName="TheThumb" Property="Margin" Value="0,1"/>
          <Setter TargetName="Rail" Property="Margin" Value="0,2"/>
          <Setter TargetName="Rail" Property="Opacity" Value="0.6"/>
        </Trigger>
        <Trigger Property="IsEnabled" Value="False">
          <Setter Property="Opacity" Value="0.3"/>
        </Trigger>
      </ControlTemplate.Triggers>
    </ControlTemplate>

    <Style TargetType="ScrollBar">
      <Setter Property="Width" Value="14"/>
      <Setter Property="MinWidth" Value="14"/>
      <Setter Property="Background" Value="Transparent"/>
      <Setter Property="Template" Value="{StaticResource ScrollVertical}"/>
      <Style.Triggers>
        <Trigger Property="Orientation" Value="Horizontal">
          <Setter Property="Width" Value="Auto"/>
          <Setter Property="MinWidth" Value="0"/>
          <Setter Property="Height" Value="14"/>
          <Setter Property="MinHeight" Value="14"/>
          <Setter Property="Template" Value="{StaticResource ScrollHorizontal}"/>
        </Trigger>
      </Style.Triggers>
    </Style>
  </Window.Resources>

  <Grid>
    <Grid.RowDefinitions>
      <RowDefinition Height="Auto"/>
      <RowDefinition Height="*"/>
    </Grid.RowDefinitions>

    <!-- title bar: the name on the left; search, notifications, who is running it, the details switch and the menu on the right -->
    <Border Grid.Row="0" Background="{DynamicResource Panel}" BorderBrush="{DynamicResource Grad}" BorderThickness="0,0,0,3" Padding="24,12,20,10">
      <StackPanel>
        <Grid>
          <Grid.ColumnDefinitions>
            <ColumnDefinition Width="*"/>
            <ColumnDefinition Width="Auto"/>
          </Grid.ColumnDefinitions>
          <StackPanel Grid.Column="0" VerticalAlignment="Center" Margin="0,0,14,0">
            <TextBlock x:Name="TitleText" FontSize="27" FontWeight="Bold" Foreground="{DynamicResource Grad}" TextTrimming="CharacterEllipsis"/>
            <TextBlock x:Name="SubText" FontSize="13" Foreground="{DynamicResource Dim}" Margin="0,2,0,0" TextTrimming="CharacterEllipsis"/>
          </StackPanel>
          <StackPanel Grid.Column="1" Orientation="Horizontal" VerticalAlignment="Center">
            <Border x:Name="SearchPill" Width="40" Height="40" CornerRadius="14" Background="{DynamicResource Card}" BorderThickness="1" BorderBrush="Transparent" Margin="0,0,10,0" ClipToBounds="True">
              <DockPanel>
                <Button x:Name="SearchBtn" DockPanel.Dock="Left" Style="{StaticResource SegBtn}" Width="38" Height="38" ToolTip="Search every tool  (/ or Ctrl+F)"/>
                <Button x:Name="SearchCloseBtn" DockPanel.Dock="Right" Style="{StaticResource SegBtn}" Width="30" Height="30" Margin="0,0,4,0" Visibility="Collapsed" ToolTip="Close the search (Esc)"/>
                <TextBox x:Name="SearchText" Style="{StaticResource PillBox}" Visibility="Collapsed" VerticalAlignment="Center" Margin="0,0,6,0" FontSize="14" ToolTip="Type to search every tool.  Enter or Down = go to the results.  Esc = close."/>
              </DockPanel>
            </Border>
            <Button x:Name="NotifBtn" Style="{StaticResource SegBtn}" Background="{DynamicResource Card}" Width="40" Height="40" Margin="0,0,10,0" ToolTip="Notifications (N)">
              <Grid Width="24" Height="24">
                <ContentControl x:Name="NotifIconHost" HorizontalAlignment="Center" VerticalAlignment="Center" IsHitTestVisible="False"/>
                <Ellipse x:Name="NotifDot" Width="10" Height="10" Fill="{DynamicResource Accent}" Stroke="{DynamicResource Card}" StrokeThickness="2" HorizontalAlignment="Right" VerticalAlignment="Top" Visibility="Collapsed" IsHitTestVisible="False"/>
              </Grid>
            </Button>
            <Border x:Name="AdminBadge" CornerRadius="14" Height="40" Width="40" Padding="0" Background="{DynamicResource Card}" VerticalAlignment="Center" Margin="0,0,10,0">
              <TextBlock x:Name="AdminText" FontSize="12.5" FontWeight="SemiBold" VerticalAlignment="Center" HorizontalAlignment="Center"/>
            </Border>
            <Border CornerRadius="14" Height="40" Padding="12,0,5,0" BorderThickness="1" BorderBrush="{DynamicResource CardHover}" VerticalAlignment="Center" Margin="0,0,10,0">
              <StackPanel Orientation="Horizontal" VerticalAlignment="Center">
                <TextBlock x:Name="TitleInfoState" VerticalAlignment="Center" Margin="0,0,10,0" FontSize="12" FontWeight="SemiBold" Foreground="{DynamicResource Dim}"/>
                <Button x:Name="InfoModeBtn" Style="{StaticResource SegBtn}" Background="Transparent" Padding="0" Width="198" HorizontalAlignment="Left" Margin="0" ToolTip="PC details under the title">
                  <Grid x:Name="TitleInfoBox" Width="198" Height="30">
                    <Border CornerRadius="10" Background="{DynamicResource Card}"/>
                    <Border CornerRadius="8" Background="{DynamicResource Grad}" HorizontalAlignment="Left" Margin="3" Width="64">
                      <Border.RenderTransform><TranslateTransform x:Name="TitleInfoThumbT" X="0"/></Border.RenderTransform>
                    </Border>
                    <UniformGrid Columns="3" Margin="3" IsHitTestVisible="False">
                      <TextBlock x:Name="TitleInfoL0" Text="Compact" HorizontalAlignment="Center" VerticalAlignment="Center" FontSize="11.5"/>
                      <TextBlock x:Name="TitleInfoL1" Text="Full" HorizontalAlignment="Center" VerticalAlignment="Center" FontSize="11.5"/>
                      <TextBlock x:Name="TitleInfoL2" Text="Hidden" HorizontalAlignment="Center" VerticalAlignment="Center" FontSize="11.5"/>
                    </UniformGrid>
                  </Grid>
                </Button>
              </StackPanel>
            </Border>
            <Button x:Name="MenuBtn" Style="{StaticResource NavBtn}" Padding="13,0" Height="40" Margin="0" ToolTip="Menu (M)">
              <Grid Width="20" Height="16">
                <Border x:Name="MenuBar1" Height="2.4" VerticalAlignment="Top" CornerRadius="1.2" Background="{DynamicResource Text}" RenderTransformOrigin="0.5,0.5">
                  <Border.RenderTransform><TransformGroup><RotateTransform x:Name="MenuR1"/><TranslateTransform x:Name="MenuT1"/></TransformGroup></Border.RenderTransform>
                </Border>
                <Border x:Name="MenuBar2" Height="2.4" Width="13" HorizontalAlignment="Right" VerticalAlignment="Center" CornerRadius="1.2" Background="{DynamicResource Accent}" RenderTransformOrigin="0.5,0.5">
                  <Border.RenderTransform><ScaleTransform x:Name="MenuS2"/></Border.RenderTransform>
                </Border>
                <Border x:Name="MenuBar3" Height="2.4" VerticalAlignment="Bottom" CornerRadius="1.2" Background="{DynamicResource Text}" RenderTransformOrigin="0.5,0.5">
                  <Border.RenderTransform><TransformGroup><RotateTransform x:Name="MenuR3"/><TranslateTransform x:Name="MenuT3"/></TransformGroup></Border.RenderTransform>
                </Border>
              </Grid>
            </Button>
            <Popup x:Name="MainMenuPopup" PlacementTarget="{Binding ElementName=MenuBtn}" Placement="Bottom" HorizontalOffset="-276"
                   StaysOpen="False" AllowsTransparency="True">
              <Border x:Name="MenuPanel" Width="320" Margin="0,6,10,10" Padding="10" CornerRadius="12" Background="{DynamicResource Panel}"
                      BorderBrush="{DynamicResource Border}" BorderThickness="1">
                <Border.RenderTransform><TranslateTransform x:Name="MenuPanelT"/></Border.RenderTransform>
                <ScrollViewer Background="Transparent" PanningMode="VerticalOnly" MaxHeight="620" VerticalScrollBarVisibility="Auto">
                  <StackPanel>
                    <UniformGrid Columns="6" Margin="0,0,0,4">
                      <Button x:Name="MenuAlertsSwitch" Style="{StaticResource SegBtn}" Background="{DynamicResource Card}" Height="46" Margin="2" ToolTip="Alerts"/>
                      <Button x:Name="MenuLayoutSwitch" Style="{StaticResource SegBtn}" Background="{DynamicResource Card}" Height="46" Margin="2" ToolTip="Layout"/>
                      <Button x:Name="MenuClearBtn" Style="{StaticResource SegBtn}" Background="{DynamicResource Card}" Height="46" Margin="2" ToolTip="Clear the activity log"/>
                      <Button x:Name="MenuTextBtn" Style="{StaticResource SegBtn}" Background="{DynamicResource Card}" Height="46" Margin="2" ToolTip="Switch to the text menu"/>
                      <Button x:Name="MenuReloadBtn" Style="{StaticResource SegBtn}" Background="{DynamicResource Card}" Height="46" Margin="2" ToolTip="Reload the tool lists"/>
                      <Button x:Name="MenuLogsBtn" Style="{StaticResource SegBtn}" Background="{DynamicResource Card}" Height="46" Margin="2" ToolTip="Open the log folder"/>
                    </UniformGrid>
                    <UniformGrid Columns="6" Margin="0,0,0,4">
                      <Button x:Name="MenuNotifBtn" Style="{StaticResource SegBtn}" Background="{DynamicResource Card}" Height="46" Margin="2" ToolTip="Notifications (N)"/>
                      <Button x:Name="MenuSysBtn" Style="{StaticResource SegBtn}" Background="{DynamicResource Card}" Height="46" Margin="2" ToolTip="System information (I)"/>
                      <Button x:Name="MenuDiskBtn" Style="{StaticResource SegBtn}" Background="{DynamicResource Card}" Height="46" Margin="2" ToolTip="Disk health (D)"/>
                      <Button x:Name="MenuLicenseBtn" Style="{StaticResource SegBtn}" Background="{DynamicResource Card}" Height="46" Margin="2" ToolTip="Licence"/>
                      <Button x:Name="MenuAboutBtn" Style="{StaticResource SegBtn}" Background="{DynamicResource Card}" Height="46" Margin="2" ToolTip="About Blue's Setup"/>
                    </UniformGrid>

                    <TextBlock Text="PC DETAILS UNDER THE TITLE" FontSize="11" FontWeight="SemiBold" Foreground="{DynamicResource Dim}" Margin="4,10,0,6"/>
                    <Button x:Name="MenuInfoSwitch" Style="{StaticResource SegBtn}" Background="Transparent" Padding="0" Width="290" HorizontalAlignment="Left" Margin="0,0,0,4" ToolTip="PC details under the title">
                      <Grid x:Name="MenuInfoBox" Width="290" Height="34">
                        <Border CornerRadius="10" Background="{DynamicResource Card}"/>
                        <Border CornerRadius="8" Background="{DynamicResource Grad}" HorizontalAlignment="Left" Margin="3" Width="94">
                          <Border.RenderTransform><TranslateTransform x:Name="MenuInfoThumbT" X="0"/></Border.RenderTransform>
                        </Border>
                        <UniformGrid Columns="3" Margin="3" IsHitTestVisible="False">
                          <TextBlock x:Name="MenuInfoL0" Text="Compact" HorizontalAlignment="Center" VerticalAlignment="Center" FontSize="12.5"/>
                          <TextBlock x:Name="MenuInfoL1" Text="Full" HorizontalAlignment="Center" VerticalAlignment="Center" FontSize="12.5"/>
                          <TextBlock x:Name="MenuInfoL2" Text="Hidden" HorizontalAlignment="Center" VerticalAlignment="Center" FontSize="12.5"/>
                        </UniformGrid>
                      </Grid>
                    </Button>
                    <TextBlock Text="LIVE ACTIVITY PANEL" FontSize="11" FontWeight="SemiBold" Foreground="{DynamicResource Dim}" Margin="4,10,0,6"/>
                    <StackPanel Orientation="Horizontal" Margin="4,0,0,4" ToolTip="Drag the edge of the panel to make it bigger or smaller.">
                      <Grid x:Name="DpadAct" Width="108" Height="78">
                        <Grid.RowDefinitions><RowDefinition Height="*"/><RowDefinition Height="*"/><RowDefinition Height="*"/></Grid.RowDefinitions>
                        <Grid.ColumnDefinitions><ColumnDefinition Width="*"/><ColumnDefinition Width="*"/><ColumnDefinition Width="*"/></Grid.ColumnDefinitions>
                        <Button x:Name="MenuActLeft" Grid.Row="1" Grid.Column="0" Style="{StaticResource SegBtn}" Background="{DynamicResource Card}" Margin="1" ToolTip="Activity panel on the left"/>
                        <Button x:Name="MenuActHidden" Grid.Row="1" Grid.Column="1" Style="{StaticResource SegBtn}" Background="{DynamicResource Card}" Margin="1" ToolTip="Hide the activity panel"/>
                        <Button x:Name="MenuActRight" Grid.Row="1" Grid.Column="2" Style="{StaticResource SegBtn}" Background="{DynamicResource Card}" Margin="1" ToolTip="Activity panel on the right"/>
                        <Button x:Name="MenuActBottom" Grid.Row="2" Grid.Column="1" Style="{StaticResource SegBtn}" Background="{DynamicResource Card}" Margin="1" ToolTip="Activity panel at the bottom"/>
                      </Grid>
                      <TextBlock x:Name="DpadLabel" VerticalAlignment="Center" Margin="16,0,0,0" Width="150" FontSize="12.5" TextWrapping="Wrap" Foreground="{DynamicResource Text}"/>
                    </StackPanel>

                    <TextBlock Text="THEME" FontSize="11" FontWeight="SemiBold" Foreground="{DynamicResource Dim}" Margin="4,12,0,6"/>
                    <Button x:Name="MenuThemeBtn" Style="{StaticResource NavBtn}" HorizontalContentAlignment="Left" Padding="12,8" Margin="0,0,0,4" Content="Theme"/>
                    <ScrollViewer Background="Transparent" PanningMode="VerticalOnly" x:Name="ThemeScroll" MaxHeight="260" VerticalScrollBarVisibility="Auto" Visibility="Collapsed">
                      <StackPanel x:Name="ThemeList"/>
                    </ScrollViewer>
                  </StackPanel>
                </ScrollViewer>
              </Border>
            </Popup>
            <Popup x:Name="DetailPopup" Placement="Bottom" StaysOpen="False" AllowsTransparency="True">
              <Border Margin="0,6,10,10" Padding="14,10" CornerRadius="12" MaxWidth="560" Background="{DynamicResource Panel}"
                      BorderBrush="{DynamicResource Border}" BorderThickness="1">
                <StackPanel x:Name="DetailStack"/>
              </Border>
            </Popup>
          </StackPanel>
        </Grid>
        <DockPanel x:Name="InfoRow" Margin="0,8,0,0">
          <WrapPanel x:Name="InfoPanel"/>
        </DockPanel>
      </StackPanel>
    </Border>

    <!-- body: sidebar | (activity on the left) | page | (activity on the right) | (activity at the bottom) -->
    <Grid Grid.Row="1" x:Name="BodyGrid">
      <Grid.ColumnDefinitions>
        <ColumnDefinition Width="250"/>
        <ColumnDefinition Width="0"/>
        <ColumnDefinition Width="0"/>
        <ColumnDefinition Width="*" MinWidth="380"/>
        <ColumnDefinition Width="6"/>
        <ColumnDefinition Width="470"/>
      </Grid.ColumnDefinitions>
      <Grid.RowDefinitions>
        <RowDefinition Height="*"/>
        <RowDefinition Height="0"/>
        <RowDefinition Height="0"/>
      </Grid.RowDefinitions>

      <Border Grid.Column="0" Grid.Row="0" Background="{DynamicResource Panel}">
        <ScrollViewer Background="Transparent" PanningMode="VerticalOnly" VerticalScrollBarVisibility="Auto">
          <StackPanel x:Name="Sidebar" Margin="16,16,16,12" KeyboardNavigation.TabNavigation="Once" KeyboardNavigation.DirectionalNavigation="Cycle"/>
        </ScrollViewer>
      </Border>

      <Grid Grid.Column="3" Grid.Row="0" Margin="22,14,8,6">
        <Grid.RowDefinitions>
          <RowDefinition Height="Auto"/>
          <RowDefinition Height="*"/>
        </Grid.RowDefinitions>
        <DockPanel Grid.Row="0">
          <Button x:Name="BackBtn" DockPanel.Dock="Left" Style="{StaticResource NavBtn}" Padding="12,6" Margin="0,0,14,0" Visibility="Collapsed"/>
          <TextBlock x:Name="PageTitle" FontSize="22" FontWeight="SemiBold" Foreground="{DynamicResource Text}" VerticalAlignment="Center"/>
        </DockPanel>
        <ScrollViewer Background="Transparent" PanningMode="VerticalOnly" Grid.Row="1" VerticalScrollBarVisibility="Auto">
          <StackPanel x:Name="Page" Margin="0,8,12,10"/>
        </ScrollViewer>
        <StackPanel x:Name="ToastHost" Grid.Row="0" Grid.RowSpan="2" HorizontalAlignment="Right" VerticalAlignment="Bottom" Margin="0,0,24,14" MaxWidth="420" IsHitTestVisible="False"/>
      </Grid>

      <GridSplitter x:Name="SplitLeft" Grid.Column="2" Grid.Row="0" Width="6" HorizontalAlignment="Stretch" ResizeBehavior="PreviousAndNext"
                    Background="{DynamicResource CardHover}" Visibility="Collapsed"/>
      <GridSplitter x:Name="SplitRight" Grid.Column="4" Grid.Row="0" Grid.RowSpan="3" Width="6" HorizontalAlignment="Stretch" ResizeBehavior="PreviousAndNext"
                    Background="{DynamicResource CardHover}"/>
      <GridSplitter x:Name="SplitBottom" Grid.Column="0" Grid.ColumnSpan="6" Grid.Row="1" Height="6" HorizontalAlignment="Stretch" VerticalAlignment="Stretch"
                    ResizeDirection="Rows" ResizeBehavior="PreviousAndNext" Background="{DynamicResource CardHover}" Visibility="Collapsed"/>

      <!-- Live activity: a PowerShell-style log. Its place is changed from the menu. -->
      <Border x:Name="ActivityPanel" Grid.Column="5" Grid.Row="0" Grid.RowSpan="3" Background="{DynamicResource Panel}" Padding="16,12,14,10" KeyboardNavigation.TabNavigation="Once">
        <DockPanel>
          <DockPanel DockPanel.Dock="Top" Margin="0,0,0,8">
            <Button x:Name="LogClearBtn" DockPanel.Dock="Right" Style="{StaticResource NavBtn}" Padding="10,2" FontSize="11" Content="Clear"/>
            <Button x:Name="ActivityMoveBtn" DockPanel.Dock="Right" Style="{StaticResource NavBtn}" Padding="10,2" FontSize="11" Margin="0,0,6,0" Content="Move" ToolTip="Right / bottom / left"/>
            <ProgressBar x:Name="BusyBar" DockPanel.Dock="Right" Width="60" Height="5" Margin="0,0,10,0" IsIndeterminate="True" Visibility="Hidden"
                         Foreground="{DynamicResource Accent}" Background="{DynamicResource Card}" BorderThickness="0"/>
            <TextBlock x:Name="ActivityLabel" Text="LIVE ACTIVITY" FontSize="11" FontWeight="SemiBold" Foreground="{DynamicResource Dim}" VerticalAlignment="Center"/>
          </DockPanel>
          <TextBlock x:Name="LiveLine" DockPanel.Dock="Bottom" Visibility="Collapsed" Margin="0,8,0,0" FontFamily="Consolas" FontSize="12"
                     FontWeight="SemiBold" Foreground="{DynamicResource Accent}" TextTrimming="CharacterEllipsis" ToolTip="Live progress of the running tool"/>
          <RichTextBox x:Name="LogBox" ScrollViewer.PanningMode="VerticalOnly" IsReadOnly="True" Background="Transparent" BorderThickness="0" Padding="0"
                       FontFamily="Consolas" FontSize="12" Foreground="{DynamicResource Text}" IsDocumentEnabled="False"
                       VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Disabled">
            <RichTextBox.Resources>
              <Style TargetType="Paragraph"><Setter Property="Margin" Value="0"/></Style>
            </RichTextBox.Resources>
            <FlowDocument PagePadding="0"/>
          </RichTextBox>
        </DockPanel>
      </Border>
    </Grid>
  </Grid>
</Window>
'@

function script:Show-GuiMenu {
    # Builds and shows the window. Returns $true when it was shown (and closed), $false when it could not be built.
    $shown = $false
    $script:GuiJobs        = New-Object System.Collections.ArrayList
    $script:GuiStack       = New-Object Collections.Generic.Stack[string]
    $script:GuiNav         = @{}
    $script:GuiThemeItems  = @{}
    $script:GuiWorker      = ''
    $script:GuiWarm        = $null
    $script:GuiSerial      = ''
    $script:GuiAllText     = ''
    $script:GuiSysMap      = [ordered]@{}
    $script:GuiSysPending  = $false
    $script:GuiHome        = $false
    $script:GuiLiveDue     = (Get-Date).AddSeconds(1)
    $script:GuiLive        = @{}
    $script:GuiLiveLast    = @{}
    $script:GuiHist        = @{}
    $script:GuiHistMax     = @{}
    $script:GuiLiveTick    = 0
    $script:GuiHomeSig     = $null
    $script:GuiMon         = $null
    $script:GuiMonTried    = $null
    $script:GuiHealthAt    = $null
    $script:GuiNumBuf      = ''
    $script:GuiNumDue      = $null
    $script:GuiRingOn      = $false
    $script:GuiRetry       = [ordered]@{}                    # tool key -> what to run again (failed items)
    $script:GuiChecklistOn = $false
    $script:GuiAppsOn = $false
    $script:GuiLapOn = $false
    $script:GuiCheckDirty  = $false
    $script:GuiAlertPending = $false
    $script:GuiTilePopup   = $null
    $script:GuiAppsOn      = $false
    $script:GuiLapOn      = $false
    $script:GuiAppsDirty   = $false
    $script:GuiAppPins     = [ordered]@{}                    # winget id -> name (the pinned apps)
    $script:GuiAppResults  = @()
    $script:GuiAppLocal    = @()
    $script:GuiAppSearching = $false
    $script:GuiAppStatus   = ''
    $script:GuiAppQuery    = ''
    $script:GuiAppList     = $null
    $script:GuiLapVerdict  = @{}                             # laptop test: key -> pass / fail / skip (marked by you)
    $script:GuiLapNote     = @{}                             # laptop test: key -> a note (for example which keys did not work)
    $script:GuiLapTried    = $false
    $script:GuiLapStep     = 0
    $script:GuiMenuClosedAt = $null
    $script:GuiLapView     = 'wizard'
    $script:GuiDispTried   = $false
    $script:GuiToneCache   = @{}
    $script:GuiAppTasks    = @{ List = $null; Fav = $null }
    $script:GuiAppFav      = @()                             # your favourites (my-apps.json)
    $script:GuiAppAuto     = @{}                             # favourites already pinned once (so unpinning one sticks)
    $script:GuiAppExtra    = New-Object System.Collections.ArrayList     # ids pinned by hand
    $script:GuiAppState    = @{}                             # id -> queued / installing / done / failed
    $script:GuiAppTiles    = @{}                             # id -> the tiles showing it
    $script:GuiAppProgress = ''
    $script:GuiAppSearchOpen = $false
    $script:GuiAppListTried = $false
    $script:GuiAppsBox     = $null
    $script:GuiCompact     = [bool](Get-Prop $script:Config 'Compact' $false)
    $script:GuiAlerts      = ([string](Get-Prop $script:Config 'Alerts' 'On') -ne 'Off')
    $script:GuiFocusMenu   = $false
    $script:GuiPingTask    = $null
    $script:GuiHistory     = New-Object System.Collections.ArrayList
    $script:GuiReloadPending = $false
    $script:GuiOptionIsGroup = $false
    $script:GuiLogChars    = 0
    $script:GuiNotes       = New-Object System.Collections.ArrayList
    $script:GuiNotesUnread = 0
    $script:GuiSearchOpen  = $false
    $script:GuiSearchReturn = $null
    $script:GuiSearchTimer = $null
    $script:GuiToastTimer  = $null
    $script:GuiAreaKey     = ''
    $script:GuiWarmDue     = $null
    $script:GuiBootStep    = 0
    $script:GuiBootDue     = [datetime]::MaxValue          # set when the window is on screen
    $script:GuiActivityPos = 'Right'
    $timer = $null
    try {
        Initialize-WpfAssemblies
        # the window's own process gets a little more priority than its helpers, so it stays responsive on slow PCs
        try { [System.Diagnostics.Process]::GetCurrentProcess().PriorityClass = [System.Diagnostics.ProcessPriorityClass]::AboveNormal } catch { }

        $script:GuiWindow = [Windows.Markup.XamlReader]::Load((New-Object System.Xml.XmlNodeReader ([xml]$script:GuiXaml)))
        $w = $script:GuiWindow

        # An error inside any button or refresh is written to the log and shown in Live activity - it never closes the window.
        $w.Dispatcher.Add_UnhandledException({
            param($sender, $e)
            try {
                Write-Log ('Window event error: ' + $e.Exception.ToString()) 'ERROR'
                Add-GuiLogLine 'Bad' ('Something went wrong in the window: ' + $e.Exception.Message + ' (details are in the log)')
            } catch { }
            $e.Handled = $true
        })

        # fit the window to this screen's usable area (above the taskbar) and centre it (it is fitted again by itself whenever the screen changes)
        $w.WindowStartupLocation = 'Manual'
        Set-GuiWindowFit
        $w.Title = [string]$script:Config.Title
        Set-GuiIconText ($w.FindName('TitleText')) ([string]$script:Config.Title) 'cog' 30 '#3B82F6'
        Set-GuiIconText ($w.FindName('SubText')) ('{0}   |   {1} tools   |   F1 = keyboard help' -f (Get-OsLabel), $script:Catalog.Count) 'windows' 14 'Dim'

        $back = $w.FindName('BackBtn')
        $back.Content = (New-GuiIconBlock 'Back' 'back' 16 'Group')
        $back.Add_Click({ Invoke-GuiBack })

        $adminText = $w.FindName('AdminText')
        if (Test-IsAdmin) { Set-GuiIconOnly $adminText 'shield' 20 'Good'; $adminText.SetResourceReference([Windows.Controls.TextBlock]::ForegroundProperty, 'Good'); $adminText.ToolTip = 'Administrator - running with full rights' }
        else { Set-GuiIconOnly $adminText 'user' 20 'Warn'; $adminText.SetResourceReference([Windows.Controls.TextBlock]::ForegroundProperty, 'Warn'); $adminText.ToolTip = 'Not running as administrator - some tools need it' }
        Set-GuiIconOnly ($w.FindName('TitleInfoState')) 'info' 18 'Group'
        $w.FindName('TitleInfoState').ToolTip = 'PC details under the title'

        # ---- title bar icons: search, notifications ----
        Set-GuiButtonIcon ($w.FindName('SearchBtn')) 'search' '#38BDF8' 20
        Set-GuiButtonIcon ($w.FindName('SearchCloseBtn')) 'close' 'Dim' 16
        $notifShape = New-GuiIconShape 'notif' 20 '#A78BFA'
        if ($notifShape) { $notifShape.Margin = New-Object Windows.Thickness 0; $w.FindName('NotifIconHost').Content = $notifShape }
        $w.FindName('SearchBtn').ToolTip = 'Search all tools  ( / or Ctrl+F )'
        $w.FindName('SearchCloseBtn').ToolTip = 'Close search (Esc)'
        $w.FindName('SearchBtn').Add_Click({ Set-GuiSearchOpen $true })
        $w.FindName('SearchCloseBtn').Add_Click({ Set-GuiSearchOpen $false })
        $w.FindName('NotifBtn').Add_Click({ Show-GuiNotifications })
        $w.FindName('SearchText').Add_TextChanged({ if ($script:GuiSearchOpen) { Start-GuiSearchDelay } })
        $w.FindName('SearchText').Add_KeyDown({
            param($sender, $e)
            $k = [string]$e.Key
            if ($k -eq 'Escape') { Set-GuiSearchOpen $false; $e.Handled = $true }
            elseif ($k -eq 'Return' -or $k -eq 'Down') {
                if ($script:GuiSearchTimer) { $script:GuiSearchTimer.Stop() }
                Update-GuiSearch
                Set-GuiPageFocus
                $e.Handled = $true
            }
        })
        $w.Add_SizeChanged({ try { Update-GuiLayoutForSize } catch { } })
        Update-GuiNoticeDot

        # ---- the 3-line menu ----
        $w.FindName('MenuBtn').Add_Click({
            $pop = $script:GuiWindow.FindName('MainMenuPopup')
            if ($pop.IsOpen) { $pop.IsOpen = $false; return }
            if ($script:GuiMenuClosedAt -and ((Get-Date) - $script:GuiMenuClosedAt).TotalMilliseconds -lt 300) { return }       # the click that closed it must not reopen it
            $pop.IsOpen = $true
        })
        $w.FindName('MenuBtn').Add_MouseEnter({ Set-GuiMenuHover $true })
        $w.FindName('MenuBtn').Add_MouseLeave({ Set-GuiMenuHover $false })
        $w.FindName('MainMenuPopup').Add_Opened({ Set-GuiMenuIcon $true; Set-GuiMenuOpened })
        $w.FindName('MainMenuPopup').Add_Closed({ $script:GuiMenuClosedAt = Get-Date; Set-GuiMenuIcon $false })
        $iconOnly = @{ MenuTextBtn = 'console'; MenuReloadBtn = 'refresh'; MenuLogsBtn = 'folderopen'; MenuClearBtn = 'clearlog'; MenuNotifBtn = 'notif'; MenuSysBtn = 'sysinfo'; MenuDiskBtn = 'disk'; MenuLicenseBtn = 'license'; MenuAboutBtn = 'about' }
        $menuColours = @{ MenuTextBtn = '#38BDF8'; MenuReloadBtn = '#22C55E'; MenuLogsBtn = '#F59E0B'; MenuClearBtn = '#F43F5E'; MenuNotifBtn = '#A78BFA'; MenuSysBtn = '#06B6D4'; MenuDiskBtn = '#10B981'; MenuLicenseBtn = '#EAB308'; MenuAboutBtn = '#3B82F6' }
        foreach ($mb in @($iconOnly.Keys)) {
            $mbx = $w.FindName($mb)
            $sh = New-GuiIconShape ([string]$iconOnly[$mb]) 20 ([string]$menuColours[$mb])
            if ($mbx -and $sh) { $sh.Margin = New-Object Windows.Thickness 0; $mbx.Content = $sh; $mbx.HorizontalContentAlignment = 'Center' }
        }
        $w.FindName('MenuTextBtn').Add_Click({
            $script:GuiWindow.FindName('MainMenuPopup').IsOpen = $false
            $script:GuiSwitchToConsole = $true
            $script:GuiWindow.Close()
        })
        $w.FindName('MenuReloadBtn').Add_Click({
            $script:GuiWindow.FindName('MainMenuPopup').IsOpen = $false
            Start-GuiReload
        })
        $w.FindName('MenuLogsBtn').Add_Click({
            $script:GuiWindow.FindName('MainMenuPopup').IsOpen = $false
            try { Start-Process -FilePath 'explorer.exe' -ArgumentList ('"{0}"' -f (Join-Path $script:AppFolder 'logs')) } catch { Add-GuiLogLine 'Warn' 'The log folder could not be opened.' }
        })
        foreach ($mp in @(@('MenuNotifBtn', 'Notifications  (N)', 'N'), @('MenuSysBtn', 'System information  (I)', 'I'), @('MenuDiskBtn', 'Disk health  (D)', 'D'), @('MenuLicenseBtn', 'Licence', 'L'), @('MenuAboutBtn', 'About', 'A'))) {
            $mbn = $w.FindName([string]$mp[0])
            if (-not $mbn) { continue }
            $mbn.ToolTip = [string]$mp[1]
            $mbn.Tag = [string]$mp[0]
            $mbn.Add_Click({
                param($sender, $e)
                $script:GuiWindow.FindName('MainMenuPopup').IsOpen = $false
                switch ([string]$sender.Tag) {
                    'MenuNotifBtn'   { Show-GuiNotifications }
                    'MenuSysBtn'     { Show-GuiSystemInfo }
                    'MenuDiskBtn'    { Show-GuiDiskHealth }
                    'MenuLicenseBtn' { Show-GuiLicense }
                    'MenuAboutBtn'   { Show-GuiAbout }
                }
            })
        }
        foreach ($pair in @(@('InfoModeBtn', 'TitleInfoBox'), @('MenuInfoSwitch', 'MenuInfoBox'))) {      # a tap anywhere on the control picks the third that was tapped
            $swBtn = $w.FindName([string]$pair[0])
            $swBtn.Tag = [string]$pair[1]
            $swBtn.Add_Click({
                param($sender, $e)
                $order = @('Compact', 'Full', 'Hidden')
                $box = $script:GuiWindow.FindName([string]$sender.Tag)
                $next = $null
                try {
                    $pt = [Windows.Input.Mouse]::GetPosition($box)                  # a click on the switch itself picks that third
                    $bw = [double]$box.ActualWidth
                    if ($bw -lt 30) { $bw = [double]$box.Width }
                    if ($pt.X -ge 0 -and $pt.Y -ge 0 -and $pt.X -le $bw -and $pt.Y -le [double]$box.Height) {
                        $next = $order[[Math]::Min(2, [int][Math]::Floor($pt.X / ($bw / 3)))]
                    }
                } catch { }
                if (-not $next) { $next = $order[([array]::IndexOf($order, $script:GuiInfoMode) + 1) % 3] }   # anywhere else (or the keyboard): next one
                Set-GuiInfoMode $next
            })
        }
        foreach ($position in 'Right', 'Left', 'Bottom', 'Hidden') {
            $positionButton = $w.FindName('MenuAct' + $position)
            $positionButton.Tag = $position
            $positionButton.Add_Click({ param($sender, $e) Set-GuiActivityPosition ([string]$sender.Tag) })
        }
        $clearLog = {
            $script:GuiWindow.FindName('LogBox').Document.Blocks.Clear()
            $script:GuiLogChars = 0
        }
        $w.FindName('MenuClearBtn').Add_Click($clearLog)
        $w.FindName('MenuLayoutSwitch').Add_Click({ Set-GuiCompact (-not $script:GuiCompact) })
        $w.FindName('MenuAlertsSwitch').Add_Click({ $script:GuiAlerts = (-not $script:GuiAlerts); Set-GuiAlertsSwitch $script:GuiAlerts })
        Set-GuiLayoutSwitch ([bool]$script:GuiCompact) $false
        Set-GuiAlertsSwitch $script:GuiAlerts $false
        try { $w.TaskbarItemInfo = New-Object Windows.Shell.TaskbarItemInfo } catch { }
        $w.Add_Activated({ if ($script:GuiAlertPending) { $script:GuiAlertPending = $false; try { $script:GuiWindow.TaskbarItemInfo.ProgressState = 'None' } catch { } } })
        $w.FindName('LogClearBtn').Add_Click($clearLog)
        $w.FindName('ActivityMoveBtn').Add_Click({                           # Right -> Bottom -> Left -> Right
            $next = 'Bottom'
            if ($script:GuiActivityPos -eq 'Bottom') { $next = 'Left' } elseif ($script:GuiActivityPos -eq 'Left') { $next = 'Right' }
            Set-GuiActivityPosition $next
        })
        $w.FindName('MenuThemeBtn').Add_Click({
            $scroll = $script:GuiWindow.FindName('ThemeScroll')
            if ([string]$scroll.Visibility -eq 'Visible') { $scroll.Visibility = 'Collapsed' } else { $scroll.Visibility = 'Visible' }
        })

        Build-GuiThemeList
        Set-GuiTheme (Resolve-ThemeName ([string]$script:Config.Theme))
        Build-GuiSidebar
        if ([string](Get-Prop $script:Config 'StartPage' 'Home') -eq 'Menu') { Show-GuiPage $script:GuiRoot } else { Show-GuiHome }
        Set-GuiActivityPosition ([string](Get-Prop $script:Config 'ActivityPosition' 'Right'))
        Set-GuiInfoMode ([string](Get-Prop $script:Config 'InfoBar' 'Compact'))
        Show-GuiInfoNote 'Reading this PC''s details...'

        # (The helper script, this PC's details and the waiting helper are prepared AFTER the window is on screen - see Invoke-GuiBootStep.)
        Add-GuiLogLine 'Info' ('Ready - {0} tools loaded (lists: {1}).' -f $script:Catalog.Count, $script:CatalogState)
        if ($script:CatalogProblems) { foreach ($problem in @($script:CatalogProblems)) { Add-GuiLogLine 'Warn' $problem } }

        # refreshes the activity log, the system information and reloads every 200 ms
        $timer = New-Object Windows.Threading.DispatcherTimer
        $timer.Interval = [TimeSpan]::FromMilliseconds(250)
        $timer.Add_Tick({ Update-GuiActivity })
        $timer.Start()

        # keyboard: numbers start the cards, Tab / arrows / Enter / Space / F6 / Esc ... (see Invoke-GuiKeyDown); the focus ring shows only while keys are used
        $w.Add_PreviewKeyDown({
            param($sender, $e)
            try {
                Set-GuiRing $true
                if (Invoke-GuiKeyDown $e.Key) { $e.Handled = $true }
            } catch { Write-Log ('Key: ' + $_.Exception.Message) 'WARN' }
        })
        $w.Add_PreviewMouseDown({ Set-GuiRing $false })

        $w.Add_Closing({
            param($sender, $e)
            $running = 0
            for ($i = 0; $i -lt $script:GuiJobs.Count; $i++) { if (-not $script:GuiJobs[$i].Silent) { $running++ } }
            if ($running -gt 0) {
                $answer = [Windows.MessageBox]::Show('Something is still running. Close anyway?', [string]$script:Config.Title, 'YesNo', 'Question')
                if ($answer -ne 'Yes') { $e.Cancel = $true; $script:GuiSwitchToConsole = $false }
            }
        })

        # once the window is on screen: hide the console behind it, and start the AutoRun item if there is one
        $script:GuiFirstRender = $true
        $w.Add_ContentRendered({
            if (-not $script:GuiFirstRender) { return }
            $script:GuiFirstRender = $false
            $script:GuiBootDue = (Get-Date).AddMilliseconds(900)                 # start the background preparation shortly after the first paint
            try { Set-ConsoleVisible $false } catch { }
            try {
                $auto = [string]$env:BLUESETUP_RUN
                if (-not $auto) { $auto = [string]$script:Config.AutoRun }
                $auto = $auto.Trim().ToUpper()
                if ($auto -and $script:Catalog.Contains($auto) -and (Get-ToolType $script:Catalog[$auto]) -ne 'menu') { Start-GuiAction $auto }
            } catch { Add-GuiLogLine 'Warn' ('AutoRun: ' + $_.Exception.Message) }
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
        Stop-GuiWarmWorker
        Stop-GuiMonitor
    }
}
