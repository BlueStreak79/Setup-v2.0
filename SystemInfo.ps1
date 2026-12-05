#Requires -Version 5.1
<#
.SYNOPSIS
    System Information window for Windows 10 and Windows 11, with copy buttons.

.DESCRIPTION
    Shows model, serial number, BIOS, motherboard, CPU, memory, storage, graphics and Windows version.
      - "Copy" next to a line copies just that value
      - "Copy Serial" copies the BIOS serial number
      - "Copy All" copies everything as plain text
    Every lookup is wrapped on its own, so one failing Windows query shows "N/A" instead of breaking the window.

.EXAMPLE
    powershell -STA -File .\SystemInfo.ps1
#>
[CmdletBinding()]
param(
    # Used by the main menu window: write the information to this file as JSON and exit, without opening a window.
    [string]$JsonPath
)

# ============================================================================
# 1. COLLECT THE INFORMATION
# ============================================================================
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
    try {
        foreach ($d in @(Get-PhysicalDisk -ErrorAction Stop | Sort-Object DeviceId)) {
            $kind = Join-Text @([string]$d.BusType, ([string]$d.MediaType -replace 'Unspecified', ''))
            $lines += ('{0}  ({1})' -f (Get-OrNA $d.FriendlyName), (Join-Text @($kind, (Format-Size $d.Size)) ', '))
        }
    } catch { $lines = @() }

    if ($lines.Count -eq 0) {                       # fallback for PCs where Get-PhysicalDisk is unavailable
        foreach ($d in (Get-CimSafe Win32_DiskDrive)) {
            $lines += ('{0}  ({1})' -f (Get-OrNA $d.Model), (Format-Size $d.Size))
        }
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

# ----------------------------------------------------------------------------
# No-window mode: save the rows as JSON for the main menu window, then stop.
# ----------------------------------------------------------------------------
if ($JsonPath) {
    try {
        $json = ConvertTo-Json -InputObject @(Get-SystemRows) -Depth 3
        [IO.File]::WriteAllText($JsonPath, $json, (New-Object Text.UTF8Encoding($false)))
        exit 0
    } catch { exit 1 }
}

# WPF windows need a single-threaded apartment (STA). powershell.exe already is; this only matters in odd hosts.
if ([Threading.Thread]::CurrentThread.GetApartmentState() -ne 'STA' -and $PSCommandPath) {
    Start-Process -FilePath powershell.exe -WindowStyle Hidden `
        -ArgumentList ('-NoProfile -STA -ExecutionPolicy Bypass -File "{0}"' -f $PSCommandPath)
    return
}

Add-Type -AssemblyName PresentationFramework
Add-Type -AssemblyName PresentationCore
Add-Type -AssemblyName WindowsBase

# ============================================================================
# 2. CLIPBOARD HELPERS
# ============================================================================
function Set-ClipboardText {
    # The Windows clipboard is sometimes briefly locked by another app, so try a few times.
    param([string]$Text)
    for ($i = 0; $i -lt 5; $i++) {
        try { [Windows.Clipboard]::SetText($Text); return $true } catch { Start-Sleep -Milliseconds 120 }
    }
    try { Set-Clipboard -Value $Text; return $true } catch { return $false }
}

function Show-Copied {
    # Flips a button's label to "Copied!" for a moment.
    param($Button, [string]$Original)
    $Button.Content = 'Copied!'
    $timer = New-Object Windows.Threading.DispatcherTimer
    $timer.Interval = [TimeSpan]::FromMilliseconds(1500)
    $timer.Add_Tick({ param($s, $e) $s.Stop(); $Button.Content = $Original }.GetNewClosure())
    $timer.Start()
}

# ============================================================================
# 3. THE WINDOW
# ============================================================================
$xaml = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="System Information" Width="700" Height="660" MinWidth="540" MinHeight="420"
        WindowStartupLocation="CenterScreen" Background="#0F1020"
        FontFamily="Segoe UI" FontSize="14" UseLayoutRounding="True">
  <Window.Resources>
    <Style x:Key="Btn" TargetType="Button">
      <Setter Property="Foreground" Value="#F3F4F6"/>
      <Setter Property="Background" Value="#2A2F55"/>
      <Setter Property="BorderThickness" Value="0"/>
      <Setter Property="Padding" Value="16,8"/>
      <Setter Property="Margin" Value="8,0,0,0"/>
      <Setter Property="Cursor" Value="Hand"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="Button">
            <Border x:Name="Box" Background="{TemplateBinding Background}" CornerRadius="8" Padding="{TemplateBinding Padding}">
              <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center"/>
            </Border>
            <ControlTemplate.Triggers>
              <Trigger Property="IsMouseOver" Value="True">
                <Setter TargetName="Box" Property="Opacity" Value="0.82"/>
              </Trigger>
              <Trigger Property="IsEnabled" Value="False">
                <Setter TargetName="Box" Property="Opacity" Value="0.35"/>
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
      <RowDefinition Height="Auto"/>
    </Grid.RowDefinitions>

    <Border Grid.Row="0" Padding="24,18">
      <Border.Background>
        <LinearGradientBrush StartPoint="0,0" EndPoint="1,0">
          <GradientStop Color="#8B5CF6" Offset="0"/>
          <GradientStop Color="#22D3EE" Offset="1"/>
        </LinearGradientBrush>
      </Border.Background>
      <StackPanel>
        <TextBlock Text="System Information" FontSize="22" FontWeight="SemiBold" Foreground="White"/>
        <TextBlock x:Name="Subtitle" FontSize="13" Foreground="#F0F9FF" Margin="0,4,0,0"/>
      </StackPanel>
    </Border>

    <ScrollViewer Grid.Row="1" VerticalScrollBarVisibility="Auto">
      <StackPanel x:Name="Rows" Margin="20,16,20,8"/>
    </ScrollViewer>

    <Border Grid.Row="2" Background="#171A30" Padding="16,12">
      <DockPanel LastChildFill="False">
        <Button x:Name="BtnClose"  DockPanel.Dock="Right" Style="{StaticResource Btn}" Content="Close"/>
        <Button x:Name="BtnAll"    DockPanel.Dock="Right" Style="{StaticResource Btn}" Content="Copy All"/>
        <Button x:Name="BtnSerial" DockPanel.Dock="Right" Style="{StaticResource Btn}" Content="Copy Serial" Background="#7C3AED"/>
      </DockPanel>
    </Border>
  </Grid>
</Window>
'@

function New-Brush {
    param([string]$Hex)
    return (New-Object Windows.Media.BrushConverter).ConvertFromString($Hex)
}

function Add-InfoRow {
    # One rounded row: label on the left, selectable value in the middle, a small Copy button on the right.
    param([string]$Label, [string]$Value)

    $card = New-Object Windows.Controls.Border
    $card.Background   = New-Brush '#171A30'
    $card.CornerRadius = New-Object Windows.CornerRadius 8
    $card.Margin       = New-Object Windows.Thickness 0, 0, 0, 8
    $card.Padding      = New-Object Windows.Thickness 14, 10, 10, 10

    $dock = New-Object Windows.Controls.DockPanel

    $copy = New-Object Windows.Controls.Button
    $copy.Content           = 'Copy'
    $copy.Tag               = $Value
    $copy.Style             = $window.FindResource('Btn')
    $copy.Padding           = New-Object Windows.Thickness 10, 3, 10, 3
    $copy.FontSize          = 12
    $copy.VerticalAlignment = 'Top'
    [Windows.Controls.DockPanel]::SetDock($copy, 'Right')
    $copy.Add_Click({
        param($sender, $e)
        if (Set-ClipboardText ([string]$sender.Tag)) { Show-Copied $sender 'Copy' }
    })

    $name = New-Object Windows.Controls.TextBlock
    $name.Text              = $Label
    $name.Width             = 110
    $name.Foreground        = New-Brush '#9CA3AF'
    $name.VerticalAlignment = 'Top'
    $name.Margin            = New-Object Windows.Thickness 0, 3, 0, 0
    [Windows.Controls.DockPanel]::SetDock($name, 'Left')

    $text = New-Object Windows.Controls.TextBox
    $text.Text              = $Value
    $text.IsReadOnly        = $true
    $text.TextWrapping      = 'Wrap'
    $text.BorderThickness   = New-Object Windows.Thickness 0
    $text.Padding           = New-Object Windows.Thickness 0
    $text.Background        = [Windows.Media.Brushes]::Transparent
    $text.Foreground        = New-Brush '#F3F4F6'
    $text.VerticalAlignment = 'Center'

    [void]$dock.Children.Add($copy)
    [void]$dock.Children.Add($name)
    [void]$dock.Children.Add($text)
    $card.Child = $dock
    [void]$script:RowsPanel.Children.Add($card)
}

try {
    $window = [Windows.Markup.XamlReader]::Load((New-Object System.Xml.XmlNodeReader ([xml]$xaml)))
    $script:RowsPanel = $window.FindName('Rows')
    $btnSerial = $window.FindName('BtnSerial')
    $btnAll    = $window.FindName('BtnAll')
    $btnClose  = $window.FindName('BtnClose')

    $rows = Get-SystemRows
    foreach ($r in $rows) { Add-InfoRow -Label $r.Label -Value $r.Value }

    $script:Serial = ($rows | Where-Object { $_.Label -eq 'Serial number' } | Select-Object -First 1).Value
    $version       = ($rows | Where-Object { $_.Label -eq 'Windows' }       | Select-Object -First 1).Value
    $window.FindName('Subtitle').Text = ('{0}   |   {1}' -f $env:COMPUTERNAME, $version)

    $script:AllText = (($rows | ForEach-Object { '{0,-14}: {1}' -f $_.Label, ($_.Value -replace "`n", ', ') }) -join "`r`n")

    $btnSerial.IsEnabled = ($script:Serial -ne 'N/A')
    $btnSerial.Add_Click({ param($s, $e) if (Set-ClipboardText $script:Serial)  { Show-Copied $s 'Copy Serial' } })
    $btnAll.Add_Click({    param($s, $e) if (Set-ClipboardText $script:AllText) { Show-Copied $s 'Copy All' } })
    $btnClose.Add_Click({ $window.Close() })

    [void]$window.ShowDialog()
}
catch {
    [void][Windows.MessageBox]::Show(('Could not open the System Information window:' + [Environment]::NewLine + $_.Exception.Message),
                                     'System Information', 'OK', 'Error')
}
