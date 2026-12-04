<#
.SYNOPSIS
    The window version of Blue's Setup menu. Loaded by Run.ps1 - it is not run on its own.

.DESCRIPTION
    Left side : the one-click button, the categories (sub-menus) and quick actions.
    Right side: the tools of the chosen category as numbered cards (click one, or press its number).
    Top right : colour-theme dots - click one to change the whole look live.
    Bottom    : an activity log that shows what each tool is doing.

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

    foreach ($chip in $script:GuiChips) {
        if ($chip.Tag -eq $Name) { $chip.BorderBrush = $script:GuiWindow.Resources['Text'] }
        else { $chip.BorderBrush = [Windows.Media.Brushes]::Transparent }
    }
    $script:GuiThemeName = $Name
}

# ============================================================================
# 2. RUNNING TOOLS IN A SEPARATE PROCESS
#    Every click starts a hidden PowerShell process that runs the tool with the same engine as the text
#    menu and writes its progress to a small text file. The window only reads that file, so nothing a
#    tool does (downloads, installers, waiting for a click) can ever freeze the window.
# ============================================================================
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
param([string]$Key, [string]$StatusFile)
$ProgressPreference = 'SilentlyContinue'
try { [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12 } catch { }

@@FUNCTIONS@@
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
    } else {
        [void](Invoke-ToolByKey -Key $Key)
    }
} catch {
    $script:GuiQueue.Enqueue([pscustomobject]@{ Kind = 'Bad'; Message = ('Stopped: ' + $_.Exception.Message) })
}
'@
    $text = $template.Replace('@@FUNCTIONS@@', $functions.ToString()).Replace('@@STATE@@', $statePath.Replace("'", "''"))
    $path = Join-Path $script:WorkDir 'worker.ps1'
    [IO.File]::WriteAllText($path, $text, (New-Object Text.UTF8Encoding($true)))
    return $path
}

function script:Start-GuiAction {
    param([string]$Key)
    $statusFile = Join-Path $script:WorkDir ('status-{0}.log' -f [guid]::NewGuid().ToString('N').Substring(0, 8))
    $psExe = Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe'
    if (-not (Test-Path -LiteralPath $psExe)) { $psExe = 'powershell.exe' }
    $argText = '-NoProfile -ExecutionPolicy Bypass -File "{0}" -Key {1} -StatusFile "{2}"' -f $script:GuiWorker, $Key, $statusFile
    try {
        $process = Start-Process -FilePath $psExe -ArgumentList $argText -WindowStyle Hidden -PassThru -ErrorAction Stop
        try { $null = $process.Handle } catch { }
        $script:GuiJobs.Add(@{ Process = $process; Key = $Key; File = $statusFile; Read = 0 })
    } catch {
        Add-GuiLogLine 'Bad' ('Could not start {0}: {1}' -f $Key, $_.Exception.Message)
    }
    Update-GuiBusy
}

function script:Update-GuiBusy {
    $bar = $script:GuiWindow.FindName('BusyBar')
    $label = $script:GuiWindow.FindName('ActivityLabel')
    if ($script:GuiJobs.Count -gt 0) {
        $bar.Visibility = 'Visible'
        $label.Text = ('ACTIVITY  -  {0} running' -f $script:GuiJobs.Count)
    } else {
        $bar.Visibility = 'Hidden'
        $label.Text = 'ACTIVITY'
    }
}

function script:Add-GuiLogLine {
    param([string]$Kind, [string]$Message)
    $tag = '[ .. ]'; $role = 'Text'
    switch ($Kind) {
        'Good' { $tag = '[ ok ]'; $role = 'Good' }
        'Warn' { $tag = '[ !! ]'; $role = 'Warn' }
        'Bad'  { $tag = '[ xx ]'; $role = 'Bad' }
        'Dim'  { $tag = '      '; $role = 'Dim' }
    }
    $line = New-Object Windows.Controls.TextBlock
    $line.Text = ('{0}  {1}' -f $tag, $Message)
    $line.TextWrapping = 'Wrap'
    $line.FontFamily = [Windows.Media.FontFamily]::new('Consolas')
    $line.FontSize = 12.5
    $line.SetResourceReference([Windows.Controls.TextBlock]::ForegroundProperty, $role)
    $log = $script:GuiWindow.FindName('LogPanel')
    [void]$log.Children.Add($line)
    while ($log.Children.Count -gt 250) { $log.Children.RemoveAt(0) }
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
            }
        }
        Update-GuiBusy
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
    $card.Width  = 300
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

function script:Set-ConsoleVisible {
    # Hides the text console behind the window (classic console only; Windows Terminal is left alone).
    param([bool]$Visible)
    if ($Host.Name -ne 'ConsoleHost' -or $env:WT_SESSION) { return }
    try {
        if (-not ('BlueNative.Win' -as [type])) {
            $members = @'
[System.Runtime.InteropServices.DllImport("kernel32.dll")]
public static extern System.IntPtr GetConsoleWindow();
[System.Runtime.InteropServices.DllImport("user32.dll")]
public static extern bool ShowWindow(System.IntPtr hWnd, int nCmdShow);
'@
            Add-Type -Namespace BlueNative -Name Win -MemberDefinition $members
        }
        $handle = [BlueNative.Win]::GetConsoleWindow()
        if ($handle -ne [IntPtr]::Zero) {
            $command = 0
            if ($Visible) { $command = 5 }
            [void][BlueNative.Win]::ShowWindow($handle, $command)
        }
    } catch { }
}

# ============================================================================
# 4. THE WINDOW
# ============================================================================
$script:GuiXaml = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="Setup" Width="1060" Height="720" MinWidth="880" MinHeight="580"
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

    <Style x:Key="ChipBtn" TargetType="Button">
      <Setter Property="Width" Value="26"/>
      <Setter Property="Height" Value="26"/>
      <Setter Property="Margin" Value="4,0,0,0"/>
      <Setter Property="Cursor" Value="Hand"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="Button">
            <Border Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}"
                    BorderThickness="2" CornerRadius="13"/>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>
  </Window.Resources>

  <Grid>
    <Grid.RowDefinitions>
      <RowDefinition Height="Auto"/>
      <RowDefinition Height="*"/>
      <RowDefinition Height="170"/>
    </Grid.RowDefinitions>

    <Border Grid.Row="0" Background="{DynamicResource Panel}" BorderBrush="{DynamicResource Grad}" BorderThickness="0,0,0,3" Padding="26,16">
      <DockPanel>
        <StackPanel DockPanel.Dock="Right" Orientation="Horizontal" VerticalAlignment="Center">
          <TextBlock Text="Theme" Foreground="{DynamicResource Dim}" VerticalAlignment="Center" Margin="0,0,8,0"/>
          <StackPanel x:Name="ThemeChips" Orientation="Horizontal"/>
          <Border x:Name="AdminBadge" CornerRadius="10" Padding="11,4" Margin="20,0,0,0" Background="{DynamicResource Card}">
            <TextBlock x:Name="AdminText" FontSize="12" FontWeight="SemiBold"/>
          </Border>
        </StackPanel>
        <StackPanel>
          <TextBlock x:Name="TitleText" FontSize="28" FontWeight="Bold" Foreground="{DynamicResource Grad}"/>
          <TextBlock x:Name="SubText" FontSize="13" Foreground="{DynamicResource Dim}" Margin="0,2,0,0"/>
        </StackPanel>
      </DockPanel>
    </Border>

    <Grid Grid.Row="1">
      <Grid.ColumnDefinitions>
        <ColumnDefinition Width="270"/>
        <ColumnDefinition Width="*"/>
      </Grid.ColumnDefinitions>
      <Border Grid.Column="0" Background="{DynamicResource Panel}">
        <ScrollViewer VerticalScrollBarVisibility="Auto">
          <StackPanel x:Name="Sidebar" Margin="18,18,18,12"/>
        </ScrollViewer>
      </Border>
      <Grid Grid.Column="1" Margin="26,18,10,6">
        <Grid.RowDefinitions>
          <RowDefinition Height="Auto"/>
          <RowDefinition Height="*"/>
        </Grid.RowDefinitions>
        <DockPanel Grid.Row="0">
          <Button x:Name="BackBtn" DockPanel.Dock="Left" Style="{StaticResource NavBtn}" Padding="12,6" Margin="0,0,14,0" Visibility="Collapsed"/>
          <TextBlock x:Name="PageTitle" FontSize="22" FontWeight="SemiBold" Foreground="{DynamicResource Text}" VerticalAlignment="Center"/>
        </DockPanel>
        <ScrollViewer Grid.Row="1" VerticalScrollBarVisibility="Auto">
          <StackPanel x:Name="Page" Margin="0,10,16,10"/>
        </ScrollViewer>
      </Grid>
    </Grid>

    <Border Grid.Row="2" Background="{DynamicResource Panel}" Padding="20,10,20,10">
      <DockPanel>
        <DockPanel DockPanel.Dock="Top" Margin="0,0,0,6">
          <ProgressBar x:Name="BusyBar" DockPanel.Dock="Right" Width="150" Height="6" IsIndeterminate="True" Visibility="Hidden"
                       Foreground="{DynamicResource Accent}" Background="{DynamicResource Card}" BorderThickness="0"/>
          <TextBlock x:Name="ActivityLabel" Text="ACTIVITY" FontSize="11" FontWeight="SemiBold" Foreground="{DynamicResource Dim}"/>
        </DockPanel>
        <ScrollViewer x:Name="LogScroll" VerticalScrollBarVisibility="Auto">
          <StackPanel x:Name="LogPanel"/>
        </ScrollViewer>
      </DockPanel>
    </Border>
  </Grid>
</Window>
'@

function script:Show-GuiMenu {
    # Builds and shows the window. Returns $true when it was shown (and closed), $false when it could not be built.
    $shown = $false
    $script:GuiJobs  = New-Object Collections.Generic.List[object]
    $script:GuiStack = New-Object Collections.Generic.Stack[string]
    $script:GuiChips = @()
    $script:GuiNav   = @{}
    $script:GuiWorker = ''
    $timer = $null
    try {
        Add-Type -AssemblyName PresentationFramework
        Add-Type -AssemblyName PresentationCore
        Add-Type -AssemblyName WindowsBase

        $script:GuiWindow = [Windows.Markup.XamlReader]::Load((New-Object System.Xml.XmlNodeReader ([xml]$script:GuiXaml)))
        $w = $script:GuiWindow
        $w.Title = [string]$script:Config.Title
        $w.FindName('TitleText').Text = [string]$script:Config.Title
        $w.FindName('SubText').Text = ('{0}   |   {1} tools' -f (Get-OsLabel), $script:Catalog.Count)
        $w.FindName('BackBtn').Content = '< Back'
        $w.FindName('BackBtn').Add_Click({
            if ($script:GuiStack.Count -gt 0) { Show-GuiPage ($script:GuiStack.Pop()) }
        })

        $adminText = $w.FindName('AdminText')
        if (Test-IsAdmin) { $adminText.Text = 'Administrator'; $adminText.SetResourceReference([Windows.Controls.TextBlock]::ForegroundProperty, 'Good') }
        else { $adminText.Text = 'Not administrator'; $adminText.SetResourceReference([Windows.Controls.TextBlock]::ForegroundProperty, 'Warn') }

        # theme dots: one per theme in config.json
        $chipHost = $w.FindName('ThemeChips')
        if ($script:Config.Themes) {
            foreach ($prop in $script:Config.Themes.PSObject.Properties) {
                $colors = Get-GuiThemeColors $prop.Name
                $chip = New-Object Windows.Controls.Button
                $chip.Style = $w.FindResource('ChipBtn')
                $chip.Background = New-GuiGradient $colors['GradientFrom'] $colors['GradientTo']
                $chip.BorderBrush = [Windows.Media.Brushes]::Transparent
                $chip.Tag = $prop.Name
                $chip.ToolTip = $prop.Name
                $chip.Add_Click({ param($sender, $e) Set-GuiTheme ([string]$sender.Tag) })
                [void]$chipHost.Children.Add($chip)
                $script:GuiChips += $chip
            }
        }

        Set-GuiTheme ([string]$script:Config.Theme)
        Build-GuiSidebar
        Show-GuiPage $script:GuiRoot

        # the worker script that tools run in (a separate hidden PowerShell process per click)
        $script:GuiWorker = New-GuiWorker

        # activity log + job tidy-up
        $timer = New-Object Windows.Threading.DispatcherTimer
        $timer.Interval = [TimeSpan]::FromMilliseconds(200)
        $timer.Add_Tick({ Update-GuiActivity })
        $timer.Start()

        # keys 1-9 start the numbered cards of the current page
        $w.Add_PreviewKeyDown({
            param($sender, $e)
            if ($e.Key.ToString() -match '^(D|NumPad)([1-9])$') {
                $index = [int]$Matches[2] - 1
                if ($index -lt $script:GuiPageKeys.Count) { Invoke-GuiKey $script:GuiPageKeys[$index]; $e.Handled = $true }
            }
        })

        $w.Add_Closing({
            param($sender, $e)
            if ($script:GuiJobs.Count -gt 0) {
                $answer = [Windows.MessageBox]::Show('Something is still running. Close anyway?', [string]$script:Config.Title, 'YesNo', 'Question')
                if ($answer -ne 'Yes') { $e.Cancel = $true }
            }
        })

        # once the window is on screen: hide the console behind it, and start the AutoRun item if there is one
        $script:GuiFirstRender = $true
        $w.Add_ContentRendered({
            if (-not $script:GuiFirstRender) { return }
            $script:GuiFirstRender = $false
            Set-ConsoleVisible $false
            Start-GuiAction 'SELFTEST'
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
    }
}
