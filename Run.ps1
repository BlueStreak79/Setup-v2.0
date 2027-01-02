<#
.SYNOPSIS
    Blue's Setup - a themed menu that downloads and runs your Windows setup tools.
    Works on Windows 10 (1809 or newer) and Windows 11 with the built-in Windows PowerShell 5.1.

.DESCRIPTION
    Every piece lives in its own file, so you can swap or update any of them on its own:

        Run.ps1             this file: the menu and the engine. Rarely needs editing.
        config.json         look and behaviour: title, theme, link variables, list of tool lists.
        tools.json          the tool list: one entry per menu item.
        tools.local.json    YOUR private extra entries. Never uploaded. See tools.local.example.json.
        config.local.json   optional private overrides for config.json (for example a different theme).

    Start it with:   irm bit.ly/bluset2 | iex

    Safety net:
      - config, tool lists and downloads are retried, and can have backup (mirror) links
      - the last good config and tool lists are cached, so the menu still opens offline
      - tools that have a Sha256 in their entry are checked before they run (see Update-ToolHashes.ps1)
      - one broken tool never stops the menu
      - everything is logged to  C:\ProgramData\BlueSetup\logs
#>

# ============================================================================
# 1. THE ONLY SETTINGS THIS FILE NEEDS  (everything else comes from config.json)
# ============================================================================
$script:ConfigUrl = 'https://github.com/BlueStreak79/Setup-v2.0/raw/refs/heads/main/config.json'
$script:SelfUrl   = 'https://github.com/BlueStreak79/Setup-v2.0/raw/refs/heads/main/Run.ps1'   # used to reopen this menu as administrator
$script:RequireAdmin = $true                                                              # reopen as administrator first (set $env:BLUESETUP_NOADMIN = '1' to skip)
$script:AppFolder = Join-Path $env:ProgramData 'BlueSetup'                              # cache, logs, your private tools.local.json

# Built-in fallbacks: used only when config.json cannot be loaded (offline and nothing cached).
$script:Defaults = [pscustomobject]@{
    Title           = 'BLUE''S SETUP'
    Tagline         = 'Windows 10 / 11 toolkit'
    Theme           = 'Aurora'
    Background      = 'Black'          # console background; 'Default' leaves your console alone
    Ascii           = $false           # $true = plain + - | borders (for odd fonts)
    VerifyHashes    = $true            # check Sha256 pins before running anything
    ConfirmUnpinned = $false           # $true = ask y/N before running a tool that has no Sha256
    Ui              = 'gui'            # 'gui' = window (falls back to the console menu if it cannot open), 'console' = text menu
    GuiUrl          = '{Base}/Gui.ps1' # the window version of the menu
    CacheBust       = $true            # add a changing ?cb= number to GitHub links so you always get the newest uploaded file
    AutoRun         = ''               # a menu key to run automatically at start, for example 'F' (or set $env:BLUESETUP_RUN first)
    Vars            = [pscustomobject]@{ Base = 'https://github.com/BlueStreak79/Setup-v2.0/raw/refs/heads/main'; Scripts = '{Base}/scripts'; Apps = '{Base}/apps' }
    Catalogs        = @('{Base}/tools.json')
}

$script:BuiltInTheme = [pscustomobject]@{
    GradientFrom = '#8B5CF6'; GradientTo = '#22D3EE'
    Accent = '#22D3EE'; Group = '#A78BFA'; Text = '#E5E7EB'; Dim = '#6B7280'
    Good = '#34D399'; Warn = '#FBBF24'; Bad = '#F87171'; Border = '#7C3AED'
}

# ============================================================================
# 2. SMALL HELPERS
# ============================================================================
$script:Esc = [string][char]27
$script:Notes = New-Object System.Collections.ArrayList   # recent results shown under the banner

function Write-Log {
    # Quiet log file only. What the person sees is printed by Write-Status.
    param([string]$Message, [string]$Level = 'INFO')
    if (-not $script:LogFile) { return }
    try {
        $line = '{0}  [{1}]  {2}' -f (Get-Date -Format 's'), $Level, $Message
        Add-Content -LiteralPath $script:LogFile -Value $line -Encoding UTF8 -ErrorAction Stop
    } catch { }
}

function Get-Prop {
    # Read an optional property from a JSON entry. Returns $Default when it is missing or null.
    param($Obj, [string]$Name, $Default = $null)
    if ($null -eq $Obj) { return $Default }
    $p = $Obj.PSObject.Properties[$Name]
    if ($p -and $null -ne $p.Value) { return $p.Value }
    return $Default
}

function Test-IsAdmin {
    $id = [Security.Principal.WindowsIdentity]::GetCurrent()
    return (New-Object Security.Principal.WindowsPrincipal $id).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
}

function Enable-Tls {
    # Older Windows 10 builds default to TLS 1.0, which GitHub refuses.
    try { [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12 } catch { }
}

function Get-OsBuild {
    return [int][Environment]::OSVersion.Version.Build      # 19041-19045 = Windows 10, 22000 or higher = Windows 11
}

function Get-OsLabel {
    if ($script:OsLabel) { return $script:OsLabel }
    $v = [Environment]::OSVersion.Version
    $name = 'Windows 10'
    if ($v.Build -ge 22000) { $name = 'Windows 11' }     # build 22000 = first Windows 11
    $display = ''
    try { $display = [string](Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion' -ErrorAction Stop).DisplayVersion } catch { }
    $script:OsLabel = (('{0} {1} (build {2})' -f $name, $display, $v.Build) -replace '\s+', ' ')
    return $script:OsLabel
}

function Initialize-WpfAssemblies {
    # Loading the window libraries takes a second or two, so it is started while the downloads are running.
    try {
        Add-Type -AssemblyName PresentationFramework
        Add-Type -AssemblyName PresentationCore
        Add-Type -AssemblyName WindowsBase
    } catch { Write-Log ('Window libraries: ' + $_.Exception.Message) 'WARN' }
}

function Set-ConsoleVisible {
    # Hides or shows the text console (classic console only; Windows Terminal is left alone).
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

function Initialize-AppFolder {
    $script:CacheDir = Join-Path $script:AppFolder 'cache'
    $logDir          = Join-Path $script:AppFolder 'logs'
    foreach ($d in @($script:AppFolder, $script:CacheDir, $logDir)) {
        if (-not (Test-Path -LiteralPath $d)) {
            try { New-Item -ItemType Directory -Path $d -Force -ErrorAction Stop | Out-Null } catch { }
        }
    }
    if (Test-Path -LiteralPath $logDir) {
        $script:LogFile = Join-Path $logDir ('run-{0}.log' -f (Get-Date -Format 'yyyyMMdd'))
    }

    # Sweep download folders left over from earlier runs, then make a fresh one for this run.
    try {
        Get-ChildItem -LiteralPath $env:TEMP -Directory -Filter 'BlueSetup-*' -ErrorAction SilentlyContinue |
            Where-Object { $_.LastWriteTime -lt (Get-Date).AddDays(-1) } |
            Remove-Item -Recurse -Force -ErrorAction SilentlyContinue
    } catch { }
    $script:WorkDir = Join-Path $env:TEMP ('BlueSetup-' + [guid]::NewGuid().ToString('N').Substring(0, 8))
    try { New-Item -ItemType Directory -Path $script:WorkDir -Force -ErrorAction Stop | Out-Null } catch { }
}

function Get-LocalFilePaths {
    # Looks for a private file (like tools.local.json) next to Run.ps1, in the current folder, and in AppFolder.
    param([string]$Name)
    $dirs = @()
    if ($PSScriptRoot) { $dirs += $PSScriptRoot }
    $dirs += (Get-Location).Path
    $dirs += $script:AppFolder
    $seen = @{}
    foreach ($d in $dirs) {
        $f = Join-Path $d $Name
        if ((Test-Path -LiteralPath $f) -and -not $seen.ContainsKey($f.ToLower())) {
            $seen[$f.ToLower()] = $true
            $f
        }
    }
}

# ============================================================================
# 3. DOWNLOADING, CACHE, JSON
# ============================================================================
function Test-PermanentFailure {
    # True for "not found / forbidden" style answers, where a retry would only waste time.
    param($ErrorRecord)
    try {
        if ($ErrorRecord.Exception.Response) {
            $status = [int]$ErrorRecord.Exception.Response.StatusCode
            return ($status -ge 400 -and $status -lt 500 -and $status -ne 408 -and $status -ne 429)
        }
    } catch { }
    return $false
}

function Add-CacheBuster {
    # GitHub serves raw files from a cache that can be minutes old. A changing ?cb= number makes every request fresh.
    param([string]$Url)
    $cfg = $script:Config
    if (-not $cfg) { $cfg = $script:Defaults }
    if ($cfg.CacheBust -eq $false) { return $Url }
    if ($Url -notmatch '^https://(github\.com|raw\.githubusercontent\.com)/' -or $Url.Contains('?')) { return $Url }
    return ($Url + '?cb=' + [DateTimeOffset]::UtcNow.ToUnixTimeSeconds())
}

function Start-TextPrefetch {
    # Starts downloading several small text files at the same time. Get-RemoteText picks the results up later,
    # so the start-up no longer waits for them one after another.
    param([string[]]$Urls)
    if (-not $script:TextPrefetch) { $script:TextPrefetch = @{} }
    foreach ($url in $Urls) {
        if (-not $url -or $script:TextPrefetch.ContainsKey($url)) { continue }
        try {
            $client = New-Object Net.WebClient
            $client.Encoding = [Text.Encoding]::UTF8
            $script:TextPrefetch[$url] = $client.DownloadStringTaskAsync([Uri](Add-CacheBuster $url))
        } catch { Write-Log ('Prefetch could not start for {0} : {1}' -f $url, $_.Exception.Message) 'WARN' }
    }
}

function Get-PrefetchedText {
    # The text of a file that Start-TextPrefetch started downloading, or $null if there is none (then it is fetched normally).
    param([string]$Url)
    if (-not $script:TextPrefetch -or -not $script:TextPrefetch.ContainsKey($Url)) { return $null }
    $task = $script:TextPrefetch[$Url]
    $script:TextPrefetch.Remove($Url)
    try {
        if ($task.Wait(25000) -and $task.Status -eq 'RanToCompletion') { return ([string]$task.Result).TrimStart([char]0xFEFF) }
    } catch { Write-Log ('Prefetch failed for {0} : {1}' -f $Url, $_.Exception.Message) 'WARN' }
    return $null
}

function Get-RemoteText {
    # Tries each URL in order, each one up to $Retries times. Returns the text, or $null.
    param([string[]]$Urls, [int]$Retries = 3)
    foreach ($url in $Urls) {
        $early = Get-PrefetchedText $url
        if ($null -ne $early) { return $early }
        for ($try = 1; $try -le $Retries; $try++) {
            try {
                $r = Invoke-WebRequest -Uri (Add-CacheBuster $url) -UseBasicParsing -TimeoutSec 30 -ErrorAction Stop
                $text = $r.Content
                if ($text -is [byte[]]) { $text = [Text.Encoding]::UTF8.GetString($text) }
                return ([string]$text).TrimStart([char]0xFEFF)
            } catch {
                Write-Log ('Download failed ({0}/{1}) {2} : {3}' -f $try, $Retries, $url, $_.Exception.Message) 'WARN'
                if (Test-PermanentFailure $_) { break }              # 404, 403 ...: retrying cannot help, go to the next link
                if ($try -lt $Retries) { Start-Sleep -Seconds $try }
            }
        }
    }
    return $null
}

function Save-Cache {
    param([string]$Name, [string]$Text)
    try { [IO.File]::WriteAllText((Join-Path $script:CacheDir $Name), $Text, (New-Object Text.UTF8Encoding($false))) } catch { }
}

function Read-Cache {
    param([string]$Name)
    $f = Join-Path $script:CacheDir $Name
    if (Test-Path -LiteralPath $f) {
        try { return [IO.File]::ReadAllText($f, [Text.Encoding]::UTF8) } catch { }
    }
    return $null
}

function ConvertFrom-JsonSafe {
    param([string]$Text, [string]$Origin = 'json', [switch]$Report)
    if ([string]::IsNullOrWhiteSpace($Text)) { return $null }
    try { return ($Text | ConvertFrom-Json -ErrorAction Stop) }
    catch {
        Write-Log ('Bad JSON in {0} : {1}' -f $Origin, $_.Exception.Message) 'ERROR'
        if ($Report) {
            # The system's message repeats the whole file; show only the reason and where it is.
            $reason = [string]$_.Exception.Message
            $where = ''
            if ($reason -match '^(.*?)\s*\((\d+)\):') {
                $reason = $Matches[1].Trim()
                $position = [Math]::Min([int]$Matches[2], $Text.Length)
                $before = $Text.Substring(0, $position)
                $lineNumber = ($before -split "`n").Count
                $allLines = $Text -split "`r?`n"
                $shown = ''
                if ($lineNumber -le $allLines.Length) { $shown = $allLines[$lineNumber - 1].Trim() }
                $where = (' Near line {0}: {1}   (often a comma is missing after the closing brace on the line above)' -f $lineNumber, $shown)
            } elseif ($reason.Length -gt 160) { $reason = $reason.Substring(0, 160) + '...' }
            Add-CatalogProblem ('{0} is not valid JSON, so nothing from it was loaded. {1}.{2}' -f $Origin, $reason, $where)
        }
        return $null
    }
}

function Read-LocalJson {
    param([string]$Path)
    try { return (ConvertFrom-JsonSafe (Get-Content -LiteralPath $Path -Raw -Encoding UTF8) $Path) }
    catch { Write-Log ('Could not read {0} : {1}' -f $Path, $_.Exception.Message) 'ERROR'; return $null }
}

# ============================================================================
# 4. CONFIG  (built-in defaults  <  config.json  <  config.local.json)
# ============================================================================
function Merge-Config {
    param($Base, $Over)
    $out = New-Object psobject
    foreach ($p in $Base.PSObject.Properties) { Add-Member -InputObject $out -NotePropertyName $p.Name -NotePropertyValue $p.Value }
    if ($Over) {
        foreach ($p in $Over.PSObject.Properties) {
            if ($p.Name.StartsWith('_') -or $null -eq $p.Value) { continue }
            Add-Member -InputObject $out -NotePropertyName $p.Name -NotePropertyValue $p.Value -Force
        }
    }
    return $out
}

function Get-Config {
    $cfg    = $script:Defaults
    $remote = $null
    $source = 'built-in defaults'

    $text = Get-RemoteText -Urls @($script:ConfigUrl) -Retries 2
    if ($text) {
        $remote = ConvertFrom-JsonSafe $text 'config.json'
        if ($remote) { Save-Cache 'config.json' $text; $source = 'online' }
    }
    if (-not $remote) {
        $remote = ConvertFrom-JsonSafe (Read-Cache 'config.json') 'cached config.json'
        if ($remote) { $source = 'cache' }
    }
    if ($remote) { $cfg = Merge-Config $cfg $remote }

    foreach ($f in @(Get-LocalFilePaths 'config.local.json')) {
        $local = Read-LocalJson $f
        if ($local) { $cfg = Merge-Config $cfg $local; Write-Log ('Applied ' + $f) }
    }
    $script:ConfigSource = $source
    Write-Log ('Config loaded from ' + $source)
    return $cfg
}

function Set-Vars {
    # {Base}, {Scripts}, {Apps} ... in any link are replaced with the values from config.json "Vars".
    $script:Vars = @{}
    $v = $script:Config.Vars
    if ($v) { foreach ($p in $v.PSObject.Properties) { $script:Vars[$p.Name] = [string]$p.Value } }
}

function Expand-Vars {
    param([string]$Text, [switch]$Env)
    if (-not $Text) { return $Text }
    for ($pass = 0; $pass -lt 3; $pass++) {            # three passes lets one variable use another
        foreach ($k in @($script:Vars.Keys)) { $Text = $Text.Replace('{' + $k + '}', $script:Vars[$k]) }
    }
    if ($Env) { $Text = [Environment]::ExpandEnvironmentVariables($Text) }   # only for file paths, never for links
    return $Text
}

# ============================================================================
# 5. THEME  (24-bit colour when the console allows it, nearest of the 16 colours otherwise)
# ============================================================================
$script:ConsolePalette = [ordered]@{
    DarkBlue = @(0, 0, 128);   DarkGreen = @(0, 128, 0);   DarkCyan = @(0, 128, 128);   DarkRed = @(128, 0, 0)
    DarkMagenta = @(128, 0, 128); DarkYellow = @(128, 128, 0); Gray = @(192, 192, 192); DarkGray = @(128, 128, 128)
    Blue = @(0, 0, 255); Green = @(0, 255, 0); Cyan = @(0, 255, 255); Red = @(255, 0, 0)
    Magenta = @(255, 0, 255); Yellow = @(255, 255, 0); White = @(255, 255, 255)
}

function ConvertTo-Rgb {
    param([string]$Hex, [int[]]$Fallback = @(255, 255, 255))
    if ($Hex -match '^#?([0-9A-Fa-f]{2})([0-9A-Fa-f]{2})([0-9A-Fa-f]{2})$') {
        return @([Convert]::ToInt32($Matches[1], 16), [Convert]::ToInt32($Matches[2], 16), [Convert]::ToInt32($Matches[3], 16))
    }
    return $Fallback
}

function Get-NearestConsoleColor {
    param([int[]]$Rgb)
    $best = 'Gray'; $bestDistance = [double]::MaxValue
    foreach ($name in $script:ConsolePalette.Keys) {
        $c = $script:ConsolePalette[$name]
        $d = [math]::Pow($Rgb[0] - $c[0], 2) + [math]::Pow($Rgb[1] - $c[1], 2) + [math]::Pow($Rgb[2] - $c[2], 2)
        if ($d -lt $bestDistance) { $bestDistance = $d; $best = $name }
    }
    return $best
}

function Enable-VirtualTerminal {
    # Switches the console into "understands colour codes" mode. Returns $true if that worked.
    if ($Host.Name -ne 'ConsoleHost') { return $false }
    if ($env:WT_SESSION) { return $true }                         # Windows Terminal: colours already work
    try {
        if (-not ('BlueNative.Con' -as [type])) {
            Add-Type -Namespace BlueNative -Name Con -MemberDefinition @'
[System.Runtime.InteropServices.DllImport("kernel32.dll", SetLastError = true)]
public static extern System.IntPtr GetStdHandle(int nStdHandle);
[System.Runtime.InteropServices.DllImport("kernel32.dll", SetLastError = true)]
public static extern bool GetConsoleMode(System.IntPtr hConsoleHandle, out uint lpMode);
[System.Runtime.InteropServices.DllImport("kernel32.dll", SetLastError = true)]
public static extern bool SetConsoleMode(System.IntPtr hConsoleHandle, uint dwMode);
'@
        }
        $handle = [BlueNative.Con]::GetStdHandle(-11)          # -11 = standard output
        $mode = [uint32]0
        if (-not [BlueNative.Con]::GetConsoleMode($handle, [ref]$mode)) { return $false }
        return [BlueNative.Con]::SetConsoleMode($handle, [uint32]($mode -bor 4))   # 4 = ENABLE_VIRTUAL_TERMINAL_PROCESSING
    } catch { return $false }
}

function Resolve-ThemeName {
    # "Theme" in config.json can be a name ("Gold") or a number (the position in the Themes list: 1 = first).
    param([string]$Value)
    $names = @()
    if ($script:Config.Themes) { $names = @($script:Config.Themes.PSObject.Properties | ForEach-Object { $_.Name }) }
    $text = $Value.Trim()
    if ($text -match '^\d+$') {
        $number = [int]$text
        if ($number -ge 1 -and $number -le $names.Count) { return [string]$names[$number - 1] }
    }
    return $text
}

function Initialize-Theme {
    $name = Resolve-ThemeName ([string]$script:Config.Theme)
    $chosen = $null
    if ($script:Config.Themes) {
        $prop = $script:Config.Themes.PSObject.Properties[$name]
        if ($prop) { $chosen = $prop.Value }
    }
    if (-not $chosen) { Write-Log ('Theme "{0}" not found - using the built-in one.' -f $name) 'WARN'; $chosen = $script:BuiltInTheme }

    $script:Theme = @{}
    foreach ($role in @('GradientFrom', 'GradientTo', 'Accent', 'Group', 'Text', 'Dim', 'Good', 'Warn', 'Bad', 'Border')) {
        $builtIn = [string](Get-Prop $script:BuiltInTheme $role '#FFFFFF')
        $hex     = [string](Get-Prop $chosen $role $builtIn)
        $rgb     = ConvertTo-Rgb $hex (ConvertTo-Rgb $builtIn)
        $script:Theme[$role] = @{ Rgb = $rgb; Console = (Get-NearestConsoleColor $rgb) }
    }
    $script:UseVT = Enable-VirtualTerminal

    if ($script:Config.Ascii) {
        $script:Box = @{ TL = '+'; TR = '+'; BL = '+'; BR = '+'; H = '-'; V = '|' }
    } else {
        $script:Box = @{ TL = [string][char]0x2554; TR = [string][char]0x2557; BL = [string][char]0x255A
                         BR = [string][char]0x255D; H = [string][char]0x2550; V = [string][char]0x2551 }
    }
}

function Initialize-Console {
    $script:OldBackground = $null
    try { $script:OldBackground = $Host.UI.RawUI.BackgroundColor } catch { }
    $bg = [string]$script:Config.Background
    if ($bg -and $bg -ne 'Default') { try { $Host.UI.RawUI.BackgroundColor = $bg } catch { } }
    try { $Host.UI.RawUI.WindowTitle = [string]$script:Config.Title } catch { }
    try { $script:Width = [Math]::Max(46, [Math]::Min($Host.UI.RawUI.WindowSize.Width - 2, 68)) } catch { $script:Width = 66 }
}

function Restore-Console {
    if ($null -ne $script:OldBackground) {
        try { $Host.UI.RawUI.BackgroundColor = $script:OldBackground; Clear-Host } catch { }
    }
}

function Write-Themed {
    param([string]$Text, [string]$Role = 'Text', [switch]$NoNewline)
    $t = $script:Theme[$Role]
    if ($script:UseVT) {
        $rgb = $t.Rgb
        $out = '{0}[38;2;{1};{2};{3}m{4}{0}[0m' -f $script:Esc, $rgb[0], $rgb[1], $rgb[2], $Text
        Write-Host $out -NoNewline:$NoNewline.IsPresent
    } else {
        Write-Host $Text -ForegroundColor $t.Console -NoNewline:$NoNewline.IsPresent
    }
}

function Get-GradientText {
    # Colours each letter a little further along the title gradient.
    param([string]$Text)
    $from = $script:Theme['GradientFrom'].Rgb
    $to   = $script:Theme['GradientTo'].Rgb
    $sb = New-Object Text.StringBuilder
    $n = $Text.Length
    for ($i = 0; $i -lt $n; $i++) {
        $f = 0.0
        if ($n -gt 1) { $f = $i / ($n - 1) }
        $r = [int]($from[0] + ($to[0] - $from[0]) * $f)
        $g = [int]($from[1] + ($to[1] - $from[1]) * $f)
        $b = [int]($from[2] + ($to[2] - $from[2]) * $f)
        [void]$sb.Append($script:Esc + '[38;2;' + $r + ';' + $g + ';' + $b + 'm' + $Text[$i])
    }
    [void]$sb.Append($script:Esc + '[0m')
    return $sb.ToString()
}

function Write-StatusLine {
    # Prints one line of feedback:  [ ok ]  [ !! ]  [ xx ]  [ .. ]
    param([string]$Message, [string]$Kind = 'Info')
    $tag = '[ .. ]'; $role = 'Accent'; $textRole = 'Text'
    switch ($Kind) {
        'Good' { $tag = '[ ok ]'; $role = 'Good' }
        'Warn' { $tag = '[ !! ]'; $role = 'Warn' }
        'Bad'  { $tag = '[ xx ]'; $role = 'Bad' }
        'Dim'  { $tag = '      '; $role = 'Dim'; $textRole = 'Dim' }
    }
    Write-Host '  ' -NoNewline
    Write-Themed $tag $role -NoNewline
    Write-Host ' ' -NoNewline
    Write-Themed $Message $textRole
}

function Write-Status {
    # Shows a line now and remembers the important ones (ok / warning / error), so the menu can
    # show them again after it redraws. That way nothing has to wait for a key press.
    param([string]$Message, [string]$Kind = 'Info')
    Write-Log ('{0}: {1}' -f $Kind, $Message)
    if ($script:QuietStatus -and @('Warn', 'Bad') -notcontains $Kind) { return }   # background lookups only speak up about problems
    if ($script:GuiQueue) {                                          # window mode: the window shows it
        $script:GuiQueue.Enqueue([pscustomobject]@{ Kind = $Kind; Message = $Message })
        return
    }
    Write-StatusLine $Message $Kind
    if (@('Good', 'Warn', 'Bad') -contains $Kind) {
        [void]$script:Notes.Add(@{ Message = $Message; Kind = $Kind })
        while ($script:Notes.Count -gt 12) { $script:Notes.RemoveAt(0) }
    }
}

# ============================================================================
# 6. TOOL LIST  (tools.json files + your private tools.local.json)
# ============================================================================
function Get-ToolType {
    param($Tool)
    $explicit = [string](Get-Prop $Tool 'Type' '')
    if ($explicit) { return $explicit.ToLower() }
    $source = [string](Get-Prop $Tool 'Path' '')
    if (-not $source) { $source = [string]@(Get-Prop $Tool 'Url' '')[0] }
    $ext = [IO.Path]::GetExtension(($source -split '\?')[0]).ToLower()
    switch ($ext) { '.ps1' { return 'ps1' } '.cmd' { return 'cmd' } '.bat' { return 'cmd' } default { return 'exe' } }
}

function Add-CatalogProblem {
    # Remembers a warning about the tool lists (a skipped entry, a JSON mistake ...). The menus show these, so a
    # tool that does not appear never fails silently.
    param([string]$Text)
    if (-not $script:CatalogProblems) { $script:CatalogProblems = New-Object Collections.Generic.List[string] }
    if (-not $script:CatalogProblems.Contains($Text)) { $script:CatalogProblems.Add($Text) }
    Write-Log $Text 'WARN'
}

function Test-ToolEntry {
    # Rejects broken entries (and says why) so one typo never breaks the menu.
    param($Entry, [string]$Key)
    if ($Entry -isnot [pscustomobject]) { return $false }
    if ((Get-Prop $Entry 'Enabled' $true) -eq $false) { return $false }          # switched off on purpose: no warning
    $where = [string]$script:CurrentSource
    if (-not (Get-Prop $Entry 'Name')) { Add-CatalogProblem ('{0}: entry "{1}" has no "Name" - skipped.' -f $where, $Key); return $false }
    $label = [string](Get-Prop $Entry 'Name')
    $type = Get-ToolType $Entry
    if ($type -eq 'group' -or $type -eq 'menu') {
        if (-not (Get-Prop $Entry 'Items')) { Add-CatalogProblem ('{0}: "{1}" is a {2} but has no "Items" - skipped.' -f $where, $label, $type); return $false }
        return $true
    }
    if (@('exe', 'ps1', 'cmd', 'web') -notcontains $type) { Add-CatalogProblem ('{0}: "{1}" has an unknown Type "{2}" (use exe, ps1, cmd or web) - skipped.' -f $where, $label, $type); return $false }
    if (-not ((Get-Prop $Entry 'Url') -or (Get-Prop $Entry 'Path'))) { Add-CatalogProblem ('{0}: "{1}" has no "Url" - skipped.' -f $where, $label); return $false }
    return $true
}

function Add-ToolEntry {
    # Puts one tool into the catalog. $MenuKey = the menu it belongs to ('' = main screen). Returns $true when added.
    param($Tool, [string]$Origin, [string]$MenuKey = '', [string]$Key = '')
    if ($Tool -isnot [pscustomobject]) { Add-CatalogProblem ('{0}: something in the list is not a {{ ... }} block - skipped.' -f $script:CurrentSource); return $false }
    if (-not $Key) { $Key = ([string](Get-Prop $Tool 'Id' '')).Trim().ToUpper() }
    if (-not $Key) { $script:AutoKey++; $Key = 'T{0}' -f $script:AutoKey }            # no Id: an internal key is made up
    if (@('0', 'R', 'T', 'W') -contains $Key) { Add-CatalogProblem ('{0}: the Id "{1}" is reserved - skipped.' -f $script:CurrentSource, $Key); return $false }
    if (-not (Test-ToolEntry $Tool $Key)) { return $false }

    $minBuild = [int](Get-Prop $Tool 'MinBuild' 0)               # e.g. 22000 = Windows 11 only
    $maxBuild = [int](Get-Prop $Tool 'MaxBuild' 0)
    $winOnly = ([string](Get-Prop $Tool 'Windows' '')).Trim()      # simple form: "Windows": "10" or "11" (both = leave out)
    if ($winOnly -match '^1[01]$') { if ($winOnly -eq '11') { $minBuild = 22000 } else { $maxBuild = 21999 } }
    $build = Get-OsBuild
    if (($minBuild -gt 0 -and $build -lt $minBuild) -or ($maxBuild -gt 0 -and $build -gt $maxBuild)) {
        Write-Log ('Entry {0} hidden: not for Windows build {1}.' -f $Key, $build); return $false
    }
    Add-Member -InputObject $Tool -NotePropertyName Origin -NotePropertyValue $Origin -Force
    if ($MenuKey) { Add-Member -InputObject $Tool -NotePropertyName Menu -NotePropertyValue $MenuKey -Force }
    $script:Catalog[$Key] = $Tool                                # same key again = the later file wins
    if ($MenuKey) {
        $menu = $script:Catalog[$MenuKey]
        $items = @($menu.Items)
        if ($items -notcontains $Key) { $menu.Items = @($items + $Key) }
    }
    return $true
}

function Add-MenuFromObject {
    # One  { "Name": "Office", "Tools": [ ... ] }  block. A menu that already exists (same Name) gets the tools added.
    param($Menu, [string]$Origin)
    if ($Menu -isnot [pscustomobject]) { Add-CatalogProblem ('{0}: something in "Menus" is not a {{ ... }} block - skipped.' -f $script:CurrentSource); return 0 }
    if ((Get-Prop $Menu 'Enabled' $true) -eq $false) { return 0 }
    $name = ([string](Get-Prop $Menu 'Name' '')).Trim()
    if (-not $name) { Add-CatalogProblem ('{0}: a menu has no "Name" - skipped.' -f $script:CurrentSource); return 0 }

    $menuKey = $script:MenuByName[$name.ToLower()]
    if (-not $menuKey) {
        $script:MenuCount++
        $menuKey = [string]$script:MenuCount                     # menus are numbered 1, 2, 3 ... in the order they appear
        $script:MenuByName[$name.ToLower()] = $menuKey
        $script:Catalog[$menuKey] = [pscustomobject]@{
            Name = $name; Desc = [string](Get-Prop $Menu 'Desc' ''); Group = [string](Get-Prop $Menu 'Group' 'Categories')
            Type = 'menu'; Items = @(); Origin = $Origin
        }
    } else {
        $desc = [string](Get-Prop $Menu 'Desc' '')
        if ($desc) { $script:Catalog[$menuKey].Desc = $desc }
    }
    $added = 0
    foreach ($tool in @(Get-Prop $Menu 'Tools' @())) {
        if (Add-ToolEntry $tool $Origin $menuKey) { $added++ }
    }
    return $added
}

function Add-ToolsFromObject {
    # Reads one tool-list file. Two layouts are understood (and may be mixed):
    #   new:   { "Menus": [ { "Name": "...", "Tools": [ {...}, {...} ] } ], "Tools": [ {...} ], "OneClick": {...} }
    #   older: { "A": {...}, "B": {...} }   - one block per key; add "Menu": "<menu number>" to place a tool in a menu
    param($Obj, [string]$Origin, [string]$Source = '')
    if ($Source) { $script:CurrentSource = $Source }
    if ($Obj -isnot [pscustomobject]) { Add-CatalogProblem ('{0}: the file must be one JSON object that starts with {{ and ends with }}.' -f $script:CurrentSource); return 0 }
    $added = 0

    $oneClick = Get-Prop $Obj 'OneClick' $null
    if ($oneClick -is [pscustomobject]) { $script:OneClickMeta = $oneClick }
    foreach ($menu in @(Get-Prop $Obj 'Menus' @())) { $added += (Add-MenuFromObject $menu $Origin) }
    foreach ($tool in @(Get-Prop $Obj 'Tools' @())) { if (Add-ToolEntry $tool $Origin) { $added++ } }

    foreach ($p in $Obj.PSObject.Properties) {                    # older layout: one block per key
        if ($p.Name.StartsWith('_') -or @('Menus', 'Tools', 'OneClick') -contains $p.Name) { continue }
        if ($p.Value -isnot [pscustomobject]) { continue }
        if (Add-ToolEntry $p.Value $Origin '' ($p.Name.Trim().ToUpper())) { $added++ }
    }
    return $added
}

function Add-AutoOneClick {
    # Builds the one-click entry (key F) from the tools marked  "OneClick": true  - grouped into steps by "Step"
    # (default 1; step 2 starts only after step 1 has finished). A file that defines its own "F" entry wins.
    $existing = $script:Catalog['F']
    if ($existing -and -not (Get-Prop $existing 'Auto' $false)) { return }
    $steps = @{}
    $any = $false
    foreach ($k in @($script:Catalog.Keys)) {
        $t = $script:Catalog[$k]
        if ($null -ne (Get-Prop $t 'OneClick' $null)) { $any = $true }
        if ((Get-Prop $t 'OneClick' $false) -eq $true) {
            $n = [int](Get-Prop $t 'Step' 1)
            if (-not $steps.ContainsKey($n)) { $steps[$n] = New-Object Collections.Generic.List[string] }
            $steps[$n].Add($k)
        }
    }
    if (-not $any) { return }
    $items = @()
    foreach ($n in @($steps.Keys | Sort-Object { [int]$_ })) { $items += , @($steps[$n]) }
    $name = 'One-click setup'; $desc = 'Pick what to install, then start'
    if ($script:OneClickMeta) { $name = [string](Get-Prop $script:OneClickMeta 'Name' $name); $desc = [string](Get-Prop $script:OneClickMeta 'Desc' $desc) }
    $entry = [pscustomobject]@{ Name = $name; Desc = $desc; Group = 'Quick start'; Type = 'group'; Items = $items; Auto = $true; Origin = 'auto' }

    $rebuilt = [ordered]@{ F = $entry }                           # keep it first in the main menu
    foreach ($k in $script:Catalog.Keys) { if ($k -ne 'F') { $rebuilt[$k] = $script:Catalog[$k] } }
    $script:Catalog = $rebuilt
}

function Import-AllTools {
    $script:Catalog = [ordered]@{}
    $script:CatalogState = 'online'
    $script:CatalogProblems = New-Object Collections.Generic.List[string]
    $script:MenuByName = @{}
    $script:MenuCount = 0
    $script:AutoKey = 0
    $script:OneClickMeta = $null
    $script:CurrentSource = ''
    $anyCache = $false; $anyFailed = $false
    $index = 0

    foreach ($entry in @($script:Config.Catalogs)) {
        $urls = @($entry | ForEach-Object { Expand-Vars ([string]$_) })       # one link, or a list of mirrors
        $label = [IO.Path]::GetFileName(($urls[0] -split '\?')[0])           # for example "extra.json"
        $cacheName = 'catalog-{0}.json' -f $index
        $index++

        $obj = $null
        $text = Get-RemoteText -Urls $urls
        if ($text) {
            $obj = ConvertFrom-JsonSafe $text $label -Report
            if ($obj) { Save-Cache $cacheName $text }
        }
        if (-not $obj -and -not $text) {                                      # download failed: try the saved copy
            $obj = ConvertFrom-JsonSafe (Read-Cache $cacheName) ('cached ' + $label)
            if ($obj) { $anyCache = $true; Write-Log ('Using cached copy of ' + $urls[0]) 'WARN' }
            else      { if ($index -le 1) { $anyFailed = $true }; Write-Log ('Could not load ' + $urls[0]) 'ERROR' }
        }
        if ($obj) { [void](Add-ToolsFromObject $obj 'remote' $label) }
    }

    $script:LocalCount = 0
    foreach ($f in @(Get-LocalFilePaths 'tools.local.json')) {
        $obj = Read-LocalJson $f
        if ($obj) { $script:LocalCount += (Add-ToolsFromObject $obj 'local' 'tools.local.json'); Write-Log ('Loaded ' + $f) }
    }

    Add-AutoOneClick

    if ($anyFailed)    { $script:CatalogState = 'unavailable' }
    elseif ($anyCache) { $script:CatalogState = 'cached copy' }
}

# ============================================================================
# 7. RUNNING A TOOL
# ============================================================================
function Confirm-FileHash {
    # Returns $true when it is OK to run the file.
    param([string]$File, [string]$Expected, [string]$KnownHash = '')
    $actual = $KnownHash
    if (-not $actual) { $actual = (Get-FileHash -LiteralPath $File -Algorithm SHA256 -ErrorAction Stop).Hash }     # big files are only hashed once

    if ($Expected -and $script:Config.VerifyHashes) {
        if ($actual -ieq $Expected.Trim()) { Write-Status 'Hash verified (SHA-256 matches).' 'Good'; return $true }
        Write-Status 'HASH MISMATCH - this file is not the one that was pinned, so it was NOT run.' 'Bad'
        Write-Status ('expected {0}' -f $Expected.Trim()) 'Dim'
        Write-Status ('got      {0}' -f $actual) 'Dim'
        Write-Status 'If you changed the file on purpose, run Update-ToolHashes.ps1 and upload tools.json again.' 'Dim'
        return $false
    }
    if ($Expected) { Write-Status 'Hash check is switched off in config.json.' 'Warn' }
    else           { Write-Status ('Not hash-pinned. SHA-256 of this download: {0}...' -f $actual.Substring(0, 16)) 'Warn' }

    if ($script:Config.ConfirmUnpinned -and -not $Expected -and -not $script:GuiQueue) {      # no questions in window mode
        $answer = ''
        try { $answer = Read-Host '  Run it anyway? (y/N)' } catch { }
        if ($answer -notmatch '^[Yy]') { Write-Status 'Skipped.' 'Warn'; return $false }
    }
    return $true
}

function Get-ToolDest {
    # Where a tool's download is saved inside this run's temp folder.
    param($Tool, [string]$Type)
    $ext = $Type
    if ($Type -eq 'web') { $ext = 'ps1' }
    $safeName = ([string]$Tool.Name) -replace '[^A-Za-z0-9._-]', '_'
    return (Join-Path $script:WorkDir ('{0}.{1}' -f $safeName, $ext))
}

function Begin-Prefetch {
    # Starts downloading the files of several tools at the same time and returns at once with a list of running downloads.
    # (Plain links - the files are checked by their hash afterwards, so an old cached copy is simply downloaded again.)
    param([string[]]$Keys)
    $jobs = New-Object System.Collections.ArrayList
    foreach ($k in $Keys) {
        try {
            $tool = $script:Catalog[$k]
            if (-not $tool) { continue }
            $type = Get-ToolType $tool
            if (@('exe', 'ps1', 'cmd', 'web') -notcontains $type) { continue }
            if (Get-Prop $tool 'Path') { continue }
            $dest = Get-ToolDest $tool $type
            if (Test-Path -LiteralPath $dest) { continue }
            $url = Expand-Vars ([string]@(Get-Prop $tool 'Url')[0])
            $client = New-Object Net.WebClient
            [void]$jobs.Add(@{ Key = $k; Client = $client; Task = $client.DownloadFileTaskAsync($url, $dest); Dest = $dest })
        } catch { Write-Log ('Prefetch could not start for {0} : {1}' -f $k, $_.Exception.Message) 'WARN' }
    }
    return , $jobs
}

function Wait-Prefetch {
    # Waits for the downloads of Begin-Prefetch and tidies up. Anything that failed is simply downloaded again,
    # with retries, when its turn comes. ($Jobs is a list of hashtables; it is only walked by index.)
    param($Jobs)
    if ($null -eq $Jobs -or $Jobs.Count -eq 0) { return }
    if ($Jobs.Count -lt 2) {                                       # one file gains nothing from announcing it
        try { $Jobs[0].Task.Wait(180000) | Out-Null } catch { }
    } else {
        Write-Status ('Downloading {0} files at the same time...' -f $Jobs.Count) 'Dim'
        $tasks = New-Object 'System.Threading.Tasks.Task[]' $Jobs.Count
        for ($i = 0; $i -lt $Jobs.Count; $i++) { $tasks[$i] = $Jobs[$i].Task }
        try { [void][Threading.Tasks.Task]::WaitAll($tasks, 180000) }
        catch { Write-Log ('Prefetch: ' + $_.Exception.Message) 'WARN' }
    }
    for ($i = 0; $i -lt $Jobs.Count; $i++) {
        $j = $Jobs[$i]
        if ($j.Task.Status -ne 'RanToCompletion') {
            try { $j.Client.CancelAsync() } catch { }                   # stop a download that is still running
            Start-Sleep -Milliseconds 300
            Remove-Item -LiteralPath $j.Dest -Force -ErrorAction SilentlyContinue
        }
        try { $j.Client.Dispose() } catch { }
    }
}

function Start-Prefetch {
    param([string[]]$Keys)
    Wait-Prefetch (Begin-Prefetch -Keys $Keys)
}

function Get-ToolFile {
    # Gives back the path of a file that is ready to run (downloaded and checked), or $null.
    param($Tool, [string]$Type)
    $name = [string]$Tool.Name
    $sha  = [string](Get-Prop $Tool 'Sha256' '')

    # A file that is already on this PC.
    $localPath = [string](Get-Prop $Tool 'Path' '')
    if ($localPath) {
        $localPath = Expand-Vars $localPath -Env
        if (-not (Test-Path -LiteralPath $localPath)) { Write-Status ('File not found: ' + $localPath) 'Bad'; return $null }
        if (-not (Confirm-FileHash $localPath $sha)) { return $null }
        return $localPath
    }

    # A file to download: try every link, a few times each.
    $dest = Get-ToolDest $Tool $Type
    $urls = @(@(Get-Prop $Tool 'Url') | ForEach-Object { Expand-Vars ([string]$_) })

    # Already downloaded earlier in this run (pre-download, or the same tool started twice)? Check it and use it.
    if ((Test-Path -LiteralPath $dest) -and ((Get-Item -LiteralPath $dest).Length -gt 0)) {
        if (Confirm-FileHash $dest $sha) { return $dest }
        Remove-Item -LiteralPath $dest -Force -ErrorAction SilentlyContinue
    }

    $clock = [Diagnostics.Stopwatch]::StartNew()
    foreach ($url in $urls) {
        $bust = $false
        for ($try = 1; $try -le 3; $try++) {
            Write-Status ('Downloading {0} (attempt {1}/3)...' -f $name, $try) 'Info'
            $permanent = $false
            try {
                $fetchUrl = $url
                if ($bust) { $fetchUrl = Add-CacheBuster $url }
                Invoke-WebRequest -Uri $fetchUrl -OutFile $dest -UseBasicParsing -TimeoutSec 180 -ErrorAction Stop
                Write-Log ('PERF: {0} downloaded in {1} ms ({2} bytes)' -f $name, $clock.ElapsedMilliseconds, (Get-Item -LiteralPath $dest).Length) 'PERF'
                if ((Test-Path -LiteralPath $dest) -and ((Get-Item -LiteralPath $dest).Length -gt 0)) {
                    $known = ''
                    if ($sha -and $script:Config.VerifyHashes -and -not $bust) {          # the first copy may come from an old cache: look quietly
                        $known = (Get-FileHash -LiteralPath $dest -Algorithm SHA256).Hash
                        if ($known -ine $sha.Trim()) {
                            Remove-Item -LiteralPath $dest -Force -ErrorAction SilentlyContinue
                            $bust = $true
                            Write-Log ('Hash differs for {0} - fetching a fresh copy.' -f $name) 'WARN'
                            continue
                        }
                    }
                    if (Confirm-FileHash $dest $sha $known) { return $dest }
                    Remove-Item -LiteralPath $dest -Force -ErrorAction SilentlyContinue
                    break                                   # wrong file: retrying the same link will not help, try the next one
                }
                Write-Log ('Empty download from ' + $url) 'WARN'
            } catch {
                Write-Log ('Download failed ({0}/3) {1} : {2}' -f $try, $url, $_.Exception.Message) 'WARN'
                $permanent = Test-PermanentFailure $_
            }
            if ($permanent) { break }                              # not found / forbidden: next link, no waiting
            if ($try -lt 3) { Start-Sleep -Seconds (2 * $try) }
        }
        if ($urls.Count -gt 1) { Write-Status 'That link did not work - trying the next one.' 'Warn' }
    }
    return $null
}

function New-RunnerScript {
    # A tiny wrapper script so PowerShell tools run in their own window and report their exit code.
    # The window closes by itself. If something failed it stays open 20 seconds so the error can be read
    # (no key press needed). KeepOpen = $true waits for ENTER instead (for tools you want to read).
    param([string]$Target, [string]$Mode, [string]$ToolArgs, [bool]$KeepOpen, [bool]$Hidden, [object[]]$Patches = @())
    $t = $Target.Replace("'", "''")
    $lines = New-Object Collections.Generic.List[string]
    # Started from the window: copy everything the tool prints into the window's live activity too.
    $stream = [bool]$env:BLUESETUP_STATUS
    $pipe = ''
    if ($stream) {
        $lines.Add('function Send-ToolOutput {')
        $lines.Add('    process {')
        $lines.Add('        foreach ($row in @($_ | Out-String -Stream)) {')
        $lines.Add('            Write-Host $row')
        $lines.Add('            try { Add-Content -LiteralPath $env:BLUESETUP_STATUS -Value (''Out|'' + $row) -Encoding UTF8 } catch { }')
        $lines.Add('        }')
        $lines.Add('    }')
        $lines.Add('}')
        $pipe = ' *>&1 | Send-ToolOutput'
    }
    $lines.Add('$failed = $false')
    # A tool that opens its own window (WPF / WinForms) needs those parts of Windows loaded first; some scripts
    # forget to load them ("Unable to find type [System.Windows.MessageBoxButton]"). Loaded here when the script mentions them.
    $needsUi = $false
    try {
        $peek = [IO.File]::ReadAllText($Target)
        if ($peek -match 'System\.Windows|PresentationFramework|Windows\.Forms|System\.Drawing') { $needsUi = $true }
    } catch { }
    if ($needsUi) {
        $lines.Add('try { Add-Type -AssemblyName PresentationCore, PresentationFramework, WindowsBase, System.Windows.Forms, System.Drawing -ErrorAction Stop } catch { }')
    }
    $lines.Add('try {')
    if ($Mode -eq 'web') {
        # "web" tools are scripts made to be run straight from a link, so they run as a script block.
        $lines.Add("    `$code = [IO.File]::ReadAllText('$t', [Text.Encoding]::UTF8)")
        foreach ($patch in @($Patches)) {                                   # "Patch": [ { "Find": "...", "Replace": "..." } ]  mends a known bug in a script we do not own; text that is not found is simply left alone
            $find = [string](Get-Prop $patch 'Find' '')
            $with = [string](Get-Prop $patch 'Replace' '')
            if (-not $find -or $find -match "[\r\n]" -or $with -match "[\r\n]") { continue }
            $lines.Add(('    $code = $code.Replace(''{0}'', ''{1}'')' -f $find.Replace("'", "''"), $with.Replace("'", "''")))
        }
        $lines.Add("    & ([scriptblock]::Create(`$code)) $ToolArgs$pipe")
    } else {
        $lines.Add("    & '$t' $ToolArgs$pipe")
    }
    $lines.Add('} catch {')
    $lines.Add("    `$failed = `$true; Write-Host ('Error: ' + `$_.Exception.Message) -ForegroundColor Red")
    $lines.Add('}')
    $lines.Add('$exitCode = 0; if ($null -ne $LASTEXITCODE) { $exitCode = $LASTEXITCODE }')
    if ($KeepOpen -and -not $Hidden) {
        $lines.Add("Write-Host ''")
        $lines.Add("Read-Host 'Finished - press ENTER to close' | Out-Null")
    } elseif (-not $Hidden) {
        $lines.Add("if (`$failed -or `$exitCode -ne 0) { Write-Host ''; Write-Host 'Something went wrong - this window closes in 20 seconds.' -ForegroundColor Yellow; Start-Sleep -Seconds 20 }")
    }
    $lines.Add('exit $exitCode')

    $path = Join-Path $script:WorkDir ('run-{0}.ps1' -f [guid]::NewGuid().ToString('N').Substring(0, 6))
    [IO.File]::WriteAllLines($path, $lines, (New-Object Text.UTF8Encoding($true)))
    return $path
}

function Get-OneClickOptions {
    # The tick-list of the one-click setup: every tool, grouped by menu, with the default ticks. Used by the window
    # AND the text menu, so both always show the same list.
    param([string]$GroupKey)
    $group = $script:Catalog[$GroupKey]
    $list = New-Object System.Collections.ArrayList
    if (-not $group) { return @() }

    $defaults = @{}
    $stepOf = @{}
    $stepNo = 0
    foreach ($stage in @($group.Items)) {
        $stepNo++
        foreach ($k in @($stage)) { $defaults[([string]$k).Trim().ToUpper()] = $true; $stepOf[([string]$k).Trim().ToUpper()] = $stepNo }
    }
    $stepCount = $stepNo
    $stageNums = New-Object System.Collections.ArrayList            # the "Step" number of each stage, in order
    foreach ($stage in @($group.Items)) {
        $firstKey = ([string]@($stage)[0]).Trim().ToUpper()
        $sn = 1
        if ($firstKey -and $script:Catalog.Contains($firstKey)) { $sn = [int](Get-Prop $script:Catalog[$firstKey] 'Step' 1) }
        [void]$stageNums.Add($sn)
    }
    $stepText = {
        param($key, $text)
        if ($stepOf.ContainsKey($key) -and $stepCount -gt 1) { return ($text + '   [step ' + $stepOf[$key] + ']').Trim() }
        # a tool that is not ticked by default but names its own "Step" starts in that step when ticked
        $own = Get-Prop $script:Catalog[$key] 'Step' $null
        if ($null -ne $own -and $stepCount -gt 1) {
            $pos = $stageNums.IndexOf([int]$own)
            if ($pos -ge 0) { return ($text + '   [step ' + ($pos + 1) + ']').Trim() }
        }
        return $text
    }
    $seen = @{}

    # an explicit list written in the entry itself (older tools.json layout)
    foreach ($option in @(Get-Prop $group 'Options' @())) {
        $k = ([string](Get-Prop $option 'Key' '')).Trim().ToUpper()
        if (-not $k -or -not $script:Catalog.Contains($k)) { continue }
        $seen[$k] = $true
        [void]$list.Add(@{ Key = $k; Name = [string](Get-Prop $option 'Name' $script:Catalog[$k].Name); Desc = [string](Get-Prop $option 'Desc' '')
                     Group = [string](Get-Prop $option 'Group' 'Options'); Checked = [bool](Get-Prop $option 'Checked' $true) })
    }

    $usable = {
        param($key)
        $t = $script:Catalog[$key]
        if ($key -eq $GroupKey -or $seen.ContainsKey($key)) { return $false }
        if (@('exe', 'ps1', 'cmd', 'web') -notcontains (Get-ToolType $t)) { return $false }
        if ((Get-Prop $t 'Show' $true) -eq $false -or (Get-Prop $t 'InOneClick' $true) -eq $false -or (Get-Prop $t 'Extra' $true) -eq $false) { return $false }
        if (@(Get-Prop $t 'Options' @()).Count -gt 0) { return $false }
        return $true
    }
    foreach ($menuKey in @($script:Catalog.Keys)) {                 # one section per menu
        if ((Get-ToolType $script:Catalog[$menuKey]) -ne 'menu') { continue }
        $menuName = [string]$script:Catalog[$menuKey].Name
        foreach ($k in @(Get-MenuChildKeys $menuKey)) {
            if (-not (& $usable $k)) { continue }
            $seen[$k] = $true
            $t = $script:Catalog[$k]
            [void]$list.Add(@{ Key = $k; Name = [string]$t.Name; Desc = (& $stepText $k ([string](Get-Prop $t 'Desc' ''))); Group = $menuName; Checked = $defaults.ContainsKey($k); Pick = [string](Get-Prop $t 'Pick' '') })
        }
    }
    foreach ($k in @($script:Catalog.Keys)) {                       # anything not inside a menu
        if (-not (& $usable $k)) { continue }
        $seen[$k] = $true
        $t = $script:Catalog[$k]
        [void]$list.Add(@{ Key = $k; Name = [string]$t.Name; Desc = (& $stepText $k ([string](Get-Prop $t 'Desc' ''))); Group = 'Other tools'; Checked = $defaults.ContainsKey($k); Pick = [string](Get-Prop $t 'Pick' '') })
    }
    return $list.ToArray()
}

function Add-FailedKey {
    # When the window started this run it hands over a status file: a tool that failed is written to a small side file next to it,
    # so the window can offer "Retry failed". Does nothing when run from the text menu.
    param([string]$Key)
    if (-not $env:BLUESETUP_STATUS) { return }
    try { Add-Content -LiteralPath ($env:BLUESETUP_STATUS + '.failed') -Value $Key -ErrorAction Stop } catch { }
}

function Invoke-ToolGroup {
    # Runs a list of steps. A step is a list of tool keys that start together; the next step starts after the
    # previous one has finished. The last step is only started (its tools keep running on their own).
    param([string]$Name, $StepList, [int]$Depth = 0)
    $problems = 0
    $steps = @($StepList)
    $stepNumber = 0

    # Start downloading EVERY step's files right now, all at once. While step 1 installs, step 2's files arrive in the
    # background; each step then only waits for its own downloads.
    $everything = New-Object System.Collections.ArrayList
    if ($Depth -eq 0) {
        foreach ($early in $steps) { foreach ($k in @($early)) { [void]$everything.Add(([string]$k).Trim().ToUpper()) } }
    }
    $downloads = $null
    if ($everything.Count -gt 0) { $downloads = Begin-Prefetch -Keys ([string[]]$everything.ToArray()) }

    foreach ($stage in $steps) {
        $stepNumber++
        $keys = @($stage | ForEach-Object { ([string]$_).Trim().ToUpper() })
        $stepNames = @($keys | ForEach-Object { if ($script:Catalog.Contains($_)) { [string]$script:Catalog[$_].Name } else { $_ } })
        Write-Status ('Step {0} of {1}: {2}' -f $stepNumber, $steps.Count, ($stepNames -join ', ')) 'Dim'

        $running = New-Object System.Collections.ArrayList
        $runKeys = New-Object System.Collections.ArrayList
        if ($downloads) {
            $mine = New-Object System.Collections.ArrayList
            for ($d = 0; $d -lt $downloads.Count; $d++) { if ($keys -contains $downloads[$d].Key) { [void]$mine.Add($downloads[$d]) } }
            Wait-Prefetch $mine
        } else {
            Start-Prefetch -Keys $keys
        }
        foreach ($k in $keys) {
            $ok = Invoke-ToolByKey -Key $k -Depth ($Depth + 1) -InGroup $true
            if (-not $ok) { $problems++; Add-FailedKey $k }
            elseif ($script:LastStart) { [void]$running.Add($script:LastStart); [void]$runKeys.Add($k) }
        }

        if ($stepNumber -ge $steps.Count -and -not $script:GuiQueue) {
            if ($running.Count -gt 0) { Write-Status ('{0} tool(s) started - they continue on their own.' -f $running.Count) 'Good' }
            continue
        }
        for ($r = 0; $r -lt $running.Count; $r++) {
            $job = $running[$r]
            if ($job.Interactive) {                                            # a tool with its own window that needs you: never hold the setup back
                Write-Status ('{0} is open for you - the setup does not wait for it.' -f $job.Name) 'Dim'
                continue
            }
            Write-Status ('Waiting for {0} to finish...' -f $job.Name) 'Dim'
            try { $job.Process.WaitForExit() } catch { }
            $code = $null
            try { $code = $job.Process.ExitCode } catch { }
            if ($job.Type -ne 'exe' -and $null -ne $code -and $code -ne 0) {
                Write-Status ('{0} finished with exit code {1}.' -f $job.Name, $code) 'Warn'
                $problems++
                Add-FailedKey ([string]$runKeys[$r])
            } else {
                Write-Status ('{0} finished.' -f $job.Name) 'Good'
            }
        }
    }
    $script:LastStart = $null
    if ($problems -eq 0) { Write-Status ('{0}: done.' -f $Name) 'Good' }
    else { Write-Status ('{0}: done, but {1} step(s) had problems (see above).' -f $Name, $problems) 'Warn' }
    return ($problems -eq 0)
}

function Invoke-ToolSelection {
    # Runs the one-click group's own steps, but only the ticked tools. Ticked tools that are in none of the steps
    # start together in one extra last step.
    param([string]$GroupKey, [string[]]$Keys)
    $picked = @($Keys | ForEach-Object { ([string]$_).Trim().ToUpper() } | Where-Object { $_ })
    # two ticked entries that start the same file with the same options (listed twice by mistake) run only once
    $sigSeen = @{}
    $unique = New-Object System.Collections.ArrayList
    foreach ($pk in $picked) {
        $sig = ''
        $pt = $script:Catalog[$pk]
        if ($pt -and (Get-ToolType $pt) -ne 'group' -and (Get-ToolType $pt) -ne 'menu') {
            $pu = (@(Get-Prop $pt 'Url' '') -join ',').Trim()
            if ($pu) { $sig = ($pu + '|' + [string](Get-Prop $pt 'Args' '') + '|' + [string](Get-Prop $pt 'OneClickArgs' '')).ToLower() }
        }
        if ($sig -and $sigSeen.ContainsKey($sig)) { Write-Status ('{0} is the same file as {1} - started once.' -f [string]$pt.Name, [string]$script:Catalog[$sigSeen[$sig]].Name) 'Dim'; continue }
        if ($sig) { $sigSeen[$sig] = $pk }
        [void]$unique.Add($pk)
    }
    $picked = @($unique.ToArray())
    # tools that share a "Pick" name (for example the Office versions) are alternatives: only one can be installed, so the last ticked one is kept
    $pickLast = @{}
    foreach ($pk in $picked) {
        $pv = ''
        if ($script:Catalog[$pk]) { $pv = ([string](Get-Prop $script:Catalog[$pk] 'Pick' '')).ToLower() }
        if ($pv) { $pickLast[$pv] = $pk }
    }
    if ($pickLast.Count -gt 0) {
        $kept = New-Object System.Collections.ArrayList
        foreach ($pk in $picked) {
            $pv = ''
            if ($script:Catalog[$pk]) { $pv = ([string](Get-Prop $script:Catalog[$pk] 'Pick' '')).ToLower() }
            if ($pv -and $pickLast[$pv] -ne $pk) {
                Write-Status ('{0}: only one of these can be installed - {1} is started instead.' -f [string]$script:Catalog[$pk].Name, [string]$script:Catalog[$pickLast[$pv]].Name) 'Warn'
                continue
            }
            [void]$kept.Add($pk)
        }
        $picked = @($kept.ToArray())
    }
    $steps = New-Object System.Collections.ArrayList
    $used = @{}
    $stages = New-Object System.Collections.ArrayList               # @{ No = the "Step" number; Keys = tool keys }
    foreach ($stage in @($script:Catalog[$GroupKey].Items)) {
        $keep = @(@($stage) | ForEach-Object { ([string]$_).Trim().ToUpper() } | Where-Object { $picked -contains $_ })
        $no = 1
        $firstKey = ([string]@($stage)[0]).Trim().ToUpper()
        if ($firstKey -and $script:Catalog.Contains($firstKey)) { $no = [int](Get-Prop $script:Catalog[$firstKey] 'Step' 1) }
        $st = @{ No = $no; Keys = (New-Object System.Collections.ArrayList) }
        foreach ($k in $keep) { [void]$st.Keys.Add($k); $used[$k] = $true }
        [void]$stages.Add($st)
    }
    # a ticked tool that is not ticked by default goes into the step its own "Step" names; one without "Step" starts in an extra last step
    $more = New-Object System.Collections.ArrayList
    foreach ($k in $picked) {
        if ($used.ContainsKey($k)) { continue }
        $own = $null
        if ($script:Catalog[$k]) { $own = Get-Prop $script:Catalog[$k] 'Step' $null }
        if ($null -eq $own) { [void]$more.Add($k); continue }
        $target = $null
        foreach ($st in $stages) { if ($st.No -eq [int]$own) { $target = $st } }
        if (-not $target) { $target = @{ No = [int]$own; Keys = (New-Object System.Collections.ArrayList) }; [void]$stages.Add($target) }
        [void]$target.Keys.Add($k)
        $used[$k] = $true
    }
    foreach ($st in @($stages | Sort-Object { [int]$_.No })) { if ($st.Keys.Count -gt 0) { [void]$steps.Add(@($st.Keys)) } }
    if ($more.Count -gt 0) { [void]$steps.Add(@($more)) }
    if ($steps.Count -eq 0) { Write-Status 'Nothing is ticked.' 'Warn'; return $false }
    return (Invoke-ToolGroup -Name ([string]$script:Catalog[$GroupKey].Name) -StepList $steps.ToArray())
}

function Invoke-ToolByKey {
    # Runs one menu entry. Returns $true when it started (or, when waiting, finished) without problems.
    # InGroup = started by a group, so the tool's window does not stop at "press ENTER".
    param([string]$Key, [bool]$Wait = $false, [int]$Depth = 0, [bool]$InGroup = $false, [string]$ExtraArgs = '')

    $script:LastStart = $null
    $tool = $script:Catalog[$Key]
    if (-not $tool) { Write-Status ("There is no tool with the key '{0}'." -f $Key) 'Warn'; return $false }
    if ($Depth -gt 3) { Write-Status 'Groups are nested too deeply - stopped.' 'Bad'; return $false }

    $name = [string]$tool.Name
    $type = Get-ToolType $tool
    if ($type -eq 'menu') { Write-Status ('{0} is a sub-menu - open it from the menu, it cannot be part of a group.' -f $name) 'Warn'; return $false }
    if (-not $script:GuiQueue) { Write-Host '' }
    Write-Status $name 'Info'

    try {
        # ---- a group: its "Items" are steps (see Invoke-ToolGroup) ------------------------------
        if ($type -eq 'group') {
            return (Invoke-ToolGroup -Name $name -StepList @($tool.Items) -Depth $Depth)
        }

        # ---- a single tool -------------------------------------------------------------------
        $file = Get-ToolFile -Tool $tool -Type $type
        if (-not $file) { Write-Status ('{0} was not started.' -f $name) 'Bad'; return $false }

        $baseArgs = [string](Get-Prop $tool 'Args' '')
        if ($InGroup) {                                                         # started by the one-click setup: it may need other arguments
            $oneClickArgs = Get-Prop $tool 'OneClickArgs' $null
            if ($null -ne $oneClickArgs) { $baseArgs = [string]$oneClickArgs }
        }
        $toolArgs = ($baseArgs + ' ' + $ExtraArgs).Trim()                      # ExtraArgs: ticked options from the window
        $hidden   = [bool](Get-Prop $tool 'Hidden' $false)         # true = no console window (for tools with their own window)
        $keepOpen = [bool](Get-Prop $tool 'KeepOpen' $false) -and -not $script:GuiQueue   # true = the console window waits for ENTER (never in the app window: Live activity shows the output)
        $style    = 'Normal'
        if ($hidden) { $style = 'Hidden' }
        elseif ($script:GuiQueue -and @('ps1', 'web') -contains $type -and -not $keepOpen -and -not [bool](Get-Prop $tool 'Visible' $false)) {
            $style = 'Hidden'                                                     # the window's Live activity shows what they print
        }

        $sp = @{ PassThru = $true; WindowStyle = $style }
        if ($type -eq 'exe' -or $type -eq 'cmd') {
            $sp.FilePath = $file
            if ($toolArgs) { $sp.ArgumentList = $toolArgs }
        } else {
            $runner = New-RunnerScript -Target $file -Mode $type -ToolArgs $toolArgs -KeepOpen ($keepOpen -and -not $InGroup) -Hidden $hidden -Patches @(Get-Prop $tool 'Patch' @())
            $psExe = Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe'
            if (-not (Test-Path -LiteralPath $psExe)) { $psExe = 'powershell.exe' }
            $sp.FilePath = $psExe
            $sp.ArgumentList = ('-NoProfile -STA -ExecutionPolicy Bypass -File "{0}"' -f $runner)
        }
        if ($Wait) { $sp.Wait = $true }

        Write-Status ('> {0} {1}' -f [IO.Path]::GetFileName($file), $toolArgs) 'Dim'
        Write-Status ('Launching {0}...' -f $name) 'Info'
        $proc = Start-Process @sp
        if ($proc) { try { $null = $proc.Handle } catch { } }       # keeps the exit code readable after the tool ends

        if ($Wait -and $proc -and $type -ne 'exe') {
            if ($proc.ExitCode -ne 0) {
                Write-Status ('{0} finished with exit code {1}.' -f $name, $proc.ExitCode) 'Warn'
                return $false
            }
        }
        if ($Wait) { Write-Status ('{0} finished.' -f $name) 'Good' }
        elseif ($proc) { Write-Status ('{0} is running (PID {1}).' -f $name, $proc.Id) 'Good' }
        else       { Write-Status ('{0} is running.' -f $name) 'Good' }
        $script:LastStart = @{ Process = $proc; Type = $type; Name = $name; Interactive = [bool](Get-Prop $tool 'Visible' $false) }
        return $true
    }
    catch {
        Write-Status ('{0} failed: {1}' -f $name, $_.Exception.Message) 'Bad'
        Write-Log ($_ | Out-String) 'ERROR'
        return $false
    }
}

# ============================================================================
# 8. THE MENU
# ============================================================================
function Request-Admin {
    # Opens a second, elevated copy of this menu. Returns $true if that worked.
    $psExe = Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe'
    if (-not (Test-Path -LiteralPath $psExe)) { $psExe = 'powershell.exe' }
    if ($PSCommandPath) {
        $argText = '-NoProfile -ExecutionPolicy Bypass -File "{0}"' -f $PSCommandPath
    } else {
        $cmd = "[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12; irm '{0}' | iex" -f $script:SelfUrl
        if ($env:BLUESETUP_RUN -match '^[A-Za-z0-9]{1,6}$') { $cmd = ("`$env:BLUESETUP_RUN = '{0}'; " -f $env:BLUESETUP_RUN) + $cmd }
        $argText = '-NoProfile -ExecutionPolicy Bypass -Command "{0}"' -f $cmd
    }
    try {
        Start-Process -FilePath $psExe -ArgumentList $argText -Verb RunAs -ErrorAction Stop
        return $true
    } catch {
        Write-Log ('Admin relaunch failed or was declined: ' + $_.Exception.Message) 'WARN'
        return $false
    }
}

function Format-Cell {
    param([string]$Text, [int]$Width)
    if ($Text.Length -gt $Width) { return $Text.Substring(0, [Math]::Max(1, $Width - 1)) + '~' }
    return $Text.PadRight($Width)
}

function Write-BoxLine {
    param([string]$Left, [string]$Right = '', [string]$LeftRole = 'Text', [string]$RightRole = 'Dim', [switch]$Gradient)
    $inner = $script:Width - 2
    if ($Left.Length -gt ($inner - 2)) { $Left = $Left.Substring(0, $inner - 2) }
    if (($Left.Length + $Right.Length + 3) -gt $inner) { $Right = '' }
    $gap = $inner - $Left.Length - $Right.Length - 1

    Write-Themed $script:Box.V 'Border' -NoNewline
    if ($Gradient -and $script:UseVT) { Write-Host (Get-GradientText $Left) -NoNewline }
    else { Write-Themed $Left $LeftRole -NoNewline }
    Write-Host (' ' * $gap) -NoNewline
    if ($Right) { Write-Themed $Right $RightRole -NoNewline }
    Write-Host ' ' -NoNewline
    Write-Themed $script:Box.V 'Border'
}

function Write-Banner {
    $line = $script:Box.H * ($script:Width - 2)
    $adminText = 'Administrator'; $adminRole = 'Good'
    if (-not (Test-IsAdmin)) { $adminText = 'Not administrator'; $adminRole = 'Warn' }

    Write-Themed ($script:Box.TL + $line + $script:Box.TR) 'Border'
    Write-BoxLine -Left ('  ' + [string]$script:Config.Title) -Right (Get-OsLabel) -LeftRole 'Accent' -Gradient
    Write-BoxLine -Left ('  ' + [string]$script:Config.Tagline) -LeftRole 'Dim' -Right $adminText -RightRole $adminRole
    Write-Themed ($script:Box.BL + $line + $script:Box.BR) 'Border'
}

function Get-MenuChildKeys {
    # The keys inside a sub-menu: its Items, followed by every entry that says  "Menu": "<this key>"  - so a
    # new tool added to tools.json / extra.json shows up in the right menu without editing the menu itself.
    param([string]$MenuKey)
    $keys = New-Object Collections.Generic.List[string]
    $menu = $script:Catalog[$MenuKey]
    if (-not $menu) { return @() }
    foreach ($item in @($menu.Items)) {
        $k = ([string]$item).Trim().ToUpper()
        if ($script:Catalog.Contains($k) -and -not $keys.Contains($k)) { $keys.Add($k) }
    }
    foreach ($k in $script:Catalog.Keys) {
        $parent = ([string](Get-Prop $script:Catalog[$k] 'Menu' '')).Trim().ToUpper()
        if ($parent -eq $MenuKey -and $k -ne $MenuKey -and -not $keys.Contains($k)) { $keys.Add($k) }
    }
    return @($keys)
}

function Get-MenuLayout {
    # Which entries belong on a screen, in display order, grouped by their "Group" heading.
    # MenuKey '' = the main menu: every entry that is not inside a sub-menu. Otherwise: the entries of that sub-menu.
    param([string]$MenuKey = '')
    if ($MenuKey) {
        $keys = @(Get-MenuChildKeys $MenuKey)
    } else {
        $inSubMenu = @{}
        foreach ($k in $script:Catalog.Keys) {
            if ((Get-ToolType $script:Catalog[$k]) -eq 'menu') {
                foreach ($child in @(Get-MenuChildKeys $k)) { $inSubMenu[$child] = $true }
            }
        }
        $keys = @($script:Catalog.Keys | Where-Object { -not $inSubMenu.ContainsKey($_) })
    }

    $groups = [ordered]@{}
    foreach ($key in $keys) {
        if ((Get-Prop $script:Catalog[$key] 'Show' $true) -eq $false) { continue }     # hidden helper entries
        $g = [string](Get-Prop $script:Catalog[$key] 'Group' 'Tools')
        if (-not $groups.Contains($g)) { $groups[$g] = New-Object Collections.Generic.List[string] }
        $groups[$g].Add($key)
    }
    return , $groups
}

function Show-Dashboard {
    # Draws the main menu, or the sub-menu of the entry named by -MenuKey.
    # Inside a sub-menu the entries are numbered 1, 2, 3 ... in the order shown (the number is what you type).
    param([string]$MenuKey = '')
    if ($script:UseVT) { [void](Enable-VirtualTerminal) }       # some hosts reset it between prompts
    Clear-Host
    Write-Banner

    $state = 'list: {0}' -f $script:CatalogState
    if ($script:LocalCount -gt 0) { $state += ('  |  {0} local' -f $script:LocalCount) }
    Write-Themed ('  {0} tools  |  {1}  |  theme: {2}' -f $script:Catalog.Count, $state, $script:Config.Theme) 'Dim'

    if ($script:Notes.Count -gt 0) {
        Write-Host ''
        for ($i = 0; $i -lt $script:Notes.Count; $i++) { Write-StatusLine $script:Notes[$i].Message $script:Notes[$i].Kind }
    }
    if ($script:CatalogProblems -and $script:CatalogProblems.Count -gt 0) {
        Write-Host ''
        foreach ($problem in @($script:CatalogProblems | Select-Object -First 6)) { Write-StatusLine $problem 'Warn' }
        if ($script:CatalogProblems.Count -gt 6) { Write-Themed ('  ... and {0} more (see the log).' -f ($script:CatalogProblems.Count - 6)) 'Dim' }
    }
    if ($script:Catalog.Count -eq 0) {
        Write-Host ''
        Write-Themed '  No tools were loaded. Check the internet connection, then press R to try again.' 'Warn'
    }
    if ($MenuKey) {
        Write-Host ''
        Write-Themed ('  ' + [string]$script:Catalog[$MenuKey].Name) 'Accent'
    }

    $groups = Get-MenuLayout -MenuKey $MenuKey
    $script:MenuNumbers = @{}
    $number = 0
    $descWidth = [Math]::Max(0, $script:Width - 36)
    $anyUnpinned = $false
    foreach ($g in $groups.Keys) {
        Write-Host ''
        if (-not ($MenuKey -and $groups.Count -eq 1)) { Write-Themed ('  ' + $g.ToUpper()) 'Group' }   # a sub-menu with one group needs no heading
        foreach ($key in $groups[$g]) {
            $t = $script:Catalog[$key]
            $number++
            $tag = $key
            if ($MenuKey) { $tag = [string]$number; $script:MenuNumbers[$tag] = $key }

            $mark = ' '
            $kind = Get-ToolType $t
            if ($script:Config.VerifyHashes -and $kind -ne 'group' -and $kind -ne 'menu' -and -not (Get-Prop $t 'Sha256')) { $mark = '*'; $anyUnpinned = $true }
            $label = [string]$t.Name
            if ($kind -eq 'menu') { $label += ' >' }                       # a sub-menu opens another screen
            $desc = [string](Get-Prop $t 'Desc' '')
            if ($t.Origin -eq 'local') { $desc = ('(local) ' + $desc).Trim() }

            Write-Host '  ' -NoNewline
            Write-Themed $mark 'Warn' -NoNewline
            Write-Themed (Format-Cell ('[{0}]' -f $tag) 5) 'Accent' -NoNewline
            Write-Themed (Format-Cell $label 22) 'Text' -NoNewline
            if ($descWidth -gt 8) { Write-Themed (Format-Cell $desc $descWidth).TrimEnd() 'Dim' -NoNewline }
            Write-Host ''
        }
    }

    Write-Host ''
    if ($MenuKey) { Write-Themed '  [R] Reload   [T] Theme   [W] Window   [0] Back' 'Group' }
    else          { Write-Themed '  [R] Reload   [T] Theme   [W] Window   [0] Exit' 'Group' }
    if ($anyUnpinned) { Write-Themed '  * runs without a hash check (no Sha256 pinned)' 'Dim' }
    if ($MenuKey) { Write-Themed '  Type a number, or several separated by commas (example: 1,3)' 'Dim' }
    else          { Write-Themed '  Type a key, or several separated by commas (example: F or 1)' 'Dim' }
    Write-Host ''
}

function Show-ConsoleSelection {
    # The text-menu version of the one-click tick-list (the window shows the same list with tick-boxes).
    param([string]$GroupKey)
    $options = @(Get-OneClickOptions $GroupKey)
    if ($options.Count -eq 0) { return $false }
    $ticked = @{}
    for ($i = 0; $i -lt $options.Count; $i++) { $ticked[$i] = [bool]$options[$i].Checked }
    $descWidth = [Math]::Max(0, $script:Width - 42)

    while ($true) {
        Clear-Host
        Write-Banner
        Write-Host ''
        Write-Themed ('  ' + [string]$script:Catalog[$GroupKey].Name + '  -  choose what to run') 'Accent'
        $lastGroup = $null
        for ($i = 0; $i -lt $options.Count; $i++) {
            $o = $options[$i]
            if ($o.Group -ne $lastGroup) { Write-Host ''; Write-Themed ('  ' + ([string]$o.Group).ToUpper()) 'Group'; $lastGroup = $o.Group }
            $box = '[ ]'; $role = 'Dim'
            if ($ticked[$i]) { $box = '[x]'; $role = 'Good' }
            Write-Host '  ' -NoNewline
            Write-Themed (Format-Cell ('[{0}]' -f ($i + 1)) 5) 'Accent' -NoNewline
            Write-Themed ($box + ' ') $role -NoNewline
            Write-Themed (Format-Cell ([string]$o.Name) 24) 'Text' -NoNewline
            if ($descWidth -gt 8) { Write-Themed (Format-Cell ([string]$o.Desc) $descWidth).TrimEnd() 'Dim' -NoNewline }
            Write-Host ''
        }
        $count = @($ticked.Values | Where-Object { $_ }).Count
        Write-Host ''
        Write-Themed ('  Type numbers to tick / untick (example: 1,3)   [A] all   [N] none   [D] defaults') 'Group'
        Write-Themed ('  [S] or ENTER = start the {0} ticked tools   [0] = cancel' -f $count) 'Group'
        Write-Themed '  > ' 'Accent' -NoNewline
        $raw = Read-Host
        if ($null -eq $raw) { return $false }
        $raw = $raw.Trim()
        if ($raw -eq '0') { return $false }
        if ($raw -eq '' -or $raw -ieq 'S') {
            $keys = @(for ($i = 0; $i -lt $options.Count; $i++) { if ($ticked[$i]) { $options[$i].Key } })
            if ($keys.Count -eq 0) { continue }
            $script:Notes.Clear()
            [void](Invoke-ToolSelection -GroupKey $GroupKey -Keys $keys)
            return $true
        }
        foreach ($token in @($raw -split '[,\s]+' | Where-Object { $_ })) {
            if ($token -ieq 'A') { for ($i = 0; $i -lt $options.Count; $i++) { if (-not $options[$i].Pick) { $ticked[$i] = $true } } }   # choices with a "Pick" name (Office) stay as they are
            elseif ($token -ieq 'N') { for ($i = 0; $i -lt $options.Count; $i++) { $ticked[$i] = $false } }
            elseif ($token -ieq 'D') { for ($i = 0; $i -lt $options.Count; $i++) { $ticked[$i] = [bool]$options[$i].Checked } }
            elseif ($token -match '^\d+$') {
                $n = [int]$token - 1
                if ($n -ge 0 -and $n -lt $options.Count) {
                    $ticked[$n] = -not $ticked[$n]
                    if ($ticked[$n] -and $options[$n].Pick) {                         # alternatives (Office versions): ticking one unticks the others
                        for ($j = 0; $j -lt $options.Count; $j++) { if ($j -ne $n -and [string]$options[$j].Pick -eq [string]$options[$n].Pick) { $ticked[$j] = $false } }
                    }
                }
            }
        }
    }
}

function Switch-Theme {
    # Console menu: [T] moves to the next theme in config.json.
    $names = @()
    if ($script:Config.Themes) { $names = @($script:Config.Themes.PSObject.Properties | ForEach-Object { $_.Name }) }
    if ($names.Count -eq 0) { return }
    $index = [Array]::IndexOf($names, (Resolve-ThemeName ([string]$script:Config.Theme)))
    $next = $names[($index + 1) % $names.Count]
    $script:Config = Merge-Config $script:Config ([pscustomobject]@{ Theme = $next })
    Initialize-Theme
    Write-Status ('Theme: {0}' -f $next) 'Good'
}

function Start-Menu {
    # One menu screen: the main menu, or a sub-menu (-MenuKey) that the person can leave with 0.
    param([string]$MenuKey = '', [int]$Depth = 0)
    while ($true) {
        Show-Dashboard -MenuKey $MenuKey
        Write-Themed '  > ' 'Accent' -NoNewline
        $raw = Read-Host
        if ($null -eq $raw) { return }
        $raw = $raw.Trim()
        if ($raw -eq '')  { continue }
        $script:Notes.Clear()                                         # new command: forget the previous results
        if ($raw -eq '0') { return }                                  # main menu: exit - sub-menu: back
        if ($raw -ieq 'T') { Switch-Theme; continue }
        if ($raw -ieq 'W') {                                          # open the window version
            [void](Start-GuiIfPossible -ReturnToConsole)
            if ($script:GuiFallbackReason) { Write-Status ('Window did not open. Reason: ' + $script:GuiFallbackReason) 'Warn' }
            continue
        }
        if ($raw -ieq 'R') {
            Import-AllTools
            if ($MenuKey -and -not $script:Catalog.Contains($MenuKey)) { return }
            continue
        }

        $keys = @($raw -split '[,\s]+' | Where-Object { $_ } | ForEach-Object { $_.ToUpper() })
        foreach ($typed in $keys) {
            $k = $typed
            if ($MenuKey -and $script:MenuNumbers.ContainsKey($typed)) { $k = $script:MenuNumbers[$typed] }   # sub-menu: numbers
            $entry = $script:Catalog[$k]
            if ($entry -and (Get-ToolType $entry) -eq 'menu') {
                if ($Depth -lt 4) { Start-Menu -MenuKey $k -Depth ($Depth + 1) }
                continue
            }
            if ($entry -and (Get-ToolType $entry) -eq 'group' -and @(Get-OneClickOptions $k).Count -gt 0) {
                [void](Show-ConsoleSelection $k)                              # same tick-list as the window
                continue
            }
            [void](Invoke-ToolByKey -Key $k)
        }
    }
}

function Start-GuiIfPossible {
    # Loads Gui.ps1 (the window version of the menu) and shows it. Returns $true when the window was shown and closed.
    # $false means "no window" - either it could not open (the reason is kept in $script:GuiFallbackReason) or the
    # person pressed "Text menu" in it. Either way the text menu is used.
    param([switch]$ReturnToConsole)
    $script:GuiFallbackReason = ''
    $script:GuiSwitchToConsole = $false
    try {
        if ([Threading.Thread]::CurrentThread.GetApartmentState() -ne 'STA') { $script:GuiFallbackReason = 'PowerShell is not running in single-thread (STA) mode'; return $false }
        $text = Get-RemoteText -Urls @(Expand-Vars ([string]$script:Config.GuiUrl)) -Retries 2
        if ($text) { Save-Cache 'Gui.ps1' $text } else { $text = Read-Cache 'Gui.ps1' }
        if (-not $text) { $script:GuiFallbackReason = ('Gui.ps1 could not be downloaded from ' + (Expand-Vars ([string]$script:Config.GuiUrl))); return $false }
        . ([scriptblock]::Create($text))
        $opened = [bool](Show-GuiMenu)
        if ($script:GuiSwitchToConsole) { Set-ConsoleVisible $true; $script:GuiSwitched = $true; return $false }      # "Text menu" button
        if ($ReturnToConsole) { Set-ConsoleVisible $true }
        if (-not $opened -and -not $script:GuiFallbackReason) { $script:GuiFallbackReason = 'the window could not be built (see the log)' }
        return $opened
    } catch {
        $script:GuiFallbackReason = $_.Exception.Message
        Write-Log ('Window failed: ' + $_.Exception.Message) 'ERROR'
        Set-ConsoleVisible $true
        return $false
    }
}

function Start-Dashboard {
    $ProgressPreference = 'SilentlyContinue'      # the progress bar makes downloads many times slower in PowerShell 5.1
    Enable-Tls

    # Run as administrator once, before anything else, so every tool started from here is already elevated
    # (one UAC prompt, not one per tool) and nothing is downloaded twice.
    if ($script:RequireAdmin -and -not $env:BLUESETUP_NOADMIN -and -not (Test-IsAdmin)) {
        Write-Host 'Opening an administrator window...'
        if (Request-Admin) { return }
        Write-Host 'Administrator rights were not granted - continuing without them. Some tools may ask again.' -ForegroundColor Yellow
    }

    # Start every download right away; they run while the rest of PowerShell warms up.
    $base = [string]$script:Defaults.Vars.Base
    Start-TextPrefetch -Urls @($script:ConfigUrl, ($base + '/tools.json'), ($base + '/extra.json'), ($base + '/Gui.ps1'))
    if (-not $env:BLUESETUP_CONSOLE) { Initialize-WpfAssemblies; Set-ConsoleVisible $true }   # (the second call just prepares the console helper)

    Initialize-AppFolder
    Write-Log '--- dashboard started ---'
    $script:Config = Get-Config
    Set-Vars
    Import-AllTools

    try {
        # The window version first (Ui = "gui" in config.json). BLUESETUP_CONSOLE=1 forces the text menu.
        if (([string]$script:Config.Ui).ToLower() -ne 'console' -and -not $env:BLUESETUP_CONSOLE) {
            if (Start-GuiIfPossible) { return }
        }

        Initialize-Theme
        Initialize-Console
        if ($script:GuiFallbackReason) { Write-Status ('Window did not open - text menu used. Reason: ' + $script:GuiFallbackReason) 'Warn' }
        elseif ($script:GuiSwitched) { Write-Status 'Text menu. Press W to open the window again.' 'Good' }

        # Optional hands-free start:  $env:BLUESETUP_RUN = 'F'; irm <link> | iex   (or "AutoRun" in config.json)
        $auto = [string]$env:BLUESETUP_RUN
        if (-not $auto) { $auto = [string]$script:Config.AutoRun }
        $auto = $auto.Trim().ToUpper()
        if ($auto -and $script:Catalog.Contains($auto) -and (Get-ToolType $script:Catalog[$auto]) -ne 'menu') {
            [void](Invoke-ToolByKey -Key $auto)
        }
        Start-Menu
        Write-Host ''
        Write-Themed '  Goodbye!' 'Good'
        Start-Sleep -Milliseconds 600
    }
    finally {
        Restore-Console
        try { Remove-Item -LiteralPath $script:WorkDir -Recurse -Force -ErrorAction SilentlyContinue } catch { }
        Write-Log '--- dashboard closed ---'
    }
}

Start-Dashboard
