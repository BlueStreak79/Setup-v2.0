# Blue's Setup (v2.0)

Open PowerShell on a freshly installed Windows 10 or 11 and run:

    irm bit.ly/bluset2 | iex

(The short link points to this address, so it never needs changing when files are updated:)

    irm https://github.com/BlueStreak79/Setup-v2.0/raw/refs/heads/main/Run.ps1 | iex

A window opens (or the text menu - see below). Nothing stays on the PC: every file goes to a temp folder and is deleted when you close it.

## Where to add things (the short version)

| I want to ... | Edit this file | What to do |
|---|---|---|
| add a tool to a menu | extra.json | `"Menus": [ { "Name": "Office", "Tools": [ { ...your tool... } ] } ]` - use the menu's exact Name |
| start my own menu | extra.json | use a new menu Name |
| change a built-in tool | tools.json | open the menu block, change its tool block |
| choose what one-click ticks by default | tools.json / extra.json | `"OneClick": true` on the tool (and `"Step": 1`, `2`, `3` ... for the order: a step starts when the one before it has finished; tools in the same step start together). `"Step"` also works on a tool that is not ticked by default: it starts in that step when someone ticks it. Give several tools the same `"Pick": "name"` (the Office versions use `"office"`) to make them alternatives: ticking one unticks the others |
| change the default theme | config.json | `"Theme": "Gold"` or `"Theme": 12` (number = position in the Theme menu) |
| move the repo / change links | config.json | change `Vars` |
| switch window <-> text menu | config.json | `"Ui": "gui"` or `"Ui": "console"` |
| where Live activity sits | config.json | `"ActivityPosition": "Right"` (or Left, Bottom, Hidden) - also in the 3-line menu |
| how much PC detail shows under the title | config.json | `"InfoBar": "Compact"` (or Full, Hidden) - also the Details button at the top and the 3-line menu |

Start from **extra.example.json**: rename it to extra.json. (If you already have an extra.json with your own tools, keep it - the older "one block per key" layout still works.)

A tool needs only four things:

    { "Id": "MYTOOL", "Name": "My tool", "Type": "exe", "Url": "{Apps}/mytool.exe" }

`Type` is exe, ps1, cmd or web (web = a script that runs straight from a link). Optional: `Desc`, `Group` (a heading inside the menu), `Args`, `Sha256`, `Hidden`, `Enabled`, `Windows` ("10" or "11"), `MinBuild`/`MaxBuild`, `OneClick`, `Step`, `Pick`, `OneClickArgs`, `InOneClick`.

**If a tool does not show up**, the Live activity panel (window) or the top of the text menu now tells you why - for example "extra.json is not valid JSON" or "entry X has no Url". `"Enabled": false` is only for hiding a tool; you never need `"Enabled": true`.

## Menus

The main screen: **F** one-click setup, **1-4** the menus, **I** system information, **D** disk health. Inside a menu the tools are numbered 1, 2, 3 ... automatically - type the number. Menus are numbered by their order in tools.json.

## The window

- **3-line menu (top right):** switch to the text menu, reload the tool lists, open the log folder, move the Live activity panel (Right / Left / Bottom / Hide), clear it, and pick a theme (30, numbered).
  The panel's edge can be dragged to make it bigger or smaller; the **Move** button on the panel cycles its position.
- **Title bar:** this PC's model, serial, CPU, RAM, storage, graphics and Windows version with a small copy icon beside the serial number (the full **Copy all** is on the System information page). It also shows the processor's code name (for example Comet Lake, Tiger Lake, Zen 4). The quick facts appear first, memory / drives / graphics a moment later.
- **Live activity** is a plain, fast PowerShell-style log (a text box, so it stays quick even when a tool prints a lot) of everything that runs: the commands started, steps, process IDs and whatever the PowerShell tools print. PowerShell tools run hidden - this panel is where you watch them.
- **One-click setup** opens a tick-list: every tool, one section per menu, your defaults pre-ticked. Untick, tick extras, press Start (or "Run defaults now"). **Settings: choose** shows each Windows setting as a tick-box.
- **Slow or busy PC:** the window runs at a slightly higher priority than its helpers, and the helpers start one at a time after the window is on screen. If a PC is very slow, set `"WarmHelper": false` in config.json.
- **Speed:** a helper PowerShell is kept loaded and waiting (and starts downloading the one-click tools), so a click starts a tool at once. Tool files are fetched without waiting for GitHub's cache; a changed file is detected by its hash and downloaded fresh.
- Every click runs outside the window, so the window cannot freeze. If the window cannot open, the text menu starts and says why.

The menu button in the top right folds from three bars into a cross while the menu is open. Inside the menu, the PC details (a 3-way switch), the layout and the alerts (on/off switches) are toggle switches with a sliding knob; the Live activity panel position uses the arrow pad.

## The text menu (same lists, same numbering)

Same menus, numbers and one-click tick-list (type numbers to tick/untick, A all, N none, D defaults, S start). `T` next theme, `W` open the window, `R` reload, `0` back/exit. Force it with `"Ui": "console"` or `$env:BLUESETUP_CONSOLE = '1'`.

## If the window ever feels slow

The window times its own work and writes any slow moment to the log as a `PERF:` line. Show them with:

    Select-String -Path C:\ProgramData\BlueSetup\logs\*.log -Pattern 'PERF'

## Safety net

Downloads are retried, can have backup links and are cached; files with a `Sha256` are checked before running (run Update-ToolHashes.ps1 after changing one - for extra.json: `.\Update-ToolHashes.ps1 -CatalogFile extra.json`). Logs: `C:\ProgramData\BlueSetup\logs`.

## Tweaks menu: Windows Update, Defender and Take Ownership

Each of these is a small standalone script in `scripts/` with its own cards in the Tweaks menu (cards are grouped under a heading). All of them need administrator rights, print `[OK]` / `[WARN]` / `[ERROR]` lines in Live activity, and none of them is part of the one-click list unless you turn that on.

**Windows Update** (`WindowsUpdate.ps1 -Mode ...`). The modes can be combined, and **Update: back to normal** undoes every one of them.

| Card | `-Mode` | What it does |
|---|---|---|
| Update: show status | `Status` | Shows what is set now. Changes nothing |
| Update: check now | `CheckNow` | Opens Windows Update and starts a check. Changes no setting |
| Update: keep this version | `Security` | Stays on this Windows version: security fixes keep coming, no big new version |
| Update: delay | `Delay` | New versions wait 365 days, quality updates wait 30 days |
| Update: ask first | `Ask` | Windows asks before it downloads or installs anything |
| Update: no auto restart | `NoRestart` | No restart by itself while someone is signed in |
| Update: no drivers | `Drivers` | Windows Update stops offering drivers |
| Update: stop, Store works | `Block` | No automatic updates; the Microsoft Store, Defender and winget keep working (the services stay on manual) |
| Update: stop completely | `BlockAll` | Hard block: the update services are disabled, so the Store and app installs fail |
| Update: back to normal | `Restore` | Removes every setting above and puts the services back as they were |

The scripts use the standard Windows Update policy keys under `HKLM\SOFTWARE\Policies\Microsoft\Windows\WindowsUpdate`. The original start type of each update service is remembered in `HKLM\SOFTWARE\BlueSetup\WindowsUpdate` so Restore puts it back exactly. Windows can re-enable some update scheduled tasks by itself after a feature update.

**Defender** (`Defender.ps1 -Mode Status|Off|On`). **Defender OFF** and **Defender ON** switch real-time protection. If Tamper Protection is on, Windows refuses; the script says so and opens the Windows Security page. It never tries to bypass Tamper Protection. On Home, the **DEFENDER** tile shows the live state (read every couple of seconds, with the Tamper Protection state) and has an on/off switch that runs the same two tools. The switch always shows what Windows reports, and is greyed out when the PC is not run as administrator or another antivirus is in charge. In `tools.json` the two cards are ticked in the one-click list as step 1 (off) and step 2 (on); change `"OneClick"` or `"Step"` to suit.

**Take Ownership** (`TakeOwnership.ps1 -Mode Status|Add|Remove`). Adds or removes the "Take Ownership" entry in the right-click menu of files and folders. Remove also clears copies of the entry made by other tools, but only entries whose menu text is exactly "Take Ownership".

## Disk health (menu, or the D key)

A themed page with one card per drive. It is read in the background when you open the page (nothing runs at start-up, and nothing is ever written to a drive). Each card shows a verdict (Good, Fair, Poor, Bad) with a percentage, the reasons in plain words, the temperature, hours powered on, life left, data written and read, power cycles and unsafe shutdowns, and a button that opens the full SMART table.

- **SATA drives:** the SMART table that Windows exposes (reallocated, pending and uncorrectable sectors, spin retries, wear and so on), with the drive's own failure limits and the "drive predicts failure" flag.
- **NVMe drives:** the NVMe health log asked straight from the drive (percentage used, spare capacity, media errors, critical warnings, data units written and read, unsafe shutdowns).
- **Everything else:** Windows' own storage counters and health status. USB cases and RAID controllers often hide the data; the card then says so and shows only the basic status.
- **The percentage is an estimate:** it is made by this tool from the rules in `Get-DiskScore` (inside `Gui.ps1`), so it is not the same number as another disk program shows. It is not a performance score, and there is no surface scan.

The Home Disks tile (click it) lists the drive verdicts once the page has been read, and the handover report includes them. If the page was never opened, the report says "not checked yet".

## Windows build check

Home shows a **Windows build** tile, and the Version chip in the title bar gets an arrow when a newer build exists. The newest build numbers for Windows 10 and Windows 11 come from `windows-builds.json`, which the workflow `windows-builds.yml` rebuilds every day from Microsoft's release-health pages (the file is then used by every PC, so nothing is stored on the PC). `config.json` has the link as `"BuildList"`. Preview versions that are not an upgrade path (for example 26H1) are left out of "newest Windows 11".

## Network menu (NetDoctor.ps1)

`NetDoctor.ps1` is switch-driven and never asks questions: `-Report`, `-AutoFix`, `-QuickRepair`, `-FullRepair`, `-SpeedTest`, `-DnsCloudflare`, `-Sfc`, `-Dism` and more (see the top of the file). The Network menu has ready cards for the common jobs and a tick-list ("Network doctor: choose") for any mix. Run it with no switch and it only shows the connection report. To add your own card, copy one of the Network entries in tools.json and change `Args`.

The speed test downloads Ookla's official CLI to temp and removes it afterwards. It prints the zip's SHA-256; to refuse any other file, add `-SpeedtestSha256 <that value>` to the `Args` of the speed-test entries in tools.json.

In the window nothing waits for ENTER: `KeepOpen` only affects the text menu. Scripts started from the window are waited for, so Live activity and the progress bar show the real start and end.

## A tool that opens its own window (a GUI script)

A `ps1` or `web` tool is normally run hidden and its output is shown in Live activity. A script that shows its own form (for example a debloater GUI) needs `"Visible": true` in its tools.json entry, otherwise its window never appears. Such a tool is only started: the one-click setup and Live activity do not wait for it to be closed. Use short Ids without spaces, for example `"Id": "DEBLOAT10"`. A tool that must run by itself in the one-click setup has to be one that needs no clicks.

A `web` tool can carry a `"Patch"` list that mends a known bug in a script you do not own, without copying it: `"Patch": [ { "Find": "text in the script", "Replace": "text to use instead" } ]` (one line each). It is applied to the downloaded text just before it runs; if the text is not found (the author fixed it) nothing changes. The Sycnex debloater uses one: its "Remove all bloatware" button crashed with "Quantifier {x,y} following nothing" because the author left `*Nvidia*` (a wildcard, not valid in a regular expression) in the keep-list; the patch makes it `Nvidia`. A second patch turns a call to a function the author forgot to include (`FixWhitelistedApps`, which only re-adds apps the keep-list already protects) into a harmless `$null`.

The speed test shows a live progress bar for ping, download and upload: in the window it sits in a strip under the Live activity log, in the text menu it redraws in place. If the Ookla CLI sends no progress events, a spinner is shown and the result appears at the end.

## Folders

```
Run.ps1, Gui.ps1            the launcher and the window (these two stay at the top, so the short link keeps working)
config.json, tools.json,    settings and tool lists (extra.json is yours)
extra.json, extra.example.json
Update-ToolHashes.ps1       local hash updater (the GitHub Action does the same online)
scripts/                    the helper scripts: NetDoctor, OemActivate, Settings, SystemInfo, Winget, WindowsUpdate, Defender, TakeOwnership
apps/                       the programs: Ninite, the Office installers, LCDtest, MemTest64 ...
docs/                       notes and charts
.github/workflows/          pin-hashes.yml (keeps the pinned hashes right); apps-index.yml (app list, weekly); windows-builds.yml (newest Windows builds, daily)
.github/scripts/            the Python helpers those workflows run
```

Tool links use `{Scripts}` and `{Apps}`, which `config.json` points at `scripts/` and `apps/`. To move a folder later, change those two lines and nothing else. A link to a file at the top of the repository uses `{Base}/name`.

## Keyboard

The whole window works without a mouse. Press F1 in the window for this list.

| Keys | What they do |
|---|---|
| 1 - 9 | Start the numbered card with that number (type two digits for 10 and up) |
| Tab / Shift+Tab | Move to the next / previous button |
| Arrow keys | Move around the buttons and tick-boxes |
| Enter or Space | Press the button (Space also ticks a box; Enter ticks too) |
| Ctrl+1 - 9 | Open the entries on the left (Ctrl+1 is Home) |
| F6 | Jump between the left list and the page |
| Esc or Backspace | Back |
| H | Home |
| F5 | Refresh the Home checks |
| M | Open the menu |
| Ctrl+A / Ctrl+N / Ctrl+D | On a tick list: select all / none / defaults |
| Ctrl+Enter | On a tick list: Start |
| R | Retry the items that failed |
| K | Open the post-setup checklist |
| L | Open the System Check |
| C | Compact / comfortable layout |
| / or Ctrl+F | Search all tools (the magnifier in the title bar expands). On the Apps tab it opens the winget search instead |
| N | Notifications: finished tools pop up for 3 seconds, then are kept in this list (it has a Clear all button) |
| I | System information, inside the window |
| E (or Ctrl+E) | Open the Extra tab (your own tools from extra.json); its button on the left shows the letter E |

A bright ring shows which button has the keyboard focus. It only appears while you use the keyboard, not after a mouse click.

The HARDWARE row on Home shows the total storage (SSD / HDD / NVMe), the memory, the display and the drive slots. Windows can see every disk and every memory module, so the storage numbers are exact. It cannot see an empty SATA or M.2 socket; for those it shows what the BIOS lists, and says "not listed by this BIOS" when the BIOS lists nothing.

**RAM slots on laptops:** a laptop BIOS often lists more memory slots than the board really has (for example 4 on a laptop with one soldered module and one free slot), and soldered memory is not a slot at all. So on a laptop the tile no longer claims an "empty" count: it says how many modules are fitted, marks soldered ones, and tells you to check the memory cover for a free slot. Desktops still show "x of y slots used".

**Display tile:** resolution with its common name (Full HD, 4K ...), the screen's shape and size in inches, the refresh rate now (the most frames per second the screen can show, so it doubles as the FPS limit), the other refresh rates the screen offers (60 / 144 Hz ...), the scaling percentage, colour depth and the graphics chip. The list of rates is read once in the background, only while nothing else is running, so it never slows a setup; if Windows cannot list them, the tile says so instead of waiting. Click the tile for the full list.

## Home dashboard

The window opens on a Home page that behaves like a small Task Manager.

- **LIVE tiles** update in place every second, with a 60-second graph: CPU (percentage, speed, cores, process count), Memory (used, type and speed, slots), Disk (activity of all disks together, plus space on every fixed or removable drive, with each disk's type and health on hover), Network (download and upload speed on one graph, local and public IP address, internet check) Battery (percentage, charging state, time left, type and health in one tile) and Defender (real-time protection on or off, Tamper Protection, with a switch to turn it on or off). A desktop PC shows "None" for the battery.
- **CHECKS** (Windows licence, winget, pending restart) are read by a helper in the background. **Refresh** reads them again, and they also refresh after every tool finishes.
- **Needs attention** appears only when something is wrong, with fix buttons (for example "Auto fix connection" when there is no internet).
- **Quick start** buttons and a list of what has run in this session.

CPU, disk activity, network speed and the public IP address (looked up from api.ipify.org, every 5 minutes at most) come from a small background helper that runs only while Home is open, at low priority, and stops when you leave the page or close the window. On a Windows that is not in English the helper may not find the counters; the other tiles still work. The **Home** button returns to the page. To open on the first category instead, set `"StartPage": "Menu"` in config.json.

### Click a tile for details

Every tile on Home opens a small pop-up with the details when you click it: the disks with their health, each memory module, the battery with its charge cycles, the missing drivers with their VEN / DEV numbers, the addresses of the network, and so on. Esc closes it.

### Battery cycles and missing drivers

The battery tile adds the number of charge cycles when the battery reports them (many do not). The Drivers tile counts devices that Windows has no working driver for (disabled and disconnected devices are not counted). The count also appears under "Needs attention" with a button for Device Manager.

### Post-setup checklist

Home, Quick start, "Post-setup checklist" (or the K key). It shows the licence, Windows updates waiting, restart, drivers, antivirus, BitLocker, internet, winget, free space on the system drive, battery health, power plan, time zone, default browser and the PC name. The list fills in as the answers arrive; Windows Update is the slow one and is read in the background, so the window stays quick. BitLocker needs the window to run as administrator.

### Retry failed items

When a tool fails inside the one-click setup (or on its own), it is remembered. "Needs attention" then shows "Retry failed", and the R key does the same: only the failed items run again, not the whole list. A tool that works the second time drops off the list. (This needs the new Run.ps1 and Gui.ps1 together.)

### Handover report

Home, Quick start: "Copy report" copies a report, "Save report..." saves it as a text file (pick the Desktop or a USB stick). It holds the PC details, storage, memory and slots, battery, the checklist, what ran in this session and what failed. Nothing is written until you press the button.

### Alerts and compact layout

When a job that ran 8 seconds or longer finishes, a sound plays and, if the window is in the background, the taskbar button turns green (all fine) or red (something failed) until you click the window. Switch it off with `"Alerts": "Off"` in config.json or in the 3-line menu. `"Compact": true` (or the C key, or the menu) gives smaller cards without descriptions and a tighter left list.

### Pictures

Every entry in the setup has a small picture next to its name: the left list, the tab titles, the category pages, the tick-lists, the Home tiles (also the live ones) and Quick start buttons, the top-right menu and the System Check. They are sharp vector icons (Material Design Icons, Apache-2.0; see `THIRD-PARTY-NOTICES.md`) built into `Gui.ps1`, so nothing extra is downloaded for them and they follow the theme colour. The picture is chosen from the entry's name (a wifi symbol for network tools, a battery for power, a chip for the processor and so on); a name with no match gets a small dot.

To choose the picture yourself, add an `"Icon"` field to an entry in `tools.json` or `extra.json`, for example `"Icon": "key"`. Names you can use: home, apps, check, checklist, report, save, key, driver, refresh, update, broom, shield, doc, web, wifi, battery, disk, ram, cpu, screen, camera, sound, keyboard, bluetooth, printer, user, zip, pdf, media, game, remote, log, theme, console, tweak, diag, rocket, temp, folder, laptop, desktop, touchpad, ports, search, windows, download, dot.

**Apps (winget):** each app tile shows the app's own icon, taken from the app's website (through Google's favicon service) and loaded in the background. Until it arrives, or when the PC is offline or no icon is found, the tile keeps its coloured letter. Common apps have a fixed website in the code. For any other app the website is read from winget itself (the Homepage line in the app's details), in the background, a few apps at a time, for that session; no more guessing from the publisher name. Set `"AppIcons": "Off"` in `config.json` to switch this off.

**Faster search (online, nothing saved on the PC):** every PC is new, so the speed-up lives on GitHub, not on the PC. The workflow `Build app list` (`.github/workflows/apps-index.yml`) runs every Monday, and on demand from the Actions tab (Build app list, Run workflow). It reads winget's own list of apps and writes `apps-index.tsv` into the repository: every app's id, its name and its website. The Apps tab downloads that one file in the background when it opens, and a search is then answered instantly from it, with no winget call at all. Searching the same words a second time asks winget live, to catch anything newer. If the file is not there yet, or an app is not in it, the tab asks winget, using only winget's own list (`"AppsSource": "winget"`; `"all"` adds the Store) for at most 30 rows. winget's list is also brought up to date in the background when the tab first opens. Nothing is written to the PC: what a live search finds is only kept in memory for that session.

**App icons from the same list:** the website in `apps-index.tsv` is where each tile's icon comes from. The first build looks up the websites of the apps in your own lists first (`winget-apps.json`, `my-apps.json`), then up to 3000 more per run, so the list becomes complete over a few runs. An app with no website there is looked up live with `winget show` (a few at a time, in the background) and keeps its coloured letter until then. Set `"AppIcons": "Off"` in `config.json` to switch icons off, or empty `"AppIndex"` to stop using the online list.

**Top-right menu (quick settings):** a row of six icon tiles, each with a hover text: the bell (alerts on or off; lit = on), the layout tile (lit = Compact, dim = Comfortable; the hover text explains both), clear the activity log, switch to the text menu, reload the tool lists and open the log folder. Below them: the PC details under the title as one control with three parts (Compact, Full, Hidden) - tap anywhere on the part you want. The same control sits in the title bar. Then the activity panel arrows (left, right, bottom, and the middle one hides it) and the theme list. The title bar (name with a blue settings cog, Windows line, administrator badge, PC detail tiles, Copy buttons, Back) has pictures too.

**Touch screens:** every list scrolls by dragging a finger on it, including on empty space, and a long press no longer opens a right-click menu.

**Colourful themes:** themes 26 to 29 (Colourful Candy, Sunrise, Ocean and Mint) are light and bright instead of dark, and 30 (Colourful Ocean Dark) is the dark twin of Colourful Ocean. A theme in `config.json` can add its own `Bg`, `Panel`, `Card` and `CardHover` colours; without them the backgrounds are the usual dark shades of its `Border` colour.

### System Check (pre-delivery test)

The "System Check" button in the left list (or the L key, or Quick start on Home) walks anyone through checking a PC or laptop, one step at a time, in plain words. The page has a progress bar on top, the list of steps on the left (each shows Works / Problem / Skipped / To do) and the current step on the right. Click any step to jump to it.

1. **Automatic check** (every test has a small picture next to its name) - Windows reads the machine by itself, tells a laptop from a desktop and words the page to match (on a desktop, a missing battery, Wi-Fi or Bluetooth is shown as information, not as a fault): model and serial, hard drives (SSD / HDD / NVMe) with health, wear, hours and temperature where the drive reports them, RAM, processor and graphics, Wi-Fi, Bluetooth and battery. A failing drive is marked FAIL.
2. **Screen** - full-screen colours to spot dead pixels (click for the next colour, Esc to finish).
3. **Keyboard** - an on-screen keyboard; every key you press turns green. It also shows the last key in big letters, the keys held together (a ghosting check), warns about a key that registers twice for one press, and lets you cross out keys the laptop does not have (click a key) or switch the numpad off with one button.
4. **Touchpad**, 5. **Camera** (opens the Windows Camera app), 6. **Speakers** (a tone in the left speaker, the right speaker, or both), 7. **Ports and charger**.

Each test step says what to do, what "fine" and "a problem" look like, then three buttons: **It works**, **There is a problem** and **Skip this test**. Skip is for a test that is not needed or that the customer does not want; it is listed as skipped in the report, not as a failure. "Skip all the rest" marks every unanswered test as skipped and jumps to the result. The last step is the result: counts for passed / problems / skipped / not done, the full list, "Copy the report" and "Save the report...". "Technical details" shows everything on one page (with Pass / Fail / Skip per line); "Guided test" goes back. If LCDtest, AquaKeyTest, Camera, MemTest64 or BatteryInfoView are in your menus, the detail page has buttons that start them.

### Listed twice

If two entries start the very same file with the same options (for example one in `tools.json` and one in `extra.json`), both stay in the menus. The Live activity log says which ones at start-up, and a one-click run starts that file only once.

### Apps (winget)

The "Apps (winget)" button in the left list (or the W key) is a small app store for missing programs.

- **Tiles:** every app is a tile with a coloured letter, its name and its id. Click a tile (or press Space or Enter) to pin it; a pinned tile shows a filled star. While installing, each tile shows Waiting, Installing, Installed or Failed, and the bar at the top shows the progress.
- **Search is behind the magnifier:** press the Search button (or / or Ctrl+F) and the search panel slides in; Esc or the x closes it. Type a name and press Enter; winget lists up to 30 results as tiles. Know the exact id (for example Google.Chrome)? Type it and press "Pin id" to pin it without searching.
- **Install together:** "Install pinned" (or Ctrl+Enter) installs everything pinned, one after the other, with progress in the Live activity panel. An app that is already installed counts as done. A failed app is remembered and "Retry failed" (R) runs only those again.
- **Your usual apps, every time:** pins last only while the window is open (nothing is saved on the PC). To keep your set, pin the apps, press "Save list...", and upload the saved file to your repository as `my-apps.json`. From then on those apps are pinned automatically each time the tab opens (you can still unpin any of them); they show under "My favourites". "Load list..." pins the apps of a saved list from a USB stick, and "Copy list" copies the list so you can paste it into the file on GitHub. The window cannot write to your repository itself, because that would need a sign-in.
- **The common list:** the categories under the tiles come from `winget-apps.json` in your repository (Category, then Id and Name for each app). Edit it on GitHub and the tab shows the change; the built-in list is used if the file cannot be loaded. `AppList` and `FavouritesList` in `config.json` point to the two files.

## Licence

Copyright (c) 2026 Mustafa Merchant. All rights reserved. The scripts, JSON files and documentation in this repository may be used as published, but may not be copied, modified, merged or published separately without written permission (see `LICENSE`). Programs made by other people (Ninite, winget, Ookla, Office, the tools in `Apps/` and so on) keep their owners' own terms; see `THIRD-PARTY-NOTICES.md`.
