# Blue's Setup (v2.0)

Open PowerShell on a freshly installed Windows 10 or 11 and run (point your short link at the Run.ps1 link below):

    irm https://github.com/BlueStreak79/Setup-v2.0/raw/refs/heads/main/Run.ps1 | iex

Nothing stays on the PC: every file goes to a temp folder, runs from there, and is deleted when you close the menu.
The menu asks for nothing except the key you type. No "press ENTER" screens: results are shown under the banner.

## The window

By default a window opens (`"Ui": "gui"` in config.json). Left: the one-click button, the categories and quick actions.
Right: the tools of the chosen category as cards numbered 1, 2, 3 ... in order - click one or press its number key.
Top right: the coloured dots change the theme instantly. Bottom: an activity log. Every click runs the tool in its own hidden PowerShell process, so the window can never freeze.
If the window cannot open for any reason, the text menu starts instead. Force the text menu with `"Ui": "console"` or `$env:BLUESETUP_CONSOLE = '1'`.

## The text menu


    F  One-click setup   Ninite + Microsoft 365 + silent debloat + settings + OEM activation, all at once
    1  Setup             Winget, Ninite, Settings (all / choose), Activate Windows (OEM key)
    2  Office            365, 2024, 2021, 2019, 2016, 2013
    3  Tweaks            Win11Debloat, Chris Titus utility
    4  Diagnostics       LCDtest, Camera, AquaKeyTest, MemTest64, BatteryInfoView, OemKey, ShowKeyPlus, lusrmgr
    I  System information

Type a key and press ENTER. Inside a sub-menu the entries are numbered 1, 2, 3 ... - type the number (several at once: `1,3`). `0` goes back (or exits from the main menu), `R` reloads the lists, `T` switches to the next theme.

## Files in the repo root

| File | What it is |
|---|---|
| Run.ps1 | the engine (downloads, checks, runs) and the text menu - rarely edited |
| Gui.ps1 | the window version of the menu (theme dots, numbered cards, activity log) |
| config.json | title, theme, link variables, list of tool lists, AutoRun |
| tools.json | the menu: one entry per tool |
| extra.json | YOUR entries, loaded after tools.json (same key = yours wins) |
| Winget.ps1, Settings.ps1, SystemInfo.ps1, OemActivate.ps1 | the scripts |
| the .exe files | Ninite, Office installers, diagnostic tools |
| Update-ToolHashes.ps1 | run on your PC after changing any file listed in tools.json |
| .gitattributes | keeps file bytes unchanged so the hash pins stay valid |

## Everyday jobs

- **Change what the one-click setup does:** copy the `F` entry into extra.json and edit `Items`.
  `[["C","365","Y2","Y1","K"]]` = one step, all five start together. `[["C","365"],["MY1"]]` = `MY1` starts only after both finished.
- **Add a tool to a sub-menu:** add the tool to extra.json, then copy the sub-menu entry (for example `1`) into extra.json and add the new key to its `Items`.
- **Start something automatically:** `"AutoRun": "F"` in config.json, or per launch:
  `$env:BLUESETUP_RUN = 'F'; irm <Run.ps1 link> | iex`
- **Colours:** `"Theme"` in config.json - Aurora, Sunset, Ocean, Cyberpunk, Mono.
- **Moved the repo:** change `Vars` in config.json (and the two links at the top of Run.ps1).
- **Backup link:** make a `Url` a list: `["main link", "backup link"]`.
- **Only for one Windows version:** add `"MinBuild": 22000` (Windows 11 only) or `"MaxBuild": 19045` (Windows 10 only) to an entry.
- **Changed a file:** run Update-ToolHashes.ps1, upload the file and tools.json together.

## Notes

- Tools with a `*` in the menu have no hash pinned (the two web tools (Win11Debloat and Chris Titus), whose authors change them).
  Put those .exe files in the folder next to Update-ToolHashes.ps1 and run it once to pin them.
- Debloat in the one-click setup runs Win11Debloat with `-RunDefaults -Silent`; change entry `Y2`'s `Args` for something milder.
- If the menu feels slow: the first start on a new PC compiles PowerShell helpers and Windows Defender scans every download once. Later steps are quicker.
- Logs: `C:\ProgramData\BlueSetup\logs`.
