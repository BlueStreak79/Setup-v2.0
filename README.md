# Blue's Setup (v2.0)

Open PowerShell on a freshly installed Windows 10 or 11 and run (point your short link at the Run.ps1 link below):

    irm https://github.com/BlueStreak79/Setup-v2.0/raw/refs/heads/main/Run.ps1 | iex

Nothing stays on the PC: every file goes to a temp folder, runs from there, and is deleted when you close the menu.
The menu asks for nothing except the key you type. No "press ENTER" screens: results are shown under the banner.

## Menu

    F  One-click setup   Ninite + Microsoft 365 + silent debloat + settings + OEM activation, all at once
    1  Setup             Winget, Ninite, Settings (all / choose), Activate Windows (OEM key)
    2  Office            365, 2024, 2021, 2019, 2016, 2013
    3  Tweaks            Win11Debloat, Chris Titus utility
    4  Diagnostics       LCDtest, Camera, AquaKeyTest, MemTest64, BatteryInfoView, OemKey, ShowKeyPlus, lusrmgr
    I  System information

Type a key and press ENTER. Several at once: `365,24`. Inside a sub-menu `0` goes back; in the main menu `0` exits; `R` reloads the lists.

## Files in the repo root

| File | What it is |
|---|---|
| Run.ps1 | menu and engine - rarely edited |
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

- Tools with a `*` in the menu have no hash pinned (Office 2013/2016/2019/2021 until you pin them, and the two web tools whose authors change them).
  Put those .exe files in the folder next to Update-ToolHashes.ps1 and run it once to pin them.
- Debloat in the one-click setup runs Win11Debloat with `-RunDefaults -Silent`; change entry `Y2`'s `Args` for something milder.
- Logs: `C:\ProgramData\BlueSetup\logs`.
