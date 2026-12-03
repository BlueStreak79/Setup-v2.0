# Blue's Setup

Start it on a freshly installed Windows 10 or 11 (any PowerShell window):

    irm bit.ly/akashology | iex

Nothing is kept on the PC: every file is downloaded to a temp folder, used, and deleted when you close the menu.

## Files in the repo root

| File | What it is |
|---|---|
| Run.ps1 | the menu and engine - rarely edited |
| config.json | title, theme, link variables, list of tool lists |
| tools.json | the menu: one entry per tool |
| extra.json | YOUR entries (same format as tools.json), loaded after tools.json |
| Winget.ps1, Settings.ps1, SystemInfo.ps1, OemActivate.ps1 | the scripts |
| Ninite.exe, 365.exe, 24.exe and the diagnostic .exe files | the programs |
| Update-ToolHashes.ps1 | run on your PC after changing any file listed in tools.json |
| .gitattributes | keeps file bytes unchanged so the hash pins stay valid |

## One-click setup (key F)

Starts Ninite, the Office 365 installer, a silent debloat, the Windows settings and the OEM-key activation **at the same time**.
The order is defined in tools.json under `F` -> `Items`:

- `[["C","H","Y2","Y1","K"]]` = one step, all five start together.
- `[["C","H","Y2"],["X1"]]` = start three together, and start `X1` only after all three have finished (for example a step that needs an app Ninite installs).

To add your own entries: put them in `extra.json` and copy the `F` entry there with your keys added. The later file wins.

## OEM key activation (key K)

Reads the Windows key stored in the BIOS/UEFI, installs it and activates through Microsoft. Already activated: it stops. No key in the BIOS: a pop-up says **NO OEM KEY FOUND - activate manually**. Other problems (key for a different edition, no internet) also show a pop-up with the reason.

## Everyday jobs

- **Colours:** `"Theme"` in config.json - Aurora, Sunset, Ocean, Cyberpunk, Mono.
- **Moved files or a new repo:** change `Vars` in config.json; every link follows.
- **Backup link:** make a `Url` a list: `["main link", "backup link"]`.
- **Another tool list:** add its link to `Catalogs` in config.json.
- **Changed a file:** run Update-ToolHashes.ps1, upload the file and tools.json together.
- **Debloat choices:** the silent one-click debloat uses `-RunDefaults -Silent` (entry `Y2`). Change its `Args` to any Win11Debloat parameters.
