# Third-party notices

Blue's Setup (copyright (c) 2026 Mustafa Merchant) is a launcher. Many of the programs it starts were made by other
people or companies. Those programs are NOT covered by this project's
licence (see `LICENSE`). Each one belongs to its owner and is used under the
owner's own terms. Names and logos belong to their owners; their use here does
not mean the owners endorse this project.

This project does not grant any licence to third-party software, and it does
not change what their owners allow. Using a tool through this launcher means
you accept that tool's own terms.

## Where each tool comes from

| Tool | Owner | How this project uses it | Terms |
|---|---|---|---|
| Windows Package Manager (winget) | Microsoft | Installed or repaired from Microsoft's own sources | Microsoft's terms; the winget client is open source (MIT) |
| Ninite | Secure By Design (ninite.com) | Starts the Ninite installer | Ninite's terms. Free for personal use; business or technician use needs a paid Ninite Pro plan |
| Microsoft 365 / Office | Microsoft | Starts Office installers | Needs a valid Microsoft licence for each PC |
| Win11Debloat | Raphire | Run from the author's own link | MIT; see the author's repository |
| Chris Titus Tech WinUtil | Chris Titus Tech | Run from the author's own link | MIT; see the author's repository |
| Speedtest CLI | Ookla | Downloaded from Ookla at run time into a temp folder and deleted afterwards; never stored in this repository | Ookla's licence and privacy terms, which the tool shows when accepted |
| Windows10Debloater (Sycnex) | Sycnex | Run from the author's own link (Windows10DebloaterGUI.ps1) | MIT; see the author's repository |
| Windows Update, Microsoft Defender and Take Ownership cards (`scripts/WindowsUpdate.ps1`, `Defender.ps1`, `TakeOwnership.ps1`) | Microsoft | Only change settings that are built into Windows (update policies, Defender preferences, a right-click menu entry). Nothing is downloaded | Microsoft's Windows terms. Defender's Tamper Protection is respected and never bypassed |
| Newest Windows build numbers (`windows-builds.json`) | Microsoft | A daily GitHub workflow reads the public release-health pages and keeps only the version and build numbers | Microsoft's website terms; no Microsoft text or logos are copied |
| Disk health page (`Gui.ps1`) | Written for this project | Reads each drive's own SMART data through Windows' storage interfaces (WMI and the standard NVMe health log request). It is independent of HDSentinel, CrystalDiskInfo and similar programs, and uses none of their code, names, artwork or data. SMART attribute names are the common industry labels | Part of Blue's Setup; the same licence as the rest of the project |
| Public IP address on Home | ipify.org, ifconfig.me, icanhazip.com | Asked for this PC's public address, at most every 5 minutes and only while Home is open. Nothing is stored | Each service's own terms |
| App icons on the Apps tab | Google (favicon service) and each app's own website | The icon of an app's website is fetched in the background and not stored | Icons belong to their owners; Google's terms for the favicon service |
| Small utilities in `Apps/` (LCDtest, Camera, AquaKeyTest, MemTest64, BatteryInfoView, OemKey, ShowKeyPlus, lusrmgr, Office installers) | Their own authors | Starts the program | See the table below |
| Small icons in the window (`Gui.ps1`) | Pictogrammers (Material Design Icons) | The shapes of about 70 icons are built into `Gui.ps1` | Apache License 2.0 (https://github.com/Templarian/MaterialDesign). Copyright the Pictogrammers contributors. |

## Programs stored in this repository (`Apps/`)

If a program file is stored in this repository, the repository owner must have
the right to share it. Fill in this list before making the repository public,
and remove any file you are not sure about (the launcher can link to the
owner's own download page instead).

| File | Owner | Source of the file | Terms allow sharing? (yes / no / checked on) |
|---|---|---|---|
| LCDtest.exe | | | |
| Camera.exe | | | |
| AquaKeyTest.exe | | | |
| MemTest64.exe | | | |
| BatteryInfoView.exe | | | |
| OemKey.exe | | | |
| ShowKeyPlus.exe | | | |
| lusrmgr.exe | | | |
| 365.exe, 24.exe, 21.exe, 19.exe, 16.exe, 13.exe | | | |

## Apps installed with winget

The Apps (winget) tab only asks winget to download and install a program from its owner or from the winget repository. Each program stays under its owner's licence, which you accept when you use it. Paid or restricted software still needs its own licence.

## Your own additions

Anything you add through `extra.json` or `tools.local.json` is your own
responsibility. Only add software you are allowed to use and share, and keep
the owner's licence text with it when their terms ask for that.

## No warranty

These tools change system settings, remove apps and install software. Use them
on PCs you are allowed to work on, keep a backup of important data, and check
what a tool does before you run it. Everything is provided "as is" without
warranty (see `LICENSE`).
