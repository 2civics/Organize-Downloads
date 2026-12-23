# Organize Downloads

[![PowerShell Gallery](https://img.shields.io/powershellgallery/v/organize_downloads?label=PowerShell%20Gallery&color=0078D6&cacheSeconds=3600)](https://www.powershellgallery.com/packages/organize_downloads/)
[![GitHub Release](https://img.shields.io/github/v/release/2civics/Organize-Downloads?label=GitHub%20Release&color=2EA44F&cacheSeconds=3600)](https://github.com/2civics/Organize-Downloads/releases/latest)
[![PowerShell 5.1 | 7.x](https://img.shields.io/badge/PowerShell-5.1%20%7C%207.x-5391FE)](https://www.powershellgallery.com/packages/organize_downloads/)
[![Platform Windows](https://img.shields.io/badge/Platform-Windows%2010%20%7C%2011-0078D6)](https://github.com/2civics/Organize-Downloads)
[![License: MIT](https://img.shields.io/badge/License-MIT-green.svg)](LICENSE)

A silent background PowerShell utility that sorts files in your Windows `Downloads` folder into 17 category directories and purges stale clutter files after 30 days.

> **Headless Execution:** This script has **no GUI, terminal output, or notifications**. It runs completely silently in the background—the only visible change is the organized folder structure in File Explorer.

![Organized Downloads Folder](assets/downloads-organized.png)
*Representative example of a `Downloads` folder in File Explorer after the script runs (the utility itself produces no visual interface or console output).*

## Features
- **Zero-Window Execution:** Hides its own console window on startup via the Win32 `ShowWindow` API and suppresses all output streams.
- **17 File Categories:** Sorts downloads into `Documents`, `eBooks`, `Images`, `Video`, `Audio`, `Archives`, `Installers`, `Virtual Disks`, `Binaries & System`, `Logs & Diagnostics`, `Scripts`, `Code & Configs`, `Databases`, `Security & Keys`, `Fonts`, `3D & CAD`, and `Web & PIM`.
- **Collision-Safe Moves:** Automatically renames duplicates (e.g., `report (1).pdf`) instead of overwriting.
- **30-Day Clutter Purge:** Removes files older than `-RetentionDays` (default: `30`) from `Installers`, `Archives`, `Virtual Disks`, `Logs & Diagnostics`, `Binaries & System`, and `Web & PIM`.
- **Legacy Folder Migration:** Moves files out of an older `Media` subfolder and removes it once empty.
- **Cross-Version Compatible:** Works on Windows PowerShell 5.1 and PowerShell 7.x.

## Usage

Run the script directly or pass custom parameters. Because it operates silently with no visual feedback, verify results by checking your target directory in File Explorer:

```powershell
.\organize_downloads.ps1
.\organize_downloads.ps1 -Path "D:\Downloads" -RetentionDays 14
```

## Automation (Windows Task Scheduler)

Update `$ScriptPath` to match where you saved `organize_downloads.ps1`, then run **one** of the options below in PowerShell.

### Option 1: Run Hourly

Runs immediately upon registration and repeats every hour.

```powershell
$ScriptPath = "C:\Path\To\organize_downloads.ps1"
$Action     = New-ScheduledTaskAction -Execute "powershell.exe" -Argument "-WindowStyle Hidden -NoProfile -NonInteractive -ExecutionPolicy Bypass -File `"$ScriptPath`""
$Trigger    = New-ScheduledTaskTrigger -Once -At (Get-Date) -RepetitionInterval (New-TimeSpan -Hours 1)$Settings   = New-ScheduledTaskSettingsSet -Hidden -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries -StartWhenAvailable

Register-ScheduledTask -TaskName "Organize Downloads" -Action $Action -Trigger $Trigger -Settings$Settings -Description "Silently organizes Downloads and purges stale clutter files." -Force
```

### Option 2: Run at Startup + Hourly (Optional)

Waits 30 seconds after Windows boots, runs once, and repeats every hour thereafter. *(Requires an Administrator PowerShell prompt.)*

```powershell
$ScriptPath = "C:\Path\To\organize_downloads.ps1"
$Action     = New-ScheduledTaskAction -Execute "powershell.exe" -Argument "-WindowStyle Hidden -NoProfile -NonInteractive -ExecutionPolicy Bypass -File `"$ScriptPath`""
$Trigger    = New-ScheduledTaskTrigger -AtStartup
$Trigger.Delay = "PT30S"
$Trigger.Repetition.Interval = "PT1H"
$Settings   = New-ScheduledTaskSettingsSet -Hidden -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries -StartWhenAvailable

Register-ScheduledTask -TaskName "Organize Downloads (Startup)" -Action $Action -Trigger $Trigger -Settings $Settings -Description "Silently organizes Downloads and purges stale clutter files 30 seconds after startup and hourly thereafter." -Force
```

### What's New in v1.1.4

- **Code signing:** Now signed with Microsoft Azure Artifact Signing (Authenticode).
- **No functional changes:** Same code and behavior as the previous version—this patch bump is strictly to ship the signed release.

## License

Licensed under the [MIT License](LICENSE) — Copyright (c) 2026 Danny Wareham (`waresoft` / `2civics`).
