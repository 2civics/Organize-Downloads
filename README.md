# Organize Downloads

A silent background PowerShell utility that sorts files in your Windows `Downloads` folder into 17 category directories and purges stale clutter files after 30 days.

![Organized Downloads Folder](assets/downloads-organized.png)

## Features
- **Zero-Window Execution:** Hides its own console window on startup via the Win32 `ShowWindow` API and suppresses all output streams.
- **17 File Categories:** Sorts downloads into `Documents`, `eBooks`, `Images`, `Video`, `Audio`, `Archives`, `Installers`, `Virtual Disks`, `Binaries & System`, `Logs & Diagnostics`, `Scripts`, `Code & Configs`, `Databases`, `Security & Keys`, `Fonts`, `3D & CAD`, and `Web & PIM`.
- **Collision-Safe Moves:** Automatically renames duplicates (e.g., `report (1).pdf`) instead of overwriting.
- **30-Day Clutter Purge:** Removes files older than `-RetentionDays` (default: `30`) from `Installers`, `Archives`, `Virtual Disks`, `Logs & Diagnostics`, `Binaries & System`, and `Web & PIM`.
- **Legacy Folder Migration:** Moves files out of an older `Media` subfolder and removes it once empty.
- **Cross-Version Compatible:** Works on Windows PowerShell 5.1 and PowerShell 7.x.

## Usage
```powershell
.\organize_downloads.ps1
.\organize_downloads.ps1 -Path "D:\Downloads" -RetentionDays 14
```

## Task Scheduler (Hidden Window)
- **Program/script:** `powershell.exe`
- **Arguments:** `-WindowStyle Hidden -NoProfile -NonInteractive -ExecutionPolicy Bypass -File "C:\Path\To\organize_downloads.ps1"`

## License
MIT License - Copyright (c) 2026 waresoft.