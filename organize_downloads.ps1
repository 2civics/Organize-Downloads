<#PSScriptInfo

.VERSION 1.1.3

.GUID 4f8b92c1-3d7a-4e6b-8a19-2c5d7e9f0134

.AUTHOR waresoft

.COMPANYNAME waresoft

.COPYRIGHT Licensed under the MIT License — Copyright (c) 2026 Danny Wareham (waresoft / 2civics)

.TAGS Downloads Organizer FileManagement Cleanup Automation Silent ScheduledTask

.LICENSEURI https://opensource.org/licenses/MIT

.PROJECTURI https://www.powershellgallery.com/packages/organize_downloads/

.RELEASENOTES
Version 1.1.3
- Added Win32 GetConsoleWindow and ShowWindow API calls on startup to automatically hide the console window during execution in both Windows PowerShell 5.1 and PowerShell 7.x.

Version 1.1.2
- Updated Move-CategorizedFiles to automatically rename duplicate filenames with an incrementing suffix (e.g., report (1).pdf) using -LiteralPath checks instead of overwriting existing files, including dotfile edge-case handling.

Version 1.1.1
- Hardened compatibility across Windows PowerShell 5.1 and PowerShell 7.x by adding #Requires -Version 5.1, strict-mode-safe registry property checks, [System.Collections.IDictionary] parameter typing, and explicit target file paths for consistent Move-Item behavior.

Version 1.1.0
- Expanded file extension mappings into 17 ordered categories, splitting Media into Images, Video, and Audio and adding eBooks, Binaries & System, Logs & Diagnostics, Code & Configs, Databases, Security & Keys, 3D & CAD, and Web & PIM.
- Added automatic migration of existing files out of a legacy Media folder into their updated category folders and removal of the Media folder once empty.
- Expanded 30-day purge targets to include Logs & Diagnostics, Binaries & System, and Web & PIM alongside Installers, Archives, and Virtual Disks.

Version 1.0.0
- Initial release: Silently organizes the Downloads folder into categorized subfolders and purges stale files older than 30 days from Installers, Archives, and Virtual Disks with zero UI or console output.

#>

#Requires -Version 5.1

<#
.SYNOPSIS
    Silently organizes the Downloads folder into categorized subfolders and purges old clutter files.

.DESCRIPTION
    Designed for scheduled, unattended background execution with a hidden window and zero console output. Compatible with Windows PowerShell 5.1 and PowerShell 7.x. Automatically hides its console window upon launch, migrates any files from a legacy Media folder into their updated category folders and removes Media once empty, sorts files in the user's Downloads directory into structured category folders based on file extension (auto-renaming duplicate filenames instead of overwriting), and removes files older than a configurable retention period (default: 30 days) from clutter-heavy subfolders. Locked or actively downloading files are skipped silently and handled on subsequent runs.






.PARAMETER Path
    Path to the Downloads folder to organize. Defaults to the current user's Downloads folder.

.PARAMETER RetentionDays
    Number of days to keep files in clutter-heavy folders before deletion. Defaults to 30.

.EXAMPLE
    .\Organize-Downloads.ps1
    Silently organizes the default Downloads folder with a hidden window and deletes files older than 30 days in purge-targeted folders.

.EXAMPLE
    .\Organize-Downloads.ps1 -Path "D:\Downloads" -RetentionDays 14
    Silently organizes a custom Downloads folder with a hidden window and removes stale files older than 14 days.
#>

[CmdletBinding()]
param(
    [Parameter()]
    [string]$Path,

    [Parameter()]
    [ValidateRange(1, 3650)]
    [int]$RetentionDays = 30
)

# Suppress all UI, prompts, progress bars, and console output streams
$ErrorActionPreference   = 'SilentlyContinue'
$WarningPreference       = 'SilentlyContinue'
$InformationPreference   = 'SilentlyContinue'
$VerbosePreference       = 'SilentlyContinue'
$ProgressPreference      = 'SilentlyContinue'
$ConfirmPreference       = 'None'

# Hide the console window immediately on Windows (PS 5.1 & PS 7.x compatible)
if ($PSVersionTable.PSVersion.Major -lt 6 -or $IsWindows) {
    try {
        if (-not ('Win32.ConsoleWindowHelper' -as [type])) {
            Add-Type -MemberDefinition @'
[DllImport("kernel32.dll")]
public static extern IntPtr GetConsoleWindow();

[DllImport("user32.dll")]
public static extern bool ShowWindow(IntPtr hWnd, int nCmdShow);
'@ -Name 'ConsoleWindowHelper' -Namespace 'Win32' -ErrorAction Stop | Out-Null
        }

        $ConsoleHandle = [Win32.ConsoleWindowHelper]::GetConsoleWindow()
        if ($ConsoleHandle -ne [IntPtr]::Zero) {
            [void][Win32.ConsoleWindowHelper]::ShowWindow($ConsoleHandle, 0)
        }
    }
    catch {
        # Ignore if running in a headless host or restricted environment
    }
}

if ([string]::IsNullOrWhiteSpace($Path)) {
    $UserShellFolders = 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Explorer\User Shell Folders'
    $DownloadsGuid    = '{374DE290-123F-4565-9164-39C4925E467B}'
    $RegPath          = $null

    if (Test-Path -LiteralPath $UserShellFolders) {
        $RegItem = Get-ItemProperty -LiteralPath $UserShellFolders -Name $DownloadsGuid -ErrorAction SilentlyContinue
        if ($null -ne $RegItem -and $null -ne $RegItem.PSObject.Properties[$DownloadsGuid]) {
            $RegPath = $RegItem.$DownloadsGuid
        }
    }

    if (-not [string]::IsNullOrWhiteSpace($RegPath)) {
        $Path = [Environment]::ExpandEnvironmentVariables($RegPath)
    }

    if ([string]::IsNullOrWhiteSpace($Path)) {
        $Path = Join-Path -Path $HOME -ChildPath 'Downloads'
    }
}

if (-not (Test-Path -LiteralPath $Path -PathType Container)) {
    exit 0
}

$AgeLimit = (Get-Date).AddDays(-$RetentionDays)

$Categories = [ordered]@{
    "Documents"          = @(".pdf", ".docx", ".doc", ".docm", ".dotx", ".xlsx", ".xls", ".xlsm", ".xlsb", ".pptx", ".ppt", ".pptm", ".txt", ".csv", ".tsv", ".rtf", ".odt", ".ods", ".odp", ".odg", ".gdoc", ".gsheet", ".gslides", ".pages", ".numbers", ".tex", ".wpd", ".xps", ".oxps")
    "eBooks"             = @(".epub", ".mobi", ".azw", ".azw3", ".fb2", ".djvu", ".cbr", ".cbz")
    "Images"             = @(".jpg", ".jpeg", ".png", ".webp", ".gif", ".svg", ".bmp", ".ico", ".icns", ".tif", ".tiff", ".heic", ".heif", ".avif", ".raw", ".cr2", ".cr3", ".nef", ".arw", ".dng", ".psd", ".ai", ".eps", ".xcf", ".indd")
    "Video"              = @(".mp4", ".mkv", ".mov", ".avi", ".webm", ".m4v", ".wmv", ".flv", ".mpg", ".mpeg", ".3gp", ".mts", ".m2ts", ".vob", ".ogv")
    "Audio"              = @(".mp3", ".flac", ".wav", ".aac", ".ogg", ".oga", ".opus", ".m4a", ".wma", ".aiff", ".aif", ".alac", ".mid", ".midi", ".m3u", ".m3u8", ".pls")
    "Archives"           = @(".zip", ".7z", ".rar", ".tar", ".gz", ".tgz", ".bz2", ".tbz2", ".xz", ".txz", ".zst", ".lz4", ".cab", ".arj", ".lzh")
    "Installers"         = @(".exe", ".msi", ".msix", ".msixbundle", ".appx", ".appxbundle", ".msu", ".msp", ".dmg", ".pkg", ".deb", ".rpm", ".appimage", ".flatpak", ".snap", ".apk", ".xapk", ".apkm", ".ipa", ".jar", ".war")
    "Virtual Disks"      = @(".iso", ".vhdx", ".vhd", ".img", ".ima", ".ova", ".ovf", ".vmdk", ".vdi", ".qcow2", ".wim", ".esd", ".swm", ".nrg", ".cue", ".mdf", ".mds")
    "Binaries & System"  = @(".bin", ".rom", ".hex", ".elf", ".dll", ".sys", ".drv", ".inf", ".cat", ".ocx", ".cpl", ".scr", ".efi", ".dat", ".dmp", ".hdmp", ".mdmp")
    "Logs & Diagnostics" = @(".log", ".out", ".err", ".trace", ".evtx", ".evt", ".etl", ".har", ".pcap", ".pcapng", ".cap")
    "Scripts"            = @(".bat", ".cmd", ".ps1", ".psm1", ".psd1", ".ps1xml", ".vbs", ".vbe", ".wsf", ".wsh", ".py", ".pyw", ".ipynb", ".sh", ".bash", ".zsh", ".fish", ".js", ".mjs", ".cjs", ".ts", ".tsx", ".jsx", ".rb", ".pl", ".php", ".lua", ".r", ".ahk", ".au3")
    "Code & Configs"     = @(".json", ".jsonc", ".jsonl", ".xml", ".xsd", ".xsl", ".yaml", ".yml", ".toml", ".ini", ".cfg", ".conf", ".config", ".env", ".properties", ".md", ".markdown", ".html", ".htm", ".xhtml", ".css", ".scss", ".sass", ".less", ".c", ".cpp", ".h", ".hpp", ".cs", ".java", ".kt", ".go", ".rs", ".swift", ".dart", ".vue", ".svelte")
    "Databases"          = @(".sql", ".db", ".sqlite", ".sqlite3", ".db3", ".mdb", ".accdb", ".dbf", ".bak")
    "Security & Keys"    = @(".pem", ".crt", ".cer", ".der", ".pfx", ".p12", ".p7b", ".key", ".pub", ".ppk", ".ovpn", ".wg", ".gpg", ".pgp", ".asc", ".sig", ".kdbx")
    "Fonts"              = @(".ttf", ".otf", ".woff", ".woff2", ".eot", ".fon", ".fnt")
    "3D & CAD"           = @(".stl", ".obj", ".fbx", ".blend", ".3mf", ".step", ".stp", ".iges", ".igs", ".dwg", ".dxf", ".gcode", ".dae", ".gltf", ".glb")
    "Web & PIM"          = @(".torrent", ".url", ".webloc", ".desktop", ".ics", ".vcf")
}

function Move-CategorizedFiles {
    param(
        [Parameter(Mandatory)]
        [string]$SourceFolder,

        [Parameter(Mandatory)]
        [string]$DestinationRoot,

        [Parameter(Mandatory)]
        [System.Collections.IDictionary]$CategoryMap
    )

    Get-ChildItem -LiteralPath $SourceFolder -File | ForEach-Object {
        $File = $_
        $Ext  = $File.Extension.ToLowerInvariant()

        foreach ($Category in $CategoryMap.Keys) {
            if ($CategoryMap[$Category] -contains $Ext) {
                $TargetFolder = Join-Path -Path $DestinationRoot -ChildPath $Category
                try {
                    if (-not (Test-Path -LiteralPath $TargetFolder -PathType Container)) {
                        [void](New-Item -ItemType Directory -Path $TargetFolder -Force -ErrorAction Stop)
                    }

                    $TargetFile = Join-Path -Path $TargetFolder -ChildPath $File.Name
                    $Counter    = 1

                    while (Test-Path -LiteralPath $TargetFile) {
                        if ([string]::IsNullOrEmpty($File.BaseName)) {
                            $NewName = '{0} ({1})' -f $File.Extension, $Counter
                        }
                        else {
                            $NewName = '{0} ({1}){2}' -f $File.BaseName, $Counter, $File.Extension
                        }

                        $TargetFile = Join-Path -Path $TargetFolder -ChildPath $NewName
                        $Counter++
                    }

                    Move-Item -LiteralPath $File.FullName -Destination $TargetFile -Force -Confirm:$false -ErrorAction Stop
                }
                catch {
                    # Skip locked or actively downloading files silently
                }
                break
            }
        }
    }
}

# 1. Migrate files from legacy "Media" folder and remove it once empty
$LegacyMediaFolder = Join-Path -Path $Path -ChildPath 'Media'
if (Test-Path -LiteralPath $LegacyMediaFolder -PathType Container) {
    Move-CategorizedFiles -SourceFolder $LegacyMediaFolder -DestinationRoot $Path -CategoryMap $Categories

    $RemainingItems = @(Get-ChildItem -LiteralPath $LegacyMediaFolder -Force -ErrorAction SilentlyContinue)
    if ($RemainingItems.Count -eq 0) {
        try {
            Remove-Item -LiteralPath $LegacyMediaFolder -Force -Confirm:$false -ErrorAction Stop
        }
        catch {
            # Leave folder in place if locked by another process
        }
    }
}

# 2. Silently sort files in Downloads root into category folders
Move-CategorizedFiles -SourceFolder $Path -DestinationRoot $Path -CategoryMap $Categories

# 3. Silently purge stale files in clutter-heavy subfolders
$FoldersToPurge = @(
    "Installers",
    "Archives",
    "Virtual Disks",
    "Logs & Diagnostics",
    "Binaries & System",
    "Web & PIM"
)

foreach ($FolderName in $FoldersToPurge) {
    $TargetFolder = Join-Path -Path $Path -ChildPath $FolderName
    if (Test-Path -LiteralPath $TargetFolder -PathType Container) {
        Get-ChildItem -LiteralPath $TargetFolder -File |
            Where-Object { $_.LastWriteTime -lt $AgeLimit } |
            ForEach-Object {
                try {
                    Remove-Item -LiteralPath $_.FullName -Force -Confirm:$false -ErrorAction Stop
                }
                catch {
                    # Skip locked files silently
                }
            }
    }
}

exit 0

