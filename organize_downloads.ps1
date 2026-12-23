<#PSScriptInfo

.VERSION 1.1.5

.GUID 4f8b92c1-3d7a-4e6b-8a19-2c5d7e9f0134

.AUTHOR waresoft

.COMPANYNAME waresoft

.COPYRIGHT Licensed under the MIT License — Copyright (c) 2026 Danny Wareham (waresoft / 2civics)

.TAGS Downloads Organizer FileManagement Cleanup Automation Silent ScheduledTask

.LICENSEURI https://opensource.org/licenses/MIT

.PROJECTURI https://github.com/2civics/Organize-Downloads

.RELEASENOTES
Version 1.1.5
- Now signed with Microsoft Azure Artifact Signing (Authenticode). No functional changes from the previous version.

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


# SIG # Begin signature block
# MII9GQYJKoZIhvcNAQcCoII9CjCCPQYCAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCBvywjgA6pt3MiE
# 8IJyxFfFnQb0AHg6stv6MreJCFNTwaCCId4wggXMMIIDtKADAgECAhBUmNLR1FsZ
# lUgTecgRwIeZMA0GCSqGSIb3DQEBDAUAMHcxCzAJBgNVBAYTAlVTMR4wHAYDVQQK
# ExVNaWNyb3NvZnQgQ29ycG9yYXRpb24xSDBGBgNVBAMTP01pY3Jvc29mdCBJZGVu
# dGl0eSBWZXJpZmljYXRpb24gUm9vdCBDZXJ0aWZpY2F0ZSBBdXRob3JpdHkgMjAy
# MDAeFw0yMDA0MTYxODM2MTZaFw00NTA0MTYxODQ0NDBaMHcxCzAJBgNVBAYTAlVT
# MR4wHAYDVQQKExVNaWNyb3NvZnQgQ29ycG9yYXRpb24xSDBGBgNVBAMTP01pY3Jv
# c29mdCBJZGVudGl0eSBWZXJpZmljYXRpb24gUm9vdCBDZXJ0aWZpY2F0ZSBBdXRo
# b3JpdHkgMjAyMDCCAiIwDQYJKoZIhvcNAQEBBQADggIPADCCAgoCggIBALORKgeD
# Bmf9np3gx8C3pOZCBH8Ppttf+9Va10Wg+3cL8IDzpm1aTXlT2KCGhFdFIMeiVPvH
# or+Kx24186IVxC9O40qFlkkN/76Z2BT2vCcH7kKbK/ULkgbk/WkTZaiRcvKYhOuD
# PQ7k13ESSCHLDe32R0m3m/nJxxe2hE//uKya13NnSYXjhr03QNAlhtTetcJtYmrV
# qXi8LW9J+eVsFBT9FMfTZRY33stuvF4pjf1imxUs1gXmuYkyM6Nix9fWUmcIxC70
# ViueC4fM7Ke0pqrrBc0ZV6U6CwQnHJFnni1iLS8evtrAIMsEGcoz+4m+mOJyoHI1
# vnnhnINv5G0Xb5DzPQCGdTiO0OBJmrvb0/gwytVXiGhNctO/bX9x2P29Da6SZEi3
# W295JrXNm5UhhNHvDzI9e1eM80UHTHzgXhgONXaLbZ7LNnSrBfjgc10yVpRnlyUK
# xjU9lJfnwUSLgP3B+PR0GeUw9gb7IVc+BhyLaxWGJ0l7gpPKWeh1R+g/OPTHU3mg
# trTiXFHvvV84wRPmeAyVWi7FQFkozA8kwOy6CXcjmTimthzax7ogttc32H83rwjj
# O3HbbnMbfZlysOSGM1l0tRYAe1BtxoYT2v3EOYI9JACaYNq6lMAFUSw0rFCZE4e7
# swWAsk0wAly4JoNdtGNz764jlU9gKL431VulAgMBAAGjVDBSMA4GA1UdDwEB/wQE
# AwIBhjAPBgNVHRMBAf8EBTADAQH/MB0GA1UdDgQWBBTIftJqhSobyhmYBAcnz1AQ
# T2ioojAQBgkrBgEEAYI3FQEEAwIBADANBgkqhkiG9w0BAQwFAAOCAgEAr2rd5hnn
# LZRDGU7L6VCVZKUDkQKL4jaAOxWiUsIWGbZqWl10QzD0m/9gdAmxIR6QFm3FJI9c
# Zohj9E/MffISTEAQiwGf2qnIrvKVG8+dBetJPnSgaFvlVixlHIJ+U9pW2UYXeZJF
# xBA2CFIpF8svpvJ+1Gkkih6PsHMNzBxKq7Kq7aeRYwFkIqgyuH4yKLNncy2RtNwx
# AQv3Rwqm8ddK7VZgxCwIo3tAsLx0J1KH1r6I3TeKiW5niB31yV2g/rarOoDXGpc8
# FzYiQR6sTdWD5jw4vU8w6VSp07YEwzJ2YbuwGMUrGLPAgNW3lbBeUU0i/OxYqujY
# lLSlLu2S3ucYfCFX3VVj979tzR/SpncocMfiWzpbCNJbTsgAlrPhgzavhgplXHT2
# 6ux6anSg8Evu75SjrFDyh+3XOjCDyft9V77l4/hByuVkrrOj7FjshZrM77nq81YY
# uVxzmq/FdxeDWds3GhhyVKVB0rYjdaNDmuV3fJZ5t0GNv+zcgKCf0Xd1WF81E+Al
# GmcLfc4l+gcK5GEh2NQc5QfGNpn0ltDGFf5Ozdeui53bFv0ExpK91IjmqaOqu/dk
# ODtfzAzQNb50GQOmxapMomE2gj4d8yu8l13bS3g7LfU772Aj6PXsCyM2la+YZr9T
# 03u4aUoqlmZpxJTG9F9urJh4iIAGXKKy7aIwggacMIIEhKADAgECAhMzAA5QoBzA
# 6RqoUzgTAAAADlCgMA0GCSqGSIb3DQEBDAUAMFoxCzAJBgNVBAYTAlVTMR4wHAYD
# VQQKExVNaWNyb3NvZnQgQ29ycG9yYXRpb24xKzApBgNVBAMTIk1pY3Jvc29mdCBJ
# RCBWZXJpZmllZCBDUyBFT0MgQ0EgMDMwHhcNMjYxMjIzMDA0NTU1WhcNMjYxMjI2
# MDA0NTU1WjBdMQswCQYDVQQGEwJVUzELMAkGA1UECBMCcGExETAPBgNVBAcTCEFu
# bnZpbGxlMRYwFAYDVQQKEw1EYW5ueSBXYXJlaGFtMRYwFAYDVQQDEw1EYW5ueSBX
# YXJlaGFtMIIBojANBgkqhkiG9w0BAQEFAAOCAY8AMIIBigKCAYEAiTAUMp6jgfJZ
# t2Obo1DtszAzjKqmTTOAUBiJdsKbK7j9/Ke3Li4xUsdYWAvYZJqHvZvd70caa1pY
# Fnk/4t4mVFeEhLrFSkLA3y9t/tiwFHsvaChOSsIEKo/u888ELANwjYVb24NMh2n5
# NR+zqrz3z91axyZiB0MBnRhM+Q2LegC9mzVTmyhKOMbQQTkObM/0sLxqeK+668xz
# H7FCepttVPUIBVYlo1G9EXzz0LeX9u0PhJLwQsLcshjBzP+Lw8+0jhvCCJAHXLnL
# Of21IGsDIqtgxLf0Nhj++QFGRcj601PbXzUhFINxS8GaUjxPZc7Nd0wwmVu6voe5
# Q9KotGxQkz3Amg93bL4qDwDfGQFF60z8ZuxXrLaC4t9D/OkCppisVSAAFgQfpR2N
# KfHzVzHHTwN7dqhyDACcsMIB67DBFq3q4ymAXBD75yF5bhGmZWZVVXuraRUrVJxU
# uq2mDExwiedKbVQysvoDVLlo3xLr/+3qYDNJertIjGZEaqX1YGe1AgMBAAGjggHW
# MIIB0jAMBgNVHRMBAf8EAjAAMA4GA1UdDwEB/wQEAwIHgDA9BgNVHSUENjA0Bgor
# BgEEAYI3YQEABggrBgEFBQcDAwYcKwYBBAGCN2GCzMacVYPZpoJ1g5y2qSaCwfeU
# ZjAdBgNVHQ4EFgQU2wDWOZDbuEbBZaIuOqdy9w88onUwHwYDVR0jBBgwFoAUa16l
# NMMFxWJKIVqOq3NgYtSsY4UwZwYDVR0fBGAwXjBcoFqgWIZWaHR0cDovL3d3dy5t
# aWNyb3NvZnQuY29tL3BraW9wcy9jcmwvTWljcm9zb2Z0JTIwSUQlMjBWZXJpZmll
# ZCUyMENTJTIwRU9DJTIwQ0ElMjAwMy5jcmwwdAYIKwYBBQUHAQEEaDBmMGQGCCsG
# AQUFBzAChlhodHRwOi8vd3d3Lm1pY3Jvc29mdC5jb20vcGtpb3BzL2NlcnRzL01p
# Y3Jvc29mdCUyMElEJTIwVmVyaWZpZWQlMjBDUyUyMEVPQyUyMENBJTIwMDMuY3J0
# MFQGA1UdIARNMEswSQYEVR0gADBBMD8GCCsGAQUFBwIBFjNodHRwOi8vd3d3Lm1p
# Y3Jvc29mdC5jb20vcGtpb3BzL0RvY3MvUmVwb3NpdG9yeS5odG0wDQYJKoZIhvcN
# AQEMBQADggIBAC1kWY+lIQpI/hIsKkaJzsOqKLeXlASV3k0M48MwgzmSh5/vGU09
# RYMtqQI+t2mmcJr9166c4MOUD8IwHIxSGh+lvsT4K+eap81ExdG+Y/z/y2N33aAO
# C3s1rI2rSydMBjwDjF92uG/bDB1gYfXgQxWKosjfH14on3shIHZ14hB7+7+1+xTS
# Jevda7AmaVDpzwSyn9oeBw0wWj+7TibguPG2Ug5Zoy15/H2x3v3lIiuIz0SpFUaR
# YLKSID1ywn7FlPUP7rUrjoJkn3SI3RvBieZRgvgYIW29dSeWCOiDhiYyef35NSrU
# J28o15bfSXYDMd1stp3z2CjbfsuoJ4YyZTqd/Se/sazINYlIncVsj81uRgrpAMn8
# joNmPAXlPC+fV57wMLanoqssN+V8JMUougxZ4O2yqfsjBBwXF1IULm4Eg4B2V8DU
# WSrKlnVdHMHZFPgbFEo/7372AqjfU37/L0uvEZThEPbe5m1d/Hnz2C1g5oLf8pUx
# cpyMd57cN4v5XcyMQDxtbujlVr2lCXm2CUFydhWJjBsnK8dHtOy9zS+oL+66UKZt
# 8mvTafxOwrQ605P1C3jmkoqUbqFWOgb/ooUAP22nDnD1us9z6F/GWrNKQk/D/D5+
# fznpMk10LnIN076UhamQdPL8eLKtOwoFL5bboMuTGCU2nxkpMvNM3hR6MIIGnDCC
# BISgAwIBAgITMwAOUKAcwOkaqFM4EwAAAA5QoDANBgkqhkiG9w0BAQwFADBaMQsw
# CQYDVQQGEwJVUzEeMBwGA1UEChMVTWljcm9zb2Z0IENvcnBvcmF0aW9uMSswKQYD
# VQQDEyJNaWNyb3NvZnQgSUQgVmVyaWZpZWQgQ1MgRU9DIENBIDAzMB4XDTI2MTIy
# MzAwNDU1NVoXDTI2MTIyNjAwNDU1NVowXTELMAkGA1UEBhMCVVMxCzAJBgNVBAgT
# AnBhMREwDwYDVQQHEwhBbm52aWxsZTEWMBQGA1UEChMNRGFubnkgV2FyZWhhbTEW
# MBQGA1UEAxMNRGFubnkgV2FyZWhhbTCCAaIwDQYJKoZIhvcNAQEBBQADggGPADCC
# AYoCggGBAIkwFDKeo4HyWbdjm6NQ7bMwM4yqpk0zgFAYiXbCmyu4/fynty4uMVLH
# WFgL2GSah72b3e9HGmtaWBZ5P+LeJlRXhIS6xUpCwN8vbf7YsBR7L2goTkrCBCqP
# 7vPPBCwDcI2FW9uDTIdp+TUfs6q898/dWscmYgdDAZ0YTPkNi3oAvZs1U5soSjjG
# 0EE5DmzP9LC8anivuuvMcx+xQnqbbVT1CAVWJaNRvRF889C3l/btD4SS8ELC3LIY
# wcz/i8PPtI4bwgiQB1y5yzn9tSBrAyKrYMS39DYY/vkBRkXI+tNT2181IRSDcUvB
# mlI8T2XOzXdMMJlbur6HuUPSqLRsUJM9wJoPd2y+Kg8A3xkBRetM/GbsV6y2guLf
# Q/zpAqaYrFUgABYEH6UdjSnx81cxx08De3aocgwAnLDCAeuwwRat6uMpgFwQ++ch
# eW4RpmVmVVV7q2kVK1ScVLqtpgxMcInnSm1UMrL6A1S5aN8S6//t6mAzSXq7SIxm
# RGql9WBntQIDAQABo4IB1jCCAdIwDAYDVR0TAQH/BAIwADAOBgNVHQ8BAf8EBAMC
# B4AwPQYDVR0lBDYwNAYKKwYBBAGCN2EBAAYIKwYBBQUHAwMGHCsGAQQBgjdhgszG
# nFWD2aaCdYOctqkmgsH3lGYwHQYDVR0OBBYEFNsA1jmQ27hGwWWiLjqncvcPPKJ1
# MB8GA1UdIwQYMBaAFGtepTTDBcViSiFajqtzYGLUrGOFMGcGA1UdHwRgMF4wXKBa
# oFiGVmh0dHA6Ly93d3cubWljcm9zb2Z0LmNvbS9wa2lvcHMvY3JsL01pY3Jvc29m
# dCUyMElEJTIwVmVyaWZpZWQlMjBDUyUyMEVPQyUyMENBJTIwMDMuY3JsMHQGCCsG
# AQUFBwEBBGgwZjBkBggrBgEFBQcwAoZYaHR0cDovL3d3dy5taWNyb3NvZnQuY29t
# L3BraW9wcy9jZXJ0cy9NaWNyb3NvZnQlMjBJRCUyMFZlcmlmaWVkJTIwQ1MlMjBF
# T0MlMjBDQSUyMDAzLmNydDBUBgNVHSAETTBLMEkGBFUdIAAwQTA/BggrBgEFBQcC
# ARYzaHR0cDovL3d3dy5taWNyb3NvZnQuY29tL3BraW9wcy9Eb2NzL1JlcG9zaXRv
# cnkuaHRtMA0GCSqGSIb3DQEBDAUAA4ICAQAtZFmPpSEKSP4SLCpGic7Dqii3l5QE
# ld5NDOPDMIM5koef7xlNPUWDLakCPrdppnCa/deunODDlA/CMByMUhofpb7E+Cvn
# mqfNRMXRvmP8/8tjd92gDgt7NayNq0snTAY8A4xfdrhv2wwdYGH14EMViqLI3x9e
# KJ97ISB2deIQe/u/tfsU0iXr3WuwJmlQ6c8Esp/aHgcNMFo/u04m4LjxtlIOWaMt
# efx9sd795SIriM9EqRVGkWCykiA9csJ+xZT1D+61K46CZJ90iN0bwYnmUYL4GCFt
# vXUnlgjog4YmMnn9+TUq1CdvKNeW30l2AzHdbLad89go237LqCeGMmU6nf0nv7Gs
# yDWJSJ3FbI/NbkYK6QDJ/I6DZjwF5Twvn1ee8DC2p6KrLDflfCTFKLoMWeDtsqn7
# IwQcFxdSFC5uBIOAdlfA1FkqypZ1XRzB2RT4GxRKP+9+9gKo31N+/y9LrxGU4RD2
# 3uZtXfx589gtYOaC3/KVMXKcjHee3DeL+V3MjEA8bW7o5Va9pQl5tglBcnYViYwb
# JyvHR7Tsvc0vqC/uulCmbfJr02n8TsK0OtOT9Qt45pKKlG6hVjoG/6KFAD9tpw5w
# 9brPc+hfxlqzSkJPw/w+fn856TJNdC5yDdO+lIWpkHTy/HiyrTsKBS+W26DLkxgl
# Np8ZKTLzTN4UejCCBygwggUQoAMCAQICEzMAAAAVBT5uGY6TKdkAAAAAABUwDQYJ
# KoZIhvcNAQEMBQAwYzELMAkGA1UEBhMCVVMxHjAcBgNVBAoTFU1pY3Jvc29mdCBD
# b3Jwb3JhdGlvbjE0MDIGA1UEAxMrTWljcm9zb2Z0IElEIFZlcmlmaWVkIENvZGUg
# U2lnbmluZyBQQ0EgMjAyMTAeFw0yNjAzMjYxODExMjhaFw0zMTAzMjYxODExMjha
# MFoxCzAJBgNVBAYTAlVTMR4wHAYDVQQKExVNaWNyb3NvZnQgQ29ycG9yYXRpb24x
# KzApBgNVBAMTIk1pY3Jvc29mdCBJRCBWZXJpZmllZCBDUyBFT0MgQ0EgMDMwggIi
# MA0GCSqGSIb3DQEBAQUAA4ICDwAwggIKAoICAQDg9Ms9AqovDnMePvMOe+KybhCd
# 8+lokzYORlS3kBVXseecbyGwBcsenlm5bLtMGPjiIFLzBQF+ghlVV/U29q5GcdeE
# EBCHTTGhL2koIrLc4UrliMRcbv9mOMtR/l7/xAmv0Fx4BJHn1dHt37fvrBqXmKjK
# fGf5DpyO/+hnV7TEreMtS19iO+bjZ/9Hnpg3PCk0e7YSbRTFkx97FZwRWpC4s3Ne
# pRfRXQh/WMAj7JmsYeVZohi4TF5yW2JMrJZqwHcyzJZYtD2Hlno5ZEJkdiZcEaxH
# OobmwO06Z1J9c23ps9PGIhGaq1sKLEAz9Doc5rLkYWGteDrscKhAp2kIc/oYlH9I
# j6BkOqqgWINEkEtC8ZNG1Mak+h3o65aj0iQKmdxW7IZaHO5cuyoMi+KtYfXeIIg3
# sVIbS2EL8kUtsDGdEqNqAq/isqTi1jXqLe6iKp1ni1SPdvPW9G03CTsYF68b/yuI
# QRwbdoBCXemMNJCS0dorCRY4b2WAAy4ng7SANcEgrBgZf535+QfLU5hGzrKjIpbM
# abauWb5FKWUKkMsPcXFkXRWO4noKPm4KWlFypqOpbJ/KONVReIlxHQRegAOBzIhR
# B7gr9IDQ1sc2MgOgQ+xVGW4oq4HD0mfAiwiyLskZrkaQ7JoanYjBNcR9RS26YxAV
# bcBtLitFTzCIEg5ZdQIDAQABo4IB3DCCAdgwDgYDVR0PAQH/BAQDAgGGMBAGCSsG
# AQQBgjcVAQQDAgEAMB0GA1UdDgQWBBRrXqU0wwXFYkohWo6rc2Bi1KxjhTBUBgNV
# HSAETTBLMEkGBFUdIAAwQTA/BggrBgEFBQcCARYzaHR0cDovL3d3dy5taWNyb3Nv
# ZnQuY29tL3BraW9wcy9Eb2NzL1JlcG9zaXRvcnkuaHRtMBkGCSsGAQQBgjcUAgQM
# HgoAUwB1AGIAQwBBMBIGA1UdEwEB/wQIMAYBAf8CAQAwHwYDVR0jBBgwFoAU2UEp
# sA8PY2zvadf1zSmepEhqMOYwcAYDVR0fBGkwZzBloGOgYYZfaHR0cDovL3d3dy5t
# aWNyb3NvZnQuY29tL3BraW9wcy9jcmwvTWljcm9zb2Z0JTIwSUQlMjBWZXJpZmll
# ZCUyMENvZGUlMjBTaWduaW5nJTIwUENBJTIwMjAyMS5jcmwwfQYIKwYBBQUHAQEE
# cTBvMG0GCCsGAQUFBzAChmFodHRwOi8vd3d3Lm1pY3Jvc29mdC5jb20vcGtpb3Bz
# L2NlcnRzL01pY3Jvc29mdCUyMElEJTIwVmVyaWZpZWQlMjBDb2RlJTIwU2lnbmlu
# ZyUyMFBDQSUyMDIwMjEuY3J0MA0GCSqGSIb3DQEBDAUAA4ICAQBdbiI8zwXLX8gl
# JEh/8Q22UMCUhWBO46Z9FPhwOR3mdlqRVLkYOon/MczUwrjDhx3X99SPH5PSflkG
# oTvnO9ZWHM5YFVYpO7NYuB+mfVSGAGZwiGOASWk0i2B7vn9nElJJmoiXxugfH5Yd
# BsrUgTt0AFNXkzmqTgk+S1Hxb1u/0HCqEHVZPk2A/6eJXYbtpRM5Fcz00jisUl9B
# RZgSebODV85bBzOveqyC3f0PnHCxRJNhMb8xP/sB/VI7pf2rheSV7zqUSv8vn/fI
# MblXeaVIlpqoq8SP9BJMjE/CoVXJxnkZQRM1Fa7kN9yztvReOhxSgPgpZx/Xl/jk
# wyEFVJTBfBp3sTgfIc/pmqv2ehtakL2AEj78EmOPQohxJT3wyX+P78GA25tLpAvz
# j3RMMHd8z18ZuuVi+60MAzGpOASH1L8Nlr3fZRZnQO+pyye2DCvYmHaIfdUgYJqn
# 7noxxGVv89+RaETh1tgCDvwNpFCSG7vl5A4ako+2fx409r9TWjXC7Oif1IQ5ZJzB
# 4Rf8GvBiHYjvMmHpledp1FGRLdSRFVpC3/OKpZY6avIqZp7+8pP/WQP903DdgrvA
# T6W4xPOBxXPa4tGksN3SuqJaiFYHSNyeBufn8iseujW4IbBSbHD4BPqbF3qZ+7nG
# 9d/d/G2/Lx4kH9cCmBfmsZdSkHmukDCCB54wggWGoAMCAQICEzMAAAAHh6M0o3ul
# jhwAAAAAAAcwDQYJKoZIhvcNAQEMBQAwdzELMAkGA1UEBhMCVVMxHjAcBgNVBAoT
# FU1pY3Jvc29mdCBDb3Jwb3JhdGlvbjFIMEYGA1UEAxM/TWljcm9zb2Z0IElkZW50
# aXR5IFZlcmlmaWNhdGlvbiBSb290IENlcnRpZmljYXRlIEF1dGhvcml0eSAyMDIw
# MB4XDTIxMDQwMTIwMDUyMFoXDTM2MDQwMTIwMTUyMFowYzELMAkGA1UEBhMCVVMx
# HjAcBgNVBAoTFU1pY3Jvc29mdCBDb3Jwb3JhdGlvbjE0MDIGA1UEAxMrTWljcm9z
# b2Z0IElEIFZlcmlmaWVkIENvZGUgU2lnbmluZyBQQ0EgMjAyMTCCAiIwDQYJKoZI
# hvcNAQEBBQADggIPADCCAgoCggIBALLwwK8ZiCji3VR6TElsaQhVCbRS/3pK+MHr
# JSj3Zxd3KU3rlfL3qrZilYKJNqztA9OQacr1AwoNcHbKBLbsQAhBnIB34zxf52bD
# pIO3NJlfIaTE/xrweLoQ71lzCHkD7A4As1Bs076Iu+mA6cQzsYYH/Cbl1icwQ6C6
# 5rU4V9NQhNUwgrx9rGQ//h890Q8JdjLLw0nV+ayQ2Fbkd242o9kH82RZsH3HEyqj
# AB5a8+Ae2nPIPc8sZU6ZE7iRrRZywRmrKDp5+TcmJX9MRff241UaOBs4NmHOyke8
# oU1TYrkxh+YeHgfWo5tTgkoSMoayqoDpHOLJs+qG8Tvh8SnifW2Jj3+ii11TS8/F
# GngEaNAWrbyfNrC69oKpRQXY9bGH6jn9NEJv9weFxhTwyvx9OJLXmRGbAUXN1U9n
# f4lXezky6Uh/cgjkVd6CGUAf0K+Jw+GE/5VpIVbcNr9rNE50Sbmy/4RTCEGvOq3G
# hjITbCa4crCzTTHgYYjHs1NbOc6brH+eKpWLtr+bGecy9CrwQyx7S/BfYJ+ozst7
# +yZtG2wR461uckFu0t+gCwLdN0A6cFtSRtR8bvxVFyWwTtgMMFRuBa3vmUOTnfKL
# sLefRaQcVTgRnzeLzdpt32cdYKp+dhr2ogc+qM6K4CBI5/j4VFyC4QFeUP2YAidL
# tvpXRRo3AgMBAAGjggI1MIICMTAOBgNVHQ8BAf8EBAMCAYYwEAYJKwYBBAGCNxUB
# BAMCAQAwHQYDVR0OBBYEFNlBKbAPD2Ns72nX9c0pnqRIajDmMFQGA1UdIARNMEsw
# SQYEVR0gADBBMD8GCCsGAQUFBwIBFjNodHRwOi8vd3d3Lm1pY3Jvc29mdC5jb20v
# cGtpb3BzL0RvY3MvUmVwb3NpdG9yeS5odG0wGQYJKwYBBAGCNxQCBAweCgBTAHUA
# YgBDAEEwDwYDVR0TAQH/BAUwAwEB/zAfBgNVHSMEGDAWgBTIftJqhSobyhmYBAcn
# z1AQT2ioojCBhAYDVR0fBH0wezB5oHegdYZzaHR0cDovL3d3dy5taWNyb3NvZnQu
# Y29tL3BraW9wcy9jcmwvTWljcm9zb2Z0JTIwSWRlbnRpdHklMjBWZXJpZmljYXRp
# b24lMjBSb290JTIwQ2VydGlmaWNhdGUlMjBBdXRob3JpdHklMjAyMDIwLmNybDCB
# wwYIKwYBBQUHAQEEgbYwgbMwgYEGCCsGAQUFBzAChnVodHRwOi8vd3d3Lm1pY3Jv
# c29mdC5jb20vcGtpb3BzL2NlcnRzL01pY3Jvc29mdCUyMElkZW50aXR5JTIwVmVy
# aWZpY2F0aW9uJTIwUm9vdCUyMENlcnRpZmljYXRlJTIwQXV0aG9yaXR5JTIwMjAy
# MC5jcnQwLQYIKwYBBQUHMAGGIWh0dHA6Ly9vbmVvY3NwLm1pY3Jvc29mdC5jb20v
# b2NzcDANBgkqhkiG9w0BAQwFAAOCAgEAfyUqnv7Uq+rdZgrbVyNMul5skONbhls5
# fccPlmIbzi+OwVdPQ4H55v7VOInnmezQEeW4LqK0wja+fBznANbXLB0KrdMCbHQp
# bLvG6UA/Xv2pfpVIE1CRFfNF4XKO8XYEa3oW8oVH+KZHgIQRIwAbyFKQ9iyj4aOW
# eAzwk+f9E5StNp5T8FG7/VEURIVWArbAzPt9ThVN3w1fAZkF7+YU9kbq1bCR2YD+
# MtunSQ1Rft6XG7b4e0ejRA7mB2IoX5hNh3UEauY0byxNRG+fT2MCEhQl9g2i2fs6
# VOG19CNep7SquKaBjhWmirYyANb0RJSLWjinMLXNOAga10n8i9jqeprzSMU5ODmr
# MCJE12xS/NWShg/tuLjAsKP6SzYZ+1Ry358ZTFcx0FS/mx2vSoU8s8HRvy+rnXqy
# UJ9HBqS0DErVLjQwK8VtsBdekBmdTbQVoCgPCqr+PDPB3xajYnzevs7eidBsM71P
# INK2BoE2UfMwxCCX3mccFgx6UsQeRSdVVVNSyALQe6PT12418xon2iDGE81OGCre
# LzDcMAZnrUAx4XQLUz6ZTl65yPUiOh3k7Yww94lDf+8oG2oZmDh5O1Qe38E+M3vh
# KwmzIeoB1dVLlz4i3IpaDcR+iuGjH2TdaC1ZOmBXiCRKJLj4DT2uhJ04ji+tHD6n
# 58vhavFIrmcxghqRMIIajQIBATBxMFoxCzAJBgNVBAYTAlVTMR4wHAYDVQQKExVN
# aWNyb3NvZnQgQ29ycG9yYXRpb24xKzApBgNVBAMTIk1pY3Jvc29mdCBJRCBWZXJp
# ZmllZCBDUyBFT0MgQ0EgMDMCEzMADlCgHMDpGqhTOBMAAAAOUKAwDQYJYIZIAWUD
# BAIBBQCgXjAQBgorBgEEAYI3AgEMMQIwADAZBgkqhkiG9w0BCQMxDAYKKwYBBAGC
# NwIBBDAvBgkqhkiG9w0BCQQxIgQg0FNOe+tZOVI7mo7lUVon08Dhp9XZxisMfWil
# QsAyE1owDQYJKoZIhvcNAQEBBQAEggGAZjRl/6bq3QmGz1FMx5oMCWgFk6/3/VZa
# FQ2SLj9/3Zh8wNqRj3CjeEGkT2AWjXOPIpXqsGzoonc+7Hl6EMiCz292sS3TF5IR
# XfawuYWlAJRWpD/BNM6VfdNypAjp8qQ9RsKoqmFPucZLcyPyLLuEIMbaWE8Qn2kK
# 4NH5a2eD/RebRj9CMcDekbwvwEotIoNfoKgPKq0dbcaRD3KMq6X4D3su4zCagWge
# xsQjIketmy4sxtAscpLZuz8uyWp1gKb8IgsDMW+AusWxq+GPxXNpdqhv071zgwwN
# VVudl2affNKPvNyyie5XEGF8wWS5cemNAGNv5CIEIIt8PkLnzZo5O3bLktZRYSuH
# t7+kg63EEQUzssRVmknT1LSNpdqvVVeVILp77qcIQYmydut4fPmfY6erof6OfAHZ
# nmTnq8QFfwhgUj0z5CbENa7jOaKOZS8yNynoPmf/wTUle0HctaAwwTWRnQTTtTAX
# aIvVsvN5pZ5Hp7Jdf/0KySbR/ZOrz6IGoYIYETCCGA0GCisGAQQBgjcDAwExghf9
# MIIX+QYJKoZIhvcNAQcCoIIX6jCCF+YCAQMxDzANBglghkgBZQMEAgEFADCCAWIG
# CyqGSIb3DQEJEAEEoIIBUQSCAU0wggFJAgEBBgorBgEEAYRZCgMBMDEwDQYJYIZI
# AWUDBAIBBQAEIIsR20SjzMXOpKI2FW4wCnyrhtiRETzQIS5CR9hoa7wiAgZrKo+k
# 2QgYEzIwMjYxMjIzMTUwNjAzLjMxM1owBIACAfSggeGkgd4wgdsxCzAJBgNVBAYT
# AlVTMRMwEQYDVQQIEwpXYXNoaW5ndG9uMRAwDgYDVQQHEwdSZWRtb25kMR4wHAYD
# VQQKExVNaWNyb3NvZnQgQ29ycG9yYXRpb24xJTAjBgNVBAsTHE1pY3Jvc29mdCBB
# bWVyaWNhIE9wZXJhdGlvbnMxJzAlBgNVBAsTHm5TaGllbGQgVFNTIEVTTjo3QTAw
# LTA1RTAtRDk0NzE1MDMGA1UEAxMsTWljcm9zb2Z0IFB1YmxpYyBSU0EgVGltZSBT
# dGFtcGluZyBBdXRob3JpdHmggg8hMIIHgjCCBWqgAwIBAgITMwAAAAXlzw//Zi7J
# hwAAAAAABTANBgkqhkiG9w0BAQwFADB3MQswCQYDVQQGEwJVUzEeMBwGA1UEChMV
# TWljcm9zb2Z0IENvcnBvcmF0aW9uMUgwRgYDVQQDEz9NaWNyb3NvZnQgSWRlbnRp
# dHkgVmVyaWZpY2F0aW9uIFJvb3QgQ2VydGlmaWNhdGUgQXV0aG9yaXR5IDIwMjAw
# HhcNMjAxMTE5MjAzMjMxWhcNMzUxMTE5MjA0MjMxWjBhMQswCQYDVQQGEwJVUzEe
# MBwGA1UEChMVTWljcm9zb2Z0IENvcnBvcmF0aW9uMTIwMAYDVQQDEylNaWNyb3Nv
# ZnQgUHVibGljIFJTQSBUaW1lc3RhbXBpbmcgQ0EgMjAyMDCCAiIwDQYJKoZIhvcN
# AQEBBQADggIPADCCAgoCggIBAJ5851Jj/eDFnwV9Y7UGIqMcHtfnlzPREwW9ZUZH
# d5HBXXBvf7KrQ5cMSqFSHGqg2/qJhYqOQxwuEQXG8kB41wsDJP5d0zmLYKAY8Zxv
# 3lYkuLDsfMuIEqvGYOPURAH+Ybl4SJEESnt0MbPEoKdNihwM5xGv0rGofJ1qOYST
# Ncc55EbBT7uq3wx3mXhtVmtcCEr5ZKTkKKE1CxZvNPWdGWJUPC6e4uRfWHIhZcgC
# sJ+sozf5EeH5KrlFnxpjKKTavwfFP6XaGZGWUG8TZaiTogRoAlqcevbiqioUz1Yt
# 4FRK53P6ovnUfANjIgM9JDdJ4e0qiDRm5sOTiEQtBLGd9Vhd1MadxoGcHrRCsS5r
# O9yhv2fjJHrmlQ0EIXmp4DhDBieKUGR+eZ4CNE3ctW4uvSDQVeSp9h1SaPV8UWEf
# yTxgGjOsRpeexIveR1MPTVf7gt8hY64XNPO6iyUGsEgt8c2PxF87E+CO7A28TpjN
# q5eLiiunhKbq0XbjkNoU5JhtYUrlmAbpxRjb9tSreDdtACpm3rkpxp7AQndnI0Sh
# u/fk1/rE3oWsDqMX3jjv40e8KN5YsJBnczyWB4JyeeFMW3JBfdeAKhzohFe8U5w9
# WuvcP1E8cIxLoKSDzCCBOu0hWdjzKNu8Y5SwB1lt5dQhABYyzR3dxEO/T1K/BVF3
# rV69AgMBAAGjggIbMIICFzAOBgNVHQ8BAf8EBAMCAYYwEAYJKwYBBAGCNxUBBAMC
# AQAwHQYDVR0OBBYEFGtpKDo1L0hjQM972K9J6T7ZPdshMFQGA1UdIARNMEswSQYE
# VR0gADBBMD8GCCsGAQUFBwIBFjNodHRwOi8vd3d3Lm1pY3Jvc29mdC5jb20vcGtp
# b3BzL0RvY3MvUmVwb3NpdG9yeS5odG0wEwYDVR0lBAwwCgYIKwYBBQUHAwgwGQYJ
# KwYBBAGCNxQCBAweCgBTAHUAYgBDAEEwDwYDVR0TAQH/BAUwAwEB/zAfBgNVHSME
# GDAWgBTIftJqhSobyhmYBAcnz1AQT2ioojCBhAYDVR0fBH0wezB5oHegdYZzaHR0
# cDovL3d3dy5taWNyb3NvZnQuY29tL3BraW9wcy9jcmwvTWljcm9zb2Z0JTIwSWRl
# bnRpdHklMjBWZXJpZmljYXRpb24lMjBSb290JTIwQ2VydGlmaWNhdGUlMjBBdXRo
# b3JpdHklMjAyMDIwLmNybDCBlAYIKwYBBQUHAQEEgYcwgYQwgYEGCCsGAQUFBzAC
# hnVodHRwOi8vd3d3Lm1pY3Jvc29mdC5jb20vcGtpb3BzL2NlcnRzL01pY3Jvc29m
# dCUyMElkZW50aXR5JTIwVmVyaWZpY2F0aW9uJTIwUm9vdCUyMENlcnRpZmljYXRl
# JTIwQXV0aG9yaXR5JTIwMjAyMC5jcnQwDQYJKoZIhvcNAQEMBQADggIBAF+Idsd+
# bbVaFXXnTHho+k7h2ESZJRWluLE0Oa/pO+4ge/XEizXvhs0Y7+KVYyb4nHlugBes
# nFqBGEdC2IWmtKMyS1OWIviwpnK3aL5JedwzbeBF7POyg6IGG/XhhJ3UqWeWTO+C
# zb1c2NP5zyEh89F72u9UIw+IfvM9lzDmc2O2END7MPnrcjWdQnrLn1Ntday7JSyr
# DvBdmgbNnCKNZPmhzoa8PccOiQljjTW6GePe5sGFuRHzdFt8y+bN2neF7Zu8hTO1
# I64XNGqst8S+w+RUdie8fXC1jKu3m9KGIqF4aldrYBamyh3g4nJPj/LR2CBaLyD+
# 2BuGZCVmoNR/dSpRCxlot0i79dKOChmoONqbMI8m04uLaEHAv4qwKHQ1vBzbV/nG
# 89LDKbRSSvijmwJwxRxLLpMQ/u4xXxFfR4f/gksSkbJp7oqLwliDm/h+w0aJ/U5c
# cnYhYb7vPKNMN+SZDWycU5ODIRfyoGl59BsXR/HpRGtiJquOYGmvA/pk5vC1lcnb
# eMrcWD/26ozePQ/TWfNXKBOmkFpvPE8CH+EeGGWzqTCjdAsno2jzTeNSxlx3glDG
# Jgcdz5D/AAxw9Sdgq/+rY7jjgs7X6fqPTXPmaCAJKVHAP19oEjJIBwD1LyHbaEgB
# xFCogYSOiUIr0Xqcr1nJfiWG2GwYe6ZoAF1bMIIHlzCCBX+gAwIBAgITMwAAAF3G
# OXhPQH0z/QAAAAAAXTANBgkqhkiG9w0BAQwFADBhMQswCQYDVQQGEwJVUzEeMBwG
# A1UEChMVTWljcm9zb2Z0IENvcnBvcmF0aW9uMTIwMAYDVQQDEylNaWNyb3NvZnQg
# UHVibGljIFJTQSBUaW1lc3RhbXBpbmcgQ0EgMjAyMDAeFw0yNjA5MTcxODU3MjFa
# Fw0yNzA5MTQxODU3MjFaMIHbMQswCQYDVQQGEwJVUzETMBEGA1UECBMKV2FzaGlu
# Z3RvbjEQMA4GA1UEBxMHUmVkbW9uZDEeMBwGA1UEChMVTWljcm9zb2Z0IENvcnBv
# cmF0aW9uMSUwIwYDVQQLExxNaWNyb3NvZnQgQW1lcmljYSBPcGVyYXRpb25zMScw
# JQYDVQQLEx5uU2hpZWxkIFRTUyBFU046N0EwMC0wNUUwLUQ5NDcxNTAzBgNVBAMT
# LE1pY3Jvc29mdCBQdWJsaWMgUlNBIFRpbWUgU3RhbXBpbmcgQXV0aG9yaXR5MIIC
# IjANBgkqhkiG9w0BAQEFAAOCAg8AMIICCgKCAgEAnfeo3PEUD4ms6oOxxnr50+xX
# sYIC89uEGj2MMjXhwsmk31IRN7u7diRWxUr1PfVqZUQSwpJ0NlB4Np5ImpQ2wio7
# MbAEu7GT9fw2VlGJBdanG87gNKKRr91ipU6R+HS2vsmGSAkX1uKg/LAuUttZ9HMk
# 4IZPt2jyP/UsUxNB8MEsDb+1jVODSksDGZytN2ImF85UbZ84sAGzkIwapHjVjLIO
# cI07nfunp/8psYD+l4G6TTV+QI9KyBKpHGg945xF5Bju8jo7auPPnHvMSj2hzGfn
# ZKw8FlPqmAepuXClZRvpvtqHPLze6bgMLRIy9R/SGyb/T7723i9CavF5VxM11REB
# vBcNQtX1QvZ3zWqMPpk9u4sKgnacVVrB6V2+z1gl5PiaEbQ6k/7sii90m7buyp1n
# hPxtVaup3up25vs0kAOaOJPOnzG4uZCsB0NH8+EENAWCDP6PzxLnVmbKJwdydCRW
# 0Q8qL+SyIdJXMrKx85c4MTNr0hmnjmatRWP8lMij6edIYWPLxIWx5dJOYn4aVEmF
# 5GeFAoZRKxzPQw1jfUQnEA7xJ0+olpHbPfQbxi8k2BOLSlQzHR5vAa2q4X+X7KPg
# XV/PRIOYJnUuKSqmk0Sy2LEkfBrfZ9v35qpv5QYFH8DWGvShGglZsBuJMIXVLIyT
# 1siEJ89fYmAsMM39jM0CAwEAAaOCAcswggHHMB0GA1UdDgQWBBRD2wpdmU7wfh5W
# 7f3lqGjIf1rnuTAfBgNVHSMEGDAWgBRraSg6NS9IY0DPe9ivSek+2T3bITBsBgNV
# HR8EZTBjMGGgX6BdhltodHRwOi8vd3d3Lm1pY3Jvc29mdC5jb20vcGtpb3BzL2Ny
# bC9NaWNyb3NvZnQlMjBQdWJsaWMlMjBSU0ElMjBUaW1lc3RhbXBpbmclMjBDQSUy
# MDIwMjAuY3JsMHkGCCsGAQUFBwEBBG0wazBpBggrBgEFBQcwAoZdaHR0cDovL3d3
# dy5taWNyb3NvZnQuY29tL3BraW9wcy9jZXJ0cy9NaWNyb3NvZnQlMjBQdWJsaWMl
# MjBSU0ElMjBUaW1lc3RhbXBpbmclMjBDQSUyMDIwMjAuY3J0MAwGA1UdEwEB/wQC
# MAAwFgYDVR0lAQH/BAwwCgYIKwYBBQUHAwgwDgYDVR0PAQH/BAQDAgeAMGYGA1Ud
# IARfMF0wUQYMKwYBBAGCN0yDfQEBMEEwPwYIKwYBBQUHAgEWM2h0dHA6Ly93d3cu
# bWljcm9zb2Z0LmNvbS9wa2lvcHMvRG9jcy9SZXBvc2l0b3J5Lmh0bTAIBgZngQwB
# BAIwDQYJKoZIhvcNAQEMBQADggIBAELIRPApwy7XbiTh4WhtQ6gKfJeKC1/pHJUN
# X+CMvvdgV8Feg7o4paA4m/pCs0+vNxB/LSQLrSzjZgJrhpRaATTi2ih2jaUcn12K
# axfa+BjVHMysfIYjGY9GhIlaZR1m+sPaktieppf8rIz/lX8+Wx7ozgaFEYnU076R
# 6tCbF3VxO5/BybUrXHMIMocNtQZ7eQtHcwE2wgotoGzmz0uU2gJiL7nWvl4fatCU
# ctOWBCYOH90rTvdUON0+VtABpas/mhXurQypBVWbITPirdcHiEqAe2KcUHMCeazB
# sUvhHfIsQ0KxHeIPADpYJkVRNMxBCighDoitsHLQX74/4cIk8xKPo6CQ5eY1AUIu
# WY6DiXQ4FmjVOg+gIEMieDyOQiukmMTdMc6YK3kYH/XbyxkSUKzs6Gr8HkkBZiU3
# syLke3CadevKdo/hFXSPZuLWWvV5hjo3ad8x4Pg3oWouH9vP+wmrrDzVKa/pnHRY
# RkCic+lJKCMc+4IFc8w9g5SCkoU+n4nCxgwCO68qPyacs1OGxlVq34wfwwdCILMR
# 7ctM5voCfP6r7G67X4PUfXW5DJwo6ZHed1zroRj4jIaxZ5L9INnuS9cValdwr+NY
# Im5nk5sQAJzBp7u6UbvyGbtWXYPNtx2Jvv8RNYTTzPqaFaJ2YzmaYOts5AbDvyRH
# 2vNhyZNKMYIHQzCCBz8CAQEweDBhMQswCQYDVQQGEwJVUzEeMBwGA1UEChMVTWlj
# cm9zb2Z0IENvcnBvcmF0aW9uMTIwMAYDVQQDEylNaWNyb3NvZnQgUHVibGljIFJT
# QSBUaW1lc3RhbXBpbmcgQ0EgMjAyMAITMwAAAF3GOXhPQH0z/QAAAAAAXTANBglg
# hkgBZQMEAgEFAKCCBJwwEQYLKoZIhvcNAQkQAg8xAgUAMBoGCSqGSIb3DQEJAzEN
# BgsqhkiG9w0BCRABBDAcBgkqhkiG9w0BCQUxDxcNMjYxMjIzMTUwNjAzWjAvBgkq
# hkiG9w0BCQQxIgQgRpKTLQEInIWkzI22B4YlpCc8G+OhxVKddZWkWqJNOhMwgbkG
# CyqGSIb3DQEJEAIvMYGpMIGmMIGjMIGgBCAtNWRLb+nz7kJioWWnRqK5hoUAQ15v
# 3MvrF73cxAJKXTB8MGWkYzBhMQswCQYDVQQGEwJVUzEeMBwGA1UEChMVTWljcm9z
# b2Z0IENvcnBvcmF0aW9uMTIwMAYDVQQDEylNaWNyb3NvZnQgUHVibGljIFJTQSBU
# aW1lc3RhbXBpbmcgQ0EgMjAyMAITMwAAAF3GOXhPQH0z/QAAAAAAXTCCA14GCyqG
# SIb3DQEJEAISMYIDTTCCA0mhggNFMIIDQTCCAikCAQEwggEJoYHhpIHeMIHbMQsw
# CQYDVQQGEwJVUzETMBEGA1UECBMKV2FzaGluZ3RvbjEQMA4GA1UEBxMHUmVkbW9u
# ZDEeMBwGA1UEChMVTWljcm9zb2Z0IENvcnBvcmF0aW9uMSUwIwYDVQQLExxNaWNy
# b3NvZnQgQW1lcmljYSBPcGVyYXRpb25zMScwJQYDVQQLEx5uU2hpZWxkIFRTUyBF
# U046N0EwMC0wNUUwLUQ5NDcxNTAzBgNVBAMTLE1pY3Jvc29mdCBQdWJsaWMgUlNB
# IFRpbWUgU3RhbXBpbmcgQXV0aG9yaXR5oiMKAQEwBwYFKw4DAhoDFQC9p7q1tbGA
# zwdowGwPEcSazJaQ9aBnMGWkYzBhMQswCQYDVQQGEwJVUzEeMBwGA1UEChMVTWlj
# cm9zb2Z0IENvcnBvcmF0aW9uMTIwMAYDVQQDEylNaWNyb3NvZnQgUHVibGljIFJT
# QSBUaW1lc3RhbXBpbmcgQ0EgMjAyMDANBgkqhkiG9w0BAQsFAAIFAO7WX6MwIhgP
# MjAyNjEyMjMxNDU2MzVaGA8yMDI2MTIyNDE0NTYzNVowdDA6BgorBgEEAYRZCgQB
# MSwwKjAKAgUA7tZfowIBADAHAgEAAgIHhzAHAgEAAgISGTAKAgUA7texIwIBADA2
# BgorBgEEAYRZCgQCMSgwJjAMBgorBgEEAYRZCgMCoAowCAIBAAIDB6EgoQowCAIB
# AAIDAYagMA0GCSqGSIb3DQEBCwUAA4IBAQBiP2FbT2hTjH/a6pVc6kL3i1C/C4Qk
# 9EkPUq0Nx61sHABW884UvsW52RwowC9Yoo/SFIJw556DrjI4G3rNP+GgAHyXw1xz
# OPdQXhbYAwtqzFYsGGvYrT7wVMaytyqLKGptiepoTB0yB47chH1Qk2hSq4K8xk7Z
# l3thMBaKhy5PG3cVOSn5Dri6L56CKSEv2jAA3gvUix6mFMsUvHsTtHw/k45x+9GG
# NJF81F8lnwQQxc4djTQwC/cmdl2W/dgcSmsPfKOXdTn4poMKiSf4htjnZldvzm3H
# 4+x/brFh988recBij6kMA3i3naTNxyaiRvf11By0oo4DTptS9ys4Ds03MA0GCSqG
# SIb3DQEBAQUABIICAI25eLIr9YhLd18g3QJ/6/PRArDxviJekkUsA1+g7pU5bwmX
# qqCVO6QrSidNoOpV0R2bX4lOWVE4kMD34FQOZrLsvKJtq9cP6K/1Qz7yOf49L9p7
# 5mB0RpIWPZ+lG6d1r6NEbOApXH1GDj2/oIK5Gbp2jnTLvfaxBkMIDH1QDTdQUe67
# ROWJg3CenVzWnc8jFeGMgfz0eTIfVGy2LB1MnpR/c37EYVcmYyiYCaWjFbAal5ln
# Ph75bfYBoFFDncMtg+2bFF6KDJ9mjSgwpTsWyIxKzOkFPfgjAbW6YFbZyUhB+ZUK
# oQIhA/hJxmZIlYE6atG6IyVozDNSgsr0PvO/KztP9Kq9dawjqUjK+BQgnuQg/ifq
# 3QALR4LfSYZqdzrDTB931mfftUGSyRWVLDWIAQswbxujU85odNpCzL2ldGzhfSv5
# RgOha8d31WjbppbbTVdSElF9qqD9MA9YB1ZmM4QTAhaBpS9D8lkEev6UVRBDe/4D
# tNXSidGHAbP9hJCOCl1s+OOxOZqTvL8OG5JSc67Oo4NBQnK6xIM1w0aCAD9sonNi
# TNMlYqCt2oMMEQutgB3bIuBFcMbAc3Z89zKg+EG5koAixHhhzwKt9L5+QzKqnnAB
# EMWgE3Ikg4oTlaR6RTm07nB674BCZsLJlRMXM8GLv/mXag1cXY4gUV6CqS2H
# SIG # End signature block
