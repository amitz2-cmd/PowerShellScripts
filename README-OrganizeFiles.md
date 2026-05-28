# Organize-FilesAndFreeSpace.ps1

A cross-platform PowerShell script (Windows 5.1+ and macOS/Linux via PowerShell Core 7+) that organizes your files and frees up disk space in three phases.

## What It Does

| Phase | Action |
|---|---|
| 1. Organize | Moves files in Downloads, Desktop, and Documents into `Category/YYYY/MM` subfolders |
| 2. Temp Clean | Deletes files from system temp directories (`%TEMP%` on Windows, `$TMPDIR`/`/tmp` on macOS) |
| 3. Duplicates | Finds duplicate files (via SHA-256 hash) and lets you choose which to delete |

**Default mode is dry-run** — it shows a full preview of every change without touching anything. Use `-Execute` to apply changes.

## Quick Start

```powershell
# Preview what would happen (safe, no changes made)
.\Organize-FilesAndFreeSpace.ps1

# Apply all changes (you'll be asked to confirm before anything is deleted/moved)
.\Organize-FilesAndFreeSpace.ps1 -Execute

# Organize a custom folder only
.\Organize-FilesAndFreeSpace.ps1 -Execute -AdditionalPaths "D:\MyFiles" -SkipTempClean -SkipDuplicates

# Quiet mode with a log file
.\Organize-FilesAndFreeSpace.ps1 -Execute -Quiet -LogPath "$HOME\organizer.log"
```

## Parameters

| Parameter | Type | Default | Description |
|---|---|---|---|
| `-AdditionalPaths` | `string[]` | `@()` | Extra folders to process alongside the standard ones |
| `-Execute` | switch | off | Apply changes (default is preview/dry-run) |
| `-SkipOrganize` | switch | off | Skip the file organization phase |
| `-SkipTempClean` | switch | off | Skip the temp file cleanup phase |
| `-SkipDuplicates` | switch | off | Skip the duplicate detection phase |
| `-MinFileSizeKB` | int | `0` | Ignore files smaller than this size in KB |
| `-Quiet` | switch | off | Show summary only, suppress per-file output |
| `-LogPath` | string | `""` | Write a plain-text log to this path |

## File Organization Structure

Files are sorted by type first, then by the year and month of their creation date:

```
Downloads/
├── Images/
│   ├── 2024/
│   │   ├── 01/   ← January 2024
│   │   └── 08/   ← August 2024
│   └── 2025/
├── Videos/
├── Documents/
├── Audio/
├── Archives/
├── Code/
├── Executables/
└── Other/
```

**Supported file types:**

| Category | Extensions |
|---|---|
| Images | jpg, jpeg, png, gif, bmp, tiff, heic, webp, svg, raw, cr2, nef, arw |
| Videos | mp4, mov, avi, mkv, wmv, flv, m4v, webm, mpeg, 3gp |
| Audio | mp3, aac, wav, flac, ogg, m4a, wma, aiff, opus |
| Documents | pdf, doc/x, xls/x, ppt/x, txt, rtf, csv, md, pages, numbers, key, odt |
| Archives | zip, tar.gz, gz, bz2, 7z, rar, xz, dmg, iso |
| Code | ps1, py, js, ts, sh, rb, go, java, cs, cpp, html, css, json, xml, yaml, sql |
| Executables | exe, msi, pkg, deb, rpm |

## Safety Features

- **Dry-run by default** — nothing changes unless you pass `-Execute`
- **Confirmation prompt** — even with `-Execute`, you must type `YES` before changes are applied
- **No force-deletes** — read-only files and symlinks are always skipped
- **Conflict resolution** — if two files would land at the same destination, the second is renamed with a `_1`, `_2` suffix
- **Per-file error handling** — a single inaccessible file never stops the whole run; errors are counted and shown in the summary

## Requirements

- **Windows**: PowerShell 5.1 or PowerShell 7+
- **macOS / Linux**: [PowerShell 7+](https://learn.microsoft.com/en-us/powershell/scripting/install/installing-powershell)
