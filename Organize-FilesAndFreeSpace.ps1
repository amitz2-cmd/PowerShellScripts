<#
.SYNOPSIS
    Organizes files by type and date, cleans temp files, and removes duplicates.
    Works on both Windows and macOS (PowerShell 5.1+ and PowerShell Core 7+).

.DESCRIPTION
    Three phases:
      1. ORGANIZE  - Moves files into Category/YYYY/MM subfolders
      2. TEMP CLEAN - Deletes files from system temp directories
      3. DUPLICATES - Detects and optionally removes duplicate files (SHA-256)

    Default mode is dry-run (preview only). Use -Execute to apply changes.

.PARAMETER AdditionalPaths
    Extra folder paths to process, in addition to Downloads/Desktop/Documents.

.PARAMETER Execute
    Apply changes. Without this flag the script only previews (dry-run).

.PARAMETER SkipOrganize
    Skip Phase 1 (file organization).

.PARAMETER SkipTempClean
    Skip Phase 2 (temp file cleanup).

.PARAMETER SkipDuplicates
    Skip Phase 3 (duplicate detection/removal).

.PARAMETER MinFileSizeKB
    Ignore files smaller than this size in KB (default: 0, process all files).

.PARAMETER Quiet
    Suppress per-file output lines; show summary only.

.PARAMETER LogPath
    Write a plain-text log to this file path.

.EXAMPLE
    # Preview what would happen (dry-run)
    .\Organize-FilesAndFreeSpace.ps1

.EXAMPLE
    # Apply all changes
    .\Organize-FilesAndFreeSpace.ps1 -Execute

.EXAMPLE
    # Organize a custom folder only, no temp clean or duplicate scan
    .\Organize-FilesAndFreeSpace.ps1 -Execute -AdditionalPaths "D:\MyFiles" -SkipTempClean -SkipDuplicates

.EXAMPLE
    # Quiet mode with a log file
    .\Organize-FilesAndFreeSpace.ps1 -Execute -Quiet -LogPath "$HOME\organizer.log"
#>

[CmdletBinding(SupportsShouldProcess)]
param(
    [string[]] $AdditionalPaths = @(),
    [switch]   $Execute,
    [switch]   $SkipOrganize,
    [switch]   $SkipTempClean,
    [switch]   $SkipDuplicates,
    [int]      $MinFileSizeKB = 0,
    [switch]   $Quiet,
    [string]   $LogPath = ""
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Continue'

#region CONFIGURATION

$script:FileTypeMap = @{
    Images      = @('.jpg','.jpeg','.png','.gif','.bmp','.tiff','.tif','.heic','.heif','.webp','.svg','.raw','.cr2','.nef','.arw')
    Videos      = @('.mp4','.mov','.avi','.mkv','.wmv','.flv','.m4v','.webm','.mpeg','.mpg','.3gp')
    Audio       = @('.mp3','.aac','.wav','.flac','.ogg','.m4a','.wma','.aiff','.opus')
    Documents   = @('.pdf','.doc','.docx','.xls','.xlsx','.ppt','.pptx','.txt','.rtf','.csv','.md','.pages','.numbers','.key','.odt','.ods','.odp')
    Archives    = @('.zip','.gz','.bz2','.7z','.rar','.xz','.tgz','.dmg','.iso','.tar')
    Code        = @('.ps1','.py','.js','.ts','.sh','.rb','.go','.java','.cs','.cpp','.c','.h','.html','.css','.json','.xml','.yaml','.yml','.toml','.sql','.bat','.cmd')
    Executables = @('.exe','.msi','.pkg','.deb','.rpm')
}

# Build reverse lookup: extension -> category (O(1))
$script:ExtToCategory = @{}
foreach ($cat in $script:FileTypeMap.Keys) {
    foreach ($ext in $script:FileTypeMap[$cat]) {
        $script:ExtToCategory[$ext] = $cat
    }
}

# Log buffer for -LogPath output (plain text, no ANSI)
$script:LogLines = [System.Collections.Generic.List[string]]::new()

#endregion

#region HELPERS

function Get-PlatformPaths {
    $onWindows = if ($null -ne $IsWindows) { $IsWindows } else { $PSVersionTable.PSEdition -eq 'Desktop' }

    if ($onWindows) {
        $home_    = [Environment]::GetFolderPath('UserProfile')
        $desktop  = [Environment]::GetFolderPath('Desktop')
        $docs     = [Environment]::GetFolderPath('MyDocuments')
        $downloads = Join-Path $home_ 'Downloads'
        $tempDirs  = @($env:TEMP, $env:TMP) | Where-Object { $_ } | Sort-Object -Unique
        $platform  = 'Windows'
    } else {
        $home_    = $env:HOME
        $desktop  = Join-Path $home_ 'Desktop'
        $docs     = Join-Path $home_ 'Documents'
        $downloads = Join-Path $home_ 'Downloads'
        $tempDirs  = @($env:TMPDIR, '/tmp') | Where-Object { $_ } | Sort-Object -Unique
        $platform  = if ($IsMacOS) { 'macOS' } else { 'Linux' }
    }

    $standardFolders = @($downloads, $desktop, $docs) | Where-Object {
        $_ -and (Test-Path $_)
    }

    return @{
        Platform        = $platform
        StandardFolders = $standardFolders
        TempDirs        = $tempDirs | Where-Object { $_ -and (Test-Path $_) }
    }
}

function Get-FileCategory([System.IO.FileInfo]$File) {
    # Special-case .tar.gz before single-extension lookup
    if ($File.Name.EndsWith('.tar.gz', [System.StringComparison]::OrdinalIgnoreCase)) {
        return 'Archives'
    }
    $ext = $File.Extension.ToLower()
    if ($script:ExtToCategory.ContainsKey($ext)) {
        return $script:ExtToCategory[$ext]
    }
    return 'Other'
}

function Get-TargetSubPath([System.IO.FileInfo]$File, [string]$Category) {
    $date = if ($File.CreationTime -lt $File.LastWriteTime) { $File.CreationTime } else { $File.LastWriteTime }
    $year  = $date.ToString('yyyy')
    $month = $date.ToString('MM')
    return Join-Path $Category (Join-Path $year $month)
}

function Get-FileSHA256([string]$Path) {
    try {
        $sha256 = [System.Security.Cryptography.SHA256]::Create()
        $stream = [System.IO.File]::OpenRead($Path)
        try {
            $hashBytes = $sha256.ComputeHash($stream)
            return [System.BitConverter]::ToString($hashBytes) -replace '-',''
        } finally {
            $stream.Dispose()
            $sha256.Dispose()
        }
    } catch {
        return $null
    }
}

function Resolve-DestinationConflict([string]$DestPath) {
    if (-not (Test-Path $DestPath)) { return $DestPath }
    $dir  = Split-Path $DestPath -Parent
    $name = [System.IO.Path]::GetFileNameWithoutExtension($DestPath)
    $ext  = [System.IO.Path]::GetExtension($DestPath)
    $i = 1
    do {
        $candidate = Join-Path $dir "${name}_${i}${ext}"
        $i++
    } while (Test-Path $candidate)
    return $candidate
}

function Format-Bytes([long]$Bytes) {
    if ($Bytes -ge 1GB) { return '{0:N1} GB' -f ($Bytes / 1GB) }
    if ($Bytes -ge 1MB) { return '{0:N1} MB' -f ($Bytes / 1MB) }
    if ($Bytes -ge 1KB) { return '{0:N1} KB' -f ($Bytes / 1KB) }
    return "$Bytes B"
}

# Write a line to console (with colour) and buffer it for the log (plain)
function Write-Out {
    param(
        [string] $Text,
        [string] $Color = 'White',
        [switch] $NoConsole   # suppress console output when -Quiet is active for per-file lines
    )
    if (-not $NoConsole) {
        Write-Host $Text -ForegroundColor $Color
    }
    $script:LogLines.Add($Text)
}

#endregion

#region PHASE 1 — ORGANIZE

function Invoke-OrganizeFolder {
    param(
        [string]  $FolderPath,
        [bool]    $IsDryRun,
        [ref]     $MoveCount,
        [ref]     $MoveBytes,
        [ref]     $ErrorCount
    )

    $files = try {
        Get-ChildItem -LiteralPath $FolderPath -File -Recurse -ErrorAction SilentlyContinue |
            Where-Object {
                -not $_.LinkType -and
                ($MinFileSizeKB -eq 0 -or $_.Length -ge ($MinFileSizeKB * 1KB))
            }
    } catch {
        Write-Warning "Cannot enumerate '$FolderPath': $_"
        $ErrorCount.Value++
        return
    }

    foreach ($file in $files) {
        try {
            $category    = Get-FileCategory $file
            $subPath     = Get-TargetSubPath $file $category
            $destDir     = Join-Path $FolderPath $subPath
            $destFile    = Join-Path $destDir $file.Name

            # Skip if file is already in the correct location
            if ($file.DirectoryName -eq $destDir) { continue }

            $destFile = Resolve-DestinationConflict $destFile

            if (-not $Quiet) {
                Write-Out "  $($file.FullName)" -Color White -NoConsole:$false
                Write-Out "      -> $destFile" -Color Cyan -NoConsole:$false
            } else {
                $script:LogLines.Add("  $($file.FullName)")
                $script:LogLines.Add("      -> $destFile")
            }

            if (-not $IsDryRun) {
                if (-not (Test-Path $destDir)) {
                    New-Item -ItemType Directory -Path $destDir -Force | Out-Null
                }
                Move-Item -LiteralPath $file.FullName -Destination $destFile -ErrorAction Stop
            }

            $MoveCount.Value++
            $MoveBytes.Value += $file.Length
        } catch {
            Write-Warning "  Error processing '$($file.FullName)': $_"
            $ErrorCount.Value++
        }
    }
}

#endregion

#region PHASE 2 — TEMP CLEAN

function Invoke-TempClean {
    param(
        [string[]] $TempDirs,
        [bool]     $IsDryRun,
        [ref]      $DeleteCount,
        [ref]      $DeleteBytes,
        [ref]      $ErrorCount
    )

    foreach ($tempDir in $TempDirs) {
        $items = try {
            Get-ChildItem -LiteralPath $tempDir -Recurse -ErrorAction SilentlyContinue |
                Where-Object { -not $_.PSIsContainer -and -not $_.LinkType }
        } catch {
            Write-Warning "Cannot enumerate temp dir '$tempDir': $_"
            $ErrorCount.Value++
            continue
        }

        foreach ($item in $items) {
            try {
                if ($item.IsReadOnly) {
                    Write-Verbose "Skipping read-only: $($item.FullName)"
                    continue
                }

                $sizeStr = Format-Bytes $item.Length
                if (-not $Quiet) {
                    Write-Out "  $($item.FullName)  [$sizeStr]" -Color Yellow
                } else {
                    $script:LogLines.Add("  $($item.FullName)  [$sizeStr]")
                }

                if (-not $IsDryRun) {
                    Remove-Item -LiteralPath $item.FullName -Force -ErrorAction Stop
                }

                $DeleteCount.Value++
                $DeleteBytes.Value += $item.Length
            } catch {
                Write-Warning "  Error deleting '$($item.FullName)': $_"
                $ErrorCount.Value++
            }
        }
    }
}

#endregion

#region PHASE 3 — DUPLICATES

function Build-HashIndex {
    param(
        [string[]] $Folders
    )

    $allFiles = [System.Collections.Generic.List[System.IO.FileInfo]]::new()
    foreach ($folder in $Folders) {
        if (-not (Test-Path $folder)) { continue }
        try {
            Get-ChildItem -LiteralPath $folder -File -Recurse -ErrorAction SilentlyContinue |
                Where-Object {
                    -not $_.LinkType -and
                    ($MinFileSizeKB -eq 0 -or $_.Length -ge ($MinFileSizeKB * 1KB))
                } |
                ForEach-Object { $allFiles.Add($_) }
        } catch {
            Write-Warning "Cannot enumerate '$folder' for duplicate scan: $_"
        }
    }

    # Pass 1: group by size, discard singletons
    $sizeGroups = $allFiles | Group-Object -Property Length | Where-Object { $_.Count -gt 1 }

    if (-not $sizeGroups) { return @{} }

    $hashMap = @{}
    $candidates = $sizeGroups | ForEach-Object { $_.Group }
    $total = @($candidates).Count
    $i = 0

    foreach ($file in $candidates) {
        $i++
        if ($total -gt 1000) {
            Write-Progress -Activity 'Scanning for duplicates' -Status $file.Name `
                -PercentComplete ([int](($i / $total) * 100))
        }

        $hash = Get-FileSHA256 $file.FullName
        if ($null -eq $hash) {
            Write-Verbose "Could not hash: $($file.FullName)"
            continue
        }

        if (-not $hashMap.ContainsKey($hash)) {
            $hashMap[$hash] = [System.Collections.Generic.List[System.IO.FileInfo]]::new()
        }
        $hashMap[$hash].Add($file)
    }

    if ($total -gt 1000) { Write-Progress -Activity 'Scanning for duplicates' -Completed }

    # Return only groups with actual duplicates
    $dupeGroups = @{}
    foreach ($hash in $hashMap.Keys) {
        if ($hashMap[$hash].Count -gt 1) {
            $dupeGroups[$hash] = $hashMap[$hash]
        }
    }
    return $dupeGroups
}

function Invoke-DuplicateRemoval {
    param(
        [hashtable] $DupeGroups,
        [bool]      $IsDryRun,
        [ref]       $DupeGroupCount,
        [ref]       $DupeFileCount,
        [ref]       $DupeBytes,
        [ref]       $ErrorCount
    )

    $deleteAll = $false

    foreach ($hash in $DupeGroups.Keys) {
        $group = $DupeGroups[$hash] | Sort-Object CreationTime

        $keeper     = $group[0]
        $candidates = $group | Select-Object -Skip 1

        $DupeGroupCount.Value++
        $DupeFileCount.Value  += $candidates.Count
        $DupeBytes.Value      += ($candidates | Measure-Object -Property Length -Sum).Sum

        $keeperDate = $keeper.CreationTime.ToString('yyyy-MM-dd')
        $keeperSize = Format-Bytes $keeper.Length

        Write-Out "  KEEP   $($keeper.FullName)  [$keeperSize]  ($keeperDate)" -Color Green
        foreach ($dup in $candidates) {
            Write-Out "  DELETE $($dup.FullName)  [$(Format-Bytes $dup.Length)]" -Color Red
        }
        Write-Out '' -Color White

        if ($IsDryRun) { continue }

        if (-not $deleteAll) {
            Write-Host ''
            Write-Host "  Action for this group? [D]elete duplicates / [S]kip / [A]ll remaining / [Q]uit: " -NoNewline -ForegroundColor Yellow
            $choice = (Read-Host).Trim().ToUpper()
        } else {
            $choice = 'D'
        }

        switch ($choice) {
            'D' {
                foreach ($dup in $candidates) {
                    try {
                        if ($dup.IsReadOnly) { Write-Warning "  Skipping read-only: $($dup.FullName)"; continue }
                        Remove-Item -LiteralPath $dup.FullName -Force -ErrorAction Stop
                    } catch {
                        Write-Warning "  Error deleting '$($dup.FullName)': $_"
                        $ErrorCount.Value++
                    }
                }
            }
            'A' {
                $deleteAll = $true
                foreach ($dup in $candidates) {
                    try {
                        if ($dup.IsReadOnly) { Write-Warning "  Skipping read-only: $($dup.FullName)"; continue }
                        Remove-Item -LiteralPath $dup.FullName -Force -ErrorAction Stop
                    } catch {
                        Write-Warning "  Error deleting '$($dup.FullName)': $_"
                        $ErrorCount.Value++
                    }
                }
            }
            'Q' { return }
            default { Write-Out "  Skipped." -Color DarkGray }
        }
    }
}

#endregion

#region MAIN

function Write-Banner([string]$Platform, [bool]$IsDryRun) {
    $mode = if ($IsDryRun) { 'DRY RUN PREVIEW' } else { 'EXECUTING CHANGES' }
    $date = (Get-Date).ToString('yyyy-MM-dd')
    Write-Out ''
    Write-Out '===========================================' -Color Cyan
    Write-Out "  FILE ORGANIZER - $mode" -Color Cyan
    Write-Out "  Date: $date   Platform: $Platform" -Color Cyan
    Write-Out '===========================================' -Color Cyan
    Write-Out ''
}

function Write-FinalSummary {
    param(
        [bool]  $IsDryRun,
        [int]   $MoveCount,
        [long]  $MoveBytes,
        [int]   $DeleteCount,
        [long]  $DeleteBytes,
        [int]   $DupeGroupCount,
        [int]   $DupeFileCount,
        [long]  $DupeBytes,
        [int]   $ErrorCount
    )

    Write-Out ''
    Write-Out '-------------------------------------------' -Color Cyan
    Write-Out ("  FILES TO MOVE    : {0,5}   ({1})" -f $MoveCount,    (Format-Bytes $MoveBytes))    -Color White
    Write-Out ("  TEMP TO DELETE   : {0,5}   ({1})" -f $DeleteCount,  (Format-Bytes $DeleteBytes))  -Color White
    Write-Out ("  DUPLICATES FOUND : {0,5} groups ({1} files, {2} recoverable)" -f $DupeGroupCount, $DupeFileCount, (Format-Bytes $DupeBytes)) -Color White
    if ($ErrorCount -gt 0) {
        Write-Out ("  ERRORS           : {0,5}" -f $ErrorCount) -Color Red
    }
    Write-Out '-------------------------------------------' -Color Cyan

    if ($IsDryRun) {
        Write-Out ''
        Write-Out '  No changes made. Run with -Execute to apply.' -Color Yellow
    }
    Write-Out ''
}

# ---- Entry point ----

$isDryRun = -not $Execute

$paths = Get-PlatformPaths
$platform = $paths.Platform

$targetFolders = [System.Collections.Generic.List[string]]::new()
foreach ($f in $paths.StandardFolders) { $targetFolders.Add($f) }
foreach ($f in $AdditionalPaths) {
    if (Test-Path $f) {
        $targetFolders.Add($f)
    } else {
        Write-Warning "Additional path not found, skipping: $f"
    }
}

Write-Banner $platform $isDryRun

# Counters (use [ref] wrappers for mutation inside functions)
$moveCount      = 0; $moveBytes     = [long]0
$deleteCount    = 0; $deleteBytes   = [long]0
$dupeGroupCount = 0; $dupeFileCount = 0; $dupeBytes = [long]0
$errorCount     = 0

# Phase 1: Organize
if (-not $SkipOrganize) {
    Write-Out '[PHASE 1 - ORGANIZE]' -Color Magenta
    foreach ($folder in $targetFolders) {
        Write-Out "  Folder: $folder" -Color DarkGray
        Invoke-OrganizeFolder `
            -FolderPath $folder `
            -IsDryRun   $isDryRun `
            -MoveCount  ([ref]$moveCount) `
            -MoveBytes  ([ref]$moveBytes) `
            -ErrorCount ([ref]$errorCount)
    }
    Write-Out ''
}

# Phase 2: Temp clean
if (-not $SkipTempClean) {
    Write-Out '[PHASE 2 - TEMP CLEAN]' -Color Magenta
    Invoke-TempClean `
        -TempDirs    $paths.TempDirs `
        -IsDryRun    $isDryRun `
        -DeleteCount ([ref]$deleteCount) `
        -DeleteBytes ([ref]$deleteBytes) `
        -ErrorCount  ([ref]$errorCount)
    Write-Out ''
}

# Phase 3: Duplicates
if (-not $SkipDuplicates) {
    Write-Out '[PHASE 3 - DUPLICATES]' -Color Magenta
    $dupeGroups = Build-HashIndex -Folders $targetFolders
    if ($dupeGroups.Count -gt 0) {
        Invoke-DuplicateRemoval `
            -DupeGroups     $dupeGroups `
            -IsDryRun       $isDryRun `
            -DupeGroupCount ([ref]$dupeGroupCount) `
            -DupeFileCount  ([ref]$dupeFileCount) `
            -DupeBytes      ([ref]$dupeBytes) `
            -ErrorCount     ([ref]$errorCount)
    } else {
        Write-Out '  No duplicates found.' -Color DarkGray
    }
    Write-Out ''
}

# Summary
Write-FinalSummary `
    -IsDryRun      $isDryRun `
    -MoveCount     $moveCount  `
    -MoveBytes     $moveBytes `
    -DeleteCount   $deleteCount `
    -DeleteBytes   $deleteBytes `
    -DupeGroupCount $dupeGroupCount `
    -DupeFileCount  $dupeFileCount `
    -DupeBytes      $dupeBytes `
    -ErrorCount     $errorCount

# Confirmation gate for -Execute
if ($Execute) {
    Write-Host '  Type YES to confirm and apply all changes above: ' -NoNewline -ForegroundColor Yellow
    $confirm = (Read-Host).Trim()
    if ($confirm -ne 'YES') {
        Write-Out '  Aborted. No changes made.' -Color Red
        if ($LogPath) { $script:LogLines | Set-Content -LiteralPath $LogPath -Encoding UTF8 }
        exit 2
    }
}

# Write log if requested
if ($LogPath) {
    try {
        $script:LogLines | Set-Content -LiteralPath $LogPath -Encoding UTF8
        Write-Host "  Log written to: $LogPath" -ForegroundColor DarkGray
    } catch {
        Write-Warning "Could not write log to '$LogPath': $_"
    }
}

if ($errorCount -gt 0) { exit 1 }
exit 0

#endregion
