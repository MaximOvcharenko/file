<#
.SYNOPSIS
    Collects all photos and documents on the PC into two Desktop folders
    ("Photos" and "Documents" in Russian) for migration to a new computer.

.DESCRIPTION
    Scans all local fixed drives (skipping system, program, and cache folders),
    creates two folders on the Desktop, and moves found photos and documents there.
    Pure ASCII source so Windows PowerShell 5.1 parses it on any locale without BOM issues.

.PARAMETER PhotosFolderName
    Name of the photos folder on the Desktop (default: Russian "Photos").

.PARAMETER DocsFolderName
    Name of the documents folder on the Desktop (default: Russian "Documents").

.PARAMETER SourcePaths
    Optional list of folders/drives to scan. Defaults to all fixed local drives.

.PARAMETER DestinationRoot
    Optional root folder where the two folders are created. Defaults to Desktop.

.PARAMETER MinPhotoSizeKB
    Minimum image size in KB to skip tiny icons (default: 5). Use 0 for all sizes.

.PARAMETER DryRun
    Preview mode: counts matching files without moving anything.
#>

[CmdletBinding()]
param(
    [string]$PhotosFolderName = "",
    [string]$DocsFolderName   = "",
    [string[]]$SourcePaths    = @(),
    [string]$DestinationRoot  = "",
    [int]$MinPhotoSizeKB      = 5,
    [switch]$DryRun
)

$ErrorActionPreference = "Continue"

try {
    [Console]::OutputEncoding = [System.Text.Encoding]::UTF8
} catch {
}

function Decode-Utf8 {
    param([string]$Base64)
    return [System.Text.Encoding]::UTF8.GetString([System.Convert]::FromBase64String($Base64))
}

$UI = @{
    Photos   = Decode-Utf8 "0KTQvtGC0L7Qs9GA0LDRhNC40Lg="
    Docs     = Decode-Utf8 "0JTQvtC60YPQvNC10L3RgtGL"
    Title    = Decode-Utf8 "ICDQodCx0L7RgCDRhNC+0YLQvtCz0YDQsNGE0LjQuSDQuCDQtNC+0LrRg9C80LXQvdGC0L7QsiDQtNC70Y8g0L/QtdGA0LXQvdC+0YHQsA=="
    Desk     = Decode-Utf8 "0KDQsNCx0L7Rh9C40Lkg0YHRgtC+0Ls6ICA="
    PhTo     = Decode-Utf8 "0KTQvtGC0L7Qs9GA0LDRhNC40LggLT4gIA=="
    DocTo    = Decode-Utf8 "0JTQvtC60YPQvNC10L3RgtGLICAtPiAg"
    Src      = Decode-Utf8 "0JjRgdGC0L7Rh9C90LjQutC4OiAgICAg"
    Dry      = Decode-Utf8 "0KDQtdC20LjQvDogICAgICAgICDQotCV0KHQotCe0JLQq9CZIChEcnlSdW4gLSDRhNCw0LnQu9GLINC90LUg0L/QtdGA0LXQvdC+0YHRj9GC0YHRjyk="
    ErrDesk  = Decode-Utf8 "0J3QtSDRg9C00LDQu9C+0YHRjCDQvtC/0YDQtdC00LXQu9C40YLRjCDQv9GD0YLRjCDQuiDQoNCw0LHQvtGH0LXQvNGDINGB0YLQvtC70YMu"
    WarnPath = Decode-Utf8 "0J/Rg9GC0Ywg0L3QtSDQvdCw0LnQtNC10L06IA=="
    ProgAct  = Decode-Utf8 "0J/QvtC40YHQuiDQuCDQv9C10YDQtdC90L7RgSDRhNCw0LnQu9C+0LIuLi4="
    ProgDirs = Decode-Utf8 "0J/RgNC+0LLQtdGA0LXQvdC+INC/0LDQv9C+0Lo6IA=="
    ProgPh   = Decode-Utf8 "IHwg0KTQvtGC0L46IA=="
    ProgDoc  = Decode-Utf8 "IHwg0JTQvtC60YPQvNC10L3RgtGLOiA="
    Done     = Decode-Utf8 "ICDQk9C+0YLQvtCy0L4h"
    StatDirs = Decode-Utf8 "0J/RgNC+0LLQtdGA0LXQvdC+INC/0LDQv9C+0Lo6ICAgICAgIA=="
    StatPh   = Decode-Utf8 "0KTQvtGC0L7Qs9GA0LDRhNC40Lkg0L/QtdGA0LXQvdC10YHQtdC90L46IA=="
    StatDoc  = Decode-Utf8 "0JTQvtC60YPQvNC10L3RgtC+0LIg0L/QtdGA0LXQvdC10YHQtdC90L46IA=="
    StatDup  = Decode-Utf8 "0JTRg9Cx0LvQuNC60LDRgtC+0LIg0L/RgNC+0L/Rg9GJ0LXQvdC+OiAg"
    StatSize = Decode-Utf8 "0J7QsdGJ0LjQuSDQvtCx0YrRkdC8OiAgICAgICAgICAg"
    StatErr  = Decode-Utf8 "0J7RiNC40LHQvtC6INC/0LXRgNC10L3QvtGB0LA6ICAgICAgIA=="
    OutPh    = Decode-Utf8 "0J/QsNC/0LrQsCDRgSDRhNC+0YLQvjogICAgICAgICAg"
    OutDoc   = Decode-Utf8 "0J/QsNC/0LrQsCDRgSDQtNC+0LrRg9C80LXQvdGC0LDQvNC4OiAgIA=="
    GB       = Decode-Utf8 "INCT0JE="
    MB       = Decode-Utf8 "INCc0JE="
    KB       = Decode-Utf8 "INCa0JE="
    B        = Decode-Utf8 "INCR"
}

if ([string]::IsNullOrWhiteSpace($PhotosFolderName)) { $PhotosFolderName = $UI.Photos }
if ([string]::IsNullOrWhiteSpace($DocsFolderName))   { $DocsFolderName   = $UI.Docs }

# --- File extensions ---
$PhotoExtensions = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
@(
    ".jpg", ".jpeg", ".png", ".gif", ".bmp", ".tif", ".tiff", ".webp",
    ".heic", ".heif", ".raw", ".cr2", ".cr3", ".nef", ".arw", ".dng", ".orf", ".rw2", ".psd"
) | ForEach-Object { [void]$PhotoExtensions.Add($_) }

$DocExtensions = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
@(
    ".doc", ".docx", ".odt", ".rtf", ".txt", ".pdf",
    ".xls", ".xlsx", ".ods", ".csv",
    ".ppt", ".pptx", ".odp",
    ".djvu", ".epub", ".fb2", ".md",
    ".pages", ".numbers", ".key"
) | ForEach-Object { [void]$DocExtensions.Add($_) }

# --- Excluded directory names (system, programs, caches) ---
$ExcludedDirNames = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
@(
    "Windows",
    "Program Files",
    "Program Files (x86)",
    "ProgramData",
    "`$Recycle.Bin",
    "`$WinREAgent",
    "System Volume Information",
    "Recovery",
    "PerfLogs",
    "MSOCache",
    "Config.Msi",
    "Intel",
    "AMD",
    "NVIDIA",
    "AppData",
    "All Users",
    "Default",
    "Default User",
    "node_modules",
    ".git",
    ".svn",
    ".hg",
    "__pycache__",
    ".venv",
    "venv",
    "Temp",
    "tmp",
    "Cache",
    "Caches",
    "OneDriveTemp",
    "WindowsApps"
) | ForEach-Object { [void]$ExcludedDirNames.Add($_) }

# --- Prepare destination folders on Desktop ---
if ([string]::IsNullOrWhiteSpace($DestinationRoot)) {
    $DesktopPath = [Environment]::GetFolderPath("Desktop")
} else {
    $DesktopPath = $DestinationRoot
}
if ([string]::IsNullOrWhiteSpace($DesktopPath)) {
    Write-Error $UI.ErrDesk
    exit 1
}

$PhotosDest = Join-Path $DesktopPath $PhotosFolderName
$DocsDest   = Join-Path $DesktopPath $DocsFolderName

if (-not $DryRun) {
    New-Item -ItemType Directory -Path $PhotosDest -Force | Out-Null
    New-Item -ItemType Directory -Path $DocsDest   -Force | Out-Null
}

$ExcludedFullPaths = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
[void]$ExcludedFullPaths.Add($PhotosDest.TrimEnd('\'))
[void]$ExcludedFullPaths.Add($DocsDest.TrimEnd('\'))
if (-not [string]::IsNullOrWhiteSpace($PSScriptRoot)) {
    [void]$ExcludedFullPaths.Add($PSScriptRoot.TrimEnd('\'))
}

# --- Determine drives/paths to scan ---
if ($SourcePaths.Count -eq 0) {
    $SourcePaths = Get-CimInstance -ClassName Win32_LogicalDisk -Filter "DriveType = 3" |
        Select-Object -ExpandProperty DeviceID |
        ForEach-Object { "$_\" }
}

Write-Host "==============================================" -ForegroundColor Cyan
Write-Host $UI.Title -ForegroundColor Cyan
Write-Host "==============================================" -ForegroundColor Cyan
Write-Host ($UI.Desk  + $DesktopPath)
Write-Host ($UI.PhTo  + $PhotosDest)
Write-Host ($UI.DocTo + $DocsDest)
Write-Host ($UI.Src   + ($SourcePaths -join ", "))
if ($DryRun) {
    Write-Host $UI.Dry -ForegroundColor Yellow
}
Write-Host ""

# --- Helper functions ---
function Get-UniqueDestinationPath {
    param(
        [string]$DestDir,
        [System.IO.FileInfo]$SourceFile
    )

    $baseName = [System.IO.Path]::GetFileNameWithoutExtension($SourceFile.Name)
    $ext      = $SourceFile.Extension
    $target   = Join-Path $DestDir $SourceFile.Name
    $counter  = 1

    while (Test-Path -LiteralPath $target) {
        try {
            $existing = Get-Item -LiteralPath $target -ErrorAction Stop
            if ($existing.Length -eq $SourceFile.Length) {
                $srcHash = (Get-FileHash -LiteralPath $SourceFile.FullName -Algorithm SHA256 -ErrorAction Stop).Hash
                $dstHash = (Get-FileHash -LiteralPath $target -Algorithm SHA256 -ErrorAction Stop).Hash
                if ($srcHash -eq $dstHash) {
                    return $null
                }
            }
        } catch {
        }

        $target = Join-Path $DestDir ("{0}_{1}{2}" -f $baseName, $counter, $ext)
        $counter++
    }

    return $target
}

function Format-FileSize {
    param([long]$Bytes)
    if ($Bytes -ge 1GB) { return ("{0:N2}" -f ($Bytes / 1GB)) + $UI.GB }
    if ($Bytes -ge 1MB) { return ("{0:N2}" -f ($Bytes / 1MB)) + $UI.MB }
    if ($Bytes -ge 1KB) { return ("{0:N2}" -f ($Bytes / 1KB)) + $UI.KB }
    return "$Bytes" + $UI.B
}

# --- Counters ---
$stats = [ordered]@{
    PhotosMoved     = 0
    DocsMoved       = 0
    DuplicatesSkip  = 0
    TotalBytes      = [long]0
    Errors          = 0
    DirsScanned     = 0
}

$minPhotoBytes = [long]$MinPhotoSizeKB * 1024

# --- Stack-based directory walk with pruning ---
$stack = [System.Collections.Generic.Stack[string]]::new()
foreach ($root in $SourcePaths) {
    if (Test-Path -LiteralPath $root) {
        $stack.Push($root)
    } else {
        Write-Warning ($UI.WarnPath + $root)
    }
}

while ($stack.Count -gt 0) {
    $currentDir = $stack.Pop()
    $normalized = $currentDir.TrimEnd('\')

    if ($ExcludedFullPaths.Contains($normalized)) {
        continue
    }

    $stats.DirsScanned++
    if ($stats.DirsScanned % 200 -eq 0) {
        $statusText = $UI.ProgDirs + $stats.DirsScanned + $UI.ProgPh + $stats.PhotosMoved + $UI.ProgDoc + $stats.DocsMoved
        Write-Progress -Activity $UI.ProgAct -Status $statusText -CurrentOperation $currentDir
    }

    try {
        $dirInfo = [System.IO.DirectoryInfo]::new($currentDir)
        foreach ($subDir in $dirInfo.EnumerateDirectories()) {
            if (($subDir.Attributes -band [System.IO.FileAttributes]::ReparsePoint) -ne 0) {
                continue
            }
            if ($ExcludedDirNames.Contains($subDir.Name)) {
                continue
            }
            if ($ExcludedFullPaths.Contains($subDir.FullName.TrimEnd('\'))) {
                continue
            }
            $stack.Push($subDir.FullName)
        }
    } catch {
        continue
    }

    try {
        foreach ($file in $dirInfo.EnumerateFiles()) {
            $ext = $file.Extension
            if ([string]::IsNullOrEmpty($ext)) { continue }

            $category = $null
            $destDir  = $null

            if ($PhotoExtensions.Contains($ext)) {
                if ($file.Length -lt $minPhotoBytes) { continue }
                $category = "Photo"
                $destDir  = $PhotosDest
            } elseif ($DocExtensions.Contains($ext)) {
                $category = "Doc"
                $destDir  = $DocsDest
            } else {
                continue
            }

            if ($DryRun) {
                if ($category -eq "Photo") { $stats.PhotosMoved++ } else { $stats.DocsMoved++ }
                $stats.TotalBytes += $file.Length
                continue
            }

            try {
                $targetPath = Get-UniqueDestinationPath -DestDir $destDir -SourceFile $file
                if ($null -eq $targetPath) {
                    $stats.DuplicatesSkip++
                    continue
                }

                Move-Item -LiteralPath $file.FullName -Destination $targetPath -ErrorAction Stop
                if ($category -eq "Photo") { $stats.PhotosMoved++ } else { $stats.DocsMoved++ }
                $stats.TotalBytes += $file.Length
            } catch {
                $stats.Errors++
            }
        }
    } catch {
        continue
    }
}

Write-Progress -Activity $UI.ProgAct -Completed

Write-Host ""
Write-Host "==============================================" -ForegroundColor Green
Write-Host $UI.Done -ForegroundColor Green
Write-Host "==============================================" -ForegroundColor Green
Write-Host ($UI.StatDirs + $stats.DirsScanned)
Write-Host ($UI.StatPh   + $stats.PhotosMoved)
Write-Host ($UI.StatDoc  + $stats.DocsMoved)
Write-Host ($UI.StatDup  + $stats.DuplicatesSkip)
Write-Host ($UI.StatSize + (Format-FileSize $stats.TotalBytes))
if ($stats.Errors -gt 0) {
    Write-Host ($UI.StatErr + $stats.Errors) -ForegroundColor Yellow
}
Write-Host ""
Write-Host ($UI.OutPh  + $PhotosDest)
Write-Host ($UI.OutDoc + $DocsDest)
