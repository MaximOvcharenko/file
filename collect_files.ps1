<#
.SYNOPSIS
    Собирает все фотографии и документы с компьютера в две папки на Рабочем столе
    для удобного переноса на новый компьютер.

.DESCRIPTION
    Скрипт сканирует все локальные диски (пропуская системные и служебные папки),
    создаёт на Рабочем столе папки «Фотографии» и «Документы» и переносит туда
    найденные файлы.

.PARAMETER PhotosFolderName
    Имя папки для фотографий на Рабочем столе (по умолчанию: "Фотографии").

.PARAMETER DocsFolderName
    Имя папки для документов на Рабочем столе (по умолчанию: "Документы").

.PARAMETER SourcePaths
    Список папок/дисков для поиска. Если не указан, сканируются все локальные диски.

.PARAMETER MinPhotoSizeKB
    Минимальный размер изображения в КБ, чтобы отсеять мелкие иконки (по умолчанию: 5).
    Укажите 0, чтобы переносить изображения любого размера.

.PARAMETER DestinationRoot
    Папка, в которой создадутся папки для фото и документов. По умолчанию — Рабочий стол.

.PARAMETER DryRun
    Тестовый режим: подсчитывает файлы без фактического переноса.

.EXAMPLE
    .\collect_files.ps1
    .\collect_files.ps1 -DryRun
    .\collect_files.ps1 -SourcePaths "C:\Users", "D:\"
#>

[CmdletBinding()]
param(
    [string]$PhotosFolderName = "Фотографии",
    [string]$DocsFolderName   = "Документы",
    [string[]]$SourcePaths    = @(),
    [string]$DestinationRoot  = "",
    [int]$MinPhotoSizeKB      = 5,
    [switch]$DryRun
)

$ErrorActionPreference = "Continue"

# --- Расширения файлов ---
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

# --- Исключаемые имена папок (системные, программы, кэш) ---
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

# --- Подготовка целевых папок на Рабочем столе ---
if ([string]::IsNullOrWhiteSpace($DestinationRoot)) {
    $DesktopPath = [Environment]::GetFolderPath("Desktop")
} else {
    $DesktopPath = $DestinationRoot
}
if ([string]::IsNullOrWhiteSpace($DesktopPath)) {
    Write-Error "Не удалось определить путь к Рабочему столу."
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

# --- Определение дисков/путей для сканирования ---
if ($SourcePaths.Count -eq 0) {
    $SourcePaths = Get-CimInstance -ClassName Win32_LogicalDisk -Filter "DriveType = 3" |
        Select-Object -ExpandProperty DeviceID |
        ForEach-Object { "$_\" }
}

Write-Host "==============================================" -ForegroundColor Cyan
Write-Host "  Сбор фотографий и документов для переноса" -ForegroundColor Cyan
Write-Host "==============================================" -ForegroundColor Cyan
Write-Host "Рабочий стол:  $DesktopPath"
Write-Host "Фотографии ->  $PhotosDest"
Write-Host "Документы  ->  $DocsDest"
Write-Host "Источники:     $($SourcePaths -join ', ')"
if ($DryRun) {
    Write-Host "Режим:         ТЕСТОВЫЙ (DryRun — файлы не переносятся)" -ForegroundColor Yellow
}
Write-Host ""

# --- Вспомогательные функции ---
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
        # Проверяем, не является ли существующий файл точным дубликатом
        try {
            $existing = Get-Item -LiteralPath $target -ErrorAction Stop
            if ($existing.Length -eq $SourceFile.Length) {
                $srcHash = (Get-FileHash -LiteralPath $SourceFile.FullName -Algorithm SHA256 -ErrorAction Stop).Hash
                $dstHash = (Get-FileHash -LiteralPath $target -Algorithm SHA256 -ErrorAction Stop).Hash
                if ($srcHash -eq $dstHash) {
                    return $null  # Точный дубликат — пропускаем
                }
            }
        } catch {
            # Если не удалось посчитать хэш, просто подбираем новое имя
        }

        $target = Join-Path $DestDir ("{0}_{1}{2}" -f $baseName, $counter, $ext)
        $counter++
    }

    return $target
}

function Format-FileSize {
    param([long]$Bytes)
    if ($Bytes -ge 1GB) { return "{0:N2} ГБ" -f ($Bytes / 1GB) }
    if ($Bytes -ge 1MB) { return "{0:N2} МБ" -f ($Bytes / 1MB) }
    if ($Bytes -ge 1KB) { return "{0:N2} КБ" -f ($Bytes / 1KB) }
    return "$Bytes Б"
}

# --- Статистика ---
$stats = [ordered]@{
    PhotosMoved     = 0
    DocsMoved       = 0
    DuplicatesSkip  = 0
    TotalBytes      = [long]0
    Errors          = 0
    DirsScanned     = 0
}

$minPhotoBytes = [long]$MinPhotoSizeKB * 1024

# --- Обход папок (стек без глубокой рекурсии и с отсечением исключений) ---
$stack = [System.Collections.Generic.Stack[string]]::new()
foreach ($root in $SourcePaths) {
    if (Test-Path -LiteralPath $root) {
        $stack.Push($root)
    } else {
        Write-Warning "Путь не найден: $root"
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
        Write-Progress -Activity "Поиск и перенос файлов..." `
            -Status "Проверено папок: $($stats.DirsScanned) | Фото: $($stats.PhotosMoved) | Документы: $($stats.DocsMoved)" `
            -CurrentOperation $currentDir
    }

    # Получаем подпапки
    try {
        $dirInfo = [System.IO.DirectoryInfo]::new($currentDir)
        foreach ($subDir in $dirInfo.EnumerateDirectories()) {
            # Пропускаем символические ссылки / junction-точки, чтобы избежать циклов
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
        # Нет доступа к системным папкам — пропускаем
        continue
    }

    # Получаем файлы в текущей папке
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
        # Нет доступа к чтению файлов в папке — пропускаем
        continue
    }
}

Write-Progress -Activity "Поиск и перенос файлов..." -Completed

Write-Host ""
Write-Host "==============================================" -ForegroundColor Green
Write-Host "  Готово!" -ForegroundColor Green
Write-Host "==============================================" -ForegroundColor Green
Write-Host "Проверено папок:       $($stats.DirsScanned)"
Write-Host "Фотографий перенесено: $($stats.PhotosMoved)"
Write-Host "Документов перенесено: $($stats.DocsMoved)"
Write-Host "Дубликатов пропущено:  $($stats.DuplicatesSkip)"
Write-Host "Общий объём:           $(Format-FileSize $stats.TotalBytes)"
if ($stats.Errors -gt 0) {
    Write-Host "Ошибок переноса:       $($stats.Errors)" -ForegroundColor Yellow
}
Write-Host ""
Write-Host "Папка с фото:          $PhotosDest"
Write-Host "Папка с документами:   $DocsDest"
