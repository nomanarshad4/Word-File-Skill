<#
.SYNOPSIS
    Packages an unpacked OpenXML folder into a valid Microsoft Word (.docx) file.

.DESCRIPTION
    Zips every file inside -SourceDir using forward-slash (/) archive paths as
    required by the OpenXML specification. If Microsoft Word currently has the
    target file open (Windows file lock), it automatically writes to -BackupDocx
    so your build never crashes mid-run.

.EXAMPLE
    powershell -ExecutionPolicy Bypass -File tools/pack-docx.ps1 `
        -SourceDir build_pkg `
        -TargetDocx documents/Lab_Report.docx
#>

param(
    [Parameter(Mandatory = $true)]
    [string]$SourceDir,

    [Parameter(Mandatory = $true)]
    [string]$TargetDocx,

    [string]$BackupDocx = ""
)

$ErrorActionPreference = "Stop"

# PowerShell 5.1 requires BOTH assemblies to resolve [ZipArchiveMode]::Create.
Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem

if (-not (Test-Path $SourceDir)) {
    throw "Source OpenXML folder not found: $SourceDir"
}

if ([string]::IsNullOrWhiteSpace($BackupDocx)) {
    $dir = Split-Path -Parent $TargetDocx
    $stem = [System.IO.Path]::GetFileNameWithoutExtension($TargetDocx)
    $BackupDocx = if ($dir) { Join-Path $dir "$stem (Backup).docx" } else { "$stem (Backup).docx" }
}

function Write-DocxArchive {
    param([string]$OutputPath)

    $parentDir = Split-Path -Parent $OutputPath
    if ($parentDir -and -not (Test-Path $parentDir)) {
        New-Item -ItemType Directory -Path $parentDir -Force | Out-Null
    }

    if (Test-Path $OutputPath) {
        Remove-Item -Path $OutputPath -Force
    }

    $resolvedSource = (Resolve-Path $SourceDir).Path
    $absOutput = [System.IO.Path]::GetFullPath($OutputPath)
    $archive = [System.IO.Compression.ZipFile]::Open($absOutput, [System.IO.Compression.ZipArchiveMode]::Create)

    try {
        $files = Get-ChildItem -Path $resolvedSource -Recurse -File
        foreach ($file in $files) {
            # OpenXML strictly requires forward slashes inside the .docx ZIP archive.
            $entryName = $file.FullName.Substring($resolvedSource.Length + 1).Replace("\", "/")
            $entry = $archive.CreateEntry($entryName, [System.IO.Compression.CompressionLevel]::Optimal)
            $entryStream = $entry.Open()
            $fileStream = [System.IO.File]::OpenRead($file.FullName)
            try {
                $fileStream.CopyTo($entryStream)
            } finally {
                $fileStream.Dispose()
                $entryStream.Dispose()
            }
        }
    } finally {
        $archive.Dispose()
    }

    Write-Host "Packaged Word document: $OutputPath" -ForegroundColor Green
}

try {
    Write-DocxArchive -OutputPath $TargetDocx
} catch {
    Write-Warning "Target file is locked (likely open in Word): $TargetDocx"
    Write-Host "Saving fallback copy instead: $BackupDocx" -ForegroundColor Yellow
    Write-DocxArchive -OutputPath $BackupDocx
}
