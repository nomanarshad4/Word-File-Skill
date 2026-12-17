<#
.SYNOPSIS
    Exports a PowerPoint (.pptx) deck to WebP slide captures + stitched full-deck preview.

.DESCRIPTION
    Copies the original .pptx (and optional source PDF) untouched into a clean
    GitHub showcase folder, exports every slide at 1920x1080 via Microsoft PowerPoint
    COM, converts them to lightweight WebP files, and stitches full-deck.webp for
    collapsible README previews.

.EXAMPLE
    powershell -ExecutionPolicy Bypass -File tools/archive-ppt.ps1 `
        -PptxPath "Externalities_Presentation.pptx" `
        -ArchiveRoot "Presentation-Archive" `
        -FolderSlug "externalities_vermilion+cream+cyan"
#>

param(
    [Parameter(Mandatory = $true)]  [string]$PptxPath,
    [Parameter(Mandatory = $false)] [string]$SourcePdfPath = "",
    [Parameter(Mandatory = $true)]  [string]$ArchiveRoot,
    [Parameter(Mandatory = $true)]  [string]$FolderSlug,
    [int]$FullDeckWidth = 1440,
    [int]$SlideGapPx = 18
)

$ErrorActionPreference = "Stop"

$absPptx  = (Resolve-Path $PptxPath).Path
$projDir  = Join-Path $ArchiveRoot $FolderSlug
$shotsDir = Join-Path $projDir "screenshots"
$tempPng  = Join-Path ([System.IO.Path]::GetTempPath()) ("ppt_export_" + [System.Guid]::NewGuid().ToString("N"))

New-Item -ItemType Directory -Force -Path $shotsDir, $tempPng | Out-Null

# 1. Copy untouched source deliverables into the showcase folder
Copy-Item -Path $absPptx -Destination (Join-Path $projDir ([System.IO.Path]::GetFileName($absPptx))) -Force
if ($SourcePdfPath -and (Test-Path $SourcePdfPath)) {
    $absPdf = (Resolve-Path $SourcePdfPath).Path
    Copy-Item -Path $absPdf -Destination (Join-Path $projDir ([System.IO.Path]::GetFileName($absPdf))) -Force
}

# 2. Export slides to 1920x1080 PNG using Microsoft PowerPoint COM (read-only)
$ppt = New-Object -ComObject PowerPoint.Application
try {
    $deck = $ppt.Presentations.Open($absPptx, $true, $false, $false)
    $slideCount = $deck.Slides.Count
    $deck.Export($tempPng, "PNG", 1920, 1080)
    $deck.Close()
} finally {
    $ppt.Quit()
    [System.Runtime.InteropServices.Marshal]::ReleaseComObject($ppt) | Out-Null
}

# 3. Convert slides to WebP and stitch a single vertical full-deck.webp preview via Pillow
$pythonScript = @"
from pathlib import Path
from PIL import Image

tmp_dir   = Path(r'$tempPng')
shots_dir = Path(r'$shotsDir')
count     = $slideCount
target_w  = $FullDeckWidth
gap       = $SlideGapPx

slides = []
for idx in range(1, count + 1):
    src = tmp_dir / f'Slide {idx}.PNG'
    if not src.exists():
        src = tmp_dir / f'Slide{idx}.PNG'
    img = Image.open(src).convert('RGB')
    slides.append(img)
    out_name = 'slide-01-home.webp' if idx == 1 else f'slide-{idx:02d}.webp'
    img.save(shots_dir / out_name, 'WEBP', quality=90, method=6)

w, h = slides[0].size
total_h = h * len(slides) + gap * (len(slides) - 1)
canvas = Image.new('RGB', (w, total_h), (18, 12, 10))
y = 0
for img in slides:
    canvas.paste(img, (0, y))
    y += h + gap

target_h = int(total_h * (target_w / w))
canvas.resize((target_w, target_h), Image.Resampling.LANCZOS).save(
    shots_dir / 'full-deck.webp', 'WEBP', quality=88, method=6
)
print(f'Exported {count} WebP slides + full-deck.webp ({target_w}x{target_h}) to {shots_dir}')
"@

$pythonScript | python -
if ($LASTEXITCODE -ne 0) {
    throw "Python WebP conversion failed with exit code $LASTEXITCODE"
}

Remove-Item -Path $tempPng -Recurse -Force -ErrorAction SilentlyContinue
Write-Host "Archive export complete: $projDir" -ForegroundColor Green
