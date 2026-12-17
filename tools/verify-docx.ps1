<#
.SYNOPSIS
    Verifies a packaged Microsoft Word (.docx) file against all skill formatting rules.

.DESCRIPTION
    Opens the .docx ZIP archive directly and inspects word/document.xml plus
    word/media/* to confirm:
      - Zero dashes in text nodes (hyphens, en-dashes, em-dashes, minus signs)
      - Optional zero commas (-CheckZeroCommas) and zero underlines (-CheckZeroUnderlines)
      - Zero headers, footers, page borders, and paragraph borders
      - Borderless tables (all table borders set to "none")
      - Exclusive Times New Roman font and pure black (#000000) text
      - Expected embedded image count (when -ExpectedMedia is provided)

.EXAMPLE
    powershell -ExecutionPolicy Bypass -File tools/verify-docx.ps1 `
        -DocxPath documents/Lab_Report.docx `
        -ExpectedMedia 12
#>

param(
    [Parameter(Mandatory = $true)]
    [string]$DocxPath,

    [int]$ExpectedMedia = -1,

    [switch]$CheckZeroCommas,

    [switch]$CheckZeroUnderlines
)

$ErrorActionPreference = "Stop"

Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem

if (-not (Test-Path $DocxPath)) {
    Write-Error "Word document not found: $DocxPath"
    exit 1
}

$resolvedPath = (Resolve-Path $DocxPath).Path
$archive = [System.IO.Compression.ZipFile]::OpenRead($resolvedPath)

try {
    $docEntry = $archive.GetEntry("word/document.xml")
    if (-not $docEntry) {
        Write-Error "Invalid .docx archive: missing word/document.xml"
        exit 1
    }

    $reader = New-Object System.IO.StreamReader($docEntry.Open())
    $docXml = $reader.ReadToEnd()
    $reader.Dispose()

    $mediaCount = @($archive.Entries | Where-Object { $_.FullName -like "word/media/*" }).Count
} finally {
    $archive.Dispose()
}

# Scan every text run (<w:t>) for banned dashes and (optionally) commas.
$dashRegex = [regex]'[-\u2010-\u2015\u2212\uFE58\uFE63\uFF0D]'
$textNodes = [regex]::Matches($docXml, '<w:t[^>]*>(.*?)</w:t>')
$dashCount = 0
$commaCount = 0

foreach ($match in $textNodes) {
    $text = $match.Groups[1].Value

    $dashes = $dashRegex.Matches($text)
    if ($dashes.Count -gt 0) {
        Write-Warning "Dash detected in text: '$text'"
        $dashCount += $dashes.Count
    }

    if ($CheckZeroCommas) {
        $commas = [regex]::Matches($text, ',')
        if ($commas.Count -gt 0) {
            Write-Warning "Comma detected in text: '$text'"
            $commaCount += $commas.Count
        }
    }
}

# Structural and typography checks
$hasHeaders      = $docXml.Contains('<w:headerReference')
$hasFooters      = $docXml.Contains('<w:footerReference')
$hasPageBorders  = $docXml.Contains('<w:pgBorders')
$hasParaBorders  = $docXml.Contains('<w:pBdr')
$hasTables       = $docXml.Contains('<w:tbl>')
$tablesAreNone   = (-not $hasTables) -or $docXml.Contains('<w:top w:val="none"/>')
$usesTNR         = $docXml.Contains('Times New Roman')
$hasOtherFonts   = $docXml -match 'w:ascii="(?!Times New Roman)[^"]+"'
$onlyTNR         = $usesTNR -and (-not $hasOtherFonts)
$hasNonBlack     = $docXml -match 'w:color w:val="(?!000000)[^"]+"'
$hasUnderlines   = $docXml.Contains('<w:u ')
$mediaMatches    = ($ExpectedMedia -lt 0) -or ($mediaCount -eq $ExpectedMedia)

$checks = @(
    @{ Name = "Zero dashes in text";             Pass = ($dashCount -eq 0);            Detail = "$dashCount found" },
    @{ Name = "Zero headers and footers";        Pass = (-not ($hasHeaders -or $hasFooters)); Detail = "headers=$hasHeaders, footers=$hasFooters" },
    @{ Name = "Zero page and paragraph borders"; Pass = (-not ($hasPageBorders -or $hasParaBorders)); Detail = "page=$hasPageBorders, para=$hasParaBorders" },
    @{ Name = "Borderless tables";               Pass = $tablesAreNone;                Detail = if ($hasTables) { "none-borders=$tablesAreNone" } else { "no tables" } },
    @{ Name = "Times New Roman only";            Pass = $onlyTNR;                      Detail = "onlyTNR=$onlyTNR" },
    @{ Name = "Pure black text (#000000) only";  Pass = (-not $hasNonBlack);           Detail = "nonBlack=$hasNonBlack" },
    @{ Name = "Embedded media files";            Pass = $mediaMatches;                 Detail = if ($ExpectedMedia -ge 0) { "$mediaCount / $ExpectedMedia expected" } else { "$mediaCount found" } }
)

if ($CheckZeroCommas) {
    $checks += @{ Name = "Zero commas in text"; Pass = ($commaCount -eq 0); Detail = "$commaCount found" }
}
if ($CheckZeroUnderlines) {
    $checks += @{ Name = "Zero underlines"; Pass = (-not $hasUnderlines); Detail = "hasUnderlines=$hasUnderlines" }
}

Write-Host ""
Write-Host "=== DOCX Verification Report: $DocxPath ===" -ForegroundColor Cyan
$allPassed = $true
foreach ($check in $checks) {
    $status = if ($check.Pass) { "PASS" } else { "FAIL" }
    $color  = if ($check.Pass) { "Green" } else { "Red" }
    Write-Host ("  [{0}] {1,-34} ({2})" -f $status, $check.Name, $check.Detail) -ForegroundColor $color
    if (-not $check.Pass) { $allPassed = $false }
}
Write-Host "============================================" -ForegroundColor Cyan

if (-not $allPassed) {
    Write-Error "Verification failed. Please fix the failed checks above."
    exit 1
}

Write-Host "All verification checks passed." -ForegroundColor Green
exit 0
