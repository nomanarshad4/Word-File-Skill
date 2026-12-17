<#
.SYNOPSIS
    Reusable Chrome Browser Output Card Helper (Live Server & XAMPP Localhost).

.DESCRIPTION
    Dot-source this helper to create clean 880px browser output screenshots for
    Web Technologies labs (HTML, CSS, Bootstrap, JavaScript, PHP). It draws the
    browser window header (control dots, tab title, navigation buttons, URL bar,
    and server pill badge) and returns a Graphics surface ready for page content.

.EXAMPLE
    . .\tools\render-browser-card.ps1
    $frame = New-BrowserFrame -ContentHeight 280 -TabTitle "Lab Task 1" `
        -Url "localhost/web_lab/task1.php" -ServerBadge "XAMPP :80"
    $font = New-Object System.Drawing.Font("Arial", 16, [System.Drawing.FontStyle]::Bold)
    $frame.Graphics.DrawString("Hello World", $font, [System.Drawing.Brushes]::Black, 30, $frame.ContentTopY + 24)
    Save-BrowserFrame -Frame $frame -OutputPath "screenshots/task1_output.png"
#>

Add-Type -AssemblyName System.Drawing

function New-RoundedRectanglePath {
    param([float]$X, [float]$Y, [float]$Width, [float]$Height, [float]$Radius)

    $path = New-Object System.Drawing.Drawing2D.GraphicsPath
    $d = $Radius * 2
    $path.AddArc($X, $Y, $d, $d, 180, 90)
    $path.AddArc($X + $Width - $d, $Y, $d, $d, 270, 90)
    $path.AddArc($X + $Width - $d, $Y + $Height - $d, $d, $d, 0, 90)
    $path.AddArc($X, $Y + $Height - $d, $d, $d, 90, 90)
    $path.CloseFigure()
    return $path
}

function New-BrowserFrame {
    param(
        [int]$Width = 880,
        [int]$ContentHeight = 320,
        [string]$TabTitle = "Local Preview",
        [string]$Url = "127.0.0.1:5500/index.html",
        [string]$ServerBadge = "Port: 5500"
    )

    $chromeHeight = 72
    $totalHeight  = $chromeHeight + $ContentHeight

    $bmp = New-Object System.Drawing.Bitmap $Width, $totalHeight
    $g   = [System.Drawing.Graphics]::FromImage($bmp)
    $g.TextRenderingHint = [System.Drawing.Text.TextRenderingHint]::ClearTypeGridFit
    $g.SmoothingMode     = [System.Drawing.Drawing2D.SmoothingMode]::AntiAlias
    $g.Clear([System.Drawing.Color]::White)

    $bChromeBg  = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(232, 236, 241))
    $bToolbarBg = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(247, 248, 250))
    $bWhite     = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::White)
    $pBorder    = New-Object System.Drawing.Pen([System.Drawing.Color]::FromArgb(210, 214, 220), 1)
    $pOuter     = New-Object System.Drawing.Pen([System.Drawing.Color]::FromArgb(196, 200, 208), 1)

    # Top tab bar + address toolbar
    $g.FillRectangle($bChromeBg,  0, 0,  $Width, 34)
    $g.FillRectangle($bToolbarBg, 0, 34, $Width, 38)
    $g.DrawLine($pBorder, 0, $chromeHeight - 1, $Width, $chromeHeight - 1)

    # Window control dots
    $g.FillEllipse((New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(255, 95, 86))),  14, 11, 11, 11)
    $g.FillEllipse((New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(255, 189, 46))), 32, 11, 11, 11)
    $g.FillEllipse((New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(39, 201, 63))),  50, 11, 11, 11)

    # Active browser tab
    $tabPath = New-RoundedRectanglePath -X 76 -Y 6 -Width 260 -Height 30 -Radius 7
    $g.FillPath($bWhite, $tabPath)
    $fontTab = New-Object System.Drawing.Font("Segoe UI", 9.0, [System.Drawing.FontStyle]::Regular)
    $g.DrawString($TabTitle, $fontTab, (New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(40, 44, 52))), 90, 12)

    # Back / forward / refresh navigation arrows
    $fontNav = New-Object System.Drawing.Font("Segoe UI", 11.0, [System.Drawing.FontStyle]::Regular)
    $bNav    = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(100, 108, 118))
    $g.DrawString([char]0x2190, $fontNav, $bNav, 14, 42)
    $g.DrawString([char]0x2192, $fontNav, $bNav, 38, 42)
    $g.DrawString([char]0x21BB, $fontNav, $bNav, 62, 42)

    # Rounded URL address box
    $urlWidth = $Width - 220
    $urlPath  = New-RoundedRectanglePath -X 94 -Y 40 -Width $urlWidth -Height 26 -Radius 12
    $g.FillPath($bWhite, $urlPath)
    $g.DrawPath($pBorder, $urlPath)

    $fontBadge = New-Object System.Drawing.Font("Segoe UI", 8.5, [System.Drawing.FontStyle]::Bold)
    $fontUrl   = New-Object System.Drawing.Font("Segoe UI", 9.5, [System.Drawing.FontStyle]::Regular)
    $bGreen    = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(39, 174, 96))
    $bUrlText  = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(55, 65, 81))
    $g.DrawString("http", $fontBadge, $bGreen,   108, 46)
    $g.DrawString($Url,   $fontUrl,   $bUrlText, 140, 45)

    # Local server pill badge (Live Server or XAMPP)
    $badgeX   = $Width - 112
    $pillPath = New-RoundedRectanglePath -X $badgeX -Y 41 -Width 98 -Height 24 -Radius 10
    $g.FillPath((New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(220, 245, 230))), $pillPath)
    $g.DrawString($ServerBadge, $fontBadge, $bGreen, $badgeX + 14, 46)

    # Crisp 1px outer browser border
    $g.DrawRectangle($pOuter, 0, 0, $Width - 1, $totalHeight - 1)

    return @{
        Bitmap      = $bmp
        Graphics    = $g
        Width       = $Width
        TotalHeight = $totalHeight
        ContentTopY = $chromeHeight
    }
}

function Save-BrowserFrame {
    param(
        [Parameter(Mandatory = $true)] [hashtable]$Frame,
        [Parameter(Mandatory = $true)] [string]$OutputPath
    )

    $outDir = Split-Path -Parent $OutputPath
    if ($outDir -and -not (Test-Path $outDir)) {
        New-Item -ItemType Directory -Path $outDir -Force | Out-Null
    }

    $Frame.Bitmap.Save($OutputPath, [System.Drawing.Imaging.ImageFormat]::Png)
    $Frame.Graphics.Dispose()
    $Frame.Bitmap.Dispose()
    Write-Host "Rendered Browser card: $OutputPath"
}
