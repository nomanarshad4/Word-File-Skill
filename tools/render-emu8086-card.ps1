<#
.SYNOPSIS
    Reusable EMU8086 Assembly Card Renderer (Editor + All 13 Registers + Terminal).

.DESCRIPTION
    Dot-source this helper to render crisp EMU8086 screenshot cards from .asm source
    files using assets/emu8086_base.png as the base interface:
      - Left pane: Line-numbered, syntax-highlighted 8086 assembly code
      - Middle pane: All 13 live register cells (AX..DX high/low bytes + CS..ES)
      - Bottom-right pane: Black EMU8086 terminal display with output text

.EXAMPLE
    . .\tools\render-emu8086-card.ps1
    $regs = @{ hAX="00"; lAX="B9"; hBX="5F"; lBX="5A"; hCX="00"; lCX="00"; hDX="00"; lDX="00";
               CS="0100"; IP="0124"; SS="0100"; SP="FFFE"; BP="0000"; SI="010A"; DI="0000"; DS="0100"; ES="0100" }
    New-Emu8086Card -OutputPath "screenshots/task1_emu.png" `
        -CodeLines (Get-Content "code/class_task1.asm") `
        -TerminalLines @("Execution Complete", "Final AX: 00B9h") -Registers $regs
#>

Add-Type -AssemblyName System.Drawing

function Resolve-Emu8086BaseImage {
    param([string]$CustomPath = "")

    if ($CustomPath -and (Test-Path $CustomPath)) {
        return (Resolve-Path $CustomPath).Path
    }

    # Resolve relative to this script's repository root (../assets/emu8086_base.png)
    $repoRoot = Split-Path -Parent $PSScriptRoot
    $defaultPath = Join-Path $repoRoot "assets\emu8086_base.png"
    if (Test-Path $defaultPath) {
        return (Resolve-Path $defaultPath).Path
    }

    throw "Base EMU8086 image not found. Expected: $defaultPath"
}

function New-Emu8086Card {
    param(
        [Parameter(Mandatory = $true)] [string]$OutputPath,
        [Parameter(Mandatory = $true)] [string[]]$CodeLines,
        [Parameter(Mandatory = $true)] [string[]]$TerminalLines,
        [Parameter(Mandatory = $true)] [hashtable]$Registers,
        [string]$BaseImagePath = ""
    )

    $outDir = Split-Path -Parent $OutputPath
    if ($outDir -and -not (Test-Path $outDir)) {
        New-Item -ItemType Directory -Path $outDir -Force | Out-Null
    }

    $basePath = Resolve-Emu8086BaseImage -CustomPath $BaseImagePath
    $baseBmp  = [System.Drawing.Bitmap]::FromFile($basePath)
    $bmp      = New-Object System.Drawing.Bitmap $baseBmp.Width, $baseBmp.Height
    $g        = [System.Drawing.Graphics]::FromImage($bmp)
    $g.DrawImage($baseBmp, 0, 0, $baseBmp.Width, $baseBmp.Height)
    $baseBmp.Dispose()

    $g.TextRenderingHint = [System.Drawing.Text.TextRenderingHint]::SingleBitPerPixelGridFit

    # 1. Clear the left code editor pane and line-number gutter
    $whiteBrush  = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::White)
    $gutterBrush = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(240, 240, 240))
    $linePen     = New-Object System.Drawing.Pen([System.Drawing.Color]::FromArgb(190, 190, 190), 1)

    $g.FillRectangle($gutterBrush, 12, 75, 62, 738)
    $g.FillRectangle($whiteBrush, 75, 75, 473, 738)
    $g.FillRectangle($whiteBrush, 548, 695, 60, 118)
    $g.DrawLine($linePen, 74, 75, 74, 812)

    # 2. Draw syntax-highlighted 8086 code clipped cleanly inside the editor pane
    $g.SetClip((New-Object System.Drawing.Rectangle(0, 75, 544, 738)))

    $fontCode     = New-Object System.Drawing.Font("Courier New", 11.5, [System.Drawing.FontStyle]::Bold)
    $numBrush     = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(130, 130, 130))
    $blueBrush    = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(0, 0, 220))
    $redBrush     = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(180, 0, 0))
    $blackBrush   = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::Black)
    $magentaBrush = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(160, 0, 140))

    $opcodes   = @('org','mov','int','ret','db','dw','cmp','je','jne','jc','jnc','jg','jl','jmp','loop','add','sub','adc','mul','div','inc','dec','push','pop','offset')
    $regNames  = @('ax','bx','cx','dx','al','bl','cl','dl','ah','bh','ch','dh','si','di','bp','sp','cs','ds','es','ss')
    $charStep  = 9.3
    $lineStep  = 22.0

    for ($i = 0; $i -lt $CodeLines.Count; $i++) {
        $y = 80 + ($i * $lineStep)
        $g.DrawString(("{0:D2}" -f ($i + 1)), $fontCode, $numBrush, 22, $y)

        $lineText = $CodeLines[$i]
        if ([string]::IsNullOrWhiteSpace($lineText)) { continue }

        $indent = 0
        while ($indent -lt $lineText.Length -and $lineText[$indent] -eq ' ') { $indent++ }
        $curX = 84 + ($indent * $charStep)

        # Keep quoted strings intact, and split brackets separately so [si] colors 'si' red.
        $tokens = [System.Text.RegularExpressions.Regex]::Matches($lineText.Trim(), '''[^'']*''|"[^"]*"|[,\t \[\]]+|[^,\t \[\]''"]+')
        foreach ($m in $tokens) {
            $token = $m.Value
            if ($token -match '^[ \t]+$') {
                $curX += ($token.Length * $charStep)
                continue
            }
            $brush = $blackBrush
            $lower = $token.ToLower()
            if ($token.StartsWith("'") -or $token.StartsWith('"')) {
                $brush = $magentaBrush
            } elseif ($lower -in $opcodes) {
                $brush = $blueBrush
            } elseif ($lower -in $regNames) {
                $brush = $redBrush
            }
            $g.DrawString($token, $fontCode, $brush, $curX, $y)
            $curX += ($token.Length * $charStep)
        }
    }
    $g.ResetClip()

    # 3. Paint all 13 register boxes (general purpose bytes + 16-bit pointer/segment registers)
    $cellPen     = New-Object System.Drawing.Pen([System.Drawing.Color]::FromArgb(140, 140, 140), 1)
    $hiBlueBrush = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(0, 0, 200))

    function Draw-ByteBox($x, $y, $value) {
        $val = if ($value) { $value } else { "00" }
        $g.FillRectangle($whiteBrush, $x, $y, 28, 22)
        $g.DrawRectangle($cellPen, $x, $y, 28, 22)
        $g.DrawString($val, $fontCode, $blackBrush, $x + 2, $y + 2)
    }

    function Draw-WordBox($x, $y, $value, $highlight = $false) {
        $val = if ($value) { $value } else { "0000" }
        $g.FillRectangle($whiteBrush, $x, $y, 50, 21)
        $g.DrawRectangle($cellPen, $x, $y, 50, 21)
        $b = if ($highlight) { $hiBlueBrush } else { $blackBrush }
        $g.DrawString($val, $fontCode, $b, $x + 3, $y + 2)
    }

    Draw-ByteBox 611 184 $Registers.hAX;  Draw-ByteBox 647 184 $Registers.lAX
    Draw-ByteBox 611 214 $Registers.hBX;  Draw-ByteBox 647 214 $Registers.lBX
    Draw-ByteBox 611 243 $Registers.hCX;  Draw-ByteBox 647 243 $Registers.lCX
    Draw-ByteBox 611 272 $Registers.hDX;  Draw-ByteBox 647 272 $Registers.lDX

    Draw-WordBox 620 304 ($Registers.CS) $false
    Draw-WordBox 620 331 ($Registers.IP) $true
    Draw-WordBox 620 359 ($Registers.SS) $false
    Draw-WordBox 620 386 ($Registers.SP) $false
    Draw-WordBox 620 414 ($Registers.BP) $false
    Draw-WordBox 620 441 ($Registers.SI) $true
    Draw-WordBox 620 469 ($Registers.DI) $false
    Draw-WordBox 620 496 ($Registers.DS) $false
    Draw-WordBox 620 524 ($Registers.ES) $false

    # 4. Draw the bottom-right black EMU8086 screen window
    $blackScreen = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::Black)
    $termFont    = New-Object System.Drawing.Font("Courier New", 13.0, [System.Drawing.FontStyle]::Bold)
    $greenBrush  = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(140, 255, 160))

    $g.FillRectangle($blackScreen, 608, 565, 753, 247)
    for ($j = 0; $j -lt $TerminalLines.Count; $j++) {
        $brush = if ($j -eq 0) { $greenBrush } else { $whiteBrush }
        $g.DrawString($TerminalLines[$j], $termFont, $brush, 618, 574 + ($j * 24))
    }

    $bmp.Save($OutputPath, [System.Drawing.Imaging.ImageFormat]::Png)
    $g.Dispose()
    $bmp.Dispose()
    Write-Host "Rendered EMU8086 card: $OutputPath"
}
