<#
.SYNOPSIS
    Reusable GDI+ Screenshot & Diagram Renderer for VS Code, Terminal, and Trees.

.DESCRIPTION
    Dot-source this library in any lab script to generate crisp, high-resolution PNG
    cards ready to embed in Microsoft Word (.docx) reports:
      1. New-VSCodeEditorCard   - VS Code editor window (C++, HTML, PHP, JS) with One Dark Pro / Dark+
      2. Split-FileIntoCodeCards - Splits long source files into balanced multi-card screenshots
      3. New-TerminalOutputCard - VS Code integrated PowerShell terminal output card
      4. New-TreeDiagramCard    - Anti-aliased Binary Tree / AVL / Heap diagram (+ optional array strip)

.EXAMPLE
    . .\tools\render-code-cards.ps1
    New-VSCodeEditorCard -OutputPath "screenshots/task1_code.png" -FileName "task1.cpp" `
        -Lines (Get-Content "code/task1.cpp") -Language "cpp" -StartLine 1
    New-TerminalOutputCard -OutputPath "screenshots/task1_output.png" `
        -Command "g++ task1.cpp -o task1; .\task1" -OutputLines @("Result: 42")
#>

Add-Type -AssemblyName System.Drawing

function New-VSCodeEditorCard {
    param(
        [Parameter(Mandatory = $true)]  [string]$OutputPath,
        [Parameter(Mandatory = $true)]  [string]$FileName,
        [Parameter(Mandatory = $true)]  [string[]]$Lines,
        [ValidateSet("cpp", "html", "php", "js")]
        [string]$Language = "cpp",
        [ValidateSet("OneDarkPro", "DarkPlus")]
        [string]$Theme = "OneDarkPro",
        [int]$StartLine = 1,
        [string[]]$ExtraTypes = @(),
        [string[]]$ExtraFunctions = @()
    )

    $outDir = Split-Path -Parent $OutputPath
    if ($outDir -and -not (Test-Path $outDir)) {
        New-Item -ItemType Directory -Path $outDir -Force | Out-Null
    }

    # Layout dimensions tuned for crisp readability at ~5.1 inches wide in Word
    $lineHeight      = 19
    $topBarHeight    = 36
    $bottomBarHeight = 24
    $gutterWidth     = 54
    $codeStartX      = 68
    $width           = 880
    $height          = $topBarHeight + ($Lines.Count * $lineHeight) + $bottomBarHeight + 16

    $bmp = New-Object System.Drawing.Bitmap $width, $height
    $g   = [System.Drawing.Graphics]::FromImage($bmp)
    $g.TextRenderingHint = [System.Drawing.Text.TextRenderingHint]::ClearTypeGridFit
    $g.SmoothingMode     = [System.Drawing.Drawing2D.SmoothingMode]::HighQuality

    # Theme palette (One Dark Pro vs VS Code Dark+)
    if ($Theme -eq "OneDarkPro") {
        $bgEditor    = [System.Drawing.Color]::FromArgb(40, 44, 52)
        $bgBar       = [System.Drawing.Color]::FromArgb(33, 37, 43)
        $accentColor = [System.Drawing.Color]::FromArgb(97, 175, 239)
        $statusBg    = [System.Drawing.Color]::FromArgb(33, 37, 43)
        $statusFg    = [System.Drawing.Color]::FromArgb(157, 165, 180)
        $gutterFg    = [System.Drawing.Color]::FromArgb(92, 99, 112)
        $sepColor    = [System.Drawing.Color]::FromArgb(49, 54, 63)
        $colors = @{
            Keyword = [System.Drawing.Color]::FromArgb(198, 120, 221)
            String  = [System.Drawing.Color]::FromArgb(152, 195, 121)
            Number  = [System.Drawing.Color]::FromArgb(209, 154, 102)
            Func    = [System.Drawing.Color]::FromArgb(97, 175, 239)
            Type    = [System.Drawing.Color]::FromArgb(229, 192, 123)
            IO      = [System.Drawing.Color]::FromArgb(86, 182, 194)
            Var     = [System.Drawing.Color]::FromArgb(224, 108, 117)
            Tag     = [System.Drawing.Color]::FromArgb(224, 108, 117)
            Attr    = [System.Drawing.Color]::FromArgb(209, 154, 102)
            Bracket = [System.Drawing.Color]::FromArgb(157, 165, 180)
            Default = [System.Drawing.Color]::FromArgb(171, 178, 191)
        }
    } else {
        $bgEditor    = [System.Drawing.Color]::FromArgb(30, 30, 30)
        $bgBar       = [System.Drawing.Color]::FromArgb(37, 37, 38)
        $accentColor = [System.Drawing.Color]::FromArgb(0, 122, 204)
        $statusBg    = [System.Drawing.Color]::FromArgb(0, 122, 204)
        $statusFg    = [System.Drawing.Color]::White
        $gutterFg    = [System.Drawing.Color]::FromArgb(133, 133, 133)
        $sepColor    = [System.Drawing.Color]::FromArgb(45, 45, 45)
        $colors = @{
            Keyword = [System.Drawing.Color]::FromArgb(197, 134, 192)
            String  = [System.Drawing.Color]::FromArgb(206, 145, 120)
            Number  = [System.Drawing.Color]::FromArgb(181, 206, 168)
            Func    = [System.Drawing.Color]::FromArgb(220, 220, 170)
            Type    = [System.Drawing.Color]::FromArgb(78, 201, 176)
            IO      = [System.Drawing.Color]::FromArgb(156, 220, 254)
            Var     = [System.Drawing.Color]::FromArgb(156, 220, 254)
            Tag     = [System.Drawing.Color]::FromArgb(86, 156, 214)
            Attr    = [System.Drawing.Color]::FromArgb(156, 220, 254)
            Bracket = [System.Drawing.Color]::FromArgb(128, 128, 128)
            Default = [System.Drawing.Color]::FromArgb(212, 212, 212)
        }
    }

    # Language tab icon & status bar label
    $langMeta = switch ($Language) {
        "cpp"  { @{ Badge = "C++"; Color = [System.Drawing.Color]::FromArgb(97, 175, 239);  Label = "C++" } }
        "html" { @{ Badge = "<>";  Color = [System.Drawing.Color]::FromArgb(228, 77, 38);   Label = "HTML" } }
        "php"  { @{ Badge = "PHP"; Color = [System.Drawing.Color]::FromArgb(136, 146, 191); Label = "PHP" } }
        "js"   { @{ Badge = "JS";  Color = [System.Drawing.Color]::FromArgb(241, 224, 90);  Label = "JavaScript" } }
    }

    # Draw editor background, tab bar, active tab, and gutter divider
    $g.FillRectangle((New-Object System.Drawing.SolidBrush($bgEditor)), 0, 0, $width, $height)
    $g.FillRectangle((New-Object System.Drawing.SolidBrush($bgBar)), 0, 0, $width, $topBarHeight)
    $tabWidth = 250
    $g.FillRectangle((New-Object System.Drawing.SolidBrush($bgEditor)), 0, 0, $tabWidth, $topBarHeight)
    $g.FillRectangle((New-Object System.Drawing.SolidBrush($accentColor)), 0, 0, $tabWidth, 2)
    $g.DrawLine((New-Object System.Drawing.Pen($sepColor, 1)), $gutterWidth, $topBarHeight, $gutterWidth, $height - $bottomBarHeight)

    $fontTabIcon = New-Object System.Drawing.Font("Segoe UI", 8.5, [System.Drawing.FontStyle]::Bold)
    $fontTab     = New-Object System.Drawing.Font("Segoe UI", 9.5, [System.Drawing.FontStyle]::Regular)
    $g.DrawString($langMeta.Badge, $fontTabIcon, (New-Object System.Drawing.SolidBrush($langMeta.Color)), 12, 10)
    $g.DrawString($FileName, $fontTab, (New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(225, 228, 232))), 46, 8)
    $g.DrawString([char]0x00D7, $fontTab, (New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(157, 165, 180))), $tabWidth - 22, 7)

    # Create monospace code fonts and measure exact single-character advance width
    $fontCode    = New-Object System.Drawing.Font("Consolas", 10.5, [System.Drawing.FontStyle]::Regular)
    $fontLineNum = New-Object System.Drawing.Font("Consolas", 9.5, [System.Drawing.FontStyle]::Regular)
    $format      = [System.Drawing.StringFormat]::GenericTypographic
    $charWidth   = $g.MeasureString("WWWWWWWWWW", $fontCode, [System.Drawing.PointF]::Empty, $format).Width / 10.0

    $brushes = @{}
    foreach ($k in $colors.Keys) { $brushes[$k] = New-Object System.Drawing.SolidBrush($colors[$k]) }
    $brushLineNum = New-Object System.Drawing.SolidBrush($gutterFg)

    # Render each line with language-aware syntax highlighting
    $y = $topBarHeight + 7
    for ($i = 0; $i -lt $Lines.Count; $i++) {
        $lineNumText = ($StartLine + $i).ToString().PadLeft(3)
        $g.DrawString($lineNumText, $fontLineNum, $brushLineNum, 10, $y + 1)

        $line = $Lines[$i]
        if (-not [string]::IsNullOrWhiteSpace($line)) {
            if ($Language -eq "cpp" -or $Language -eq "js") {
                $pattern = '(?:"(?:\\.|[^"])*")|(?:''(?:\\.|[^''])*'')|(?:#include)|(?:<[a-zA-Z0-9_.]+>)|(?:\b(?:const|int|void|bool|char|double|float|string|var|let|function|class|public|private|struct|new|delete|using|namespace|if|else|for|while|return|break|continue)\b)|(?:\b(?:true|false|NULL|nullptr|INT_MIN|INT_MAX)\b)|(?:\b\d+(?:\.\d+)?\b)|(?:\b[a-zA-Z_]\w*\b)|(?:[^\s\w]+)|\s+'
                $tokens  = [System.Text.RegularExpressions.Regex]::Matches($line, $pattern)
                foreach ($m in $tokens) {
                    $val = $m.Value
                    if ([string]::IsNullOrWhiteSpace($val)) { continue }
                    $x = $codeStartX + ($m.Index * $charWidth)

                    $b = $brushes.Default
                    if ($val.StartsWith('"') -or $val.StartsWith("'") -or $val -match '^<[a-zA-Z0-9_.]+>$') {
                        $b = $brushes.String
                    } elseif ($val -match '^(#include|const|int|void|bool|char|double|float|string|var|let|function|class|public|private|struct|new|delete|using|namespace|if|else|for|while|return|break|continue)$') {
                        $b = $brushes.Keyword
                    } elseif ($val -match '^(true|false|NULL|nullptr|INT_MIN|INT_MAX|\d+(\.\d+)?)$') {
                        $b = $brushes.Number
                    } elseif ($val -match '^(cout|cin|endl|std|document|console|window)$') {
                        $b = $brushes.IO
                    } elseif ($val -in $ExtraTypes -or $val -match '^(Node|Tree|BST|AVL|Heap|Stack|Queue)$') {
                        $b = $brushes.Type
                    } elseif ($val -in $ExtraFunctions -or $val -eq 'main') {
                        $b = $brushes.Func
                    } elseif ($val -match '^[a-zA-Z_]\w*$') {
                        $b = $brushes.Var
                    }
                    $g.DrawString($val, $fontCode, $b, [System.Drawing.PointF]::new($x, $y), $format)
                }
            } else {
                # HTML / PHP tokenizer: match comparison operators (<=, >=) BEFORE standalone < so PHP loops never drop them.
                $pattern = '(<\?php|\?>|<!DOCTYPE\s+html>|"[^"]*"|\$[a-zA-Z_][a-zA-Z0-9_]*|</?[a-zA-Z0-9]+|<=|>=|/?>|<|\b(?:if|else|for|while|return|echo|isset)\b|\b\d+(?:\.\d+)?\b|[a-zA-Z\-]+(?=\s*=)|\brequired\b|[^<>"\$\s]+|\s+)'
                $tokens  = [System.Text.RegularExpressions.Regex]::Matches($line, $pattern)
                foreach ($m in $tokens) {
                    $val = $m.Value
                    if ([string]::IsNullOrWhiteSpace($val)) { continue }
                    $x = $codeStartX + ($m.Index * $charWidth)

                    $b = $brushes.Default
                    if ($val -eq '<?php' -or $val -eq '?>' -or $val -match '^<!DOCTYPE' -or $val -match '^</?[a-zA-Z0-9]+$') {
                        $b = $brushes.Tag
                    } elseif ($val -eq '>' -or $val -eq '/>') {
                        $b = $brushes.Bracket
                    } elseif ($val.StartsWith('"')) {
                        $b = $brushes.String
                    } elseif ($val.StartsWith('$')) {
                        $b = $brushes.Var
                    } elseif ($val -match '^(if|else|for|while|return)$') {
                        $b = $brushes.Keyword
                    } elseif ($val -match '^(echo|isset)$') {
                        $b = $brushes.Func
                    } elseif ($val -match '^\d+(\.\d+)?$') {
                        $b = $brushes.Number
                    } elseif ($val -match '^[a-zA-Z\-]+$' -and $line.Substring($m.Index) -match '^[a-zA-Z\-]+\s*=') {
                        $b = $brushes.Attr
                    }
                    $g.DrawString($val, $fontCode, $b, [System.Drawing.PointF]::new($x, $y), $format)
                }
            }
        }
        $y += $lineHeight
    }

    # Bottom VS Code status bar
    $g.FillRectangle((New-Object System.Drawing.SolidBrush($statusBg)), 0, $height - $bottomBarHeight, $width, $bottomBarHeight)
    $fontStatus = New-Object System.Drawing.Font("Segoe UI", 9.0, [System.Drawing.FontStyle]::Regular)
    $themeLabel = if ($Theme -eq "OneDarkPro") { "One Dark Pro" } else { "Dark+" }
    $statusText = "main*   Ln $StartLine, Col 1   Spaces: 4   UTF-8   LF   $($langMeta.Label)   $themeLabel"
    $g.DrawString($statusText, $fontStatus, (New-Object System.Drawing.SolidBrush($statusFg)), 14, $height - $bottomBarHeight + 3)

    $bmp.Save($OutputPath, [System.Drawing.Imaging.ImageFormat]::Png)
    $g.Dispose()
    $bmp.Dispose()
    Write-Host "Rendered VS Code card: $OutputPath ($($Lines.Count) lines, starts at Ln $StartLine)"
}

function Split-FileIntoCodeCards {
    <#
    .SYNOPSIS
        Splits a long source file into uniform multi-card VS Code screenshots
        using explicit 1-based line ranges so code stays large and readable in Word.
    #>
    param(
        [Parameter(Mandatory = $true)] [string]$SourcePath,
        [Parameter(Mandatory = $true)] [string]$OutputPrefix,
        [Parameter(Mandatory = $true)] [array]$Ranges,
        [string]$Language = "cpp",
        [string]$Theme = "OneDarkPro",
        [string[]]$ExtraTypes = @(),
        [string[]]$ExtraFunctions = @()
    )

    $allLines = Get-Content -Path $SourcePath
    $fileName = Split-Path -Leaf $SourcePath

    for ($idx = 0; $idx -lt $Ranges.Count; $idx++) {
        $start = [int]$Ranges[$idx][0]
        $end   = [int]$Ranges[$idx][1]
        $slice = $allLines[($start - 1)..($end - 1)]
        $out   = "${OutputPrefix}_p$($idx + 1).png"

        New-VSCodeEditorCard -OutputPath $out -FileName $fileName -Lines $slice `
            -Language $Language -Theme $Theme -StartLine $start `
            -ExtraTypes $ExtraTypes -ExtraFunctions $ExtraFunctions
    }
}

function New-TerminalOutputCard {
    param(
        [Parameter(Mandatory = $true)] [string]$OutputPath,
        [Parameter(Mandatory = $true)] [string]$Command,
        [Parameter(Mandatory = $true)] [string[]]$OutputLines,
        [string]$Prompt = "PS C:\Lab>",
        [string]$HighlightPattern = "(Nodes =|Size =|Sorted|Result|Total|Search |Inorder|Preorder|Postorder|PASSED)",
        [string]$WarningPattern = "(UNBALANCED|ERROR|FAILED|refused|already exists|Empty)"
    )

    $outDir = Split-Path -Parent $OutputPath
    if ($outDir -and -not (Test-Path $outDir)) {
        New-Item -ItemType Directory -Path $outDir -Force | Out-Null
    }

    $lineHeight   = 19
    $headerHeight = 32
    $width        = 880
    $totalLines   = $OutputLines.Count + 3
    $height       = $headerHeight + ($totalLines * $lineHeight) + 18

    $bmp = New-Object System.Drawing.Bitmap $width, $height
    $g   = [System.Drawing.Graphics]::FromImage($bmp)
    $g.TextRenderingHint = [System.Drawing.Text.TextRenderingHint]::ClearTypeGridFit

    # VS Code integrated terminal background + tab header
    $g.FillRectangle((New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(33, 37, 43))), 0, 0, $width, $height)
    $g.FillRectangle((New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(40, 44, 52))), 0, 0, $width, $headerHeight)

    $fontTab       = New-Object System.Drawing.Font("Segoe UI", 9.0, [System.Drawing.FontStyle]::Regular)
    $fontTabActive = New-Object System.Drawing.Font("Segoe UI", 9.0, [System.Drawing.FontStyle]::Bold)
    $brushDim      = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(157, 165, 180))
    $brushActive   = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::White)
    $brushAccent   = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(97, 175, 239))

    $g.DrawString("PROBLEMS",      $fontTab,       $brushDim,    16,  7)
    $g.DrawString("OUTPUT",        $fontTab,       $brushDim,    95,  7)
    $g.DrawString("DEBUG CONSOLE", $fontTab,       $brushDim,    160, 7)
    $g.DrawString("TERMINAL",      $fontTabActive, $brushActive, 275, 7)
    $g.FillRectangle($brushAccent, 275, 29, 68, 2)
    $g.DrawString("PORTS",         $fontTab,       $brushDim,    365, 7)

    $fontTerm     = New-Object System.Drawing.Font("Consolas", 10.0, [System.Drawing.FontStyle]::Regular)
    $brushPrompt  = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(152, 195, 121))
    $brushCmd     = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(220, 223, 228))
    $brushOut     = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(171, 178, 191))
    $brushHi      = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(97, 175, 239))
    $brushWarn    = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(229, 192, 123))
    $brushCursor  = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::White)
    $format       = [System.Drawing.StringFormat]::GenericTypographic

    # Command line (add explicit +8px gap because GenericTypographic trims trailing spaces)
    $y = $headerHeight + 10
    $g.DrawString($Prompt, $fontTerm, $brushPrompt, [System.Drawing.PointF]::new(16, $y), $format)
    $promptWidth = $g.MeasureString($Prompt, $fontTerm, [System.Drawing.PointF]::Empty, $format).Width
    $g.DrawString($Command, $fontTerm, $brushCmd, [System.Drawing.PointF]::new(16 + $promptWidth + 8, $y), $format)
    $y += $lineHeight

    foreach ($line in $OutputLines) {
        $brush = $brushOut
        if ($WarningPattern -and $line -match $WarningPattern) {
            $brush = $brushWarn
        } elseif ($HighlightPattern -and $line -match $HighlightPattern) {
            $brush = $brushHi
        }
        $g.DrawString($line, $fontTerm, $brush, [System.Drawing.PointF]::new(16, $y), $format)
        $y += $lineHeight
    }

    # Trailing prompt with solid block cursor
    $y += 4
    $g.DrawString($Prompt, $fontTerm, $brushPrompt, [System.Drawing.PointF]::new(16, $y), $format)
    $g.FillRectangle($brushCursor, 16 + $promptWidth + 8, $y + 1, 8, 14)

    $bmp.Save($OutputPath, [System.Drawing.Imaging.ImageFormat]::Png)
    $g.Dispose()
    $bmp.Dispose()
    Write-Host "Rendered Terminal card: $OutputPath ($($OutputLines.Count) lines)"
}

function New-TreeDiagramCard {
    <#
    .SYNOPSIS
        Renders a crisp white-background Binary Tree, AVL Tree, or Binary Heap PNG diagram,
        with optional highlighted paths and an aligned heap array index strip underneath.
    #>
    param(
        [Parameter(Mandatory = $true)] [string]$OutputPath,
        [int]$Width = 820,
        [int]$Height = 360,
        [string]$Title = "",
        [Parameter(Mandatory = $true)] [hashtable]$Nodes,
        [Parameter(Mandatory = $true)] [array]$Edges,
        [array]$ExtraLabels = @(),
        [int]$NodeRadius = 20,
        [array]$ArrayBoxes = @()
    )

    $outDir = Split-Path -Parent $OutputPath
    if ($outDir -and -not (Test-Path $outDir)) {
        New-Item -ItemType Directory -Path $outDir -Force | Out-Null
    }

    $bmp = New-Object System.Drawing.Bitmap $Width, $Height
    $g   = [System.Drawing.Graphics]::FromImage($bmp)
    $g.SmoothingMode     = [System.Drawing.Drawing2D.SmoothingMode]::AntiAlias
    $g.TextRenderingHint = [System.Drawing.Text.TextRenderingHint]::ClearTypeGridFit
    $g.Clear([System.Drawing.Color]::White)

    $fontTitle = New-Object System.Drawing.Font("Times New Roman", 13,   [System.Drawing.FontStyle]::Bold)
    $fontNode  = New-Object System.Drawing.Font("Times New Roman", 11.5, [System.Drawing.FontStyle]::Bold)
    $fontSmall = New-Object System.Drawing.Font("Times New Roman", 9.5,  [System.Drawing.FontStyle]::Bold)
    $fontSub   = New-Object System.Drawing.Font("Times New Roman", 10.5, [System.Drawing.FontStyle]::Regular)

    $brushBlack    = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::Black)
    $brushNodeFill = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(245, 247, 250))
    $brushHiFill   = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(230, 242, 255))
    $brushBoxFill  = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(244, 246, 249))

    $penEdge   = New-Object System.Drawing.Pen([System.Drawing.Color]::FromArgb(60, 60, 60), 2)
    $penHiEdge = New-Object System.Drawing.Pen([System.Drawing.Color]::FromArgb(24, 90, 180), 3)
    $penNode   = New-Object System.Drawing.Pen([System.Drawing.Color]::Black, 2)
    $penHiNode = New-Object System.Drawing.Pen([System.Drawing.Color]::FromArgb(24, 90, 180), 2.5)
    $penBox    = New-Object System.Drawing.Pen([System.Drawing.Color]::FromArgb(80, 80, 80), 1.5)

    $centerFormat = New-Object System.Drawing.StringFormat
    $centerFormat.Alignment     = [System.Drawing.StringAlignment]::Center
    $centerFormat.LineAlignment = [System.Drawing.StringAlignment]::Center

    if ($Title) {
        $g.DrawString($Title, $fontTitle, $brushBlack, [System.Drawing.RectangleF]::new(0, 8, $Width, 28), $centerFormat)
    }

    # 1. Draw connecting edges first so node circles sit cleanly on top
    foreach ($edge in $Edges) {
        $fromNode = $Nodes[$edge.from]
        $toNode   = $Nodes[$edge.to]
        $pen      = if ($edge.hi) { $penHiEdge } else { $penEdge }
        $g.DrawLine($pen, $fromNode.x, $fromNode.y, $toNode.x, $toNode.y)
    }

    # 2. Draw circular tree nodes
    foreach ($key in $Nodes.Keys) {
        $node   = $Nodes[$key]
        $radius = if ($node.r) { $node.r } else { $NodeRadius }
        $fill   = if ($node.hi) { $brushHiFill } else { $brushNodeFill }
        $pen    = if ($node.hi) { $penHiNode } else { $penNode }
        $font   = if ($node.small) { $fontSmall } else { $fontNode }

        $rect = [System.Drawing.RectangleF]::new($node.x - $radius, $node.y - $radius, $radius * 2, $radius * 2)
        $g.FillEllipse($fill, $rect)
        $g.DrawEllipse($pen, $rect)
        $g.DrawString([string]$node.label, $font, $brushBlack, $rect, $centerFormat)
    }

    # 3. Optional array index strip beneath heap trees
    foreach ($box in $ArrayBoxes) {
        $g.FillRectangle($brushBoxFill, $box.x, $box.y, $box.w, $box.h)
        $g.DrawRectangle($penBox, $box.x, $box.y, $box.w, $box.h)
        $g.DrawString([string]$box.val, $fontSmall, $brushBlack, [System.Drawing.RectangleF]::new($box.x, $box.y, $box.w, $box.h), $centerFormat)
        $g.DrawString([string]$box.idx, $fontSub, $brushBlack, [System.Drawing.RectangleF]::new($box.x, $box.y + $box.h + 2, $box.w, 20), $centerFormat)
    }

    # 4. Optional captions or balance-factor annotations
    foreach ($lbl in $ExtraLabels) {
        $font = if ($lbl.bold) { $fontNode } else { $fontSub }
        $g.DrawString([string]$lbl.text, $font, $brushBlack, [System.Drawing.RectangleF]::new($lbl.x, $lbl.y, $lbl.w, 24), $centerFormat)
    }

    $bmp.Save($OutputPath, [System.Drawing.Imaging.ImageFormat]::Png)
    $g.Dispose()
    $bmp.Dispose()
    Write-Host "Rendered Tree diagram: $OutputPath (${Width}x${Height})"
}
