param(
    [string]$AssetsDir = (Join-Path $PSScriptRoot '..\shared\assets')
)

Add-Type -AssemblyName System.Drawing
$ErrorActionPreference = 'Stop'

$iconsDir = Join-Path $AssetsDir 'icons'
New-Item -ItemType Directory -Force -Path $iconsDir | Out-Null

$cDark   = [System.Drawing.Color]::FromArgb(255, 0x2C, 0x35, 0x40)
$cBlue   = [System.Drawing.Color]::FromArgb(255, 0x2B, 0x88, 0xD8)
$cBlueLt = [System.Drawing.Color]::FromArgb(255, 0x7A, 0xC1, 0xF5)
$cOrange = [System.Drawing.Color]::FromArgb(255, 0xE5, 0x87, 0x4F)
$cRed    = [System.Drawing.Color]::FromArgb(255, 0xD9, 0x53, 0x5F)
$cGreen  = [System.Drawing.Color]::FromArgb(255, 0x3A, 0xA8, 0x86)
$cMuted  = [System.Drawing.Color]::FromArgb(255, 0x98, 0xA4, 0xB3)
$cWhite  = [System.Drawing.Color]::White

function New-RoundedRectPath([float]$x, [float]$y, [float]$w, [float]$h, [float]$r) {
    $path = New-Object System.Drawing.Drawing2D.GraphicsPath
    $d = $r * 2
    $path.AddArc($x, $y, $d, $d, 180, 90)
    $path.AddArc($x + $w - $d, $y, $d, $d, 270, 90)
    $path.AddArc($x + $w - $d, $y + $h - $d, $d, $d, 0, 90)
    $path.AddArc($x, $y + $h - $d, $d, $d, 90, 90)
    $path.CloseFigure()
    return $path
}

function Render-BrandLogo([int]$size) {
    $bmp = New-Object System.Drawing.Bitmap($size, $size, [System.Drawing.Imaging.PixelFormat]::Format32bppArgb)
    $g = [System.Drawing.Graphics]::FromImage($bmp)
    $g.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::AntiAlias
    $g.PixelOffsetMode = [System.Drawing.Drawing2D.PixelOffsetMode]::HighQuality
    $g.Clear([System.Drawing.Color]::Transparent)

    $s = $size / 256.0
    $pad = 12 * $s
    $rectPath = New-RoundedRectPath $pad $pad ($size - 2 * $pad) ($size - 2 * $pad) (46 * $s)
    $bgBrush = New-Object System.Drawing.Drawing2D.LinearGradientBrush(
        [System.Drawing.PointF]::new(0, 0),
        [System.Drawing.PointF]::new($size, $size),
        [System.Drawing.Color]::FromArgb(255, 0x1A, 0x22, 0x30),
        [System.Drawing.Color]::FromArgb(255, 0x26, 0x35, 0x48))
    $g.FillPath($bgBrush, $rectPath)

    # Subtle inner border
    $borderPen = New-Object System.Drawing.Pen([System.Drawing.Color]::FromArgb(90, 255, 255, 255), [Math]::Max(1.0, 4 * $s))
    $g.DrawPath($borderPen, $rectPath)

    # Three ascending InkCraft blue bars
    $b1 = New-Object System.Drawing.SolidBrush($cBlueLt)
    $b2 = New-Object System.Drawing.SolidBrush($cBlue)
    $b3 = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(255, 0x3B, 0x9A, 0xD8))
    $g.FillPath($b1, (New-RoundedRectPath (48 * $s) (142 * $s) (36 * $s) (62 * $s) (6 * $s)))
    $g.FillPath($b2, (New-RoundedRectPath (102 * $s) (108 * $s) (36 * $s) (96 * $s) (6 * $s)))
    $g.FillPath($b3, (New-RoundedRectPath (156 * $s) (74 * $s) (36 * $s) (130 * $s) (6 * $s)))

    # Crisp rising orange trend curve + ink-nib diamond tip
    $curvePen = New-Object System.Drawing.Pen($cOrange, [Math]::Max(2.0, 14 * $s))
    $curvePen.StartCap = [System.Drawing.Drawing2D.LineCap]::Round
    $curvePen.EndCap = [System.Drawing.Drawing2D.LineCap]::Round
    $curvePen.LineJoin = [System.Drawing.Drawing2D.LineJoin]::Round
    $pts = [System.Drawing.PointF[]]@(
        [System.Drawing.PointF]::new(56 * $s, 118 * $s),
        [System.Drawing.PointF]::new(118 * $s, 86 * $s),
        [System.Drawing.PointF]::new(192 * $s, 48 * $s)
    )
    $g.DrawLines($curvePen, $pts)

    # White spark dot at apex
    $wBrush = New-Object System.Drawing.SolidBrush($cWhite)
    $oBrush = New-Object System.Drawing.SolidBrush($cOrange)
    $g.FillEllipse($oBrush, 174 * $s, 32 * $s, 36 * $s, 36 * $s)
    $g.FillEllipse($wBrush, 184 * $s, 42 * $s, 16 * $s, 16 * $s)

    $g.Dispose()
    return $bmp
}

function Save-MultiResIco([string]$icoPath) {
    $sizes = @(16, 32, 48, 256)
    $pngBlobs = @()
    foreach ($sz in $sizes) {
        $bmp = Render-BrandLogo $sz
        $ms = New-Object System.IO.MemoryStream
        $bmp.Save($ms, [System.Drawing.Imaging.ImageFormat]::Png)
        $pngBlobs += ,($ms.ToArray())
        $ms.Dispose()
        $bmp.Dispose()
    }

    # Save 256px brand preview PNG too
    $preview = Render-BrandLogo 256
    $preview.Save((Join-Path $AssetsDir 'inkcraft-logo-256.png'), [System.Drawing.Imaging.ImageFormat]::Png)
    $preview.Dispose()

    $fs = [System.IO.File]::Create($icoPath)
    $bw = New-Object System.IO.BinaryWriter($fs)
    # ICONDIR header (6 bytes): reserved=0, type=1 (ICO), count
    $bw.Write([uint16]0)
    $bw.Write([uint16]1)
    $bw.Write([uint16]$sizes.Count)

    $offset = 6 + (16 * $sizes.Count)
    for ($i = 0; $i -lt $sizes.Count; $i++) {
        $sz = $sizes[$i]
        $blob = $pngBlobs[$i]
        $bDim = if ($sz -ge 256) { [byte]0 } else { [byte]$sz }
        $bw.Write($bDim)              # width
        $bw.Write($bDim)              # height
        $bw.Write([byte]0)            # color count
        $bw.Write([byte]0)            # reserved
        $bw.Write([uint16]1)          # planes
        $bw.Write([uint16]32)         # bit count
        $bw.Write([uint32]$blob.Length)
        $bw.Write([uint32]$offset)
        $offset += $blob.Length
    }
    foreach ($blob in $pngBlobs) {
        $bw.Write($blob)
    }
    $bw.Flush()
    $bw.Dispose()
    $fs.Dispose()
}

function Render-RibbonIcon([string]$name, [scriptblock]$drawer) {
    # Render at 128x128 supersampled and downsample with HighQualityBicubic to 32x32 for crisp anti-aliasing
    $hi = New-Object System.Drawing.Bitmap(128, 128, [System.Drawing.Imaging.PixelFormat]::Format32bppArgb)
    $g = [System.Drawing.Graphics]::FromImage($hi)
    $g.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::AntiAlias
    $g.PixelOffsetMode = [System.Drawing.Drawing2D.PixelOffsetMode]::HighQuality
    $g.Clear([System.Drawing.Color]::Transparent)

    # Soft airy WinUI 3 rounded card backdrop
    $cardPath = New-RoundedRectPath 4 4 120 120 22
    $g.FillPath((New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(250, 0xF7, 0xFA, 0xFD))), $cardPath)
    $g.DrawPath((New-Object System.Drawing.Pen([System.Drawing.Color]::FromArgb(255, 0xDC, 0xE4, 0xEE), 4)), $cardPath)

    & $drawer $g
    $g.Dispose()

    $out = New-Object System.Drawing.Bitmap(32, 32, [System.Drawing.Imaging.PixelFormat]::Format32bppArgb)
    $og = [System.Drawing.Graphics]::FromImage($out)
    $og.InterpolationMode = [System.Drawing.Drawing2D.InterpolationMode]::HighQualityBicubic
    $og.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::AntiAlias
    $og.DrawImage($hi, 0, 0, 32, 32)
    $og.Dispose()
    $hi.Dispose()

    $out.Save((Join-Path $iconsDir "$name.png"), [System.Drawing.Imaging.ImageFormat]::Png)
    $out.Dispose()
}

$bBlue = New-Object System.Drawing.SolidBrush($cBlue)
$bBlueLt = New-Object System.Drawing.SolidBrush($cBlueLt)
$bOrange = New-Object System.Drawing.SolidBrush($cOrange)
$bRed = New-Object System.Drawing.SolidBrush($cRed)
$bGreen = New-Object System.Drawing.SolidBrush($cGreen)
$bDark = New-Object System.Drawing.SolidBrush($cDark)
$bMuted = New-Object System.Drawing.SolidBrush($cMuted)
$bWhite = New-Object System.Drawing.SolidBrush($cWhite)

$pDark = New-Object System.Drawing.Pen($cDark, 6)
$pBlue = New-Object System.Drawing.Pen($cBlue, 7)
$pOrange = New-Object System.Drawing.Pen($cOrange, 7)
$pWhite = New-Object System.Drawing.Pen($cWhite, 6)
$pGreen = New-Object System.Drawing.Pen($cGreen, 8)
$pRedDash = New-Object System.Drawing.Pen($cRed, 5); $pRedDash.DashStyle = [System.Drawing.Drawing2D.DashStyle]::Dash
$pMutedDash = New-Object System.Drawing.Pen($cMuted, 5); $pMutedDash.DashStyle = [System.Drawing.Drawing2D.DashStyle]::Dash

Save-MultiResIco (Join-Path $AssetsDir 'inkcraft.ico')

# About icon = 32px brand logo
$aboutBmp = Render-BrandLogo 32
$aboutBmp.Save((Join-Path $iconsDir 'about.png'), [System.Drawing.Imaging.ImageFormat]::Png)
$aboutBmp.Dispose()

# 1. Pareto: descending blue bars + orange cumulative curve + red 80% line
Render-RibbonIcon 'pareto' { param($g)
    $g.FillRectangle($bBlue, 22, 42, 20, 62)
    $g.FillRectangle($bBlue, 48, 62, 20, 42)
    $g.FillRectangle($bBlueLt, 74, 78, 20, 26)
    $g.DrawLine($pRedDash, 18, 36, 108, 36)
    $g.DrawLines($pOrange, [System.Drawing.PointF[]]@([System.Drawing.PointF]::new(32, 68), [System.Drawing.PointF]::new(58, 44), [System.Drawing.PointF]::new(84, 30), [System.Drawing.PointF]::new(104, 24)))
}

# 2. SPC: UCL/LCL dashed red + CL muted + blue signal + red outlier dot
Render-RibbonIcon 'spc' { param($g)
    $g.DrawLine($pRedDash, 16, 32, 112, 32)
    $g.DrawLine($pMutedDash, 16, 66, 112, 66)
    $g.DrawLine($pRedDash, 16, 98, 112, 98)
    $g.DrawLines($pBlue, [System.Drawing.PointF[]]@([System.Drawing.PointF]::new(22, 70), [System.Drawing.PointF]::new(44, 58), [System.Drawing.PointF]::new(66, 74), [System.Drawing.PointF]::new(86, 22), [System.Drawing.PointF]::new(106, 62)))
    $g.FillEllipse($bRed, 76, 12, 20, 20)
}

# 3. Histogram: touching bell-shaped blue bars
Render-RibbonIcon 'histogram' { param($g)
    $g.FillRectangle($bBlueLt, 18, 82, 18, 24)
    $g.FillRectangle($bBlue, 37, 56, 18, 50)
    $g.FillRectangle($bBlue, 56, 30, 18, 76)
    $g.FillRectangle($bBlue, 75, 52, 18, 54)
    $g.FillRectangle($bBlueLt, 94, 78, 18, 28)
    $g.DrawLine($pDark, 16, 106, 114, 106)
}

# 4. Boxplot: two boxes with whiskers + orange outlier
Render-RibbonIcon 'boxplot' { param($g)
    $g.DrawLine($pDark, 44, 26, 44, 102)
    $g.FillRectangle($bBlueLt, 28, 46, 32, 36)
    $g.DrawRectangle($pBlue, 28, 46, 32, 36)
    $g.DrawLine($pDark, 28, 64, 60, 64)
    $g.DrawLine($pDark, 86, 34, 86, 98)
    $g.FillRectangle($bBlue, 70, 52, 32, 30)
    $g.DrawLine($pWhite, 70, 68, 102, 68)
    $g.FillEllipse($bRed, 78, 16, 16, 16)
}

# 5. Gantt: staggered horizontal timeline bars
Render-RibbonIcon 'gantt' { param($g)
    $g.DrawLine($pDark, 22, 22, 22, 106)
    $g.FillPath($bBlue, (New-RoundedRectPath 28 28 42 18 5))
    $g.FillPath($bOrange, (New-RoundedRectPath 50 54 48 18 5))
    $g.FillPath($bBlueLt, (New-RoundedRectPath 68 80 40 18 5))
}

# 6. Dumbbell: horizontal connectors with hollow blue + solid orange dots
Render-RibbonIcon 'dumbbell' { param($g)
    foreach ($y in @(34, 64, 94)) {
        $x1 = if ($y -eq 64) { 42 } else { 28 }
        $x2 = if ($y -eq 94) { 86 } else { 98 }
        $g.DrawLine($pDark, $x1, $y, $x2, $y)
        $g.FillEllipse($bWhite, $x1 - 11, $y - 11, 22, 22)
        $g.DrawEllipse($pBlue, $x1 - 11, $y - 11, 22, 22)
        $g.FillEllipse($bOrange, $x2 - 11, $y - 11, 22, 22)
    }
}

# 7. Tornado: mirrored left blue & right orange bars
Render-RibbonIcon 'tornado' { param($g)
    $g.DrawLine($pDark, 64, 20, 64, 108)
    $g.FillRectangle($bBlue, 22, 26, 40, 18)
    $g.FillRectangle($bOrange, 66, 26, 32, 18)
    $g.FillRectangle($bBlue, 32, 54, 30, 18)
    $g.FillRectangle($bOrange, 66, 54, 42, 18)
    $g.FillRectangle($bBlue, 42, 82, 20, 18)
    $g.FillRectangle($bOrange, 66, 82, 26, 18)
}

# 8. More Derived: 2x2 colorful chart grid menu badge
Render-RibbonIcon 'more_derived' { param($g)
    $g.FillPath($bBlue, (New-RoundedRectPath 22 22 36 36 8))
    $g.FillPath($bOrange, (New-RoundedRectPath 70 22 36 36 8))
    $g.FillPath($bBlueLt, (New-RoundedRectPath 22 70 36 36 8))
    $g.FillPath($bGreen, (New-RoundedRectPath 70 70 36 36 8))
}

# 9. Quadrant: crosshair + scatter dots
Render-RibbonIcon 'quadrant' { param($g)
    $g.DrawLine($pMutedDash, 64, 18, 64, 110)
    $g.DrawLine($pMutedDash, 18, 64, 110, 64)
    $g.FillEllipse($bOrange, 80, 26, 18, 18)
    $g.FillEllipse($bOrange, 92, 42, 14, 14)
    $g.FillEllipse($bBlue, 30, 32, 16, 16)
    $g.FillEllipse($bBlueLt, 28, 82, 16, 16)
    $g.FillEllipse($bBlue, 82, 84, 16, 16)
}

# 10. Lollipop: baseline + stems + heads
Render-RibbonIcon 'lollipop' { param($g)
    $g.DrawLine($pDark, 18, 96, 110, 96)
    $g.DrawLine($pBlue, 34, 96, 34, 42); $g.FillEllipse($bBlue, 22, 30, 24, 24)
    $g.DrawLine($pOrange, 64, 96, 64, 28); $g.FillEllipse($bOrange, 52, 16, 24, 24)
    $g.DrawLine($pBlue, 94, 96, 94, 58); $g.FillEllipse($bBlueLt, 82, 46, 24, 24)
}

# 11. Audit Pane: checklist / shield
Render-RibbonIcon 'audit_pane' { param($g)
    $g.FillPath($bBlue, (New-RoundedRectPath 24 20 80 88 12))
    $g.FillPath($bWhite, (New-RoundedRectPath 34 32 60 64 6))
    $g.DrawLines($pGreen, [System.Drawing.PointF[]]@([System.Drawing.PointF]::new(44, 66), [System.Drawing.PointF]::new(58, 80), [System.Drawing.PointF]::new(84, 48)))
}

# 12. Denoise: clean sparkle + chart
Render-RibbonIcon 'denoise' { param($g)
    $g.FillRectangle($bBlueLt, 22, 66, 18, 38)
    $g.FillRectangle($bBlue, 46, 46, 18, 58)
    $g.FillRectangle($bBlue, 70, 58, 18, 46)
    # Orange sparkle star top-right
    $g.DrawLine($pOrange, 96, 18, 96, 50)
    $g.DrawLine($pOrange, 80, 34, 112, 34)
}

# 13. Theme: 3 color swatches
Render-RibbonIcon 'theme' { param($g)
    $g.FillEllipse($bBlue, 22, 26, 44, 44)
    $g.FillEllipse($bOrange, 62, 26, 44, 44)
    $g.FillEllipse($bGreen, 42, 60, 44, 44)
}

# 14. Unit Scale (K/M): crisp "K" badge + down-arrow
Render-RibbonIcon 'unit_scale' { param($g)
    $g.FillPath($bBlue, (New-RoundedRectPath 20 24 88 80 14))
    $font = New-Object System.Drawing.Font('Segoe UI', 44, [System.Drawing.FontStyle]::Bold)
    $sf = New-Object System.Drawing.StringFormat; $sf.Alignment = 'Center'; $sf.LineAlignment = 'Center'
    $g.DrawString('K', $font, $bWhite, [System.Drawing.RectangleF]::new(20, 24, 88, 80), $sf)
    $font.Dispose()
}

# 15. Restore Style: undo circular arrow
Render-RibbonIcon 'restore_style' { param($g)
    $pArc = New-Object System.Drawing.Pen($cBlue, 10)
    $pArc.StartCap = [System.Drawing.Drawing2D.LineCap]::Round
    $pArc.EndCap = [System.Drawing.Drawing2D.LineCap]::Round
    $g.DrawArc($pArc, 26, 26, 76, 76, -150, 260)
    $g.FillPolygon($bOrange, [System.Drawing.PointF[]]@([System.Drawing.PointF]::new(22, 54), [System.Drawing.PointF]::new(44, 24), [System.Drawing.PointF]::new(52, 54)))
}

# 16. Export: HD frame + upward export arrow
Render-RibbonIcon 'export' { param($g)
    $g.DrawPath($pBlue, (New-RoundedRectPath 20 44 88 64 10))
    $g.DrawLine($pOrange, 64, 78, 64, 20)
    $g.DrawLines($pOrange, [System.Drawing.PointF[]]@([System.Drawing.PointF]::new(46, 38), [System.Drawing.PointF]::new(64, 20), [System.Drawing.PointF]::new(82, 38)))
}

# 17. Settings: clean gear ring
Render-RibbonIcon 'settings' { param($g)
    $pGear = New-Object System.Drawing.Pen($cDark, 14)
    $g.DrawEllipse($pGear, 34, 34, 60, 60)
    for ($a = 0; $a -lt 360; $a += 45) {
        $rad = $a * [Math]::PI / 180.0
        $x1 = 64 + [Math]::Cos($rad) * 34
        $y1 = 64 + [Math]::Sin($rad) * 34
        $x2 = 64 + [Math]::Cos($rad) * 48
        $y2 = 64 + [Math]::Sin($rad) * 48
        $g.DrawLine((New-Object System.Drawing.Pen($cBlue, 12)), [float]$x1, [float]$y1, [float]$x2, [float]$y2)
    }
    $g.FillEllipse($bOrange, 52, 52, 24, 24)
}

# 18. Zero Y Axis: Y-axis baseline with crisp "0" badge + grounded bars
Render-RibbonIcon 'zero_y' { param($g)
    $g.DrawLine($pDark, 26, 20, 26, 102)
    $g.DrawLine($pOrange, 20, 102, 110, 102)
    $g.FillRectangle($bBlue, 42, 44, 20, 56)
    $g.FillRectangle($bBlueLt, 70, 62, 20, 38)
    $font = New-Object System.Drawing.Font('Segoe UI', 28, [System.Drawing.FontStyle]::Bold)
    $g.DrawString('0', $font, $bOrange, 92, 66)
    $font.Dispose()
}

# 19. Bar Reverse: descending horizontal bars with top-priority accent & up-arrow
Render-RibbonIcon 'bar_reverse' { param($g)
    $g.DrawLine($pDark, 24, 20, 24, 108)
    $g.FillPath($bOrange, (New-RoundedRectPath 30 26 76 18 5))
    $g.FillPath($bBlue, (New-RoundedRectPath 30 54 56 18 5))
    $g.FillPath($bBlueLt, (New-RoundedRectPath 30 82 36 18 5))
}

# 20. Trend / Error Bar: scatter dots with orange trendline + vertical error bar I-beam
Render-RibbonIcon 'trend_error' { param($g)
    $g.DrawLine($pDark, 22, 104, 108, 104)
    $g.DrawLine($pOrange, 24, 88, 104, 28)
    $g.DrawLine($pBlue, 44, 58, 44, 90); $g.DrawLine($pBlue, 34, 58, 54, 58); $g.DrawLine($pBlue, 34, 90, 54, 90)
    $g.FillEllipse($bBlue, 36, 66, 16, 16)
    $g.DrawLine($pBlue, 84, 26, 84, 60); $g.DrawLine($pBlue, 74, 26, 94, 26); $g.DrawLine($pBlue, 74, 60, 94, 60)
    $g.FillEllipse($bBlue, 76, 35, 16, 16)
}

# 21. Secondary Axis Color Sync: left blue axis + bar, right orange axis + line
Render-RibbonIcon 'secondary_color' { param($g)
    $g.DrawLine($pBlue, 22, 22, 22, 104)
    $g.DrawLine($pOrange, 106, 22, 106, 104)
    $g.FillRectangle($bBlueLt, 36, 54, 22, 48)
    $g.FillRectangle($bBlue, 64, 38, 22, 64)
    $g.DrawLines($pOrange, [System.Drawing.PointF[]]@([System.Drawing.PointF]::new(36, 78), [System.Drawing.PointF]::new(64, 52), [System.Drawing.PointF]::new(94, 30)))
    $g.FillEllipse($bOrange, 86, 22, 16, 16)
}

# 22. Slope: two vertical guides with green rising & red falling slopes
Render-RibbonIcon 'slope' { param($g)
    $g.DrawLine($pMutedDash, 30, 20, 30, 108)
    $g.DrawLine($pMutedDash, 98, 20, 98, 108)
    $g.DrawLine($pGreen, 30, 86, 98, 30)
    $pRed = New-Object System.Drawing.Pen($cRed, 7)
    $g.DrawLine($pRed, 30, 38, 98, 88)
    $g.FillEllipse($bGreen, 21, 77, 18, 18); $g.FillEllipse($bGreen, 89, 21, 18, 18)
    $g.FillEllipse($bRed, 21, 29, 18, 18); $g.FillEllipse($bRed, 89, 79, 18, 18)
}

# 23. Step: sharp right-angle staircase line
Render-RibbonIcon 'step' { param($g)
    $g.DrawLine($pDark, 20, 104, 108, 104)
    $g.DrawLines($pBlue, [System.Drawing.PointF[]]@(
        [System.Drawing.PointF]::new(22, 88),
        [System.Drawing.PointF]::new(52, 88),
        [System.Drawing.PointF]::new(52, 42),
        [System.Drawing.PointF]::new(82, 42),
        [System.Drawing.PointF]::new(82, 64),
        [System.Drawing.PointF]::new(106, 64)
    ))
    $g.FillEllipse($bOrange, 44, 34, 16, 16)
}

# 24. Bullet: 3-tone qualitative bands + inner blue actual bar + dark target marker
Render-RibbonIcon 'bullet' { param($g)
    $bGray1 = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(255, 0xC8, 0xCE, 0xD6))
    $bGray2 = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(255, 0xDF, 0xE4, 0xEA))
    $bGray3 = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(255, 0xED, 0xF1, 0xF5))
    $g.FillRectangle($bGray1, 18, 42, 34, 44)
    $g.FillRectangle($bGray2, 52, 42, 30, 44)
    $g.FillRectangle($bGray3, 82, 42, 28, 44)
    $g.FillRectangle($bBlue, 18, 54, 70, 20)
    $g.FillRectangle($bDark, 92, 34, 8, 60)
}

# 25. Gauge: 180-deg 3-band semicircle arc + dark dial needle
Render-RibbonIcon 'gauge' { param($g)
    $pR = New-Object System.Drawing.Pen($cRed, 16)
    $pO = New-Object System.Drawing.Pen($cOrange, 16)
    $pG = New-Object System.Drawing.Pen($cGreen, 16)
    $g.DrawArc($pR, 22, 36, 84, 84, 180, 60)
    $g.DrawArc($pO, 22, 36, 84, 84, 240, 60)
    $g.DrawArc($pG, 22, 36, 84, 84, 300, 60)
    $g.DrawLine($pDark, 64, 82, 92, 52)
    $g.FillEllipse($bDark, 54, 72, 20, 20)
}

# 26. Mekko: variable-width touching columns
Render-RibbonIcon 'mekko' { param($g)
    $g.FillRectangle($bBlue, 18, 36, 42, 68)
    $g.FillRectangle($bOrange, 62, 56, 26, 48)
    $g.FillRectangle($bGreen, 90, 26, 20, 78)
    $g.DrawLine($pDark, 16, 104, 114, 104)
}

# 27. Waffle: crisp 4x4 micro-square grid (partially highlighted)
Render-RibbonIcon 'waffle' { param($g)
    $bLight = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(255, 0xD8, 0xDE, 0xE4))
    $idx = 0
    for ($r = 3; $r -ge 0; $r--) {
        for ($c = 0; $c -lt 4; $c++) {
            $idx++
            $br = if ($idx -le 11) { $bBlue } else { $bLight }
            $g.FillPath($br, (New-RoundedRectPath (20 + $c * 23) (20 + $r * 23) 18 18 4))
        }
    }
}

# 28. Rose: Nightingale polar petals of varying radii
Render-RibbonIcon 'rose' { param($g)
    $g.FillPie($bBlue, 22, 22, 84, 84, -90, 90)
    $g.FillPie($bOrange, 30, 30, 68, 68, 0, 90)
    $g.FillPie($bGreen, 16, 16, 96, 96, 90, 90)
    $g.FillPie($bBlueLt, 36, 36, 56, 56, 180, 90)
    $g.FillEllipse($bWhite, 52, 52, 24, 24)
}

# 29. Panel: 2x2 small multiples with synchronized mini-lines
Render-RibbonIcon 'panel' { param($g)
    $pMini = New-Object System.Drawing.Pen($cBlue, 5)
    $pMiniO = New-Object System.Drawing.Pen($cOrange, 5)
    foreach ($box in @(@(20,20,$pMini), @(68,20,$pMiniO), @(20,68,$pMiniO), @(68,68,$pMini))) {
        $bx = $box[0]; $by = $box[1]; $pen = $box[2]
        $g.DrawRectangle((New-Object System.Drawing.Pen($cMuted, 3)), $bx, $by, 40, 40)
        $g.DrawLines($pen, [System.Drawing.PointF[]]@(
            [System.Drawing.PointF]::new($bx + 6, $by + 30),
            [System.Drawing.PointF]::new($bx + 18, $by + 16),
            [System.Drawing.PointF]::new($bx + 34, $by + 22)
        ))
    }
}

# 30. Wizard: compass / decision-tree magic node
Render-RibbonIcon 'wizard' { param($g)
    $g.DrawEllipse($pBlue, 22, 22, 84, 84)
    $g.FillPolygon($bOrange, [System.Drawing.PointF[]]@(
        [System.Drawing.PointF]::new(86, 42),
        [System.Drawing.PointF]::new(56, 56),
        [System.Drawing.PointF]::new(72, 72)
    ))
    $g.FillPolygon($bDark, [System.Drawing.PointF[]]@(
        [System.Drawing.PointF]::new(42, 86),
        [System.Drawing.PointF]::new(56, 56),
        [System.Drawing.PointF]::new(72, 72)
    ))
    $g.FillEllipse($bWhite, 58, 58, 12, 12)
}

# 31. Bind Table: table header bar + crisp grid + orange link accent
Render-RibbonIcon 'bind_table' { param($g)
    $g.FillPath($bBlue, (New-RoundedRectPath 18 22 92 24 6))
    $g.DrawPath($pBlue, (New-RoundedRectPath 18 22 92 84 8))
    $g.DrawLine($pMutedDash, 18, 66, 110, 66)
    $g.DrawLine($pMutedDash, 18, 86, 110, 86)
    $g.DrawLine($pMutedDash, 54, 46, 54, 106)
    $g.FillEllipse($bOrange, 76, 72, 34, 34)
    $g.DrawLines($pWhite, [System.Drawing.PointF[]]@(
        [System.Drawing.PointF]::new(85, 89),
        [System.Drawing.PointF]::new(91, 95),
        [System.Drawing.PointF]::new(102, 83)
    ))
}

# 32. Dynamic Name: non-volatile range tag + expanding green arrow
Render-RibbonIcon 'dyn_name' { param($g)
    $g.FillPath($bBlueLt, (New-RoundedRectPath 18 24 62 78 8))
    $g.DrawPath($pBlue, (New-RoundedRectPath 18 24 62 78 8))
    $g.DrawLine($pBlue, 30, 46, 68, 46)
    $g.DrawLine($pBlue, 30, 64, 68, 64)
    $g.DrawLine($pBlue, 30, 82, 58, 82)
    $g.DrawLine($pGreen, 96, 26, 96, 100)
    $g.DrawLines($pGreen, [System.Drawing.PointF[]]@(
        [System.Drawing.PointF]::new(82, 86),
        [System.Drawing.PointF]::new(96, 102),
        [System.Drawing.PointF]::new(110, 86)
    ))
}

# 33. Control Link: dropdown selector box + linked live bars
Render-RibbonIcon 'ctrl_link' { param($g)
    $g.FillPath($bWhite, (New-RoundedRectPath 18 20 92 30 6))
    $g.DrawPath($pBlue, (New-RoundedRectPath 18 20 92 30 6))
    $g.FillPolygon($bOrange, [System.Drawing.PointF[]]@(
        [System.Drawing.PointF]::new(86, 30),
        [System.Drawing.PointF]::new(102, 30),
        [System.Drawing.PointF]::new(94, 42)
    ))
    $g.FillRectangle($bBlueLt, 24, 72, 20, 34)
    $g.FillRectangle($bBlue, 54, 58, 20, 48)
    $g.FillRectangle($bOrange, 84, 66, 20, 40)
    $g.DrawLine($pDark, 18, 106, 110, 106)
}

# 34. NA Break: continuous trend with intentional gap (no drop to zero)
Render-RibbonIcon 'na_break' { param($g)
    $g.DrawLine($pDark, 18, 104, 110, 104)
    $g.DrawLines($pBlue, [System.Drawing.PointF[]]@(
        [System.Drawing.PointF]::new(22, 74),
        [System.Drawing.PointF]::new(46, 44)
    ))
    $g.DrawLines($pBlue, [System.Drawing.PointF[]]@(
        [System.Drawing.PointF]::new(82, 48),
        [System.Drawing.PointF]::new(106, 28)
    ))
    $g.FillEllipse($bBlue, 38, 36, 16, 16)
    $g.FillEllipse($bBlue, 74, 40, 16, 16)
    $g.DrawEllipse($pOrange, 54, 38, 20, 20)
}

Write-Output "Generated inkcraft.ico + 35 Ribbon PNG icons in $AssetsDir"
