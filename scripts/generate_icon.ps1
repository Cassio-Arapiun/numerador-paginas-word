$ErrorActionPreference = "Stop"
Add-Type -AssemblyName System.Drawing

$root = Split-Path -Parent (Split-Path -Parent $MyInvocation.MyCommand.Path)
$assetsDir = Join-Path $root "assets"
if (-not (Test-Path $assetsDir)) { New-Item -ItemType Directory -Path $assetsDir | Out-Null }

function New-RoundedRectPath([float]$x, [float]$y, [float]$w, [float]$h, [float]$r) {
    $path = New-Object System.Drawing.Drawing2D.GraphicsPath
    $d = [Math]::Min([Math]::Min($r * 2, $w), $h)
    $path.AddArc($x, $y, $d, $d, 180, 90)
    $path.AddArc($x + $w - $d, $y, $d, $d, 270, 90)
    $path.AddArc($x + $w - $d, $y + $h - $d, $d, $d, 0, 90)
    $path.AddArc($x, $y + $h - $d, $d, $d, 90, 90)
    $path.CloseFigure()
    return $path
}

function Render-AppIconBitmap([int]$size) {
    $bmp = New-Object System.Drawing.Bitmap($size, $size, [System.Drawing.Imaging.PixelFormat]::Format32bppArgb)
    $g = [System.Drawing.Graphics]::FromImage($bmp)
    $g.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::AntiAlias
    $g.InterpolationMode = [System.Drawing.Drawing2D.InterpolationMode]::HighQualityBicubic
    $g.PixelOffsetMode = [System.Drawing.Drawing2D.PixelOffsetMode]::HighQuality
    $g.TextRenderingHint = [System.Drawing.Text.TextRenderingHint]::AntiAliasGridFit
    $g.Clear([System.Drawing.Color]::Transparent)

    [float]$s = $size
    [float]$pad = $s * 0.055
    [float]$bw = $s - ($pad * 2)
    $bgRect = New-Object System.Drawing.RectangleF($pad, $pad, $bw, $bw)

    # Outer squircle with rich blue gradient
    $bgPath = New-RoundedRectPath $pad $pad $bw $bw ([float]($s * 0.22))
    $gradBrush = New-Object System.Drawing.Drawing2D.LinearGradientBrush(
        $bgRect,
        [System.Drawing.Color]::FromArgb(59, 130, 246),
        [System.Drawing.Color]::FromArgb(29, 78, 216),
        [float]45.0)
    $g.FillPath($gradBrush, $bgPath)

    # Subtle inner top gloss
    [float]$glossH = $bw * 0.48
    $glossRect = New-Object System.Drawing.RectangleF($pad, $pad, $bw, $glossH)
    $glossBrush = New-Object System.Drawing.Drawing2D.LinearGradientBrush(
        $glossRect,
        [System.Drawing.Color]::FromArgb(46, 255, 255, 255),
        [System.Drawing.Color]::FromArgb(0, 255, 255, 255),
        [float]90.0)
    $g.SetClip($bgPath)
    $g.FillRectangle($glossBrush, $glossRect)
    $g.ResetClip()

    # White folded-corner document sheet
    $dx = $s * 0.22
    $dy = $s * 0.17
    $dw = $s * 0.48
    $dh = $s * 0.62
    $fold = $s * 0.13

    # Soft shadow behind sheet
    $shPath = New-Object System.Drawing.Drawing2D.GraphicsPath
    $shOff = $s * 0.022
    $shPath.AddPolygon(@(
        (New-Object System.Drawing.PointF(($dx + $shOff), ($dy + $shOff))),
        (New-Object System.Drawing.PointF(($dx + $dw - $fold + $shOff), ($dy + $shOff))),
        (New-Object System.Drawing.PointF(($dx + $dw + $shOff), ($dy + $fold + $shOff))),
        (New-Object System.Drawing.PointF(($dx + $dw + $shOff), ($dy + $dh + $shOff))),
        (New-Object System.Drawing.PointF(($dx + $shOff), ($dy + $dh + $shOff)))
    ))
    $shBrush = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(48, 15, 23, 42))
    $g.FillPath($shBrush, $shPath)

    # Sheet polygon
    $docPath = New-Object System.Drawing.Drawing2D.GraphicsPath
    $docPath.AddPolygon(@(
        (New-Object System.Drawing.PointF($dx, $dy)),
        (New-Object System.Drawing.PointF(($dx + $dw - $fold), $dy)),
        (New-Object System.Drawing.PointF(($dx + $dw), ($dy + $fold))),
        (New-Object System.Drawing.PointF(($dx + $dw), ($dy + $dh))),
        (New-Object System.Drawing.PointF($dx, ($dy + $dh)))
    ))
    $docBrush = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::White)
    $g.FillPath($docBrush, $docPath)

    # Folded corner triangle
    $foldPath = New-Object System.Drawing.Drawing2D.GraphicsPath
    $foldPath.AddPolygon(@(
        (New-Object System.Drawing.PointF(($dx + $dw - $fold), $dy)),
        (New-Object System.Drawing.PointF(($dx + $dw), ($dy + $fold))),
        (New-Object System.Drawing.PointF(($dx + $dw - $fold), ($dy + $fold)))
    ))
    $foldBrush = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(191, 219, 254))
    $g.FillPath($foldBrush, $foldPath)

    # Clean text lines on sheet
    $lineColor = [System.Drawing.Color]::FromArgb(148, 163, 184)
    $linePen = New-Object System.Drawing.Pen($lineColor, [Math]::Max(1.2, $s * 0.032))
    $linePen.StartCap = [System.Drawing.Drawing2D.LineCap]::Round
    $linePen.EndCap = [System.Drawing.Drawing2D.LineCap]::Round

    $lx1 = $dx + $dw * 0.16
    $g.DrawLine($linePen, $lx1, ($dy + $dh * 0.32), ($dx + $dw * 0.66), ($dy + $dh * 0.32))
    $g.DrawLine($linePen, $lx1, ($dy + $dh * 0.46), ($dx + $dw * 0.80), ($dy + $dh * 0.46))
    $g.DrawLine($linePen, $lx1, ($dy + $dh * 0.60), ($dx + $dw * 0.62), ($dy + $dh * 0.60))
    $g.DrawLine($linePen, $lx1, ($dy + $dh * 0.74), ($dx + $dw * 0.48), ($dy + $dh * 0.74))

    # Crisp emerald/cyan number badge at bottom-right corner
    [float]$badgeSize = $s * 0.36
    [float]$bx = $s - $pad - $badgeSize - ($s * 0.04)
    [float]$by = $s - $pad - $badgeSize - ($s * 0.04)
    $badgeRect = New-Object System.Drawing.RectangleF($bx, $by, $badgeSize, $badgeSize)

    # Halo border around badge
    [float]$haloPad = [Math]::Max(1.0, $s * 0.025)
    $haloBrush = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(29, 78, 216))
    $g.FillEllipse($haloBrush, [float]($bx - $haloPad), [float]($by - $haloPad), [float]($badgeSize + $haloPad * 2), [float]($badgeSize + $haloPad * 2))

    $badgeBrush = New-Object System.Drawing.Drawing2D.LinearGradientBrush(
        $badgeRect,
        [System.Drawing.Color]::FromArgb(16, 185, 129),
        [System.Drawing.Color]::FromArgb(5, 150, 105),
        [float]45.0)
    $g.FillEllipse($badgeBrush, $badgeRect)

    # "#" glyph inside badge
    [float]$fontSize = [Math]::Max(6.0, $badgeSize * 0.56)
    $font = New-Object System.Drawing.Font("Segoe UI", $fontSize, [System.Drawing.FontStyle]::Bold, [System.Drawing.GraphicsUnit]::Pixel)
    $sf = New-Object System.Drawing.StringFormat
    $sf.Alignment = [System.Drawing.StringAlignment]::Center
    $sf.LineAlignment = [System.Drawing.StringAlignment]::Center
    $txtBrush = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::White)
    $g.DrawString("#", $font, $txtBrush, $badgeRect, $sf)

    # Cleanup
    $txtBrush.Dispose(); $sf.Dispose(); $font.Dispose()
    $badgeBrush.Dispose(); $haloBrush.Dispose()
    $linePen.Dispose(); $foldBrush.Dispose(); $foldPath.Dispose()
    $docBrush.Dispose(); $docPath.Dispose(); $shBrush.Dispose(); $shPath.Dispose()
    $glossBrush.Dispose(); $gradBrush.Dispose(); $bgPath.Dispose()
    $g.Dispose()
    return $bmp
}

$sizes = @(16, 32, 48, 64, 256)
$pngBlobs = New-Object System.Collections.Generic.List[byte[]]

foreach ($sz in $sizes) {
    $bmp = Render-AppIconBitmap $sz
    if ($sz -eq 256) {
        $bmp.Save((Join-Path $assetsDir "app_icon.png"), [System.Drawing.Imaging.ImageFormat]::Png)
    }
    $ms = New-Object System.IO.MemoryStream
    $bmp.Save($ms, [System.Drawing.Imaging.ImageFormat]::Png)
    $pngBlobs.Add($ms.ToArray())
    $ms.Dispose()
    $bmp.Dispose()
}

# Assemble multi-resolution ICO file (PNG-encoded entries)
$icoPath = Join-Path $assetsDir "app.ico"
$fs = [System.IO.File]::Create($icoPath)
$bw = New-Object System.IO.BinaryWriter($fs)

# ICONDIR header: reserved=0, type=1 (ICO), count=$sizes.Count
$bw.Write([UInt16]0)
$bw.Write([UInt16]1)
$bw.Write([UInt16]$sizes.Count)

$offset = 6 + (16 * $sizes.Count)
for ($i = 0; $i -lt $sizes.Count; $i++) {
    $sz = $sizes[$i]
    $blob = $pngBlobs[$i]
    $dimByte = if ($sz -ge 256) { [byte]0 } else { [byte]$sz }
    $bw.Write($dimByte)        # width
    $bw.Write($dimByte)        # height
    $bw.Write([byte]0)         # color count
    $bw.Write([byte]0)         # reserved
    $bw.Write([UInt16]1)       # color planes
    $bw.Write([UInt16]32)      # bits per pixel
    $bw.Write([UInt32]$blob.Length)
    $bw.Write([UInt32]$offset)
    $offset += $blob.Length
}

for ($i = 0; $i -lt $pngBlobs.Count; $i++) {
    $bw.Write($pngBlobs[$i])
}

$bw.Flush()
$bw.Dispose()
$fs.Dispose()

Write-Host "Icon generated successfully: $icoPath"
