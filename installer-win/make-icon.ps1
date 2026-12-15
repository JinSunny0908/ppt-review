param(
  [string]$OutPath = (Join-Path $PSScriptRoot "app.ico")
)

$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Drawing

function New-SquirclePath([float]$x, [float]$y, [float]$w, [float]$h, [float]$r) {
  $path = New-Object System.Drawing.Drawing2D.GraphicsPath
  $d = $r * 2
  $path.AddArc($x, $y, $d, $d, 180, 90)
  $path.AddArc($x + $w - $d, $y, $d, $d, 270, 90)
  $path.AddArc($x + $w - $d, $y + $h - $d, $d, $d, 0, 90)
  $path.AddArc($x, $y + $h - $d, $d, $d, 90, 90)
  $path.CloseFigure()
  return $path
}

function Render-IconBitmap([int]$size) {
  $bmp = New-Object System.Drawing.Bitmap($size, $size, [System.Drawing.Imaging.PixelFormat]::Format32bppArgb)
  $g = [System.Drawing.Graphics]::FromImage($bmp)
  $g.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::AntiAlias
  $g.InterpolationMode = [System.Drawing.Drawing2D.InterpolationMode]::HighQualityBicubic
  $g.PixelOffsetMode = [System.Drawing.Drawing2D.PixelOffsetMode]::HighQuality
  $g.Clear([System.Drawing.Color]::Transparent)

  $s = [float]$size
  $pad = $s * 0.06
  $box = $s - $pad * 2
  $rad = $box * 0.225

  # Base Apple-style squircle gradient (cool slate-blue to deep graphite-indigo)
  $bgPath = New-SquirclePath $pad $pad $box $box $rad
  $bgBrush = New-Object System.Drawing.Drawing2D.LinearGradientBrush(
    (New-Object System.Drawing.PointF([float]$pad, [float]$pad)),
    (New-Object System.Drawing.PointF([float]$pad, [float]($pad + $box))),
    [System.Drawing.Color]::FromArgb(255, 34, 42, 58),
    [System.Drawing.Color]::FromArgb(255, 16, 20, 30)
  )
  $g.FillPath($bgBrush, $bgPath)

  # Subtle top specular edge
  $edgePen = New-Object System.Drawing.Pen([System.Drawing.Color]::FromArgb(72, 255, 255, 255), [Math]::Max(1.0, $s * 0.015))
  $g.DrawPath($edgePen, $bgPath)

  # Back translucent slide card
  $cardW = $box * 0.62
  $cardH = $box * 0.44
  $backX = $pad + $box * 0.24
  $backY = $pad + $box * 0.20
  $backPath = New-SquirclePath $backX $backY $cardW $cardH ($box * 0.06)
  $backBrush = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(70, 255, 255, 255))
  $g.FillPath($backBrush, $backPath)

  # Front crisp white slide card
  $frontX = $pad + $box * 0.14
  $frontY = $pad + $box * 0.31
  $frontPath = New-SquirclePath $frontX $frontY $cardW $cardH ($box * 0.06)
  $frontBrush = New-Object System.Drawing.Drawing2D.LinearGradientBrush(
    (New-Object System.Drawing.PointF([float]$frontX, [float]$frontY)),
    (New-Object System.Drawing.PointF([float]$frontX, [float]($frontY + $cardH))),
    [System.Drawing.Color]::FromArgb(255, 255, 255, 255),
    [System.Drawing.Color]::FromArgb(255, 236, 241, 248)
  )
  $g.FillPath($frontBrush, $frontPath)

  # Clean slide content lines inside front card
  $line1 = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(220, 0, 113, 227))
  $line2 = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(140, 100, 116, 139))
  $lx = $frontX + $cardW * 0.12
  $g.FillRectangle($line1, $lx, $frontY + $cardH * 0.22, $cardW * 0.48, [Math]::Max(1.5, $cardH * 0.13))
  $g.FillRectangle($line2, $lx, $frontY + $cardH * 0.48, $cardW * 0.68, [Math]::Max(1.0, $cardH * 0.09))
  $g.FillRectangle($line2, $lx, $frontY + $cardH * 0.67, $cardW * 0.50, [Math]::Max(1.0, $cardH * 0.09))

  # Signature Apple Amber annotation pin badge (bottom-right of card)
  $pinD = $box * 0.28
  $pinX = $frontX + $cardW - $pinD * 0.62
  $pinY = $frontY + $cardH - $pinD * 0.62
  $pinShadow = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(90, 0, 0, 0))
  $g.FillEllipse($pinShadow, $pinX, $pinY + $s * 0.015, $pinD, $pinD)

  $pinBrush = New-Object System.Drawing.Drawing2D.LinearGradientBrush(
    (New-Object System.Drawing.PointF([float]$pinX, [float]$pinY)),
    (New-Object System.Drawing.PointF([float]$pinX, [float]($pinY + $pinD))),
    [System.Drawing.Color]::FromArgb(255, 255, 179, 64),
    [System.Drawing.Color]::FromArgb(255, 245, 130, 11)
  )
  $g.FillEllipse($pinBrush, $pinX, $pinY, $pinD, $pinD)
  $pinRing = New-Object System.Drawing.Pen([System.Drawing.Color]::White, [Math]::Max(1.2, $s * 0.028))
  $g.DrawEllipse($pinRing, $pinX, $pinY, $pinD, $pinD)

  $g.Dispose()
  return $bmp
}

# Build multi-resolution PNG-backed ICO (16, 32, 64, 256)
$sizes = @(16, 32, 64, 256)
$pngBlobs = @()
foreach ($sz in $sizes) {
  $bmp = Render-IconBitmap $sz
  $ms = New-Object System.IO.MemoryStream
  $bmp.Save($ms, [System.Drawing.Imaging.ImageFormat]::Png)
  $pngBlobs += ,$ms.ToArray()
  $ms.Dispose()
  $bmp.Dispose()
}

$outMs = New-Object System.IO.MemoryStream
$bw = New-Object System.IO.BinaryWriter($outMs)
# ICONDIR header
$bw.Write([UInt16]0)
$bw.Write([UInt16]1)
$bw.Write([UInt16]$sizes.Count)

$offset = 6 + (16 * $sizes.Count)
for ($i = 0; $i -lt $sizes.Count; $i++) {
  $sz = $sizes[$i]
  $blob = $pngBlobs[$i]
  $bw.Write([Byte]$(if ($sz -ge 256) { 0 } else { $sz }))
  $bw.Write([Byte]$(if ($sz -ge 256) { 0 } else { $sz }))
  $bw.Write([Byte]0)
  $bw.Write([Byte]0)
  $bw.Write([UInt16]1)
  $bw.Write([UInt16]32)
  $bw.Write([UInt32]$blob.Length)
  $bw.Write([UInt32]$offset)
  $offset += $blob.Length
}
foreach ($blob in $pngBlobs) {
  $bw.Write($blob)
}
$bw.Flush()
[System.IO.File]::WriteAllBytes($OutPath, $outMs.ToArray())
$bw.Dispose()
$outMs.Dispose()

Write-Output "Generated icon: $OutPath ($((Get-Item $OutPath).Length) bytes)"
