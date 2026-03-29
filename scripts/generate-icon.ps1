$ErrorActionPreference = "Stop"
Add-Type -AssemblyName System.Drawing

function New-RoundedRectPath {
  param(
    [float]$X,
    [float]$Y,
    [float]$Width,
    [float]$Height,
    [float]$Radius
  )

  $path = New-Object System.Drawing.Drawing2D.GraphicsPath
  $diameter = [Math]::Max(1, $Radius * 2)
  $path.AddArc($X, $Y, $diameter, $diameter, 180, 90)
  $path.AddArc($X + $Width - $diameter, $Y, $diameter, $diameter, 270, 90)
  $path.AddArc($X + $Width - $diameter, $Y + $Height - $diameter, $diameter, $diameter, 0, 90)
  $path.AddArc($X, $Y + $Height - $diameter, $diameter, $diameter, 90, 90)
  $path.CloseFigure()
  return $path
}

function Save-PngAsIco {
  param(
    [string]$PngPath,
    [string]$IcoPath
  )

  $pngBytes = [System.IO.File]::ReadAllBytes($PngPath)
  $stream = [System.IO.File]::Open($IcoPath, [System.IO.FileMode]::Create)
  $writer = New-Object System.IO.BinaryWriter($stream)
  try {
    $writer.Write([UInt16]0)
    $writer.Write([UInt16]1)
    $writer.Write([UInt16]1)
    $writer.Write([byte]0)
    $writer.Write([byte]0)
    $writer.Write([byte]0)
    $writer.Write([byte]0)
    $writer.Write([UInt16]1)
    $writer.Write([UInt16]32)
    $writer.Write([UInt32]$pngBytes.Length)
    $writer.Write([UInt32]22)
    $writer.Write($pngBytes)
  } finally {
    $writer.Dispose()
    $stream.Dispose()
  }
}

function Draw-ArrowHead {
  param(
    [System.Drawing.Graphics]$Graphics,
    [System.Drawing.Color]$Color,
    [float]$TipX,
    [float]$TipY,
    [double]$AngleDegrees,
    [float]$Length,
    [float]$Width
  )

  $angleRadians = $AngleDegrees * [Math]::PI / 180.0
  $dirX = [Math]::Cos($angleRadians)
  $dirY = [Math]::Sin($angleRadians)
  $baseX = $TipX - ($dirX * $Length)
  $baseY = $TipY - ($dirY * $Length)
  $normalX = -$dirY
  $normalY = $dirX
  $halfWidth = $Width / 2

  $points = @(
    [System.Drawing.PointF]::new($TipX, $TipY),
    [System.Drawing.PointF]::new($baseX + ($normalX * $halfWidth), $baseY + ($normalY * $halfWidth)),
    [System.Drawing.PointF]::new($baseX - ($normalX * $halfWidth), $baseY - ($normalY * $halfWidth))
  )
  $brush = New-Object System.Drawing.SolidBrush($Color)
  try {
    $Graphics.FillPolygon($brush, $points)
  } finally {
    $brush.Dispose()
  }
}

$projectRoot = Split-Path -Parent $PSScriptRoot
$assetsDir = Join-Path $projectRoot "assets"
New-Item -ItemType Directory -Force -Path $assetsDir | Out-Null

$iconPng = Join-Path $assetsDir "icon.png"
$iconIco = Join-Path $assetsDir "icon.ico"

$size = 1024
$bitmap = New-Object System.Drawing.Bitmap($size, $size)
$graphics = [System.Drawing.Graphics]::FromImage($bitmap)

try {
  $graphics.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::AntiAlias
  $graphics.InterpolationMode = [System.Drawing.Drawing2D.InterpolationMode]::HighQualityBicubic
  $graphics.PixelOffsetMode = [System.Drawing.Drawing2D.PixelOffsetMode]::HighQuality
  $graphics.TextRenderingHint = [System.Drawing.Text.TextRenderingHint]::AntiAliasGridFit
  $graphics.Clear([System.Drawing.Color]::Transparent)

  $outerPath = New-RoundedRectPath 92 92 840 840 210
  $outerRect = New-Object System.Drawing.RectangleF 92, 92, 840, 840
  $outerBrush = New-Object System.Drawing.Drawing2D.LinearGradientBrush(
    $outerRect,
    [System.Drawing.Color]::FromArgb(255, 249, 242, 233),
    [System.Drawing.Color]::FromArgb(255, 225, 143, 92),
    45
  )
  $graphics.FillPath($outerBrush, $outerPath)

  $overlayBrush = New-Object System.Drawing.Drawing2D.LinearGradientBrush(
    $outerRect,
    [System.Drawing.Color]::FromArgb(0, 255, 255, 255),
    [System.Drawing.Color]::FromArgb(155, 181, 89, 52),
    90
  )
  $graphics.FillPath($overlayBrush, $outerPath)

  $orbTeal = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(72, 52, 186, 171))
  $orbOrange = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(78, 219, 104, 63))
  $graphics.FillEllipse($orbTeal, 620, 120, 240, 240)
  $graphics.FillEllipse($orbOrange, 138, 612, 270, 270)

  $outerStroke = New-Object System.Drawing.Pen([System.Drawing.Color]::FromArgb(88, 255, 255, 255), 8)
  $graphics.DrawPath($outerStroke, $outerPath)

  $shadowPath = New-RoundedRectPath 286 264 452 492 102
  $shadowBrush = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(44, 28, 17, 10))
  $graphics.FillPath($shadowBrush, $shadowPath)

  $sheetPath = New-RoundedRectPath 272 246 452 492 102
  $sheetRect = New-Object System.Drawing.RectangleF 272, 246, 452, 492
  $sheetBrush = New-Object System.Drawing.Drawing2D.LinearGradientBrush(
    $sheetRect,
    [System.Drawing.Color]::FromArgb(255, 255, 250, 244),
    [System.Drawing.Color]::FromArgb(255, 242, 232, 218),
    90
  )
  $graphics.FillPath($sheetBrush, $sheetPath)
  $sheetStroke = New-Object System.Drawing.Pen([System.Drawing.Color]::FromArgb(140, 255, 255, 255), 6)
  $graphics.DrawPath($sheetStroke, $sheetPath)

  $headerPath = New-RoundedRectPath 304 280 388 108 52
  $headerRect = New-Object System.Drawing.RectangleF 304, 280, 388, 108
  $headerBrush = New-Object System.Drawing.Drawing2D.LinearGradientBrush(
    $headerRect,
    [System.Drawing.Color]::FromArgb(255, 208, 96, 49),
    [System.Drawing.Color]::FromArgb(255, 155, 47, 16),
    0
  )
  $graphics.FillPath($headerBrush, $headerPath)

  $headerAccent = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(50, 255, 255, 255))
  $graphics.FillEllipse($headerAccent, 334, 312, 54, 54)
  $graphics.FillEllipse($headerAccent, 412, 312, 54, 54)

  $linePen = New-Object System.Drawing.Pen([System.Drawing.Color]::FromArgb(96, 54, 42, 33), 10)
  $linePen.StartCap = [System.Drawing.Drawing2D.LineCap]::Round
  $linePen.EndCap = [System.Drawing.Drawing2D.LineCap]::Round

  foreach ($x in 421, 539) {
    $graphics.DrawLine($linePen, $x, 410, $x, 682)
  }
  foreach ($y in 478, 546, 614) {
    $graphics.DrawLine($linePen, 320, $y, 676, $y)
  }

  $tealCellBrush = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(115, 67, 186, 171))
  $orangeCellBrush = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(115, 214, 105, 61))
  $graphics.FillRectangle($tealCellBrush, 324, 414, 93, 60)
  $graphics.FillRectangle($orangeCellBrush, 543, 550, 129, 60)

  $orangeArrow = New-Object System.Drawing.Pen([System.Drawing.Color]::FromArgb(255, 208, 96, 49), 34)
  $orangeArrow.StartCap = [System.Drawing.Drawing2D.LineCap]::Round
  $orangeArrow.EndCap = [System.Drawing.Drawing2D.LineCap]::Round
  $orangePath = New-Object System.Drawing.Drawing2D.GraphicsPath
  $orangePath.AddBezier(
    [System.Drawing.PointF]::new(258, 720),
    [System.Drawing.PointF]::new(172, 556),
    [System.Drawing.PointF]::new(236, 378),
    [System.Drawing.PointF]::new(414, 246)
  )
  $graphics.DrawPath($orangeArrow, $orangePath)
  Draw-ArrowHead -Graphics $graphics -Color ([System.Drawing.Color]::FromArgb(255, 208, 96, 49)) -TipX 414 -TipY 246 -AngleDegrees -36.6 -Length 86 -Width 78

  $tealArrow = New-Object System.Drawing.Pen([System.Drawing.Color]::FromArgb(255, 47, 163, 151), 34)
  $tealArrow.StartCap = [System.Drawing.Drawing2D.LineCap]::Round
  $tealArrow.EndCap = [System.Drawing.Drawing2D.LineCap]::Round
  $tealPath = New-Object System.Drawing.Drawing2D.GraphicsPath
  $tealPath.AddBezier(
    [System.Drawing.PointF]::new(768, 310),
    [System.Drawing.PointF]::new(874, 460),
    [System.Drawing.PointF]::new(824, 684),
    [System.Drawing.PointF]::new(596, 784)
  )
  $graphics.DrawPath($tealArrow, $tealPath)
  Draw-ArrowHead -Graphics $graphics -Color ([System.Drawing.Color]::FromArgb(255, 47, 163, 151)) -TipX 596 -TipY 784 -AngleDegrees 156.3 -Length 86 -Width 78

  $sparkBrush = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(220, 255, 246, 234))
  $spark = New-Object System.Drawing.Drawing2D.GraphicsPath
  $spark.AddPolygon(@(
      [System.Drawing.PointF]::new(742, 210),
      [System.Drawing.PointF]::new(766, 260),
      [System.Drawing.PointF]::new(816, 284),
      [System.Drawing.PointF]::new(766, 308),
      [System.Drawing.PointF]::new(742, 358),
      [System.Drawing.PointF]::new(718, 308),
      [System.Drawing.PointF]::new(668, 284),
      [System.Drawing.PointF]::new(718, 260)
    ))
  $graphics.FillPath($sparkBrush, $spark)

  $bitmap.Save($iconPng, [System.Drawing.Imaging.ImageFormat]::Png)
  Save-PngAsIco -PngPath $iconPng -IcoPath $iconIco
} finally {
  $graphics.Dispose()
  $bitmap.Dispose()
}

try {
  $python = Get-Command python -ErrorAction Stop
  $script = @"
from PIL import Image
img = Image.open(r"$iconPng").convert("RGBA")
img.save(r"$iconIco", format="ICO", sizes=[(16,16),(24,24),(32,32),(40,40),(48,48),(64,64),(96,96),(128,128),(256,256)])
"@
  $script | & $python.Source -
} catch {
  Save-PngAsIco -PngPath $iconPng -IcoPath $iconIco
}

Write-Output $iconPng
Write-Output $iconIco
