param([string]$Json, [string]$OutDir)
# Blog article covers, 1600x900, same brand look as covers.ps1.
Add-Type -AssemblyName System.Drawing
New-Item -ItemType Directory -Force $OutDir | Out-Null
$items = Get-Content $Json -Raw -Encoding UTF8 | ConvertFrom-Json

function C($hex) { [System.Drawing.ColorTranslator]::FromHtml($hex) }
function B($c) { New-Object System.Drawing.SolidBrush $c }
function F($size, $bold) {
  $st = if ($bold) { [System.Drawing.FontStyle]::Bold } else { [System.Drawing.FontStyle]::Regular }
  New-Object System.Drawing.Font('Segoe UI', $size, $st, [System.Drawing.GraphicsUnit]::Pixel)
}
function RR($g, $brush, $x, $y, $w, $h, $r) {
  $p = New-Object System.Drawing.Drawing2D.GraphicsPath
  $p.AddArc($x, $y, 2*$r, 2*$r, 180, 90); $p.AddArc($x+$w-2*$r, $y, 2*$r, 2*$r, 270, 90)
  $p.AddArc($x+$w-2*$r, $y+$h-2*$r, 2*$r, 2*$r, 0, 90); $p.AddArc($x, $y+$h-2*$r, 2*$r, 2*$r, 90, 90)
  $p.CloseFigure(); $g.FillPath($brush, $p); $p.Dispose()
}

$navy = C '#1F3A5F'; $navyDark = C '#172C48'; $yellow = C '#F4C542'; $grey = C '#5B6675'
$white = [System.Drawing.Color]::White
$W = 1600; $H = 900

foreach ($it in $items) {
  $bmp = New-Object System.Drawing.Bitmap $W, $H
  $g = [System.Drawing.Graphics]::FromImage($bmp)
  $g.SmoothingMode = 'AntiAlias'; $g.TextRenderingHint = 'AntiAliasGridFit'
  $g.Clear($navy)
  $g.FillRectangle((B $navyDark), 0, 780, $W, 120)

  # wordmark
  $g.FillRectangle((B $yellow), 110, 96, 40, 40)
  $g.DrawString('REGNESTYKKET', (F 32 $true), (B $white), 166, 92)

  # kicker
  $g.DrawString('GUIDE', (F 30 $true), (B $yellow), 106, 220)

  # title, auto-fit to max 3 lines in 800 px
  $tw = 800; $size = 84
  do {
    $fT = F $size $true
    $m = $g.MeasureString([string]$it.title, $fT, $tw)
    $lines = [math]::Round($m.Height / ($fT.GetHeight($g)))
    if ($lines -le 3) { break }
    $size -= 4
  } while ($size -gt 40)
  $g.DrawString([string]$it.title, $fT, (B $white), (New-Object System.Drawing.RectangleF 104, 270, $tw, 480))

  # figure card
  $cx = 1010; $cy = 250; $cw = 480; $ch = 400
  RR $g (B ([System.Drawing.Color]::FromArgb(60,0,0,0))) ($cx+10) ($cy+14) $cw $ch 24
  RR $g (B $white) $cx $cy $cw $ch 24
  $center = New-Object System.Drawing.StringFormat; $center.Alignment = 'Center'; $center.LineAlignment = 'Center'
  $fs = 96
  do { $fF = F $fs $true; $fw = $g.MeasureString([string]$it.figure, $fF).Width; if ($fw -le $cw - 60) { break }; $fs -= 4 } while ($fs -gt 40)
  $g.DrawString([string]$it.figure, $fF, (B $navy), (New-Object System.Drawing.RectangleF $cx, ($cy + 50), $cw, 150), $center)
  $g.FillRectangle((B $yellow), ($cx + $cw/2 - 60), ($cy + 215), 120, 10)
  $top = New-Object System.Drawing.StringFormat; $top.Alignment = 'Center'
  $g.DrawString([string]$it.caption, (F 32 $false), (B $grey), (New-Object System.Drawing.RectangleF ($cx + 40), ($cy + 250), ($cw - 80), 140), $top)

  # footer
  $g.DrawString('regnestykket.dk', (F 30 $false), (B (C '#C9D3E0')), 110, 818)

  $out = Join-Path $OutDir $it.file
  $bmp.Save($out, [System.Drawing.Imaging.ImageFormat]::Png)
  $g.Dispose(); $bmp.Dispose()
  Write-Output $out
}
