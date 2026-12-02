param([string]$Json, [string]$OutDir)
Add-Type -AssemblyName System.Drawing
New-Item -ItemType Directory -Force $OutDir | Out-Null
$items = Get-Content $Json -Raw -Encoding UTF8 | ConvertFrom-Json

function C($hex) { [System.Drawing.ColorTranslator]::FromHtml($hex) }
function RR($g, $brush, $x, $y, $w, $h, $r) {
  $p = New-Object System.Drawing.Drawing2D.GraphicsPath
  $p.AddArc($x, $y, 2*$r, 2*$r, 180, 90); $p.AddArc($x+$w-2*$r, $y, 2*$r, 2*$r, 270, 90)
  $p.AddArc($x+$w-2*$r, $y+$h-2*$r, 2*$r, 2*$r, 0, 90); $p.AddArc($x, $y+$h-2*$r, 2*$r, 2*$r, 90, 90)
  $p.CloseFigure(); $g.FillPath($brush, $p); $p.Dispose()
}

$navy = C '#1F3A5F'; $navyDark = C '#172C48'; $yellow = C '#F4C542'; $inputY = C '#FFF2CC'
$blueText = C '#1F4E9A'; $grey = C '#5B6675'; $line = C '#E3E7ED'; $hdr = C '#F3F5F8'
$S = 2000
$fam = 'Segoe UI'

foreach ($it in $items) {
  $bmp = New-Object System.Drawing.Bitmap $S, $S
  $g = [System.Drawing.Graphics]::FromImage($bmp)
  $g.SmoothingMode = 'AntiAlias'; $g.TextRenderingHint = 'AntiAliasGridFit'; $g.InterpolationMode = 'HighQualityBicubic'
  $g.Clear($navy)

  # subtle bottom band
  $g.FillRectangle((New-Object System.Drawing.SolidBrush $navyDark), 0, 1780, $S, 220)

  # wordmark
  $fWord = New-Object System.Drawing.Font($fam, 44, [System.Drawing.FontStyle]::Bold, [System.Drawing.GraphicsUnit]::Pixel)
  $g.FillRectangle((New-Object System.Drawing.SolidBrush $yellow), 140, 150, 56, 56)
  $g.DrawString('REGNESTYKKET', $fWord, (New-Object System.Drawing.SolidBrush ([System.Drawing.Color]::White)), 222, 146)

  # spreadsheet card
  $cx = 140; $cy = 300; $cw = 1720; $ch = 760
  RR $g (New-Object System.Drawing.SolidBrush ([System.Drawing.Color]::FromArgb(60,0,0,0))) ($cx+12) ($cy+18) $cw $ch 28
  RR $g (New-Object System.Drawing.SolidBrush ([System.Drawing.Color]::White)) $cx $cy $cw $ch 28
  $hh = 110
  $g.SetClip((New-Object System.Drawing.Rectangle $cx, $cy, $cw, $hh))
  RR $g (New-Object System.Drawing.SolidBrush $hdr) $cx $cy $cw ($hh+40) 28
  $g.ResetClip()
  $fHdr = New-Object System.Drawing.Font($fam, 38, [System.Drawing.FontStyle]::Bold, [System.Drawing.GraphicsUnit]::Pixel)
  $fCell = New-Object System.Drawing.Font($fam, 42, [System.Drawing.FontStyle]::Regular, [System.Drawing.GraphicsUnit]::Pixel)
  $fCellB = New-Object System.Drawing.Font($fam, 44, [System.Drawing.FontStyle]::Bold, [System.Drawing.GraphicsUnit]::Pixel)
  $right = New-Object System.Drawing.StringFormat; $right.Alignment = 'Far'; $right.LineAlignment = 'Center'
  $left = New-Object System.Drawing.StringFormat; $left.LineAlignment = 'Center'
  $colX = @(780, 1130, 1480); $colW = 300
  $calcCol = if ($null -ne $it.calcCol) { [int]$it.calcCol } else { -1 }
  for ($k = 0; $k -lt 3; $k++) {
    $t = $it.cols[$k]
    if ($t) { $g.DrawString($t, $fHdr, (New-Object System.Drawing.SolidBrush $grey), (New-Object System.Drawing.RectangleF ($colX[$k]), $cy, $colW, $hh), $right) }
  }
  $rowH = 162
  $pen = New-Object System.Drawing.Pen($line, 3)
  for ($r = 0; $r -lt $it.rows.Count; $r++) {
    $row = $it.rows[$r]; $y = $cy + $hh + $r * $rowH
    $isRes = [int]$row[4] -eq 1
    if ($r -gt 0) { $g.DrawLine($pen, $cx + 40, $y, $cx + $cw - 40, $y) }
    if ($isRes) { $g.FillRectangle((New-Object System.Drawing.SolidBrush (C '#E8EEF6')), $cx + 3, $y + 3, $cw - 6, $rowH - 30) }
    $fl = if ($isRes) { $fCellB } else { $fCell }
    $g.DrawString([string]$row[0], $fl, (New-Object System.Drawing.SolidBrush $(if ($isRes) { $navy } else { C '#2B3440' })), (New-Object System.Drawing.RectangleF ($cx + 50), $y, 760, $rowH), $left)
    for ($k = 0; $k -lt 3; $k++) {
      $v = [string]$row[$k + 1]
      if (-not $v) { continue }
      $rect = New-Object System.Drawing.RectangleF ($colX[$k] - 10), ($y + 26), ($colW + 30), ($rowH - 52)
      $isCalc = ([int]$row[4] -eq 2) -or ($k -eq $calcCol)
      if ($isCalc -and -not $isRes) {
        $g.DrawString($v, $fCell, (New-Object System.Drawing.SolidBrush (C '#2B3440')), (New-Object System.Drawing.RectangleF $rect.X, $rect.Y, ($rect.Width - 22), $rect.Height), $right)
      } elseif (-not $isRes) {
        RR $g (New-Object System.Drawing.SolidBrush $inputY) $rect.X $rect.Y $rect.Width $rect.Height 10
        $g.DrawString($v, $fCell, (New-Object System.Drawing.SolidBrush $blueText), (New-Object System.Drawing.RectangleF $rect.X, $rect.Y, ($rect.Width - 22), $rect.Height), $right)
      } else {
        $g.DrawString($v, $fCellB, (New-Object System.Drawing.SolidBrush $navy), (New-Object System.Drawing.RectangleF $rect.X, $rect.Y, ($rect.Width - 22), $rect.Height), $right)
      }
    }
  }

  # title (auto-fit to two lines)
  $size = 150
  do {
    $fTitle = New-Object System.Drawing.Font($fam, $size, [System.Drawing.FontStyle]::Bold, [System.Drawing.GraphicsUnit]::Pixel)
    $m = $g.MeasureString($it.title, $fTitle, 1720)
    $size -= 6
  } while ($m.Height -gt 360 -and $size -gt 70)
  $g.DrawString($it.title, $fTitle, (New-Object System.Drawing.SolidBrush ([System.Drawing.Color]::White)), (New-Object System.Drawing.RectangleF 140, 1130, 1720, 380))

  # segment pill + footer line
  $fSeg = New-Object System.Drawing.Font($fam, 46, [System.Drawing.FontStyle]::Bold, [System.Drawing.GraphicsUnit]::Pixel)
  $sw = $g.MeasureString($it.seg, $fSeg).Width + 70
  $py = [int](1130 + $m.Height + 50)
  RR $g (New-Object System.Drawing.SolidBrush $yellow) 140 $py $sw 92 46
  $g.DrawString($it.seg, $fSeg, (New-Object System.Drawing.SolidBrush $navy), (New-Object System.Drawing.RectangleF 140, $py, $sw, 92), (New-Object System.Drawing.StringFormat -Property @{Alignment='Center'; LineAlignment='Center'}))
  $fFoot = New-Object System.Drawing.Font($fam, 46, [System.Drawing.FontStyle]::Regular, [System.Drawing.GraphicsUnit]::Pixel)
  $word = if ($it.file -like 'kollektion-*') { 'Excel-modeller ' } else { 'Excel-model ' }
  $g.DrawString(($word + [char]0x00B7 + ' bygget til danske regler'), $fFoot, (New-Object System.Drawing.SolidBrush (C '#C9D3E0')), (New-Object System.Drawing.RectangleF 140, 1780, 1720, 220), $left)

  $out = Join-Path $OutDir ($it.file + '.png')
  $bmp.Save($out, [System.Drawing.Imaging.ImageFormat]::Png)
  $g.Dispose(); $bmp.Dispose()
  Write-Output "saved $out"
}
