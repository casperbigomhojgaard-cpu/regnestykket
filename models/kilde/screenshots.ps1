# Laver skærmbilleder af udvalgte ark i modellerne til produktsiderne.
# Hvert billede: et område fra Excel (vektorbillede, skaleret op) på et 2000x2000 lærred med en overskrift.
# Brug: screenshots.ps1 -Shots <json> -OutDir <mappe> [-Only <filnavn-prefiks>]
param(
  [string]$Shots = (Join-Path $PSScriptRoot 'screenshots.json'),
  [string]$OutDir = (Join-Path (Split-Path (Split-Path $PSScriptRoot)) 'billeder\skaermbilleder'),
  [string]$Only = ''
)
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Drawing
$models = Split-Path $PSScriptRoot
$tmp = Join-Path $env:TEMP 'regnestykket-shots'; New-Item -ItemType Directory -Force $tmp, $OutDir | Out-Null
$list = Get-Content $Shots -Raw -Encoding UTF8 | ConvertFrom-Json
if ($Only) { $list = $list | Where-Object { $_.out -like "$Only*" } }

$navy = [Drawing.ColorTranslator]::FromHtml('#1F3A5F')
$bg = [Drawing.ColorTranslator]::FromHtml('#E9EDF2')
$grey = [Drawing.ColorTranslator]::FromHtml('#5A6672')

function Save-Canvas($srcPng, $outPng, $title, $subtitle) {
  $src = [Drawing.Image]::FromFile($srcPng)
  $size = 2000; $bmp = New-Object Drawing.Bitmap $size, $size
  $g = [Drawing.Graphics]::FromImage($bmp)
  $g.SmoothingMode = 'AntiAlias'; $g.InterpolationMode = 'HighQualityBicubic'; $g.TextRenderingHint = 'AntiAliasGridFit'
  $g.Clear($bg)
  $g.FillRectangle((New-Object Drawing.SolidBrush $navy), 0, 0, $size, 16)
  $fTitle = New-Object Drawing.Font 'Segoe UI', 54, ([Drawing.FontStyle]::Bold), ([Drawing.GraphicsUnit]::Pixel)
  $fSub = New-Object Drawing.Font 'Segoe UI', 34, ([Drawing.FontStyle]::Regular), ([Drawing.GraphicsUnit]::Pixel)
  $g.DrawString($title, $fTitle, (New-Object Drawing.SolidBrush $navy), 90, 80)
  $g.DrawString($subtitle, $fSub, (New-Object Drawing.SolidBrush $grey), 92, 158)
  # Fit the sheet image into the area below the heading
  $boxX = 90; $boxY = 250; $boxW = $size - 180; $boxH = $size - $boxY - 90
  $scale = [Math]::Min($boxW / $src.Width, $boxH / $src.Height)
  $w = [int]($src.Width * $scale); $h = [int]($src.Height * $scale)
  $x = [int]($boxX + ($boxW - $w) / 2); $y = $boxY
  $g.FillRectangle((New-Object Drawing.SolidBrush ([Drawing.Color]::FromArgb(40, 31, 58, 95))), $x + 10, $y + 12, $w, $h)
  $g.FillRectangle([Drawing.Brushes]::White, $x, $y, $w, $h)
  $g.DrawImage($src, $x, $y, $w, $h)
  $g.DrawRectangle((New-Object Drawing.Pen ([Drawing.ColorTranslator]::FromHtml('#C9D2DC')), 2), $x, $y, $w, $h)
  $g.Dispose(); $src.Dispose()
  $bmp.Save($outPng, [Drawing.Imaging.ImageFormat]::Png); $bmp.Dispose()
}

function Invoke-Retry([scriptblock]$Action) {
  # The clipboard is sometimes busy; try again a few times.
  for ($i = 1; ; $i++) { try { & $Action; return } catch { if ($i -ge 6) { throw }; [Threading.Thread]::Sleep(500 * $i) } }
}

$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false; $xl.DisplayAlerts = $false
# Show numbers the Danish way (7.000 / 22,90 %). This is an Excel setting, so it is restored in finally.
$oldSys = $xl.UseSystemSeparators; $oldDec = $xl.DecimalSeparator; $oldTh = $xl.ThousandsSeparator
$xl.UseSystemSeparators = $false; $xl.DecimalSeparator = ','; $xl.ThousandsSeparator = '.'
try {
  foreach ($grp in ($list | Group-Object file)) {
    $wb = $xl.Workbooks.Open((Join-Path $models $grp.Name), 0, $true)
    foreach ($s in $grp.Group) {
      $ws = $wb.Worksheets.Item($s.sheet); $ws.Activate()
      $win = $wb.Windows.Item(1); $win.DisplayGridlines = $false; $win.Zoom = 100
      $rng = $ws.Range($s.range)
      # Extend the range to cover charts that start inside it
      foreach ($c in $ws.ChartObjects()) {
        if ($c.TopLeftCell.Row -le ($rng.Row + $rng.Rows.Count - 1) -and $c.TopLeftCell.Column -le ($rng.Column + $rng.Columns.Count + 5)) {
          $rng = $ws.Range($rng.Cells.Item(1, 1), $ws.Cells.Item(
            [Math]::Max($rng.Row + $rng.Rows.Count - 1, $c.BottomRightCell.Row),
            [Math]::Max($rng.Column + $rng.Columns.Count - 1, $c.BottomRightCell.Column)))
        }
      }
      # Danish month names in date formats (only in this unsaved copy)
      foreach ($cell in $rng.Cells) { $nf = [string]$cell.NumberFormat; if ($nf -match 'mmm' -and $nf -notmatch '\[\$-') { $cell.NumberFormat = '[$-406]' + $nf } }
      $k = 3   # upscale factor; the picture is vector, so text stays sharp
      $far = $ws.Cells.Item(1, $rng.Column + $rng.Columns.Count + 2)
      $n0 = $ws.Shapes.Count
      Invoke-Retry { [void]$rng.CopyPicture(1, -4147); [void]$ws.Paste($far) }   # xlScreen, xlPicture
      if ($ws.Shapes.Count -le $n0) { throw "Paste failed for $($s.out)" }
      $sh = $ws.Shapes.Item($ws.Shapes.Count)
      $sh.LockAspectRatio = -1; $sh.Width = $sh.Width * $k
      $co = $ws.ChartObjects().Add(0, 0, $sh.Width, $sh.Height)
      $co.Chart.ChartArea.Format.Line.Visible = 0
      Invoke-Retry { [void]$sh.CopyPicture(1, -4147); $co.Activate(); [void]$co.Chart.Paste() }
      $raw = Join-Path $tmp ($s.out + '.raw.png')
      [void]$co.Chart.Export($raw, 'PNG')
      $co.Delete(); $sh.Delete()
      Save-Canvas $raw (Join-Path $OutDir ($s.out + '.png')) $s.title $s.subtitle
      "ok  $($s.out)  ($($s.sheet)!$($rng.Address($false, $false)))"
    }
    $wb.Close($false)
  }
} finally {
  $xl.DecimalSeparator = $oldDec; $xl.ThousandsSeparator = $oldTh; $xl.UseSystemSeparators = $oldSys
  $xl.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
  # Release the remaining COM references so Excel actually closes
  Remove-Variable xl, wb, ws, win, rng, sh, co, c, cell -ErrorAction SilentlyContinue
  [GC]::Collect(); [GC]::WaitForPendingFinalizers()
}
