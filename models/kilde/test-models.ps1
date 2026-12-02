# Opens each model (without saving), switches inputs to other branches, recalculates and reports results and errors.
. "$PSScriptRoot\xlbuild.ps1"
$dir = Split-Path $PSScriptRoot
$xl = New-Object -ComObject Excel.Application; $xl.Visible = $false; $xl.DisplayAlerts = $false
function Open-M($name) { return $xl.Workbooks.Open((Join-Path $dir $name), 0, $false) }
function SetV($ws, $addr, $v) { if ($v -is [string]) { $ws.Range($addr).Value2 = $v } else { $ws.Range($addr).Formula = "$v" } }
function Report($wb, $label) { $xl.CalculateFull(); $e = Get-FormulaErrors $wb; "[$label] errors: $($e.Count) $(($e | Select-Object -First 3) -join '; ')" }
try {
  # Løn: timeløn with feriegodtgørelse, part time
  $wb = Open-M 'Loenomkostningsberegner_DK.xlsx'; $b = $wb.Worksheets.Item('Beregning')
  SetV $b 'B6' 'Timeløn'; SetV $b 'B11' 'Feriegodtgørelse 12,5 %'; SetV $b 'B9' 20
  Report $wb 'Løn timeløn 20 t'
  foreach ($r in 22,23,24,27,28,37,41) { "  {0,-38} {1}" -f $b.Range("A$r").Text, $b.Range("B$r").Text }
  $wb.Close($false)

  # Udlejning: lejer, sommerhus privat, loss-making whole home
  $wb = Open-M 'Udlejningsberegner_DK.xlsx'; $v = $wb.Worksheets.Item('Værelse'); $k = $wb.Worksheets.Item('Korttid'); $h = $wb.Worksheets.Item('Hel bolig')
  SetV $v 'B5' 'Lejer eller andelshaver'; SetV $v 'B7' 96000
  SetV $k 'B5' 'Sommerhus udlejet privat'; SetV $h 'B11' 8000
  Report $wb 'Udlejning lejer/sommerhus/underskud'
  "  Værelse fradrag {0} skat {1} / {2}, EVS {3}, bedst {4}" -f $v.Range('B25').Text, $v.Range('B27').Text, $v.Range('C27').Text, $v.Range('B29').Text, $v.Range('B33').Text
  "  Korttid fradrag {0} skat {1}" -f $k.Range('B11').Text, $k.Range('B14').Text
  "  Hel bolig overskud {0} AM {1} skat {2} pengestrøm {3}" -f $h.Range('B31').Text, $h.Range('B32').Text, $h.Range('B33').Text, $h.Range('B38').Text
  $wb.Close($false)

  # Barsel: transfer too many weeks, unpaid leave, low salary
  $wb = Open-M 'Barselsbudget_DK.xlsx'; $n = $wb.Worksheets.Item('Indstillinger'); $u = $wb.Worksheets.Item('Uger'); $bd = $wb.Worksheets.Item('Budget')
  SetV $n 'C15' 14; SetV $n 'B19' 48; SetV $n 'B10' 22000; SetV $n 'C19' 2; SetV $n 'C21' 6
  Report $wb 'Barsel overført 14, 48 uger, lav løn'
  foreach ($r in 25,26,27,28,32) { "  {0,-44} {1,10} {2,10}" -f $n.Range("A$r").Text, $n.Range("B$r").Text, $n.Range("C$r").Text }
  "  F1 status: " + (($u.Range('F7:F75').Value2 | Group-Object | % { "$($_.Name)=$($_.Count)" }) -join ' ')
  "  laveste saldo {0}, mangler {1}, pr. md. {2}" -f $bd.Range('B30').Text, $bd.Range('B31').Text, $bd.Range('B33').Text
  $wb.Close($false)

  # Gæld: budget below minimum, a growing debt, one debt only
  $wb = Open-M 'Gaeldsafvikling_DK.xlsx'; $g = $wb.Worksheets.Item('Gæld'); $res = $wb.Worksheets.Item('Resultat')
  SetV $g 'B6' 5000; SetV $g 'E12' 300
  Report $wb 'Gæld budget < minimum, kreditkort vokser'
  "  tjek: {0} | bem: {1}" -f $g.Range('B9').Text, $g.Range('I12').Text
  foreach ($r in 6..8) { "  {0,-30} {1,12} {2,10} {3,10}" -f $res.Range("A$r").Text, $res.Range("B$r").Text, $res.Range("C$r").Text, $res.Range("D$r").Text }
  SetV $g 'B6' 7000; SetV $g 'E12' 900
  foreach ($r in 13..16) { foreach ($c in 'B','C','D','E') { $g.Range("$c$r").ClearContents() | Out-Null } }
  Report $wb 'Gæld kun én gæld'
  foreach ($r in 6..8) { "  {0,-30} {1,12} {2,10} {3,10}" -f $res.Range("A$r").Text, $res.Range("B$r").Text, $res.Range("C$r").Text, $res.Range("D$r").Text }
  "  graf måneder: " + $res.Range('H6').Text
  $wb.Close($false)
} finally { $xl.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl) }
