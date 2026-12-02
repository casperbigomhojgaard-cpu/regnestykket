param([string]$Out = (Join-Path (Split-Path $PSScriptRoot) 'Barselsbudget_DK.xlsx'))
# Builds Barselsbudget_DK.xlsx: household income week by week and month by month around a birth.
. "$PSScriptRoot\xlbuild.ps1"

$W0 = -8; $W1 = 60                  # week range relative to birth
$FIRST = 7; $LAST = $FIRST + ($W1 - $W0)
$MONTHS = 15

$ctx = New-Workbook
$wb = $ctx.Book
try {
  Write-Guide $wb.Worksheets.Item('Vejledning') 'Barselsbudget' 'Se husstandens indkomst måned for måned under barslen, og hvor meget I skal have sparet op.' @(
    @{ Title = 'Sådan bruger du modellen'; Rows = @(
      ,@('1.', 'Arket Indstillinger: indtast termin og for hver forælder løn, timer, trækprocent og fradrag fra skattekortet, og hvor mange uger arbejdsgiveren betaler fuld løn.')
      ,@('2.', 'Planlæg orloven: hver forælder kan have to perioder. Uge 0 er ugen, hvor barnet kommer; uge -4 er fire uger før.')
      ,@('3.', 'Arket Budget: indtast husstandens faste udgifter, udgifter til barnet og jeres opsparing. Aflæs indkomst og saldo måned for måned.')
      ,@('4.', 'Arket Uger viser beregningen uge for uge: om hver forælder arbejder, har løn, får barselsdagpenge eller er på ulønnet orlov.')
      ,@('5.', 'Tallene i de gule felter er eksempler. Overskriv dem med jeres egne.')
    )}
    @{ Title = 'Farvekoder'; Rows = (Get-ColourRows) }
    @{ Title = 'Sådan regner modellen'; Rows = @(
      ,@('Orlov', 'Den fødende forælder har ret til barselsdagpenge i 4 uger før fødslen og 24 uger efter. Den anden forælder har 24 uger. Hver forælder har 11 øremærkede uger og kan overføre op til 13 uger til den anden.')
      ,@('Løn og dagpenge', 'De første uger af orloven er med fuld løn, hvis arbejdsgiveren betaler det. Ugerne med løn tæller med i retten til dagpenge. Derefter kommer barselsdagpenge, og når retten er brugt, er orloven ulønnet.')
      ,@('Barselsdagpenge', 'Timelønnen (månedsløn minus 8 % AM-bidrag, omregnet til timer) op til maksimum pr. time, gange timer pr. uge (højst 37). Dagpenge er skattepligtige, men der betales ikke AM-bidrag.')
      ,@('Skat', 'Løn: 8 % AM-bidrag, derefter trækprocent af beløbet over fradraget. Dagpenge: trækprocent af beløbet over fradraget. Fradraget fordeles jævnt pr. uge. Det er et skøn – den endelige skat afhænger af hele årets indkomst.')
      ,@('Børneydelse', 'Børne- og ungeydelsen for et barn på 0–2 år fordeles jævnt pr. uge fra fødslen. Den udbetales kvartalsvis og nedsættes ved høj indkomst.')
      ,@('Måneder', 'Ugerne lægges sammen til måneder efter ugens startdato og omregnes til et gennemsnitligt månedsbeløb (52/12 uger pr. måned).')
      ,@('Ikke med', 'Pension under orlov, ATP af dagpenge, ferie optjent under orlov og selvstændiges særlige regler er ikke med. Tjek jeres overenskomst eller kontrakt for løn under barsel.')
    )}
    @{ Title = 'Kilder og forbehold'; Rows = @(
      ,@('Kilder', 'Barselsdagpenge 2027: Beskæftigelsesministeriets vejledning om satser (VEJ nr. 10335 af 25.11.2026) og borger.dk. Orlovsregler: borger.dk (orlovsmodellen fra 2022). Børne- og ungeydelse: borger.dk og lovguiden.dk. Tjekket 2. december 2026.')
      ,@('Satser', 'Arket Satser indeholder 2027-satserne. Børneydelsen for 2027 er fra en sekundær kilde. Tjek satserne på borger.dk hver januar.')
      ,@('Forbehold', 'Modellen er et budgetværktøj og udgør ikke juridisk eller skattemæssig rådgivning. Jeres ret til barselsdagpenge og løn afhænger af beskæftigelseskrav, overenskomst og ansættelseskontrakt.')
    )}
  )

  # ---------- Satser ----------
  $s = Add-Sheet $wb 'Satser'
  Set-Title $s 'Satser' 'Tjek satserne på borger.dk hver januar.'
  $h = @('Sats','Værdi','Enhed','Gælder for','Kilde / bemærkning'); for ($i = 0; $i -lt 5; $i++) { $s.Cells.Item(4, $i + 1).Value2 = $h[$i] }; Set-Header $s.Range('A4:E4')
  $rates = @(
    @('Barselsdagpenge, maksimum pr. uge', 5195, 'kr.', '2027', 'VEJ nr. 10335 af 25.11.2026. Gælder fra 4. januar 2027 (2026: 5.085 kr.)'),
    @('Barselsdagpenge, maksimum pr. time', 140.41, 'kr.', '2027', 'borger.dk (2026: 137,43 kr.)'),
    @('AM-bidrag', 0.08, '%', 'Fast', 'Trækkes af løn, ikke af dagpenge'),
    @('Børne- og ungeydelse, 0–2 år, pr. kvartal', 5478, 'kr.', '2027', 'Lovguiden.dk: 21.912 kr. pr. år (2026: 5.370 kr. pr. kvartal). Tjek borger.dk'),
    @('Dagpengeuger, fødende forælder', 28, 'uger', 'Fast', '4 uger før fødslen + 24 uger efter'),
    @('Dagpengeuger, anden forælder', 24, 'uger', 'Fast', 'Heraf 2 uger inden for de første 2 uger efter fødslen'),
    @('Øremærkede uger pr. forælder', 11, 'uger', 'Fast', 'Kan ikke overføres. Bruges de ikke, bortfalder de'),
    @('Højst overførte uger pr. forælder', 13, 'uger', 'Fast', 'For lønmodtagere')
  )
  for ($i = 0; $i -lt $rates.Count; $i++) {
    $r = 5 + $i; $x = $rates[$i]
    $s.Range("A$r").Value2 = $x[0]; $s.Range("B$r").Formula = "$($x[1])"; $s.Range("C$r").Value2 = $x[2]; $s.Range("D$r").Value2 = $x[3]; $s.Range("E$r").Value2 = $x[4]
    $s.Range("B$r").NumberFormat = if ($x[2] -eq '%') { '0.0%' } elseif ($x[2] -eq 'uger') { '0' } else { $NF_KR2 }
  }
  Set-Input $s.Range("B5:B12"); Set-Note $s.Range("E5:E12")
  $w = @(44, 12, 8, 11, 80); for ($i = 0; $i -lt 5; $i++) { $s.Columns.Item($i + 1).ColumnWidth = $w[$i] }

  # ---------- Indstillinger ----------
  $n = Add-Sheet $wb 'Indstillinger'
  $n.Move($wb.Worksheets.Item('Vejledning').Next) | Out-Null; $n = $wb.Worksheets.Item('Indstillinger')
  Set-Title $n 'Indstillinger' 'Udfyld de gule felter.'
  Set-Section $n.Range('A4:D4') 'Barnet'
  Set-Row $n 5 'Termin (forventet fødsel)' ((Get-Date '2027-05-03').ToOADate()) $NF_DATE 'Uge 0 starter denne dag' -IsInput -noteCol 'D'
  Set-Section $n.Range('A7:D7') 'Forældrene'
  $n.Range('B8').Value2 = 'Forælder 1 (fødende)'; $n.Range('C8').Value2 = 'Forælder 2'; Set-Header $n.Range('A8:D8'); $n.Range('D8').Value2 = 'Bemærkning'
  $rowsP = @(
    @(9, 'Navn', 'Mor', 'Far', '', ''),
    @(10, 'Månedsløn før skat (kr.)', 36000, 42000, $NF_KR, 'Bruttoløn, inden pension trækkes'),
    @(11, 'Timer pr. uge', 37, 37, '0.0', 'Barselsdagpenge regnes af højst 37 timer'),
    @(12, 'Trækprocent', 0.37, 0.38, $NF_PCT, 'Fra forskudsopgørelsen eller lønsedlen'),
    @(13, 'Fradrag pr. måned (kr.)', 4700, 4700, $NF_KR, 'Fra forskudsopgørelsen eller lønsedlen'),
    @(14, 'Uger med fuld løn fra arbejdsgiveren', 18, 2, '0', 'Se kontrakt eller overenskomst. 0, hvis du kun får dagpenge'),
    @(15, 'Uger overført til den anden forælder', 0, 8, '0', 'Højst 13 uger')
  )
  foreach ($x in $rowsP) {
    $r = $x[0]; $n.Range("A$r").Value2 = $x[1]
    foreach ($c in @(@('B', $x[2]), @('C', $x[3]))) { if ($c[1] -is [string]) { $n.Range("$($c[0])$r").Value2 = $c[1] } else { $n.Range("$($c[0])$r").Formula = "$($c[1])" } }
    if ($x[4]) { $n.Range("B${r}:C$r").NumberFormat = $x[4] }
    $n.Range("D$r").Value2 = $x[5]
  }
  Set-Input $n.Range('B9:C15')
  Set-Section $n.Range('A17:D17') 'Orlov (uge 0 = ugen, hvor barnet kommer)'
  $rowsO = @(
    @(18, 'Periode 1: første uge', -4, 0, 'Fødende forælder: typisk uge -4'),
    @(19, 'Periode 1: antal uger', 36, 2, 'Anden forælder: 2 uger lige efter fødslen'),
    @(20, 'Periode 2: første uge', 0, 34, 'Fx når den anden forælder overtager'),
    @(21, 'Periode 2: antal uger', 0, 14, '0, hvis der kun er én periode')
  )
  foreach ($x in $rowsO) { $r = $x[0]; $n.Range("A$r").Value2 = $x[1]; $n.Range("B$r").Formula = "$($x[2])"; $n.Range("C$r").Formula = "$($x[3])"; $n.Range("D$r").Value2 = $x[4]; $n.Range("B${r}:C$r").NumberFormat = '0' }
  Set-Input $n.Range('B18:C21')
  Set-Section $n.Range('A23:D23') 'Beregnet'
  $calc = @(
    @(24, 'Uger med barselsdagpenge (ret før overførsel)', '=Satser!$B$9', '=Satser!$B$10', '0', ''),
    @(25, 'Uger med ret efter overførsel', '=B24-B15+C15', '=C24-C15+B15', '0', 'Ugerne med løn tæller med'),
    @(26, 'Uger orlov i alt', '=B19+B21', '=C19+C21', '0', ''),
    @(27, 'Heraf ulønnede uger', '=MAX(0,B26-B25)', '=MAX(0,C26-C25)', '0', 'Orlov ud over retten til dagpenge'),
    @(28, 'Barselsdagpenge pr. uge (kr.)', '=IF(B11=0,0,MIN(Satser!$B$6,B10*(1-Satser!$B$7)*12/52/B11)*MIN(B11,37))', '=IF(C11=0,0,MIN(Satser!$B$6,C10*(1-Satser!$B$7)*12/52/C11)*MIN(C11,37))', $NF_KR, 'Før skat'),
    @(29, 'Løn pr. uge (kr.)', '=B10*12/52', '=C10*12/52', $NF_KR, 'Før skat'),
    @(30, 'Netto pr. uge, normalt (kr.)', '=B29*(1-Satser!$B$7)-MAX(0,B29*(1-Satser!$B$7)-B13*12/52)*B12', '=C29*(1-Satser!$B$7)-MAX(0,C29*(1-Satser!$B$7)-C13*12/52)*C12', $NF_KR, 'Efter AM-bidrag og skat'),
    @(31, 'Netto pr. uge på barselsdagpenge (kr.)', '=B28-MAX(0,B28-B13*12/52)*B12', '=C28-MAX(0,C28-C13*12/52)*C12', $NF_KR, 'Efter skat'),
    @(32, 'Tjek', '=IF(B15>Satser!$B$12,"Højst "&Satser!$B$12&" uger kan overføres",IF(B26-MAX(0,-B18)*(B18<0)<Satser!$B$11,"Færre end 11 uger efter fødslen – øremærkede uger kan gå tabt","OK"))', '=IF(C15>Satser!$B$12,"Højst "&Satser!$B$12&" uger kan overføres",IF(C26<Satser!$B$11,"Færre end 11 uger – øremærkede uger kan gå tabt","OK"))', '', '')
  )
  foreach ($x in $calc) { $r = $x[0]; $n.Range("A$r").Value2 = $x[1]; $n.Range("B$r").Formula = $x[2]; $n.Range("C$r").Formula = $x[3]; if ($x[4]) { $n.Range("B${r}:C$r").NumberFormat = $x[4] }; $n.Range("D$r").Value2 = $x[5] }
  Set-Note $n.Range('D9:D32')
  $n.Range('B9:C32').HorizontalAlignment = -4152
  $n.Columns.Item(1).ColumnWidth = 44; $n.Columns.Item(2).ColumnWidth = 20; $n.Columns.Item(3).ColumnWidth = 20; $n.Columns.Item(4).ColumnWidth = 60
  Add-NumberValidation $n.Range('B15:C15') 0 13 'Højst 13 uger kan overføres.'
  Add-NumberValidation $n.Range('B18:C18,B20:C20') -4 60 'Indtast en uge mellem -4 og 60.'
  Add-NumberValidation $n.Range('B19:C19,B21:C21') 0 60 'Indtast antal uger (0–60).'

  # ---------- Uger ----------
  $u = Add-Sheet $wb 'Uger'
  Set-Title $u 'Uger' 'Beregning uge for uge. Beløb efter skat, medmindre andet er angivet.'
  $heads = @('Uge','Uge starter','Måned','F1: orlov','F1: orlovsuge nr.','F1: status','F1: før skat','F1: netto','F2: orlov','F2: orlovsuge nr.','F2: status','F2: før skat','F2: netto','Børneydelse','Netto i alt med barsel','Netto i alt normalt')
  for ($i = 0; $i -lt $heads.Count; $i++) { $u.Cells.Item(6, $i + 1).Value2 = $heads[$i] }
  Set-Header $u.Range('A6:P6'); $u.Rows.Item(6).RowHeight = 27
  $u.Range("A$FIRST").Formula = "$W0"; $u.Range("A$($FIRST + 1):A$LAST").Formula = "=A$FIRST+1"
  $u.Range("B${FIRST}:B$LAST").Formula = '=Indstillinger!$B$5+7*A' + $FIRST
  $u.Range("C${FIRST}:C$LAST").Formula = "=DATE(YEAR(B$FIRST),MONTH(B$FIRST),1)"
  foreach ($p in @(@{ C = 'B'; On = 'D' }, @{ C = 'C'; On = 'I' })) {
    $pc = $p.C; $on = $p.On
    $idx = [char]([int][char]$on + 1); $st = [char]([int][char]$on + 2); $gr = [char]([int][char]$on + 3); $nt = [char]([int][char]$on + 4)
    $u.Range("${on}${FIRST}:${on}$LAST").Formula = "=OR(AND(`$A$FIRST>=Indstillinger!`$${pc}`$18,`$A$FIRST<Indstillinger!`$${pc}`$18+Indstillinger!`$${pc}`$19),AND(Indstillinger!`$${pc}`$21>0,`$A$FIRST>=Indstillinger!`$${pc}`$20,`$A$FIRST<Indstillinger!`$${pc}`$20+Indstillinger!`$${pc}`$21))"
    $u.Range("${idx}${FIRST}:${idx}$LAST").Formula = "=IF(${on}$FIRST,COUNTIF(`$${on}`$${FIRST}:${on}$FIRST,TRUE),`"`")"
    $u.Range("${st}${FIRST}:${st}$LAST").Formula = "=IF(NOT(${on}$FIRST),`"Arbejde`",IF(${idx}$FIRST<=Indstillinger!`$${pc}`$14,`"Løn`",IF(${idx}$FIRST<=Indstillinger!`$${pc}`$25,`"Dagpenge`",`"Ulønnet`")))"
    $u.Range("${gr}${FIRST}:${gr}$LAST").Formula = "=IF(OR(${st}$FIRST=`"Arbejde`",${st}$FIRST=`"Løn`"),Indstillinger!`$${pc}`$29,IF(${st}$FIRST=`"Dagpenge`",Indstillinger!`$${pc}`$28,0))"
    $u.Range("${nt}${FIRST}:${nt}$LAST").Formula = "=IF(OR(${st}$FIRST=`"Arbejde`",${st}$FIRST=`"Løn`"),Indstillinger!`$${pc}`$30,IF(${st}$FIRST=`"Dagpenge`",Indstillinger!`$${pc}`$31,0))"
  }
  $u.Range("N${FIRST}:N$LAST").Formula = "=IF(A$FIRST>=0,Satser!`$B`$8*4/52,0)"
  $u.Range("O${FIRST}:O$LAST").Formula = "=H$FIRST+M$FIRST"
  $u.Range("P${FIRST}:P$LAST").Formula = "=Indstillinger!`$B`$30+Indstillinger!`$C`$30"
  $u.Range("B${FIRST}:B$LAST").NumberFormat = $NF_DATE; $u.Range("C${FIRST}:C$LAST").NumberFormat = $NF_MONTH
  $u.Range("G${FIRST}:H$LAST,L${FIRST}:P$LAST").NumberFormat = $NF_KR
  $u.Range("D${FIRST}:E$LAST,I${FIRST}:J$LAST").HorizontalAlignment = -4108
  $u.Columns.Item(1).ColumnWidth = 6; for ($c = 2; $c -le 16; $c++) { $u.Columns.Item($c).ColumnWidth = 11 }
  $fc = $u.Range("F${FIRST}:F$LAST,K${FIRST}:K$LAST").FormatConditions
  $c1 = $fc.Add(1, 3, '="Ulønnet"'); $c1.Font.Color = (RGB 'C00000')
  $c2 = $fc.Add(1, 3, '="Dagpenge"'); $c2.Interior.Color = (RGB 'FFF2CC')
  $c3 = $fc.Add(1, 3, '="Løn"'); $c3.Interior.Color = (RGB 'DDEBF7')

  # ---------- Budget ----------
  $bd = Add-Sheet $wb 'Budget'
  $bd.Move($wb.Worksheets.Item('Indstillinger').Next) | Out-Null; $bd = $wb.Worksheets.Item('Budget')
  Set-Title $bd 'Budget' 'Husstandens økonomi måned for måned fra måneden før fødslen.'
  Set-Section $bd.Range('A4:I4') 'Udgifter og opsparing'
  Set-Row $bd 5 'Faste udgifter pr. måned for husstanden (kr.)' 39000 $NF_KR 'Bolig, transport, mad, forsikringer, abonnementer osv.' -IsInput
  Set-Row $bd 6 'Ekstra udgifter til barnet pr. måned (kr.)' 2500 $NF_KR 'Fra fødselsmåneden: bleer, tøj, udstyr' -IsInput
  Set-Row $bd 7 'Opsparing ved start (kr.)' 40000 $NF_KR 'Det, I har til rådighed i den første måned i tabellen' -IsInput
  $hh = @('Måned','Netto normalt','Netto med barsel','Børneydelse','Udgifter','Overskud / underskud','Saldo ultimo','Mindre end normalt')
  for ($i = 0; $i -lt $hh.Count; $i++) { $bd.Cells.Item(10, $i + 1).Value2 = $hh[$i] }
  Set-Header $bd.Range('A10:H10'); $bd.Rows.Item(10).RowHeight = 27
  $m1 = 11; $m2 = $m1 + $MONTHS - 1
  $bd.Range("A$m1").Formula = '=DATE(YEAR(Indstillinger!$B$5),MONTH(Indstillinger!$B$5)-1,1)'
  $bd.Range("A$($m1 + 1):A$m2").Formula = "=EDATE(A$m1,1)"
  $k = 52 / 12
  $bd.Range("B${m1}:B$m2").Formula = "=IFERROR(AVERAGEIFS(Uger!`$P`$${FIRST}:`$P`$${LAST},Uger!`$C`$${FIRST}:`$C`$${LAST},A$m1)*52/12,0)"
  $bd.Range("C${m1}:C$m2").Formula = "=IFERROR(AVERAGEIFS(Uger!`$O`$${FIRST}:`$O`$${LAST},Uger!`$C`$${FIRST}:`$C`$${LAST},A$m1)*52/12,0)"
  $bd.Range("D${m1}:D$m2").Formula = "=IFERROR(AVERAGEIFS(Uger!`$N`$${FIRST}:`$N`$${LAST},Uger!`$C`$${FIRST}:`$C`$${LAST},A$m1)*52/12,0)"
  $bd.Range("E${m1}:E$m2").Formula = "=`$B`$5+IF(A$m1>=DATE(YEAR(Indstillinger!`$B`$5),MONTH(Indstillinger!`$B`$5),1),`$B`$6,0)"
  $bd.Range("F${m1}:F$m2").Formula = "=C$m1+D$m1-E$m1"
  $bd.Range("G$m1").Formula = "=`$B`$7+F$m1"; $bd.Range("G$($m1 + 1):G$m2").Formula = "=G$m1+F$($m1 + 1)"
  $bd.Range("H${m1}:H$m2").Formula = "=B$m1-C$m1"
  $bd.Range("A${m1}:A$m2").HorizontalAlignment = -4131; $bd.Range("A${m1}:A$m2").NumberFormat = $NF_MONTH; $bd.Range("B${m1}:H$($m2 + 1)").NumberFormat = $NF_KR
  $bd.Range("A$($m2 + 1)").Value2 = 'I alt'; foreach ($c in 'B','C','D','E','F','H') { $bd.Range("$c$($m2 + 1)").Formula = "=SUM($c${m1}:$c$m2)" }
  $bd.Range("A$($m2 + 1):H$($m2 + 1)").Font.Bold = $true; $bd.Range("A$($m2 + 1):H$($m2 + 1)").Borders.Item(8).LineStyle = 1
  $fc = $bd.Range("F${m1}:G$m2").FormatConditions; $c1 = $fc.Add(1, 6, '=0'); $c1.Font.Color = (RGB 'C00000')

  $r0 = $m2 + 3
  Set-Section $bd.Range("A${r0}:I$r0") 'Resultat'
  Set-Row $bd ($r0 + 1) 'Indkomst efter skat, I går glip af i perioden' "=H$($m2 + 1)" $NF_KR 'Netto normalt minus netto med barsel (uden børneydelse)'
  Set-Row $bd ($r0 + 2) 'Laveste saldo i perioden' "=MIN(G${m1}:G$m2)" $NF_KR 'Er den negativ, rækker opsparingen ikke'
  Set-Row $bd ($r0 + 3) 'Ekstra opsparing, der mangler' "=MAX(0,-B$($r0 + 2))" $NF_KR 'Det beløb, I skal spare op ud over opsparingen ved start'
  Set-Row $bd ($r0 + 4) 'Måneder til at spare op før perioden' 6 '0' '' -IsInput
  Set-Row $bd ($r0 + 5) 'Opsparing pr. måned frem til da' "=IF(B$($r0 + 4)<=0,B$($r0 + 3),B$($r0 + 3)/B$($r0 + 4))" $NF_KR ''
  Set-Result $bd.Range("B$($r0 + 1):B$($r0 + 3)"); Set-Result $bd.Range("B$($r0 + 5)")
  $bd.Columns.Item(1).ColumnWidth = 44; for ($c = 2; $c -le 8; $c++) { $bd.Columns.Item($c).ColumnWidth = 14 }; $bd.Columns.Item(3).ColumnWidth = 16
  $bd.Range('C5:C7').WrapText = $false

  # chart: normal vs leave income per month
  $top = $bd.Range("A$($r0 + 7)").Top
  $co = $bd.ChartObjects().Add($bd.Range('A1').Left, $top, 760, 280)
  $ch = $co.Chart; $ch.ChartType = 51
  while ($ch.SeriesCollection().Count -gt 0) { $ch.SeriesCollection(1).Delete() }
  $s1 = $ch.SeriesCollection().NewSeries(); $s1.Name = 'Netto normalt'; $s1.Values = $bd.Range("B${m1}:B$m2"); $s1.XValues = $bd.Range("A${m1}:A$m2"); $s1.Format.Fill.ForeColor.RGB = (RGB '9AA5B1')
  # helper column I: barsel + børneydelse for the chart
  $bd.Range("I10").Value2 = 'Netto med barsel + børneydelse'; Set-Header $bd.Range('I10'); $bd.Columns.Item(9).ColumnWidth = 16
  $bd.Range("I${m1}:I$m2").Formula = "=C$m1+D$m1"; $bd.Range("I${m1}:I$m2").NumberFormat = $NF_KR
  $s2 = $ch.SeriesCollection().NewSeries(); $s2.Name = 'Netto med barsel + børneydelse'; $s2.Values = $bd.Range("I${m1}:I$m2"); $s2.XValues = $bd.Range("A${m1}:A$m2"); $s2.Format.Fill.ForeColor.RGB = (RGB '1F3A5F')
  $ch.HasLegend = $true; $ch.Legend.Position = -4107; $ch.Axes(2).TickLabels.NumberFormat = '#,##0'
  $ch.Axes(1).TickLabels.NumberFormat = 'mmm yy'; $ch.Axes(1).CategoryType = 2

  Finish-Workbook $ctx $Out
  $errs = Get-FormulaErrors $wb; "errors: $($errs.Count)"; $errs | Select-Object -First 10
  foreach ($r in 24..32) { "{0,-46} {1,14} {2,14}" -f $n.Range("A$r").Text, $n.Range("B$r").Text, $n.Range("C$r").Text }
  foreach ($r in $m1..($m2 + 1)) { "{0,-10} {1,9} {2,9} {3,7} {4,8} {5,9} {6,9} {7,8}" -f $bd.Range("A$r").Text, $bd.Range("B$r").Text, $bd.Range("C$r").Text, $bd.Range("D$r").Text, $bd.Range("E$r").Text, $bd.Range("F$r").Text, $bd.Range("G$r").Text, $bd.Range("H$r").Text }
  foreach ($r in ($r0 + 1)..($r0 + 5)) { "{0,-46} {1}" -f $bd.Range("A$r").Text, $bd.Range("B$r").Text }
  "status counts F1: " + (($u.Range("F${FIRST}:F$LAST").Value2 | Group-Object | % { "$($_.Name)=$($_.Count)" }) -join ' ') + " | F2: " + (($u.Range("K${FIRST}:K$LAST").Value2 | Group-Object | % { "$($_.Name)=$($_.Count)" }) -join ' ')
  "saved $Out"
} finally { Close-Workbook $ctx }
