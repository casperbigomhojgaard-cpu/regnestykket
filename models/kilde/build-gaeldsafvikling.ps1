param([string]$Out = (Join-Path (Split-Path $PSScriptRoot) 'Gaeldsafvikling_DK.xlsx'))
# Builds Gaeldsafvikling_DK.xlsx: debt payoff plan comparing avalanche, snowball and minimum payments.
. "$PSScriptRoot\xlbuild.ps1"

$N = 10          # debts
$MONTHS = 360    # horizon
$FIRST = 7       # first month row on plan sheets
$LAST = $FIRST + $MONTHS - 1

$ctx = New-Workbook
$wb = $ctx.Book
try {
  # ---------- Vejledning ----------
  $guide = $wb.Worksheets.Item('Vejledning')
  Write-Guide $guide 'Gældsafvikling' 'Se hvornår du er gældfri, og hvor meget du sparer i renter med lavine- eller snebold-metoden.' @(
    @{ Title = 'Sådan bruger du modellen'; Rows = @(
      ,@('1.', 'Arket Gæld: indtast startmåned og det beløb, du i alt kan betale på din gæld hver måned.')
      ,@('2.', 'Indtast op til 10 lån og kreditter: navn, restgæld, årlig rente og minimumsydelse pr. måned. Tallene finder du på din seneste opgørelse eller i netbanken.')
      ,@('3.', 'Arket Resultat: sammenlign de tre metoder, se hvornår hver gæld er betalt, og hvor meget du sparer i renter.')
      ,@('4.', 'Arkene Plan lavine, Plan snebold og Plan minimum viser måned for måned, hvad du skal betale på hver gæld, og hvad der er tilbage.')
      ,@('5.', 'Tallene i de gule felter er eksempler. Overskriv dem med dine egne, og slet de linjer, du ikke bruger.')
    )}
    @{ Title = 'Farvekoder'; Rows = (Get-ColourRows) }
    @{ Title = 'Sådan regner modellen'; Rows = @(
      ,@('Minimumsydelser', 'Hver måned betales minimumsydelsen på alle lån, der ikke er betalt ud. Resten af dit månedlige beløb er det ekstra beløb.')
      ,@('Lavine', 'Det ekstra beløb går til gælden med den højeste rente først. Det giver de laveste renteudgifter i alt.')
      ,@('Snebold', 'Det ekstra beløb går til den mindste gæld først. Du bliver hurtigere færdig med det første lån, hvilket mange finder motiverende. Rækkefølgen fastlægges ud fra restgælden ved start.')
      ,@('Kun minimum', 'Kun minimumsydelserne betales, og når et lån er betalt, bruges dets ydelse ikke på de andre. Det viser, hvad det koster at fortsætte som nu.')
      ,@('Rulning', 'Når et lån er betalt ud, går dets ydelse videre til næste lån i rækkefølgen, fordi det samlede månedlige beløb er det samme.')
      ,@('Rente', 'Renten beregnes hver måned som årlig rente / 12 af restgælden primo måneden. Din långiver kan tilskrive renter på en anden måde, fx kvartalsvis, så tallene er et godt skøn, ikke et kontoudtog.')
      ,@('Gebyrer', 'Gebyrer er ikke med. Vil du tage dem groft med, kan du bruge ÅOP i stedet for den årlige rente.')
      ,@('Horisont', 'Planen regnes i op til 30 år (360 måneder). Er gælden ikke betalt inden da, står der "Over 30 år".')
    )}
    @{ Title = 'Kilder og forbehold'; Rows = @(
      ,@('Kilde', 'Modellen bygger kun på dine egne tal. Den indeholder ingen satser, der skal opdateres.')
      ,@('Forbehold', 'Modellen er et beregningsværktøj og udgør ikke finansiel rådgivning. Tjek renter, ydelser og eventuelle gebyrer for indfrielse hos din långiver, før du ændrer dine betalinger eller omlægger lån.')
    )}
  )

  # ---------- Gæld ----------
  $g = Add-Sheet $wb 'Gæld'
  Set-Title $g 'Gæld' 'Udfyld de gule felter.'
  Set-Section $g.Range('A4:I4') 'Dit budget'
  Set-Row $g 5 'Startmåned' ((Get-Date '2027-01-01').ToOADate()) $NF_MONTH 'Den første måned i planen' -IsInput
  Set-Row $g 6 'Beløb til gæld pr. måned i alt' 7000 $NF_KR 'Alt, hvad du kan betale på din gæld hver måned – minimumsydelserne plus det ekstra' -IsInput
  Set-Row $g 7 'Minimumsydelser i alt' '=SUM(E12:E21)' $NF_KR ''
  Set-Row $g 8 'Ekstra pr. måned ud over minimum' '=B6-B7' $NF_KR ''
  Set-Row $g 9 'Tjek' '=IF(B6<B7,"Beløbet er lavere end minimumsydelserne – hæv det","OK")' '' ''
  Set-Result $g.Range('B8')

  Set-Section $g.Range('A10:I10') 'Din gæld'
  $hdr = @('Nr.','Navn','Restgæld (kr.)','Årlig rente','Minimumsydelse pr. md.','Rente første md. (kr.)','Rækkefølge lavine','Rækkefølge snebold','Bemærkning')
  for ($i = 0; $i -lt $hdr.Count; $i++) { $g.Cells.Item(11, $i + 1).Value2 = $hdr[$i] }
  Set-Header $g.Range('A11:I11'); $g.Rows.Item(11).RowHeight = 27
  $examples = @(
    @('Kreditkort', 18000, 0.229, 900),
    @('Forbrugslån', 65000, 0.125, 1600),
    @('Kassekredit', 25000, 0.095, 500),
    @('Billån', 120000, 0.069, 2400),
    @('SU-lån', 48000, 0.04, 600)
  )
  for ($k = 1; $k -le $N; $k++) {
    $r = 11 + $k
    $g.Range("A$r").Formula = "$k"
    if ($k -le $examples.Count) {
      $e = $examples[$k - 1]
      $g.Range("B$r").Value2 = $e[0]; $g.Range("C$r").Formula = "$($e[1])"; $g.Range("D$r").Formula = "$($e[2])"; $g.Range("E$r").Formula = "$($e[3])"
    }
  }
  Set-Input $g.Range('B12:E21')
  $g.Range('C12:C21').NumberFormat = $NF_KR; $g.Range('E12:E21').NumberFormat = $NF_KR
  $g.Range('D12:D21').NumberFormat = '0.00%'; $g.Range('F12:F21').NumberFormat = $NF_KR
  $g.Range('F12:F21').Formula = '=IF(N(C12)>0,C12*N(D12)/12,"")'
  $g.Range('G12:G21').Formula = '=IF(N(C12)>0,1+SUMPRODUCT(($C$12:$C$21>0)*((($D$12:$D$21+0)>N(D12))+(($D$12:$D$21+0)=N(D12))*(ROW($D$12:$D$21)<ROW(D12)))),"")'
  $g.Range('H12:H21').Formula = '=IF(N(C12)>0,1+SUMPRODUCT(($C$12:$C$21>0)*((($C$12:$C$21+0)<C12)+(($C$12:$C$21+0)=C12)*(ROW($C$12:$C$21)<ROW(C12)))),"")'
  $g.Range('I12:I21').Formula = '=IF(N(C12)=0,"",IF(N(E12)<=N(F12),"Ydelsen dækker ikke renten – gælden vokser",""))'
  $g.Range('G12:H21').HorizontalAlignment = -4108; $g.Range('A12:A21').HorizontalAlignment = -4108
  Set-Note $g.Range('I12:I21'); $g.Range('I12:I21').Font.Color = (RGB 'C00000')
  $g.Range('A22').Value2 = 'I alt'; $g.Range('A22').Font.Bold = $true
  $g.Range('C22').Formula = '=SUM(C12:C21)'; $g.Range('E22').Formula = '=SUM(E12:E21)'; $g.Range('F22').Formula = '=SUM(F12:F21)'
  $g.Range('C22,E22,F22').NumberFormat = $NF_KR; $g.Range('A22:I22').Font.Bold = $true
  $g.Range('A22:I22').Borders.Item(8).LineStyle = 1
  $g.Range('A24').Value2 = 'Årlig rente: brug debitorrenten fra din opgørelse (eller ÅOP, hvis du vil have gebyrer groft med). Minimumsydelse: det, du som minimum skal betale hver måned.'
  Set-Note $g.Range('A24')
  Add-NumberValidation $g.Range('C12:C21') 0 100000000 'Indtast restgælden i kr. (0 eller mere).'
  Add-NumberValidation $g.Range('D12:D21') 0 1 'Indtast den årlige rente i procent, fx 12,5 %.'
  Add-NumberValidation $g.Range('E12:E21') 0 10000000 'Indtast minimumsydelsen pr. måned i kr.'
  Add-NumberValidation $g.Range('B6') 0 100000000 'Indtast beløbet pr. måned i kr.'
  $w = @(30, 22, 15, 11, 15, 14, 11, 11, 38); for ($i = 0; $i -lt $w.Count; $i++) { $g.Columns.Item($i + 1).ColumnWidth = $w[$i] }

  # ---------- Plan sheets ----------
  $cPay = 3; $cEnd = 13; $cTotPaid = 23; $cTotInt = 24; $cTotEnd = 25; $cPool = 26
  $cS = 28; $cI = 38; $cP = 48; $cNn = 58; $cE = 68
  $plans = @(
    @{ Name = 'Plan lavine'; Rank = 'G'; Pool = $true;  Text = 'Lavine: det ekstra beløb går til den højeste rente først.' },
    @{ Name = 'Plan snebold'; Rank = 'H'; Pool = $true;  Text = 'Snebold: det ekstra beløb går til den mindste gæld først.' },
    @{ Name = 'Plan minimum'; Rank = 'G'; Pool = $false; Text = 'Kun minimumsydelser. Ydelser fra betalte lån bruges ikke på de andre.' }
  )
  foreach ($plan in $plans) {
    $ws = Add-Sheet $wb $plan.Name
    Set-Title $ws $plan.Name $plan.Text
    $blocks = @(
      @{ C = $cPay; T = 'Betaling pr. gæld' }, @{ C = $cEnd; T = 'Restgæld ultimo' },
      @{ C = $cS; T = 'Hjælp: restgæld primo' }, @{ C = $cI; T = 'Hjælp: rente' }, @{ C = $cP; T = 'Hjælp: minimumsydelse' },
      @{ C = $cNn; T = 'Hjælp: rest efter minimum' }, @{ C = $cE; T = 'Hjælp: ekstra betaling' }
    )
    foreach ($b in $blocks) {
      $c0 = Col $b.C; $c9 = Col ($b.C + $N - 1)
      Set-Section $ws.Range("${c0}4:${c9}4") $b.T
      $ws.Range("${c0}5:${c9}5").Value2 = 0
      for ($k = 1; $k -le $N; $k++) { $ws.Cells.Item(5, $b.C + $k - 1).Formula = "$k" }
      $ws.Range("${c0}6:${c9}6").Formula = "=IF(INDEX(Gæld!`$B`$12:`$B`$21,${c0}`$5)=`"`",`"Gæld `"&${c0}`$5,INDEX(Gæld!`$B`$12:`$B`$21,${c0}`$5))"
      Set-Header $ws.Range("${c0}6:${c9}6")
      Set-Note $ws.Range("${c0}5:${c9}5")
    }
    # rank row (only above the primo block; read by the extra-payment formula)
    $s0 = Col $cS; $s9 = Col ($cS + $N - 1)
    $ws.Range("$(Col ($cS - 1))3").Value2 = 'Rækkefølge'
    $ws.Range("${s0}3:${s9}3").Formula = "=INDEX(Gæld!`$$($plan.Rank)`$12:`$$($plan.Rank)`$21,${s0}`$5)"
    Set-Link $ws.Range("${s0}3:${s9}3")
    # left columns and totals headers
    $ws.Range('A6').Value2 = 'Måned'; $ws.Range('B6').Value2 = 'Dato'
    $ws.Cells.Item(6, $cTotPaid).Value2 = 'Betalt i alt'; $ws.Cells.Item(6, $cTotInt).Value2 = 'Renter i alt'
    $ws.Cells.Item(6, $cTotEnd).Value2 = 'Restgæld i alt'; $ws.Cells.Item(6, $cPool).Value2 = 'Ekstra-beløb'
    Set-Header $ws.Range('A6:B6'); Set-Header $ws.Range("$(Col $cTotPaid)6:$(Col $cPool)6")
    Set-Section $ws.Range("$(Col $cTotPaid)4:$(Col $cPool)4") 'I alt'
    $ws.Rows.Item(6).RowHeight = 27

    $ws.Range("A$FIRST").Formula = "1"
    $ws.Range("A$($FIRST + 1):A$LAST").Formula = "=A$FIRST+1"
    $ws.Range("B${FIRST}:B$LAST").Formula = "=EDATE(Gæld!`$B`$5,A$FIRST-1)"
    $ws.Range("B${FIRST}:B$LAST").NumberFormat = $NF_MONTH

    $S = Col $cS; $I = Col $cI; $P = Col $cP; $Nn = Col $cNn; $E = Col $cE; $End = Col $cEnd; $Pay = Col $cPay
    $S9 = Col ($cS + $N - 1); $I9 = Col ($cI + $N - 1); $P9 = Col ($cP + $N - 1); $N9 = Col ($cNn + $N - 1); $E9 = Col ($cE + $N - 1); $End9 = Col ($cEnd + $N - 1); $Pay9 = Col ($cPay + $N - 1)
    $Pool = Col $cPool
    $ws.Range("${S}${FIRST}:${S9}${FIRST}").Formula = "=N(INDEX(Gæld!`$C`$12:`$C`$21,${S}`$5))"
    $ws.Range("${S}$($FIRST + 1):${S9}$LAST").Formula = "=${End}$FIRST"
    $ws.Range("${I}${FIRST}:${I9}$LAST").Formula = "=${S}$FIRST*N(INDEX(Gæld!`$D`$12:`$D`$21,${I}`$5))/12"
    $ws.Range("${P}${FIRST}:${P9}$LAST").Formula = "=MIN(N(INDEX(Gæld!`$E`$12:`$E`$21,${P}`$5)),${S}$FIRST+${I}$FIRST)"
    $ws.Range("${Nn}${FIRST}:${N9}$LAST").Formula = "=${S}$FIRST+${I}$FIRST-${P}$FIRST"
    if ($plan.Pool) { $ws.Range("${Pool}${FIRST}:${Pool}$LAST").Formula = "=MAX(0,Gæld!`$B`$6-SUM(${P}${FIRST}:${P9}${FIRST}))" }
    else { $ws.Range("${Pool}${FIRST}:${Pool}$LAST").Formula = "0" }
    $ws.Range("${E}${FIRST}:${E9}$LAST").Formula = "=MIN(${Nn}$FIRST,MAX(0,`$${Pool}$FIRST-SUMPRODUCT((`$${S}`$3:`$${S9}`$3<${S}`$3)*`$${Nn}${FIRST}:`$${N9}${FIRST})))"
    $ws.Range("${End}${FIRST}:${End9}$LAST").Formula = "=ROUND(${Nn}$FIRST-${E}$FIRST,2)"
    $ws.Range("${Pay}${FIRST}:${Pay9}$LAST").Formula = "=${P}$FIRST+${E}$FIRST"
    $ws.Range("$(Col $cTotPaid)${FIRST}:$(Col $cTotPaid)$LAST").Formula = "=SUM(${Pay}${FIRST}:${Pay9}${FIRST})"
    $ws.Range("$(Col $cTotInt)${FIRST}:$(Col $cTotInt)$LAST").Formula = "=SUM(${I}${FIRST}:${I9}${FIRST})"
    $ws.Range("$(Col $cTotEnd)${FIRST}:$(Col $cTotEnd)$LAST").Formula = "=SUM(${End}${FIRST}:${End9}${FIRST})"
    $ws.Range("C${FIRST}:$(Col ($cE + $N - 1))$LAST").NumberFormat = $NF_KR
    $ws.Range("$(Col $cTotPaid)${FIRST}:$(Col $cTotEnd)$LAST").Font.Bold = $true
    $ws.Columns.Item(1).ColumnWidth = 8; $ws.Columns.Item(2).ColumnWidth = 10
    for ($c = 3; $c -le $cE + $N - 1; $c++) { $ws.Columns.Item($c).ColumnWidth = 11 }
    $ws.Columns.Item($cPool + 1).ColumnWidth = 3; $ws.Columns.Item($cS - 1).ColumnWidth = 11
    # helper blocks grouped so they can be folded away
    $ws.Range("$(Col $cS):$(Col ($cE + $N - 1))").Columns.Group() | Out-Null
    $ws.Range("A${FIRST}:B$LAST").Font.Color = $GREY
  }

  # ---------- Resultat ----------
  $res = Add-Sheet $wb 'Resultat'
  $res.Move($wb.Worksheets.Item('Gæld').Next) | Out-Null
  $res = $wb.Worksheets.Item('Resultat')
  Set-Title $res 'Resultat' 'Sammenligning af de tre metoder ud fra tallene på arket Gæld.'
  Set-Section $res.Range('A4:F4') 'Hvornår er du gældfri?'
  $h = @('Metode','Gældfri efter (måneder)','Sidste betaling','Renter i alt','Betalt i alt','Sparet i renter vs. kun minimum')
  for ($i = 0; $i -lt $h.Count; $i++) { $res.Cells.Item(5, $i + 1).Value2 = $h[$i] }
  Set-Header $res.Range('A5:F5'); $res.Rows.Item(5).RowHeight = 27
  $rows = @(@('Lavine (højeste rente først)','Plan lavine'), @('Snebold (mindste gæld først)','Plan snebold'), @('Kun minimumsydelser','Plan minimum'))
  for ($i = 0; $i -lt 3; $i++) {
    $r = 6 + $i; $sh = "'" + $rows[$i][1] + "'"
    $res.Range("A$r").Value2 = $rows[$i][0]
    $res.Range("B$r").Formula = "=IF(Gæld!`$C`$22<=0,0,IFERROR(MATCH(TRUE,INDEX($sh!`$Y`$${FIRST}:`$Y`$${LAST}<=0.005,0),0),`"Over 30 år`"))"
    $res.Range("C$r").Formula = "=IF(ISNUMBER(B$r),IF(B$r=0,`"–`",EDATE(Gæld!`$B`$5,B$r-1)),`"–`")"
    $res.Range("D$r").Formula = "=SUM($sh!`$X`$${FIRST}:`$X`$${LAST})"
    $res.Range("E$r").Formula = "=SUM($sh!`$W`$${FIRST}:`$W`$${LAST})"
    $res.Range("F$r").Formula = "=`$D`$8-D$r"
  }
  $res.Range('C6:C8').NumberFormat = $NF_MONTH; $res.Range('D6:F8').NumberFormat = $NF_KR
  $res.Range('B6:C8').HorizontalAlignment = -4108
  Set-Result $res.Range('B6:B7'); Set-Result $res.Range('D6:D7'); Set-Result $res.Range('F6:F7')
  $res.Range('A10').Value2 = 'Lavine sparer i renter i forhold til snebold'
  $res.Range('B10').Formula = '=D7-D6'; $res.Range('B10').NumberFormat = $NF_KR; Set-Result $res.Range('B10')
  $res.Range('C10').Value2 = 'kr. Er tallet lille, kan snebold være værd at vælge, hvis de hurtige sejre holder dig i gang.'; Set-Note $res.Range('C10')
  $res.Range('A11').Value2 = 'Tjek af budget'; $res.Range('B11').Formula = '=Gæld!B9'; Set-Link $res.Range('B11')
  $res.Range('A12').Value2 = 'Kun minimum: står der "Over 30 år", vokser mindst ét lån, fordi ydelsen ikke dækker renten.'; Set-Note $res.Range('A12')

  Set-Section $res.Range('A14:F14') 'Hvornår er hver gæld betalt? (sidste betaling)'
  $h2 = @('Gæld','Restgæld i dag','Lavine','Snebold','Kun minimum')
  for ($i = 0; $i -lt $h2.Count; $i++) { $res.Cells.Item(15, $i + 1).Value2 = $h2[$i] }
  Set-Header $res.Range('A15:E15')
  for ($k = 1; $k -le $N; $k++) {
    $r = 15 + $k; $gr = 11 + $k; $endCol = Col ($cEnd + $k - 1)
    $res.Range("A$r").Formula = "=IF(Gæld!B$gr=`"`",IF(N(Gæld!C$gr)>0,`"Gæld $k`",`"`"),Gæld!B$gr)"
    $res.Range("B$r").Formula = "=IF(N(Gæld!C$gr)>0,Gæld!C$gr,`"`")"
    $cols = @('C','D','E'); $shs = @('Plan lavine','Plan snebold','Plan minimum')
    for ($j = 0; $j -lt 3; $j++) {
      $sh = "'" + $shs[$j] + "'"
      $res.Range("$($cols[$j])$r").Formula = "=IF(N(Gæld!`$C`$$gr)>0,IFERROR(INDEX($sh!`$B`$${FIRST}:`$B`$${LAST},MATCH(TRUE,INDEX($sh!`$${endCol}`$${FIRST}:`$${endCol}`$${LAST}<=0.005,0),0)),`"Over 30 år`"),`"`")"
    }
  }
  Set-Link $res.Range('A16:B25')
  $res.Range('B16:B25').NumberFormat = $NF_KR; $res.Range('C16:E25').NumberFormat = $NF_MONTH
  $res.Range('C16:E25').HorizontalAlignment = -4108
  $w = @(40, 16, 16, 16, 16, 18); for ($i = 0; $i -lt $w.Count; $i++) { $res.Columns.Item($i + 1).ColumnWidth = $w[$i] }

  # chart: total remaining debt per method
  $top = $res.Range('A28').Top
  Set-Section $res.Range('A27:F27') 'Samlet restgæld måned for måned'
  $co = $res.ChartObjects().Add($res.Range('A28').Left, $top + 4, 760, 300)
  $ch = $co.Chart; $ch.ChartType = 4
  while ($ch.SeriesCollection().Count -gt 0) { $ch.SeriesCollection(1).Delete() }
  $colors = @((RGB '1F3A5F'), (RGB 'E0A800'), (RGB '9AA5B1'))
  # chart length follows the slowest method (+2 months), capped at the 360-month horizon
  $res.Range('H5').Value2 = 'Måneder i grafen'; Set-Note $res.Range('H5')
  $res.Range('H6').Formula = "=IF(COUNT(B6:B8)<3,$MONTHS,MIN($MONTHS,MAX(B6:B8)+2))"; Set-Note $res.Range('H6')
  $wb.Names.Add('Graf_maaned', "=OFFSET('Plan lavine'!`$A`$${FIRST},0,0,Resultat!`$H`$6,1)") | Out-Null
  $gnames = @('Graf_lavine','Graf_snebold','Graf_minimum')
  for ($j = 0; $j -lt 3; $j++) {
    $wb.Names.Add($gnames[$j], "=OFFSET('$($rows[$j][1])'!`$Y`$${FIRST},0,0,Resultat!`$H`$6,1)") | Out-Null
  }
  for ($j = 0; $j -lt 3; $j++) {
    $s = $ch.SeriesCollection().NewSeries()
    $s.Name = $rows[$j][0]
    $s.Values = "='$($wb.Name)'!$($gnames[$j])"
    $s.XValues = "='$($wb.Name)'!Graf_maaned"
    $s.Format.Line.ForeColor.RGB = $colors[$j]; $s.Format.Line.Weight = 2.25
  }
  $ch.HasTitle = $false; $ch.HasLegend = $true; $ch.Legend.Position = -4107
  $ch.Axes(1).HasTitle = $true; $ch.Axes(1).AxisTitle.Text = 'Måned'
  $ch.Axes(1).TickLabelSpacing = 12; $ch.Axes(1).TickMarkSpacing = 12
  $ch.Axes(2).TickLabels.NumberFormat = '#,##0'

  Finish-Workbook $ctx $Out
  $errs = Get-FormulaErrors $wb
  "errors: $($errs.Count)"; $errs | Select-Object -First 10
  # quick readout of results
  foreach ($r in 6..8) { "{0} | {1} | {2} | renter {3:N0} | betalt {4:N0}" -f $res.Range("A$r").Text, $res.Range("B$r").Text, $res.Range("C$r").Text, $res.Range("D$r").Value2, $res.Range("E$r").Value2 }
  foreach ($r in 16..20) { "{0}: {1} / {2} / {3}" -f $res.Range("A$r").Text, $res.Range("C$r").Text, $res.Range("D$r").Text, $res.Range("E$r").Text }
  "ranks lavine: " + (($g.Range('G12:G16').Value2 | % { $_ }) -join ',') + " snebold: " + (($g.Range('H12:H16').Value2 | % { $_ }) -join ',')
  "saved $Out"
} finally { Close-Workbook $ctx }
