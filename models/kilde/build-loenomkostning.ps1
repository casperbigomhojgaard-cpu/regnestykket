param([string]$Out = (Join-Path (Split-Path $PSScriptRoot) 'Loenomkostningsberegner_DK.xlsx'))
# Builds Loenomkostningsberegner_DK.xlsx: employer cost of one employee and the hourly price needed.
. "$PSScriptRoot\xlbuild.ps1"

$ctx = New-Workbook
$wb = $ctx.Book
try {
  # ---------- Vejledning ----------
  Write-Guide $wb.Worksheets.Item('Vejledning') 'Lønomkostningsberegner' 'Se hvad en medarbejder koster i alt – ud over lønnen – og hvad en time skal koste for at dække det.' @(
    @{ Title = 'Sådan bruger du modellen'; Rows = @(
      ,@('1.', 'Arket Beregning: vælg månedsløn eller timeløn, og indtast løn, timer, ferieordning, pension og eventuelle personalegoder.')
      ,@('2.', 'Indtast dit skøn for AES-bidrag og arbejdsskadeforsikring. Begge afhænger af branche og forsikringsselskab.')
      ,@('3.', 'Aflæs den samlede lønomkostning pr. år, pr. måned og pr. time.')
      ,@('4.', 'Afsnittet Timepris viser, hvad du mindst skal tage pr. fakturerbar time for at dække lønnen, dine faste omkostninger og den fortjeneste, du ønsker.')
      ,@('5.', 'Arket Satser indeholder de lovbestemte bidrag. Tjek dem på virk.dk hver januar, og ret dem, hvis de er ændret.')
    )}
    @{ Title = 'Farvekoder'; Rows = (Get-ColourRows) }
    @{ Title = 'Sådan regner modellen'; Rows = @(
      ,@('Løn', 'Månedsløn: 12 måneders løn inkl. løn under ferie. Timeløn: timeløn × timer pr. uge × arbejdsuger pr. år.')
      ,@('Ferie', 'Løn under ferie giver 1 % ferietillæg. Feriegodtgørelse (typisk timelønnede) er 12,5 % af lønnen. Ekstra ferie efter overenskomst (fx feriefridage eller særlig feriegodtgørelse) indtaster du som procent.')
      ,@('ATP', 'Arbejdsgiveren betaler 2/3 af ATP-bidraget. Satsen afhænger af medarbejderens timer pr. måned (timer pr. uge × 52 / 12).')
      ,@('Samlet Betaling', 'AUB, Barsel.dk, finansieringsbidrag og ATP-bidrag til forsørgelsesydelser opkræves kvartalsvis pr. fuldtidsansat. En medarbejder med fuld ATP tæller som én fuldtidsansat; færre timer tæller forholdsmæssigt.')
      ,@('AES og forsikring', 'AES-bidraget (erhvervssygdom) afhænger af branchekoden, og arbejdsskadeforsikringen af dit forsikringsselskab. Begge er skøn, du selv indtaster.')
      ,@('Sygdom', 'Arbejdsgiveren betaler løn under sygdom de første 30 dage. Det koster ikke ekstra løn, men giver færre timer på arbejde, og det er med i timeprisen.')
      ,@('Moms', 'Timeprisen er ekskl. moms. Er du momsregistreret, lægger du 25 % moms oven i over for private kunder.')
      ,@('Ikke med', 'Medarbejderens AM-bidrag og A-skat betales af lønnen og er ikke en ekstra omkostning for dig. Lønsumsafgift (for momsfritagne virksomheder), rekruttering, uddannelse og udstyr er ikke med.')
    )}
    @{ Title = 'Kilder og forbehold'; Rows = @(
      ,@('Kilder', 'ATP: virk.dk (ATP-satser). AUB, Barsel.dk og finansieringsbidrag: virk.dk (Satser for Samlet Betaling). Ferie: ferieloven og borger.dk. Satserne er tjekket 2. december 2026.')
      ,@('2027-satser', 'Barsel.dk-bidraget er sat til 2.300 kr. for 2027 efter lovforslaget. ATP, AUB og finansieringsbidrag for 2027 var ikke offentliggjort 2. december 2026, så modellen bruger 2026-satserne. Ret dem på arket Satser, når 2027-satserne kommer.')
      ,@('Forbehold', 'Modellen er et beregningsværktøj og udgør ikke juridisk, skatte- eller regnskabsmæssig rådgivning. Overenskomster og ansættelseskontrakter kan give andre eller flere forpligtelser.')
    )}
  )

  # ---------- Satser ----------
  $s = Add-Sheet $wb 'Satser'
  Set-Title $s 'Satser' 'Lovbestemte bidrag. Tjek dem på virk.dk hver januar.'
  $h = @('Sats','Værdi','Enhed','Gælder for','Kilde / bemærkning')
  for ($i = 0; $i -lt $h.Count; $i++) { $s.Cells.Item(4, $i + 1).Value2 = $h[$i] }
  Set-Header $s.Range('A4:E4')
  $rates = @(
    @('ATP, arbejdsgiverandel ved 117 timer eller mere pr. md.', 198, 'kr. pr. md.', '2026', 'virk.dk – ATP-satser. 2027-satsen var ikke offentliggjort 2.12.2026'),
    @('ATP, arbejdsgiverandel ved 78–116 timer pr. md.', 132, 'kr. pr. md.', '2026', 'virk.dk – ATP-satser'),
    @('ATP, arbejdsgiverandel ved 39–77 timer pr. md.', 66, 'kr. pr. md.', '2026', 'virk.dk – ATP-satser. Under 39 timer: 0 kr.'),
    @('Ferietillæg (løn under ferie)', 0.01, '% af løn', 'Fast', 'Ferieloven'),
    @('Feriegodtgørelse', 0.125, '% af løn', 'Fast', 'Ferieloven'),
    @('AUB inkl. VEU-bidrag pr. fuldtidsansat', 2821, 'kr. pr. år', '2026', 'virk.dk – Satser for Samlet Betaling (705,25 kr. pr. kvartal)'),
    @('Barsel.dk pr. fuldtidsansat', 2300, 'kr. pr. år', '2027', 'Lovforslag: 2.300 kr. fra 2027 (2026: 2.200 kr.). Tjek virk.dk'),
    @('Finansieringsbidrag inkl. LG pr. fuldtidsansat', 328, 'kr. pr. år', '2026', 'virk.dk – Satser for Samlet Betaling (82 kr. pr. kvartal)'),
    @('ATP-bidrag til forsørgelsesydelser pr. fuldtidsansat', 108, 'kr. pr. år', '2026', 'virk.dk – Satser for Samlet Betaling'),
    @('FerieKonto, administration (ved feriegodtgørelse)', 48, 'kr. pr. år', '2026/2027', 'virk.dk – 4 kr. pr. md. pr. medarbejder'),
    @('AM-bidrag (betales af medarbejderen)', 0.08, '% af løn', 'Fast', 'Til information – ikke en omkostning for arbejdsgiveren')
  )
  for ($i = 0; $i -lt $rates.Count; $i++) {
    $r = 5 + $i; $x = $rates[$i]
    $s.Range("A$r").Value2 = $x[0]; $s.Range("B$r").Formula = "$($x[1])"; $s.Range("C$r").Value2 = $x[2]; $s.Range("D$r").Value2 = $x[3]; $s.Range("E$r").Value2 = $x[4]
    $s.Range("B$r").NumberFormat = if ($x[2] -like '%*') { '0.0%' } else { $NF_KR }
  }
  Set-Input $s.Range("B5:B$(4 + $rates.Count)")
  Set-Note $s.Range("E5:E$(4 + $rates.Count)")
  # option lists (referenced by drop-downs; no commas allowed in inline lists)
  $s.Range('G4').Value2 = 'Valgmuligheder'; Set-Header $s.Range('G4')
  $s.Range('G5').Value2 = 'Månedsløn'; $s.Range('G6').Value2 = 'Timeløn'
  $s.Range('G8').Value2 = 'Løn under ferie + ferietillæg'; $s.Range('G9').Value2 = 'Feriegodtgørelse 12,5 %'
  Set-Note $s.Range('G5:G9')
  $w = @(52, 12, 12, 11, 70, 3, 30); for ($i = 0; $i -lt $w.Count; $i++) { $s.Columns.Item($i + 1).ColumnWidth = $w[$i] }

  # ---------- Beregning ----------
  $b = Add-Sheet $wb 'Beregning'
  $b.Move($wb.Worksheets.Item('Vejledning').Next) | Out-Null; $b = $wb.Worksheets.Item('Beregning')
  Set-Title $b 'Beregning' 'Udfyld de gule felter.'
  Set-Section $b.Range('A4:D4') 'Medarbejder'
  Set-Row $b 5 'Stilling eller navn' 'Kontorassistent' '' '' -IsInput
  Set-Row $b 6 'Lønform' 'Månedsløn' '' 'Månedsløn eller Timeløn' -IsInput
  Set-Row $b 7 'Månedsløn (kr.)' 32000 $NF_KR 'Bruttoløn før skat, ekskl. pension. Bruges ved månedsløn' -IsInput
  Set-Row $b 8 'Timeløn (kr.)' 200 $NF_KR2 'Bruges ved timeløn' -IsInput
  Set-Row $b 9 'Timer pr. uge' 37 '0.0' 'Fuld tid er typisk 37 timer' -IsInput
  Set-Row $b 10 'Arbejdsuger pr. år (kun timeløn)' 47 '0' '52 uger minus ferie og helligdage, hvor der ikke betales løn' -IsInput
  Set-Row $b 11 'Ferieordning' 'Løn under ferie + ferietillæg' '' 'Feriegodtgørelse bruges typisk for timelønnede' -IsInput
  Set-Row $b 12 'Arbejdsgiverens pensionsbidrag' 0.08 $NF_PCT 'Procent af lønnen. Overenskomster ligger ofte på 8–12 %' -IsInput
  Set-Row $b 13 'Fritvalg eller SH-konto' 0 $NF_PCT 'Procent af lønnen, hvis det følger af overenskomsten' -IsInput
  Set-Row $b 14 'Ekstra ferie efter overenskomst' 0 $NF_PCT 'Fx feriefridage eller særlig feriegodtgørelse – ca. 2 % for 5 dage' -IsInput
  Set-Row $b 15 'Personalegoder og andet pr. år (kr.)' 0 $NF_KR 'Fx frokostordning, telefon og internet' -IsInput
  Set-Section $b.Range('A17:D17') 'Bidrag uden fast sats (dit skøn)'
  Set-Row $b 18 'AES-bidrag pr. år (kr.)' 300 $NF_KR 'Arbejdsmarkedets Erhvervssikring. Afhænger af branchekoden – se aes.dk' -IsInput
  Set-Row $b 19 'Arbejdsskadeforsikring pr. år (kr.)' 1000 $NF_KR 'Lovpligtig. Pris fra dit forsikringsselskab' -IsInput
  Add-ListValidation $b.Range('B6') '=Satser!$G$5:$G$6'
  Add-ListValidation $b.Range('B11') '=Satser!$G$8:$G$9'

  Set-Section $b.Range('A21:D21') 'Lønomkostning'
  Set-Row $b 22 'ATP-timer pr. måned' '=B9*52/12' '0.0' ''
  Set-Row $b 23 'ATP, arbejdsgiverandel pr. måned' '=IF(B22>=117,Satser!B5,IF(B22>=78,Satser!B6,IF(B22>=39,Satser!B7,0)))' $NF_KR ''
  Set-Row $b 24 'Andel af en fuldtidsansat' '=IF(Satser!B5=0,0,B23/Satser!B5)' '0.00' 'Bruges til bidragene til Samlet Betaling'
  $b.Range('A26').Value2 = 'Post'; $b.Range('B26').Value2 = 'Pr. år'; $b.Range('C26').Value2 = 'Pr. måned'; $b.Range('D26').Value2 = 'Bemærkning'
  Set-Header $b.Range('A26:D26')
  $posts = @(
    @('Løn', '=IF(B6="Timeløn",B8*B9*B10,B7*12)', 'Bruttoløn før skat'),
    @('Ferietillæg / feriegodtgørelse', '=IF(B11=Satser!$G$9,Satser!B9,Satser!B8)*B27', '=IF(B11=Satser!$G$9,"12,5 % af lønnen","1 % af lønnen")'),
    @('Ekstra ferie efter overenskomst', '=B14*B27', ''),
    @('Pension (arbejdsgiverens andel)', '=B12*B27', ''),
    @('Fritvalg / SH-konto', '=B13*B27', ''),
    @('ATP (arbejdsgiverens andel)', '=B23*12', ''),
    @('AUB inkl. VEU', '=B24*Satser!B10', 'Samlet Betaling'),
    @('Barsel.dk', '=B24*Satser!B11', 'Samlet Betaling'),
    @('Finansieringsbidrag inkl. LG', '=B24*Satser!B12', 'Samlet Betaling'),
    @('ATP-bidrag til forsørgelsesydelser', '=B24*Satser!B13', 'Samlet Betaling'),
    @('FerieKonto, administration', '=IF(B11=Satser!$G$9,Satser!B14,0)', 'Kun ved feriegodtgørelse'),
    @('AES-bidrag', '=B18', 'Dit skøn'),
    @('Arbejdsskadeforsikring', '=B19', 'Dit skøn'),
    @('Personalegoder og andet', '=B15', '')
  )
  for ($i = 0; $i -lt $posts.Count; $i++) {
    $r = 27 + $i
    $b.Range("A$r").Value2 = $posts[$i][0]; $b.Range("B$r").Formula = $posts[$i][1]; $b.Range("C$r").Formula = "=B$r/12"
    if ($posts[$i][2].StartsWith('=')) { $b.Range("D$r").Formula = $posts[$i][2] } else { $b.Range("D$r").Value2 = $posts[$i][2] }
  }
  $tot = 27 + $posts.Count
  $b.Range("A$tot").Value2 = 'Samlet lønomkostning'; $b.Range("B$tot").Formula = "=SUM(B27:B$($tot - 1))"; $b.Range("C$tot").Formula = "=B$tot/12"
  $b.Range("A${tot}:D$tot").Borders.Item(8).LineStyle = 1; Set-Result $b.Range("A${tot}:C$tot")
  $b.Range("B27:C$tot").NumberFormat = $NF_KR; Set-Note $b.Range("D27:D$tot")
  $r = $tot + 1
  Set-Row $b $r 'Omkostninger ud over lønnen' "=IF(B27=0,0,(B$tot-B27)/B27)" $NF_PCT 'I procent af bruttolønnen'
  Set-Row $b ($r + 1) 'Pr. betalt time' "=IF(B9=0,0,B$tot/(B9*IF(B6=`"Timeløn`",B10,52)))" $NF_KR2 'Samlet omkostning delt med de timer, du betaler løn for'
  Set-Result $b.Range("B$r:B$($r + 1)")
  $totRow = $tot

  # ---------- Timepris ----------
  $t0 = $r + 3
  Set-Section $b.Range("A${t0}:D$t0") 'Timepris: hvad skal en fakturerbar time koste?'
  Set-Row $b ($t0 + 1) 'Arbejdsdage pr. år' 260 '0' '52 uger × 5 dage' -IsInput
  Set-Row $b ($t0 + 2) 'Feriedage pr. år' 25 '0' '5 ugers ferie. Læg feriefridage til, hvis de gives' -IsInput
  Set-Row $b ($t0 + 3) 'Helligdage på hverdage' 7 '0' '2027: 6 helligdage på hverdage + juleaften (fredag)' -IsInput
  Set-Row $b ($t0 + 4) 'Sygedage pr. år (forventet)' 6 '0' '' -IsInput
  Set-Row $b ($t0 + 5) 'Timer pr. dag' "=B9/5" '0.0' ''
  Set-Row $b ($t0 + 6) 'Timer på arbejde pr. år' "=MAX(0,(B$($t0 + 1)-B$($t0 + 2)-B$($t0 + 3)-B$($t0 + 4))*B$($t0 + 5))" '#,##0' ''
  Set-Row $b ($t0 + 7) 'Fakturerbar andel af tiden' 0.75 $NF_PCT 'Resten går til administration, salg og interne opgaver' -IsInput
  Set-Row $b ($t0 + 8) 'Fakturerbare timer pr. år' "=B$($t0 + 6)*B$($t0 + 7)" '#,##0' ''
  Set-Row $b ($t0 + 9) 'Faste omkostninger pr. medarbejder pr. år (kr.)' 40000 $NF_KR 'Fx husleje, IT, software, telefon, kørsel' -IsInput
  Set-Row $b ($t0 + 10) 'Ønsket fortjeneste' 0.15 $NF_PCT 'Lægges oven i kostprisen' -IsInput
  Set-Row $b ($t0 + 11) 'Lønomkostning pr. fakturerbar time' "=IF(B$($t0 + 8)=0,0,B$totRow/B$($t0 + 8))" $NF_KR2 ''
  Set-Row $b ($t0 + 12) 'Kostpris pr. fakturerbar time' "=IF(B$($t0 + 8)=0,0,(B$totRow+B$($t0 + 9))/B$($t0 + 8))" $NF_KR2 'Løn plus faste omkostninger'
  Set-Row $b ($t0 + 13) 'Timepris ekskl. moms' "=B$($t0 + 12)*(1+B$($t0 + 10))" $NF_KR2 'Det mindste, du bør tage pr. time'
  Set-Row $b ($t0 + 14) 'Timepris inkl. 25 % moms' "=B$($t0 + 13)*1.25" $NF_KR2 'Over for private kunder, hvis du er momsregistreret'
  Set-Result $b.Range("B$($t0 + 13)")
  $b.Columns.Item(1).ColumnWidth = 44; $b.Columns.Item(2).ColumnWidth = 16; $b.Columns.Item(3).ColumnWidth = 14; $b.Columns.Item(4).ColumnWidth = 62
  $b.Range('B5,B6,B11').HorizontalAlignment = -4131; $b.Columns.Item(2).ColumnWidth = 28
  Add-NumberValidation $b.Range('B9') 0 80 'Indtast timer pr. uge (0–80).'

  Finish-Workbook $ctx $Out
  $errs = Get-FormulaErrors $wb; "errors: $($errs.Count)"; $errs | Select-Object -First 10
  foreach ($r in 27..($totRow + 2)) { "{0,-40} {1,12} {2,10}" -f $b.Range("A$r").Text, $b.Range("B$r").Text, $b.Range("C$r").Text }
  foreach ($r in ($t0 + 6)..($t0 + 14)) { "{0,-45} {1}" -f $b.Range("A$r").Text, $b.Range("B$r").Text }
  "saved $Out"
} finally { Close-Workbook $ctx }
