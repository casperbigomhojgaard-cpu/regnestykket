param([string]$Out = (Join-Path (Split-Path $PSScriptRoot) 'Udlejningsberegner_DK.xlsx'))
# Builds Udlejningsberegner_DK.xlsx: tax and net return when renting out a room, short-term, or a whole home.
. "$PSScriptRoot\xlbuild.ps1"

$ctx = New-Workbook
$wb = $ctx.Book
try {
  Write-Guide $wb.Worksheets.Item('Vejledning') 'Udlejningsberegner' 'Se hvad du får ud af at leje et værelse, din bolig eller en udlejningsbolig ud – efter skat.' @(
    @{ Title = 'Sådan bruger du modellen'; Rows = @(
      ,@('1.', 'Vælg det ark, der passer til din udlejning: Værelse (du bor selv i boligen og lejer ud i 4 måneder eller mere), Korttid (fx Airbnb eller sommerhus i kortere perioder) eller Hel bolig (en bolig, du ikke selv bor i, udlejet i 12 måneder eller mere).')
      ,@('2.', 'Udfyld de gule felter på arket. Ejendomsværdien står på din seneste ejendomsvurdering eller skattebillet.')
      ,@('3.', 'Indtast din marginalskat. Kender du den ikke, så brug standardværdien – den passer for de fleste uden topskat.')
      ,@('4.', 'Aflæs skatten og hvad du har tilbage. På arket Værelse viser modellen, hvilken af de to opgørelsesmetoder der giver mindst skat.')
      ,@('5.', 'Satserne står på arket Satser. Tjek dem på skat.dk hver januar.')
    )}
    @{ Title = 'Farvekoder'; Rows = (Get-ColourRows) }
    @{ Title = 'Sådan regner modellen'; Rows = @(
      ,@('Værelse', 'Ejere kan trække et bundfradrag på 1⅓ % af ejendomsværdien, mindst 24.000 kr. om året. Lejere og andelshavere kan trække 2/3 af den årlige husleje eller boligafgift. Resten beskattes fuldt. Alternativt kan du bruge regnskabsmæssig opgørelse og trække de faktiske udgifter – men så kan du ikke senere gå tilbage til bundfradraget.')
      ,@('Korttid', 'Ved udlejning i mindre end 4 måneder af din egen helårsbolig eller dit sommerhus trækkes et bundfradrag, og 60 % af resten beskattes. Fradraget afhænger af, om udlejningen sker via en platform eller et bureau, der indberetter til Skattestyrelsen.')
      ,@('Hel bolig', 'Udlejer du en bolig, du ikke selv bor i, i 12 måneder eller mere, er det erhvervsmæssig udlejning. Overskuddet er personlig indkomst med 8 % AM-bidrag. Renter på lånet er negativ kapitalindkomst med et skattefradrag på ca. 25–33 %. Der kan ikke afskrives på boliger.')
      ,@('Skat', 'Skatten beregnes med den marginalskat, du indtaster. Overskud af udlejning af værelse og korttidsudlejning er kapitalindkomst for ejere. Lejere og andelshavere, der lejer ud i 12 måneder eller mere, beskattes som personlig indkomst.')
      ,@('Ejendomsværdiskat', 'For den udlejede del af boligen betales der ikke ejendomsværdiskat i udlejningsperioden. Arket Værelse viser et skøn over besparelsen.')
      ,@('Ikke med', 'Virksomhedsordningen og kapitalafkastordningen, udlejning af hel bolig i under 12 måneder, istandsættelse i de første 3 år (højst 25 % af lejen for ejerlejligheder og 35 % for huse) og skat ved salg (ejendomsavance) er ikke med.')
    )}
    @{ Title = 'Kilder og forbehold'; Rows = @(
      ,@('Kilder', 'skat.dk: "Du udlejer et værelse eller en bolig, du selv bor i", "Du udlejer dit sommerhus" og "Du udlejer en bolig, som du ikke selv bor i". Satserne for 2027 er tjekket 2. december 2026.')
      ,@('Kommende regler', 'Et boligpolitisk forlig fra januar 2026 lægger op til et loft på 70 dages korttidsudlejning af hele helårsboliger om året (kommunen kan hæve det til 100). Lovforslaget ventes i februar 2027.')
      ,@('Forbehold', 'Modellen er et beregningsværktøj og udgør ikke skatte- eller investeringsrådgivning. Den faktiske skat afhænger af hele din indkomst. Tal med en revisor, før du vælger opgørelsesmetode eller køber en udlejningsbolig.')
    )}
  )

  # ---------- Satser ----------
  $s = Add-Sheet $wb 'Satser'
  Set-Title $s 'Satser' 'Tjek satserne på skat.dk hver januar.'
  $h = @('Sats','Værdi','Gælder for','Kilde / bemærkning'); for ($i = 0; $i -lt 4; $i++) { $s.Cells.Item(4, $i + 1).Value2 = $h[$i] }; Set-Header $s.Range('A4:D4')
  $rates = @(
    @('Værelse, ejer: bundfradrag i % af ejendomsværdien', '=4/300', 'Fast', 'skat.dk – 1⅓ %', 'pct'),
    @('Værelse, ejer: mindste bundfradrag (kr. pr. år)', 24000, '2026/2027', 'skat.dk', 'kr'),
    @('Værelse, lejer eller andelshaver: andel af årlig husleje', '=2/3', 'Fast', 'skat.dk – 2/3 af husleje eller boligafgift', 'pct'),
    @('Korttid, helårsbolig via platform med indberetning', 36200, '2027', 'skat.dk (2026: 35.100 kr.)', 'kr'),
    @('Korttid, helårsbolig uden indberetning', 14200, '2027', 'skat.dk (2026: 13.800 kr.)', 'kr'),
    @('Korttid, sommerhus via bureau eller platform med indberetning', 51600, '2027', 'skat.dk (2026: 50.200 kr.)', 'kr'),
    @('Korttid, sommerhus udlejet privat', 14200, '2027', 'skat.dk (2026: 13.800 kr.)', 'kr'),
    @('Korttid: skattepligtig andel af beløbet over bundfradraget', 0.6, 'Fast', 'skat.dk – 40 % er skattefrit', 'pct'),
    @('AM-bidrag', 0.08, 'Fast', 'Af overskud ved erhvervsmæssig udlejning (hel bolig)', 'pct')
  )
  for ($i = 0; $i -lt $rates.Count; $i++) {
    $r = 5 + $i; $x = $rates[$i]
    $s.Range("A$r").Value2 = $x[0]; $s.Range("B$r").Formula = "$($x[1])"; $s.Range("C$r").Value2 = $x[2]; $s.Range("D$r").Value2 = $x[3]
    $s.Range("B$r").NumberFormat = if ($x[4] -eq 'pct') { '0.00%' } else { $NF_KR }
  }
  Set-Input $s.Range('B5:B13'); Set-Note $s.Range('D5:D13')
  $s.Range('F4').Value2 = 'Valgmuligheder'; Set-Header $s.Range('F4')
  $s.Range('F5').Value2 = 'Ejer'; $s.Range('F6').Value2 = 'Lejer eller andelshaver'
  $s.Range('F8').Value2 = 'Helårsbolig via platform med indberetning'; $s.Range('F9').Value2 = 'Helårsbolig uden indberetning'
  $s.Range('F10').Value2 = 'Sommerhus via bureau eller platform med indberetning'; $s.Range('F11').Value2 = 'Sommerhus udlejet privat'
  Set-Note $s.Range('F5:F11')
  $w = @(58, 12, 11, 52, 3, 48); for ($i = 0; $i -lt $w.Count; $i++) { $s.Columns.Item($i + 1).ColumnWidth = $w[$i] }

  function Format-Sheet($ws) { $ws.Columns.Item(1).ColumnWidth = 50; $ws.Columns.Item(2).ColumnWidth = 18; $ws.Columns.Item(3).ColumnWidth = 18; $ws.Columns.Item(4).ColumnWidth = 60 }

  # ---------- Værelse ----------
  $v = Add-Sheet $wb 'Værelse'
  $v.Move($wb.Worksheets.Item('Vejledning').Next) | Out-Null; $v = $wb.Worksheets.Item('Værelse')
  Set-Title $v 'Værelse' 'Du bor selv i boligen og lejer et værelse ud i 4 måneder eller mere.'
  Set-Section $v.Range('A4:D4') 'Din bolig og udlejningen'
  Set-Row $v 5 'Boligform' 'Ejer' '' 'Ejer eller Lejer eller andelshaver' -IsInput -noteCol 'D'
  Set-Row $v 6 'Ejendomsværdi (kr.) – kun ejere' 3000000 $NF_KR 'Fra ejendomsvurderingen eller skattebilletten' -IsInput -noteCol 'D'
  Set-Row $v 7 'Årlig husleje eller boligafgift (kr.) – kun lejere og andelshavere' 0 $NF_KR '' -IsInput -noteCol 'D'
  Set-Row $v 8 'Husleje fra lejeren pr. måned (kr.)' 4500 $NF_KR 'Inkl. eventuel betaling for el, vand og varme' -IsInput -noteCol 'D'
  Set-Row $v 9 'Måneder udlejet i året' 12 '0' '' -IsInput -noteCol 'D'
  Set-Row $v 10 'Din marginalskat på kapitalindkomst' 0.37 $NF_PCT 'Ca. 37 % for de fleste. Op til ca. 42 % ved stor positiv kapitalindkomst' -IsInput -noteCol 'D'
  Add-ListValidation $v.Range('B5') '=Satser!$F$5:$F$6'
  Set-Section $v.Range('A12:D12') 'Faktiske udgifter (bruges ved regnskabsmæssig opgørelse)'
  Set-Row $v 13 'Lejerens andel af el, vand og varme pr. år (kr.)' 9000 $NF_KR '' -IsInput -noteCol 'D'
  Set-Row $v 14 'Vedligeholdelse og afskrivning af møbler pr. år (kr.)' 2000 $NF_KR '' -IsInput -noteCol 'D'
  Set-Row $v 15 'Annoncer og andre udgifter pr. år (kr.)' 500 $NF_KR '' -IsInput -noteCol 'D'
  Set-Row $v 16 'Andel af grundskyld pr. år (kr.)' 0 $NF_KR 'Kun hvis mindst 10 % af boligen lejes ud' -IsInput -noteCol 'D'
  Set-Section $v.Range('A18:D18') 'Ejendomsværdiskat (kun ejere)'
  Set-Row $v 19 'Din ejendomsværdiskat pr. år (kr.)' 9000 $NF_KR 'Fra skattebilletten' -IsInput -noteCol 'D'
  Set-Row $v 20 'Udlejet andel af boligen' 0.15 $NF_PCT 'Værelsets andel af boligens areal (inkl. andel af fællesrum, hvis lejeren bruger dem)' -IsInput -noteCol 'D'

  Set-Section $v.Range('A22:D22') 'Resultat'
  $v.Range('B23').Value2 = 'Bundfradrag'; $v.Range('C23').Value2 = 'Regnskabsmæssig'; $v.Range('A23').Value2 = 'Pr. år'; Set-Header $v.Range('A23:D23')
  $v.Range('A24').Value2 = 'Lejeindtægt'; $v.Range('B24:C24').Formula = '=$B$8*$B$9'
  $v.Range('A25').Value2 = 'Fradrag'
  $v.Range('B25').Formula = '=IF($B$5="Ejer",MAX(Satser!$B$6,Satser!$B$5*$B$6),Satser!$B$7*$B$7)'
  $v.Range('C25').Formula = '=SUM($B$13:$B$16)'
  $v.Range('A26').Value2 = 'Skattepligtigt beløb'; $v.Range('B26:C26').Formula = '=MAX(0,B24-B25)'
  $v.Range('A27').Value2 = 'Skat'; $v.Range('B27:C27').Formula = '=B26*$B$10'
  $v.Range('A28').Value2 = 'Dine udgifter'; $v.Range('B28:C28').Formula = '=$C$25'
  $v.Range('A29').Value2 = 'Sparet ejendomsværdiskat (skøn)'; $v.Range('B29:C29').Formula = '=IF($B$5="Ejer",$B$19*$B$20*$B$9/12,0)'
  $v.Range('A30').Value2 = 'Tilbage efter skat og udgifter'; $v.Range('B30:C30').Formula = '=B24-B27-B28+B29'
  $v.Range('A31').Value2 = 'Pr. måned'; $v.Range('B31:C31').Formula = '=B30/12'
  $v.Range('B24:C31').NumberFormat = $NF_KR
  $v.Range('A30:C30').Borders.Item(8).LineStyle = 1; Set-Result $v.Range('B30:C31')
  $v.Range('D25').Value2 = 'Bundfradrag: 1⅓ % af ejendomsværdien (mindst 24.000 kr.) eller 2/3 af husleje/boligafgift'; Set-Note $v.Range('D25')
  $v.Range('D29').Value2 = 'Udlejet andel × måneder. Tjek med Skattestyrelsen, hvordan det opgøres for din bolig'; Set-Note $v.Range('D29')
  Set-Row $v 33 'Mindst skat med' '=IF(B27<=C27,"Bundfradrag","Regnskabsmæssig opgørelse")' '' 'Vælger du regnskabsmæssig opgørelse, kan du ikke senere gå tilbage til bundfradraget' -noteCol 'D'
  Set-Row $v 34 'Forskel i skat pr. år' '=ABS(B27-C27)' $NF_KR '' -noteCol 'D'
  Set-Result $v.Range('B33:B34')
  Format-Sheet $v

  # ---------- Korttid ----------
  $k = Add-Sheet $wb 'Korttid'
  $k.Move($wb.Worksheets.Item('Værelse').Next) | Out-Null; $k = $wb.Worksheets.Item('Korttid')
  Set-Title $k 'Korttid' 'Udlejning af din egen helårsbolig eller dit sommerhus i mindre end 4 måneder ad gangen.'
  Set-Section $k.Range('A4:D4') 'Udlejningen'
  Set-Row $k 5 'Type' 'Helårsbolig via platform med indberetning' '' 'Fx Airbnb, der indberetter til Skattestyrelsen' -IsInput -noteCol 'D'
  Set-Row $k 6 'Lejeindtægt pr. år efter platformens gebyr (kr.)' 45000 $NF_KR 'Det beløb, du får udbetalt' -IsInput -noteCol 'D'
  Set-Row $k 7 'Ekstra udgifter pr. år (kr.)' 6000 $NF_KR 'Fx rengøring og forbrug. Kan ikke trækkes fra ved bundfradraget' -IsInput -noteCol 'D'
  Set-Row $k 8 'Din marginalskat på kapitalindkomst' 0.37 $NF_PCT 'Ca. 37 % for de fleste' -IsInput -noteCol 'D'
  Add-ListValidation $k.Range('B5') '=Satser!$F$8:$F$11'
  Set-Section $k.Range('A10:D10') 'Resultat pr. år'
  Set-Row $k 11 'Bundfradrag' '=INDEX(Satser!$B$8:$B$11,MATCH(B5,Satser!$F$8:$F$11,0))' $NF_KR '' -noteCol 'D'
  Set-Row $k 12 'Beløb over bundfradraget' '=MAX(0,B6-B11)' $NF_KR '' -noteCol 'D'
  Set-Row $k 13 'Skattepligtigt beløb' '=B12*Satser!$B$12' $NF_KR '60 % af beløbet over bundfradraget' -noteCol 'D'
  Set-Row $k 14 'Skat' '=B13*B8' $NF_KR '' -noteCol 'D'
  Set-Row $k 15 'Tilbage efter skat og udgifter' '=B6-B14-B7' $NF_KR '' -noteCol 'D'
  Set-Row $k 16 'Skat i procent af lejeindtægten' '=IF(B6=0,0,B14/B6)' $NF_PCT '' -noteCol 'D'
  Set-Result $k.Range('B14:B15')
  $k.Range('A18').Value2 = 'Bemærk: udlejer du både via en platform med indberetning og på anden vis, bruges fradraget først på platformsindtægten. Et loft på 70 udlejningsdage om året for hele helårsboliger ventes fra 2027.'
  Set-Note $k.Range('A18')
  Format-Sheet $k

  # ---------- Hel bolig ----------
  $hb = Add-Sheet $wb 'Hel bolig'
  $hb.Move($wb.Worksheets.Item('Korttid').Next) | Out-Null; $hb = $wb.Worksheets.Item('Hel bolig')
  Set-Title $hb 'Hel bolig' 'En bolig, du ikke selv bor i, udlejet i 12 måneder eller mere (erhvervsmæssig udlejning).'
  Set-Section $hb.Range('A4:D4') 'Køb og lån'
  Set-Row $hb 5 'Købspris inkl. handelsomkostninger (kr.)' 2500000 $NF_KR '' -IsInput -noteCol 'D'
  Set-Row $hb 6 'Lån (restgæld) (kr.)' 2000000 $NF_KR '' -IsInput -noteCol 'D'
  Set-Row $hb 7 'Rente på lånet pr. år inkl. bidrag' 0.045 '0.00%' '' -IsInput -noteCol 'D'
  Set-Row $hb 8 'Afdrag pr. år (kr.)' 40000 $NF_KR '0 ved afdragsfrihed' -IsInput -noteCol 'D'
  Set-Section $hb.Range('A10:D10') 'Lejeindtægt'
  Set-Row $hb 11 'Husleje pr. måned (kr.)' 12500 $NF_KR 'Ekskl. a conto forbrug' -IsInput -noteCol 'D'
  Set-Row $hb 12 'Måneder med lejer pr. år' 11.5 '0.0' 'Træk tomgang mellem lejere fra' -IsInput -noteCol 'D'
  Set-Section $hb.Range('A14:D14') 'Udgifter pr. år (fradragsberettigede)'
  Set-Row $hb 15 'Ejendomsskat og grundskyld' 6000 $NF_KR '' -IsInput -noteCol 'D'
  Set-Row $hb 16 'Ejerforening eller grundejerforening' 18000 $NF_KR '' -IsInput -noteCol 'D'
  Set-Row $hb 17 'Forsikring' 2500 $NF_KR '' -IsInput -noteCol 'D'
  Set-Row $hb 18 'Vedligeholdelse' 15000 $NF_KR 'Ikke forbedringer' -IsInput -noteCol 'D'
  Set-Row $hb 19 'Administration og revisor' 6000 $NF_KR '' -IsInput -noteCol 'D'
  Set-Row $hb 20 'Andre udgifter' 0 $NF_KR 'Fx vand, renovation, skorstensfejer' -IsInput -noteCol 'D'
  Set-Section $hb.Range('A22:D22') 'Skat og værdi'
  Set-Row $hb 23 'Din marginalskat på personlig indkomst (efter AM-bidrag)' 0.38 $NF_PCT 'Ca. 38 % uden topskat, ca. 53 % med' -IsInput -noteCol 'D'
  Set-Row $hb 24 'Skatteværdi af rentefradrag' 0.33 $NF_PCT 'Ca. 33 % af de første 50.000 kr. negativ kapitalindkomst, ca. 25 % af resten' -IsInput -noteCol 'D'
  Set-Row $hb 25 'Forventet prisstigning pr. år' 0.02 $NF_PCT 'Kun til afkast inkl. værdistigning. Beskattes først ved salg' -IsInput -noteCol 'D'

  Set-Section $hb.Range('A27:D27') 'Resultat'
  $hb.Range('B28').Value2 = 'Pr. år'; $hb.Range('C28').Value2 = 'Pr. måned'; $hb.Range('A28').Value2 = 'Post'; Set-Header $hb.Range('A28:D28')
  $lines = @(
    @('Lejeindtægt', '=B11*B12', ''),
    @('Driftsudgifter', '=-SUM(B15:B20)', ''),
    @('Overskud af udlejning', '=B29+B30', 'Personlig indkomst'),
    @('AM-bidrag', '=-MAX(0,B31)*Satser!$B$13', '8 % af overskuddet'),
    @('Skat af overskud', '=-MAX(0,B31+B32)*B23', ''),
    @('Renter', '=-B6*B7', 'Negativ kapitalindkomst'),
    @('Skatteværdi af renter', '=-B34*B24', ''),
    @('Pengestrøm før afdrag', '=SUM(B31:B35)', 'Det, du tjener efter skat, inkl. den del, der bruges på afdrag'),
    @('Afdrag', '=-B8', 'Opsparing i boligen, ikke en udgift'),
    @('Pengestrøm efter afdrag', '=B36+B37', 'Det, der er tilbage på kontoen')
  )
  for ($i = 0; $i -lt $lines.Count; $i++) { $r = 29 + $i; $hb.Range("A$r").Value2 = $lines[$i][0]; $hb.Range("B$r").Formula = $lines[$i][1]; $hb.Range("C$r").Formula = "=B$r/12"; $hb.Range("D$r").Value2 = $lines[$i][2] }
  $hb.Range('B29:C38').NumberFormat = $NF_KR; Set-Note $hb.Range('D29:D38')
  $hb.Range('A36:C36,A38:C38').Font.Bold = $true; $hb.Range('A36:D36').Borders.Item(8).LineStyle = 1
  Set-Result $hb.Range('B38:C38')
  Set-Row $hb 40 'Egenkapital (kr.)' '=B5-B6' $NF_KR '' -noteCol 'D'
  Set-Row $hb 41 'Afkast af egenkapital, kontant' '=IF(B40<=0,0,B38/B40)' $NF_PCT 'Pengestrøm efter afdrag / egenkapital' -noteCol 'D'
  Set-Row $hb 42 'Afkast inkl. afdrag' '=IF(B40<=0,0,B36/B40)' $NF_PCT 'Pengestrøm før afdrag / egenkapital' -noteCol 'D'
  Set-Row $hb 43 'Afkast inkl. afdrag og værdistigning' '=IF(B40<=0,0,(B36+B5*B25)/B40)' $NF_PCT 'Før skat af en eventuel avance ved salg' -noteCol 'D'
  Set-Row $hb 44 'Bruttoforrentning' '=IF(B5=0,0,(B29+B30)/B5)' $NF_PCT 'Overskud før renter og skat / købspris' -noteCol 'D'
  Set-Result $hb.Range('B41:B43')
  $hb.Range('A46').Value2 = 'Underskud: giver udlejningen underskud, kan du som udgangspunkt modregne det i anden indkomst. Modellen viser kun skat af overskud – tal med en revisor ved underskud og om virksomhedsordningen.'
  Set-Note $hb.Range('A46')
  Format-Sheet $hb; $hb.Columns.Item(1).ColumnWidth = 56

  Finish-Workbook $ctx $Out
  $errs = Get-FormulaErrors $wb; "errors: $($errs.Count)"; $errs | Select-Object -First 10
  "--- Værelse"; foreach ($r in 24..34) { "{0,-40} {1,12} {2,12}" -f $v.Range("A$r").Text, $v.Range("B$r").Text, $v.Range("C$r").Text }
  "--- Korttid"; foreach ($r in 11..16) { "{0,-40} {1,12}" -f $k.Range("A$r").Text, $k.Range("B$r").Text }
  "--- Hel bolig"; foreach ($r in 29..44) { "{0,-40} {1,12} {2,10}" -f $hb.Range("A$r").Text, $hb.Range("B$r").Text, $hb.Range("C$r").Text }
  "saved $Out"
} finally { Close-Workbook $ctx }
