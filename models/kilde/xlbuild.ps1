# Shared helpers for building Regnestykket models with Excel COM (Windows PowerShell).
# Style matches the existing models: Arial 10, navy #1F3A5F, yellow inputs (#FFF2CC) with blue text.
# Dot-source this file:  . "$PSScriptRoot\xlbuild.ps1"

function RGB([string]$hex) {
  $h = $hex.TrimStart('#')
  $r = [Convert]::ToInt32($h.Substring(0,2),16); $g = [Convert]::ToInt32($h.Substring(2,2),16); $b = [Convert]::ToInt32($h.Substring(4,2),16)
  return $r + 256*$g + 65536*$b   # Excel stores colours as BGR
}
$script:NAVY = RGB '1F3A5F'; $script:YELLOW = RGB 'FFF2CC'; $script:BLUE = RGB '0000FF'
$script:GREY = RGB '5A6672'; $script:SECTION = RGB 'E9EDF2'; $script:WHITE = RGB 'FFFFFF'
$script:GREEN = RGB '008000'; $script:RESULT = RGB 'DDEBF7'; $script:BORDER = RGB 'BFC7D1'
$script:NF_KR = '#,##0;[Red]-#,##0;-'
$script:NF_KR2 = '#,##0.00;[Red]-#,##0.00;-'
$script:NF_PCT = '0.0%'
$script:NF_DATE = 'dd-mm-yyyy'
$script:NF_MONTH = 'mmm yyyy'

function Col([int]$n) { $s = ''; while ($n -gt 0) { $m = ($n - 1) % 26; $s = [char](65 + $m) + $s; $n = [int][Math]::Floor(($n - 1) / 26) }; return $s }

function New-Workbook {
  $xl = New-Object -ComObject Excel.Application
  $xl.Visible = $false; $xl.DisplayAlerts = $false; $xl.ScreenUpdating = $false
  $wb = $xl.Workbooks.Add()
  while ($wb.Worksheets.Count -gt 1) { $wb.Worksheets.Item($wb.Worksheets.Count).Delete() }
  $wb.Worksheets.Item(1).Name = 'Vejledning'
  $wb.Styles.Item('Normal').Font.Name = 'Arial'
  $wb.Styles.Item('Normal').Font.Size = 10
  $xl.Calculation = -4135   # manual while building
  return @{ App = $xl; Book = $wb }
}

function Add-Sheet($wb, [string]$name) {
  $ws = $wb.Worksheets.Add([Type]::Missing, $wb.Worksheets.Item($wb.Worksheets.Count))
  $ws.Name = $name
  return $ws
}

function Set-Title($ws, [string]$title, [string]$subtitle) {
  $c = $ws.Range('A1'); $c.Value2 = $title; $c.Font.Bold = $true; $c.Font.Size = 16; $c.Font.Color = $NAVY
  if ($subtitle) { $c = $ws.Range('A2'); $c.Value2 = $subtitle; $c.Font.Color = $GREY }
}
function Set-Section($rng, [string]$text) {
  $rng.Cells.Item(1,1).Value2 = $text
  $rng.Interior.Color = $SECTION; $rng.Font.Bold = $true; $rng.Font.Color = $NAVY
}
function Set-Header($rng) {
  $rng.Interior.Color = $NAVY; $rng.Font.Color = $WHITE; $rng.Font.Bold = $true
  $rng.WrapText = $true; $rng.VerticalAlignment = -4108
}
function Set-Input($rng) {
  $rng.Interior.Color = $YELLOW; $rng.Font.Color = $BLUE
  $rng.Borders.LineStyle = 1; $rng.Borders.Color = $BORDER
}
function Set-Result($rng) { $rng.Interior.Color = $RESULT; $rng.Font.Bold = $true }
function Set-Note($rng) { $rng.Font.Color = $GREY; $rng.Font.Size = 9 }
function Set-Link($rng) { $rng.Font.Color = $GREEN }

# Writes a label/value/note row. $value starting with '=' becomes a formula.
function Set-Row($ws, [int]$r, [string]$label, $value, [string]$nf, [string]$note, [switch]$IsInput, [string]$col = 'B', [string]$noteCol = 'C') {
  $ws.Range("A$r").Value2 = $label
  $cell = $ws.Range("$col$r")
  if ($value -is [string] -and $value.StartsWith('=')) { $cell.Formula = $value } elseif ($null -ne $value) { $v = $value; if ($v -is [psobject]) { $v = $v.PSObject.BaseObject }; if ($v -is [string]) { $cell.Value2 = [string]$v } else { $cell.Formula = [string]$v } }
  if ($nf) { $cell.NumberFormat = $nf }
  if ($IsInput) { Set-Input $cell }
  if ($note) { $ws.Range("$noteCol$r").Value2 = $note; Set-Note $ws.Range("$noteCol$r") }
}

function Add-ListValidation($rng, [string]$list) {
  $rng.Validation.Delete()
  $rng.Validation.Add(3, 1, 1, $list) | Out-Null   # xlValidateList, alert stop
  $rng.Validation.IgnoreBlank = $true
}
function Add-NumberValidation($rng, [double]$min, [double]$max, [string]$msg) {
  $rng.Validation.Delete()
  $rng.Validation.Add(2, 1, 1, "$min", "$max") | Out-Null   # xlValidateDecimal, between
  $rng.Validation.ErrorMessage = $msg
}

# Guide sheet. $sections = ordered list of @{ Title='...'; Rows=@(,@('A','B'), ...) }
function Write-Guide($ws, [string]$title, [string]$subtitle, $sections) {
  Set-Title $ws $title $subtitle
  $ws.Columns.Item(1).ColumnWidth = 22; $ws.Columns.Item(2).ColumnWidth = 104
  $r = 4
  foreach ($s in $sections) {
    $c = $ws.Range("A$r"); $c.Value2 = $s.Title; $c.Font.Bold = $true; $c.Font.Size = 12; $c.Font.Color = $NAVY
    $r++
    foreach ($row in $s.Rows) {
      $ws.Range("A$r").Value2 = $row[0]; $ws.Range("A$r").Font.Bold = $true
      $ws.Range("B$r").Value2 = $row[1]; $ws.Range("B$r").WrapText = $true
      $ws.Range("A${r}:B$r").VerticalAlignment = -4160
      if ($row[0] -eq 'INPUT') { Set-Input $ws.Range("A$r") }
      if ($row[0] -eq 'Grøn') { $ws.Range("A$r").Font.Color = $GREEN }
      if ($row[0] -eq 'Resultat') { Set-Result $ws.Range("A$r") }
      $r++
    }
    $r++
  }
}

function Get-ColourRows {
  return @(
    ,@('INPUT', 'Gule felter med blå tekst: her indtaster du. Alt andet beregnes automatisk.')
    ,@('Sort', 'Sort tekst er formler.')
    ,@('Grøn', 'Grøn tekst er tal hentet direkte fra et andet ark.')
    ,@('Resultat', 'Lyseblå felter med fed skrift er de vigtigste resultater.')
  )
}

function Finish-Workbook($ctx, [string]$path) {
  $xl = $ctx.App; $wb = $ctx.Book
  $xl.Calculation = -4105   # automatic
  $xl.CalculateFull()
  foreach ($ws in $wb.Worksheets) {
    $ws.PageSetup.Orientation = 2
    $ws.PageSetup.Zoom = $false; $ws.PageSetup.FitToPagesWide = 1; $ws.PageSetup.FitToPagesTall = $false
  }
  $wb.Worksheets.Item(1).Activate()
  $xl.ScreenUpdating = $true
  if (Test-Path $path) { Remove-Item $path -Force }
  $wb.SaveAs($path, 51)   # xlOpenXMLWorkbook
}

function Close-Workbook($ctx) {
  try { $ctx.Book.Close($false) } catch {}
  $ctx.App.Quit()
  [void][Runtime.InteropServices.Marshal]::ReleaseComObject($ctx.App)
  [GC]::Collect(); [GC]::WaitForPendingFinalizers()
}

# Lists every formula error in the workbook (returns strings like "Ark!A1: #VALUE!").
function Get-FormulaErrors($wb) {
  $errs = @()
  foreach ($ws in $wb.Worksheets) {
    try { $cells = $ws.UsedRange.SpecialCells(-4123, 16) } catch { continue }   # formulas that return errors
    foreach ($c in $cells.Cells) { $errs += "$($ws.Name)!$($c.Address(0,0)): $($c.Text)" }
  }
  return $errs
}
