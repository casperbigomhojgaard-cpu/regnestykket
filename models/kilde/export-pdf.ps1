param([string]$File, [string[]]$Sheets, [string]$OutDir)
# Exports selected sheets of a workbook to one PDF per sheet (for visual checks).
$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false; $xl.DisplayAlerts = $false
try {
  $wb = $xl.Workbooks.Open($File, 0, $true)
  New-Item -ItemType Directory -Force $OutDir | Out-Null
  foreach ($s in $Sheets) {
    $ws = $wb.Worksheets.Item($s)
    $out = Join-Path $OutDir (([IO.Path]::GetFileNameWithoutExtension($File)) + '-' + ($s -replace '[^\w]', '_') + '.pdf')
    $ws.ExportAsFixedFormat(0, $out)
    $out
  }
  $wb.Close($false)
} finally { $xl.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl) }
