# Where Excel puts a chart's category labels, for chartlabels.test.js: in an invisible Excel, a new workbook with a
# small table on each sheet, some of it negative, and a chart of it (Shapes.AddChart2); each case one setting through
# the chart's object model: the category labels next to the axis (Excel's default), Low or High
# (Axis.TickLabelPosition), the category axis crossing elsewhere (the value axis's CrossesAt), a bar chart, all
# values below zero, and all above it. The workbook saved outside the repository, each sheet's chart part read back,
# and the workbook exported as a PDF (one page a sheet) for where the labels and the axis line are drawn.
# Only the Excel this script starts is used and quit. No keys sent, no setting changed.
# usage: pwsh tools/excel-compare/excel-chart-labels.ps1 <out.json> <folder for the saved workbook and PDF>
param([Parameter(Mandatory)][string]$Out, [Parameter(Mandatory)][string]$Books)
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.IO.Compression.FileSystem
New-Item -ItemType Directory -Force $Books | Out-Null
$Books = (Resolve-Path $Books).Path
$MIXED = @(@('Region', 'Sales', 'Cost'), @('North', '120', '80'), @('South', '-40', '70'), @('East', '140', '-30'), @('West', '-60', '45'))
$BELOW = @(@('Region', 'Sales', 'Cost'), @('North', '-120', '-80'), @('South', '-95', '-70'), @('East', '-140', '-90'), @('West', '-60', '-45'))
$ABOVE = @(@('Region', 'Sales', 'Cost'), @('North', '120', '80'), @('South', '95', '70'), @('East', '140', '90'), @('West', '60', '45'))
# (Each case: its table, the chart's type (51 clustered columns, 57 clustered bars), and the change made.)
$CASES = [ordered]@{
  'nextTo' = @($MIXED, 51, { param($ch) })
  'low' = @($MIXED, 51, { param($ch) $ch.Axes(1).TickLabelPosition = -4134 })
  'high' = @($MIXED, 51, { param($ch) $ch.Axes(1).TickLabelPosition = -4127 })
  'crossesAt' = @($MIXED, 51, { param($ch) $ch.Axes(2).CrossesAt = 50 })
  'bar' = @($MIXED, 57, { param($ch) })
  'barLow' = @($MIXED, 57, { param($ch) $ch.Axes(1).TickLabelPosition = -4134 })
  'below' = @($BELOW, 51, { param($ch) })
  'above' = @($ABOVE, 51, { param($ch) })
}
$x = New-Object -ComObject Excel.Application
$x.Visible = $false; $x.DisplayAlerts = $false
$read = [ordered]@{}
$scales = [ordered]@{}
try {
  $wb = $x.Workbooks.Add()
  $k = 0
  foreach ($name in $CASES.Keys) {
    $ws = if ($k -eq 0) { $wb.Worksheets.Item(1) } else { $wb.Worksheets.Add([Type]::Missing, $wb.Worksheets.Item($wb.Worksheets.Count)) }
    $ws.Name = $name
    $data, $type, $change = $CASES[$name]
    for ($r = 0; $r -lt $data.Count; $r++) { for ($c = 0; $c -lt 3; $c++) { $ws.Range("$([char](65 + $c))$($r + 1)").Formula = $data[$r][$c] } }
    [void]$ws.Range('A1:C5').Select()
    $ch = $ws.Shapes.AddChart2(-1, $type, 240, 15, 360, 216).Chart
    & $change $ch
    $v = $ch.Axes(2)
    $scales[$name] = [pscustomobject]@{ min = $v.MinimumScale; max = $v.MaximumScale; major = $v.MajorUnit; labels = $ch.Axes(1).TickLabelPosition }
    $ws.PageSetup.Orientation = 2
    $k++
  }
  $wb.Worksheets.Item(1).Activate()
  $file = Join-Path $Books 'chart-labels.xlsx'
  $pdf = Join-Path $Books 'chart-labels.pdf'
  foreach ($f in $file, $pdf) { if (Test-Path $f) { Remove-Item $f } }
  $wb.SaveAs($file, 51)
  $wb.ExportAsFixedFormat(0, $pdf)
  $wb.Close($false)
  $zip = [IO.Compression.ZipFile]::OpenRead($file)
  $i = 1
  foreach ($name in $CASES.Keys) {
    $s = New-Object IO.StreamReader($zip.GetEntry("xl/charts/chart$i.xml").Open()); $read[$name] = $s.ReadToEnd(); $s.Close()
    $i++
  }
  $zip.Dispose()
} finally { $x.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($x) }
[pscustomobject]@{ source = 'tools/excel-compare/excel-chart-labels.ps1: Excel 365, a chart of A1:C5 (Region, Sales, Cost) on each sheet, some values below zero, one setting each; saved; each chart part'; charts = $read; scales = $scales } | ConvertTo-Json -Depth 5 | Set-Content -Encoding utf8 $Out
'done'
