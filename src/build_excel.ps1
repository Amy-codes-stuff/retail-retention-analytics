# Builds excel/Retail_KPI_Report.xlsx from outputs/*.csv (needs Microsoft Excel).
param([string]$Out)
$root = Split-Path $PSScriptRoot -Parent
if (-not $Out) { $Out = Join-Path $root 'excel\Retail_KPI_Report.xlsx' }
$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false; $xl.DisplayAlerts = $false
$wb = $xl.Workbooks.Add()

function Add-DataSheet($name, $rows) {
    $s = $wb.Worksheets.Add([Type]::Missing, $wb.Worksheets.Item($wb.Worksheets.Count))
    $s.Name = $name
    $cols = @($rows[0].PSObject.Properties.Name)
    $data = New-Object 'object[,]' ($rows.Count + 1), $cols.Count
    for ($c = 0; $c -lt $cols.Count; $c++) { $data[0, $c] = $cols[$c] }
    for ($r = 0; $r -lt $rows.Count; $r++) {
        for ($c = 0; $c -lt $cols.Count; $c++) {
            $v = $rows[$r].($cols[$c]); $n = 0.0
            if ($cols[$c] -ne 'stock_code' -and [double]::TryParse($v, [Globalization.NumberStyles]::Float, [Globalization.CultureInfo]::InvariantCulture, [ref]$n)) { $data[($r + 1), $c] = $n }
            else { $data[($r + 1), $c] = [string]$v }
        }
    }
    if ($cols -contains 'stock_code') { $s.Columns.Item(1).NumberFormat = '@' }
    $s.Range($s.Cells.Item(1, 1), $s.Cells.Item($rows.Count + 1, $cols.Count)).Value2 = $data
    $s.Rows.Item(1).Font.Bold = $true
    $s.Columns.AutoFit() | Out-Null
    return $s
}
function Add-Chart($sheet, $type, $title, $x, $y, $left) {
    $ch = $sheet.ChartObjects().Add($left, 20, 620, 320).Chart
    $ch.ChartType = $type
    while ($ch.SeriesCollection().Count) { $ch.SeriesCollection(1).Delete() }
    $se = $ch.SeriesCollection().NewSeries()
    $se.XValues = $sheet.Range($x); $se.Values = $sheet.Range($y)
    $ch.HasTitle = $true; $ch.ChartTitle.Text = $title; $ch.HasLegend = $false
}
$csv = { param($n) @(Import-Csv (Join-Path $root "outputs\$n.csv") -Encoding UTF8) }

$monthly = & $csv 'monthly_kpis'
$m = Add-DataSheet 'Monthly' $monthly
$end = $monthly.Count + 1
$m.Range("B2:C$end").NumberFormat = '#,##0'; $m.Range("F2:F$end").NumberFormat = '#,##0.00'
Add-Chart $m 4 'Net revenue by month (GBP), December 2011 is partial' "A2:A$end" "B2:B$end" 480

$seg = & $csv 'segments'
$g = Add-DataSheet 'Segments' $seg
$se = $seg.Count + 1
$g.Range("C2:C$se").NumberFormat = '#,##0'
Add-Chart $g 57 'Net revenue by customer segment (GBP)' "A2:A$se" "C2:C$se" 560

$cust = & $csv 'customers'
$c = Add-DataSheet 'Customers' $cust
$c.Range("D:D").NumberFormat = '#,##0'

# cohort retention as a heat map
$coh = & $csv 'cohort_retention'
$h = $wb.Worksheets.Add([Type]::Missing, $wb.Worksheets.Item($wb.Worksheets.Count)); $h.Name = 'Retention'
$cohorts = @($coh.cohort | Sort-Object -Unique)
$max = ($coh | ForEach-Object { [int]$_.months_since } | Measure-Object -Maximum).Maximum
$h.Cells.Item(1, 1).Value2 = 'Cohort (month of first order) / months since'
for ($k = 0; $k -le $max; $k++) { $h.Cells.Item(1, $k + 2).Value2 = $k }
for ($i = 0; $i -lt $cohorts.Count; $i++) { $h.Cells.Item($i + 2, 1).NumberFormat = '@'; $h.Cells.Item($i + 2, 1).Value2 = $cohorts[$i].Substring(0, 7) }
foreach ($row in $coh) {
    $h.Cells.Item([array]::IndexOf($cohorts, $row.cohort) + 2, [int]$row.months_since + 2).Value2 = [double]$row.retention_pct / 100
}
$grid = $h.Range($h.Cells.Item(2, 3), $h.Cells.Item($cohorts.Count + 1, $max + 2))
$h.Range($h.Cells.Item(2, 2), $h.Cells.Item($cohorts.Count + 1, $max + 2)).NumberFormat = '0%'
$grid.FormatConditions.AddColorScale(2) | Out-Null
$grid.FormatConditions.Item(1).ColorScaleCriteria.Item(1).FormatColor.Color = 16777215
$grid.FormatConditions.Item(1).ColorScaleCriteria.Item(2).FormatColor.Color = 12419407
$h.Rows.Item(1).Font.Bold = $true; $h.Columns.Item(1).ColumnWidth = 44

$prod = @(& $csv 'products' | Select-Object -First 25)
$p = Add-DataSheet 'Top products' $prod
$p.Range("C2:D26").NumberFormat = '#,##0'
$null = Add-DataSheet 'Countries' (& $csv 'countries')
$wb.Worksheets.Item('Countries').Range("B:B").NumberFormat = '#,##0'

$s = $wb.Worksheets.Item(1); $s.Name = 'Summary'
$s.Cells.Item(1, 1).Value2 = 'Retail business performance, Dec 2009 to 9 Dec 2011'
$s.Cells.Item(1, 1).Font.Size = 16; $s.Cells.Item(1, 1).Font.Bold = $true
$last = $cust.Count + 1
$kpis = @(
    @('Net revenue (GBP)', "=SUM(Monthly!B2:B$end)", '#,##0'),
    @('Returns (GBP)', "=SUM(Monthly!C2:C$end)", '#,##0'),
    @('Orders', "=SUM(Monthly!D2:D$end)", '#,##0'),
    @('Average order value (GBP)', '=B3/B5', '#,##0.00'),
    @('Identified customers', "=COUNTA(Customers!A2:A$last)", '#,##0'),
    @('Repeat customer rate', "=COUNTIF(Customers!C2:C$last,"">1"")/B7", '0.0%'),
    @('Churn rate (no order in 90 days)', "=COUNTIF(Customers!E2:E$last,""Churned"")/B7", '0.0%'),
    @('Revenue growth, Jan-Nov 2011 vs 2010', '=SUMIFS(Monthly!B:B,Monthly!A:A,">="&DATE(2011,1,1),Monthly!A:A,"<"&DATE(2011,12,1))/SUMIFS(Monthly!B:B,Monthly!A:A,">="&DATE(2010,1,1),Monthly!A:A,"<"&DATE(2010,12,1))-1', '0.0%'))
for ($i = 0; $i -lt $kpis.Count; $i++) {
    $s.Cells.Item($i + 3, 1).Value2 = $kpis[$i][0]
    $s.Cells.Item($i + 3, 2).Formula = $kpis[$i][1]
    $s.Cells.Item($i + 3, 2).NumberFormat = $kpis[$i][2]
}
$s.Columns.Item(1).ColumnWidth = 40; $s.Columns.Item(2).ColumnWidth = 18
$xl.Calculate()
for ($i = 3; $i -le 10; $i++) { "{0}: {1}" -f $s.Cells.Item($i, 1).Text, $s.Cells.Item($i, 2).Text }
$s.Activate()
$wb.SaveAs($Out, 51); $wb.Close($false); $xl.Quit()
