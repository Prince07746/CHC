# Recalculates the CRM in Excel (read-only) and exports Church ID, Lead Score and Lead Priority to data/exports/priorities.csv
$Path = (Get-ChildItem (Join-Path $PSScriptRoot "..\output") -Filter "The Holy Supper*International Church CRM.xlsx" | Select-Object -First 1).FullName
$out = Join-Path $PSScriptRoot "..\data\exports\priorities.csv"
$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false; $xl.DisplayAlerts = $false
try {
    $wb = $xl.Workbooks.Open($Path, 0, $true)
    $xl.CalculateFull()
    $ws = $wb.Worksheets.Item("Church Database")
    $hdr = $ws.Range("A1").Resize(1, $ws.UsedRange.Columns.Count).Value2
    $cols = @{}
    for ($c = 1; $c -le $hdr.GetLength(1); $c++) { $cols[[string]$hdr[1, $c]] = $c }
    $n = $ws.UsedRange.Rows.Count
    $ids = $ws.Range($ws.Cells(2, 1), $ws.Cells($n, 1)).Value2
    $sc = $ws.Range($ws.Cells(2, $cols["Lead Score"]), $ws.Cells($n, $cols["Lead Score"])).Value2
    $pr = $ws.Range($ws.Cells(2, $cols["Lead Priority"]), $ws.Cells($n, $cols["Lead Priority"])).Value2
    $lines = New-Object System.Collections.Generic.List[string]
    $lines.Add("Church ID,Lead Score,Lead Priority")
    for ($i = 1; $i -le $n - 1; $i++) { if ($ids[$i, 1]) { $lines.Add("$($ids[$i,1]),$($sc[$i,1]),$($pr[$i,1])") } }
    [IO.File]::WriteAllLines($out, $lines)
    "exported $($lines.Count - 1) rows to $out"
    $wb.Close($false)
} finally { $xl.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl) }
