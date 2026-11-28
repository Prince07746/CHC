# Opens the CRM in Microsoft Excel (read-only), recalculates and reports any formula error cells.
# Uses SpecialCells so it stays fast on large sheets (thousands of rows).
param([string]$Path = "")
if (-not $Path) { $Path = (Get-ChildItem (Join-Path $PSScriptRoot "..\output") -Filter "The Holy Supper*International Church CRM.xlsx" | Select-Object -First 1).FullName }
$Path = (Resolve-Path $Path).Path
$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false; $xl.DisplayAlerts = $false
$xlFormulas = -4123; $xlErrors = 16
try {
    $wb = $xl.Workbooks.Open($Path, 0, $true)
    $xl.CalculateFull()
    $errors = @(); $formulas = 0
    foreach ($ws in $wb.Worksheets) {
        try { $formulas += $ws.UsedRange.SpecialCells($xlFormulas).Count } catch {}
        try {
            $bad = $ws.UsedRange.SpecialCells($xlFormulas, $xlErrors)
            foreach ($cell in $bad.Cells) {
                $errors += "$($ws.Name)!$($cell.Address($false,$false)) = $($cell.Text)  [$($cell.Formula)]"
                if ($errors.Count -ge 30) { break }
            }
        } catch {}
    }
    $d = $wb.Worksheets.Item("Dashboard")
    $kpi = for ($r = 4; $r -le 18; $r++) { "{0}: {1}" -f $d.Cells.Item($r, 2).Text, $d.Cells.Item($r, 3).Text }
    "sheets: " + (($wb.Worksheets | ForEach-Object { $_.Name }) -join ", ")
    "formulas: $formulas   errors: $($errors.Count)"
    $errors
    "--- KPIs"; $kpi
    $wb.Close($false)
} finally { $xl.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl) }
