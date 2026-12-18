<#
.SYNOPSIS
  Recalculate and verify the finished workbook in Microsoft Excel.

.DESCRIPTION
  Opens Northwind_Sales_Analytics.xlsx in Excel (Windows + Microsoft 365
  or Excel 2021+, as required for XLOOKUP), runs Refresh All, performs a
  full calculation, then checks:
    * KPI totals on the dashboard,
    * the interactive KPI category filter (Beverages and back to All),
    * the Data Validation sheet (must be all PASS),
    * pivot table / chart counts,
    * a scan for formula error cells (#VALUE!, #REF!, ...).
  The workbook is saved afterwards so cached values are stored in the
  file.  Exits non-zero when any check fails.

.EXAMPLE
  powershell -ExecutionPolicy Bypass -File scripts\verify_with_excel.ps1
#>
param(
    [string]$Path = (Join-Path $PSScriptRoot "..\Northwind_Sales_Analytics.xlsx")
)

$ErrorActionPreference = "Stop"
$failures = @()
function Assert-Close([string]$Name, [double]$Actual, [double]$Expected, [double]$Tol = 0.01) {
    if ([Math]::Abs($Actual - $Expected) -le $Tol) {
        Write-Output "[PASS] $Name = $Actual"
    } else {
        Write-Output "[FAIL] $Name = $Actual (expected $Expected)"
        $script:failures += $Name
    }
}

$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false
try {
    $wb = $excel.Workbooks.Open($Path, 0, $false)
    $wb.RefreshAll()
    $excel.CalculateFull()

    $pivotCount = 0; $chartCount = 0
    foreach ($ws in $wb.Worksheets) {
        try { $pivotCount += $ws.PivotTables().Count } catch {}
        try { $chartCount += $ws.ChartObjects().Count } catch {}
    }
    Write-Output "PivotTables=$pivotCount Charts=$chartCount"
    if ($pivotCount -ne 7) { $failures += "pivot count" }
    if ($chartCount -ne 12) { $failures += "chart count" }

    $dash = $wb.Worksheets.Item("Dashboard")
    Assert-Close "KPI net sales (All)" $dash.Range("B6").Value2 1265793.03828717
    Assert-Close "KPI distinct orders (All)" $dash.Range("F6").Value2 830
    Assert-Close "KPI distinct customers (All)" $dash.Range("J6").Value2 89
    Assert-Close "KPI avg order value (All)" $dash.Range("N6").Value2 1525.05185335804

    # Interactive filter: KPIs must follow the selected category.
    $dash.Range("E4").Value2 = "Beverages"
    $excel.CalculateFull()
    Assert-Close "KPI net sales (Beverages)" $dash.Range("B6").Value2 267868.179743719
    Assert-Close "KPI distinct orders (Beverages)" $dash.Range("F6").Value2 354
    Assert-Close "KPI distinct customers (Beverages)" $dash.Range("J6").Value2 83
    $dash.Range("E4").Value2 = "All"
    $excel.CalculateFull()
    Assert-Close "KPI net sales (reset to All)" $dash.Range("B6").Value2 1265793.03828717

    $dv = @($wb.Worksheets.Item("Data Validation").Range("B11:B17").Value2)
    $dvFlat = ($dv | ForEach-Object { $_ }) -join ","
    if ($dvFlat -eq "PASS,PASS,PASS,PASS,PASS,PASS,PASS") {
        Write-Output "[PASS] Data Validation sheet: $dvFlat"
    } else {
        Write-Output "[FAIL] Data Validation sheet: $dvFlat"
        $failures += "data validation"
    }

    # Formula error scan (xlErr = 16 in SpecialCells type mask).
    $errCount = 0
    foreach ($ws in $wb.Worksheets) {
        try {
            $cells = $ws.UsedRange.SpecialCells([Microsoft.Office.Interop.Excel.XlCellType]::xlCellTypeFormulas, 16)
            if ($null -ne $cells) { $errCount += $cells.Count }
        } catch {}
    }
    if ($errCount -eq 0) {
        Write-Output "[PASS] no formula error cells"
    } else {
        Write-Output "[FAIL] formula error cells: $errCount"
        $failures += "formula errors"
    }

    $wb.Save()
    Write-Output "Saved with refreshed caches: $Path"
    $wb.Close($false)

    # Strip the absolute save path / user name Excel embeds on save.
    $scrub = Join-Path $PSScriptRoot "scrub_paths.py"
    if (Get-Command python -ErrorAction SilentlyContinue) {
        python $scrub $Path
    } else {
        Write-Output "NOTE: python not found - run scripts\scrub_paths.py manually."
    }
} finally {
    $excel.Quit()
}

if ($failures.Count -gt 0) {
    Write-Output "`nFAILED: $($failures -join '; ')"
    exit 1
}
Write-Output "`nAll Excel checks passed."
exit 0
