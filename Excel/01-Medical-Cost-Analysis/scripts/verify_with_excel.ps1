<#
.SYNOPSIS
  Recalculate and verify the finished workbook in Microsoft Excel.

.DESCRIPTION
  Opens Medical_Cost_Analysis.xlsx in Excel (Windows + Microsoft 365
  or Excel 2019+), runs Refresh All, performs a full calculation,
  then checks:
    * pivot table count (must be 4) and chart count (must be 3),
    * Dashboard KPI cards and headline-answer cards,
    * the Segment Explorer, by switching Dimension/Group
      (BMI Group/Over 30 -> Region/southeast -> Smoker/yes ->
      Children/2) and reading the live results back,
    * the Analysis reconciliation checks (every status PASS),
    * a scan for formula error cells (#VALUE!, #REF!, ...).
  The workbook is saved afterwards so cached values are stored in
  the file, then local save paths are scrubbed (scrub_paths.py).
  Exits non-zero when any check fails.

.EXAMPLE
  powershell -ExecutionPolicy Bypass -File scripts\verify_with_excel.ps1
#>
param(
    [string]$Path = (Join-Path $PSScriptRoot "..\Medical_Cost_Analysis.xlsx")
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
function Assert-Text([string]$Name, [string]$Actual, [string]$Expected) {
    if ($Actual -eq $Expected) {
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
    if ($pivotCount -ne 4) { $failures += "pivot count" }
    if ($chartCount -ne 3) { $failures += "chart count" }

    $dash = $wb.Worksheets.Item("Dashboard")
    Assert-Close "KPI records" $dash.Range("A6").Value2 1338
    Assert-Close "KPI total charges" $dash.Range("C6").Value2 17755824.99 0.05
    Assert-Close "KPI average charge" $dash.Range("E6").Value2 13270.42 0.01
    Assert-Close "KPI average BMI" $dash.Range("G6").Value2 30.6634 0.001
    Assert-Close "KPI smokers" $dash.Range("I6").Value2 274
    Assert-Close "KPI smoker+over30 avg" $dash.Range("K6").Value2 41692.81 0.01
    Assert-Close "Headline non-smoker avg" $dash.Range("A11").Value2 8434.27 0.01
    Assert-Close "Headline smoker avg" $dash.Range("E11").Value2 32050.23 0.01
    Assert-Close "Headline smoker+over30 avg" $dash.Range("I11").Value2 41692.81 0.01

    # Segment Explorer: defaults are BMI Group / Over 30.
    Assert-Close "Explorer default records (BMI Over 30)" $dash.Range("I16").Value2 705
    Assert-Close "Explorer default avg charges" $dash.Range("I19").Value2 15560.93 0.01
    Assert-Close "Explorer default avg BMI" $dash.Range("I20").Value2 35.28 0.01

    $dash.Range("A16").Value2 = "Region"
    $dash.Range("D16").Value2 = "southeast"
    $excel.CalculateFull()
    Assert-Close "Explorer region=southeast records" $dash.Range("I16").Value2 364
    Assert-Close "Explorer region=southeast avg charges" $dash.Range("I19").Value2 14735.41 0.01
    Assert-Close "Explorer region=southeast avg BMI" $dash.Range("I20").Value2 33.36 0.01
    Assert-Close "Explorer region=southeast smoker %" $dash.Range("I21").Value2 0.25 0.001

    $dash.Range("A16").Value2 = "Smoker"
    $dash.Range("D16").Value2 = "yes"
    $excel.CalculateFull()
    Assert-Close "Explorer smoker=yes records" $dash.Range("I16").Value2 274
    Assert-Close "Explorer smoker=yes avg charges" $dash.Range("I19").Value2 32050.23 0.01

    $dash.Range("A16").Value2 = "Children"
    $dash.Range("D16").Value2 = "2"
    $excel.CalculateFull()
    Assert-Close "Explorer children=2 records" $dash.Range("I16").Value2 240
    Assert-Close "Explorer children=2 avg charges" $dash.Range("I19").Value2 15073.56 0.01

    # restore the shipped defaults before saving
    $dash.Range("A16").Value2 = "BMI Group"
    $dash.Range("D16").Value2 = "Over 30"
    $excel.CalculateFull()

    # derived columns on the first data rows
    $data = $wb.Worksheets.Item("Data")
    Assert-Text "Data H2 (southwest -> South)" ([string]$data.Range("H2").Value2) "South"
    Assert-Text "Data I2 (southwest -> West)" ([string]$data.Range("I2").Value2) "West"
    Assert-Text "Data J2 (BMI 27.9 -> 20 to 30)" ([string]$data.Range("J2").Value2) "20 to 30"
    Assert-Text "Data J3 (BMI 33.77 -> Over 30)" ([string]$data.Range("J3").Value2) "Over 30"

    # Analysis reconciliation statuses (column F): all PASS, none FAIL
    $ana = $wb.Worksheets.Item("Analysis")
    $pass = 0; $fail = 0
    for ($r = 1; $r -le $ana.UsedRange.Rows.Count; $r++) {
        $v = $ana.Cells.Item($r, 6).Value2
        if ($v -eq "PASS") { $pass++ } elseif ($v -eq "FAIL") { $fail++ }
    }
    Write-Output "Analysis checks: PASS=$pass FAIL=$fail"
    if ($fail -ne 0 -or $pass -lt 9) { $failures += "analysis checks" }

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

    $scrub = Join-Path $PSScriptRoot "scrub_paths.py"
    $fixPrint = Join-Path $PSScriptRoot "fix_print_setup.py"
    if (Get-Command python -ErrorAction SilentlyContinue) {
        python $scrub $Path
        python $fixPrint $Path
    } else {
        Write-Output "NOTE: python not found - run scripts\scrub_paths.py and scripts\fix_print_setup.py manually."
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
