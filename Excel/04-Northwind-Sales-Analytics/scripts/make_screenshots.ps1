<#
.SYNOPSIS
  Capture sheet screenshots from the finished workbook via Excel.

.DESCRIPTION
  For each target range: open the workbook in a fresh Excel instance,
  copy the range as a picture and export it as PNG into the screenshots
  folder (the images referenced by README.md / README.fa.md).  A fresh
  Excel instance per target avoids clipboard races that otherwise leave
  some pictures blank; undersized exports are retried once.

.EXAMPLE
  powershell -ExecutionPolicy Bypass -File scripts\make_screenshots.ps1
#>
param(
    [string]$Path = (Join-Path $PSScriptRoot "..\Northwind_Sales_Analytics.xlsx"),
    [string]$OutDir = (Join-Path $PSScriptRoot "..\screenshots")
)

$ErrorActionPreference = "Stop"
New-Item -ItemType Directory -Force -Path $OutDir | Out-Null

# Persian sheet names can be mangled by the console code page in
# Windows PowerShell 5.1; the guide sheet is therefore addressed by
# its tab index (2) as well as by name.
$targets = @(
    @{ Sheet = "Dashboard";     Index = 1;  Range = "A1:R41";  File = "dashboard.png" },
    @{ Sheet = "Guide";         Index = 2;  Range = "A1:B31";  File = "guide.png" },
    @{ Sheet = "Monthly";       Index = 4;  Range = "A1:L30";  File = "monthly.png" },
    @{ Sheet = "Quarterly";     Index = 3;  Range = "A1:L22";  File = "quarterly.png" },
    @{ Sheet = "Category Rank"; Index = 6;  Range = "A1:L22";  File = "category-rank.png" },
    @{ Sheet = "OrderDetails";  Index = 12; Range = "A1:J16";  File = "order-details.png" }
)

function Capture-One($Target, $OutPath, [bool]$FixedSize = $false) {
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $true
    $excel.DisplayAlerts = $false
    try {
        $wb = $excel.Workbooks.Open($Path, 0, $false)
        $ws = $null
        try { $ws = $wb.Worksheets.Item($Target.Sheet) } catch { $ws = $wb.Worksheets.Item($Target.Index) }
        $ws.Activate()
        $rng = $ws.Range($Target.Range)
        $rng.Select()
        $rng.CopyPicture(
            [Microsoft.Office.Interop.Excel.XlPictureAppearance]::xlScreen,
            [Microsoft.Office.Interop.Excel.XlCopyPictureFormat]::xlBitmap)
        $tmp = $excel.Workbooks.Add()
        $cs = $tmp.Worksheets.Item(1)
        $cs.Activate()
        if ($FixedSize) {
            $co = $cs.ChartObjects().Add(0, 0, 800, 600)
        } else {
            $co = $cs.ChartObjects().Add(0, 0, [Math]::Max(200, $rng.Width), [Math]::Max(120, $rng.Height))
        }
        $co.Chart.Paste()
        $co.Chart.Export($OutPath, "PNG")
        $tmp.Close($false)
        $wb.Close($false)
    } finally {
        $excel.Quit()
    }
}

foreach ($t in $targets) {
    $out = Join-Path $OutDir $t.File
    # Sized export first for the tall guide sheet (avoids clipping);
    # fixed 800x600 export is the reliable fallback for other sheets.
    $useFixed = ($t.File -ne "guide.png")
    Capture-One $t $out $useFixed
    $attempt = 0
    while ((Test-Path $out) -and (Get-Item $out).Length -lt 5000 -and $attempt -lt 3) {
        $attempt++
        Write-Output "Retrying $($t.File) (attempt $attempt)"
        Capture-One $t $out (-not $useFixed)
    }
    Write-Output "Wrote $out ($((Get-Item $out).Length) bytes)"
}
Write-Output "Screenshots written to $OutDir"
