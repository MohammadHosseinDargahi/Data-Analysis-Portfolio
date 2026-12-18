<#
.SYNOPSIS
  Capture sheet screenshots from the finished workbook via Excel PDF export.

.DESCRIPTION
  Exports each target sheet to PDF through Excel's own print pipeline
  (screenshots/_pdf/*.pdf), then renders the PDFs to PNG at print
  resolution with scripts/render_screenshots.py. Print-based rendering
  keeps the original aspect ratio and text sharpness - unlike screen
  copies pasted into a chart object, which stretch the image and can
  leave it unreadable. Multi-page sheets (Analysis, Guide) are
  stitched vertically by the render script.

  Requires: Microsoft Excel (to export PDFs) and Python with PyMuPDF
  and Pillow (pip install PyMuPDF Pillow) for the rendering step.

.EXAMPLE
  powershell -ExecutionPolicy Bypass -File scripts\make_screenshots.ps1
#>
param(
    [string]$Path = (Join-Path $PSScriptRoot "..\Medical_Cost_Analysis.xlsx"),
    [string]$OutDir = (Join-Path $PSScriptRoot "..\screenshots")
)

$ErrorActionPreference = "Stop"
$PdfDir = Join-Path $OutDir "_pdf"
New-Item -ItemType Directory -Force -Path $PdfDir | Out-Null

# Sheet indexes are fallbacks in case a sheet name cannot be resolved.
$targets = @(
    @{ Sheet = "Dashboard";     Index = 1; File = "dashboard.pdf" },
    @{ Sheet = "Guide";         Index = 2; File = "guide.pdf" },
    @{ Sheet = "Data";          Index = 3; File = "data.pdf" },
    @{ Sheet = "Analysis";      Index = 4; File = "analysis.pdf" },
    @{ Sheet = "Pivot Tables";  Index = 5; File = "pivots.pdf" }
)

$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false
try {
    $wb = $excel.Workbooks.Open($Path, 0, $false)
    $excel.CalculateFull()
    Start-Sleep -Seconds 2

    foreach ($t in $targets) {
        $ws = $null
        try { $ws = $wb.Worksheets.Item($t.Sheet) } catch { $ws = $wb.Worksheets.Item($t.Index) }

        if ($t.File -eq "data.pdf") {
            # The data table is 1,338 rows; capture its first screenful
            # with a temporary print area (discarded, workbook not saved).
            try { $ws.PageSetup.Orientation = 2 } catch {}   # landscape
            try { $ws.PageSetup.PaperSize = 9 } catch {}     # A4
            $ws.PageSetup.PrintArea = "A1:J16"
            try { $ws.PageSetup.FitToPagesWide = 1 } catch {}
            try { $ws.PageSetup.FitToWidth = 1 } catch {}
            try { $ws.PageSetup.FitToPagesTall = 1 } catch {}
            try { $ws.PageSetup.FitToHeight = 1 } catch {}
        }

        # No print header/footer in captures (the render step also
        # trims those bands); workbook itself is not saved afterwards.
        try { $ws.PageSetup.OddHeader.Center.Text = "" } catch {}
        try { $ws.PageSetup.OddHeader.Left.Text = "" } catch {}
        try { $ws.PageSetup.OddHeader.Right.Text = "" } catch {}
        try { $ws.PageSetup.OddFooter.Center.Text = "" } catch {}
        try { $ws.PageSetup.OddFooter.Left.Text = "" } catch {}
        try { $ws.PageSetup.OddFooter.Right.Text = "" } catch {}

        $pdf = Join-Path $PdfDir $t.File
        $ws.ExportAsFixedFormat(
            [Microsoft.Office.Interop.Excel.XlFixedFormatType]::xlTypePDF, $pdf)
        Write-Output "Exported $pdf"
    }
    $wb.Close($false)
} finally {
    $excel.Quit()
}

# Render PDFs to PNG at print resolution (no stretching, sharp text).
$render = Join-Path $PSScriptRoot "render_screenshots.py"
if (Get-Command python -ErrorAction SilentlyContinue) {
    python $render --pdf-dir $PdfDir --out-dir $OutDir --dpi 300
} else {
    Write-Output "NOTE: python not found - render the PDFs with scripts\render_screenshots.py manually."
}
Write-Output "Screenshots written to $OutDir"
