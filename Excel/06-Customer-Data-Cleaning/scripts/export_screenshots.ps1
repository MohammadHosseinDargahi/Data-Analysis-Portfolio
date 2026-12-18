<#
.SYNOPSIS
    Exports high-resolution screenshots of the workbook sheets via Excel
    PDF export (the same approach as the other Excel projects here).

.DESCRIPTION
    Works on a temporary copy of Cleaning.xlsx (the shipped workbook is
    never saved/modified): for each target sheet it sets a temporary
    print area fitting one A4 page, exports the sheet to PDF through
    Excel's print pipeline, closes the copy without saving, and renders
    the PDFs to PNG at 300 DPI with scripts\render_screenshots.py
    (requires PyMuPDF + Pillow: pip install PyMuPDF Pillow).

    WARNING: pass ExportAsFixedFormat only (Type, Filename). Passing the
    optional Quality/IncludeDocProperties/... arguments makes Excel fail
    on this workbook with a misleading "Document not saved" error.

    Output: screenshots\dashboard.png, screenshots\pq_output.png,
    screenshots\data_cleaning.png, screenshots\raw_data.png.
    The intermediate PDFs are kept in screenshots\_pdf\ (git-ignored).

.PARAMETER WorkbookPath
    Path to the workbook. Default: ..\Cleaning.xlsx (relative to this script).

.PARAMETER OutDir
    Screenshot output folder. Default: ..\screenshots.

.EXAMPLE
    powershell -ExecutionPolicy Bypass -File scripts\export_screenshots.ps1
#>
param(
    [string]$WorkbookPath = (Join-Path $PSScriptRoot "..\Cleaning.xlsx"),
    [string]$OutDir = (Join-Path $PSScriptRoot "..\screenshots")
)

$ErrorActionPreference = "Stop"
$WorkbookPath = [System.IO.Path]::GetFullPath($WorkbookPath)
$OutDir = [System.IO.Path]::GetFullPath($OutDir)
if (-not (Test-Path -LiteralPath $WorkbookPath)) { throw "Workbook not found: $WorkbookPath" }
New-Item -ItemType Directory -Force -Path $OutDir | Out-Null
$PdfDir = Join-Path $OutDir "_pdf"
New-Item -ItemType Directory -Force -Path $PdfDir | Out-Null

$tempDir = Join-Path $env:TEMP ("opencode\screenshots_" + [System.Guid]::NewGuid().ToString("N").Substring(0, 8))
New-Item -ItemType Directory -Force -Path $tempDir | Out-Null
$tempWb = Join-Path $tempDir "wb.xlsx"
Copy-Item -LiteralPath $WorkbookPath -Destination $tempWb -Force

# Orientation: 1 = xlPortrait, 2 = xlLandscape. PaperSize 9 = A4.
# Zoom is the print scale that fits each print area on exactly one page
# (FitToPage is not reliably persisted via COM in every Excel build).
$targets = @(
    @{ Sheet = "Dashboard";     PrintArea = "A1:F29"; Orientation = 1; Zoom = 60; File = "dashboard.pdf" },
    @{ Sheet = "PQ_Output";     PrintArea = "A1:O27"; Orientation = 2; Zoom = 42; File = "pq_output.pdf" },
    @{ Sheet = "Data_Cleaning"; PrintArea = "A1:Q27"; Orientation = 2; Zoom = 36; File = "data_cleaning.pdf" },
    @{ Sheet = "RawData";       PrintArea = "A1:F27"; Orientation = 1; Zoom = 85; File = "raw_data.pdf" }
)

$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false
$excel.AskToUpdateLinks = $false

try {
    $wb = $excel.Workbooks.Open($tempWb, 0, $false)
    $excel.CalculateFull()
    Start-Sleep -Seconds 2

    foreach ($t in $targets) {
        $ws = $wb.Worksheets.Item($t.Sheet)
        $ws.Activate()
        try { $ws.PageSetup.PrintArea = $t.PrintArea } catch { Write-Warning "Print area failed on $($t.Sheet): $($_.Exception.Message)" }
        $ws.PageSetup.Orientation = $t.Orientation
        $ws.PageSetup.PaperSize = 9
        try { $ws.PageSetup.Zoom = $t.Zoom } catch { Write-Warning "Print Zoom failed on $($t.Sheet): $($_.Exception.Message)" }
        # No print header/footer in captures.
        try { $ws.PageSetup.OddHeader.Center.Text = "" } catch {}
        try { $ws.PageSetup.OddHeader.Left.Text = "" } catch {}
        try { $ws.PageSetup.OddHeader.Right.Text = "" } catch {}
        try { $ws.PageSetup.OddFooter.Center.Text = "" } catch {}
        try { $ws.PageSetup.OddFooter.Left.Text = "" } catch {}
        try { $ws.PageSetup.OddFooter.Right.Text = "" } catch {}

        $pdf = Join-Path $PdfDir $t.File
        $ws.ExportAsFixedFormat(
            [Microsoft.Office.Interop.Excel.XlFixedFormatType]::xlTypePDF, $pdf)
        Write-Host "Exported $pdf"
    }
}
finally {
    if ($wb) { $wb.Close($false) }   # close the temp copy WITHOUT saving
    $excel.Quit()
    [System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null
}

$renderScript = Join-Path $PSScriptRoot "render_screenshots.py"
python $renderScript --pdf-dir $PdfDir --out-dir $OutDir --dpi 300
if ($LASTEXITCODE -ne 0) { throw "render_screenshots.py failed" }

try { Remove-Item -LiteralPath $tempDir -Recurse -Force -ErrorAction Stop } catch { Write-Warning "Temp folder cleanup skipped: $tempDir" }
Write-Host "Screenshots written to $OutDir"
