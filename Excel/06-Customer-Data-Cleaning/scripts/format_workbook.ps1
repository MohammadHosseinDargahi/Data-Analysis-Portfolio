<#
.SYNOPSIS
    Polishes Cleaning.xlsx *through Microsoft Excel* (COM automation).

.DESCRIPTION
    IMPORTANT: this script never rebuilds the workbook with a library such
    as openpyxl. It opens the shipped copy in Excel itself, applies only
    formatting (uniform Calibri font, header colours, freeze panes,
    column widths, print setup, tab colours), adds a Dashboard sheet with
    live KPI formulas, refreshes the Power Query output in place
    (ListObject.QueryTable.Refresh with BackgroundQuery=$false), and saves.
    The DataMashup part that stores the Power Query (M) definition is
    therefore never touched by this script, and the query stays refreshable.

    Re-running the script is safe: formatting is idempotent and an existing
    Dashboard sheet is removed and recreated.

.PARAMETER WorkbookPath
    Path to the workbook copy to polish. Default: ..\Cleaning.xlsx
    (relative to this script).

.PARAMETER SkipRefresh
    Skip the in-place Power Query refresh (formatting only).

.EXAMPLE
    powershell -ExecutionPolicy Bypass -File scripts\format_workbook.ps1
#>
param(
    [string]$WorkbookPath = (Join-Path $PSScriptRoot "..\Cleaning.xlsx"),
    [switch]$SkipRefresh
)

$ErrorActionPreference = "Stop"

function Rgb([int]$r, [int]$g, [int]$b) {
    return $r + ($g * 256) + ($b * 65536)
}

function Set-TabColorBestEffort($ws, $color, $label) {
    # Cosmetic only: some Excel builds/type libraries reject TabColor via COM.
    try { $ws.TabColor = $color } catch { Write-Warning "Tab colour not settable via COM on $label (cosmetic only)." }
}

$tealDark  = Rgb 31 78 95      # header fill
$tealMid   = Rgb 47 117 135    # section headers / PQ tab
$tealLight = Rgb 222 234 240   # subtitle fill
$greyLight = Rgb 242 242 242   # KPI label fill
$blueTab   = Rgb 91 155 213
$orangeTab = Rgb 237 125 49

$WorkbookPath = [System.IO.Path]::GetFullPath($WorkbookPath)
if (-not (Test-Path -LiteralPath $WorkbookPath)) {
    throw "Workbook not found: $WorkbookPath"
}
Write-Host "Polishing (via Microsoft Excel COM): $WorkbookPath"

$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false
$excel.AskToUpdateLinks = $false

try {
    $wb = $excel.Workbooks.Open($WorkbookPath)

    # ------------------------------------------------------------------
    # 0) Refresh Power Query FIRST (before formatting, so that the refresh
    #    cannot overwrite the column widths/fonts applied afterwards).
    #    This also proves the embedded query is alive in the shipped copy.
    # ------------------------------------------------------------------
    if (-not $SkipRefresh) {
        try {
            $pqWs = $wb.Worksheets.Item("PQ_Output")
            $lo = $pqWs.ListObjects.Item("tbl_PQ_Cleaned")
            $qt = $lo.QueryTable
            $qt.BackgroundQuery = $false
            $null = $qt.Refresh($false)
            Write-Host ("Power Query refreshed first. PQ_Output used rows now: " + $pqWs.UsedRange.Rows.Count)
        } catch {
            Write-Warning "Power Query refresh failed (workbook kept as-is): $($_.Exception.Message)"
        }
    }

    # ------------------------------------------------------------------
    # 1) Format the three data sheets (formatting only - no data changes)
    # ------------------------------------------------------------------
    $dateHeaders   = @("Req Date", "Date Only")
    $textHeaders   = @("Zipcode", "Area Code")
    $centerHeaders = @("Phone", "Clean Phone", "ID", "House Number", "Year")

    foreach ($sheetName in @("RawData", "Data_Cleaning", "PQ_Output")) {
        $ws = $wb.Worksheets.Item($sheetName)
        $used = $ws.UsedRange
        $rowCount = $used.Rows.Count
        $colCount = $used.Columns.Count

        # Uniform font everywhere in the used range.
        $used.Font.Name = "Calibri"
        $used.Font.Size = 11

        # Header row: white bold text on teal, centred, wrapping.
        $header = $ws.Range($ws.Cells.Item(1, 1), $ws.Cells.Item(1, $colCount))
        $header.Font.Bold = $true
        $header.Font.Color = Rgb 255 255 255
        $header.Interior.Color = $tealDark
        $header.HorizontalAlignment = -4108   # xlCenter
        $header.VerticalAlignment = -4108     # xlCenter
        $header.WrapText = $true
        $ws.Rows.Item(1).RowHeight = 30

        # Body cells: vertical centering; per-column number formats/alignment.
        # WrapText off for body cells: the source table style wraps the
        # formatted phone "(NNN) NNN-NNNN" onto a second, clipped line when
        # printed (the Phone column is widened below instead).
        $body = $ws.Range($ws.Cells.Item(2, 1), $ws.Cells.Item($rowCount, $colCount))
        $body.VerticalAlignment = -4108
        $body.WrapText = $false
        for ($c = 1; $c -le $colCount; $c++) {
            $headerText = [string]$ws.Cells.Item(1, $c).Value2
            $colRange = $ws.Range($ws.Cells.Item(2, $c), $ws.Cells.Item($rowCount, $c))
            if ($dateHeaders -contains $headerText) {
                $colRange.NumberFormat = "yyyy-mm-dd"
                $colRange.HorizontalAlignment = -4108
            } elseif ($headerText -eq "Year") {
                $colRange.NumberFormat = "0"
                $colRange.HorizontalAlignment = -4108
            } elseif ($textHeaders -contains $headerText -or $headerText -eq "Clean Phone" -or ($headerText -eq "Phone" -and $sheetName -eq "PQ_Output")) {
                $colRange.NumberFormat = "@"    # text: keeps leading zeros
                $colRange.HorizontalAlignment = -4108
            } elseif ($centerHeaders -contains $headerText) {
                $colRange.HorizontalAlignment = -4108
            } else {
                $colRange.HorizontalAlignment = -4131  # xlLeft
            }
        }

        # Column widths: autofit, then clamp to a readable range.
        try { $used.Columns.AutoFit() | Out-Null } catch { Write-Warning "AutoFit failed on $sheetName : $($_.Exception.Message)" }
        for ($c = 1; $c -le $colCount; $c++) {
            $w = $ws.Columns.Item($c).ColumnWidth
            if ($w -gt 44) { $ws.Columns.Item($c).ColumnWidth = 44 }
            if ($w -lt 11) { $ws.Columns.Item($c).ColumnWidth = 11 }
            # Phones need room: 10 cleaned digits in PQ_Output, and the full
            # "(NNN) NNN-NNNN" format (14 chars) in RawData/Data_Cleaning.
            if ([string]$ws.Cells.Item(1, $c).Value2 -eq "Phone") {
                if ($sheetName -eq "PQ_Output") { $ws.Columns.Item($c).ColumnWidth = 15 }
                else { $ws.Columns.Item($c).ColumnWidth = 16 }
            }
        }

        # Freeze the header row.
        try {
            $ws.Activate()
            $excel.ActiveWindow.FreezePanes = $false
            $ws.Range("A2").Select() | Out-Null
            $excel.ActiveWindow.FreezePanes = $true
        } catch { Write-Warning "Freeze panes failed on $sheetName : $($_.Exception.Message)" }

        # Print setup: landscape A4, repeat header row, fixed print Zoom.
        # (FitToPage/FitToPagesTall=0 are rejected or not persisted by some
        # Excel builds via COM, so an explicit Zoom scale is used instead:
        # it is stored in the file and makes each sheet print predictably.)
        $printZoom = @{ RawData = 85; Data_Cleaning = 36; PQ_Output = 42 }[$sheetName]
        $ps = $ws.PageSetup
        $ps.Orientation = 2            # xlLandscape
        $ps.PaperSize = 9              # xlPaperA4
        try { $ps.Zoom = $printZoom } catch { Write-Warning "Print Zoom not settable via COM on $sheetName." }
        $ps.PrintTitleRows = "1:1"
        $ps.CenterHorizontally = $true
    }

    Set-TabColorBestEffort $wb.Worksheets.Item("PQ_Output") $tealMid "PQ_Output"
    Set-TabColorBestEffort $wb.Worksheets.Item("Data_Cleaning") $blueTab "Data_Cleaning"
    Set-TabColorBestEffort $wb.Worksheets.Item("RawData") $orangeTab "RawData"
    $wb.Worksheets.Item("RawData").Activate()
    $wb.Worksheets.Item("RawData").Range("A1").Select() | Out-Null

    # ------------------------------------------------------------------
    # 2) Dashboard sheet (recreated from scratch - safe to re-run)
    # ------------------------------------------------------------------
    foreach ($ws in @($wb.Worksheets)) {
        if ($ws.Name -eq "Dashboard") { $ws.Delete() }
    }
    $dash = $wb.Worksheets.Add($wb.Worksheets.Item(1))
    $dash.Name = "Dashboard"
    Set-TabColorBestEffort $dash $tealDark "Dashboard"

    $dash.Columns.Item("A").ColumnWidth = 2
    $dash.Columns.Item("B").ColumnWidth = 40
    $dash.Columns.Item("C").ColumnWidth = 22
    $dash.Columns.Item("D").ColumnWidth = 40
    $dash.Columns.Item("E").ColumnWidth = 22
    $dash.Columns.Item("F").ColumnWidth = 2

    function Set-Cell($cell, $text, $size, $bold, $color, $fill) {
        $cell.Value2 = $text
        $cell.Font.Name = "Calibri"
        $cell.Font.Size = $size
        $cell.Font.Bold = $bold
        if ($null -ne $color) { $cell.Font.Color = $color }
        if ($null -ne $fill)  { $cell.Interior.Color = $fill }
        $cell.VerticalAlignment = -4108
    }

    # Title block
    $dash.Rows.Item(1).RowHeight = 6
    $title = $dash.Range("B2:E2"); $title.Merge()
    Set-Cell $title "Customer Data Cleaning - Dashboard" 16 $true (Rgb 255 255 255) $tealDark
    $title.HorizontalAlignment = -4131
    $dash.Rows.Item(2).RowHeight = 28

    $sub = $dash.Range("B3:E3"); $sub.Merge()
    Set-Cell $sub "RawData -> Excel formulas (Data_Cleaning) vs Power Query (PQ_Output) | 200 sample records" 11 $false (Rgb 31 78 95) $tealLight
    $sub.HorizontalAlignment = -4131
    $dash.Rows.Item(3).RowHeight = 18

    # Sheet navigation links
    Set-Cell $dash.Range("B4") "Go to sheet:" 11 $true $null $null
    foreach ($link in @(@("C4", "PQ_Output"), @("D4", "Data_Cleaning"), @("E4", "RawData"))) {
        $cell = $dash.Range($link[0])
        $target = $link[1]
        $dash.Hyperlinks.Add($cell, "", "'$target'!A1", "Open $target", $target) | Out-Null
        $cell.Font.Name = "Calibri"; $cell.Font.Size = 11; $cell.Font.Underline = $true
        $cell.Font.Color = $tealMid
    }
    $dash.Rows.Item(4).RowHeight = 18

    function Add-Section($row, $text) {
        $rng = $dash.Range("B${row}:E${row}"); $rng.Merge()
        Set-Cell $rng $text 11 $true (Rgb 255 255 255) $tealMid
        $rng.HorizontalAlignment = -4131
        $dash.Rows.Item($row).RowHeight = 20
    }

    function Add-Bullet($row, $text, [int]$height) {
        $rng = $dash.Range("B${row}:E${row}"); $rng.Merge()
        Set-Cell $rng $text 11 $false (Rgb 38 38 38) $null
        $rng.HorizontalAlignment = -4131
        $rng.WrapText = $true
        $dash.Rows.Item($row).RowHeight = $height
    }

    # KPI table (live formulas)
    Add-Section 5 "Key figures (live formulas)"
    $kpis = @(
        @{ Label = "Records in PQ_Output";            Formula = '=COUNTA(PQ_Output!$L:$L)-1';                     Label2 = "Req Date range";                 Formula2 = '=TEXT(MIN(PQ_Output!$F:$F),"yyyy-mm-dd")&" to "&TEXT(MAX(PQ_Output!$F:$F),"yyyy-mm-dd")' },
        @{ Label = "Earliest Req Date";               Formula = '=MIN(PQ_Output!$F:$F)';                          Label2 = "Latest Req Date";                Formula2 = '=MAX(PQ_Output!$F:$F)' },
        @{ Label = "Records in 2013";                 Formula = '=COUNTIF(PQ_Output!$O:$O,2013)';                 Label2 = "Records in 2014";                Formula2 = '=COUNTIF(PQ_Output!$O:$O,2014)' },
        @{ Label = "Unique IDs (current output)";     Formula = '=SUMPRODUCT(1/COUNTIF(PQ_Output!$L$2:$L$201,PQ_Output!$L$2:$L$201))'; Label2 = "Duplicate IDs"; Formula2 = '=$C$6-$C$9' },
        @{ Label = "Zipcodes with leading zero (text)"; Formula = '=COUNTIF(PQ_Output!$E:$E,"0*")';               Label2 = "'St.' left in Street Name";      Formula2 = '=COUNTIF(PQ_Output!$J:$J,"*St.*")' },
        @{ Label = "'St.' in RawData Street Address"; Formula = '=COUNTIF(RawData!$D:$D,"*St.*")';                Label2 = "'St.' left in PQ Street Address"; Formula2 = '=COUNTIF(PQ_Output!$D:$D,"*St.*")' }
    )
    $r = 6
    foreach ($kpi in $kpis) {
        Set-Cell $dash.Range("B$r") $kpi.Label 11 $true $null $greyLight
        Set-Cell $dash.Range("D$r") $kpi.Label2 11 $true $null $greyLight
        $v1 = $dash.Range("C$r"); $v1.Value2 = $kpi.Formula
        $v2 = $dash.Range("E$r"); $v2.Value2 = $kpi.Formula2
        foreach ($v in @($v1, $v2)) {
            $v.Font.Name = "Calibri"; $v.Font.Size = 11; $v.Font.Bold = $true
            $v.HorizontalAlignment = -4108; $v.VerticalAlignment = -4108
        }
        $dash.Rows.Item($r).RowHeight = 18
        $r++
    }
    $dash.Range("C7").NumberFormat = "yyyy-mm-dd"
    $dash.Range("E7").NumberFormat = "yyyy-mm-dd"
    $dash.Range("C6").NumberFormat = "0"
    foreach ($addr in @("C8", "E8", "E6")) { $dash.Range($addr).NumberFormat = "General" }
    foreach ($addr in @("C9", "E9", "C10", "E10", "C11", "E11")) { $dash.Range($addr).NumberFormat = "0" }
    # Thin border around the KPI table B6:E11
    $kpiRange = $dash.Range("B6:E11")
    foreach ($edge in 7, 8, 9, 10, 11, 12) {
        $kpiRange.Borders.Item($edge).LineStyle = 1
        $kpiRange.Borders.Item($edge).Weight = 2
    }
    $dash.Rows.Item(12).RowHeight = 6

    # Guide sections
    Add-Section 13 "How this workbook works"
    Add-Bullet 14 "RawData (tbl_RawData) - the untouched source table with 6 columns. Edit source rows here only; both cleaning routes read from it." 30
    Add-Bullet 15 "Data_Cleaning (tblCustomers) - the same cleaning done with live Excel formulas in columns G:Q. Original values are kept and cleaned values are added (Clean Phone, Clean Address)." 42
    Add-Bullet 16 "PQ_Output (tbl_PQ_Cleaned) - the Power Query result. Do not type over it: refresh it from Data > Queries & Connections (right-click the table > Refresh). The M code is in power_query/clean_customers.pq." 42
    Add-Bullet 17 "Dashboard KPIs above are live formulas. Exception: Unique IDs uses the current output range `$L`$2:`$L`$201 (see README for the refresh note)." 30

    Add-Section 18 "Cleaning logic (both routes produce the same derived values)"
    Add-Bullet 19 "Full Name = First Name + space + Last Name | Area Code = digits inside ( ) of Phone | Phone Number = text after the space in Phone" 30
    Add-Bullet 20 "Clean Phone = Phone with ( ) space and - removed | Street Name = Street Address after the first space | Street & Zipcode = Street Name + ' - ' + Zipcode" 30
    Add-Bullet 21 "ID = UPPER(first 3 chars of First Name + first 3 chars of Last Name + Area Code) | Street Address: 'St.' -> 'Street' | House Number = text before the first space | Date Only = date part of Req Date | Year = YEAR(Req Date)" 42

    Add-Section 22 "Known limitations (kept faithful to the original logic)"
    Add-Bullet 23 "Street Name is taken before the St. -> Street step, so 41 'St.' values remain in Street Name / Street & Zipcode although Street Address is normalized." 30
    Add-Bullet 24 "House Number is simply the first token: 8 rows keep hyphenated or P.O. Box style tokens (for example 627-8645, P.O.). Only 'St.' is normalized; Ave., Rd. and Blvd. are unchanged by design." 42
    Add-Bullet 25 "ID uses the first 3 characters of each name: 2-letter first names (Bo, Hu) produce shorter 8-character IDs." 30

    Add-Section 26 "Disclaimer"
    Add-Bullet 27 "Sample data only: names, phone numbers, addresses and zipcodes are synthetic/example values for demonstrating cleaning techniques. They do not describe real people or businesses. Do not use them as contact data." 42
    Add-Bullet 28 "Validate after every refresh:  python scripts/validate_output.py   -   Tests:  python -m pytest tests/ -q   -   Full documentation: README.md / README.fa.md" 30
    $dash.Rows.Item(29).RowHeight = 6

    # Freeze below the title/navigation rows, print setup (portrait, one page).
    try {
        $dash.Activate()
        $excel.ActiveWindow.FreezePanes = $false
        $dash.Range("A6").Select() | Out-Null
        $excel.ActiveWindow.FreezePanes = $true
    } catch { Write-Warning "Freeze panes failed on Dashboard : $($_.Exception.Message)" }
    try { $dash.PageSetup.PrintArea = "A1:F29" } catch { Write-Warning "Could not set Dashboard print area: $($_.Exception.Message)" }
    $dps = $dash.PageSetup
    $dps.Orientation = 1            # xlPortrait
    $dps.PaperSize = 9
    try { $dps.Zoom = 60 } catch { Write-Warning "Print Zoom not settable via COM on Dashboard." }
    $dps.CenterHorizontally = $true

    # (Power Query was refreshed at the start, before formatting - step 0.)

    # Document properties (best effort - never fail the polish for these).
    try {
        $wb.BuiltInDocumentProperties.Item("Title").Value = "Customer Data Cleaning - Excel Formulas vs Power Query"
        $wb.BuiltInDocumentProperties.Item("Keywords").Value = "Excel, Power Query, M, data cleaning, formulas"
        $wb.BuiltInDocumentProperties.Item("Category").Value = "Data cleaning portfolio project"
    } catch { Write-Warning "Could not set document properties: $($_.Exception.Message)" }

    $excel.Calculate()
    $dash.Activate()
    $dash.Range("B2").Select() | Out-Null
    $wb.Save()
    Write-Host "Saved polished workbook: $WorkbookPath"
}
finally {
    if ($wb) { $wb.Close($false) }
    $excel.Quit()
    [System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null
}
