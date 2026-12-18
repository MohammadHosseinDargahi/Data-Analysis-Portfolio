<#
.SYNOPSIS
  Build the finished Medical Cost Analysis workbook from the source snapshot.

.DESCRIPTION
  Copies data\medical_cost_source.xlsx to Medical_Cost_Analysis.xlsx and
  applies the presentation and analysis layer INSIDE Microsoft Excel
  (COM automation), because the source workbook carries four real
  PivotTables. Rebuilding it with openpyxl silently breaks the pivot
  layout on refresh (verified), so - like 06-Customer-Data-Cleaning -
  the file is polished through Excel itself and the pivots survive.

  What the script does:
    * renames the sheets to Data / Pivot Tables (Excel updates the
      pivot-cache source references itself; verified by Refresh All),
    * hardens the three derived columns (explicit North/South and
      East/West branches instead of a catch-all ELSE, and a plain
      nested-IF BMI band instead of the _xlfn.IFS array formula),
    * removes the summary blocks that used to sit beside the data
      (columns L:P) - they now live, tidier, on the Analysis sheet,
    * adds number formats, column widths, data-validation lists and
      light conditional formatting to the data table,
    * formats the four PivotTables (section titles, number formats),
    * builds the Analysis sheet: live COUNTIF/SUMIF/AVERAGEIF(S)
      tables for region, North/South, East/West, BMI group, smoker,
      the smoker x BMI matrix, sex and children, plus PASS/FAIL
      reconciliation checks,
    * builds a hidden Calc sheet with one block per grouping and a
      Dashboard with KPI cards, headline-answer cards, an interactive
      Segment Explorer (dimension + group dropdowns, INDIRECT-driven,
      macro-free) and three native Excel charts,
    * adds a Guide sheet (definitions, refresh rules, limitations),
    * sets print areas / fit-to-page, freezes panes, saves, and
      recalculates + refreshes in Excel so cached values are stored.

  Requires: Windows + Microsoft Excel 2019 / 365 (COM automation).

.EXAMPLE
  powershell -ExecutionPolicy Bypass -File scripts\build_workbook.ps1
#>
param(
    [string]$Source = (Join-Path $PSScriptRoot "..\data\medical_cost_source.xlsx"),
    [string]$Output = (Join-Path $PSScriptRoot "..\Medical_Cost_Analysis.xlsx")
)

$ErrorActionPreference = "Stop"

# ---------------------------------------------------------------- helpers
function Rgb([string]$hex) {
    $r = [Convert]::ToInt32($hex.Substring(0, 2), 16)
    $g = [Convert]::ToInt32($hex.Substring(2, 2), 16)
    $b = [Convert]::ToInt32($hex.Substring(4, 2), 16)
    return ($r + 256 * $g + 65536 * $b)
}
$NAVY = Rgb "17365D"; $TEAL = Rgb "168A91"; $DARK = Rgb "1F1F1F"
$LIGHT = Rgb "F1F5F9"; $AMBER = Rgb "FFF3CD"; $WHITE = Rgb "FFFFFF"
$GREY = Rgb "595959"; $GREEN = Rgb "375623"; $GREENBG = Rgb "E2EFDA"
$REDBG = Rgb "FCE4E4"; $ORANGE = Rgb "C55A11"; $MIDBLUE = Rgb "2E75B6"

function Put($ws, [string]$addr, $val) { $c = $ws.Range($addr); $c.Value2 = $val; return $c }
function Fnt($rng, [double]$size, [bool]$bold = $false, [int]$color = 0, [bool]$italic = $false) {
    $rng.Font.Name = "Calibri"; $rng.Font.Size = $size; $rng.Font.Bold = $bold
    $rng.Font.Italic = $italic
    if ($color -ne 0) { $rng.Font.Color = $color }
}
function Fill($rng, [int]$color) { $rng.Interior.Color = $color }
function Borders($rng) {
    foreach ($i in 7, 8, 9, 10, 11, 12) {
        $b = $rng.Borders.Item($i); $b.LineStyle = 1; $b.Weight = 2; $b.Color = (Rgb "BFBFBF")
    }
}
function Center($rng) { $rng.HorizontalAlignment = -4108; $rng.VerticalAlignment = -4108 }
function ColW($ws, [string]$letter, [double]$w) { $ws.Range("${letter}1").EntireColumn.ColumnWidth = $w }
function TitleBar($ws, [string]$range, [string]$text, [double]$size = 14) {
    $ws.Range($range).Merge()
    $c = Put $ws ($range -split ":")[0] $text
    Fill $ws.Range($range) $NAVY; Fnt $c $size $true $WHITE; Center $c
}
function SectionBar($ws, [string]$range, [string]$text) {
    $ws.Range($range).Merge()
    $c = Put $ws ($range -split ":")[0] $text
    Fill $ws.Range($range) $TEAL; Fnt $c 11 $true $WHITE
    $ws.Range($range).VerticalAlignment = -4108
}
function HeaderRow($ws, [int]$row, [string[]]$headers, [int]$firstCol = 1) {
    for ($i = 0; $i -lt $headers.Count; $i++) {
        $c = $ws.Cells.Item($row, $firstCol + $i); $c.Value2 = $headers[$i]
        Fill $c $NAVY; Fnt $c 10 $true $WHITE; Center $c
    }
    $rng = $ws.Range($ws.Cells.Item($row, $firstCol), $ws.Cells.Item($row, $firstCol + $headers.Count - 1))
    Borders $rng
}
function Note($ws, [string]$range, [string]$text, [double]$height = 30) {
    $ws.Range($range).Merge()
    $top = ($range -split ":")[0]
    $c = Put $ws $top $text
    Fnt $c 9.5 $false $GREY $true; $c.WrapText = $true; $c.VerticalAlignment = -4108
    $rowNum = [int]($top -replace "[^0-9]", "")
    $ws.Rows.Item($rowNum).RowHeight = $height
}
function FreezeAt($ws, [string]$cell, $excel) {
    $ws.Activate() | Out-Null; $ws.Range($cell).Select() | Out-Null; $excel.ActiveWindow.FreezePanes = $true
}
function PrintSetup($ws, [int]$orientation, [int]$paper, [int]$fitW, [int]$fitH, [string]$area) {
    $ps = $ws.PageSetup
    try { $ps.Orientation = $orientation } catch {}
    try { $ps.PaperSize = $paper } catch { try { $ps.PaperSize = 9 } catch {} }
    try { $ps.FitToPage = $true } catch {}
    try { $ps.FitToPagesWide = $fitW } catch {}
    try { $ps.FitToWidth = $fitW } catch {}
    try { $ps.FitToPagesTall = $fitH } catch {}
    try { $ps.FitToHeight = $fitH } catch {}
    if ($area) { $ps.PrintArea = $area }
    try { $ws.SheetProperties.PageSetUpPr.FitToPage = $true } catch {}
}
function AddListValidation($rng, [string]$formula) {
    $dv = $rng.Validation
    $dv.Add(3, 1, 1, $formula)
    try { $dv.IgnoreBlank = $true } catch {}
    try { $dv.ShowDropDown = $false } catch {}   # inverted COM quirk: false SHOWS the arrow
    try { $dv.InCellDropdown = $true } catch {}
    try { $dv.ErrorStyle = 2; $dv.ShowError = $true; $dv.ErrorTitle = "Use a list value"; $dv.Error = "Pick a value from the dropdown list." } catch {}
    try { $dv.ShowInputMessage = $false } catch {}
}
function CFFormula($rng, [string]$formula, [int]$fill, [int]$fontColor) {
    $fc = $rng.FormatConditions.Add(2, 1, $formula)
    $fc.Interior.Color = $fill; $fc.Font.Color = $fontColor; $fc.Font.Bold = $true
}

$FMT_INT = '#,##0'; $FMT_MONEY0 = '$#,##0'; $FMT_MONEY2 = '$#,##0.00'
$FMT_PCT = '0.0%'; $FMT_BMI = '0.00'

# ------------------------------------------------------------------- build
if (Test-Path $Output) { Remove-Item $Output -Force }
Copy-Item $Source $Output -Force

$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false
$excel.ScreenUpdating = $false
try {
    $wb = $excel.Workbooks.Open($Output, 0, $false)

    # --- rename sheets (Excel rewrites pivot-cache references itself)
    $data = $wb.Worksheets.Item("Medical Cost"); $data.Name = "Data"
    $piv = $wb.Worksheets.Item("Pivot Table"); $piv.Name = "Pivot Tables"

    # ============================================================ DATA
    # remove the summary blocks that used to sit beside the data (L:P)
    $wsL = $data.Range("L1:P40")
    try { $data.Range("L2:P3").UnMerge() } catch {}
    try { $data.Range("L21:O21").UnMerge() } catch {}
    $wsL.ClearContents()
    foreach ($addr in @("L2", "L4", "L21")) { try { $data.Range($addr).ClearContents() } catch {} }

    $lastRow = $data.ListObjects.Item("MedicalData").Range.Row + $data.ListObjects.Item("MedicalData").Range.Rows.Count - 1

    # hardened derived columns: explicit branches, plain nested IF
    $data.Range("H2").Formula = '=IF(OR(MedicalData[[#This Row],[Region]]="southwest",MedicalData[[#This Row],[Region]]="southeast"),"South",IF(OR(MedicalData[[#This Row],[Region]]="northwest",MedicalData[[#This Row],[Region]]="northeast"),"North","Check"))'
    $data.Range("I2").Formula = '=IF(OR(MedicalData[[#This Row],[Region]]="southeast",MedicalData[[#This Row],[Region]]="northeast"),"East",IF(OR(MedicalData[[#This Row],[Region]]="southwest",MedicalData[[#This Row],[Region]]="northwest"),"West","Check"))'
    $data.Range("J2").Formula = '=IF(MedicalData[[#This Row],[BMI]]<20,"Under 20",IF(MedicalData[[#This Row],[BMI]]<=30,"20 to 30","Over 30"))'
    $data.Range("H2:H$lastRow").FillDown()
    $data.Range("I2:I$lastRow").FillDown()
    $data.Range("J2:J$lastRow").FillDown()

    $body = $data.Range("A2:J$lastRow")
    $body.Font.Name = "Calibri"
    $data.Range("A2:A$lastRow").NumberFormat = '0'
    $data.Range("D2:D$lastRow").NumberFormat = '0'
    $data.Range("C2:C$lastRow").NumberFormat = $FMT_BMI
    $data.Range("G2:G$lastRow").NumberFormat = $FMT_MONEY2
    ColW $data "A" 8; ColW $data "B" 11; ColW $data "C" 9; ColW $data "D" 11
    ColW $data "E" 10; ColW $data "F" 14; ColW $data "G" 15; ColW $data "H" 19
    ColW $data "I" 17; ColW $data "J" 13; ColW $data "K" 3
    try { $data.TabColor = $MIDBLUE } catch {}
    FreezeAt $data "A2" $excel
    $data.PageSetup.PrintTitleRows = '1:1'
    PrintSetup $data 2 9 1 0 $null

    AddListValidation $data.Range("B2:B$lastRow") '"female,male"'
    AddListValidation $data.Range("E2:E$lastRow") '"yes,no"'
    AddListValidation $data.Range("F2:F$lastRow") '"northeast,northwest,southeast,southwest"'

    $fc1 = $data.Range("C2:C$lastRow").FormatConditions.Add(1, 7, 30)
    $fc1.Interior.Color = $REDBG; $fc1.Font.Color = (Rgb "9C0006")
    CFFormula $data.Range("E2:E$lastRow") '=$E2="yes"' $AMBER (Rgb "7F6000")

    # ====================================================== PIVOT TABLES
    TitleBar $piv "A1:E1" "Pivot Tables - live summaries of MedicalData (refresh with Data > Refresh All)" 12
    $piv.Rows.Item(1).RowHeight = 26
    $titles = @{ 2 = "1 - By North / South group"; 7 = "2 - By East / West group"; 12 = "3 - By BMI group"; 18 = "4 - By smoker status and BMI group" }
    foreach ($r in (2, 7, 12, 18)) {
        $c = Put $piv "A$r" $titles[$r]; Fnt $c 12 $true $NAVY
        $c.HorizontalAlignment = -4131   # xlLeft: centered overflow would clip at the print-area edge
    }
    $bodyRanges = @("B4:E5", "B9:E10", "B14:E16", "B20:E28")
    foreach ($br in $bodyRanges) {
        $rng = $piv.Range($br)
        $cols = $br -split ":"
        $c1 = $cols[0].Substring(0, 1); $r1 = [int]$cols[0].Substring(1)
        $c2 = $cols[1].Substring(0, 1); $r2 = [int]$cols[1].Substring(1)
        $piv.Range("${c1}${r1}:${c1}${r2}").NumberFormat = $FMT_INT
        $piv.Range("C$r1:C$r2").NumberFormat = $FMT_MONEY0
        $piv.Range("D$r1:D$r2").NumberFormat = $FMT_BMI
        $piv.Range("E$r1:E$r2").NumberFormat = $FMT_MONEY2
    }
    Note $piv "A30:E32" "These are live PivotTables over the MedicalData table. After editing input columns A:G on the Data sheet, run Data > Refresh All. Cross-check: every figure here matches the formula tables on the Analysis sheet (see the reconciliation checks there)." 42
    # value-field number formats live on the pivot data fields, so they
    # survive Refresh All (cell-level formats alone are overwritten)
    foreach ($pt in $piv.PivotTables()) {
        try {
            foreach ($df in $pt.DataFields()) {
                $dfName = $df.Name
                if ($dfName -like "*Average of BMI*") { $df.NumberFormat = '0.00' }
                elseif ($dfName -like "*Average of Charges*") { $df.NumberFormat = '$#,##0.00' }
                elseif ($dfName -like "*Sum of Charges*" -or $dfName -like "*Total Charges*") { $df.NumberFormat = '$#,##0' }
                elseif ($dfName -like "*Count*") { $df.NumberFormat = '#,##0' }
            }
        } catch {}
    }
    ColW $piv "A" 22; ColW $piv "B" 13; ColW $piv "C" 17; ColW $piv "D" 16; ColW $piv "E" 18
    try { $piv.TabColor = (Rgb "6C5B7B") } catch {}
    FreezeAt $piv "A3" $excel
    PrintSetup $piv 2 9 1 1 "A1:E32"

    # ============================================================ CALC
    $calc = $wb.Worksheets.Add()
    $calc.Name = "Calc"
    TitleBar $calc "A1:G1" "Calc - hidden helper blocks for the Dashboard Segment Explorer" 12
    Put $calc "A2" "Records in MedicalData" | Out-Null
    $calc.Range("A2").Font.Bold = $true
    $calc.Range("B2").Formula = '=COUNTA(MedicalData[Age])'
    $calc.Range("B2").NumberFormat = $FMT_INT

    $dims = @(
        @{ Key = "Region";    Label = "Region";       Col = "Region";                 Groups = @("northeast", "northwest", "southeast", "southwest"); Numeric = $false },
        @{ Key = "NorthSouth"; Label = "North / South"; Col = "North South Group";    Groups = @("North", "South"); Numeric = $false },
        @{ Key = "EastWest";  Label = "East / West";  Col = "East West Group";        Groups = @("East", "West"); Numeric = $false },
        @{ Key = "BMIGroup";  Label = "BMI group";    Col = "BMI Group";              Groups = @("Under 20", "20 to 30", "Over 30"); Numeric = $false },
        @{ Key = "Smoker";    Label = "Smoker";       Col = "Smoker";                 Groups = @("no", "yes"); Numeric = $false },
        @{ Key = "Sex";       Label = "Sex";          Col = "Sex";                    Groups = @("female", "male"); Numeric = $false },
        @{ Key = "Children";  Label = "Children";     Col = "Children";               Groups = @(0, 1, 2, 3, 4, 5); Numeric = $true }
    )
    $blocks = @{}   # key -> @{Labels="A6:A9"; Count="B6:B9"; ...}
    $row = 4
    foreach ($d in $dims) {
        $calc.Range("A$row`:G$row").Merge()
        $c = Put $calc "A$row" $d.Label; Fill $calc.Range("A$row`:G$row") $TEAL; Fnt $c 11 $true $WHITE
        $row++
        HeaderRow $calc $row @("Group", "Records", "Share", "Total charges", "Average charges", "Average BMI", "Smoker %")
        $hdrRow = $row; $row++
        $first = $row
        foreach ($g in $d.Groups) {
            $lc = $calc.Cells.Item($row, 1)
            if ($d.Numeric) { $lc.Value2 = [double]$g; $lc.NumberFormat = '0' } else { $lc.Value2 = $g; $lc.NumberFormat = '@' }
            $calc.Cells.Item($row, 2).Formula = "=COUNTIF(MedicalData[$($d.Col)],`$A$row)"
            $calc.Cells.Item($row, 3).Formula = "=IFERROR(`$B$row/`$B`$2,0)"
            $calc.Cells.Item($row, 4).Formula = "=SUMIF(MedicalData[$($d.Col)],`$A$row,MedicalData[Charges])"
            $calc.Cells.Item($row, 5).Formula = "=IFERROR(AVERAGEIF(MedicalData[$($d.Col)],`$A$row,MedicalData[Charges]),0)"
            $calc.Cells.Item($row, 6).Formula = "=IFERROR(AVERAGEIF(MedicalData[$($d.Col)],`$A$row,MedicalData[BMI]),0)"
            $calc.Cells.Item($row, 7).Formula = "=IFERROR(COUNTIFS(MedicalData[$($d.Col)],`$A$row,MedicalData[Smoker],`"yes`")/`$B$row,0)"
            $calc.Cells.Item($row, 2).NumberFormat = $FMT_INT
            $calc.Cells.Item($row, 3).NumberFormat = $FMT_PCT
            $calc.Cells.Item($row, 4).NumberFormat = $FMT_MONEY0
            $calc.Cells.Item($row, 5).NumberFormat = $FMT_MONEY2
            $calc.Cells.Item($row, 6).NumberFormat = $FMT_BMI
            $calc.Cells.Item($row, 7).NumberFormat = $FMT_PCT
            $row++
        }
        $last = $row - 1
        $blocks[$d.Key] = @{ Labels = "A$first`:A$last"; Count = "B$first`:B$last"; Share = "C$first`:C$last"; Total = "D$first`:D$last"; AvgCh = "E$first`:E$last"; AvgBMI = "F$first`:F$last"; Smoker = "G$first`:G$last" }
        $lab = $blocks[$d.Key].Labels -split ":"
        $ref = "='Calc'!`$" + $lab[0].Substring(0, 1) + "`$" + $lab[0].Substring(1) + ":`$" + $lab[1].Substring(0, 1) + "`$" + $lab[1].Substring(1)
        $wb.Names.Add("dim_$($d.Key)", $ref) | Out-Null
        $row++  # blank separator
    }
    $calc.Visible = 0  # xlSheetHidden
    ColW $calc "A" 16; ColW $calc "B" 12; ColW $calc "C" 10; ColW $calc "D" 16
    ColW $calc "E" 17; ColW $calc "F" 13; ColW $calc "G" 12

    # ========================================================= ANALYSIS
    $ana = $wb.Worksheets.Add()
    $ana.Name = "Analysis"
    TitleBar $ana "A1:G1" "Analysis - live formula tables from MedicalData" 14
    $ana.Rows.Item(1).RowHeight = 28
    Note $ana "A2:G2" "Every figure below is a live Excel formula over the MedicalData table (COUNTIF / SUMIF / AVERAGEIF / COUNTIFS / AVERAGEIFS). Edit the input columns A:G on the Data sheet and this sheet - the Dashboard and the PivotTables - all follow. The checks at the bottom must all read PASS." 54
    ColW $ana "A" 24; ColW $ana "B" 14; ColW $ana "C" 11; ColW $ana "D" 18
    ColW $ana "E" 17; ColW $ana "F" 13; ColW $ana "G" 12
    try { $ana.TabColor = $TEAL } catch {}

    $addr = @{}  # named ranges of key table bodies for charts / checks
    $r = 4
    function GroupTable($ws, [int]$startRow, [string]$title, [string]$col, [string[]]$groups, [bool]$numeric = $false) {
        SectionBar $ws "A$startRow`:G$startRow" $title
        HeaderRow $ws ($startRow + 1) @("Group", "Records", "Share", "Total charges", "Average charges", "Average BMI", "Smoker %")
        $first = $startRow + 2; $rr = $first
        foreach ($g in $groups) {
            $ws.Cells.Item($rr, 1).Value2 = $g
            if (-not $numeric) { $ws.Cells.Item($rr, 1).NumberFormat = '@' }
            $ws.Cells.Item($rr, 2).Formula = "=COUNTIF(MedicalData[$col],`$A$rr)"
            $ws.Cells.Item($rr, 3).Formula = "=IFERROR(`$B$rr/COUNTA(MedicalData[Age]),0)"
            $ws.Cells.Item($rr, 4).Formula = "=SUMIF(MedicalData[$col],`$A$rr,MedicalData[Charges])"
            $ws.Cells.Item($rr, 5).Formula = "=IFERROR(AVERAGEIF(MedicalData[$col],`$A$rr,MedicalData[Charges]),0)"
            $ws.Cells.Item($rr, 6).Formula = "=IFERROR(AVERAGEIF(MedicalData[$col],`$A$rr,MedicalData[BMI]),0)"
            $ws.Cells.Item($rr, 7).Formula = "=IFERROR(COUNTIFS(MedicalData[$col],`$A$rr,MedicalData[Smoker],`"yes`")/`$B$rr,0)"
            $ws.Cells.Item($rr, 2).NumberFormat = $FMT_INT
            $ws.Cells.Item($rr, 3).NumberFormat = $FMT_PCT
            $ws.Cells.Item($rr, 4).NumberFormat = $FMT_MONEY0
            $ws.Cells.Item($rr, 5).NumberFormat = $FMT_MONEY2
            $ws.Cells.Item($rr, 6).NumberFormat = $FMT_BMI
            $ws.Cells.Item($rr, 7).NumberFormat = $FMT_PCT
            $rr++
        }
        $last = $rr - 1
        $ws.Range("A$first`:G$last").Font.Name = "Calibri"
        Borders $ws.Range("A$first`:G$last")
        return @{ First = $first; Last = $last; Next = $last + 2 }
    }

    $t = GroupTable $ana $r "1 - By region (4 regions)" "Region" @("northeast", "northwest", "southeast", "southwest")
    $addr.Region = $t; $r = $t.Next
    $t = GroupTable $ana $r "2 - North vs South" "North South Group" @("North", "South")
    $addr.NS = $t; $noteRow = $t.Last + 1
    Note $ana "A$noteRow`:G$noteRow" "South averages higher charges (and BMI) than North - but see the median caveat on the Guide sheet: North's median charge is actually higher, because means are pulled up by high-charge smokers." 48
    $r = $t.Next + 1
    $t = GroupTable $ana $r "3 - East vs West" "East West Group" @("East", "West")
    $addr.EW = $t; $r = $t.Next
    $t = GroupTable $ana $r "4 - By BMI group (Under 20 / 20 to 30 / Over 30)" "BMI Group" @("Under 20", "20 to 30", "Over 30")
    $addr.BMI = $t; $r = $t.Next
    $t = GroupTable $ana $r "5 - By smoker status" "Smoker" @("no", "yes")
    $addr.Smoker = $t
    $diffRow = $t.Last + 1
    $ana.Range("A$diffRow`:D$diffRow").Merge()
    $c = Put $ana "A$diffRow" "Difference (smokers - non-smokers), average charges"
    Fnt $c 10 $true $NAVY
    $ana.Cells.Item($diffRow, 5).Formula = "=`$E$($t.Last)-`$E$($t.Last - 1)"
    $ana.Cells.Item($diffRow, 5).NumberFormat = $FMT_MONEY2
    $ana.Cells.Item($diffRow, 5).Font.Bold = $true
    Fill $ana.Cells.Item($diffRow, 5) $AMBER
    $r = $diffRow + 2

    # --- smoker x BMI matrix
    SectionBar $ana "A${r}:G${r}" "6 - Smoker x BMI group - where the charges concentrate"
    $r++
    $mTitle = $r; Put $ana "A$r" "Records (n)" | Out-Null; $ana.Cells.Item($r, 1).Font.Bold = $true
    HeaderRow $ana ($r + 1) @("BMI group", "Non-smokers (n)", "Smokers (n)", "Total (n)") 1
    $mFirst = $r + 2
    $bmiGroups = @("Under 20", "20 to 30", "Over 30")
    for ($i = 0; $i -lt 3; $i++) {
        $rr = $mFirst + $i
        $ana.Cells.Item($rr, 1).Value2 = $bmiGroups[$i]
        $ana.Cells.Item($rr, 2).Formula = "=COUNTIFS(MedicalData[Smoker],`"no`",MedicalData[BMI Group],`$A$rr)"
        $ana.Cells.Item($rr, 3).Formula = "=COUNTIFS(MedicalData[Smoker],`"yes`",MedicalData[BMI Group],`$A$rr)"
        $ana.Cells.Item($rr, 4).Formula = "=`$B$rr+`$C$rr"
        foreach ($cc in 2, 3, 4) { $ana.Cells.Item($rr, $cc).NumberFormat = $FMT_INT }
    }
    Borders $ana.Range("A$mFirst`:D$($mFirst + 2)")
    $r = $mFirst + 4
    Put $ana "A$r" "Average charges ($)" | Out-Null; $ana.Cells.Item($r, 1).Font.Bold = $true
    HeaderRow $ana ($r + 1) @("BMI group", "Non-smokers (avg)", "Smokers (avg)", "Overall (avg)") 1
    $aFirst = $r + 2
    for ($i = 0; $i -lt 3; $i++) {
        $rr = $aFirst + $i
        $ana.Cells.Item($rr, 1).Value2 = $bmiGroups[$i]
        $ana.Cells.Item($rr, 2).Formula = "=IFERROR(AVERAGEIFS(MedicalData[Charges],MedicalData[Smoker],`"no`",MedicalData[BMI Group],`$A$rr),0)"
        $ana.Cells.Item($rr, 3).Formula = "=IFERROR(AVERAGEIFS(MedicalData[Charges],MedicalData[Smoker],`"yes`",MedicalData[BMI Group],`$A$rr),0)"
        $ana.Cells.Item($rr, 4).Formula = "=IFERROR(AVERAGEIF(MedicalData[BMI Group],`$A$rr,MedicalData[Charges]),0)"
        foreach ($cc in 2, 3, 4) { $ana.Cells.Item($rr, $cc).NumberFormat = $FMT_MONEY2 }
    }
    Borders $ana.Range("A$aFirst`:D$($aFirst + 2)")
    $hot = $ana.Cells.Item($aFirst + 2, 3)
    Fill $hot $AMBER; $hot.Font.Bold = $true; $hot.Font.Color = (Rgb "7F6000")
    $addr.MatrixCount = @{ First = $mFirst; Last = $mFirst + 2 }
    $addr.MatrixAvg = @{ First = $aFirst; Last = $aFirst + 2 }
    $noteRow = $aFirst + 3
    Note $ana "A$noteRow`:G$noteRow" "Highlighted cell: smokers with BMI over 30 average `$41,692.81 - about 4.7x the `$8,853.28 of non-smokers in the same BMI band. That segment is only 144 people (10.8% of records) yet accounts for roughly a third of all charges. The Under-20 smoker averages rest on just 9 people - treat them as unstable." 62
    $r = $noteRow + 2

    $t = GroupTable $ana $r "7 - By sex" "Sex" @("female", "male")
    $addr.Sex = $t; $r = $t.Next
    $t = GroupTable $ana $r "8 - By number of children" "Children" @("0", "1", "2", "3", "4", "5") $true
    $addr.Children = $t
    $noteRow = $t.Last + 1
    Note $ana "A$noteRow`:G$noteRow" "Average charges rise from 0 to 3 children, but the 4- and 5-child groups are tiny (25 and 18 people) - do not over-interpret their averages." 28
    $r = $noteRow + 2

    # --- reconciliation checks
    SectionBar $ana "A${r}:G${r}" "9 - Reconciliation checks (all must read PASS)"
    $r++
    $ana.Range("A$r`:C$r").Merge()
    $hc = Put $ana "A$r" "Check"; Fill $ana.Range("A$r`:C$r") $NAVY; Fnt $hc 10 $true $WHITE; Center $hc
    $hc = Put $ana "D$r" "Expected"; Fill $ana.Range("D$r") $NAVY; Fnt $hc 10 $true $WHITE; Center $hc
    $hc = Put $ana "E$r" "Actual"; Fill $ana.Range("E$r") $NAVY; Fnt $hc 10 $true $WHITE; Center $hc
    $ana.Range("F$r`:G$r").Merge()
    $hc = Put $ana "F$r" "Status"; Fill $ana.Range("F$r`:G$r") $NAVY; Fnt $hc 10 $true $WHITE; Center $hc
    Borders $ana.Range("A$r`:G$r")
    $chkFirst = $r + 1; $cr = $chkFirst
    $checks = @(
        @{ Label = "Records in MedicalData"; Exp = "1338"; Act = "=COUNTA(MedicalData[Age])"; Fmt = $FMT_INT },
        @{ Label = "Region counts add up"; Exp = "=COUNTA(MedicalData[Age])"; Act = "=SUM(B$($addr.Region.First):B$($addr.Region.Last))"; Fmt = $FMT_INT },
        @{ Label = "North/South counts add up"; Exp = "=COUNTA(MedicalData[Age])"; Act = "=SUM(B$($addr.NS.First):B$($addr.NS.Last))"; Fmt = $FMT_INT },
        @{ Label = "East/West counts add up"; Exp = "=COUNTA(MedicalData[Age])"; Act = "=SUM(B$($addr.EW.First):B$($addr.EW.Last))"; Fmt = $FMT_INT },
        @{ Label = "BMI-group counts add up"; Exp = "=COUNTA(MedicalData[Age])"; Act = "=SUM(B$($addr.BMI.First):B$($addr.BMI.Last))"; Fmt = $FMT_INT },
        @{ Label = "Smoker counts add up"; Exp = "=COUNTA(MedicalData[Age])"; Act = "=SUM(B$($addr.Smoker.First):B$($addr.Smoker.Last))"; Fmt = $FMT_INT },
        @{ Label = "Smoker x BMI matrix adds up"; Exp = "=COUNTA(MedicalData[Age])"; Act = "=SUM(B$($addr.MatrixCount.First):C$($addr.MatrixCount.Last))"; Fmt = $FMT_INT },
        @{ Label = "Blank cells in input columns A:G"; Exp = "0"; Act = "=COUNTBLANK(MedicalData[Age])+COUNTBLANK(MedicalData[Sex])+COUNTBLANK(MedicalData[BMI])+COUNTBLANK(MedicalData[Children])+COUNTBLANK(MedicalData[Smoker])+COUNTBLANK(MedicalData[Region])+COUNTBLANK(MedicalData[Charges])"; Fmt = $FMT_INT },
        @{ Label = "Unknown region labels in derived columns"; Exp = "0"; Act = "=COUNTIF(MedicalData[North South Group],`"Check`")+COUNTIF(MedicalData[East West Group],`"Check`")"; Fmt = $FMT_INT }
    )
    foreach ($chk in $checks) {
        $ana.Range("A${cr}:C${cr}").Merge()
        $ana.Cells.Item($cr, 1).Value2 = $chk.Label
        if ($chk.Exp.StartsWith("=")) { $ana.Cells.Item($cr, 4).Formula = $chk.Exp } else { $ana.Cells.Item($cr, 4).Value2 = [double]$chk.Exp }
        $ana.Cells.Item($cr, 5).Formula = $chk.Act
        $ana.Cells.Item($cr, 4).NumberFormat = $chk.Fmt
        $ana.Cells.Item($cr, 5).NumberFormat = $chk.Fmt
        $ana.Range("F${cr}:G${cr}").Merge()
        $ana.Cells.Item($cr, 6).Formula = "=IF(`$D$cr=`$E$cr,`"PASS`",`"FAIL`")"
        Center $ana.Cells.Item($cr, 6)
        $ana.Cells.Item($cr, 6).Font.Bold = $true
        $cr++
    }
    $chkLast = $cr - 1
    Borders $ana.Range("A$chkFirst`:G$chkLast")
    CFFormula $ana.Range("F$chkFirst`:F$chkLast") "=`$F$chkFirst=`"PASS`"" $GREENBG $GREEN
    CFFormula $ana.Range("F$chkFirst`:F$chkLast") "=`$F$chkFirst=`"FAIL`"" $REDBG (Rgb "9C0006")
    $anaLast = $chkLast
    FreezeAt $ana "A4" $excel
    PrintSetup $ana 2 9 1 0 "A1:G$anaLast"

    # ======================================================== DASHBOARD
    $dash = $wb.Worksheets.Add()
    $dash.Name = "Dashboard"
    foreach ($col in @("A", "B", "C", "D", "E", "F", "G", "H", "I", "J", "K", "L")) { ColW $dash $col 13.5 }
    ColW $dash "N" 16
    try { $dash.TabColor = $NAVY } catch {}
    TitleBar $dash "A1:L1" "Medical Cost Analysis - Insurance Charges by Region, BMI and Smoking" 16
    $dash.Rows.Item(1).RowHeight = 34
    $wsSub = $dash.Range("A2:L2"); $wsSub.Merge()
    $c = Put $dash "A2" "1,338 insured individuals  |  Every figure on this sheet is a live Excel formula over the MedicalData table  |  Edit only the input columns A:G on the Data sheet - everything else updates. See the Guide sheet for definitions and refresh rules."
    Fill $wsSub (Rgb "D9E2F3"); Fnt $c 10 $false $NAVY $true; $c.WrapText = $true; Center $c
    $dash.Rows.Item(2).RowHeight = 30

    function Card($ws, [string]$cols, [int]$labelRow, [string]$label, [string]$formula, [string]$fmt, [string]$context, [bool]$highlight = $false) {
        $parts = $cols -split ":"
        $c1 = $parts[0]; $c2 = $parts[1]
        $labRng = "${c1}${labelRow}:${c2}${labelRow}"
        $valRng = "${c1}$($labelRow + 1):${c2}$($labelRow + 1)"
        $ctxRng = "${c1}$($labelRow + 2):${c2}$($labelRow + 2)"
        $ws.Range($labRng).Merge()
        $lc = Put $ws "${c1}${labelRow}" $label
        Fill $ws.Range($labRng) $(if ($highlight) { (Rgb "BF8F00") } else { $NAVY })
        Fnt $lc 10.5 $true $WHITE; Center $lc
        $ws.Range($valRng).Merge()
        $vc = $ws.Cells.Item($labelRow + 1, $ws.Range("${c1}1").Column)
        $vc.Formula = $formula; $vc.NumberFormat = $fmt
        Fill $ws.Range($valRng) $(if ($highlight) { $AMBER } else { $LIGHT })
        Fnt $vc 16 $true $NAVY; Center $vc
        $ws.Range($ctxRng).Merge()
        $xc = $ws.Cells.Item($labelRow + 2, $ws.Range("${c1}1").Column)
        if ($context.StartsWith("=")) { $xc.Formula = $context } else { $xc.Value2 = $context }
        Fill $ws.Range($ctxRng) $(if ($highlight) { $AMBER } else { $LIGHT })
        Fnt $xc 8.5 $false $GREY; Center $xc
        Borders $ws.Range("${c1}${labelRow}:${c2}$($labelRow + 2)")
    }

    SectionBar $dash "A4:L4" "KEY FIGURES"
    Card $dash "A:B" 5 "Individuals" '=COUNTA(MedicalData[Age])' $FMT_INT "rows in MedicalData"
    Card $dash "C:D" 5 "Total charges" '=SUM(MedicalData[Charges])' $FMT_MONEY0 "sum of Charges"
    Card $dash "E:F" 5 "Average charge" '=AVERAGE(MedicalData[Charges])' $FMT_MONEY2 "mean charge per person"
    Card $dash "G:H" 5 "Average BMI" '=AVERAGE(MedicalData[BMI])' $FMT_BMI "mean of the BMI column"
    Card $dash "I:J" 5 "Smokers" '=COUNTIF(MedicalData[Smoker],"yes")' $FMT_INT '=TEXT(COUNTIF(MedicalData[Smoker],"yes")/COUNTA(MedicalData[Age]),"0.0%")&" of all records"'
    Card $dash "K:L" 5 "Smokers with BMI over 30 (avg)" '=AVERAGEIFS(MedicalData[Charges],MedicalData[Smoker],"yes",MedicalData[BMI Group],"Over 30")' $FMT_MONEY2 '=COUNTIFS(MedicalData[Smoker],"yes",MedicalData[BMI Group],"Over 30")&" people ("&TEXT(COUNTIFS(MedicalData[Smoker],"yes",MedicalData[BMI Group],"Over 30")/COUNTA(MedicalData[Age]),"0.0%")&")"' $true

    SectionBar $dash "A9:L9" "HEADLINE ANSWERS - the core comparisons"
    Card $dash "A:D" 10 "Non-smokers - average charge" '=AVERAGEIF(MedicalData[Smoker],"no",MedicalData[Charges])' $FMT_MONEY2 "core answer: non-smokers"
    Card $dash "E:H" 10 "Smokers - average charge" '=AVERAGEIF(MedicalData[Smoker],"yes",MedicalData[Charges])' $FMT_MONEY2 '=TEXT(AVERAGEIF(MedicalData[Smoker],"yes",MedicalData[Charges])/AVERAGEIF(MedicalData[Smoker],"no",MedicalData[Charges]),"0.0")&"x the non-smoker average"'
    Card $dash "I:L" 10 "Smokers with BMI over 30 - average charge" '=AVERAGEIFS(MedicalData[Charges],MedicalData[Smoker],"yes",MedicalData[BMI Group],"Over 30")' $FMT_MONEY2 '=TEXT(AVERAGEIFS(MedicalData[Charges],MedicalData[Smoker],"yes",MedicalData[BMI Group],"Over 30")/AVERAGEIFS(MedicalData[Charges],MedicalData[Smoker],"no",MedicalData[BMI Group],"Over 30"),"0.0")&"x non-smokers with BMI over 30"' $true

    # --- segment explorer
    SectionBar $dash "A14:L14" "SEGMENT EXPLORER - pick a dimension and a group (macro-free, list-driven)"
    $dash.Range("A15:C15").Merge(); $c = Put $dash "A15" "Dimension"; Fnt $c 10 $true $NAVY
    $dash.Range("D15:F15").Merge(); $c = Put $dash "D15" "Group"; Fnt $c 10 $true $NAVY
    $dash.Range("G15:H15").Merge(); $c = Put $dash "G15" "Metric"; Fnt $c 10 $true $WHITE
    Fill $dash.Range("G15:H15") $NAVY; Center $dash.Range("G15:H15")
    $dash.Range("I15:L15").Merge(); $c = Put $dash "I15" "Value (live)"; Fnt $c 10 $true $WHITE
    Fill $dash.Range("I15:L15") $NAVY; Center $dash.Range("I15:L15")

    $dash.Range("A16:C16").Merge()
    Put $dash "A16" "BMI Group" | Out-Null
    Fill $dash.Range("A16:C16") $AMBER; Fnt $dash.Range("A16") 12 $true $NAVY; Center $dash.Range("A16")
    AddListValidation $dash.Range("A16") '"Region,North-South,East-West,BMI Group,Smoker,Sex,Children"'

    $dash.Range("D16:F16").Merge()
    Put $dash "D16" "Over 30" | Out-Null
    Fill $dash.Range("D16:F16") $AMBER; Fnt $dash.Range("D16") 12 $true $NAVY; Center $dash.Range("D16")

    Put $dash "N15" "dim key (helper)" | Out-Null
    $dash.Range("N16").Formula = '=IF($A$16="Region","Region",IF($A$16="North-South","NorthSouth",IF($A$16="East-West","EastWest",IF($A$16="BMI Group","BMIGroup",IF($A$16="Smoker","Smoker",IF($A$16="Sex","Sex","Children"))))))'
    $dash.Range("N16").Font.Color = $GREY
    AddListValidation $dash.Range("D16") '=INDIRECT("dim_"&$N$16)'

    $metrics = @(
        @{ Label = "Records"; Key = "Count"; Fmt = $FMT_INT },
        @{ Label = "Share of records"; Key = "Share"; Fmt = $FMT_PCT },
        @{ Label = "Total charges"; Key = "Total"; Fmt = $FMT_MONEY0 },
        @{ Label = "Average charges"; Key = "AvgCh"; Fmt = $FMT_MONEY2 },
        @{ Label = "Average BMI"; Key = "AvgBMI"; Fmt = $FMT_BMI },
        @{ Label = "Smoker % within segment"; Key = "Smoker"; Fmt = $FMT_PCT }
    )
    $mr = 16
    foreach ($m in $metrics) {
        $dash.Range("G${mr}:H${mr}").Merge()
        $lc = Put $dash "G$mr" $m.Label; Fnt $lc 10 $false $DARK
        Fill $dash.Range("G${mr}:H${mr}") $LIGHT
        $dash.Range("I${mr}:L${mr}").Merge()
        $formula = $null; $firstPart = $true
        foreach ($d in $dims) {
            $b = $blocks[$d.Key]
            $matchExpr = "MATCH(IFERROR(VALUE(`$D`$16),`$D`$16),'Calc'!`$$($b.Labels),0)"
            $piece = "INDEX('Calc'!`$$($b[$m.Key]),$matchExpr)"
            if ($firstPart) { $formula = "=IF(`$N`$16=`"$($d.Key)`",$piece"; $firstPart = $false }
            else { $formula += ",IF(`$N`$16=`"$($d.Key)`",$piece" }
        }
        $formula += ",0"
        $formula += ")" * 7
        $vc = $dash.Cells.Item($mr, 9)
        $vc.Formula = $formula; $vc.NumberFormat = $m.Fmt
        Fnt $vc 11 $true $NAVY; Center $vc
        $mr++
    }
    Borders $dash.Range("A16:L21")
    Note $dash "A22:F24" "How it works: the Group list follows the Dimension (data validation =INDIRECT over named ranges dim_Region, dim_BMIGroup, ... on the hidden Calc sheet). Results are INDEX/MATCH lookups into per-dimension COUNTIF/SUMIF/AVERAGEIF blocks - no macros. Try Dimension = Region, Group = southeast." 78

    SectionBar $dash "A25:L25" "KEY FINDINGS - from the shipped 1,338 records"
    $findings = @(
        "Smoking dominates the bill: smokers average `$32,050.23 vs `$8,434.27 for non-smokers (3.8x). Smokers are 20.5% of records but 49.5% of all charges.",
        "Highest-cost segment: 144 smokers with BMI over 30 average `$41,692.81 - 10.8% of people producing about a third (33.8%) of all charges, and 4.7x the average of non-smokers in the same BMI band.",
        "BMI gradient: average charges climb `$8,838.56 (Under 20) -> `$10,849.65 (20 to 30) -> `$15,560.93 (Over 30). Over half the dataset (52.7%) sits in the Over-30 band.",
        "Regional gaps are mostly composition: South (`$13,608.77) vs North (`$12,911.22) - but the South also carries higher average BMI (32.1 vs 29.2) and smoker share (21.6% vs 19.3%). Southeast is the most expensive region (`$14,735.41)."
    )
    $fr = 26
    foreach ($f in $findings) {
        $dash.Range("A${fr}:L${fr}").Merge()
        $c = Put $dash "A$fr" ("- " + $f)
        Fnt $c 10.5 $false $DARK; $c.WrapText = $true; $c.VerticalAlignment = -4108
        $dash.Rows.Item($fr).RowHeight = 34
        $fr++
    }

    SectionBar $dash "A31:L31" "CHARTS - live from the Analysis sheet (refresh with Data > Refresh All after editing data)"
    # charts anchored by cell offsets; sizes in points
    function AddChart($ws, [string]$anchorCell, [double]$w, [double]$h, [int]$type) {
        $a = $ws.Range($anchorCell)
        $co = $ws.ChartObjects().Add($a.Left, $a.Top, $w, $h)
        $ch = $co.Chart; $ch.ChartType = $type
        while ($ch.SeriesCollection().Count -gt 0) { $ch.SeriesCollection().Item(1).Delete() }
        return $ch
    }
    function AddSeries($ch, [string]$name, $values, $categories) {
        $s = $ch.SeriesCollection().NewSeries()
        $s.Name = $name; $s.Values = $values; $s.XValues = $categories
        return $s
    }
    function StyleChart($ch, [string]$title, [string]$axisTitle, [bool]$legend) {
        $ch.HasTitle = $true; $ch.ChartTitle.Text = $title
        $ch.ChartTitle.Font.Size = 12; $ch.ChartTitle.Font.Bold = $true; $ch.ChartTitle.Font.Name = "Calibri"
        $ch.HasLegend = $legend
        if ($legend) { $ch.Legend.Position = -4107 }
        $va = $ch.Axes(2)
        $va.TickLabels.NumberFormat = '#,##0'
        $va.HasTitle = $true; $va.AxisTitle.Text = $axisTitle
        $va.AxisTitle.Font.Size = 10
        # Re-assert clustered columns AFTER series are added: through
        # PowerShell COM the initial ChartType set can be lost, leaving
        # the chart as percent-stacked (all bars normalized to 100%).
        try { $ch.ChartType = 53 } catch {}   # xlColumnClustered
    }
    # chart 1: average charges by BMI group (Analysis BMI table col E)
    $bF = $addr.BMI.First; $bL = $addr.BMI.Last
    $ch1 = AddChart $dash "A32" 470 195 53
    AddSeries $ch1 "Average charges" $ana.Range("E$bF`:E$bL") $ana.Range("A$bF`:A$bL") | Out-Null
    StyleChart $ch1 "Average charges by BMI group" "Average charges ($)" $false
    try { $s1 = $ch1.SeriesCollection().Item(1); $s1.Format.Fill.Solid(); $s1.Format.Fill.ForeColor.RGB = $MIDBLUE; $s1.DataLabels.ShowValue = $true; $s1.DataLabels.NumberFormat = '$#,##0'; $s1.DataLabels.Font.Size = 9 } catch {}
    # chart 2: smoker x BMI (matrix averages B=non, C=smokers)
    $aF = $addr.MatrixAvg.First; $aL = $addr.MatrixAvg.Last
    $ch2 = AddChart $dash "G32" 470 195 53
    $sA = AddSeries $ch2 "Non-smokers" $ana.Range("B$aF`:B$aL") $ana.Range("A$aF`:A$aL")
    $sB = AddSeries $ch2 "Smokers" $ana.Range("C$aF`:C$aL") $ana.Range("A$aF`:A$aL")
    StyleChart $ch2 "Average charges - smoking within each BMI group" "Average charges ($)" $true
    try { $sA.Format.Fill.Solid(); $sA.Format.Fill.ForeColor.RGB = $NAVY } catch {}
    try { $sB.Format.Fill.Solid(); $sB.Format.Fill.ForeColor.RGB = $ORANGE; $sB.DataLabels.ShowValue = $true; $sB.DataLabels.NumberFormat = '$#,##0'; $sB.DataLabels.Font.Size = 9 } catch {}
    # chart 3: average charges by region
    $rF = $addr.Region.First; $rL = $addr.Region.Last
    $ch3 = AddChart $dash "A47" 440 195 53
    AddSeries $ch3 "Average charges" $ana.Range("E$rF`:E$rL") $ana.Range("A$rF`:A$rL") | Out-Null
    StyleChart $ch3 "Average charges by region" "Average charges ($)" $false
    try { $s3 = $ch3.SeriesCollection().Item(1); $s3.Format.Fill.Solid(); $s3.Format.Fill.ForeColor.RGB = $TEAL; $s3.DataLabels.ShowValue = $true; $s3.DataLabels.NumberFormat = '$#,##0'; $s3.DataLabels.Font.Size = 9 } catch {}

    $dash.Range("H48:L48").Merge()
    $c = Put $dash "H48" "How to read these charts"; Fnt $c 11 $true $NAVY
    $readNotes = @(
        "Averages are means - a small number of very high charges (max `$63,770.43) pulls them up. The Analysis sheet and validator also track medians in the project documentation.",
        "The smoking gap appears in every BMI band and widens sharply above BMI 30 (chart 2, orange).",
        "Region alone explains little: southeast leads mainly because it combines the highest average BMI (33.4) with the highest smoker share (25.0%)."
    )
    $nr = 49
    foreach ($t2 in $readNotes) {
        $dash.Range("H${nr}:L${nr}").Merge()
        $c = Put $dash "H$nr" ("- " + $t2)
        Fnt $c 10 $false $DARK; $c.WrapText = $true; $c.VerticalAlignment = -4108
        $dash.Rows.Item($nr).RowHeight = 58
        $nr++
    }
    FreezeAt $dash "A4" $excel
    PrintSetup $dash 2 8 1 1 "A1:L62"

    # =========================================================== GUIDE
    $guide = $wb.Worksheets.Add()
    $guide.Name = "Guide"
    ColW $guide "A" 26; ColW $guide "B" 34; ColW $guide "C" 34; ColW $guide "D" 22
    ColW $guide "E" 22; ColW $guide "F" 22; ColW $guide "G" 22
    try { $guide.TabColor = $GREY } catch {}
    TitleBar $guide "A1:G1" "Guide - Medical Cost Analysis workbook" 14
    $guide.Rows.Item(1).RowHeight = 28
    $gr = 3
    function GSection($ws, [ref]$rowRef, [string]$text) {
        SectionBar $ws "A$($rowRef.Value):G$($rowRef.Value)" $text
        $rowRef.Value++
    }
    function GPara($ws, [ref]$rowRef, [string]$text, [double]$h = 44) {
        $ws.Range("A$($rowRef.Value):G$($rowRef.Value)").Merge()
        $c = Put $ws "A$($rowRef.Value)" $text
        Fnt $c 10.5 $false $DARK; $c.WrapText = $true; $c.VerticalAlignment = -4108
        $ws.Rows.Item($rowRef.Value).RowHeight = $h
        $rowRef.Value++
    }
    GSection $guide ([ref]$gr) "What this workbook is"
    GPara $guide ([ref]$gr) "A live Excel analysis of 1,338 insured individuals: age, sex, BMI, children, smoker status, region (northeast / northwest / southeast / southwest) and annual insurance charges. Three derived columns group every person (North/South, East/West, BMI band); formula tables, four PivotTables, a KPI dashboard with an interactive Segment Explorer, native charts and reconciliation checks all read from the same MedicalData table - edit the inputs once and every view follows." 58
    GSection $guide ([ref]$gr) "Sheet map"
    HeaderRow $guide $gr @("Sheet", "Contents") 1
    $guide.Range("B$gr`:G$gr").Merge(); $gr++
    $sheetMap = @(
        @("Dashboard", "KPI cards, headline answers, Segment Explorer (dimension + group dropdowns), key findings and three live charts. Start here."),
        @("Guide", "This sheet: definitions, refresh rules, formula logic, limitations and disclaimer."),
        @("Data", "Table MedicalData (A1:J1339). Columns A:G are inputs - the only cells to edit. H:J are formula columns (North/South, East/West, BMI group)."),
        @("Analysis", "Eight live formula tables (region, North/South, East/West, BMI group, smoker, smoker x BMI matrix, sex, children) plus PASS/FAIL reconciliation checks."),
        @("Pivot Tables", "Four live PivotTables over MedicalData. Refresh with Data > Refresh All after editing data."),
        @("Calc (hidden)", "One COUNTIF/SUMIF/AVERAGEIF block per grouping dimension; powers the Dashboard Segment Explorer via INDEX/MATCH.")
    )
    foreach ($sm in $sheetMap) {
        $guide.Cells.Item($gr, 1).Value2 = $sm[0]; $guide.Cells.Item($gr, 1).Font.Bold = $true
        $guide.Range("B${gr}:G${gr}").Merge()
        $c = Put $guide "B$gr" $sm[1]; $c.WrapText = $true; Fnt $c 10 $false $DARK
        $guide.Rows.Item($gr).RowHeight = 30
        $gr++
    }
    GSection $guide ([ref]$gr) "Definitions"
    $defs = @(
        "Region groups: southwest + southeast = South; northwest + northeast = North. southeast + northeast = East; southwest + northwest = West. Any other region text produces the label Check in the derived columns (and fails a check on the Analysis sheet) - fix the typo instead of deleting the flag.",
        "BMI bands: Under 20 when BMI < 20; 20 to 30 when 20 <= BMI <= 30; Over 30 when BMI > 30. Exactly 30 counts as 20 to 30 (2 records in this dataset); no record has BMI exactly 20.",
        "Smoker column: yes / no (lowercase, enforced by a dropdown list). Sex: female / male. Region: the four values above (dropdown list on the Data sheet)."
    )
    foreach ($d2 in $defs) { GPara $guide ([ref]$gr) ("- " + $d2) 44 }
    GSection $guide ([ref]$gr) "Core analyses - where each answer lives"
    $guide.Range("A${gr}:C${gr}").Merge()
    $hc = Put $guide "A$gr" "Analysis"; Fill $guide.Range("A${gr}:C${gr}") $NAVY; Fnt $hc 10 $true $WHITE; Center $hc
    $guide.Range("D${gr}:G${gr}").Merge()
    $hc = Put $guide "D$gr" "Where"; Fill $guide.Range("D${gr}:G${gr}") $NAVY; Fnt $hc 10 $true $WHITE; Center $hc
    Borders $guide.Range("A${gr}:G${gr}")
    $gr++
    $coreMap = @(
        @("1. North vs South - records, total charges, average BMI (and average charges)", "Analysis section 2; Pivot Tables block 1; Dashboard headline cards."),
        @("2. East vs West - records, total charges, average BMI (and average charges)", "Analysis section 3; Pivot Tables block 2."),
        @("3. BMI bands - records and average charges per band (plus totals and average BMI)", "Analysis section 4; Pivot Tables block 3; Dashboard chart 1."),
        @("4. Average charges for non-smokers", "Analysis section 5; Dashboard headline card (Non-smokers)."),
        @("5. Average charges for smokers with BMI over 30", "Analysis section 6 matrix (highlighted cell); Dashboard KPI card; Pivot Tables block 4.")
    )
    foreach ($cm in $coreMap) {
        $guide.Range("A${gr}:C${gr}").Merge()
        $c = Put $guide "A$gr" $cm[0]; $c.WrapText = $true; Fnt $c 10 $false $DARK
        $guide.Range("D${gr}:G${gr}").Merge()
        $c2 = Put $guide "D$gr" $cm[1]; $c2.WrapText = $true; Fnt $c2 10 $false $DARK
        $guide.Rows.Item($gr).RowHeight = 32
        $gr++
    }
    GSection $guide ([ref]$gr) "How to update the data"
    $steps = @(
        "1. Edit only columns A:G on the Data sheet (the blue table MedicalData). Never type over H:J - they are formulas. To add people, type in the next empty row directly under the table: Excel extends the table and the formulas follow.",
        "2. Use the dropdowns for Sex, Smoker and Region so labels stay consistent; a mistyped region shows Check in H:J and turns the Analysis checks to FAIL.",
        "3. Run Data > Refresh All so the four PivotTables (and their charts' source tables) pick up the new values, then confirm every check on the Analysis sheet reads PASS.",
        "4. The Dashboard Segment Explorer needs no refresh: its COUNTIF/SUMIF blocks on Calc and all KPI formulas recalculate automatically."
    )
    foreach ($s2 in $steps) { GPara $guide ([ref]$gr) $s2 40 }
    GSection $guide ([ref]$gr) "Formula logic"
    $flogic = @(
        "Data H (North South Group): =IF(OR(Region=""southwest"", Region=""southeast""), ""South"", IF(OR(Region=""northwest"", Region=""northeast""), ""North"", ""Check"")). Data I (East West Group) mirrors this for East/West. Data J (BMI Group): =IF(BMI<20, ""Under 20"", IF(BMI<=30, ""20 to 30"", ""Over 30"")).",
        "Analysis tables: COUNTIF for records, SUMIF for total charges, AVERAGEIF for average charges/BMI, COUNTIFS/AVERAGEIFS for the smoker x BMI matrix, COUNTIF(..., ""yes"")/records for smoker %. All criteria reference the MedicalData table columns, so the tables survive row insertions inside the table.",
        "Dashboard KPIs: COUNTA / SUM / AVERAGE / COUNTIF / AVERAGEIFS over MedicalData. Segment Explorer: INDEX+MATCH into the Calc blocks, switched by two dropdowns (the Group list itself is =INDIRECT(""dim_""&key) over named ranges). No macros anywhere."
    )
    foreach ($f2 in $flogic) { GPara $guide ([ref]$gr) $f2 52 }
    GSection $guide ([ref]$gr) "Data quality and limitations"
    $limits = @(
        "- One exact duplicate record exists in the shipped data (19, male, BMI 30.59, 0 children, non-smoker, northwest, `$1,639.56 - twice). It is kept faithful to the source; removing or keeping it does not change any headline figure at the shown precision.",
        "- Averages are means and are pulled up by very expensive cases (maximum charge `$63,770.43; overall median `$9,382.03 vs mean `$13,270.42). North vs South reverses at the median (North `$9,644.25 > South `$8,978.19) - read means together with counts and shares, not alone.",
        "- Small cells: smokers with BMI under 20 (n=9) and the 4-/5-children groups (n=25, n=18) have unstable averages. The workbook keeps them visible but flags them here and on the Analysis sheet.",
        "- Charges in this public sample dataset are simulated values for analysis practice. They must not be used for pricing, underwriting or any medical or financial decision."
    )
    foreach ($l2 in $limits) { GPara $guide ([ref]$gr) $l2 52 }
    GSection $guide ([ref]$gr) "Disclaimer"
    GPara $guide ([ref]$gr) "All figures describe the shipped 1,338-record sample only. Regional, BMI and smoking comparisons are descriptive - this workbook performs no causal modelling and no statistical significance testing. Do not use it for insurance pricing, underwriting, healthcare or financial decisions." 44
    $guideLast = $gr - 1
    FreezeAt $guide "A3" $excel
    PrintSetup $guide 1 9 1 0 "A1:G$guideLast"
    $guide.PageSetup.PrintTitleRows = '1:1'

    # --- workbook order + properties + save
    # Reorder sheets. Calc is temporarily shown: Excel silently refuses
    # moves relative to a hidden sheet through COM. Loop until the order
    # matches (each pass places at least the first misplaced sheet).
    $desired = @("Dashboard", "Guide", "Data", "Analysis", "Pivot Tables", "Calc")
    try { $calc.Visible = -4142 } catch {}   # xlSheetVisible
    for ($pass = 0; $pass -lt 3; $pass++) {
        for ($i = 0; $i -lt $desired.Count; $i++) {
            $target = $wb.Worksheets.Item($desired[$i])
            $before = $wb.Worksheets.Item($i + 1)
            if ($target.Name -ne $before.Name) {
                try { $target.Move($before) } catch {}
            }
        }
        $now = @($wb.Worksheets | ForEach-Object { $_.Name })
        if (($now -join ",") -eq ($desired -join ",")) { break }
    }
    try { $calc.Visible = 0 } catch {}       # xlSheetHidden
    Write-Output ("Sheet order: " + ((@($wb.Worksheets | ForEach-Object { $_.Name })) -join ", "))
    try {
        $props = $wb.BuiltinDocumentProperties
        $props.Item("Title").Value = "Medical Cost Analysis - Insurance Charges by Region, BMI and Smoking"
        $props.Item("Subject").Value = "Live Excel analysis of 1,338 insured individuals (MedicalData)"
        $props.Item("Keywords").Value = "Excel, PivotTable, COUNTIFS, AVERAGEIFS, medical insurance charges, BMI, smoking"
    } catch {}
    $wb.Worksheets.Item("Dashboard").Activate()
    $dash.Range("A1").Select()
    $wb.RefreshAll()
    $excel.CalculateFull()
    $wb.Save()
    Write-Output "Built $Output"
    $wb.Close($false)
} finally {
    $excel.Quit()
    [System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null
}
Write-Output "Done."

