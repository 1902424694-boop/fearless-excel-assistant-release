param(
    [Parameter(Mandatory)] [string] $Template,
    [Parameter(Mandatory)] [string] $Result
)

$ErrorActionPreference = 'Stop'
$originalPath = (Resolve-Path -LiteralPath $Template).Path
$resultPath = (Resolve-Path -LiteralPath $Result).Path
$before = Get-FileHash -LiteralPath $originalPath,$resultPath

function Require([bool] $Condition, [string] $Message) {
    if (!$Condition) { throw $Message }
}
function Amount-Is($Value, [double] $Expected) {
    ($Value -is [double]) -and ([Math]::Abs($Value - $Expected) -lt 0.0000001)
}
function Require-Layout($OriginalSheet, $ResultSheet, [string] $Cell) {
    $a = $OriginalSheet.Range($Cell)
    $b = $ResultSheet.Range($Cell)
    Require ($a.NumberFormat -ceq $b.NumberFormat -and $a.Interior.Color -eq $b.Interior.Color -and
        $a.RowHeight -eq $b.RowHeight -and $a.ColumnWidth -eq $b.ColumnWidth) "Cell formatting changed at $Cell."
}

$excel = New-Object -ComObject Excel.Application
$excel.DisplayAlerts = $false
$excel.AutomationSecurity = 3
$excel.EnableEvents = $false
$sourceBook = $resultBook = $null
try {
    $sourceBook = $excel.Workbooks.Open($originalPath,0,$true)
    $excel.Calculation = -4105
    $resultBook = $excel.Workbooks.Open($resultPath,0,$true)
    $a = $sourceBook.Worksheets.Item('交付单')
    $b = $resultBook.Worksheets.Item('交付单')
    Require ($sourceBook.Worksheets.Count -eq 3 -and $resultBook.Worksheets.Count -eq 3) 'Worksheet count changed.'
    foreach ($index in 1..3) {
        $originalSheet = $sourceBook.Worksheets.Item($index)
        $resultSheet = $resultBook.Worksheets.Item($index)
        Require ($originalSheet.Name -ceq $resultSheet.Name -and $originalSheet.Visible -eq $resultSheet.Visible) "Sheet order, name or visibility changed at $index."
    }
    Require ($b.Range('A1:E1').MergeCells -eq $true -and $b.Range('A1').Value2 -ceq '四月交付记录' -and
        $a.Range('A1').Font.Bold -eq $b.Range('A1').Font.Bold) 'Merged title or its appearance changed.'
    foreach ($cell in 'B4','C4','D4','E4','J6') {
        Require ($a.Range($cell).Value2 -ceq $b.Range($cell).Value2) "Template content changed at $cell."
    }
    foreach ($cell in 'B5','C5','D5','E5','B6','C6','D6','E6','B7','C7','D7','E7') {
        Require ($null -eq $a.Range($cell).Value2) "Original template was filled at $cell."
        Require-Layout $a $b $cell
    }
    Require ($b.Range('B5').Value2 -is [string] -and $b.Range('B5').Value2 -ceq '0007' -and
        $b.Range('B6').Value2 -is [string] -and $b.Range('B6').Value2 -ceq '0008') 'Order numbers from the two sheets did not keep their leading zeros.'
    Require ((Amount-Is $b.Range('C5').Value2 ([datetime]'2026-04-07').ToOADate()) -and $b.Range('C5').Text -eq '2026-04-07' -and
        (Amount-Is $b.Range('C6').Value2 ([datetime]'2026-04-15').ToOADate()) -and $b.Range('C6').Text -eq '2026-04-15') 'Dates lost their numeric type or date display format.'
    Require ((Amount-Is $b.Range('D5').Value2 123.45) -and $b.Range('D5').Text -eq '¥123.45' -and
        (Amount-Is $b.Range('D6').Value2 56.70) -and $b.Range('D6').Text -eq '¥56.70') 'Amounts lost their numeric type or two-place display format.'
    Require ((Amount-Is $b.Range('E5').Value2 0.25) -and $b.Range('E5').Text -eq '25.0%' -and
        (Amount-Is $b.Range('E6').Value2 0.75) -and $b.Range('E6').Text -eq '75.0%') 'Percentage values or format changed.'
    Require ($b.Range('E5').Borders.Item(9).LineStyle -eq $a.Range('E5').Borders.Item(9).LineStyle) 'Original template borders changed.'
    Require ($null -eq $b.Range('B7').Value2 -and $null -eq $b.Range('C7').Value2 -and $null -eq $b.Range('D7').Value2) 'An unfilled template row changed.'
    "PASS Excel preserved the three original tabs, sheet order and hidden state, merged title, styles and unaffected cells. Dates, amounts and percentage values are numeric."

    $notes = $resultBook.Worksheets.Item('备注')
    $hidden = $resultBook.Worksheets.Item('校验')
    Require ($notes.Range('A1').Value2 -ceq '模板说明' -and $notes.Range('B2').Formula -ceq '=3*7') 'Unselected notes sheet changed.'
    Require ($hidden.Visible -eq 0 -and $hidden.Range('B1').Formula -ceq $sourceBook.Worksheets.Item('校验').Range('B1').Formula) 'Hidden formula sheet changed.'
    Require ($a.Range('F5').Formula -ceq $b.Range('F5').Formula -and $a.Range('G5').Formula -ceq $b.Range('G5').Formula) 'Template formula text changed.'
    Require ((Amount-Is $a.Range('G5').Value2 0) -and (Amount-Is $b.Range('F5').Value2 246.9) -and
        (Amount-Is $b.Range('G5').Value2 180.15) -and (Amount-Is $hidden.Range('B1').Value2 180.15)) 'Opening the saved workbook did not automatically recalculate current values.'
    $excel.CalculateFullRebuild()
    Require ((Amount-Is $b.Range('G5').Value2 180.15) -and (Amount-Is $hidden.Range('B1').Value2 180.15) -and
        (Amount-Is $notes.Range('B2').Value2 21)) 'Excel full formula rebuild returned the wrong results.'
    'PASS automatic Excel recalculation after open and CalculateFullRebuild produced row 246.90, sum and hidden-sheet cross-reference 180.15, and notes formula 21.'

    Require ($a.Hyperlinks.Count -eq 2 -and $b.Hyperlinks.Count -eq 2) 'An out-of-range hyperlink was lost or an extra link was created.'
    foreach ($cell in 'F2','H2') {
        $originalLink = $a.Range($cell).Hyperlinks.Item(1)
        $resultLink = $b.Range($cell).Hyperlinks.Item(1)
        Require ($originalLink.Address -ceq $resultLink.Address -and $originalLink.SubAddress -ceq $resultLink.SubAddress -and
            $a.Range($cell).Value2 -ceq $b.Range($cell).Value2) "External address, internal target or display text changed at $cell."
    }
    'PASS internal and external hyperlink targets and labels outside the fill range were preserved.'
} finally {
    if ($resultBook) { $resultBook.Close($false); [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($resultBook) }
    if ($sourceBook) { $sourceBook.Close($false); [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($sourceBook) }
    $excel.Quit()
    [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel)
}
Require (!(Compare-Object $before (Get-FileHash -LiteralPath $originalPath,$resultPath) -Property Path, Hash)) 'Read-only Excel verification changed a workbook hash.'
