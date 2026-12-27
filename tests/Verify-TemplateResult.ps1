param(
    [Parameter(Mandatory)] [string] $Template,
    [Parameter(Mandatory)] [string] $Result
)

$ErrorActionPreference = 'Stop'
$sourcePath = (Resolve-Path -LiteralPath $Template).Path
$resultPath = (Resolve-Path -LiteralPath $Result).Path
$before = Get-FileHash -LiteralPath $sourcePath,$resultPath

function Verify($Condition, [string] $Message) { if (-not $Condition) { throw $Message } }

$excel = New-Object -ComObject Excel.Application
$excel.DisplayAlerts = $false
$excel.AutomationSecurity = 3
$source = $resultBook = $null
try {
    $source = $excel.Workbooks.Open($sourcePath,0,$true)
    $resultBook = $excel.Workbooks.Open($resultPath,0,$true)
    $excel.Calculate()
    $a = $source.Worksheets.Item('销售单')
    $b = $resultBook.Worksheets.Item('销售单')
    Verify ($resultBook.Worksheets.Count -eq 2) 'Original worksheet count changed.'
    Verify ($b.Range('A1:D1').MergeCells -eq $true -and $b.Range('A1').Value2 -ceq '销售日志') 'Merged title or title text changed.'
    Verify ($b.Range('B4').Value2 -ceq '订单号' -and $b.Range('C4').Value2 -ceq '销售额') 'Template headers changed.'
    Verify ($b.Range('B5').Value2 -ceq '0001' -and $null -eq $a.Range('B5').Value2) 'Leading zero or source blank did not survive.'
    Verify ($b.Range('C5').Value2 -eq 100.5 -and $b.Range('C5').Text -eq '100.50') 'Amount type/display wrong.'
    Verify ($b.Range('C5').NumberFormat -ceq $a.Range('C5').NumberFormat -and
        $b.Range('C5').Interior.Color -eq $a.Range('C5').Interior.Color -and
        $b.Range('C5').RowHeight -eq $a.Range('C5').RowHeight -and
        $b.Columns.Item('C').ColumnWidth -eq $a.Columns.Item('C').ColumnWidth) 'Original format or layout changed.'
    Verify ($b.Range('D5').Formula -ceq $a.Range('D5').Formula -and $b.Range('D5').Value2 -eq 201) 'Formula or recalculated result wrong.'
    Verify ($b.Range('F5').Formula -ceq $a.Range('F5').Formula -and $b.Range('F5').Value2 -eq 170) 'Total formula or recalculated value wrong.'
    Verify ($b.Range('H6').Value2 -ceq '这条说明需要保留') 'Content outside the area was changed.'
    $notes = $resultBook.Worksheets.Item('备注')
    Verify ($notes.Range('A1').Value2 -ceq '请保留这张表' -and $notes.Range('B2').Formula -ceq '=3*7') 'Other sheet or formula changed.'
    Verify ($null -eq $b.Range('B10').Value2 -and $null -eq $b.Range('C10').Value2) 'Unfilled template rows changed.'
    "PASS Excel $($excel.Version): workbook layout, styles, data types, unchanged formulas and recalculated total 170.00."
} finally {
    if ($resultBook) { $resultBook.Close($false); [Runtime.InteropServices.Marshal]::FinalReleaseComObject($resultBook) | Out-Null }
    if ($source) { $source.Close($false); [Runtime.InteropServices.Marshal]::FinalReleaseComObject($source) | Out-Null }
    $excel.Quit()
    [Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel) | Out-Null
}
Verify (-not (Compare-Object $before (Get-FileHash -LiteralPath $sourcePath,$resultPath) -Property Path,Hash)) 'Readback changed a file.'
