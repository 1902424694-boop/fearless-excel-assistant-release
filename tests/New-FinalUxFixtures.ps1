param([Parameter(Mandatory)] [string] $Directory)

$ErrorActionPreference = 'Stop'
$folder = [IO.Path]::GetFullPath($Directory)
if (Test-Path -LiteralPath $folder) { throw 'Fixture directory already exists.' }
[void][IO.Directory]::CreateDirectory($folder)
$data = Join-Path $folder '双工作表订单.xlsx'
$template = Join-Path $folder '交付单模板.xlsx'
$conflict = Join-Path $folder '填写区带链接.xlsx'
$corrupt = Join-Path $folder '截断的订单.xlsx'

function Set-Order($Sheet, [string] $Id, [datetime] $Date, [double] $Amount, [double] $Progress, [string] $Formula) {
    $Sheet.Range('A1').Value2 = '订单号'
    $Sheet.Range('B1').Value2 = '交付日'
    $Sheet.Range('C1').Value2 = '金额'
    $Sheet.Range('D1').Value2 = '进度'
    $Sheet.Range('A2').NumberFormat = '@'
    $Sheet.Range('A2').Value2 = $Id
    $Sheet.Range('B2').NumberFormat = 'yyyy-mm-dd'
    $Sheet.Range('B2').Value2 = $Date.ToOADate()
    $Sheet.Range('C2').NumberFormat = '"¥"0.00'
    if ($Formula) { $Sheet.Range('C2').Formula = $Formula }
    else { $Sheet.Range('C2').Value2 = $Amount }
    $Sheet.Range('D2').NumberFormat = '0.0%'
    $Sheet.Range('D2').Value2 = $Progress
}

$excel = New-Object -ComObject Excel.Application
$excel.DisplayAlerts = $false
$excel.AutomationSecurity = 3
$excel.EnableEvents = $false
$book = $null
try {
    $book = $excel.Workbooks.Add(-4167)
    $first = $book.Worksheets.Item(1)
    $first.Name = '北区'
    Set-Order $first '0007' ([datetime]'2026-04-07') 123.45 0.25 '=120+3.45'
    $second = $book.Worksheets.Add([Type]::Missing, $first)
    $second.Name = '南区'
    Set-Order $second '0008' ([datetime]'2026-04-15') 56.70 0.75 ''
    $first.Activate()
    $excel.CalculateFull()
    $book.SaveAs($data, 51)
    $book.Close($false)
    [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($book)

    $book = $excel.Workbooks.Add(-4167)
    $sheet = $book.Worksheets.Item(1)
    $sheet.Name = '交付单'
    $sheet.Range('A1:E1').Merge()
    $sheet.Range('A1').Value2 = '四月交付记录'
    $sheet.Range('A1').Font.Bold = $true
    $sheet.Range('B4').Value2 = '订单号'
    $sheet.Range('C4').Value2 = '交付日'
    $sheet.Range('D4').Value2 = '金额'
    $sheet.Range('E4').Value2 = '完成率'
    $sheet.Range('B4:E4').Interior.Color = 14540253
    $sheet.Range('B5:B8').NumberFormat = '@'
    $sheet.Range('C5:C8').NumberFormat = 'yyyy-mm-dd'
    $sheet.Range('D5:D8').NumberFormat = '"¥"0.00'
    $sheet.Range('E5:E8').NumberFormat = '0.0%'
    $sheet.Range('C5:E8').Interior.Color = 15918038
    $sheet.Range('C5:E8').Borders.Item(9).LineStyle = 1
    $sheet.Range('C5:E8').RowHeight = 24
    $sheet.Columns.Item('C').ColumnWidth = 16
    $sheet.Columns.Item('D').ColumnWidth = 19
    $sheet.Range('F5').NumberFormat = '0.00'
    $sheet.Range('F5').Formula = '=IF(D5="","",D5*2)'
    $sheet.Range('G5').NumberFormat = '0.00'
    $sheet.Range('G5').Formula = '=SUM(D5:D8)'
    $sheet.Range('J6').Value2 = '保留此说明'

    $notes = $book.Worksheets.Add([Type]::Missing,$sheet)
    $notes.Name = '备注'
    $notes.Range('A1').Value2 = '模板说明'
    $notes.Range('B2').Formula = '=3*7'
    $check = $book.Worksheets.Add([Type]::Missing,$notes)
    $check.Name = '校验'
    $check.Range('B1').Formula = "='交付单'!G5"
    $check.Visible = 0
    [void]$sheet.Hyperlinks.Add($sheet.Range('F2'), 'https://example.com/fearless-qa', '', '', '外部测试链接')
    [void]$sheet.Hyperlinks.Add($sheet.Range('H2'), '', "'备注'!A1", '', '跳到备注')
    $sheet.Activate()
    $excel.CalculateFull()
    $book.SaveAs($template, 51)

    [void]$sheet.Hyperlinks.Add($sheet.Range('C5'), '', "'备注'!A1", '', '填写区链接')
    $sheet.Range('C5').Value2 = ''
    $blankAnchor = [string]::IsNullOrEmpty($sheet.Range('C5').Value2) -and $sheet.Range('C5').Hyperlinks.Count -eq 1
    if ($sheet.Range('C5').Hyperlinks.Count -ne 1) {
        [void]$sheet.Hyperlinks.Add($sheet.Range('C5'), '', "'备注'!A1", '', '填写区链接')
    }
    $book.SaveAs($conflict, 51)
    "Excel $($excel.Version) generated two data sheets, three template sheets and external/internal links. Blank conflict anchor retained in Excel: $blankAnchor"
} finally {
    if ($null -ne $book) {
        $book.Close($false)
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($book)
    }
    $excel.Quit()
    [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel)
}

Copy-Item -LiteralPath $data -Destination $corrupt
$stream = [IO.File]::Open($corrupt, [IO.FileMode]::Open, [IO.FileAccess]::Write)
try { $stream.SetLength([long]($stream.Length / 2)) } finally { $stream.Dispose() }
"Corrupt input is a truncated copy of the Excel-generated workbook."
