param([Parameter(Mandatory)] [string] $Directory)

$ErrorActionPreference = 'Stop'
$folder = [IO.Path]::GetFullPath($Directory)
if ([IO.Directory]::Exists($folder)) { throw "Fixture directory already exists: $folder" }
[IO.Directory]::CreateDirectory($folder) | Out-Null
$utf8 = [Text.UTF8Encoding]::new($true)

function Csv([string] $Name, [string[]] $Lines) {
    [IO.File]::WriteAllLines((Join-Path $folder $Name), $Lines, $utf8)
}

Csv '01-官网订单.csv' @(
    '订单编号;渠道;金额;状态',
    '0001;官网;100.50;已付',
    '0002;市集;30;已付',
    '0002;市集;30;已付'
)
Csv '03-坏订单.csv' @('订单编号,渠道,金额,状态','0005,官网,11,已付,多余内容')
Csv '04-分隔符待确认.csv' @('列一,列二;列三','A,B;C')
Csv '05-列名不同.csv' @('订单编号,渠道,价格,状态','0005,官网,11,已付')
Csv '06-人员名单.csv' @('人员编号,姓名,部门','0001,林晓,行政','0001,林晓,行政','0002,何洁,')

$excel = New-Object -ComObject Excel.Application
$excel.DisplayAlerts = $false
$excel.AutomationSecurity = 3
$book = $null
try {
    $book = $excel.Workbooks.Add(-4167)
    $sheet = $book.Worksheets.Item(1)
    $sheet.Name = '补录'
    $sheet.Range('A2:A3').NumberFormat = '@'
    $headers = @('订单编号','渠道','金额','状态')
    for ($index = 0; $index -lt $headers.Count; $index++) {
        $sheet.Cells.Item(1, $index + 1).Value2 = $headers[$index]
    }
    $sheet.Range('A2').Value2 = '0003'
    $sheet.Range('A3').Value2 = '0004'
    $sheet.Range('B2').Value2 = '官网'
    $sheet.Range('B3').Value2 = '市集'
    $sheet.Range('C2').Value2 = [double]4.50
    $sheet.Range('C3').Value2 = [double]5
    $sheet.Range('D2:D3').Value2 = '已付'
    $book.SaveAs((Join-Path $folder '02-补录订单.xlsx'), 51)
    $book.Close($false)

    $book = $excel.Workbooks.Add(-4167)
    $sheet = $book.Worksheets.Item(1)
    $sheet.Name = '销售单'
    $sheet.Range('A1:D1').Merge()
    $sheet.Range('A1').Value2 = '销售日志'
    $sheet.Range('A1').Font.Bold = $true
    $sheet.Range('A1').Font.Size = 18
    $sheet.Range('B4').Value2 = '订单号'
    $sheet.Range('C4').Value2 = '销售额'
    $sheet.Range('D4').Value2 = '示例倍数'
    $sheet.Range('B4:D4').Interior.Color = 3947580
    $sheet.Range('B4:D4').Font.Color = 16777215
    $sheet.Range('B5:B13').NumberFormat = '@'
    $sheet.Range('C5:C13').NumberFormat = '0.00'
    $sheet.Range('C5:C13').Interior.Color = 14540253
    $sheet.Range('C5:C13').RowHeight = 24
    $sheet.Columns.Item('B').ColumnWidth = 18
    $sheet.Columns.Item('C').ColumnWidth = 17
    $sheet.Range('D5').Formula = '=IF(C5="","",C5*2)'
    $sheet.Range('D6').Formula = '=IF(C6="","",C6*2)'
    $sheet.Range('F4').Value2 = '合计'
    $sheet.Range('F5').Formula = '=SUM(C5:C13)'
    $sheet.Range('F5').NumberFormat = '0.00'
    $sheet.Range('H6').Value2 = '这条说明需要保留'
    $notes = $book.Worksheets.Add([Type]::Missing,$sheet)
    $notes.Name = '备注'
    $notes.Range('A1').Value2 = '请保留这张表'
    $notes.Range('B2').Formula = '=3*7'
    $sheet.Activate()
    $excel.Calculate()
    $book.SaveAs((Join-Path $folder '销售模板.xlsx'), 51)
    "Excel $($excel.Version) created independent test workbooks in $folder"
} finally {
    if ($null -ne $book) { $book.Close($false) }
    $excel.Quit()
    if ($null -ne $book) { [Runtime.InteropServices.Marshal]::FinalReleaseComObject($book) | Out-Null }
    [Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel) | Out-Null
}
