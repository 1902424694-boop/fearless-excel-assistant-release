param(
    [Parameter(Mandatory)] [string] $Directory,
    [switch] $Simplified
)

$ErrorActionPreference = 'Stop'
$fixturePath = [IO.Path]::GetFullPath($Directory)
[IO.Directory]::CreateDirectory($fixturePath) | Out-Null
$fileName = if ($Simplified) { '01-官网订单.xlsx' } else { '01-官網訂單.xlsx' }
$output = [IO.Path]::Combine($fixturePath, $fileName)
if ([IO.File]::Exists($output)) { throw "Fixture already exists: $output" }

# Generate a reference fixture independently of the application exporter.
$excel = New-Object -ComObject Excel.Application
$book = $null
try {
    $excel.DisplayAlerts = $false
    $book = $excel.Workbooks.Add(-4167)
    $sheet = $book.Worksheets.Item(1)
    $channel = if ($Simplified) { '官网' } else { '官網' }
    $sheet.Name = $channel
    $sheet.Range('A2:A6').NumberFormat = '@'
    $sheet.Range('C2:C6').NumberFormat = '0.00'
    $headers = if ($Simplified) { @('订单编号', '通路', '金额', '备注') }
        else { @('訂單編號', '通路', '金額', '備註') }
    for ($column = 1; $column -le $headers.Count; $column++) {
        $sheet.Cells.Item(1, $column).Value2 = $headers[$column - 1]
    }
    $ids = @('00100', '00101', '00101', '00102', '00103')
    $channels = @($channel, $channel, $channel, '市集', $channel)
    $amounts = @('=120+0.5', 80.25, 80.25, $null, 20.25)
    $missingAmount = if ($Simplified) { '待补金额' } else { '待補金額' }
    $remarks = @($null, '已付款', '已付款', $missingAmount, '取消')
    for ($index = 0; $index -lt $ids.Count; $index++) {
        $row = $index + 2
        $sheet.Cells.Item($row, 1).Value2 = $ids[$index]
        $sheet.Cells.Item($row, 2).Value2 = $channels[$index]
        if ($index -eq 0) {
            $sheet.Cells.Item($row, 3).Formula = $amounts[$index]
        } elseif ($null -ne $amounts[$index]) {
            $sheet.Cells.Item($row, 3).Value2 = [double]$amounts[$index]
        }
        if ($null -ne $remarks[$index]) {
            $sheet.Cells.Item($row, 4).Value2 = $remarks[$index]
        }
    }
    $sheet.Range('A1:D1').Font.Bold = $true
    $sheet.Range('A1:D1').Interior.Color = 14606043
    $sheet.Columns.Item('A:D').ColumnWidth = 16
    $sheet.Range('A1:D6').AutoFilter() | Out-Null
    $blank = $book.Worksheets.Add([Type]::Missing, $sheet)
    $blank.Name = '空白表'
    $hidden = $book.Worksheets.Add([Type]::Missing, $blank)
    $hidden.Name = if ($Simplified) { '内部测试' } else { '內部測試' }
    $hidden.Cells.Item(1, 1).Value2 = if ($Simplified) { '隐藏测试列' } else { '隱藏測試欄' }
    $hidden.Cells.Item(2, 1).Value2 = if ($Simplified) { '隐藏数据' } else { '隱藏資料' }
    $hidden.Visible = 0
    $sheet.Activate()
    $excel.Calculate()
    $book.SaveAs($output, 51)
    "Generated with Excel $($excel.Version): $output"
} finally {
    if ($null -ne $book) {
        $book.Close($false)
        [Runtime.InteropServices.Marshal]::FinalReleaseComObject($book) | Out-Null
    }
    $excel.Quit()
    [Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel) | Out-Null
}
