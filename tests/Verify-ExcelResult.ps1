param([Parameter(Mandatory)] [string] $Path)

$ErrorActionPreference = 'Stop'
$file = (Resolve-Path -LiteralPath $Path).Path
$hash = (Get-FileHash -LiteralPath $file).Hash
$excel = New-Object -ComObject Excel.Application
$book = $null

function Assert-Result($Condition, [string] $Description) {
    if (-not $Condition) { throw $Description }
}

try {
    $excel.DisplayAlerts = $false
    $excel.AutomationSecurity = 3
    # Open read-only with no link updates and Excel's default load mode.
    $book = $excel.Workbooks.Open($file, 0, $true)
    Assert-Result ($book.Worksheets.Count -eq 2) 'Expected two worksheets.'
    $data = $book.Worksheets.Item('处理结果')
    $summary = $book.Worksheets.Item('分组统计')
    Assert-Result ($data.UsedRange.Rows.Count -eq 7 -and $data.UsedRange.Columns.Count -eq 5) 'Wrong processing result dimensions.'
    Assert-Result ($summary.UsedRange.Rows.Count -eq 4 -and $summary.UsedRange.Columns.Count -eq 3) 'Wrong group summary dimensions.'
    $ids = @('00100', '00101', '00104', '00105', '00106', '00102')
    for ($index = 0; $index -lt $ids.Count; $index++) {
        Assert-Result ($data.Cells.Item($index + 2, 1).Value2 -ceq $ids[$index]) 'Incorrect ID, leading zero or numeric sort order.'
    }
    Assert-Result ($data.Range('C2').Value2 -eq 120.5 -and $data.Range('C2').HasFormula -eq $false) 'Expected cached numeric value.'
    Assert-Result ($data.Range('C2').Text -eq '120.50') 'Expected original numeric display format.'
    Assert-Result ($data.Range('C6').Value2 -ceq '0' -and $null -eq $data.Range('C7').Value2) 'Zero and blank should remain distinct.'
    Assert-Result ($null -eq $data.Range('E2').Value2 -and $data.Range('E4').Value2 -ceq '已出貨') 'Merged source-specific column mismatch.'
    $expected = @{
        '官網' = @(2, 200.75)
        '市集' = @(3, 45.75)
        '未分类' = @(1, 10)
    }
    for ($row = 2; $row -le 4; $row++) {
        $label = [string]$summary.Cells.Item($row, 1).Value2
        Assert-Result ($expected.ContainsKey($label)) "Unexpected group: $label"
        Assert-Result ($summary.Cells.Item($row, 2).Value2 -eq $expected[$label][0] -and
            $summary.Cells.Item($row, 3).Value2 -eq $expected[$label][1]) "Incorrect grouped values: $label"
        "$label $($summary.Cells.Item($row, 2).Value2) / $($summary.Cells.Item($row, 3).Value2)"
        $expected.Remove($label)
    }
    "PASS Excel $($excel.Version) normal-load readback of saved details, cell types/format and grouped totals"
} finally {
    if ($null -ne $book) {
        $book.Close($false)
        [Runtime.InteropServices.Marshal]::FinalReleaseComObject($book) | Out-Null
    }
    $excel.Quit()
    [Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel) | Out-Null
}
Assert-Result ((Get-FileHash -LiteralPath $file).Hash -eq $hash) 'Excel readback changed the result file.'
