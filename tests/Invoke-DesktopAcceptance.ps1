param(
    [Parameter(Mandatory)] [string] $Executable,
    [Parameter(Mandatory)] [string] $ExcelFixture,
    [Parameter(Mandatory)] [string] $CsvFixtures,
    [Parameter(Mandatory)] [string] $OutputDirectory,
    [int] $ExistingProcessId = 0,
    [int] $ViewportWidth,
    [int] $ViewportHeight,
    [switch] $CapturePreview,
    [switch] $SimplifiedData
)

$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'DesktopHarness.ps1')

$exercisePath = [IO.Path]::GetFullPath($OutputDirectory)
[IO.Directory]::CreateDirectory($exercisePath) | Out-Null
$excelPath = (Resolve-Path -LiteralPath $ExcelFixture).Path
function Find-Fixture([string] $Filter) {
    $matches = @(Get-ChildItem -LiteralPath $CsvFixtures -File -Filter $Filter)
    if ($matches.Count -ne 1) { throw "Expected exactly one fixture matching $Filter." }
    $matches[0].FullName
}
$csvPath = Find-Fixture '02-*.csv'
$invalidCsv = Find-Fixture '03-*.csv'
$badExcel = Find-Fixture '04-*.xlsx'
$orderHeader = if ($SimplifiedData) { '订单编号' } else { '訂單編號' }
$csvIdHeader = if ($SimplifiedData) { '单号' } else { '單號' }
$noteHeader = if ($SimplifiedData) { '备注' } else { '備註' }
$amountHeader = if ($SimplifiedData) { '金额' } else { '金額' }
$target = Join-Path $exercisePath '桌面验收结果.xlsx'
$openTitle = '选择要导入的文件'
$saveTitle = '另存为新的 Excel 文件'
if (Test-Path -LiteralPath $target) { throw "Output already exists: $target" }
$before = Get-FileHash -LiteralPath $excelPath, $csvPath
$process = if ($ExistingProcessId) { Get-Process -Id $ExistingProcessId }
    else { Start-Process -FilePath (Resolve-Path -LiteralPath $Executable).Path -PassThru }

try {
    $handle = Wait-For { $process.Refresh(); $process.MainWindowHandle.ToInt64() } 'main window'
    $main = [Windows.Automation.AutomationElement]::FromHandle([IntPtr]$handle)
    if ($ViewportWidth -gt 0 -and $ViewportHeight -gt 0) {
        $main.GetCurrentPattern([Windows.Automation.TransformPattern]::Pattern).Resize($ViewportWidth, $ViewportHeight)
        Start-Sleep -Milliseconds 350
    }
    $bounds = $main.Current.BoundingRectangle
    $dpi = [FearlessDialogInput]::GetDpiForWindow([IntPtr]$handle)
    "Desktop viewport $($bounds.Width)×$($bounds.Height) physical px, DPI $dpi"
    Assert-Navigation 'ImportNav'
    if (-not (Find-Name $main $openTitle)) {
        Select-Radio (Find-Id $main 'ModePro')
        Wait-For { (Find-Id $main 'ModePro').Current.ItemStatus -eq '当前模式' } 'professional mode' | Out-Null
        Assert-Navigation 'ImportNav'
        Assert-Visible 'DropTitle','DropHint','PickFiles','EncodingChoice','DelimiterChoice'
        Select-Option 'EncodingChoice' 'UTF-8'
        $promptRight = (Find-Id $main 'DropTitle').Current.BoundingRectangle.Right
        foreach ($id in 'EncodingChoice','DelimiterChoice') {
            if ((Find-Id $main $id).Current.BoundingRectangle.Right -gt $promptRight + 1) {
                throw "CSV control $id extends beyond the welcome form."
            }
        }
        $art = Find-Id $main 'WelcomeImage'
        if (-not $art -or $art.Current.IsOffscreen) { throw 'Welcome artwork is missing.' }
        Save-Preview '01-欢迎'
        Invoke-Button 'PickFiles'
    }
    Submit-FileDialog $openTitle ('"{0}" "{1}" "{2}" "{3}"' -f $excelPath, $csvPath, $invalidCsv, $badExcel)
    Status-Matches '2 个文件导入失败'
    Assert-Visible 'SourceCount','PickFiles','ImportGrid','ReviewImports'
    if ((Find-Id $main 'MappingNav').Current.IsEnabled) { throw 'Professional processing bypassed unresolved import errors.' }
    if ((Read-Text 'SourceCount') -ne '源表格（2）') { throw 'Expected exactly two sources.' }
    if ((Find-Id $main 'WelcomeImage') -and -not (Find-Id $main 'WelcomeImage').Current.IsOffscreen) {
        throw 'Art must be hidden while displaying imported data.'
    }
    Write-Output "PASS desktop multi-select plus malformed input: $(Read-Text 'Status')"
    Save-Preview '02-导入预览'

    Invoke-Button 'ActivityButton'
    $log = Wait-For { Find-Id $main 'ActivityLog' } 'localized processing log'
    if ($log.Current.Name -ne '处理记录') { throw 'Processing log title should be in Simplified Chinese.' }
    $logGrid = Wait-For { Find-Id $log 'Entries' } 'structured processing log'
    $logValue = ($logGrid.FindAll($scope, [Windows.Automation.Condition]::TrueCondition) | ForEach-Object { $_.Current.Name }) -join ' '
    if ($logValue -notlike '*无法识别 XLSX 文件*' -or $logValue -notlike '*第 2 行有 4 列*') {
        throw 'Expected specific Simplified Chinese messages for both rejected files.'
    }
    Save-Preview '03-处理记录' $log
    $log.GetCurrentPattern([Windows.Automation.WindowPattern]::Pattern).Close()

    Invoke-Button 'ReviewImports'
    $review = Wait-For { Find-Id $main 'ImportReviewDialog' } 'import failure review'
    Invoke-Button 'ContinueValid' $review
    Wait-For { (Find-Id $main 'MappingNav').Current.IsEnabled } 'explicit confirmation to use imported files' | Out-Null
    Invoke-Button 'PageAction'
    Wait-For { (Read-Text 'PageTitle') -eq '列映射' } 'mapping page' | Out-Null
    Assert-Navigation 'MappingNav'
    Assert-Visible 'MappingSource','MappingGrid','PageAction'
    Select-Option 'MappingSource' ([IO.Path]::GetFileName($csvPath))
    $mapping = Wait-For { Find-Name $main "映射列名 · $csvIdHeader" } "mapping textbox for $csvIdHeader"
    Set-Text $mapping $orderHeader
    Invoke-Button 'ImportNav'
    Wait-For { (Read-Text 'PageTitle') -eq '导入数据' } 'step navigation back to import' | Out-Null
    Assert-Navigation 'ImportNav'
    Invoke-Button 'MappingNav'
    Wait-For { (Read-Text 'PageTitle') -eq '列映射' } 'step navigation back to mapping' | Out-Null
    Assert-Navigation 'MappingNav'
    $mapping = Wait-For { Find-Name $main "映射列名 · $csvIdHeader" } 'preserved mapping editor'
    if ($mapping.GetCurrentPattern([Windows.Automation.ValuePattern]::Pattern).Current.Value -cne $orderHeader) {
        throw 'The edited mapping was lost when returning through the step navigation.'
    }
    Save-Preview '03-列映射'
    Invoke-Button 'PageAction'
    Status-Matches '9 条记录 · 5 列'
    Assert-Navigation 'CleanNav'
    Write-Output "PASS desktop mapping and merge: $(Read-Text 'Status')"

    Select-Option 'FilterColumn' $noteHeader
    Select-Option 'FilterModeChoice' '不等于'
    Set-Text (Find-Id $main 'FilterValue') '取消'
    Select-Option 'BlankColumn' '通路'
    Select-Option 'BlankModeChoice' '填入文本'
    Set-Text (Find-Id $main 'BlankValue') '未分类'
    $checkbox = Wait-For { Find-Id $main 'DedupColumn0' } 'order ID deduplication checkbox'
    $checkbox.GetCurrentPattern([Windows.Automation.TogglePattern]::Pattern).Toggle()
    Select-Option 'SortColumn' $amountHeader
    Select-Option 'SortModeChoice' '数值降序'
    if ((Find-Id $main 'SummaryNav').Current.IsEnabled) { throw 'Dirty clean rules should disable export navigation.' }
    Invoke-Button 'PageAction'
    Status-Matches '清理完成'
    Assert-Visible 'FilterValue','BlankValue','SortModeChoice','DedupColumn0','CleanGrid','CompareButton','PageAction','CleanNext'
    $cleanText = Read-Text 'CleanCaption'
    if (-not $cleanText.StartsWith('6 条') -or $cleanText -notmatch '筛除 1.*填充 1.*去重 2') {
        throw "Unexpected cleanup reconciliation: $cleanText"
    }
    Invoke-Button 'CompareButton'
    Wait-For { (Read-Text 'CleanCaption').StartsWith('9 条') } 'before preview' | Out-Null
    Invoke-Button 'CompareButton'
    Wait-For { (Read-Text 'CleanCaption').StartsWith('6 条') } 'after preview' | Out-Null
    Save-Preview '04-清理预览'
    Write-Output "PASS desktop cleanup and before/after preview: $(Read-Text 'Status')"

    Invoke-Button 'CleanNext'
    Wait-For { (Read-Text 'PageTitle') -eq '统计与导出' } 'summary page' | Out-Null
    Assert-Navigation 'SummaryNav'
    Assert-Visible 'GroupColumn','SumColumn','GroupButton','SummaryGrid','PageAction'
    Select-Option 'GroupColumn' '通路'
    Select-Option 'SumColumn' $amountHeader
    if ((Find-Id $main 'PageAction').Current.IsEnabled) { throw 'Dirty grouping should disable export.' }
    Invoke-Button 'GroupButton'
    Status-Matches '统计完成'
    if (-not (Read-Text 'SummaryCaption').StartsWith('3 组')) { throw 'Expected three groups.' }
    Write-Output "PASS desktop grouping: $(Read-Text 'SummaryCaption')"

    Save-Preview '05-统计与导出'

    Invoke-Button 'PageAction'
    Submit-FileDialog $saveTitle $excelPath
    Status-Matches '不能覆盖原文件或原模板'
    Invoke-Button 'PageAction'
    Submit-FileDialog $saveTitle $target
    Status-Matches '导出完成'
    if (-not (Test-Path -LiteralPath $target)) { throw 'File was not saved.' }
    $after = Get-FileHash -LiteralPath $excelPath, $csvPath
    if (Compare-Object $before $after -Property Path, Hash) { throw 'Source files changed.' }
    Write-Output "PASS desktop no-overwrite, fresh export, unchanged source SHA-256: $target"

    Invoke-Button 'ImportNav'
    Wait-For { (Read-Text 'SourceCount') -eq '源表格（2）' } 'current import sources' | Out-Null
    Invoke-Button 'RemoveSource'
    Wait-For { (Read-Text 'SourceCount') -eq '源表格（1）' } 'one remaining source' | Out-Null
    Invoke-Button 'RemoveSource'
    Wait-For {
        $art = Find-Id $main 'WelcomeImage'
        $art -and -not $art.Current.IsOffscreen
    } 'restored welcome state' | Out-Null
    if ((Find-Id $main 'MappingNav').Current.IsEnabled) { throw 'Mapping remains enabled after removing all sources.' }
    Write-Output 'PASS horizontal step-navigation round trip and restored welcome after source removal.'
} catch {
    Write-Output $_.ScriptStackTrace
    throw
} finally {
    if (-not $process.HasExited) {
        $log = Find-Id $main 'ActivityLog'
        if ($log) {
            $log.GetCurrentPattern([Windows.Automation.WindowPattern]::Pattern).Close()
            Start-Sleep -Milliseconds 150
        }
        foreach ($title in @($openTitle, $saveTitle)) {
            $modal = Find-Name $main $title
            if ($modal) {
                [FearlessDialogInput]::PostMessage([IntPtr]$modal.Current.NativeWindowHandle, 0x0010, [IntPtr]::Zero, [IntPtr]::Zero) | Out-Null
                Start-Sleep -Milliseconds 150
            }
        }
        $process.CloseMainWindow() | Out-Null
    }
}
