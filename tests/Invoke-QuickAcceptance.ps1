param(
    [Parameter(Mandatory)] [string] $Executable,
    [Parameter(Mandatory)] [string] $Fixtures,
    [Parameter(Mandatory)] [string] $OutputDirectory,
    [switch] $CapturePreview
)

$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'DesktopHarness.ps1')
$exe = (Resolve-Path -LiteralPath $Executable).Path
$exercisePath = [IO.Path]::GetFullPath($OutputDirectory)
if (Test-Path -LiteralPath $exercisePath) { throw "Existing test directory: $exercisePath" }
[IO.Directory]::CreateDirectory($exercisePath) | Out-Null
$folder = (Resolve-Path -LiteralPath $Fixtures).Path
$orders = Join-Path $folder '01-官网订单.csv'
$more = Join-Path $folder '02-补录订单.xlsx'
$invalid = Join-Path $folder '03-坏订单.csv'
$ambiguous = Join-Path $folder '04-分隔符待确认.csv'
$different = Join-Path $folder '05-列名不同.csv'
$roster = Join-Path $folder '06-人员名单.csv'
$template = Join-Path $folder '销售模板.xlsx'
$before = Get-FileHash -LiteralPath $orders,$more,$invalid,$ambiguous,$different,$roster,$template
$target = Join-Path $exercisePath '实际套用模板.xlsx'
$targetAgain = Join-Path $exercisePath '重新打开后套用规则.xlsx'
$summary = Join-Path $exercisePath '订单汇总.xlsx'
$ruleName = '内部验收-' + [Guid]::NewGuid().ToString('N').Substring(0,8)
$ruleFolder = Join-Path ([Environment]::GetFolderPath('LocalApplicationData')) 'FEARLESS Excel Assistant/Rules'
$ruleFile = $null
$process = $null
$main = $null
$openTitle = '选择要导入的文件'
$saveTitle = '另存为新的 Excel 文件'

function Attach-App {
    $script:process = Start-Process -FilePath $exe -PassThru
    $script:handle = Wait-For { $process.Refresh(); $process.MainWindowHandle.ToInt64() } 'quick mode application window'
    $script:main = [Windows.Automation.AutomationElement]::FromHandle([IntPtr]$handle)
    if ((Find-Id $main 'ModeQuick').Current.ItemStatus -ne '当前模式') { throw 'Quick mode should be the initial mode.' }
}
function Close-App {
    if (-not $process -or $process.HasExited) { return }
    foreach ($id in @('ImportReviewDialog','TemplateSetupDialog','RuleNameDialog')) {
        $dialog = Find-Id $main $id
        if ($dialog) { $dialog.GetCurrentPattern([Windows.Automation.WindowPattern]::Pattern).Close() }
    }
    foreach ($title in @($openTitle,$saveTitle,'选择 Excel 模板')) {
        $dialog = Find-Name $main $title
        if ($dialog) {
            [FearlessDialogInput]::PostMessage([IntPtr]$dialog.Current.NativeWindowHandle, 0x0010, [IntPtr]::Zero, [IntPtr]::Zero) | Out-Null
        }
    }
    $process.CloseMainWindow() | Out-Null
    if (-not $process.WaitForExit(2500)) { throw 'Could not close the test application.' }
}
function Add-Sources([string[]] $Paths) {
    Invoke-Button 'PickFiles'
    Submit-FileDialog $openTitle (($Paths | ForEach-Object { '"{0}"' -f $_ }) -join ' ')
}
function Confirm-Gate {
    $action = Find-Id $main 'PageAction'
    if ((Find-Id $main 'MappingNav').Current.IsEnabled -or (Find-Id $main 'SummaryNav').Current.IsEnabled -or
        ($action -and $action.Current.IsEnabled -and -not $action.Current.IsOffscreen)) {
        throw 'Unresolved import failure must block both routes to processing or generation.'
    }
}
function Open-Review {
    Invoke-Button 'ReviewImports'
    Wait-For { Find-Id $main 'ImportReviewDialog' } 'review of all failed files'
}
function Choose-Task {
    Invoke-Button 'PageAction'
    Wait-For { (Read-Text 'PageTitle') -eq '选择任务' } 'quick task selection' | Out-Null
}
function Preview-Quick {
    Invoke-Button 'PageAction'
    Status-Matches '预览已更新'
    Assert-Navigation 'CleanNav'
}
function Back-To-Tasks {
    Invoke-Button 'MappingNav'
    Wait-For { (Read-Text 'PageTitle') -eq '选择任务' } 'return to quick task selection' | Out-Null
}
function Test-Caption([string] $Text) {
    if (-not (Read-Text 'QuickPreviewCaption').Contains($Text)) {
        throw "Expected [$Text] in quick preview. Actual: $(Read-Text 'QuickPreviewCaption')"
    }
}
function Save-Output([string] $Path) {
    Invoke-Button 'PageAction'
    Submit-FileDialog $saveTitle $Path
    if (Test-Path -LiteralPath $Path) {
        Status-Matches '导出完成'
    } else {
        Wait-For { (Test-Path -LiteralPath $Path) -and (Read-Text 'Status').Contains('导出完成') } 'new Excel file' | Out-Null
    }
}

try {
    Attach-App
    Assert-Navigation 'ImportNav'
    Save-Preview '01-快速模式首页'

    $drag = Join-Path $PSScriptRoot 'Invoke-DragDropAcceptance.ps1'
    $dragCommand = "& { & '$($drag.Replace("'","''"))' -Executable '$($exe.Replace("'","''"))' " +
        "-Files '$($orders.Replace("'","''"))','$($more.Replace("'","''"))' -ExistingProcessId $($process.Id) }"
    & pwsh -NoProfile -Sta -Command $dragCommand
    if ($LASTEXITCODE -ne 0) { throw 'Could not drag the Excel and CSV files into this quick-mode session.' }
    Add-Sources @($ambiguous)
    Status-Matches '1 个文件导入失败'
    Confirm-Gate
    $review = Open-Review
    Select-Option 'RetryDelimiter' '逗号' $review
    Invoke-Button 'RetryFile' $review
    Wait-For { (Read-Text 'SourceCount') -eq '源表格（3）' } 'ambiguous file after confirmed retry' | Out-Null
    Choose-Task
    Invoke-Button 'PageAction'
    Status-Matches '列名不一致'
    if ((Find-Id $main 'SummaryNav').Current.IsEnabled) { throw 'Missing-column error allowed generation.' }
    Save-Preview '02-列名不一致'
    Invoke-Button 'ImportNav'
    Wait-For { (Read-Text 'SourceCount') -eq '源表格（3）' } 'import view before removing extra source' | Out-Null
    Invoke-Button 'RemoveSource'
    Wait-For { (Read-Text 'SourceCount') -eq '源表格（2）' } 'selected incompatible source removed' | Out-Null

    $fakeWorkbook = Join-Path $exercisePath '不是工作簿.xlsx'
    [IO.File]::WriteAllText($fakeWorkbook, '这不是 Excel 工作簿。')
    Add-Sources @($invalid,$fakeWorkbook)
    Status-Matches '2 个文件导入失败'
    Confirm-Gate
    $review = Open-Review
    Save-Preview '03-导入失败清单' $review
    Invoke-Button 'RemoveIssue' $review
    Status-Matches '还有 1 个文件需要处理'
    Confirm-Gate
    $review = Open-Review
    Invoke-Button 'ContinueValid' $review
    Status-Matches '可以继续'
    'PASS quick-mode failure gate, selected retry, mismatch error, removal and explicit continuation.'

    Choose-Task
    Select-Option 'RuleChoice' '示例 · 同类表格合并'
    Preview-Quick
    Test-Caption '5 条记录'
    Back-To-Tasks
    Select-Option 'RuleChoice' '示例 · 订单汇总'
    Save-Preview '04a-选择任务与示例'
    Preview-Quick
    Test-Caption '根据 5 条记录汇总'
    Save-Preview '04-订单汇总预览'
    Save-Output $summary
    Back-To-Tasks
    Select-Task '删除重复内容'
    Select-Option 'DuplicateChoice' '订单编号'
    Preview-Quick
    Test-Caption '去掉重复 1 行'
    Invoke-Button 'QuickCompare'
    Wait-For { (Read-Text 'QuickPreviewTitle') -eq '处理前' } 'before view' | Out-Null
    Test-Caption '5 条记录'
    Invoke-Button 'QuickCompare'
    Invoke-Button 'QuickChanges'
    $audit = Wait-For { Find-Name $main '变更明细（1 条）' } 'single changed-row dialog'
    if (-not (Find-Id $audit 'ChangeDetailsGrid')) { throw 'No row change grid in audit window.' }
    Save-Preview '05-逐行变更明细' $audit
    $audit.GetCurrentPattern([Windows.Automation.WindowPattern]::Pattern).Close()
    Back-To-Tasks
    Select-Task '整理数据'
    Select-Option 'KeepTextColumn' '渠道'
    Set-Text (Find-Id $main 'KeepTextValue') '官网'
    Preview-Quick
    Test-Caption '筛掉 3 行'
    'PASS quick merge example, order summary example, deduplication, before/after, audit and tidy.'

    Back-To-Tasks
    Select-Task '套用模板'
    Invoke-Button 'ChooseTemplate'
    Submit-FileDialog '选择 Excel 模板' $template
    $setup = Wait-For { Find-Id $main 'TemplateSetupDialog' } 'template setup window'
    Select-Option 'TemplateSheet' '销售单' $setup
    Set-Text (Find-Id $setup 'TemplateRange') 'B4:D13'
    Invoke-Button 'CheckRegion' $setup
    Wait-For { (Find-Id $setup 'TemplateStatus').Current.Name -like '*有公式*' } 'formula overlap rejection' | Out-Null
    if ((Find-Id $setup 'ConfirmTemplate').Current.IsEnabled) { throw 'Formula-containing area accepted.' }
    Set-Text (Find-Id $setup 'TemplateRange') 'B4:C13'
    Invoke-Button 'CheckRegion' $setup
    Wait-For { (Find-Id $setup 'ConfirmTemplate').Current.IsEnabled } 'ordinary blank template area' | Out-Null
    Select-ComboItem (Wait-For { Find-Name $setup '填写列 · 订单号' } 'mapping for order ID') '订单编号' $setup
    Select-ComboItem (Wait-For { Find-Name $setup '填写列 · 销售额' } 'mapping for sales amount') '金额' $setup
    $numeric = Wait-For { Find-Name $setup '按数字填入 · 销售额' } 'number conversion choice'
    $numeric.GetCurrentPattern([Windows.Automation.TogglePattern]::Pattern).Toggle()
    Save-Preview '06-模板填写规则' $setup
    Invoke-Button 'ConfirmTemplate' $setup
    Status-Matches '已确认模板'
    Preview-Quick
    Test-Caption 'B4:C13'
    Save-Preview '07-模板结果预览'
    Invoke-Button 'SaveRule'
    $saveRule = Wait-For { Find-Id $main 'RuleNameDialog' } 'save confirmed rule dialog'
    Set-Text (Find-Id $saveRule 'RuleName') $ruleName
    Invoke-Button 'ConfirmSaveRule' $saveRule
    Status-Matches '保存到这台电脑'
    $ruleFile = Get-ChildItem -LiteralPath $ruleFolder -Filter '*.json' -File |
        Where-Object { (Get-Content -Raw -LiteralPath $_.FullName | ConvertFrom-Json).Name -ceq $ruleName } | Select-Object -First 1
    if (-not $ruleFile) { throw 'No matching persisted rule file.' }
    Invoke-Button 'PageAction'
    Submit-FileDialog $saveTitle $template
    Status-Matches '不能覆盖原文件或原模板'
    Save-Output $target
    Close-App

    Attach-App
    Add-Sources @($orders,$more)
    Status-Matches '已导入 2 张表'
    Choose-Task
    Select-Option 'RuleChoice' $ruleName
    Preview-Quick
    Test-Caption 'B4:C13'
    Save-Output $targetAgain
    if (Compare-Object $before (Get-FileHash -LiteralPath $orders,$more,$invalid,$ambiguous,$different,$roster,$template) -Property Path,Hash) {
        throw 'An input or the original template changed.'
    }
    'PASS template preview, safe generation, protected formulas, persisted rule reuse after restart and SHA-256 protection.'

    Close-App
    Attach-App
    Add-Sources @($roster)
    Status-Matches '已导入 1 张表'
    Choose-Task
    Select-Option 'RuleChoice' '示例 · 名单整理'
    Preview-Quick
    Test-Caption '2 条记录'
    'PASS built-in roster example uses person ID, with an auditable duplicate.'
} finally {
    if ($ruleFile -and $ruleFile.DirectoryName -eq [IO.Path]::GetFullPath($ruleFolder) -and
        (Get-Content -Raw -LiteralPath $ruleFile.FullName | ConvertFrom-Json).Name -ceq $ruleName) {
        Move-Item -LiteralPath $ruleFile.FullName -Destination (Join-Path $exercisePath '实际保存的模板规则.json')
    }
    Close-App
}
