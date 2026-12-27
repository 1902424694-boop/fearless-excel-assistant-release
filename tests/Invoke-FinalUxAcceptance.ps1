param(
    [Parameter(Mandatory)] [string] $Executable,
    [Parameter(Mandatory)] [string] $Fixtures,
    [Parameter(Mandatory)] [string] $OutputDirectory,
    [switch] $CapturePreview
)

$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'DesktopHarness.ps1')
Add-Type -TypeDefinition @'
using System;
using System.Runtime.InteropServices;
public static class TemplatePointer {
    [StructLayout(LayoutKind.Sequential)] public struct Point { public int X, Y; }
    [DllImport("user32.dll")] public static extern bool GetCursorPos(out Point point);
    [DllImport("user32.dll")] public static extern bool SetCursorPos(int x, int y);
    [DllImport("user32.dll")] public static extern void mouse_event(uint flags, uint x, uint y, uint data, UIntPtr extra);
}
'@
$folder = (Resolve-Path -LiteralPath $Fixtures).Path
$exercisePath = [IO.Path]::GetFullPath($OutputDirectory)
if (Test-Path -LiteralPath $exercisePath) { throw 'Desktop run directory already exists.' }
[void][IO.Directory]::CreateDirectory($exercisePath)
$data = Join-Path $folder '双工作表订单.xlsx'
$template = Join-Path $folder '交付单模板.xlsx'
$linked = Join-Path $folder '填写区带链接.xlsx'
$corrupt = Join-Path $folder '截断的订单.xlsx'
$existing = Join-Path $exercisePath '已存在的结果.xlsx'
$target = Join-Path $exercisePath '独立验收交付结果.xlsx'
$headings = Join-Path $exercisePath '需核对列名.csv'
[IO.File]::WriteAllLines($headings, @('2025,2026','3,4'), [Text.UTF8Encoding]::new($true))
Copy-Item -LiteralPath $template -Destination $existing
$protected = @($data,$template,$linked,$corrupt,$existing)
$before = Get-FileHash -LiteralPath $protected
$openTitle = '选择要导入的文件'
$templateTitle = '选择 Excel 模板'
$saveTitle = '另存为新的 Excel 文件'

function Open-Template([string] $Path) {
    Invoke-Button 'ChooseTemplate'
    Submit-FileDialog $templateTitle $Path
}
function Test-Range($Setup, [string] $Address) {
    Set-Text (Find-Id $Setup 'TemplateRange') $Address
    Invoke-Button 'CheckRegion' $Setup
}
function Drag-Range($Setup) {
    $preview = Wait-For { Find-Id $Setup 'SheetPreview' } 'template grid'
    [void](Wait-For { (Find-Id $Setup 'PreviewCaption').Current.Name -like '*A1:T80*' } 'loaded Excel preview')
    $bounds = $preview.Current.BoundingRectangle
    $scale = [FearlessDialogInput]::GetDpiForWindow([IntPtr]$Setup.Current.NativeWindowHandle) / 96.0
    $header = Wait-For { Find-Name $preview 'B' } 'visible column B'
    $lastHeader = Wait-For { Find-Name $preview 'E' } 'visible column E'
    $a = $header.Current.BoundingRectangle
    $b = $lastHeader.Current.BoundingRectangle
    $startX = $a.Left + $a.Width / 2
    $endX = $b.Left + $b.Width / 2
    $startY = $a.Bottom + (3.5 * 28 * $scale)
    $endY = $b.Bottom + (7.5 * 28 * $scale)
    if ($endY -ge $bounds.Bottom) { throw 'The test target is below the visible first page of the template grid.' }
    $previous = [TemplatePointer+Point]::new()
    [void][TemplatePointer]::GetCursorPos([ref]$previous)
    try {
        [void][TemplatePointer]::SetCursorPos([int]$startX,[int]$startY)
        [TemplatePointer]::mouse_event(2,0,0,0,[UIntPtr]::Zero)
        Start-Sleep -Milliseconds 200
        [void][TemplatePointer]::SetCursorPos([int]$endX,[int]$endY)
        Start-Sleep -Milliseconds 300
    } finally {
        [TemplatePointer]::mouse_event(4,0,0,0,[UIntPtr]::Zero)
        [void][TemplatePointer]::SetCursorPos($previous.X,$previous.Y)
    }
    $field = (Find-Id $Setup 'TemplateRange').GetCurrentPattern([Windows.Automation.ValuePattern]::Pattern)
    [void](Wait-For { $field.Current.Value -eq 'B4:E8' } "a mouse drag from B4 to E8. Actual range: $($field.Current.Value)")
    Invoke-Button 'CheckRegion' $Setup
}
function Check-ModeHover {
    if (!$CapturePreview) { return }
    $button = Find-Id $main 'ModePro'
    $bounds = $button.Current.BoundingRectangle
    $window = $main.Current.BoundingRectangle
    $previous = [TemplatePointer+Point]::new()
    [void][TemplatePointer]::GetCursorPos([ref]$previous)
    try {
        [void][TemplatePointer]::SetCursorPos([int]($bounds.Left + $bounds.Width / 2), [int]($bounds.Top + $bounds.Height / 2))
        Start-Sleep -Milliseconds 300
        Save-Preview '07-悬停与键盘焦点'
        $bitmap = [Drawing.Bitmap]::new((Join-Path $exercisePath '07-悬停与键盘焦点.png'))
        try {
            $color = $bitmap.GetPixel([int]($bounds.Left - $window.Left + 5), [int]($bounds.Top - $window.Top + 5))
            if ($color.R -lt 228 -or $color.R -gt 250 -or [Math]::Abs([int]$color.R - [int]$color.G) -gt 8 -or
                [Math]::Abs([int]$color.G - [int]$color.B) -gt 8) { throw "Unexpected hover background: $color" }
        } finally { $bitmap.Dispose() }
        $button.SetFocus()
        Wait-For { $button.Current.HasKeyboardFocus } 'keyboard focus on an unselected mode button' | Out-Null
        Save-Preview '08-键盘焦点'
    } finally {
        [void][TemplatePointer]::SetCursorPos($previous.X,$previous.Y)
    }
    'PASS neutral gray hover and a visible keyboard-focus state on the unselected mode switch.'
}
function Save-As([string] $Path) {
    Invoke-Button 'PageAction'
    Submit-FileDialog $saveTitle $Path
}
function Check-FileProtection {
    if (Compare-Object $before (Get-FileHash -LiteralPath $protected) -Property Path, Hash) {
        throw 'An original, malformed fixture or pre-existing destination changed.'
    }
    if (Get-ChildItem -LiteralPath $exercisePath,$folder -Force -Filter '.fearless-*.tmp') {
        throw 'A temporary workbook was left after a save attempt.'
    }
}

$process = Start-Process -FilePath $Executable -PassThru
try {
    $handle = Wait-For { $process.Refresh(); $process.MainWindowHandle.ToInt64() } 'WPF main window'
    $main = [Windows.Automation.AutomationElement]::FromHandle([IntPtr]$handle)
    Assert-Navigation 'ImportNav'
    Save-Preview '01-快速模式首页'
    Check-ModeHover
    Invoke-Button 'PickFiles'
    Submit-FileDialog $openTitle $headings
    Status-Matches '已导入 1 张表'
    Invoke-Button 'PageAction'
    $dialog = Wait-For { Find-Id $main 'ConfirmHeadingsDialog' } 'uncertain headings confirmation'
    $dialog.GetCurrentPattern([Windows.Automation.WindowPattern]::Pattern).Close()
    Assert-Navigation 'ImportNav'
    Invoke-Button 'PageAction'
    $dialog = Wait-For { Find-Id $main 'ConfirmHeadingsDialog' } 'retry after declining headings'
    Invoke-Button 'AcceptHeadings' $dialog
    Assert-Navigation 'MappingNav'
    Invoke-Button 'ImportNav'
    Invoke-Button 'RemoveSource'
    Wait-For { (Read-Text 'SourceCount') -eq '源表格（0）' -or (Find-Id $main 'WelcomeImage').Current.IsOffscreen -eq $false } 'heading fixture removed' | Out-Null
    if (!(Test-Path -LiteralPath $headings)) { throw 'Removing from the task deleted a file.' }
    'PASS numeric headings require explicit confirmation. Returning preserves the import, and removing the source keeps the original file.'
    Invoke-Button 'PickFiles'
    Submit-FileDialog $openTitle ('"{0}" "{1}"' -f $data,$corrupt)
    Status-Matches '1 个文件导入失败'
    Wait-For { (Read-Text 'SourceCount') -eq '源表格（2）' } 'two visible source sheets' | Out-Null
    if ((Find-Id $main 'MappingNav').Current.IsEnabled) { throw 'Corrupt import failed to block processing.' }
    Invoke-Button 'ActivityButton'
    $log = Wait-For { Find-Id $main 'ActivityLog' } 'structured activity log'
    $entries = Wait-For { Find-Id $log 'Entries' } 'structured log columns'
    foreach ($label in '时间','文件','状态','结果或原因','接下来可以做什么','截断的订单.xlsx','导入失败') {
        [void](Wait-For { Find-Name $entries $label } "activity log field $label")
    }
    Save-Preview '05-处理记录' $log
    $log.GetCurrentPattern([Windows.Automation.WindowPattern]::Pattern).Close()
    Invoke-Button 'ReviewImports'
    $review = Wait-For { Find-Id $main 'ImportReviewDialog' } 'corrupt import review'
    Invoke-Button 'ContinueValid' $review
    Status-Matches '可以继续'
    'PASS actual WPF import retained two Excel worksheets and blocked continuation until the truncated workbook was acknowledged.'

    Invoke-Button 'PageAction'
    Wait-For { (Read-Text 'PageTitle') -eq '选择任务' } 'template task selection' | Out-Null
    Save-Preview '02-选择任务'
    Select-Task '套用模板'
    Open-Template $corrupt
    Status-Matches '无法读取模板'
    Open-Template $linked
    $setup = Wait-For { Find-Id $main 'TemplateSetupDialog' } 'conflicting link template setup'
    Select-Option 'TemplateSheet' '交付单' $setup
    Test-Range $setup 'B4:E8'
    Wait-For { (Find-Id $setup 'TemplateStatus').Current.Name -like '*C5*超链接*' } 'C5 hyperlink error' | Out-Null
    if ((Find-Id $setup 'ConfirmTemplate').Current.IsEnabled) { throw 'An anchored hyperlink was accepted in the fill range.' }
    $setup.GetCurrentPattern([Windows.Automation.WindowPattern]::Pattern).Close()
    'PASS truncated XLSX rejected as a template and the Excel-native C5 link rejected with its cell address.'

    Open-Template $template
    $setup = Wait-For { Find-Id $main 'TemplateSetupDialog' } 'valid template setup'
    Select-Option 'TemplateSheet' '交付单' $setup
    Test-Range $setup 'A1:E8'
    Wait-For { (Find-Id $setup 'TemplateStatus').Current.Name -like '*合并单元格*A1:E1*' } 'merged title overlap error' | Out-Null
    if ((Find-Id $setup 'ConfirmTemplate').Current.IsEnabled) { throw 'A merged title was accepted in the fill range.' }
    Drag-Range $setup
    Wait-For { (Find-Id $setup 'ConfirmTemplate').Current.IsEnabled } 'valid blank fill range' | Out-Null
    foreach ($field in @('订单号','交付日','金额')) {
        $mapping = Wait-For { Find-Name $setup "填写列 · $field" } "source mapping $field"
        if ($mapping.Current.Name -ne "填写列 · $field" -or $mapping.Current.ItemStatus -eq '未匹配') { throw "Mapping for $field missing." }
    }
    Wait-For { (Find-Id $setup 'TemplateStatus').Current.Name -like '*已推荐 3 列*其余 1 列*' } 'explicit unmatched column guidance' | Out-Null
    Invoke-Button 'ConfirmTemplate' $setup
    Wait-For { (Find-Id $setup 'TemplateStatus').Current.Name -like '*完成率*选择来源*' } 'unmatched name error' | Out-Null
    $progress = Wait-For { Find-Name $setup '填写列 · 完成率' } 'mapping for completion rate'
    Select-ComboItem $progress '进度' $setup
    Wait-For { (Find-Id $setup 'TemplateStatus').Current.Name -like '*所有列均已对应*' } 'cleared warning after matching the last column' | Out-Null
    $numericAmount = Wait-For { Find-Name $setup '按数字填入 · 金额' } 'numeric amount toggle'
    $numericAmount.GetCurrentPattern([Windows.Automation.TogglePattern]::Pattern).Toggle()
    Save-Preview '03-模板拖选与配列' $setup
    Invoke-Button 'ConfirmTemplate' $setup
    Status-Matches '已确认模板'
    Invoke-Button 'PageAction'
    Status-Matches '预览已更新'
    Assert-Navigation 'CleanNav'
    if (!(Read-Text 'QuickPreviewCaption').Contains('B4:E8')) { throw 'Preview did not show the dragged fill range.' }
    $counts = Read-Text 'QuickRecordCounts'
    if ($counts -notlike '*原始记录 2 条*成功处理 2 条*输出记录 2 条*') { throw "Unexpected processing counts: $counts" }
    $grid = Find-Id $main 'QuickGrid'
    foreach ($expected in '2026-04-07','25.0%','¥123.45') {
        [void](Wait-For { Find-Name $grid $expected } "formatted preview value $expected")
    }
    Select-Radio (Find-Id $main 'ModePro')
    Wait-For { (Find-Id $main 'ModePro').Current.ItemStatus -eq '当前模式' } 'parallel professional mode' | Out-Null
    Assert-Navigation 'ImportNav'
    if ((Read-Text 'SourceCount') -ne '源表格（2）') { throw 'Switching modes lost imported tables.' }
    Select-Radio (Find-Id $main 'ModeQuick')
    Assert-Navigation 'CleanNav'
    if ((Read-Text 'QuickRecordCounts') -ne $counts) { throw 'Returning to quick mode lost the existing preview.' }
    Save-Preview '04-预览并生成'
    'PASS mouse range, exact-name matching, missing-column guidance, data formatting, record counts and state across modes.'

    Save-As $data
    Status-Matches '不能覆盖原文件或原模板'
    Save-As $template
    Status-Matches '不能覆盖原文件或原模板'
    Save-As $existing
    Status-Matches '文件名已存在'
    if ((Read-Text 'PageAction') -ne '重新选择保存位置') { throw 'Missing save-recovery action.' }
    Check-FileProtection
    if (@(Get-ChildItem -LiteralPath $exercisePath -Force -File -Filter '*.xlsx').Count -ne 1) { throw 'Unexpected workbook left after a failed save.' }
    'PASS desktop refused to overwrite the input, template and an existing output. Their hashes match and no temporary or final partial file remained.'

    Save-As $target
    Status-Matches '导出完成'
    if (!(Test-Path -LiteralPath $target -PathType Leaf)) { throw 'Exported workbook missing.' }
    Check-FileProtection
    Save-Preview '06-生成完成'
    'PASS desktop exported the template as a new workbook after save rejections. All original hashes match.'
} finally {
    if (!$process.HasExited) {
        foreach ($id in @('ImportReviewDialog','TemplateSetupDialog','ConfirmHeadingsDialog','ActivityLog')) {
            if ($null -ne $main) {
                $dialog = Find-Id $main $id
                if ($dialog) { $dialog.GetCurrentPattern([Windows.Automation.WindowPattern]::Pattern).Close() }
            }
        }
        [void]$process.CloseMainWindow()
        if (!$process.WaitForExit(5000)) { Stop-Process -Id $process.Id }
    }
}
