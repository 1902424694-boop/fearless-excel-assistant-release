Add-Type -AssemblyName UIAutomationClient, UIAutomationTypes
Add-Type -TypeDefinition @'
using System;
using System.Runtime.InteropServices;
public static class FearlessDialogInput {
    [DllImport("user32.dll", CharSet=CharSet.Unicode)]
    public static extern IntPtr SendMessage(IntPtr hWnd, uint msg, IntPtr wParam, string lParam);
    [DllImport("user32.dll", EntryPoint="SendMessageW")]
    public static extern IntPtr SendKeyMessage(IntPtr hWnd, uint msg, IntPtr wParam, IntPtr lParam);
    [DllImport("user32.dll")]
    public static extern bool PostMessage(IntPtr hWnd, uint msg, IntPtr wParam, IntPtr lParam);
    [DllImport("user32.dll")]
    public static extern uint GetDpiForWindow(IntPtr hWnd);
    [DllImport("user32.dll")]
    public static extern bool PrintWindow(IntPtr window, IntPtr dc, uint flags);
}
'@

$scope = [Windows.Automation.TreeScope]::Descendants
$idProperty = [Windows.Automation.AutomationElement]::AutomationIdProperty
$nameProperty = [Windows.Automation.AutomationElement]::NameProperty
$classProperty = [Windows.Automation.AutomationElement]::ClassNameProperty

function Wait-For([scriptblock] $Test, [string] $Description) {
    $until = [DateTime]::UtcNow.AddSeconds(18)
    do {
        $result = & $Test
        if ($result) { return $result }
        Start-Sleep -Milliseconds 115
    } while ([DateTime]::UtcNow -lt $until)
    throw "Timed out waiting for $Description"
}
function Find-Id($Root, [string] $Id) {
    $Root.FindFirst($scope, [Windows.Automation.PropertyCondition]::new($idProperty, $Id))
}
function Find-Name($Root, [string] $Name) {
    $Root.FindFirst($scope, [Windows.Automation.PropertyCondition]::new($nameProperty, $Name))
}
function Invoke-Button([string] $Id, $Root = $main) {
    $element = Wait-For { Find-Id $Root $Id } $Id
    $element.GetCurrentPattern([Windows.Automation.InvokePattern]::Pattern).Invoke()
}
function Read-Text([string] $Id) {
    (Find-Id $main $Id).Current.Name
}
function Assert-Visible([string[]] $Ids) {
    $outer = $main.Current.BoundingRectangle
    foreach ($id in $Ids) {
        $item = Find-Id $main $id
        if (-not $item -or $item.Current.IsOffscreen) { throw "Control $id is not visible." }
        $bounds = $item.Current.BoundingRectangle
        if ($bounds.Width -le 0 -or $bounds.Height -le 0 -or
            $bounds.Left -lt $outer.Left -or $bounds.Top -lt $outer.Top -or
            $bounds.Right -gt ($outer.Right + 1) -or $bounds.Bottom -gt ($outer.Bottom + 1)) {
            throw "Control $id is outside the application window. Control $bounds. Window $outer."
        }
    }
}
function Assert-Navigation([string] $ActiveStep) {
    $ids = @('ImportNav','MappingNav','CleanNav')
    if ((Find-Id $main 'ModePro').Current.ItemStatus -eq '当前模式') { $ids += 'SummaryNav' }
    Assert-Visible $ids
    $previousRight = [double]::NegativeInfinity
    $top = (Find-Id $main $ids[0]).Current.BoundingRectangle.Top
    foreach ($id in $ids) {
        $step = (Find-Id $main $id).Current
        $bounds = $step.BoundingRectangle
        if ([Math]::Abs($bounds.Top - $top) -gt 1 -or $bounds.Left -lt $previousRight - 1) {
            throw "Step $id is out of order or outside the horizontal step row."
        }
        if (($step.ItemStatus -eq '当前步骤') -ne ($id -eq $ActiveStep)) {
            throw "Unexpected current step: $id / $($step.ItemStatus)"
        }
        $previousRight = $bounds.Right
    }
}
function Select-Radio($Element) {
    $Element.GetCurrentPattern([Windows.Automation.SelectionItemPattern]::Pattern).Select()
}
function Select-Task([string] $Name) {
    $condition = [Windows.Automation.AndCondition]::new(
        [Windows.Automation.PropertyCondition]::new($nameProperty, $Name),
        [Windows.Automation.PropertyCondition]::new([Windows.Automation.AutomationElement]::ControlTypeProperty, [Windows.Automation.ControlType]::RadioButton))
    $card = Wait-For { $main.FindFirst($scope, $condition) } "task card $Name"
    Select-Radio $card
}
function Save-Preview([string] $Name, $Window = $main) {
    if (-not $CapturePreview) { return }
    Add-Type -AssemblyName System.Drawing
    $bounds = $Window.Current.BoundingRectangle
    $image = [Drawing.Bitmap]::new([int]$bounds.Width, [int]$bounds.Height)
    try {
        $canvas = [Drawing.Graphics]::FromImage($image)
        try {
            $dc = $canvas.GetHdc()
            try {
                if (-not [FearlessDialogInput]::PrintWindow([IntPtr]$Window.Current.NativeWindowHandle, $dc, 2)) {
                    throw 'Could not capture the application window.'
                }
            } finally { $canvas.ReleaseHdc($dc) }
        } finally { $canvas.Dispose() }
        $image.Save((Join-Path $exercisePath "$Name.png"), [Drawing.Imaging.ImageFormat]::Png)
    } finally { $image.Dispose() }
}
function Status-Matches([string] $Text) {
    Wait-For { (Read-Text 'Status').Contains($Text) } "status containing [$Text]. Last status was '$(Read-Text 'Status')'" | Out-Null
}
function Set-Text($Element, [string] $Text) {
    $Element.GetCurrentPattern([Windows.Automation.ValuePattern]::Pattern).SetValue($Text)
}
function Select-Option([string] $Id, [string] $Name, $Root = $main) {
    Select-ComboItem (Find-Id $Root $Id) $Name $Root
}
function Select-ComboItem($Combo, [string] $Name, $Root) {
    $combo = $Combo
    $expand = $combo.GetCurrentPattern([Windows.Automation.ExpandCollapsePattern]::Pattern)
    $expand.Expand()
    $entryCondition = [Windows.Automation.AndCondition]::new(
        [Windows.Automation.PropertyCondition]::new($nameProperty, $Name),
        [Windows.Automation.PropertyCondition]::new([Windows.Automation.AutomationElement]::IsSelectionItemPatternAvailableProperty, $true))
    $entry = Wait-For {
        $item = $combo.FindFirst($scope, $entryCondition)
        if ($item) { $item } else { $Root.FindFirst($scope, $entryCondition) }
    } "combo option $Name"
    $entry.GetCurrentPattern([Windows.Automation.SelectionItemPattern]::Pattern).Select()
    if ($expand.Current.ExpandCollapseState -eq [Windows.Automation.ExpandCollapseState]::Expanded) { $expand.Collapse() }
}
function Submit-FileDialog([string] $DialogTitle, [string] $Text) {
    $dialogCondition = [Windows.Automation.AndCondition]::new(
        [Windows.Automation.PropertyCondition]::new($nameProperty, $DialogTitle),
        [Windows.Automation.PropertyCondition]::new($classProperty, '#32770'))
    $dialog = Wait-For { $main.FindFirst($scope, $dialogCondition) } $DialogTitle
    $editCondition = [Windows.Automation.AndCondition]::new(
        [Windows.Automation.OrCondition]::new(
            [Windows.Automation.PropertyCondition]::new($idProperty, '1148'),
            [Windows.Automation.PropertyCondition]::new($idProperty, '1001')),
        [Windows.Automation.PropertyCondition]::new($classProperty, 'Edit'))
    $buttonCondition = [Windows.Automation.AndCondition]::new(
        [Windows.Automation.PropertyCondition]::new($idProperty, '1'),
        [Windows.Automation.PropertyCondition]::new($classProperty, 'Button'))
    $edit = Wait-For { $dialog.FindFirst($scope, $editCondition) } 'native file name input'
    $button = Wait-For { $dialog.FindFirst($scope, $buttonCondition) } 'native dialog confirmation'
    if ((Get-UICulture).Name -eq 'zh-CN' -and $button.Current.Name -notmatch '^(打开|保存)') {
        throw "Expected a Simplified Chinese Windows file-dialog button. Found $($button.Current.Name)."
    }
    $editHandle = [IntPtr]$edit.Current.NativeWindowHandle
    if ($edit.Current.AutomationId -eq '1001') {
        [FearlessDialogInput]::SendKeyMessage($editHandle, 0x00B1, [IntPtr]::Zero, [IntPtr](-1)) | Out-Null
        foreach ($character in $Text.ToCharArray()) {
            [FearlessDialogInput]::SendKeyMessage($editHandle, 0x0102, [IntPtr][int]$character, [IntPtr]1) | Out-Null
        }
    } else {
        [FearlessDialogInput]::SendMessage($editHandle, 0x000C, [IntPtr]::Zero, $Text) | Out-Null
    }
    [FearlessDialogInput]::PostMessage([IntPtr]$button.Current.NativeWindowHandle, 0x00F5, [IntPtr]::Zero, [IntPtr]::Zero) | Out-Null
}

