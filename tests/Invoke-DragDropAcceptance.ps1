param(
    [Parameter(Mandatory)] [string] $Executable,
    [Parameter(Mandatory)] [string[]] $Files,
    [int] $ExistingProcessId
)

$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Windows.Forms, System.Drawing, UIAutomationClient, UIAutomationTypes
Add-Type -TypeDefinition @'
using System;
using System.Runtime.InteropServices;
using System.Threading;
using System.Threading.Tasks;
public static class FearlessPointer {
    [DllImport("user32.dll")]
    public static extern bool SetCursorPos(int x, int y);
    [DllImport("user32.dll")]
    public static extern void mouse_event(uint flags, uint dx, uint dy, uint data, UIntPtr extra);

    public static Task Drag(int startX, int startY, int endX, int endY) {
        return Task.Run(() => {
            SetCursorPos(startX, startY);
            Thread.Sleep(250);
            mouse_event(2, 0, 0, 0, UIntPtr.Zero);
            try {
                Thread.Sleep(350);
                SetCursorPos(startX + 12, startY + 3);
                Thread.Sleep(270);
                SetCursorPos(endX, endY);
                Thread.Sleep(600);
            } finally {
                mouse_event(4, 0, 0, 0, UIntPtr.Zero);
            }
        });
    }
}
'@

if ([Threading.Thread]::CurrentThread.GetApartmentState() -ne 'STA') {
    throw 'Run this test in an STA PowerShell session (pwsh -STA).'
}

$filesToDrop = [string[]]($Files | ForEach-Object { (Resolve-Path -LiteralPath $_).Path })
$pointerStart = [Windows.Forms.Cursor]::Position
$proc = if ($ExistingProcessId) { Get-Process -Id $ExistingProcessId }
    else { Start-Process -FilePath (Resolve-Path -LiteralPath $Executable).Path -PassThru }
$form = $null
try {
    $deadline = [DateTime]::UtcNow.AddSeconds(12)
    do {
        Start-Sleep -Milliseconds 100
        $proc.Refresh()
    } while ($proc.MainWindowHandle -eq 0 -and -not $proc.HasExited -and [DateTime]::UtcNow -lt $deadline)
    if ($proc.MainWindowHandle -eq 0) { throw 'Application window did not open.' }
    $window = [Windows.Automation.AutomationElement]::FromHandle($proc.MainWindowHandle)
    $bounds = $window.Current.BoundingRectangle
    $pickCondition = [Windows.Automation.PropertyCondition]::new(
        [Windows.Automation.AutomationElement]::AutomationIdProperty, 'PickFiles')
    $dropTarget = $window.FindFirst([Windows.Automation.TreeScope]::Descendants, $pickCondition).Current.BoundingRectangle
    $destinationX = [int]($dropTarget.X + $dropTarget.Width / 2)
    $destinationY = [int]($dropTarget.Y + $dropTarget.Height / 2)

    # A dedicated test window supplies the same CF_HDROP payload as File Explorer.
    $form = [Windows.Forms.Form]::new()
    $form.Text = 'FEARLESS drag acceptance'
    $form.TopMost = $true
    $form.ShowInTaskbar = $false
    $form.StartPosition = 'Manual'
    $form.Location = [Drawing.Point]::new([int]$bounds.Left + 20, [int]$bounds.Top + 150)
    $form.ClientSize = [Drawing.Size]::new(175, 50)
    $button = [Windows.Forms.Button]::new()
    $button.Text = 'Test file drag source'
    $button.Dock = [Windows.Forms.DockStyle]::Fill
    $form.Controls.Add($button)
    $script:dragEffect = [Windows.Forms.DragDropEffects]::None
    $button.add_MouseDown({
        $payload = [Windows.Forms.DataObject]::new([Windows.Forms.DataFormats]::FileDrop, $filesToDrop)
        $script:dragEffect = $button.DoDragDrop($payload, [Windows.Forms.DragDropEffects]::Copy)
    })
    $form.Show()
    $form.Activate()
    [Windows.Forms.Application]::DoEvents()
    $start = $button.PointToScreen([Drawing.Point]::new(45, 20))
    for ($attempt = 1; $attempt -le 3 -and $script:dragEffect -ne [Windows.Forms.DragDropEffects]::Copy; $attempt++) {
        $form.Activate()
        $drag = [FearlessPointer]::Drag($start.X, $start.Y, $destinationX, $destinationY)
        while (-not $drag.IsCompleted) {
            [Windows.Forms.Application]::DoEvents()
            Start-Sleep -Milliseconds 20
        }
        $drag.GetAwaiter().GetResult()
        [Windows.Forms.Application]::DoEvents()
    }
    $form.Close()
    if ($script:dragEffect -ne [Windows.Forms.DragDropEffects]::Copy) { throw 'Windows drag operation did not report Copy.' }

    $sourceCondition = [Windows.Automation.PropertyCondition]::new(
        [Windows.Automation.AutomationElement]::AutomationIdProperty, 'SourceCount')
    $deadline = [DateTime]::UtcNow.AddSeconds(10)
    do {
        $count = $window.FindFirst([Windows.Automation.TreeScope]::Descendants, $sourceCondition).Current.Name
        if ($count -eq "源表格（$($Files.Count)）") { break }
        Start-Sleep -Milliseconds 150
    } while ([DateTime]::UtcNow -lt $deadline)
    if ($count -ne "源表格（$($Files.Count)）") { throw "Unexpected source count: $count" }
    "PASS native drag-and-drop of $($Files.Count) files from an independent Windows OLE drag source."
} finally {
    [FearlessPointer]::SetCursorPos($pointerStart.X, $pointerStart.Y) | Out-Null
    if ($form) { $form.Dispose() }
    if (-not $ExistingProcessId -and -not $proc.HasExited) { $proc.CloseMainWindow() | Out-Null }
}
