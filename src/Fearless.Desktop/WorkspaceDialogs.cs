using System.Windows;
using System.Windows.Automation;
using System.Windows.Controls;
using System.Windows.Data;
using System.Windows.Media;
using Fearless.Core;

namespace Fearless.Desktop;

internal static class WorkspaceDialogs
{
    public static bool ConfirmHeadings(Window owner, string[] names)
    {
        var dialog = Dialog(owner, "确认第一行是列名", 490, 352);
        AutomationProperties.SetAutomationId(dialog, "ConfirmHeadingsDialog");
        var body = new DockPanel { Margin = new Thickness(18) };
        var tip = new TextBlock
        {
            Text = "以下表格的第一行都是数字或日期。请确认它们是列名。如果第一行其实是数据，请返回，在源表中加上列名后重新导入。",
            TextWrapping = TextWrapping.Wrap, Margin = new Thickness(0, 0, 0, 11)
        };
        DockPanel.SetDock(tip, Dock.Top);
        body.Children.Add(tip);
        var buttons = new StackPanel { Orientation = Orientation.Horizontal, HorizontalAlignment = HorizontalAlignment.Right, Margin = new Thickness(0, 12, 0, 0) };
        DockPanel.SetDock(buttons, Dock.Bottom);
        var confirm = new Button { Content = "这些是列名", Style = (Style)dialog.FindResource("Primary") };
        AutomationProperties.SetAutomationId(confirm, "AcceptHeadings");
        confirm.Click += (_, _) => dialog.DialogResult = true;
        buttons.Children.Add(confirm);
        buttons.Children.Add(new Button { Content = "返回检查", IsCancel = true, Margin = new Thickness(8, 0, 0, 0) });
        body.Children.Add(buttons);
        body.Children.Add(new ListBox { ItemsSource = names, BorderBrush = (Brush)dialog.FindResource("Edge") });
        dialog.Content = body;
        return dialog.ShowDialog() == true;
    }

    public static void ShowChanges(Window owner, IReadOnlyList<RowChange> changes)
    {
        var grid = new DataGrid
        {
            IsReadOnly = true, AutoGenerateColumns = false, CanUserAddRows = false,
            Margin = new Thickness(15), ItemsSource = changes, EnableRowVirtualization = true, RowHeight = double.NaN
        };
        void AddColumn(string title, string property, DataGridLength width, string? tip = null)
        {
            var style = new Style(typeof(TextBlock));
            style.Setters.Add(new Setter(TextBlock.TextWrappingProperty, TextWrapping.Wrap));
            style.Setters.Add(new Setter(TextBlock.MarginProperty, new Thickness(6, 5, 6, 5)));
            style.Setters.Add(new Setter(FrameworkElement.MaxHeightProperty, 68.0));
            style.Setters.Add(new Setter(FrameworkElement.ToolTipProperty, new Binding(tip ?? property)));
            grid.Columns.Add(new DataGridTextColumn
            {
                Header = title, Binding = new Binding(property), Width = width, ElementStyle = style
            });
        }
        AddColumn("来自文件或工作表", nameof(RowChange.FileOrSheet), new DataGridLength(1.3, DataGridLengthUnitType.Star), nameof(RowChange.SourcePath));
        AddColumn("原行号", nameof(RowChange.Line), 64);
        AddColumn("为什么变化", nameof(RowChange.Action), 112);
        AddColumn("相关的列", nameof(RowChange.Column), new DataGridLength(1, DataGridLengthUnitType.Star));
        AddColumn("原内容", nameof(RowChange.Before), new DataGridLength(1, DataGridLengthUnitType.Star));
        AddColumn("处理后或保留位置", nameof(RowChange.After), new DataGridLength(1.65, DataGridLengthUnitType.Star));
        grid.SetValue(AutomationProperties.AutomationIdProperty, "ChangeDetailsGrid");
        var dialog = Dialog(owner, $"变更明细（{changes.Count:N0} 条）", 905, 435);
        dialog.Content = grid;
        dialog.ShowDialog();
    }

    public static string? AskRuleName(Window owner)
    {
        var dialog = Dialog(owner, "保存这套规则", 415, 183);
        AutomationProperties.SetAutomationId(dialog, "RuleNameDialog");
        var text = new TextBox { MaxLength = 80, Margin = new Thickness(0, 6, 0, 10) };
        AutomationProperties.SetName(text, "规则名称");
        AutomationProperties.SetAutomationId(text, "RuleName");
        var save = new Button { Content = "保存规则", IsDefault = true, MinWidth = 94, IsEnabled = false };
        AutomationProperties.SetAutomationId(save, "ConfirmSaveRule");
        save.Click += (_, _) => dialog.DialogResult = true;
        text.TextChanged += (_, _) => save.IsEnabled = text.Text.Trim().Length > 0;
        var buttons = new StackPanel { Orientation = Orientation.Horizontal, HorizontalAlignment = HorizontalAlignment.Right };
        buttons.Children.Add(save);
        buttons.Children.Add(new Button { Content = "取消", IsCancel = true, Margin = new Thickness(8, 0, 0, 0) });
        var body = new StackPanel { Margin = new Thickness(15) };
        body.Children.Add(new TextBlock { Text = "规则名称（保存到这台电脑）" });
        body.Children.Add(text);
        body.Children.Add(buttons);
        dialog.Content = body;
        dialog.Loaded += (_, _) => text.Focus();
        return dialog.ShowDialog() == true ? text.Text : null;
    }

    private static Window Dialog(Window owner, string title, double width, double height)
    {
        var window = new Window
        {
            Title = title, Owner = owner, ShowInTaskbar = false, WindowStartupLocation = WindowStartupLocation.CenterOwner,
            Width = width, Height = height, MinWidth = 380, MinHeight = 155,
            Background = Brushes.White, FontFamily = owner.FontFamily, FontSize = owner.FontSize, Language = owner.Language
        };
        window.Resources.MergedDictionaries.Add(new ResourceDictionary { Source = new Uri("Theme.xaml", UriKind.Relative) });
        AutomationProperties.SetName(window, title);
        return window;
    }
}
