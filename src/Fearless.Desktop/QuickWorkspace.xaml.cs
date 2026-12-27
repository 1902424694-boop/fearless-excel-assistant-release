using System.IO;
using System.Windows;
using System.Windows.Controls;
using Fearless.Core;

namespace Fearless.Desktop;

public partial class QuickWorkspace : UserControl
{
    private string[] _headers = [];
    private bool _editing = true;
    private bool _before;
    private QuickTask _task = QuickTask.Merge;
    private TemplateRule? _template;
    private TableData? _formattedTemplate;

    internal QuickResult? Result { get; private set; }
    internal QuickRules? ConfirmedRules { get; private set; }
    internal event Action? SettingsChanged;
    internal event Action? PickTemplate;
    internal event Action? SaveConfirmedRule;

    public QuickWorkspace()
    {
        InitializeComponent();
        SetSources([]);
    }

    internal void SetSources(IEnumerable<SourceSheet> sources)
    {
        var rules = Capture();
        _headers = sources.SelectMany(item => item.Data.Headers).Distinct(StringComparer.OrdinalIgnoreCase).ToArray();
        Apply(rules);
        Invalidate();
    }

    internal void LoadLibrary(RuleEntry[] entries)
    {
        _editing = true;
        RuleChoice.ItemsSource = entries;
        RuleChoice.SelectedIndex = 0;
        _editing = false;
    }

    internal QuickRules Capture()
    {
        var task = _task;
        return new QuickRules
        {
            Task = task,
            KeepDifferentColumns = KeepColumns.IsChecked == true,
            DuplicateColumn = task == QuickTask.Deduplicate ? Value(DuplicateChoice) : null,
            FilterColumn = task == QuickTask.Tidy ? Value(KeepTextColumn) : null,
            FilterText = task == QuickTask.Tidy ? KeepTextValue.Text : "",
            BlankColumn = task == QuickTask.Tidy ? Value(EmptyColumn) : null,
            Blank = task == QuickTask.Tidy ? (BlankMode)Math.Max(0, EmptyAction.SelectedIndex) : BlankMode.Keep,
            FillText = task == QuickTask.Tidy ? EmptyText.Text : "",
            SortColumn = task == QuickTask.Tidy ? Value(OrderChoice) : null,
            GroupColumn = task == QuickTask.Summary ? Value(CategoryChoice) : null,
            SumColumn = task == QuickTask.Summary ? Value(AmountChoice) : null,
            Template = task == QuickTask.Template ? _template : null
        };
    }

    private static string? Value(ComboBox combo) => (combo.SelectedItem as ColumnChoice)?.Name;

    private void Apply(QuickRules rules)
    {
        _editing = true;
        _task = rules.Task;
        foreach (RadioButton card in TaskCards.Children)
            card.IsChecked = Equals(card.Tag, _task);
        KeepColumns.IsChecked = rules.KeepDifferentColumns;
        SetChoice(DuplicateChoice, "请选择一列", rules.DuplicateColumn);
        SetChoice(KeepTextColumn, "不按文字筛选", rules.FilterColumn);
        SetChoice(EmptyColumn, "请选择一列", rules.BlankColumn);
        SetChoice(OrderChoice, "保留原有顺序", rules.SortColumn);
        SetChoice(CategoryChoice, "请选择一列", rules.GroupColumn);
        SetChoice(AmountChoice, "只数有多少行", rules.SumColumn);
        KeepTextValue.Text = rules.FilterText;
        EmptyAction.SelectedIndex = (int)rules.Blank;
        EmptyText.Text = rules.FillText;
        _template = rules.Template;
        _editing = false;
        RefreshConfiguration();
    }

    private void SetChoice(ComboBox combo, string first, string? selected)
    {
        var choices = new List<ColumnChoice> { new(first, null) };
        choices.AddRange(_headers.Select(name => new ColumnChoice(name, name)));
        if (selected is not null && !_headers.Contains(selected, StringComparer.OrdinalIgnoreCase))
            choices.Add(new ColumnChoice($"{selected}（当前表中没有）", selected));
        combo.ItemsSource = choices;
        combo.DisplayMemberPath = nameof(ColumnChoice.Label);
        combo.SelectedItem = choices.FirstOrDefault(choice => string.Equals(choice.Name, selected, StringComparison.OrdinalIgnoreCase));
    }

    private void TaskChanged(object sender, RoutedEventArgs e)
    {
        if (_editing)
            return;
        _task = (QuickTask)((RadioButton)sender).Tag;
        RuleChoice.SelectedIndex = 0;
        OnChanged();
    }

    private void RuleChanged(object sender, SelectionChangedEventArgs e)
    {
        if (_editing || (RuleChoice.SelectedItem as RuleEntry)?.Rules is not { } rules)
            return;
        Apply(rules);
        OnChanged();
    }

    private void SettingChanged(object sender, RoutedEventArgs e)
    {
        if (!_editing)
            OnChanged();
    }

    private void OnChanged()
    {
        Invalidate();
        RefreshConfiguration();
        SettingsChanged?.Invoke();
    }

    internal void Invalidate()
    {
        Result = null;
        ConfirmedRules = null;
        _formattedTemplate = null;
    }

    private void RefreshConfiguration()
    {
        var task = _task;
        DuplicateOptions.Visibility = task == QuickTask.Deduplicate ? Visibility.Visible : Visibility.Collapsed;
        TidyOptions.Visibility = task == QuickTask.Tidy ? Visibility.Visible : Visibility.Collapsed;
        SummaryOptions.Visibility = task == QuickTask.Summary ? Visibility.Visible : Visibility.Collapsed;
        TemplateOptions.Visibility = task == QuickTask.Template ? Visibility.Visible : Visibility.Collapsed;
        KeepTextValue.IsEnabled = Value(KeepTextColumn) is not null;
        EmptyText.IsEnabled = EmptyAction.SelectedIndex == (int)BlankMode.Fill;
        TemplateCaption.Text = _template is { } template
            ? $"{Path.GetFileName(template.Path)} · {template.Sheet} · {template.Range} · 已确认 {template.Columns.Length} 列"
            : "数据来自刚导入的表格。模板只提供要保留的版式和填写位置。";
    }

    internal void SetTemplate(TemplateRule rule)
    {
        _template = rule;
        OnChanged();
    }

    internal void SetResult(QuickRules rules, QuickResult result, TableData? formattedTemplate)
    {
        ConfirmedRules = rules;
        Result = result;
        _formattedTemplate = formattedTemplate;
        _before = false;
        RefreshPreview();
    }

    internal void ShowConfiguration(bool configure)
    {
        Configuration.Visibility = configure ? Visibility.Visible : Visibility.Collapsed;
        Preview.Visibility = configure ? Visibility.Collapsed : Visibility.Visible;
        if (!configure)
            RefreshPreview();
    }

    private void Compare_Click(object sender, RoutedEventArgs e)
    {
        _before = !_before;
        RefreshPreview();
    }

    private void RefreshPreview()
    {
        if (Result is not { } result)
            return;
        var data = _before ? result.Before : result.Preview;
        TablePreview.Show(QuickGrid, _before ? data : _formattedTemplate ?? data);
        var clean = result.Cleaned;
        QuickRecordCounts.Text = TablePreview.Counts(result.Before.Rows.Count, clean.Table.Rows.Count, result.Template?.Data.Rows.Count ?? clean.Table.Rows.Count);
        if (result.Summary is { } totals)
            QuickRecordCounts.Text += $" · 另含 {totals.Table.Rows.Count:N0} 组统计";
        QuickPreviewTitle.Text = _before ? "处理前" : result.Template is not null ? "将填入模板的数据" :
            result.Summary is not null ? "汇总结果" : "处理后";
        var caption = TablePreview.Size(data);
        if (!_before)
        {
            if (result.Template is { } plan)
                caption += $" · 写入 {plan.Region.Sheet} 的 {plan.Region.Range}（最多 {plan.Region.Capacity:N0} 行）";
            else if (result.Summary is { } summary)
            {
                caption += $" · 根据 {clean.Table.Rows.Count:N0} 条记录汇总";
                if (summary.BlankNumbers > 0)
                    caption += $" · {summary.BlankNumbers:N0} 个空白值不参与加总";
                if (summary.ExactTextTotals > 0)
                    caption += $" · {summary.ExactTextTotals:N0} 个合计以文本保留精度";
            }
            else
                caption += $" · 筛掉 {clean.Filtered:N0} 行 · 移除空白 {clean.RemovedBlanks:N0} 行 · 填入 {clean.FilledBlanks:N0} 处 · 去掉重复 {clean.Duplicates:N0} 行";
        }
        QuickPreviewCaption.Text = caption;
        QuickCompare.Content = _before ? "查看生成结果" : "查看处理前";
        QuickChanges.IsEnabled = clean.Changes.Count > 0;
    }

    private void ChooseTemplate_Click(object sender, RoutedEventArgs e) => PickTemplate?.Invoke();
    private void SaveRule_Click(object sender, RoutedEventArgs e) => SaveConfirmedRule?.Invoke();
    private void Changes_Click(object sender, RoutedEventArgs e)
    {
        if (Result is { } result)
            WorkspaceDialogs.ShowChanges(Window.GetWindow(this), result.Cleaned.Changes);
    }

    private sealed record ColumnChoice(string Label, string? Name)
    {
        public override string ToString() => Label;
    }
}
