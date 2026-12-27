using System.Collections.ObjectModel;
using System.Globalization;
using System.IO;
using System.Windows;
using System.Windows.Automation;
using System.Windows.Automation.Peers;
using System.Windows.Controls;
using System.Windows.Media;
using Fearless.Core;
using Microsoft.Win32;

namespace Fearless.Desktop;

public partial class MainWindow : Window
{
    private enum Page { Import, Mapping, Clean, Summary }
    private readonly ObservableCollection<WorkspaceSource> _sources = [];
    private readonly List<ActivityEntry> _activity = [];
    private readonly List<CheckBox> _dedup = [];
    private Page _page;
    private Page _quickPage;
    private Page _professionalPage;
    private TableData? _merged;
    private CleanResult? _clean;
    private GroupResult? _group;
    private bool _busy;
    private bool _initialized;
    private bool _before;
    private bool _quick = true;
    private bool _libraryLoaded;
    private bool _retrySave;
    private readonly Dictionary<string, ImportIssue> _issues = new(StringComparer.OrdinalIgnoreCase);
    private readonly HashSet<string> _protectedPaths = new(StringComparer.OrdinalIgnoreCase);
    private readonly HashSet<WorkspaceSource> _confirmedHeadings = [];

    private bool CanProcess => _sources.Count != 0 && _issues.Count == 0;

    public MainWindow()
    {
        InitializeComponent();
        Sources.ItemsSource = _sources;
        MappingSource.ItemsSource = _sources;
        QuickWork.SettingsChanged += UpdateControls;
        QuickWork.PickTemplate += PickTemplate;
        QuickWork.SaveConfirmedRule += SaveQuickRule;
        _initialized = true;
        ShowPage(Page.Import);
        RefreshSourcePreview();
    }

    private void ImportNav_Click(object sender, RoutedEventArgs e) => ShowPage(Page.Import);
    private void MappingNav_Click(object sender, RoutedEventArgs e) => ShowPage(Page.Mapping);
    private void CleanNav_Click(object sender, RoutedEventArgs e) => ShowPage(Page.Clean);
    private void SummaryNav_Click(object sender, RoutedEventArgs e) => ShowPage(Page.Summary);

    private void ShowPage(Page page)
    {
        if (page != Page.Import && !CanProcess)
            return;
        if (page == Page.Mapping && !ConfirmUncertainHeadings())
            page = Page.Import;
        _page = page;
        if (_quick)
            _quickPage = page;
        else
            _professionalPage = page;
        _retrySave = false;
        var panels = new[] { ImportPage, MappingPage, CleanPage, SummaryPage };
        var navigation = new[] { ImportNav, MappingNav, CleanNav, SummaryNav };
        for (int index = 0; index < panels.Length; index++)
        {
            bool active = index == (int)page;
            panels[index].Visibility = active && (index == (int)Page.Import || !_quick) ? Visibility.Visible : Visibility.Collapsed;
            bool currentStep = active || _quick && page == Page.Summary && index == (int)Page.Clean;
            navigation[index].Tag = currentStep ? "Active" : null;
            AutomationProperties.SetItemStatus(navigation[index], currentStep ? "当前步骤" : "");
        }

        (PageTitle.Text, PageTip.Text, PageAction.Content) = (_quick, page) switch
        {
            (true, Page.Mapping) => ("选择任务", "选择要做的事，也可以使用一套现成的规则。", "预览结果"),
            (true, Page.Clean) => ("预览并生成", "核对结果，再保存一份新表格。", "生成新文件"),
            (true, Page.Summary) => ("预览并生成", "已生成新表格。也可以再保存一份。", "再保存一份"),
            (true, _) => ("导入表格", "核对预览中的列名，确认第一行是姓名、金额等列名后再继续。", "选择任务"),
            (false, Page.Mapping) => ("列映射", "相同的目标列名会合并到同一列。源表缺少的列将留空。", "合并并预览"),
            (false, Page.Clean) => ("清理预览", "按筛选、空值处理、去重、排序的顺序执行。每次预览都会从合并后的数据重新计算。", "预览变更"),
            (false, Page.Summary) => ("统计与导出", "可按列分组统计记录数和合计。导出时请使用新的 XLSX 文件名。", "导出 Excel"),
            _ => ("导入数据", "每张表的第一行应为表头。", "前往列映射")
        };
        QuickWork.Visibility = _quick && page != Page.Import ? Visibility.Visible : Visibility.Collapsed;
        if (_quick && page != Page.Import)
        {
            if (!_libraryLoaded)
                LoadQuickLibrary();
            QuickWork.ShowConfiguration(page == Page.Mapping);
        }
        if (!_quick && page == Page.Mapping && MappingSource.SelectedItem is null)
            MappingSource.SelectedItem = Sources.SelectedItem ?? _sources.FirstOrDefault();
        if (!_quick && page == Page.Clean)
            RefreshCleanPreview();
        if (!_quick && page == Page.Summary)
            RefreshSummaryPreview();
        UpdateControls();
    }

    private bool ConfirmUncertainHeadings()
    {
        var uncertain = _sources.Where(source => !_confirmedHeadings.Contains(source) &&
            source.Sheet.Data.Headers.All(heading => double.TryParse(heading, NumberStyles.Float, CultureInfo.InvariantCulture, out _) ||
                DateTime.TryParseExact(heading, ["yyyy-MM-dd", "yyyy/M/d"], CultureInfo.InvariantCulture, DateTimeStyles.None, out _))).ToArray();
        if (uncertain.Length == 0)
            return true;
        if (!WorkspaceDialogs.ConfirmHeadings(this, uncertain.Select(item => item.Name).ToArray()))
            return false;
        _confirmedHeadings.UnionWith(uncertain);
        return true;
    }

    private void UpdateControls()
    {
        if (!_initialized)
            return;
        ImportNav.Content = _quick ? "导入表格" : "导入数据";
        MappingNav.Content = _quick ? "选择任务" : "列映射";
        CleanNav.Content = _quick ? "预览并生成" : "清理预览";
        SummaryNav.Visibility = _quick ? Visibility.Collapsed : Visibility.Visible;
        ModeQuick.IsChecked = _quick;
        ModePro.IsChecked = !_quick;
        AutomationProperties.SetItemStatus(ModeQuick, _quick ? "当前模式" : "");
        AutomationProperties.SetItemStatus(ModePro, !_quick ? "当前模式" : "");
        ImportOptions.Visibility = _quick ? Visibility.Collapsed : Visibility.Visible;
        MappingNav.IsEnabled = CanProcess;
        CleanNav.IsEnabled = CanProcess && (_quick ? QuickWork.Result is not null : _merged is not null);
        SummaryNav.IsEnabled = CanProcess && (_quick ? QuickWork.Result is not null : _clean is not null);
        RemoveSource.IsEnabled = Sources.SelectedItem is not null;
        ActivityButton.IsEnabled = _activity.Count > 0;
        CleanNext.Visibility = !_quick && _page == Page.Clean ? Visibility.Visible : Visibility.Collapsed;
        CleanNext.IsEnabled = CanProcess && _clean is not null;
        ReviewImports.Visibility = _issues.Count > 0 ? Visibility.Visible : Visibility.Collapsed;
        ReviewImports.Content = $"处理未导入文件（{_issues.Count:N0}）";
        bool welcome = _page == Page.Import && _sources.Count == 0;
        PageHeader.Visibility = welcome ? Visibility.Collapsed : Visibility.Visible;
        PageAction.Visibility = welcome || _issues.Count > 0 ? Visibility.Collapsed : Visibility.Visible;
        PageAction.IsEnabled = CanProcess && ((_quick, _page) switch
        {
            (true, Page.Clean or Page.Summary) => QuickWork.Result is not null,
            (false, Page.Clean) => _merged is not null,
            (false, Page.Summary) => _clean is not null && (GroupColumn.SelectedIndex == 0 || _group is not null),
            _ => _sources.Count > 0
        });
        if (_retrySave)
            PageAction.Content = "重新选择保存位置";
        FilterModeChoice.IsEnabled = FilterColumn.SelectedIndex > 0;
        FilterValue.IsEnabled = FilterModeChoice.IsEnabled;
        BlankModeChoice.IsEnabled = BlankColumn.SelectedIndex > 0;
        BlankValue.IsEnabled = BlankModeChoice.IsEnabled && BlankModeChoice.SelectedIndex == 2;
        SortModeChoice.IsEnabled = SortColumn.SelectedIndex > 0;
        SumColumn.IsEnabled = GroupColumn.SelectedIndex > 0;
        GroupButton.IsEnabled = _clean is not null && GroupColumn.SelectedIndex > 0;
        SourceCount.Text = $"源表格（{_sources.Count:N0}）";
    }

    private void PickFiles_Click(object sender, RoutedEventArgs e)
    {
        var dialog = new OpenFileDialog
        {
            Title = "选择要导入的文件",
            Filter = "数据文件（XLSX、CSV）|*.xlsx;*.csv|所有文件|*.*",
            Multiselect = true,
            CheckFileExists = true
        };
        if (dialog.ShowDialog(this) == true)
            StartImport(dialog.FileNames);
    }

    private void Window_DragOver(object sender, DragEventArgs e)
    {
        e.Effects = !_busy && e.Data.GetDataPresent(DataFormats.FileDrop) ? DragDropEffects.Copy : DragDropEffects.None;
        if (e.Effects == DragDropEffects.Copy && _page == Page.Import)
            ImportAction.Background = (Brush)FindResource("DragSurface");
        e.Handled = true;
    }

    private void Window_DragLeave(object sender, DragEventArgs e) => ImportAction.Background = (Brush)FindResource("DropSurface");

    private void Window_Drop(object sender, DragEventArgs e)
    {
        Window_DragLeave(sender, e);
        e.Handled = true;
        if (!_busy && e.Data.GetData(DataFormats.FileDrop) is string[] files)
            StartImport(files);
    }

    private async void StartImport(string[] files)
    {
        CsvEncoding? encoding = !_quick && EncodingChoice.SelectedIndex > 0 ? (CsvEncoding)(EncodingChoice.SelectedIndex - 1) : null;
        char? delimiter = !_quick && DelimiterChoice.SelectedIndex > 0 ? ",;\t"[DelimiterChoice.SelectedIndex - 1] : null;
        await ImportAsync(files, encoding, delimiter);
    }

    private async Task ImportAsync(string[] files, CsvEncoding? encoding, char? delimiter)
    {
        if (_busy)
            return;
        string[] fullPaths = files.Select(Path.GetFullPath).Distinct(StringComparer.OrdinalIgnoreCase).ToArray();
        _protectedPaths.UnionWith(fullPaths);
        var known = _sources.Select(item => item.FullPath).ToHashSet(StringComparer.OrdinalIgnoreCase);
        int existingRows = _sources.Sum(item => item.Sheet.Data.Rows.Count);
        long existingCells = _sources.Sum(item => (long)item.Sheet.Data.Rows.Count * item.Sheet.Data.Headers.Length);
        ShowPage(Page.Import);
        await RunOperation($"正在读取 {files.Length:N0} 个文件…", async () =>
        {
            var batch = await Task.Run(() => ReadFiles(fullPaths, known, encoding, delimiter, existingRows, existingCells));
            foreach (string path in fullPaths)
                _issues.Remove(path);
            foreach (var issue in batch.Errors)
                _issues[issue.Path] = issue;
            foreach (var note in batch.Notes)
                _activity.Add(note);
            if (batch.Sources.Count > 0 || batch.Errors.Count > 0)
                InvalidateMerge();
            if (batch.Sources.Count > 0)
            {
                foreach (var result in batch.Sources)
                    _sources.Add(result);
                QuickWork.SetSources(_sources.Select(item => item.Sheet));
                Sources.SelectedItem = batch.Sources[0];
                MappingSource.SelectedItem = Sources.SelectedItem;
            }

            string message = $"已导入 {batch.Sources.Count:N0} 张表，共 {batch.Sources.Sum(source => source.Sheet.Data.Rows.Count):N0} 条记录";
            if (_issues.Count > 0)
                message += $"。{_issues.Count:N0} 个文件导入失败，请先查看并处理。";
            else if (batch.Notes.Any(note => note.Status != "已导入"))
                message += "。详情见处理记录。";
            SetStatus(message, _issues.Count > 0);
        });
    }

    private ImportBatch ReadFiles(string[] files, HashSet<string> known, CsvEncoding? encoding, char? delimiter, int rows, long cells)
    {
        var result = new ImportBatch();
        foreach (string file in files)
        {
            string name = Path.GetFileName(file);
            if (!known.Add(file))
            {
                result.Notes.Add(new ActivityEntry(DateTime.Now, name, "已跳过", "该文件已导入。", "如需重新导入，请先从任务中移除它的所有表格。"));
                continue;
            }
            try
            {
                var imported = TableImporter.ReadAutomatically(file, encoding, delimiter);
                int addedRows = imported.Sheets.Sum(sheet => sheet.Data.Rows.Count);
                long addedCells = imported.Sheets.Sum(sheet => (long)sheet.Data.Rows.Count * sheet.Data.Headers.Length);
                if (rows + addedRows > TableLimits.MaxRows || cells + addedCells > TableLimits.MaxCells)
                    throw new TableException("导入此文件会使工作区超过 10 万条记录或 100 万个单元格。请移除部分源表或分批处理。");
                result.Sources.AddRange(imported.Sheets.Select(sheet => new WorkspaceSource(sheet, MappingChanged)));
                rows += addedRows;
                cells += addedCells;
                result.Notes.Add(new ActivityEntry(DateTime.Now, name, "已导入", $"{imported.Sheets.Count:N0} 张表、{addedRows:N0} 条记录"));
                result.Notes.AddRange(imported.Notices.Select(note => new ActivityEntry(DateTime.Now, name, "导入提示", note)));
            }
            catch (TableException ex)
            {
                result.Errors.Add(new ImportIssue(file, ex.Message));
                result.Notes.Add(new ActivityEntry(DateTime.Now, name, "导入失败", ex.Message, "点“处理未导入文件”重试、移除或确认跳过。"));
            }
        }
        return result;
    }

    private sealed record ImportBatch
    {
        public List<WorkspaceSource> Sources { get; } = [];
        public List<ActivityEntry> Notes { get; } = [];
        public List<ImportIssue> Errors { get; } = [];
    }

    private void RemoveSource_Click(object sender, RoutedEventArgs e)
    {
        if (Sources.SelectedItem is not WorkspaceSource selected)
            return;
        int index = Sources.SelectedIndex;
        _sources.Remove(selected);
        _confirmedHeadings.Remove(selected);
        InvalidateMerge();
        QuickWork.SetSources(_sources.Select(item => item.Sheet));
        if (_sources.Count > 0)
            Sources.SelectedIndex = Math.Min(index, _sources.Count - 1);
        AddActivity("已移除", "从本次任务移除，磁盘上的文件保留。", selected.Name);
        SetStatus($"已从任务移除“{selected.Name}”，磁盘上的文件保留。");
        UpdateControls();
    }

    private void Sources_SelectionChanged(object sender, SelectionChangedEventArgs e) => RefreshSourcePreview();

    private void RefreshSourcePreview()
    {
        if (!_initialized)
            return;
        var data = (Sources.SelectedItem as WorkspaceSource)?.Sheet.Data;
        TablePreview.Show(ImportGrid, data);
        ImportCaption.Text = data is null ? "请选择源表格" : $"{TablePreview.Size(data)} · 已导入共 {_sources.Sum(source => source.Sheet.Data.Rows.Count):N0} 条";
        UpdateImportLayout();
        UpdateControls();
    }

    private void UpdateImportLayout()
    {
        bool hasSources = _sources.Count > 0;
        ImportArt.Visibility = hasSources ? Visibility.Collapsed : Visibility.Visible;
        ImportTables.Visibility = hasSources ? Visibility.Visible : Visibility.Collapsed;
        ImportArtColumn.Width = hasSources ? new GridLength(0) : new GridLength(12, GridUnitType.Star);
        ImportFormRow.Height = hasSources ? GridLength.Auto : new GridLength(1, GridUnitType.Star);
        ImportTableRow.Height = hasSources ? new GridLength(1, GridUnitType.Star) : new GridLength(0);
        Grid.SetColumnSpan(ImportForm, hasSources ? 2 : 1);
        Grid.SetColumnSpan(ImportPrompt, hasSources ? 1 : 2);
        Grid.SetColumnSpan(ImportAction, hasSources ? 1 : 2);
        Grid.SetRow(ImportAction, hasSources ? 0 : 1);
        Grid.SetColumn(ImportAction, hasSources ? 1 : 0);
        ImportAction.Margin = hasSources ? new Thickness(12, 0, 0, 0) : new Thickness(0, 18, 0, 0);
        ImportForm.Padding = hasSources ? new Thickness(0, 0, 0, 2) : new Thickness(8, 0, 20, 0);
        ImportOptions.Margin = new Thickness(0, hasSources ? 8 : 15, 0, 0);
        WelcomeTitle.Visibility = hasSources ? Visibility.Collapsed : Visibility.Visible;
        DropHint.Visibility = hasSources ? Visibility.Collapsed : Visibility.Visible;
        DropFormats.Visibility = hasSources ? Visibility.Collapsed : Visibility.Visible;
        ImportAction.Padding = hasSources ? new Thickness(0) : new Thickness(14,12,14,12);
        ImportAction.BorderThickness = hasSources ? new Thickness(0) : new Thickness(1);
        DropTitle.Text = hasSources ? "添加或拖入文件" : "合并、清理和导出 Excel 数据。";
        DropTitle.FontSize = hasSources ? 18 : 17;
        DropTitle.FontWeight = hasSources ? FontWeights.SemiBold : FontWeights.Normal;
        DropTitle.Margin = hasSources ? new Thickness(0, 5, 0, 0) : new Thickness(0, 14, 0, 0);
    }

    private void MappingSource_SelectionChanged(object sender, SelectionChangedEventArgs e)
    {
        if (_initialized)
            MappingGrid.ItemsSource = (MappingSource.SelectedItem as WorkspaceSource)?.Columns;
    }

    private void MappingChanged()
    {
        bool wasMerged = _merged is not null;
        InvalidateMerge();
        if (wasMerged)
            SetStatus("列映射已修改，请重新合并。");
        UpdateControls();
    }

    private void InvalidateMerge()
    {
        _merged = null;
        _clean = null;
        _group = null;
        QuickWork.Invalidate();
    }

    private async void PageAction_Click(object sender, RoutedEventArgs e)
    {
        if (!CanProcess)
            return;
        if (_quick && _page != Page.Import)
        {
            if (_page == Page.Mapping)
                await PreviewQuickAsync();
            else
                await ExportQuickAsync();
            return;
        }
        switch (_page)
        {
            case Page.Import: ShowPage(Page.Mapping); break;
            case Page.Mapping: await MergeAsync(); break;
            case Page.Clean: await CleanAsync(); break;
            case Page.Summary: await ExportAsync(); break;
        }
    }

    private async Task MergeAsync()
    {
        var mappings = _sources.Select(source => source.CaptureMapping()).ToArray();
        await RunOperation("正在合并源表格…", async () =>
        {
            var merged = await Task.Run(() => TableProcessor.Merge(mappings));
            InvalidateMerge();
            ResetColumnChoices(merged.Headers);
            _merged = merged;
            _clean = new CleanResult(merged, 0, 0, 0, 0);
            _before = false;
            ShowPage(Page.Clean);
            Report($"合并完成 · {mappings.Length:N0} 张源表 · {merged.Rows.Count:N0} 条记录 · {merged.Headers.Length:N0} 列");
        });
    }

    private void ResetColumnChoices(string[] headers)
    {
        FilterValue.Clear();
        BlankValue.Clear();
        FilterModeChoice.SelectedIndex = BlankModeChoice.SelectedIndex = SortModeChoice.SelectedIndex = 0;
        SetColumns(FilterColumn, "不筛选", headers);
        SetColumns(BlankColumn, "不处理空值", headers);
        SetColumns(SortColumn, "保留顺序", headers);
        SetColumns(GroupColumn, "跳过统计", headers);
        SetColumns(SumColumn, "只统计记录数", headers);
        _dedup.Clear();
        DedupChoices.Children.Clear();
        foreach (string header in headers)
        {
            var check = new CheckBox
            {
                Content = header,
                Margin = new Thickness(4, 4, 8, 4),
                MaxWidth = 200,
                ToolTip = header
            };
            AutomationProperties.SetName(check, $"去重列 · {header}");
            AutomationProperties.SetAutomationId(check, $"DedupColumn{_dedup.Count}");
            check.Checked += Dedup_Changed;
            check.Unchecked += Dedup_Changed;
            DedupChoices.Children.Add(check);
            _dedup.Add(check);
        }
    }

    private static void SetColumns(ComboBox box, string skip, string[] headers)
    {
        box.ItemsSource = new[] { skip }.Concat(headers).ToArray();
        box.SelectedIndex = 0;
    }

    private void CleanSelection_Changed(object sender, SelectionChangedEventArgs e) => CleaningChanged();
    private void CleanText_Changed(object sender, TextChangedEventArgs e) => CleaningChanged();
    private void Dedup_Changed(object sender, RoutedEventArgs e) => CleaningChanged();

    private void CleaningChanged()
    {
        if (!_initialized || _merged is null)
            return;
        bool refresh = _clean is not null || !_before;
        _clean = null;
        _group = null;
        _before = true;
        if (refresh)
            RefreshCleanPreview();
        SetStatus("清理规则已修改，请点击“预览变更”。");
        UpdateControls();
    }

    private async Task CleanAsync()
    {
        if (_merged is not { } merged)
            return;
        var options = new CleanOptions(
            FilterColumn.SelectedIndex > 0
                ? new FilterRule(FilterColumn.SelectedIndex - 1, (FilterMode)FilterModeChoice.SelectedIndex, FilterValue.Text) : null,
            BlankColumn.SelectedIndex > 0
                ? new BlankRule(BlankColumn.SelectedIndex - 1, (BlankMode)BlankModeChoice.SelectedIndex, BlankValue.Text) : null,
            _dedup.Select((check, index) => check.IsChecked == true ? index : -1).Where(index => index >= 0).ToArray(),
            SortColumn.SelectedIndex > 0
                ? new SortRule(SortColumn.SelectedIndex - 1, (SortMode)SortModeChoice.SelectedIndex) : null);
        await RunOperation("正在生成清理预览…", async () =>
        {
            _clean = await Task.Run(() => TableProcessor.Clean(merged, options));
            _group = null;
            _before = false;
            RefreshCleanPreview();
            AddActivity("清理完成", $"{merged.Rows.Count:N0} → {_clean.Table.Rows.Count:N0} 条记录。{CleanCounts(_clean)}");
            SetStatus("清理完成。可对照处理前后，或继续统计与导出。");
        });
    }

    private static string CleanCounts(CleanResult clean) =>
        $"筛除 {clean.Filtered:N0} · 移除空值行 {clean.RemovedBlanks:N0} · 填充 {clean.FilledBlanks:N0} · 去重 {clean.Duplicates:N0}";

    private void Compare_Click(object sender, RoutedEventArgs e)
    {
        _before = !_before;
        RefreshCleanPreview();
    }

    private void RefreshCleanPreview()
    {
        bool showBefore = _before || _clean is null;
        var data = showBefore ? _merged : _clean?.Table;
        TablePreview.Show(CleanGrid, data);
        PreviewTitle.Text = showBefore ? "处理前 · 合并数据" : "处理后 · 清理结果";
        CleanCaption.Text = data is null ? "" : TablePreview.Size(data);
        if (!showBefore && _clean is { } clean)
            CleanCaption.Text += " · " + TablePreview.Counts(_merged!.Rows.Count, clean.Table.Rows.Count, clean.Table.Rows.Count) + " · " + CleanCounts(clean);
        CompareButton.Content = showBefore ? "查看处理后" : "查看处理前";
        CompareButton.IsEnabled = _clean is not null;
        ProChanges.IsEnabled = _clean?.Changes.Count > 0;
    }

    private void GroupSelection_Changed(object sender, SelectionChangedEventArgs e)
    {
        if (!_initialized || _page != Page.Summary)
            return;
        _group = null;
        RefreshSummaryPreview();
        SetStatus(GroupColumn.SelectedIndex > 0 ? "请点击“计算统计”更新结果。" : "可直接导出清理后的数据。");
        UpdateControls();
    }

    private async void Group_Click(object sender, RoutedEventArgs e)
    {
        if (_clean is not { } clean || GroupColumn.SelectedIndex <= 0)
            return;
        int category = GroupColumn.SelectedIndex - 1;
        int? sum = SumColumn.SelectedIndex > 0 ? SumColumn.SelectedIndex - 1 : null;
        await RunOperation("正在计算分组统计…", async () =>
        {
            _group = await Task.Run(() => TableProcessor.Group(clean.Table, category, sum));
            RefreshSummaryPreview();
            AddActivity("统计完成", GroupCounts(_group));
            SetStatus("统计完成。导出的工作簿将包含分组统计。");
        });
    }

    private string GroupCounts(GroupResult group)
    {
        string caption = $"{group.Table.Rows.Count:N0} 组 · 共 {_clean?.Table.Rows.Count:N0} 条记录";
        if (SumColumn.SelectedIndex > 0)
            caption += $" · 求和列有 {group.BlankNumbers:N0} 条空值";
        if (group.ExactTextTotals > 0)
            caption += $" · {group.ExactTextTotals:N0} 个合计值将以文本导出，以保留精度";
        return caption;
    }

    private void RefreshSummaryPreview()
    {
        var group = GroupColumn.SelectedIndex > 0 ? _group : null;
        bool pending = GroupColumn.SelectedIndex > 0 && group is null;
        var data = pending ? null : group?.Table ?? _clean?.Table;
        TablePreview.Show(SummaryGrid, data);
        SummaryEmpty.Visibility = pending ? Visibility.Visible : Visibility.Collapsed;
        SummaryEmpty.Text = "点击“计算统计”预览分组结果。";
        SummaryPreviewTitle.Text = GroupColumn.SelectedIndex > 0 ? "分组统计" : "处理结果";
        SummaryCaption.Text = group is not null ? GroupCounts(group) +
            (group.Table.Rows.Count > 200 ? " · 显示前 200 组" : "") : data is null ? "" : TablePreview.Size(data);
    }

    private async Task ExportAsync()
    {
        if (!CanProcess || _clean is not { } clean || GroupColumn.SelectedIndex > 0 && _group is null)
            return;
        if (ChooseOutputPath() is not string path)
            return;
        var summary = GroupColumn.SelectedIndex > 0 ? _group?.Table : null;
        await RunOperation("正在写入新的 Excel 文件…", async () =>
        {
            await Task.Run(() => XlsxExporter.WriteNew(path, clean.Table, summary));
            AddActivity("已生成", $"{clean.Table.Rows.Count:N0} 条记录" +
                (summary is null ? "" : $"，另含 {summary.Rows.Count:N0} 组统计结果。"), Path.GetFileName(path));
            SetStatus($"导出完成 · {Path.GetFileName(path)} · {clean.Table.Rows.Count:N0} 条记录");
        }, savingFile: Path.GetFileName(path));
    }

    private async Task RunOperation(string message, Func<Task> work, string? savingFile = null)
    {
        if (_busy)
            return;
        _busy = true;
        Shell.IsEnabled = false;
        SetStatus(message);
        try
        {
            await work();
        }
        catch (TableException ex)
        {
            if (savingFile is not null)
                ReportSaveFailure(ex.Message, savingFile);
            else
                Report(ex.Message, error: true);
        }
        finally
        {
            _busy = false;
            Shell.IsEnabled = true;
            UpdateControls();
        }
    }

    private void Report(string message, bool error = false)
    {
        AddActivity(error ? "需要处理" : "已完成", message);
        SetStatus(message, error);
    }

    private void AddActivity(string status, string message, string file = "", string guidance = "")
    {
        _activity.Add(new ActivityEntry(DateTime.Now, file, status, message, guidance));
        ActivityButton.IsEnabled = true;
    }

    private void SetStatus(string text, bool error = false)
    {
        Status.Text = text;
        Status.ToolTip = text;
        LocalNote.Visibility = string.IsNullOrEmpty(text) ? Visibility.Visible : Visibility.Collapsed;
        Status.Foreground = (Brush)FindResource(error ? "Error" : "Muted");
        UIElementAutomationPeer.FromElement(Status)?.RaiseAutomationEvent(AutomationEvents.LiveRegionChanged);
    }

    private void Activity_Click(object sender, RoutedEventArgs e)
    {
        new ActivityLog(_activity) { Owner = this }.ShowDialog();
    }
}
