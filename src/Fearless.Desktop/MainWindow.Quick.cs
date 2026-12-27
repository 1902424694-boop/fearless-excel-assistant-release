using System.IO;
using System.Windows;
using Fearless.Core;
using Microsoft.Win32;

namespace Fearless.Desktop;

public partial class MainWindow
{
    private void Mode_Click(object sender, RoutedEventArgs e)
    {
        bool quick = sender == ModeQuick;
        if (!_initialized || quick == _quick)
            return;
        _quick = quick;
        Page destination = _quick ? _quickPage : _professionalPage;
        if (!CanProcess)
            destination = Page.Import;
        else if (destination is Page.Clean or Page.Summary && (_quick ? QuickWork.Result is null : _merged is null))
            destination = Page.Mapping;
        else if (!_quick && destination == Page.Summary && _clean is null)
            destination = Page.Clean;
        ShowPage(destination);
    }

    private async void ReviewImports_Click(object sender, RoutedEventArgs e)
    {
        var review = new ImportReview(_issues.Values.ToArray(), _sources.Count > 0) { Owner = this };
        if (review.ShowDialog() != true)
            return;
        if (review.Action == ReviewAction.Retry && review.Issue is { } retry)
        {
            await ImportAsync([retry.Path], review.Encoding, review.Delimiter);
            return;
        }
        if (review.Action == ReviewAction.Remove && review.Issue is { } removed)
        {
            _issues.Remove(removed.Path);
            AddActivity("已移除", removed.Reason, removed.Name, "只从本次任务移除，磁盘上的文件保留。");
        }
        if (review.Action == ReviewAction.Continue)
        {
            foreach (var issue in _issues.Values)
                AddActivity("已确认跳过", issue.Reason, issue.Name);
            _issues.Clear();
        }
        SetStatus(_issues.Count > 0 ? $"还有 {_issues.Count:N0} 个文件需要处理。" :
            _sources.Count == 0 ? "请添加要处理的文件。" : "可以继续处理已导入的表格。", _issues.Count > 0);
        UpdateControls();
    }

    private void LoadQuickLibrary()
    {
        _libraryLoaded = true;
        try { QuickWork.LoadLibrary(RuleLibrary.Read()); }
        catch (TableException ex)
        {
            QuickWork.LoadLibrary(RuleLibrary.BuiltIn());
            Report(ex.Message, error: true);
        }
    }

    private async void PickTemplate()
    {
        if (!CanProcess)
            return;
        var chooser = new OpenFileDialog
        {
            Title = "选择 Excel 模板", Filter = "用来填写的 Excel 模板（XLSX）|*.xlsx", CheckFileExists = true
        };
        if (chooser.ShowDialog(this) != true)
            return;
        TemplateFile? file = null;
        await RunOperation("正在读取模板…", async () =>
        {
            file = await Task.Run(() => TemplateWorkbook.Open(chooser.FileName));
            _protectedPaths.Add(file.Path);
            SetStatus("模板已读取，请确认填写范围。");
        });
        if (file is null)
            return;
        string[] headers = _sources.SelectMany(source => source.Sheet.Data.Headers).Distinct(StringComparer.OrdinalIgnoreCase).ToArray();
        var setup = new TemplateSetup(file, headers) { Owner = this };
        if (setup.ShowDialog() == true && setup.Rule is { } rule)
        {
            QuickWork.SetTemplate(rule);
            Report($"已确认模板“{Path.GetFileName(rule.Path)}”的填写范围：{rule.Sheet} · {rule.Range}。");
        }
    }

    private async Task PreviewQuickAsync()
    {
        var rules = QuickWork.Capture();
        var sources = _sources.Select(item => item.Sheet).ToArray();
        QuickWork.Invalidate();
        await RunOperation("正在准备预览…", async () =>
        {
            var (result, formattedTemplate) = await Task.Run(() =>
            {
                var result = QuickProcessor.Run(sources, rules);
                var formattedTemplate = result.Template is { } plan ? TemplateWorkbook.PreviewResult(plan, TablePreview.Limit) : null;
                return (result, formattedTemplate);
            });
            QuickWork.SetResult(rules, result, formattedTemplate);
            ShowPage(Page.Clean);
            string changes = result.Cleaned.Changes.Count == 0 ? "" : $" · 有 {result.Cleaned.Changes.Count:N0} 条变更明细";
            Report($"预览已更新 · 根据 {result.Before.Rows.Count:N0} 条记录处理{changes}。");
        });
    }

    private async Task ExportQuickAsync()
    {
        if (!CanProcess || QuickWork.Result is not { } result || ChooseOutputPath(result.Template?.Region.Path) is not string path)
            return;
        await RunOperation("正在生成新的 Excel 文件…", async () =>
        {
            await Task.Run(() =>
            {
                if (result.Template is { } plan)
                    TemplateWorkbook.WriteNew(path, plan);
                else
                    XlsxExporter.WriteNew(path, result.Cleaned.Table, result.Summary?.Table);
            });
            ShowPage(Page.Summary);
            AddActivity("已生成", $"{result.Cleaned.Table.Rows.Count:N0} 条记录", Path.GetFileName(path));
            SetStatus($"导出完成 · {Path.GetFileName(path)}");
        }, savingFile: Path.GetFileName(path));
    }

    private string? ChooseOutputPath(string? template = null)
    {
        if (!CanProcess)
            return null;
        var dialog = new SaveFileDialog
        {
            Title = "另存为新的 Excel 文件", FileName = $"FEARLESS-处理结果-{DateTime.Now:yyyyMMdd-HHmmss}.xlsx",
            DefaultExt = ".xlsx", AddExtension = true, OverwritePrompt = false,
            Filter = "Excel 工作簿（XLSX）|*.xlsx"
        };
        if (dialog.ShowDialog(this) != true)
            return null;
        string path = Path.GetFullPath(dialog.FileName);
        if (_protectedPaths.Contains(path) || (template is not null &&
            path.Equals(Path.GetFullPath(template), StringComparison.OrdinalIgnoreCase)))
        {
            ReportSaveFailure("不能覆盖原文件或原模板。", Path.GetFileName(path));
            return null;
        }
        return path;
    }

    private void ReportSaveFailure(string reason, string file = "")
    {
        const string guidance = "请选择其他文件名或本地文件夹。";
        AddActivity("保存失败", reason, file, guidance);
        SetStatus($"{reason}{guidance}", error: true);
        _retrySave = true;
        UpdateControls();
    }

    private void SaveQuickRule()
    {
        if (!CanProcess || QuickWork.ConfirmedRules is not { } rules || WorkspaceDialogs.AskRuleName(this) is not { } name)
            return;
        try
        {
            RuleLibrary.Save(name, rules);
            LoadQuickLibrary();
            Report($"已将规则“{name.Trim()}”保存到这台电脑。");
        }
        catch (TableException ex) { Report(ex.Message, error: true); }
    }

    private void ProChanges_Click(object sender, RoutedEventArgs e)
    {
        if (_clean is { } clean)
            WorkspaceDialogs.ShowChanges(this, clean.Changes);
    }
}
