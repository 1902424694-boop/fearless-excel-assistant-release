namespace Fearless.Core;

public enum QuickTask { Merge, Deduplicate, Tidy, Summary, Template }

public sealed record QuickRules
{
    public QuickTask Task { get; init; }
    public bool KeepDifferentColumns { get; init; }
    public string? DuplicateColumn { get; init; }
    public string? FilterColumn { get; init; }
    public string FilterText { get; init; } = "";
    public string? BlankColumn { get; init; }
    public BlankMode Blank { get; init; }
    public string FillText { get; init; } = "";
    public string? SortColumn { get; init; }
    public string? GroupColumn { get; init; }
    public string? SumColumn { get; init; }
    public TemplateRule? Template { get; init; }
}

public sealed record QuickResult(TableData Before, CleanResult Cleaned, GroupResult? Summary, TemplatePlan? Template)
{
    public TableData Preview => Template?.Data ?? Summary?.Table ?? Cleaned.Table;
}

public static class QuickProcessor
{
    private static readonly StringComparer HeaderComparer = StringComparer.OrdinalIgnoreCase;

    public static QuickResult Run(IReadOnlyList<SourceSheet> sources, QuickRules rules)
    {
        if (sources.Count == 0)
            throw new TableException("请先导入表格。");

        var template = rules.Task == QuickTask.Template
            ? rules.Template ?? throw new TableException("请先选择 Excel 模板并确认填写位置。")
            : null;
        var needed = rules.Task switch
        {
            QuickTask.Deduplicate => new[] { rules.DuplicateColumn ?? throw new TableException("请选一列，用这一列判断哪些行重复。") },
            QuickTask.Tidy => new[] { rules.FilterColumn, rules.Blank == BlankMode.Keep ? null : rules.BlankColumn, rules.SortColumn },
            QuickTask.Summary => new[] { rules.GroupColumn ?? throw new TableException("请选择按哪一列汇总。"), rules.SumColumn },
            QuickTask.Template => template!.Columns.Select(column => column.Source).ToArray(),
            _ => []
        };
        var expected = sources[0].Data.Headers.ToHashSet(HeaderComparer);
        foreach (var source in sources)
        {
            var headers = source.Data.Headers.ToHashSet(HeaderComparer);
            var missing = needed.OfType<string>().Where(column => !headers.Contains(column)).ToArray();
            if (missing.Length > 0)
                throw new TableException($"“{source.DisplayName}”缺少本次任务需要的列：{string.Join("、", missing)}。请检查表头，或到专业模式对齐列名。");
            if (rules.KeepDifferentColumns || expected.SetEquals(headers))
                continue;
            var differences = expected.Except(headers, HeaderComparer).Concat(headers.Except(expected, HeaderComparer));
            throw new TableException($"“{source.DisplayName}”与第一张表的列名不一致（{string.Join("、", differences)}）。如要保留全部列，请勾选“允许不同的列，缺少的位置留空”；同义列可在专业模式对齐。");
        }

        var before = TableProcessor.Merge(sources.Select(source => new ColumnMapping(source, source.Data.Headers)).ToArray());
        int? Index(string? header)
        {
            if (header is null)
                return null;
            int index = Array.FindIndex(before.Headers, value => HeaderComparer.Equals(value, header));
            return index >= 0 ? index : throw new TableException($"当前表格中找不到“{header}”列。");
        }
        var clean = rules.Task switch
        {
            QuickTask.Deduplicate => TableProcessor.Clean(before, new CleanOptions(null, null, [Index(rules.DuplicateColumn)!.Value], null)),
            QuickTask.Tidy => TableProcessor.Clean(before, new CleanOptions(
                Index(rules.FilterColumn) is int filter ? new FilterRule(filter, FilterMode.Contains, rules.FilterText) : null,
                rules.Blank == BlankMode.Keep ? null : new BlankRule(
                    Index(rules.BlankColumn) ?? throw new TableException("请选择哪一列需要处理空白。"), rules.Blank, rules.FillText),
                [], Index(rules.SortColumn) is int sort ? new SortRule(sort, SortMode.TextAscending) : null)),
            _ => new CleanResult(before, 0, 0, 0, 0)
        };
        var summary = rules.Task == QuickTask.Summary
            ? TableProcessor.Group(clean.Table, Index(rules.GroupColumn)!.Value, Index(rules.SumColumn)) : null;
        var plan = template is null ? null : TemplateWorkbook.Prepare(template, clean.Table);
        return new QuickResult(before, clean, summary, plan);
    }
}
