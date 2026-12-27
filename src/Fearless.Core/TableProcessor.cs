using System.Globalization;
using System.Numerics;
using System.Text.RegularExpressions;

namespace Fearless.Core;

public enum FilterMode { Contains, Equals, DoesNotEqual }
public enum BlankMode { Keep, Remove, Fill }
public enum SortMode { TextAscending, TextDescending, NumberAscending, NumberDescending }
public sealed record FilterRule(int Column, FilterMode Mode, string Value);
public sealed record BlankRule(int Column, BlankMode Mode, string Value);
public sealed record SortRule(int Column, SortMode Mode);
public sealed record CleanOptions(FilterRule? Filter, BlankRule? Blank, IReadOnlyList<int> Deduplicate, SortRule? Sort);
public sealed record RowChange(string FileOrSheet, string? SourcePath, int Line, string Action, string Column, string Before, string After);
public sealed record CleanResult(TableData Table, int Filtered, int RemovedBlanks, int FilledBlanks, int Duplicates)
{
    public IReadOnlyList<RowChange> Changes { get; init; } = [];
}
public sealed record GroupResult(TableData Table, int BlankNumbers, int ExactTextTotals);

public static class TableProcessor
{
    public static bool IsBlank(CellValue? cell) => cell is null || cell.IsBlank;

    public static TableData Merge(IReadOnlyList<ColumnMapping> mappings)
    {
        if (mappings.Count == 0)
            throw new TableException("请先导入至少一张表。");
        var columns = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
        var destinations = new List<int[]>();
        int total = 0;
        foreach (var mapping in mappings)
        {
            var targets = mapping.Targets.Select(target => target.Trim()).ToArray();
            if (targets.Length != mapping.Sheet.Data.Headers.Length)
                throw new TableException("映射列数与源表列数不符。");
            if (targets.Any(string.IsNullOrEmpty))
                throw new TableException($"“{mapping.Sheet.DisplayName}”的映射列名有空白。请为每列指定名称。");
            if (targets.Distinct(StringComparer.OrdinalIgnoreCase).Count() != targets.Length)
                throw new TableException($"“{mapping.Sheet.DisplayName}”有多列映射到同一名称。请为这些列使用不同名称，以免数据互相覆盖。");
            var indices = new int[targets.Length];
            for (int index = 0; index < targets.Length; index++)
            {
                string target = targets[index];
                TableLimits.CheckText(target);
                if (!columns.TryGetValue(target, out int destination))
                {
                    destination = columns.Count;
                    columns.Add(target, destination);
                }
                indices[index] = destination;
            }
            destinations.Add(indices);
            total += mapping.Sheet.Data.Rows.Count;
            TableLimits.CheckSize(columns.Count, total);
        }

        var rows = new List<DataRow>(total);
        for (int index = 0; index < mappings.Count; index++)
        {
            foreach (var row in mappings[index].Sheet.Data.Rows)
            {
                var cells = new CellValue?[columns.Count];
                for (int column = 0; column < row.Cells.Length; column++)
                    cells[destinations[index][column]] = row.Cells[column];
                rows.Add(row with { Cells = cells });
            }
        }
        return new TableData(columns.Keys.ToArray(), rows);
    }

    public static CleanResult Clean(TableData data, CleanOptions options)
    {
        var rows = data.Rows;
        var changes = new List<RowChange>();
        int filtered = 0, removed = 0, filled = 0, duplicates = 0;
        void Track(DataRow row, string action, int column, string after = "") =>
            changes.Add(new RowChange(row.Origin, row.SourcePath, row.Line, action, data.Headers[column],
                row.Cells[column]?.Display ?? "", after));
        if (options.Filter is { } filter)
        {
            CheckColumn(data, filter.Column);
            if (filter.Value.Length == 0)
                throw new TableException("请输入筛选条件。要处理空值，请使用“空值处理”。");
            rows = rows.Where(row =>
            {
                if (Matches(row.Cells[filter.Column], filter))
                    return true;
                Track(row, "没有通过筛选", filter.Column);
                return false;
            }).ToArray();
            filtered = data.Rows.Count - rows.Count;
        }
        if (options.Blank is { Mode: not BlankMode.Keep } blank)
        {
            CheckColumn(data, blank.Column);
            if (blank.Mode == BlankMode.Remove)
            {
                int before = rows.Count;
                rows = rows.Where(row =>
                {
                    if (!IsBlank(row.Cells[blank.Column]))
                        return true;
                    Track(row, "空白行已移除", blank.Column);
                    return false;
                }).ToArray();
                removed = before - rows.Count;
            }
            else
            {
                if (string.IsNullOrWhiteSpace(blank.Value))
                    throw new TableException("请输入要填入空白单元格的文本。");
                TableLimits.CheckText(blank.Value);
                var value = new CellValue(blank.Value);
                rows = rows.Select(row =>
                {
                    if (!IsBlank(row.Cells[blank.Column]))
                        return row;
                    var cells = (CellValue?[])row.Cells.Clone();
                    cells[blank.Column] = value;
                    Track(row, "填入内容", blank.Column, value.Display);
                    filled++;
                    return row with { Cells = cells };
                }).ToArray();
            }
        }
        if (options.Deduplicate.Count > 0)
        {
            foreach (int column in options.Deduplicate)
                CheckColumn(data, column);
            int before = rows.Count;
            var seen = new Dictionary<string, DataRow>(StringComparer.Ordinal);
            string columns = string.Join("、", options.Deduplicate.Select(index => data.Headers[index]));
            rows = rows.Where(row =>
            {
                string key = Key(row, options.Deduplicate);
                if (seen.TryAdd(key, row))
                    return true;
                string values = string.Join(" ｜ ", options.Deduplicate.Select(index => row.Cells[index]?.Display ?? ""));
                changes.Add(new RowChange(row.Origin, row.SourcePath, row.Line, "重复行已移除", columns, values, $"保留 {seen[key].Location}"));
                return false;
            }).ToArray();
            duplicates = before - rows.Count;
        }
        if (options.Sort is { } sort)
        {
            CheckColumn(data, sort.Column);
            rows = Sort(rows, data.Headers[sort.Column], sort);
        }
        return new CleanResult(data with { Rows = rows }, filtered, removed, filled, duplicates) { Changes = changes };
    }

    public static GroupResult Group(TableData data, int groupColumn, int? sumColumn)
    {
        CheckColumn(data, groupColumn);
        if (sumColumn is int index)
            CheckColumn(data, index);
        var groups = new Dictionary<string, (CellValue? Label, int Count, BigInteger Sum)>(StringComparer.Ordinal);
        int blanks = 0;
        foreach (var row in data.Rows)
        {
            var cell = row.Cells[groupColumn];
            string key = IsBlank(cell) ? "" : cell!.Display;
            var group = groups.TryGetValue(key, out var existing)
                ? existing : (Label: IsBlank(cell) ? null : cell, Count: 0, Sum: BigInteger.Zero);
            if (sumColumn is int column)
            {
                if (IsBlank(row.Cells[column]))
                    blanks++;
                else
                    group.Sum += NumberRules.Read(row, column, data.Headers[column]);
            }
            group.Count++;
            groups[key] = group;
        }

        var rows = new List<DataRow>();
        int exactTextTotals = 0;
        foreach (var group in groups.Values)
        {
            var count = new CellValue(group.Count.ToString(CultureInfo.InvariantCulture), CellKind.Number);
            CellValue?[] values = [group.Label, count];
            if (sumColumn is not null)
            {
                var total = NumberRules.ToTotal(group.Sum);
                if (total.Kind == CellKind.Text)
                    exactTextTotals++;
                values = [group.Label, count, total];
            }
            rows.Add(new DataRow(values, "分组统计", rows.Count + 2));
        }
        string[] headers = sumColumn is int sum
            ? [$"分组 · {data.Headers[groupColumn]}", "记录数", $"合计 · {data.Headers[sum]}"]
            : [$"分组 · {data.Headers[groupColumn]}", "记录数"];
        foreach (string header in headers)
            TableLimits.CheckText(header);
        return new GroupResult(new TableData(headers, rows), blanks, exactTextTotals);
    }

    private static void CheckColumn(TableData data, int column)
    {
        if (column < 0 || column >= data.Headers.Length)
            throw new TableException("所选列已失效，请重新选择。");
    }

    private static bool Matches(CellValue? cell, FilterRule filter)
    {
        string text = cell?.Display ?? "";
        return filter.Mode switch
        {
            FilterMode.Contains => text.Contains(filter.Value, StringComparison.OrdinalIgnoreCase),
            FilterMode.Equals => string.Equals(text, filter.Value, StringComparison.OrdinalIgnoreCase),
            _ => !string.Equals(text, filter.Value, StringComparison.OrdinalIgnoreCase)
        };
    }

    private static string Key(DataRow row, IEnumerable<int> columns) =>
        string.Concat(columns.Select(column =>
        {
            var cell = row.Cells[column];
            string raw = IsBlank(cell) ? "" : cell!.Display;
            return $"{raw.Length.ToString(CultureInfo.InvariantCulture)}:{raw}";
        }));

    private static DataRow[] Sort(IReadOnlyList<DataRow> rows, string header, SortRule rule)
    {
        var nonblank = rows.Where(row => !IsBlank(row.Cells[rule.Column]));
        var blanks = rows.Where(row => IsBlank(row.Cells[rule.Column]));
        var sorted = rule.Mode switch
        {
            SortMode.NumberAscending => nonblank.OrderBy(row => NumberRules.Read(row, rule.Column, header)),
            SortMode.NumberDescending => nonblank.OrderByDescending(row => NumberRules.Read(row, rule.Column, header)),
            SortMode.TextDescending => nonblank.OrderByDescending(row => row.Cells[rule.Column]!.Display, StringComparer.Ordinal),
            _ => nonblank.OrderBy(row => row.Cells[rule.Column]!.Display, StringComparer.Ordinal)
        };
        return sorted.Concat(blanks).ToArray();
    }
}

internal static partial class NumberRules
{
    private const int Scale = 28;
    private static readonly BigInteger Unit = BigInteger.Pow(10, Scale);

    [GeneratedRegex(@"^([+-]?)([0-9]*)(?:\.([0-9]*))?(?:[eE]([+-]?[0-9]+))?$", RegexOptions.CultureInvariant)]
    private static partial Regex DecimalPattern();

    public static BigInteger Read(DataRow row, int column, string header)
    {
        var cell = row.Cells[column]!;
        if ((cell.Kind == CellKind.Text || cell.Kind == CellKind.Number) && TryScale(cell.Raw.Trim(), out var parsed))
            return parsed;
        throw new TableException($"{row.Location}的“{header}”不是可处理的数值。请用普通数字、小数点或科学计数法，并去掉货币符号和千位分隔符。支持最多 100 位整数和 28 位小数。");
    }

    private static bool TryScale(string text, out BigInteger value)
    {
        value = BigInteger.Zero;
        var match = DecimalPattern().Match(text);
        if (!match.Success)
            return false;
        var groups = match.Groups;
        string fraction = groups[3].Value;
        string digits = groups[2].Value + fraction;
        if (digits.Length == 0)
            return false;
        digits = digits.TrimStart('0');
        if (digits.Length == 0)
            return true;
        int exponent = 0;
        if (groups[4].Success && !int.TryParse(groups[4].Value, NumberStyles.AllowLeadingSign,
            CultureInfo.InvariantCulture, out exponent))
            return false;
        string significant = digits.TrimEnd('0');
        long shift = (long)exponent - fraction.Length + digits.Length - significant.Length;
        if (shift < -Scale || significant.Length + shift > 100)
            return false;
        value = BigInteger.Parse(significant, CultureInfo.InvariantCulture) * BigInteger.Pow(10, (int)shift + Scale);
        if (groups[1].Value == "-")
            value = -value;
        return true;
    }

    public static CellValue ToTotal(BigInteger scaled)
    {
        var integer = BigInteger.DivRem(BigInteger.Abs(scaled), Unit, out BigInteger fraction);
        string whole = integer.ToString(CultureInfo.InvariantCulture);
        string decimals = fraction.ToString($"D{Scale}", CultureInfo.InvariantCulture).TrimEnd('0');
        string text = (scaled.Sign < 0 ? "-" : "") + whole + (decimals.Length > 0 ? "." + decimals : "");
        int significant = (whole + decimals).Trim('0').Length;
        return new CellValue(text, significant > 15 ? CellKind.Text : CellKind.Number);
    }
}
