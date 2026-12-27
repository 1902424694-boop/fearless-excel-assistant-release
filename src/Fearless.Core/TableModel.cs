namespace Fearless.Core;

public sealed class TableException(string message, Exception? inner = null) : Exception(message, inner);

public enum CellKind { Text, Number, Boolean, Date }

public sealed record NumberFormat(uint BuiltInId, string? Code = null);

public sealed record CellValue(string Raw, CellKind Kind = CellKind.Text, NumberFormat? Format = null)
{
    public bool IsBlank => Kind == CellKind.Text && string.IsNullOrWhiteSpace(Raw);
    public string Display => Kind == CellKind.Boolean ? Raw == "1" ? "TRUE" : "FALSE" : Raw;
}

public sealed record DataRow(CellValue?[] Cells, string Origin, int Line)
{
    public string Location => $"{Origin} 第 {Line:N0} 行";
    public string? SourcePath { get; init; }
}

public sealed record TableData(string[] Headers, IReadOnlyList<DataRow> Rows);
public sealed record SourceSheet(string Path, string Name, TableData Data)
{
    public string DisplayName => string.IsNullOrEmpty(Name)
        ? System.IO.Path.GetFileName(Path)
        : $"{System.IO.Path.GetFileName(Path)} · {Name}";
}

public sealed record ImportResult(IReadOnlyList<SourceSheet> Sheets, IReadOnlyList<string> Notices);
public sealed record ColumnMapping(SourceSheet Sheet, IReadOnlyList<string> Targets);

public static class TableLimits
{
    public const int MaxRows = 100_000;
    public const int MaxColumns = 512;
    public const int MaxCells = 1_000_000;
    public const int MaxText = 32_767;
    public const long MaxFileBytes = 50 * 1024 * 1024;
    public const long MaxExpandedBytes = 128 * 1024 * 1024;

    public static void CheckSize(int columns, int rows)
    {
        if (columns > MaxColumns || rows > MaxRows || (long)columns * rows > MaxCells)
            throw new TableException("超出本版容量上限（512 列、10 万条、100 万个单元格）。请分批处理。");
    }

    public static void CheckText(string text)
    {
        if (text.Length > MaxText)
            throw new TableException("有单元格超过 Excel 的 32,767 字符上限。");
        try
        {
            System.Xml.XmlConvert.VerifyXmlChars(text);
        }
        catch (System.Xml.XmlException ex)
        {
            throw new TableException("数据中含有 Excel 无法保存的字符。请检查文件编码或删除控制字符。", ex);
        }
    }

    public static string[] Headers(IEnumerable<CellValue?> cells)
    {
        var names = cells.Select(cell => cell?.Display.Trim() ?? "").ToArray();
        if (names.Length == 0 || names.Any(string.IsNullOrWhiteSpace))
            throw new TableException("第一行必须是表头。请为每列填写列名，并删除表格前的空白列或独立标题行。");
        if (names.Distinct(StringComparer.OrdinalIgnoreCase).Count() != names.Length)
            throw new TableException("表头存在重复列名。请为每列使用不同名称（不区分大小写）。");
        return names;
    }
}
