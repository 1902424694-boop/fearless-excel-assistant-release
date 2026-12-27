using System.Globalization;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using XCell = DocumentFormat.OpenXml.Spreadsheet.Cell;

namespace Fearless.Core;

internal static class XlsxImporter
{
    public static ImportResult Read(string path, Stream stream)
    {
        using var workbook = SpreadsheetDocument.Open(stream, false);
        if (workbook.DocumentType != SpreadsheetDocumentType.Workbook)
            throw new TableException("请将文件另存为标准 Excel 工作簿（.xlsx）后导入。");
        var part = workbook.WorkbookPart ?? throw new TableException("XLSX 缺少工作簿内容。");
        var root = part.Workbook ?? throw new TableException("XLSX 缺少工作簿内容。");
        if (root.WorkbookProperties?.Date1904?.Value == true)
            throw new TableException("当前版本不支持使用 1904 日期系统的工作簿。");

        var readCell = CreateCellReader(part);
        var sources = new List<SourceSheet>();
        var notices = new List<string>();

        foreach (var sheet in root.Sheets?.Elements<Sheet>() ?? [])
        {
            string name = sheet.Name?.Value ?? "未命名";
            if (sheet.State?.Value is SheetStateValues hidden && hidden != SheetStateValues.Visible)
            {
                notices.Add($"已跳过隐藏工作表“{name}”。如需导入，请先在 Excel 中取消隐藏。");
                continue;
            }
            var sheetPart = part.GetPartById(sheet.Id?.Value ?? throw new FormatException());
            if (sheetPart is not WorksheetPart worksheet)
            {
                notices.Add($"已跳过“{name}”，该工作表没有可导入的表格数据。");
                continue;
            }

            try
            {
                var table = ReadSheet(worksheet, Path.GetFullPath(path), $"{Path.GetFileName(path)} · {name}",
                    readCell, out int formulas);
                if (table is null)
                {
                    notices.Add($"已跳过空白工作表“{name}”。");
                    continue;
                }
                sources.Add(new SourceSheet(path, name, table));
                int rows = sources.Sum(source => source.Data.Rows.Count);
                long cells = sources.Sum(source => (long)source.Data.Headers.Length * source.Data.Rows.Count);
                if (rows > TableLimits.MaxRows || cells > TableLimits.MaxCells)
                    throw new TableException("工作簿超过 10 万条记录或 100 万个单元格，请分批导入。");
                if (formulas > 0)
                    notices.Add($"工作表“{name}”有 {formulas:N0} 个公式单元格，已读取原文件上次保存的公式结果。");
            }
            catch (TableException ex)
            {
                throw new TableException($"工作表“{name}”：{ex.Message}", ex);
            }
        }

        if (sources.Count == 0)
            throw new TableException("没有可导入的可见工作表。" + string.Join(" ", notices));
        return new ImportResult(sources, notices);
    }

    private static TableData? ReadSheet(WorksheetPart sheet, string path, string origin,
        Func<XCell, CellValue?> readCell, out int formulas)
    {
        formulas = 0;
        var worksheet = sheet.Worksheet ?? throw new TableException("缺少工作表内容。");
        if (worksheet.Elements<MergeCells>().Any(merges => merges.Elements<MergeCell>().Any()))
            throw new TableException("发现合并单元格。请取消合并，检查各行数据后重新导入。");
        string[]? headers = null;
        var rows = new List<DataRow>();
        uint previousRow = 0;
        foreach (var row in worksheet.GetFirstChild<SheetData>()?.Elements<Row>() ?? [])
        {
            uint line = row.RowIndex?.Value ?? previousRow + 1;
            if (line <= previousRow || line > 1_048_576)
                throw new TableException("XLSX 的行号无效或重复。");
            previousRow = line;
            var populated = new Dictionary<int, CellValue>();
            int previousColumn = -1;
            foreach (var cell in row.Elements<XCell>())
            {
                string address = cell.CellReference?.Value ?? $"第 {line:N0} 行第 {previousColumn + 2:N0} 列";
                int column = cell.CellReference?.Value is string reference
                    ? ColumnIndex(reference, line) : previousColumn + 1;
                if (column <= previousColumn)
                    throw new TableException($"单元格 {address} 的位置重复或顺序有误。");
                previousColumn = column;
                try
                {
                    var value = readCell(cell);
                    if (value is null)
                        continue;
                    TableLimits.CheckSize(column + 1, 0);
                    if (cell.CellFormula is not null)
                        formulas++;
                    populated.Add(column, value);
                }
                catch (TableException ex)
                {
                    throw new TableException($"单元格 {address}：{ex.Message}", ex);
                }
            }

            if (populated.Count == 0)
                continue;
            int width = populated.Keys.Max() + 1;
            if (headers is null)
            {
                if (line != 1)
                    throw new TableException("第一行必须是表头，请删除表格上方的空行。");
                var headerCells = new CellValue?[width];
                foreach (var (column, value) in populated)
                    headerCells[column] = value;
                headers = TableLimits.Headers(headerCells);
                continue;
            }
            if (width > headers.Length)
                throw new TableException($"第 {line:N0} 行在表头范围之外有数据。请补齐列名。");
            TableLimits.CheckSize(headers.Length, (int)line - 1);
            while (rows.Count < line - 2)
                rows.Add(new DataRow(new CellValue?[headers.Length], origin, rows.Count + 2) { SourcePath = path });
            var values = new CellValue?[headers.Length];
            foreach (var (column, value) in populated)
                values[column] = value;
            rows.Add(new DataRow(values, origin, (int)line) { SourcePath = path });
        }
        return headers is null ? null : new TableData(headers, rows);
    }

    private static int ColumnIndex(string address, uint row)
    {
        int length = 0;
        int column = 0;
        while (length < address.Length && address[length] is >= 'A' and <= 'Z')
        {
            column = column * 26 + address[length++] - 'A' + 1;
            if (column > 16_384)
                throw new FormatException();
        }
        if (column == 0 || !uint.TryParse(address.AsSpan(length), NumberStyles.None,
            CultureInfo.InvariantCulture, out uint referenceRow) || row != referenceRow)
            throw new TableException($"无法识别单元格位置“{address}”。");
        return column - 1;
    }

    internal static Func<XCell, CellValue?> CreateCellReader(WorkbookPart part)
    {
        var shared = part.SharedStringTablePart?.SharedStringTable?.Elements<SharedStringItem>()
            .Select(ReadText).ToArray() ?? [];
        var readFormat = CreateFormatReader(part);
        return cell => ReadCell(cell, shared, readFormat);
    }

    internal static Func<uint, NumberFormat?> CreateFormatReader(WorkbookPart part)
    {
        var stylesheet = part.WorkbookStylesPart?.Stylesheet;
        var cellFormats = stylesheet?.CellFormats?.Elements<CellFormat>().ToArray() ?? [];
        var customFormats = stylesheet?.NumberingFormats?.Elements<NumberingFormat>()
            .ToDictionary(format => format.NumberFormatId!.Value, format => format.FormatCode!.Value!) ?? [];
        return style => ReadFormat(style, cellFormats, customFormats);
    }

    private static CellValue? ReadCell(XCell cell, string[] shared, Func<uint, NumberFormat?> readFormat)
    {
        if (cell.GetAttributes().Any(attribute => attribute.LocalName is "cm" or "vm" && attribute.NamespaceUri.Length == 0))
            throw new TableException("单元格包含 Excel 高级数据类型。请检查内容并转换为普通值。");

        var type = cell.DataType?.Value ?? CellValues.Number;
        string? raw = cell.CellValue?.Text;
        if (type == CellValues.InlineString && cell.InlineString is not null)
            raw = ReadText(cell.InlineString);
        if (raw is null || (raw.Length == 0 && type == CellValues.Number) ||
            (cell.CellFormula is not null && raw.Length == 0 && type != CellValues.String))
        {
            if (cell.CellFormula is not null)
                throw new TableException("公式没有已保存的结果。请在 Excel 中重新计算并保存。");
            if (type == CellValues.Number)
                return null;
            throw new TableException("单元格缺少与其数据类型对应的值。");
        }

        CellValue result;
        if (type == CellValues.SharedString)
        {
            if (!int.TryParse(raw, NumberStyles.None, CultureInfo.InvariantCulture, out int index) || index < 0 || index >= shared.Length)
                throw new TableException("文本索引无效。");
            result = new CellValue(shared[index]);
        }
        else if (type == CellValues.InlineString || type == CellValues.String)
            result = new CellValue(type == CellValues.String ? ExcelText.Decode(raw) : raw);
        else if (type == CellValues.Boolean && raw is "1" or "0")
            result = new CellValue(raw, CellKind.Boolean);
        else if (type == CellValues.Date && DateTime.TryParse(raw, CultureInfo.InvariantCulture,
                     DateTimeStyles.RoundtripKind, out _))
            result = new CellValue(raw, CellKind.Date, readFormat(cell.StyleIndex?.Value ?? 0));
        else if (type == CellValues.Number && double.TryParse(raw, NumberStyles.Float,
                     CultureInfo.InvariantCulture, out double number) && double.IsFinite(number))
            result = new CellValue(raw, CellKind.Number, readFormat(cell.StyleIndex?.Value ?? 0));
        else if (type == CellValues.Error)
            throw new TableException($"含有 Excel 错误值“{raw}”，请先在原文件中修正。");
        else
            throw new TableException("无法识别单元格的数据类型或数值。");
        TableLimits.CheckText(result.Raw);
        return result;
    }

    private static NumberFormat? ReadFormat(uint style, CellFormat[] formats, IReadOnlyDictionary<uint, string> custom)
    {
        if (style == 0 && formats.Length == 0)
            return null;
        if (style >= formats.Length)
            throw new TableException("单元格的格式索引无效。");
        uint id = formats[style].NumberFormatId?.Value ?? 0;
        if (custom.TryGetValue(id, out string? code))
            return new NumberFormat(0, code);
        if (id >= 164)
            throw new TableException("单元格缺少自定义数字格式。");
        return id == 0 ? null : new NumberFormat(id);
    }

    private static string ReadText(OpenXmlCompositeElement text) =>
        ExcelText.Decode(string.Concat(text.ChildElements.Select(element => element switch
        {
            Text plain => plain.Text,
            Run run => run.GetFirstChild<Text>()?.Text,
            _ => null
        })));
}
