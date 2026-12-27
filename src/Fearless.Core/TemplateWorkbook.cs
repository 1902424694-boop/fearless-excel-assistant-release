using System.Globalization;
using System.Security.Cryptography;
using System.Text.RegularExpressions;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using XCell = DocumentFormat.OpenXml.Spreadsheet.Cell;

namespace Fearless.Core;

public sealed record TemplateFile(string Path, string Fingerprint, IReadOnlyList<string> Sheets);
public sealed record TemplateRegion(string Path, string Fingerprint, string Sheet, string Range, string[] Headers, int Capacity);
public sealed record TemplateColumn(string Target, string Source, bool WriteNumber);
public sealed record TemplateRule(string Path, string Fingerprint, string Sheet, string Range, TemplateColumn[] Columns);
public sealed record TemplatePlan(TemplateRegion Region, TableData Data);

public static partial class TemplateWorkbook
{
    public static TemplateFile Open(string path) => Read(path, (book, fingerprint) =>
        new TemplateFile(Path.GetFullPath(path), fingerprint, VisibleSheets(book).Select(sheet => sheet.Name!.Value!).ToArray()));

    public static TemplateRegion Inspect(TemplateFile file, string sheet, string range) =>
        Inspect(file.Path, file.Fingerprint, sheet, range);

    public static TableData Preview(TemplateFile file, string sheet, string start) =>
        Read(file.Path, (book, fingerprint) =>
        {
            CheckFingerprint(fingerprint, file.Fingerprint);
            var (firstRow, firstColumn) = AddressRange.Point(start.Trim().ToUpperInvariant());
            int rowCount = Math.Min(80, 1_048_577 - firstRow);
            int columnCount = Math.Min(20, 16_385 - firstColumn);
            var values = Enumerable.Range(firstRow, rowCount)
                .Select(row => new DataRow(new CellValue?[columnCount], sheet, row)).ToArray();
            string[] columns = Enumerable.Range(firstColumn, columnCount)
                .Select(column => AddressRange.Address(1, column)[..^1]).ToArray();
            var getValue = XlsxImporter.CreateCellReader(book);
            var cells = GetSheet(book, sheet).Worksheet?.GetFirstChild<SheetData>()?.Elements<Row>() ?? [];
            foreach (var row in cells)
            {
                long index = (row.RowIndex?.Value ?? 0) - (long)firstRow;
                if (index < 0 || index >= rowCount)
                    continue;
                foreach (var cell in row.Elements<XCell>())
                {
                    var (_, column) = AddressRange.Point(cell.CellReference?.Value ?? "");
                    if (column < firstColumn || column >= firstColumn + columnCount)
                        continue;
                    CellValue? value;
                    try { value = getValue(cell); }
                    catch (TableException)
                    {
                        value = new CellValue(cell.CellFormula is not null ? "公式" : cell.CellValue?.Text ?? "");
                    }
                    values[index].Cells[column - firstColumn] = value;
                }
            }
            return new TableData(columns, values);
        });

    private static TemplateRegion Inspect(string path, string expectedHash, string name, string address) =>
        Read(path, (book, fingerprint) =>
        {
            CheckFingerprint(fingerprint, expectedHash);
            var range = AddressRange.Parse(address);
            var part = GetSheet(book, name);
            var cells = InspectCells(part, range);
            var headers = Enumerable.Range(range.Left, range.Width)
                .Select(column =>
                {
                    if (!cells.TryGetValue((range.Top, column), out var cell) || cell.CellFormula is not null)
                        return null;
                    return new CellValue(ReadLabel(book, cell));
                });
            try
            {
                return new TemplateRegion(path, fingerprint, name, range.ToString(),
                    TableLimits.Headers(headers), range.Bottom - range.Top);
            }
            catch (TableException ex)
            {
                throw new TableException("模板范围的第一行需要每列都有不同的文字列名，且列名不能是公式。", ex);
            }
        });

    public static TemplatePlan Prepare(TemplateRule rule, TableData data)
    {
        var region = Inspect(rule.Path, rule.Fingerprint, rule.Sheet, rule.Range);
        if (!rule.Columns.Select(column => column.Target).SequenceEqual(region.Headers, StringComparer.Ordinal))
            throw new TableException("保存的规则与模板列名不一致，请重新确认对应关系。");
        if (data.Rows.Count > region.Capacity)
            throw new TableException($"模板只有 {region.Capacity:N0} 行空白可填写，本次有 {data.Rows.Count:N0} 条记录。请先扩大模板范围或分批处理。");

        var indices = rule.Columns.Select(column =>
        {
            int index = Array.FindIndex(data.Headers, header => string.Equals(header, column.Source, StringComparison.OrdinalIgnoreCase));
            return index >= 0 ? index : throw new TableException($"找不到用于填写“{column.Target}”的数据列“{column.Source}”。");
        }).ToArray();
        var rows = new List<DataRow>(data.Rows.Count);
        foreach (var row in data.Rows)
        {
            var cells = new CellValue?[indices.Length];
            for (int position = 0; position < indices.Length; position++)
            {
                int column = indices[position];
                var value = row.Cells[column];
                if (rule.Columns[position].WriteNumber && !TableProcessor.IsBlank(value))
                {
                    value = NumberRules.ToTotal(NumberRules.Read(row, column, data.Headers[column]));
                    if (value.Kind != CellKind.Number)
                        throw new TableException($"{row.Location}的“{data.Headers[column]}”超过 Excel 的 15 位有效数字。请取消按数字填入，以保留原值。");
                }
                cells[position] = value;
            }
            rows.Add(row with { Cells = cells });
        }
        return new TemplatePlan(region, new TableData(region.Headers, rows));
    }

    public static TableData PreviewResult(TemplatePlan plan, int limit) =>
        Read(plan.Region.Path, (book, fingerprint) =>
        {
            CheckFingerprint(fingerprint, plan.Region.Fingerprint);
            var range = AddressRange.Parse(plan.Region.Range);
            var worksheet = GetSheet(book, plan.Region.Sheet).Worksheet!;
            var rows = plan.Data.Rows.Take(limit).Select(row => row with { Cells = (CellValue?[])row.Cells.Clone() }).ToArray();
            var readFormat = XlsxImporter.CreateFormatReader(book);
            var columnDefinitions = worksheet.GetFirstChild<Columns>()?.Elements<Column>().ToArray() ?? [];
            uint[] columnStyles = Enumerable.Range(range.Left, range.Width)
                .Select(index => columnDefinitions.FirstOrDefault(column => column.Min?.Value <= index && column.Max?.Value >= index)?.Style?.Value ?? 0).ToArray();
            var sheetRows = (worksheet.GetFirstChild<SheetData>()?.Elements<Row>() ?? [])
                .Where(row => row.RowIndex?.Value > range.Top && row.RowIndex.Value <= range.Top + rows.Length)
                .ToDictionary(row => (int)row.RowIndex!.Value);
            for (int index = 0; index < rows.Length; index++)
            {
                sheetRows.TryGetValue(range.Top + index + 1, out var sheetRow);
                var cellStyles = sheetRow?.Elements<XCell>().ToDictionary(cell => AddressRange.Point(cell.CellReference!.Value!).Column) ?? [];
                for (int position = 0; position < range.Width; position++)
                {
                    if (rows[index].Cells[position] is not { Kind: CellKind.Number or CellKind.Date } value)
                        continue;
                    cellStyles.TryGetValue(range.Left + position, out var cell);
                    uint style = cell?.StyleIndex?.Value ?? sheetRow?.StyleIndex?.Value ?? columnStyles[position];
                    rows[index].Cells[position] = value with { Format = readFormat(style) };
                }
            }
            return new TableData(plan.Data.Headers, rows);
        });

    public static void WriteNew(string destination, TemplatePlan plan)
    {
        if (string.Equals(Path.GetFullPath(destination), Path.GetFullPath(plan.Region.Path), StringComparison.OrdinalIgnoreCase))
            throw new TableException("文件名已存在，请使用新文件名。原模板必须保留。");
        using var source = OpenSource(plan.Region.Path);
        CheckFingerprint(Fingerprint(source), plan.Region.Fingerprint);
        source.Position = 0;
        var range = AddressRange.Parse(plan.Region.Range);
        XlsxExporter.WriteAtomic(destination, stream =>
        {
            source.CopyTo(stream);
            stream.Position = 0;
            using var copy = SpreadsheetDocument.Open(stream, true, new OpenSettings { AutoSave = false });
            var book = copy.WorkbookPart!;
            var part = GetSheet(book, plan.Region.Sheet);
            InspectCells(part, range);
            Fill(part, plan.Data, range);
            part.Worksheet!.Save();
            var root = book.Workbook!;
            root.CalculationProperties ??= new CalculationProperties();
            root.CalculationProperties.FullCalculationOnLoad = true;
            root.Save();
        });
    }

    private static void Fill(WorksheetPart part, TableData data, AddressRange range)
    {
        if (data.Headers.Length != range.Width || data.Rows.Count > range.Bottom - range.Top ||
            data.Rows.Any(row => row.Cells.Length != range.Width))
            throw new TableException("数据超出确认的模板范围，请重新预览。");
        var sheetData = part.Worksheet!.GetFirstChild<SheetData>()!;
        int minWrittenColumn = int.MaxValue, maxWrittenColumn = 0, maxWrittenRow = 0;
        var rows = sheetData.Elements<Row>().ToDictionary(row => (int)row.RowIndex!.Value);
        using var following = rows.Values.OrderBy(row => row.RowIndex!.Value).GetEnumerator();
        bool hasFollowing = following.MoveNext();
        for (int index = 0; index < data.Rows.Count; index++)
        {
            int rowNumber = range.Top + index + 1;
            var input = data.Rows[index];
            if (input.Cells.All(value => value is null))
                continue;
            if (!rows.TryGetValue(rowNumber, out var row))
            {
                while (hasFollowing && following.Current.RowIndex!.Value < rowNumber)
                    hasFollowing = following.MoveNext();
                row = new Row { RowIndex = (uint)rowNumber };
                if (hasFollowing)
                    sheetData.InsertBefore(row, following.Current);
                else
                    sheetData.Append(row);
            }
            var ordered = row.Elements<XCell>()
                .Select(cell => (Cell: cell, Column: AddressRange.Point(cell.CellReference!.Value!).Column)).ToArray();
            int next = 0;
            for (int offset = 0; offset < input.Cells.Length; offset++)
            {
                if (input.Cells[offset] is not { } value)
                    continue;
                int column = range.Left + offset;
                minWrittenColumn = Math.Min(minWrittenColumn, column);
                maxWrittenColumn = Math.Max(maxWrittenColumn, column);
                maxWrittenRow = rowNumber;
                while (next < ordered.Length && ordered[next].Column < column)
                    next++;
                XCell cell;
                if (next < ordered.Length && ordered[next].Column == column)
                    cell = ordered[next++].Cell;
                else
                {
                    cell = new XCell { CellReference = AddressRange.Address(rowNumber, column) };
                    if (next < ordered.Length)
                        row.InsertBefore(cell, ordered[next].Cell);
                    else
                        row.InsertBefore(cell, row.GetFirstChild<ExtensionList>());
                }

                if (value.Kind == CellKind.Text)
                {
                    cell.CellValue = null;
                    cell.DataType = CellValues.InlineString;
                    cell.InlineString = new InlineString(new Text(ExcelText.Encode(value.Raw)) { Space = SpaceProcessingModeValues.Preserve });
                }
                else
                {
                    cell.InlineString = null;
                    cell.DataType = value.Kind switch
                    {
                        CellKind.Boolean => CellValues.Boolean,
                        CellKind.Date => CellValues.Date,
                        _ => CellValues.Number
                    };
                    cell.CellValue = new DocumentFormat.OpenXml.Spreadsheet.CellValue(value.Raw);
                }
            }
        }
        if (maxWrittenRow > 0 && part.Worksheet.GetFirstChild<SheetDimension>() is { } dimension)
        {
            var previous = AddressRange.Parse(dimension.Reference!.Value!, dataArea: false);
            dimension.Reference = new AddressRange(Math.Min(previous.Top, range.Top), Math.Min(previous.Left, minWrittenColumn),
                Math.Max(previous.Bottom, maxWrittenRow), Math.Max(previous.Right, maxWrittenColumn)).ToString();
        }
    }

    private static Dictionary<(int Row, int Column), XCell> InspectCells(WorksheetPart part, AddressRange target)
    {
        var worksheet = part.Worksheet ?? throw new TableException("找不到模板工作表。");
        if (worksheet.GetFirstChild<SheetProtection>() is not null)
            throw new TableException("模板工作表受保护。请在 Excel 中解除保护后另存为新模板。");
        foreach (var merge in worksheet.Descendants<MergeCell>())
            if (target.Intersects(AddressRange.Parse(merge.Reference!.Value!, dataArea: false)))
                throw new TableException($"填写范围包含合并单元格 {merge.Reference}，请避开该区域。");
        // 空白单元格也可能带有链接。写入后新内容会错误地指向旧地址。
        var body = target with { Top = target.Top + 1 };
        foreach (var link in worksheet.Descendants<Hyperlink>())
            if (body.Intersects(AddressRange.Parse(link.Reference?.Value ?? "", dataArea: false)))
                throw new TableException($"填写范围的 {link.Reference} 有超链接，请避开该区域或另选空白区域。");
        foreach (var table in part.TableDefinitionParts)
            if (target.Intersects(AddressRange.Parse(table.Table!.Reference!.Value!, dataArea: false)))
                throw new TableException($"填写范围与 Excel 表对象 {table.Table.Reference} 重叠，请选用普通单元格区域。");
        if (part.PivotTableParts.Any())
            throw new TableException("此工作表包含数据透视表，当前只支持普通表格区域。");

        var found = new Dictionary<(int Row, int Column), XCell>();
        var data = worksheet.GetFirstChild<SheetData>() ?? throw new TableException("模板工作表没有表格区域。");
        int previousRow = 0;
        foreach (var row in data.Elements<Row>())
        {
            int rowIndex = (int)(row.RowIndex?.Value ?? 0);
            int previousColumn = 0;
            if (rowIndex <= previousRow)
                throw new TableException("模板行号缺失、重复或顺序异常。");
            previousRow = rowIndex;
            foreach (var cell in row.Elements<XCell>())
            {
                var point = AddressRange.Point(cell.CellReference?.Value ?? "");
                if (point.Row != rowIndex || point.Column <= previousColumn)
                    throw new TableException("模板单元格的位置有误。");
                previousColumn = point.Column;
                if (cell.GetAttributes().Any(attribute => attribute.LocalName is "cm" or "vm"))
                    throw new TableException("模板工作表含动态数组或高级单元格类型，当前只支持普通区域。");
                if (cell.CellFormula is { } complex && complex.FormulaType?.Value is var kind &&
                    (kind == CellFormulaValues.Array || kind == CellFormulaValues.DataTable) &&
                    string.IsNullOrEmpty(complex.Reference?.Value))
                    throw new TableException("模板含有无法确认范围的数组或数据表公式。请选择普通表格模板。");
                if (cell.CellFormula is { } formula && formula.Reference?.Value is { } reference &&
                    target.Intersects(AddressRange.Parse(reference, dataArea: false)))
                    throw new TableException($"填写范围与公式结果区域 {reference} 重叠。请选择其他区域。");
                if (!target.Contains(point.Row, point.Column))
                    continue;
                if (point.Row > target.Top)
                {
                    if (cell.CellFormula is not null)
                        throw new TableException($"填写范围的 {cell.CellReference} 有公式。请缩小范围或把公式放到范围之外。");
                    if (cell.CellValue?.Text is { Length: > 0 } || cell.InlineString?.InnerText is { Length: > 0 })
                        throw new TableException($"填写范围的 {cell.CellReference} 已有内容。请选择列名下方为空的区域。");
                }
                else
                    found.Add(point, cell);
            }
        }
        return found;
    }

    private static string ReadLabel(WorkbookPart book, XCell cell)
    {
        if (cell.DataType?.Value == CellValues.SharedString &&
            int.TryParse(cell.CellValue?.Text, NumberStyles.None, CultureInfo.InvariantCulture, out int index))
            return ExcelText.Decode(book.SharedStringTablePart?.SharedStringTable?.Elements<SharedStringItem>()
                .ElementAtOrDefault(index)?.InnerText ?? "");
        if (cell.DataType?.Value == CellValues.InlineString)
            return ExcelText.Decode(cell.InlineString?.InnerText ?? "");
        return cell.DataType?.Value == CellValues.String ? ExcelText.Decode(cell.CellValue?.Text ?? "") : "";
    }

    private static Sheet[] VisibleSheets(WorkbookPart book)
    {
        var sheets = book.Workbook?.Sheets?.Elements<Sheet>()
            .Where(sheet => (sheet.State?.Value is null || sheet.State.Value == SheetStateValues.Visible)
                && sheet.Id?.Value is string id && book.GetPartById(id) is WorksheetPart).ToArray() ?? [];
        if (sheets.Length == 0)
            throw new TableException("模板没有可选择的工作表。");
        return sheets;
    }

    private static WorksheetPart GetSheet(WorkbookPart book, string name)
    {
        var sheet = VisibleSheets(book).FirstOrDefault(item => item.Name?.Value == name)
            ?? throw new TableException($"模板中没有可填写的工作表“{name}”。");
        return (WorksheetPart)book.GetPartById(sheet.Id!.Value!);
    }

    private static T Read<T>(string path, Func<WorkbookPart, string, T> action)
    {
        try
        {
            using var stream = OpenSource(path);
            TableImporter.InspectWorkbookSize(stream);
            string fingerprint = Fingerprint(stream);
            stream.Position = 0;
            using var document = SpreadsheetDocument.Open(stream, false);
            var book = document.WorkbookPart;
            if (document.DocumentType != SpreadsheetDocumentType.Workbook || book?.Workbook is null ||
                book.VbaProjectPart is not null || book.ExternalWorkbookParts.Any() ||
                book.Workbook.WorkbookProperties?.Date1904?.Value == true)
                throw new TableException("仅支持普通 XLSX 模板。含宏、外部工作簿链接或 1904 日期系统的文件无法使用。");
            return action(book, fingerprint);
        }
        catch (TableException) { throw; }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or InvalidDataException
            or OpenXmlPackageException or ArgumentException or InvalidOperationException or System.Xml.XmlException
            or KeyNotFoundException or FormatException or OverflowException)
        {
            throw new TableException("无法读取模板。请确认文件可访问，并用 Excel 另存为普通 XLSX 后重试。", ex);
        }
    }

    private static FileStream OpenSource(string path)
    {
        if (!string.Equals(Path.GetExtension(path), ".xlsx", StringComparison.OrdinalIgnoreCase))
            throw new TableException("请选择扩展名为 .xlsx 的 Excel 模板。");
        try
        {
            var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read);
            if (stream.Length <= TableLimits.MaxFileBytes)
                return stream;
            stream.Dispose();
            throw new TableException("模板文件超过 50 MiB，请缩小模板后重试。");
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
        {
            throw new TableException("无法读取原模板。请确认文件仍在原位置且没有被锁定。", ex);
        }
    }

    private static string Fingerprint(Stream stream) => Convert.ToHexString(SHA256.HashData(stream));

    private static void CheckFingerprint(string actual, string expected)
    {
        if (!string.Equals(actual, expected, StringComparison.Ordinal))
            throw new TableException("模板文件已更改。请选择当前文件并重新确认填写范围和列的对应关系。");
    }

    [GeneratedRegex(@"^\$?([A-Z]{1,3})\$?([1-9][0-9]{0,6})$", RegexOptions.CultureInvariant)]
    private static partial Regex CellAddress();

    private readonly record struct AddressRange(int Top, int Left, int Bottom, int Right)
    {
        public int Width => Right - Left + 1;
        public bool Contains(int row, int column) => row >= Top && row <= Bottom && column >= Left && column <= Right;
        public bool Intersects(AddressRange other) => Left <= other.Right && Right >= other.Left && Top <= other.Bottom && Bottom >= other.Top;
        public override string ToString() => $"{Address(Top, Left)}:{Address(Bottom, Right)}";

        public static AddressRange Parse(string value, bool dataArea = true)
        {
            string[] points = value.Trim().ToUpperInvariant().Split(':');
            if (points.Length is < 1 or > 2)
                throw new TableException("请填写单个连续区域，例如 B4:D23。");
            var (top, left) = Point(points[0]);
            var (bottom, right) = Point(points[^1]);
            if (bottom < top || right < left || dataArea && bottom == top)
                throw new TableException("范围应从左上角写到右下角，并包含表头和至少一行空白，例如 B4:D23。");
            var range = new AddressRange(top, left, bottom, right);
            if (dataArea)
                TableLimits.CheckSize(range.Width, bottom - top);
            return range;
        }

        public static (int Row, int Column) Point(string value)
        {
            var match = CellAddress().Match(value);
            if (!match.Success)
                throw new TableException($"无法识别单元格地址“{value}”。请使用类似 B4 的地址。");
            int column = 0;
            foreach (char digit in match.Groups[1].Value)
                column = column * 26 + digit - 'A' + 1;
            int row = int.Parse(match.Groups[2].Value, CultureInfo.InvariantCulture);
            if (column > 16_384 || row > 1_048_576)
                throw new TableException("单元格地址超出 Excel 的范围。");
            return (row, column);
        }

        public static string Address(int row, int column)
        {
            string name = "";
            while (column > 0)
            {
                column--;
                name = (char)('A' + column % 26) + name;
                column /= 26;
            }
            return name + row.ToString(CultureInfo.InvariantCulture);
        }
    }
}
