using System.Globalization;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using XCell = DocumentFormat.OpenXml.Spreadsheet.Cell;

namespace Fearless.Core;

public static class XlsxExporter
{
    public static void WriteNew(string destination, TableData data, TableData? summary = null)
    {
        WriteAtomic(destination, stream =>
        {
            using var document = SpreadsheetDocument.Create(stream, SpreadsheetDocumentType.Workbook);
            var book = document.AddWorkbookPart();
            book.Workbook = new Workbook(new BookViews(new WorkbookView()));
            var sheets = book.Workbook.AppendChild(new Sheets());
            var formats = BuildStyles(book, summary is null ? [data] : [data, summary]);
            AddSheet(book, sheets, formats, data, "处理结果", 1);
            if (summary is not null)
                AddSheet(book, sheets, formats, summary, "分组统计", 2);
            book.Workbook.Save();
        });
    }

    internal static void WriteAtomic(string destination, Action<Stream> write)
    {
        if (!string.Equals(Path.GetExtension(destination), ".xlsx", StringComparison.OrdinalIgnoreCase))
            throw new TableException("导出文件名必须以 .xlsx 结尾。");
        destination = Path.GetFullPath(destination);
        if (File.Exists(destination) || Directory.Exists(destination))
            throw new TableException("文件名已存在，请使用新文件名。");
        string temporary = Path.Combine(Path.GetDirectoryName(destination)!, $".fearless-{Guid.NewGuid():N}.tmp");
        bool created = false;
        try
        {
            using (var stream = new FileStream(temporary, FileMode.CreateNew, FileAccess.ReadWrite, FileShare.None))
            {
                created = true;
                write(stream);
                stream.Flush(flushToDisk: true);
            }
            File.Move(temporary, destination, overwrite: false);
        }
        catch (TableException) { throw; }
        catch (Exception ex) when (ex is OpenXmlPackageException or InvalidDataException or System.Xml.XmlException or FileFormatException)
        {
            throw new TableException("无法生成完整的工作簿。请检查表格和模板是否损坏，再用新文件名保存。", ex);
        }
        catch (IOException ex)
        {
            throw new TableException(File.Exists(destination) || Directory.Exists(destination)
                ? "文件名已存在，请使用新文件名。"
                : "无法保存文件。请确认文件夹可写、有足够空间，并使用有效的文件名。", ex);
        }
        catch (UnauthorizedAccessException ex)
        {
            throw new TableException("没有权限写入该文件夹，请选择其他保存位置。", ex);
        }
        finally
        {
            if (created)
            {
                try { File.Delete(temporary); }
                catch (IOException) { }
                catch (UnauthorizedAccessException) { }
            }
        }
    }

    private static Dictionary<NumberFormat, uint> BuildStyles(WorkbookPart book, TableData[] tables)
    {
        var used = tables.SelectMany(table => table.Rows)
            .SelectMany(row => row.Cells)
            .Select(cell => cell?.Format).OfType<NumberFormat>().Distinct().ToArray();
        var styleIndices = new Dictionary<NumberFormat, uint>();
        var numberFormats = new NumberingFormats();
        var cellFormats = new CellFormats(
            new CellFormat { FontId = 0, FillId = 0, BorderId = 0, NumberFormatId = 0, FormatId = 0 },
            new CellFormat { FontId = 1, FillId = 2, BorderId = 0, NumberFormatId = 0, FormatId = 0,
                ApplyFont = true, ApplyFill = true });
        uint nextCustom = 164;
        foreach (var format in used)
        {
            uint id = format.BuiltInId;
            if (format.Code is not null)
            {
                id = nextCustom++;
                numberFormats.Append(new NumberingFormat { NumberFormatId = id, FormatCode = format.Code });
            }
            styleIndices.Add(format, (uint)styleIndices.Count + 2);
            cellFormats.Append(new CellFormat
            {
                FontId = 0, FillId = 0, BorderId = 0, FormatId = 0, NumberFormatId = id, ApplyNumberFormat = true
            });
        }

        var styles = book.AddNewPart<WorkbookStylesPart>();
        styles.Stylesheet = new Stylesheet();
        if (numberFormats.HasChildren)
            styles.Stylesheet.Append(numberFormats);
        styles.Stylesheet.Append(
            new Fonts(
                new Font(new FontSize { Val = 11 }, new FontName { Val = "Microsoft YaHei" }),
                new Font(new Bold(), new FontSize { Val = 11 }, new Color { Rgb = "FFFFFFFF" },
                    new FontName { Val = "Microsoft YaHei" })),
            new Fills(
                new Fill(new PatternFill { PatternType = PatternValues.None }),
                new Fill(new PatternFill { PatternType = PatternValues.Gray125 }),
                new Fill(new PatternFill(new ForegroundColor { Rgb = "FF20201F" },
                    new BackgroundColor { Indexed = 64 }) { PatternType = PatternValues.Solid })),
            new Borders(new Border()),
            new CellStyleFormats(new CellFormat { FontId = 0, FillId = 0, BorderId = 0, NumberFormatId = 0 }),
            cellFormats,
            new CellStyles(new CellStyle { Name = "Normal", FormatId = 0, BuiltinId = 0 }));
        styles.Stylesheet.Save();
        return styleIndices;
    }

    private static void AddSheet(WorkbookPart book, Sheets sheets, Dictionary<NumberFormat, uint> styles,
        TableData table, string name, uint sheetId)
    {
        var sheet = book.AddNewPart<WorksheetPart>();
        sheets.Append(new Sheet { Id = book.GetIdOfPart(sheet), Name = name, SheetId = sheetId });
        using var writer = OpenXmlWriter.Create(sheet);
        writer.WriteStartElement(new Worksheet());
        var addresses = Enumerable.Range(1, table.Headers.Length).Select(ColumnName).ToArray();
        writer.WriteElement(new SheetViews(new SheetView(
            new Pane { VerticalSplit = 1, TopLeftCell = "A2", ActivePane = PaneValues.BottomLeft, State = PaneStateValues.Frozen },
            new Selection { Pane = PaneValues.BottomLeft, ActiveCell = "A2", SequenceOfReferences = new ListValue<StringValue> { InnerText = "A2" } })
            { WorkbookViewId = 0 }));

        var columns = new Columns();
        for (int index = 0; index < table.Headers.Length; index++)
        {
            int width = Width(table.Headers[index]) + 3;
            foreach (var row in table.Rows.Take(150))
                width = Math.Max(width, Math.Min(Width(row.Cells[index]?.Display ?? "") + 2, 44));
            uint column = (uint)index + 1;
            columns.Append(new Column { Min = column, Max = column, Width = Math.Clamp(width, 12, 46), CustomWidth = true });
        }
        writer.WriteElement(columns);
        writer.WriteStartElement(new SheetData());
        writer.WriteStartElement(new Row { RowIndex = 1, Height = 22, CustomHeight = true });
        for (int column = 0; column < table.Headers.Length; column++)
            writer.WriteElement(CreateCell(new CellValue(table.Headers[column]), addresses[column] + "1", 1));
        writer.WriteEndElement();
        for (int index = 0; index < table.Rows.Count; index++)
        {
            uint rowIndex = (uint)index + 2;
            var row = table.Rows[index];
            writer.WriteStartElement(new Row { RowIndex = rowIndex });
            for (int column = 0; column < row.Cells.Length; column++)
            {
                if (row.Cells[column] is not { } value)
                    continue;
                uint style = value.Format is null ? 0 : styles[value.Format];
                writer.WriteElement(CreateCell(value, addresses[column] + rowIndex.ToString(CultureInfo.InvariantCulture), style));
            }
            if (row.Cells.All(value => value is null))
                writer.WriteElement(CreateCell(new CellValue(""), "A" + rowIndex.ToString(CultureInfo.InvariantCulture), 0));
            writer.WriteEndElement();
        }
        writer.WriteEndElement();
        writer.WriteElement(new AutoFilter { Reference = $"A1:{addresses[^1]}{table.Rows.Count + 1}" });
        writer.WriteEndElement();
    }

    private static XCell CreateCell(CellValue value, string address, uint style)
    {
        var cell = new XCell { CellReference = address, StyleIndex = style };
        if (value.Kind == CellKind.Text)
        {
            cell.DataType = CellValues.InlineString;
            cell.InlineString = new InlineString(new Text(ExcelText.Encode(value.Raw)) { Space = SpaceProcessingModeValues.Preserve });
        }
        else
        {
            cell.DataType = value.Kind switch
            {
                CellKind.Boolean => CellValues.Boolean,
                CellKind.Date => CellValues.Date,
                _ => CellValues.Number
            };
            cell.CellValue = new DocumentFormat.OpenXml.Spreadsheet.CellValue(value.Raw);
        }
        return cell;
    }

    private static int Width(string text) => text.Take(50).Sum(character => character >= '\u2e80' ? 2 : 1);

    private static string ColumnName(int index)
    {
        string name = "";
        while (index > 0)
        {
            index--;
            name = (char)('A' + index % 26) + name;
            index /= 26;
        }
        return name;
    }
}
