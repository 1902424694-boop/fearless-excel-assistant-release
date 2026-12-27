using System.Security.Cryptography;
using System.Text;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using DocumentFormat.OpenXml.Validation;
using Fearless.Core;

if (args.Length is not (3 or 4))
{
    Console.Error.WriteLine("Usage: Fearless.Acceptance <Excel fixture directory> <CSV fixture directory> <new test output directory> [quick fixture directory]");
    return 2;
}

string excelPath = Path.Combine(args[0], "01-官網訂單.xlsx");
string csvPath = Path.Combine(args[1], "02-市集與其他訂單.csv");
string testDirectory = args[2];
Directory.CreateDirectory(testDirectory);
var inputs = new[] { excelPath, csvPath };
var hashes = inputs.Select(Hash).ToArray();
int passed = 0;

void Check(bool condition, string name)
{
    if (!condition)
        throw new InvalidOperationException(name);
}
void Pass(string text) => Console.WriteLine($"PASS {++passed:00}  {text}");
void Reject(Action operation, string message)
{
    try { operation(); }
    catch (TableException ex) when (ex.Message.Contains(message, StringComparison.Ordinal)) { return; }
    throw new InvalidOperationException($"Expected TableException containing: {message}");
}
string WriteCsv(string name, string data, Encoding? encoding = null)
{
    string path = Path.Combine(testDirectory, name + ".csv");
    File.WriteAllText(path, data, encoding ?? new UTF8Encoding(false));
    return path;
}
ImportResult Read(string path, CsvOptions? options = null) => TableImporter.Read(path, options ?? new CsvOptions());

var workbook = Read(excelPath);
var web = workbook.Sheets.Single();
Check(web.Name == "官網" && web.Data.Rows.Count == 5, "Excel visible worksheet and 5 rows");
Check(web.Data.Rows[0].Cells[0]?.Raw == "00100", "Excel leading zeros preserved");
Check(web.Data.Rows[0].Cells[2] is { Kind: CellKind.Number, Raw: "120.5" }, "Cached Excel formula value");
Check(workbook.Notices.Count == 3 && workbook.Notices.Any(note => note.Contains("隐藏工作表")) &&
      workbook.Notices.Any(note => note.Contains("公式")) && workbook.Notices.Any(note => note.Contains("空白工作表")),
      "Formula, hidden and empty sheet notices");
Pass("Excel-produced XLSX, stored formula result, numeric type, blank/hidden sheet notices");

var market = Read(csvPath).Sheets.Single();
Check(market.Data.Rows.Count == 4 && market.Data.Rows[0].Cells[2] is { Kind: CellKind.Text, Raw: "120.50" } &&
      market.Data.Rows[2].Cells[1] is null, "CSV types and nulls");
var mappings = new ColumnMapping[] {
    new(web, web.Data.Headers),
    new(market, ["訂單編號", "通路", "金額", "出貨狀態"])
};
var merged = TableProcessor.Merge(mappings);
Check(merged.Rows.Count == 9 && merged.Headers.SequenceEqual(new[] { "訂單編號", "通路", "金額", "備註", "出貨狀態" }),
    "Mapped 9 × 5 merge");
Check(merged.Rows[0].Cells[4] is null && merged.Rows[8].Cells[3] is null, "Missing columns become blank");
Pass("CSV import, explicit header mapping, different schema union and null preservation");

var result = TableProcessor.Clean(merged, new CleanOptions(
    new FilterRule(3, FilterMode.DoesNotEqual, "取消"), new BlankRule(1, BlankMode.Fill, "未分類"), [0],
    new SortRule(2, SortMode.NumberDescending)));
Check(result.Table.Rows.Count == 6 && result.Filtered == 1 && result.FilledBlanks == 1 &&
      result.Duplicates == 2 && result.RemovedBlanks == 0, "Cleanup reconciliation");
Check(result.Table.Rows.Select(row => row.Cells[0]?.Raw).SequenceEqual(new[] { "00100", "00101", "00104", "00105", "00106", "00102" }),
    "Numeric descending, zero included, blank last");
Check(result.Table.Rows[0].Cells[4] is null && merged.Rows[7].Cells[1] is null, "First occurrence and immutable input");
var removed = TableProcessor.Clean(merged, new CleanOptions(null, new BlankRule(2, BlankMode.Remove, ""), [], null));
Check(removed.RemovedBlanks == 1 && removed.Table.Rows.Count == 8, "Remove blanks only");
var multi = TableProcessor.Clean(merged, new CleanOptions(null, null, [0, 4], null));
Check(multi.Duplicates == 1, "Two-column deduplication");
var noRows = TableProcessor.Clean(merged, new CleanOptions(new FilterRule(0, FilterMode.Equals, "未命中"), null, [], null));
Check(noRows.Table.Rows.Count == 0 && noRows.Filtered == 9, "Zero-match filter");
Pass("Filter, replace/remove blanks, single and multi-key deduplication, numeric sort and clean replay");

var totals = TableProcessor.Group(result.Table, 1, 2);
var grouped = totals.Table.Rows.ToDictionary(row => row.Cells[0]!.Raw,
    row => (row.Cells[1]!.Raw, row.Cells[2]!.Raw));
Check(totals.BlankNumbers == 1 && grouped.Count == 3 && grouped["官網"] == ("2", "200.75") &&
      grouped["市集"] == ("3", "45.75") && grouped["未分類"] == ("1", "10"), "Group counts and exact sums");
var blankGroup = TableProcessor.Group(merged, 1, null);
Check(blankGroup.Table.Rows.Single(row => row.Cells[0] is null).Cells[1]?.Raw == "1", "Blank category count");
var large = Read(WriteCsv("精度", "類別,金額\n甲,9999999999999999.11\n甲,0.01")).Sheets.Single();
var precise = TableProcessor.Group(large.Data, 0, 1);
Check(precise.ExactTextTotals == 1 && precise.Table.Rows[0].Cells[2] is { Kind: CellKind.Text, Raw: "9999999999999999.12" },
    "Exact sum beyond Excel precision");
Pass("Grouped counts, blank category, optional sum and >15-digit exact total");

string outputPath = Path.Combine(testDirectory, "核心验收结果.xlsx");
XlsxExporter.WriteNew(outputPath, result.Table, totals.Table);
using (var package = SpreadsheetDocument.Open(outputPath, false))
{
    var errors = new OpenXmlValidator(FileFormatVersions.Office2013).Validate(package).ToArray();
    Check(errors.Length == 0, string.Join(Environment.NewLine, errors.Select(error => error.Description)));
    Check(package.WorkbookPart!.WorksheetParts.All(part => !part.Worksheet!.Descendants<CellFormula>().Any()),
        "Export contains no executable formula cells");
}
var readBack = Read(outputPath).Sheets;
Check(readBack.Select(sheet => sheet.Name).SequenceEqual(new[] { "处理结果", "分组统计" }) &&
      readBack[0].Data.Rows.Count == 6 && readBack[1].Data.Rows.Count == 3 &&
      readBack[0].Data.Rows[0].Cells[2]?.Format == web.Data.Rows[0].Cells[2]?.Format &&
      readBack[1].Data.Rows[0].Cells[2]?.Raw == "200.75", "Result sheets and original numeric format");
Pass("XLSX Office 2013 schema validation and read-back of both saved worksheets");

string outputHash = Hash(outputPath);
Reject(() => XlsxExporter.WriteNew(excelPath, result.Table), "文件名已存在");
Reject(() => XlsxExporter.WriteNew(outputPath, merged), "文件名已存在");
Check(Hash(outputPath) == outputHash && inputs.Select(Hash).SequenceEqual(hashes), "Original and existing destination SHA-256 unchanged");
string racePath = Path.Combine(testDirectory, "同名同時匯出.xlsx");
int successes = 0, collisions = 0;
Parallel.For(0, 2, _ =>
{
    try { XlsxExporter.WriteNew(racePath, result.Table); Interlocked.Increment(ref successes); }
    catch (TableException ex) when (ex.Message.Contains("文件名已存在")) { Interlocked.Increment(ref collisions); }
});
Check(successes == 1 && collisions == 1 && !Directory.EnumerateFiles(testDirectory, ".fearless-*.tmp").Any(),
    "Concurrent no-overwrite and temporary cleanup");
Pass("Source and existing output hashes unchanged, one winner on a concurrent save");

Reject(() => Read(Path.Combine(args[1], "03-錯誤欄數.csv")), "第 2 行有 4 列");
Reject(() => Read(Path.Combine(args[1], "04-格式錯誤.xlsx")), "无法识别 XLSX");
Reject(() => Read(Path.Combine(args[1], "old.xls")), "不支持");
Reject(() => Read(WriteCsv("引号错误", "欄A,欄B\n1,\"未結束")), "结束引号");
Reject(() => Read(WriteCsv("重复列名", "編號,編號\nA,B")), "重复列名");
Reject(() => Read(WriteCsv("缺少列名", "編號,\nA,B")), "请为每列填写列名");
Reject(() => TableProcessor.Merge([new ColumnMapping(web, ["同名", "同名", "金額", "備註"])]), "有多列映射到同一名称");
var mixed = Read(WriteCsv("混合數值", "類別,金額\n甲,\"NT$1,000\"")).Sheets.Single().Data;
Reject(() => TableProcessor.Group(mixed, 0, 1), "第 2 行");
Reject(() => TableProcessor.Clean(mixed, new CleanOptions(null, null, [], new SortRule(1, SortMode.NumberAscending))), "第 2 行");
Pass("Unknown extension, renamed corrupt workbook, malformed CSV, ambiguous mapping and invalid numeric action rejected");

Encoding big5 = CodePagesEncodingProvider.Instance.GetEncoding(950)!;
string encoded = WriteCsv("Big5", "訂單;金額\r\n零一;0", big5);
Reject(() => Read(encoded, new CsvOptions(';')), "无法识别 CSV 编码");
Check(Read(encoded, new CsvOptions(';', CsvEncoding.Big5)).Sheets[0].Data.Rows[0].Cells[0]?.Raw == "零一", "Big5 CSV");
string multiline = "含逗號,引號\"與\r\n換行";
string escaped = "\"含逗號,引號\"\"與\r\n換行\"";
string escapedPath = WriteCsv("引號與換行", $"編號,文字\r\n001,{escaped}\r\n\r\n002,=1+1\r\n003,_x0041_\r\n\r\n",
    new UnicodeEncoding(false, true, true));
var csv = Read(escapedPath).Sheets.Single().Data;
Check(csv.Rows.Count == 5 && csv.Rows[0].Cells[1]?.Raw == multiline, "Quoted line breaks, blank lines and UTF-16 BOM");
string literalPath = Path.Combine(testDirectory, "文字保真.xlsx");
XlsxExporter.WriteNew(literalPath, csv);
var literal = Read(literalPath).Sheets.Single().Data;
Check(literal.Rows.Count == 5 && literal.Rows[0].Cells[1]?.Raw == multiline &&
      literal.Rows[2].Cells[1] is { Raw: "=1+1", Kind: CellKind.Text } &&
      literal.Rows[3].Cells[1]?.Raw == "_x0041_", "Line breaks, blank rows, formula-like text and literal escapes");
Pass("Big5, UTF-16 BOM, quoted commas and multiline, blank rows and literal spreadsheet text round-trip");

string AlterWorkbook(string name, Action<Workbook, Worksheet> alter)
{
    string copy = Path.Combine(testDirectory, name + ".xlsx");
    File.Copy(excelPath, copy, overwrite: false);
    using var package = SpreadsheetDocument.Open(copy, true);
    var book = package.WorkbookPart!;
    var sheet = book.Workbook!.Sheets!.Elements<Sheet>().Single(item => item.Name!.Value == "官網");
    var worksheet = ((WorksheetPart)book.GetPartById(sheet.Id!.Value!)).Worksheet!;
    alter(book.Workbook, worksheet);
    return copy;
}
Cell FormulaCell(Worksheet sheet) => sheet.Descendants<Cell>().Single(cell => cell.CellReference!.Value == "C2");
var missingCache = AlterWorkbook("缺少公式快取", (_, sheet) => FormulaCell(sheet).CellValue = null);
Reject(() => Read(missingCache), "公式没有已保存的结果");
var errorCell = AlterWorkbook("公式錯誤值", (_, sheet) =>
{
    var cell = FormulaCell(sheet);
    cell.DataType = CellValues.Error;
    cell.CellValue = new DocumentFormat.OpenXml.Spreadsheet.CellValue("#VALUE!");
});
Reject(() => Read(errorCell), "错误值");
var mergedCells = AlterWorkbook("合併儲存格", (_, sheet) => sheet.AddChild(new MergeCells(new MergeCell { Reference = "D2:D3" })));
Reject(() => Read(mergedCells), "合并单元格");
var dates1904 = AlterWorkbook("1904日期系統", (book, _) =>
{
    book.WorkbookProperties ??= new WorkbookProperties();
    book.WorkbookProperties.Date1904 = true;
});
Reject(() => Read(dates1904), "1904 日期系统");
Check(inputs.Select(Hash).SequenceEqual(hashes), "Fixture variations must remain copies");
Pass("Explicit XLSX rejections for missing formula cache, error value, merged cells and 1904 dates");

int baseline = passed;
if (args.Length == 4)
    QuickAcceptance.Run(args[3], testDirectory, Check, Reject, Pass);
Console.WriteLine($"{passed} acceptance groups passed ({baseline} baseline, {passed - baseline} quick-mode and template).");
return 0;

static string Hash(string path)
{
    using var file = File.OpenRead(path);
    return Convert.ToHexString(SHA256.HashData(file));
}
