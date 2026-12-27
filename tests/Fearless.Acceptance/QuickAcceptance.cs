using System.IO.Compression;
using System.Security.Cryptography;
using System.Text;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using Fearless.Core;

internal static class QuickAcceptance
{
    public static void Run(string fixtures, string directory, Action<bool, string> check,
        Action<Action, string> reject, Action<string> pass)
    {
        string Fixture(string name) => Path.Combine(fixtures, name);
        string order = Fixture("01-官网订单.csv");
        string more = Fixture("02-补录订单.xlsx");
        string template = Fixture("销售模板.xlsx");
        string[] paths = [order, more, template];
        var original = paths.Select(HashFile).ToArray();
        SourceSheet[] sources = [TableImporter.ReadAutomatically(order).Sheets.Single(), TableImporter.ReadAutomatically(more).Sheets.Single()];
        check(sources[0].Data.Rows.Count == 3 && sources[0].Data.Headers.SequenceEqual(new[] { "订单编号", "渠道", "金额", "状态" }),
            "UTF-8 BOM and semicolon were detected");
        reject(() => TableImporter.ReadAutomatically(Fixture("03-坏订单.csv")), "第 2 行有 5 列");
        reject(() => TableImporter.ReadAutomatically(Fixture("04-分隔符待确认.csv")), "不止一种分隔符");
        var manual = TableImporter.ReadAutomatically(Fixture("04-分隔符待确认.csv"), delimiter: ',').Sheets.Single();
        check(manual.Data.Headers.SequenceEqual(new[] { "列一", "列二;列三" }), "Per-file delimiter override was applied");
        string codepage = Path.Combine(directory, "自动识别-Big5.csv");
        File.WriteAllText(codepage, "欄位\t金額\r\n訂單\t15", CodePagesEncodingProvider.Instance.GetEncoding(950)!);
        reject(() => TableImporter.ReadAutomatically(codepage), "内容可能不同");
        check(TableImporter.ReadAutomatically(codepage, CsvEncoding.Big5).Sheets.Single().Data.Rows[0].Cells[0]?.Raw == "訂單",
            "Big5 confirmation and tab detection");
        string gb = Path.Combine(directory, "自动识别-GB18030.csv");
        File.WriteAllText(gb, "姓名\t备注\r\n安然\t😀", CodePagesEncodingProvider.Instance.GetEncoding(54936)!);
        check(TableImporter.ReadAutomatically(gb).Sheets.Single().Data.Rows[0].Cells[1]?.Raw == "😀", "Unique GB18030 and tab detection");
        string ambiguousEncoding = Path.Combine(directory, "编码需确认.csv");
        File.WriteAllText(ambiguousEncoding, "A,B\r\nX,¢", new UTF8Encoding(false));
        reject(() => TableImporter.ReadAutomatically(ambiguousEncoding), "内容可能不同");
        check(TableImporter.ReadAutomatically(ambiguousEncoding, CsvEncoding.Unicode).Sheets.Single().Data.Rows[0].Cells[1]?.Raw == "¢",
            "Explicit encoding overrode ambiguity");
        pass("Auto CSV detection, malformed and ambiguous cases, explicit per-file overrides");

        var merge = QuickProcessor.Run(sources, new QuickRules { Task = QuickTask.Merge });
        check(merge.Preview.Rows.Count == 5 && merge.Preview.Headers.Length == 4, "Quick merge");
        var different = TableImporter.ReadAutomatically(Fixture("05-列名不同.csv")).Sheets.Single();
        reject(() => QuickProcessor.Run([.. sources, different], new QuickRules { Task = QuickTask.Merge }), "列名不一致");
        var accepted = QuickProcessor.Run([.. sources, different], new QuickRules { Task = QuickTask.Merge, KeepDifferentColumns = true });
        check(accepted.Preview.Rows.Count == 6 && accepted.Preview.Headers.Length == 5 &&
            accepted.Preview.Rows[^1].Cells[2] is null, "Explicit union keeps unmatched values blank");
        reject(() => QuickProcessor.Run([.. sources, different], new QuickRules
            { Task = QuickTask.Summary, GroupColumn = "渠道", SumColumn = "金额", KeepDifferentColumns = true }), "缺少本次任务需要的列");
        pass("Strict mismatch handling, explicit union, and refusal to sum a missing column");

        var distinct = QuickProcessor.Run(sources, new QuickRules { Task = QuickTask.Deduplicate, DuplicateColumn = "订单编号" });
        check(distinct.Preview.Rows.Count == 4 && distinct.Cleaned.Changes.Single() is { Line: 4, Before: "0002", Action: "重复行已移除" },
            "Duplicate audit records original row and retained row");
        var names = TableImporter.ReadAutomatically(Fixture("06-人员名单.csv")).Sheets.Single();
        check(QuickProcessor.Run([names], new QuickRules { Task = QuickTask.Deduplicate, DuplicateColumn = "人员编号" }).Preview.Rows.Count == 2,
            "Roster example rules");
        var tidy = QuickProcessor.Run([names], new QuickRules
            { Task = QuickTask.Tidy, Blank = BlankMode.Fill, BlankColumn = "部门", FillText = "待补充", SortColumn = "姓名" });
        check(tidy.Cleaned.Changes.Single() is { Line: 4, Column: "部门", Before: "", After: "待补充" } &&
            tidy.Before.Rows[^1].Cells[2] is null, "Fill audit and unchanged before-data");
        var filter = QuickProcessor.Run(sources, new QuickRules { Task = QuickTask.Tidy, FilterColumn = "渠道", FilterText = "官网" });
        check(filter.Preview.Rows.Count == 2 && filter.Cleaned.Changes.Count == 3 &&
            filter.Cleaned.Changes.All(change => change.SourcePath is not null && change.Action == "没有通过筛选"), "Exact filter audit");
        var summary = QuickProcessor.Run(sources, new QuickRules { Task = QuickTask.Summary, GroupColumn = "渠道", SumColumn = "金额" });
        check(summary.Summary?.Table.Rows.Select(row => row.Cells[2]?.Raw).SequenceEqual(new[] { "105", "65" }) == true,
            "Order summary example");
        pass("Quick merge, deduplication, tidy, summary and original-row change records");

        var file = TemplateWorkbook.Open(template);
        check(file.Sheets.SequenceEqual(new[] { "销售单", "备注" }), "Template exposes visible sheets");
        var region = TemplateWorkbook.Inspect(file, "销售单", "$B$4:$C$13");
        check(region.Capacity == 9 && region.Headers.SequenceEqual(new[] { "订单号", "销售额" }), "Explicit blank table area");
        reject(() => TemplateWorkbook.Inspect(file, "销售单", "B4:D13"), "有公式");
        reject(() => TemplateWorkbook.Inspect(file, "销售单", "A1:D3"), "合并单元格");
        reject(() => TemplateWorkbook.Inspect(file, "销售单", "F4:H8"), "有公式");
        var rule = new TemplateRule(file.Path, file.Fingerprint, region.Sheet, region.Range,
            [new("订单号", "订单编号", false), new("销售额", "金额", true)]);
        reject(() => TemplateWorkbook.Prepare(rule with { Range = "B4:C5" }, merge.Before), "只有 1 行");
        reject(() => TemplateWorkbook.Prepare(rule with { Columns = [new("订单号", "未知列", false), rule.Columns[1]] }, merge.Before), "找不到");
        pass("Template area, column mapping, formula/merge protection and capacity checks");

        var plan = QuickProcessor.Run(sources, new QuickRules { Task = QuickTask.Template, Template = rule }).Template!;
        check(plan.Data.Rows[0].Cells[0] is { Raw: "0001", Kind: CellKind.Text } &&
            plan.Data.Rows[0].Cells[1] is { Raw: "100.5", Kind: CellKind.Number }, "Prepared values honor optional numeric conversion");
        reject(() => TemplateWorkbook.WriteNew(template, plan), "原模板必须保留");
        var into = Path.Combine(directory, "模板核心验收.xlsx");
        TemplateWorkbook.WriteNew(into, plan);
        using (var book = SpreadsheetDocument.Open(into, false))
        using (var source = SpreadsheetDocument.Open(template, false))
        {
            var written = Sheet(book, "销售单");
            var prior = Sheet(source, "销售单");
            check(CellAt(written, "B5").InlineString?.InnerText == "0001" && CellAt(written, "C5").CellValue?.Text == "100.5",
                "Changes written only to mapped cells with intended types");
            check(CellAt(written, "D5").CellFormula?.Text == CellAt(prior, "D5").CellFormula?.Text &&
                CellAt(written, "C5").StyleIndex?.Value == CellAt(prior, "C5").StyleIndex?.Value &&
                CellAt(written, "H6").OuterXml == CellAt(prior, "H6").OuterXml, "Formula, format and unrelated content retained");
            check(Sheet(book, "备注").Worksheet!.OuterXml == Sheet(source, "备注").Worksheet!.OuterXml, "Unrelated sheet untouched");
        }
        using (var before = ZipFile.OpenRead(template))
        using (var after = ZipFile.OpenRead(into))
        {
            foreach (var part in before.Entries.Where(entry => entry.FullName is "xl/styles.xml" or "xl/sharedStrings.xml"))
            {
                using var a = part.Open();
                using var b = after.GetEntry(part.FullName)!.Open();
                check(SHA256.HashData(a).SequenceEqual(SHA256.HashData(b)), $"Unchanged ZIP part {part.FullName}");
            }
        }
        reject(() => TemplateWorkbook.WriteNew(into, plan), "文件名已存在");
        check(paths.Select(HashFile).SequenceEqual(original), "Both sources and the original workbook hash unchanged");
        pass("Atomic new template output and formula/style/worksheet fidelity");

        string changed = Path.Combine(directory, "变动的模板.xlsx");
        File.Copy(template, changed);
        var changedFile = TemplateWorkbook.Open(changed);
        var draft = TemplateWorkbook.Prepare(rule with { Path = changed, Fingerprint = changedFile.Fingerprint }, merge.Before);
        using (var document = SpreadsheetDocument.Open(changed, true))
        {
            var touched = Sheet(document, "销售单");
            CellAt(touched, "F5").CellFormula!.Text = "SUM(C5:C12)";
            touched.Worksheet!.Save();
        }
        string blocked = Path.Combine(directory, "模板变动时禁止写出.xlsx");
        reject(() => TemplateWorkbook.WriteNew(blocked, draft), "模板文件已更改");
        check(!File.Exists(blocked), "A stale preview never produced an output");
        pass("Saved rules and previews reject changed templates");

        string Variant(string name, Action<WorksheetPart> edit)
        {
            string path = Path.Combine(directory, name + ".xlsx");
            File.Copy(template, path);
            using var copy = SpreadsheetDocument.Open(path, true);
            edit(Sheet(copy, "销售单"));
            return path;
        }

        var linked = Variant("空白链接", sheet => sheet.Worksheet!.AddChild(
            new Hyperlinks(new Hyperlink { Reference = "B5:B6", Location = "备注!A1" })));
        var linkedFile = TemplateWorkbook.Open(linked);
        reject(() => TemplateWorkbook.Inspect(linkedFile, "销售单", "B4:C13"), "B5:B6");
        TemplateWorkbook.Inspect(linkedFile, "销售单", "C4:C13");
        var array = Variant("跨区公式", sheet =>
            CellAt(sheet, "D5").CellFormula = new CellFormula("1") { FormulaType = CellFormulaValues.Array, Reference = "D5:E6" });
        reject(() => TemplateWorkbook.Inspect(TemplateWorkbook.Open(array), "销售单", "E4:E8"), "D5:E6");
        pass("空白超链接与跨区数组公式保护");

        var duplicate = Variant("重复部件", _ => { });
        using (var zip = ZipFile.Open(duplicate, ZipArchiveMode.Update))
            zip.CreateEntry("xl/workbook.xml");
        reject(() => TableImporter.ReadAutomatically(duplicate), "重名文件");
        reject(() => TemplateWorkbook.Open(duplicate), "重名文件");
        reject(() => TemplateWorkbook.WriteNew(Path.Combine(directory, "不存在的目录", "副本.xlsx"), plan), "无法保存");
        var invalid = plan with { Data = plan.Data with { Headers = [] } };
        string failed = Path.Combine(directory, "失败副本.xlsx");
        reject(() => TemplateWorkbook.WriteNew(failed, invalid), "范围");
        check(!File.Exists(failed) && !Directory.EnumerateFiles(directory, ".fearless-*.tmp").Any()
            && paths.Select(HashFile).SequenceEqual(original), "失败后无半成品且原件不变");
        pass("重复部件拦截、保存失败清理和原件保护");

        var sparse = Variant("稀疏行", sheet =>
        {
            var row = (Row)CellAt(sheet, "C7").Parent!;
            CellAt(sheet, "C7").Remove();
            row.Append(new ExtensionList());
        });
        var sparsePlan = TemplateWorkbook.Prepare(rule with
            { Path = sparse, Fingerprint = TemplateWorkbook.Open(sparse).Fingerprint }, merge.Before);
        string sparseOutput = Path.Combine(directory, "稀疏行结果.xlsx");
        TemplateWorkbook.WriteNew(sparseOutput, sparsePlan);
        using (var copy = SpreadsheetDocument.Open(sparseOutput, false))
        {
            var cell = CellAt(Sheet(copy, "销售单"), "C7");
            check(cell.CellValue?.Text == "30" && cell.NextSibling() is ExtensionList, "新增单元格必须位于行扩展之前");
        }
        pass("保留稀疏行扩展及单元格顺序");

        var dated = Variant("日期模板", sheet =>
        {
            var styles = sheet.GetParentParts().OfType<WorkbookPart>().Single().WorkbookStylesPart!.Stylesheet!;
            var formats = styles.CellFormats!;
            uint index = (uint)formats.ChildElements.Count;
            formats.Append(new CellFormat { NumberFormatId = 14, ApplyNumberFormat = true });
            formats.Count = index + 1;
            CellAt(sheet, "B5").StyleIndex = index;
        });
        var input = new TableData(["日期", "金额"],
            [merge.Before.Rows[0] with { Cells = [new Fearless.Core.CellValue("45292", CellKind.Number),
                new Fearless.Core.CellValue("100.50")] }]);
        var datePlan = TemplateWorkbook.Prepare(rule with
        {
            Path = dated, Fingerprint = TemplateWorkbook.Open(dated).Fingerprint,
            Columns = [new("订单号", "日期", false), rule.Columns[1]]
        }, input);
        string dateOutput = Path.Combine(directory, "日期金额结果.xlsx");
        TemplateWorkbook.WriteNew(dateOutput, datePlan);
        using (var copy = SpreadsheetDocument.Open(dateOutput, false))
        {
            var sheet = Sheet(copy, "销售单");
            var date = CellAt(sheet, "B5");
            var styles = copy.WorkbookPart!.WorkbookStylesPart!.Stylesheet!.CellFormats!;
            check(date.CellValue?.Text == "45292" && date.DataType?.Value == CellValues.Number &&
                styles.Elements<CellFormat>().ElementAt((int)date.StyleIndex!.Value).NumberFormatId?.Value == 14 &&
                CellAt(sheet, "C5").CellValue?.Text == "100.5", "日期格式及金额数值回读");
        }
        pass("模板日期序号、日期样式及金额数值");
    }

    private static WorksheetPart Sheet(SpreadsheetDocument document, string name)
    {
        var book = document.WorkbookPart!;
        var sheet = book.Workbook!.Sheets!.Elements<Sheet>().Single(item => item.Name!.Value == name);
        return (WorksheetPart)book.GetPartById(sheet.Id!.Value!);
    }

    private static Cell CellAt(WorksheetPart sheet, string address) =>
        sheet.Worksheet!.Descendants<Cell>().Single(cell => cell.CellReference!.Value == address);

    private static string HashFile(string path) => Convert.ToHexString(SHA256.HashData(File.ReadAllBytes(path)));
}
