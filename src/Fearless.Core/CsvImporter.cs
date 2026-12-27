using System.Text;

namespace Fearless.Core;

internal static class CsvImporter
{
    private enum FieldState { Start, Plain, Quoted, Closed }

    public static CsvOptions Detect(Stream stream, CsvEncoding? encoding, char? delimiter)
    {
        var choice = encoding ?? FindEncoding(stream);
        if (delimiter is char selected)
            return new CsvOptions(selected, choice);

        var possible = new List<(char Delimiter, bool Consistent)>();
        foreach (char candidate in new[] { ',', ';', '\t' })
        {
            stream.Position = 0;
            using var reader = new StreamReader(stream, DetectEncoding(stream, choice), false, leaveOpen: true);
            using var records = ReadRecords(reader, candidate).GetEnumerator();
            int width;
            try
            {
                if (!records.MoveNext() || records.Current.Fields.Count <= 1)
                    continue;
                width = records.Current.Fields.Count;
            }
            catch (TableException) { continue; }

            bool consistent = true;
            try
            {
                for (int row = 0; row < 20 && records.MoveNext(); row++)
                {
                    var fields = records.Current.Fields;
                    if (fields.Count != width && !(fields.Count == 1 && fields[0] == new Field("", false)))
                        consistent = false;
                }
            }
            catch (TableException) { consistent = false; }
            possible.Add((candidate, consistent));
        }
        stream.Position = 0;
        if (possible.Count <= 1)
            return new CsvOptions(possible.Count == 1 ? possible[0].Delimiter : ',', choice);
        var consistentMatches = possible.Where(item => item.Consistent).ToArray();
        if (consistentMatches.Length == 1)
            return new CsvOptions(consistentMatches[0].Delimiter, choice);
        throw new TableException("此 CSV 可能使用不止一种分隔符。请确认是逗号、分号还是制表符，再重试。");
    }

    private static CsvEncoding FindEncoding(Stream stream)
    {
        var detected = DetectEncoding(stream, CsvEncoding.Unicode);
        bool hasBom = stream.Position > 0;
        bool utf8Valid = CanDecode(stream, detected, out bool ascii);
        if (hasBom || ascii && utf8Valid)
            return CsvEncoding.Unicode; // A BOM is authoritative, and ASCII has the same decoding in both choices.

        bool big5Valid = CanDecode(stream, DetectEncoding(stream, CsvEncoding.Big5), out _);
        bool gbValid = CanDecode(stream, DetectEncoding(stream, CsvEncoding.Gb18030), out _);
        stream.Position = 0;
        var choices = new List<string>(3);
        if (utf8Valid)
            choices.Add("UTF-8");
        if (big5Valid)
            choices.Add("Big5");
        if (gbValid)
            choices.Add("GB18030");
        if (choices.Count > 1)
            throw new TableException($"此 CSV 没有编码标记，可以按 {string.Join("、", choices)} 读取，内容可能不同。请选择编码后重试，或在 Excel 中另存为 UTF-8 CSV。");
        if (utf8Valid)
            return CsvEncoding.Unicode;
        if (big5Valid)
            return CsvEncoding.Big5;
        if (gbValid)
            return CsvEncoding.Gb18030;
        throw new TableException("无法判断此 CSV 的编码。请确认编码，或在 Excel 中另存为 UTF-8 CSV 后重试。");
    }

    private static bool CanDecode(Stream stream, Encoding encoding, out bool ascii)
    {
        ascii = true;
        using var reader = new StreamReader(stream, encoding, false, leaveOpen: true);
        var buffer = new char[8192];
        try
        {
            int count;
            while ((count = reader.Read(buffer)) > 0)
            {
                for (int index = 0; index < count; index++)
                {
                    if (buffer[index] == '\0')
                        return false;
                    if (buffer[index] > 127)
                        ascii = false;
                }
            }
            return true;
        }
        catch (DecoderFallbackException) { return false; }
    }

    public static ImportResult Read(string path, Stream stream, CsvOptions options)
    {
        if (options.Delimiter is not (',' or ';' or '\t'))
            throw new TableException("CSV 分隔符无效。");
        using var reader = new StreamReader(stream, DetectEncoding(stream, options.Encoding), false);
        using var records = ReadRecords(reader, options.Delimiter).GetEnumerator();
        if (!records.MoveNext())
            throw new TableException("CSV 文件为空。请在第一行填写列名。");

        var header = records.Current.Fields;
        if (header.Count == 1 && !header[0].WasQuoted &&
            header[0].Text.IndexOfAny([',', ';', '\t']) >= 0)
            throw new TableException("CSV 表头可能用了其他分隔符。请调整导入设置后重试。");

        var headers = TableLimits.Headers(header.Select(ToCell));
        var rows = new List<DataRow>();
        while (records.MoveNext())
        {
            var (fields, line) = records.Current;
            bool blankLine = fields.Count == 1 && fields[0] == new Field("", false);
            if (!blankLine && fields.Count != headers.Length)
                throw new TableException($"CSV 第 {line:N0} 行有 {fields.Count:N0} 列，表头有 {headers.Length:N0} 列。请检查分隔符和引号。");
            TableLimits.CheckSize(headers.Length, rows.Count + 1);
            var cells = blankLine ? new CellValue?[headers.Length] : fields.Select(ToCell).ToArray();
            rows.Add(new DataRow(cells, Path.GetFileName(path), line) { SourcePath = Path.GetFullPath(path) });
        }
        return new ImportResult([new SourceSheet(path, "", new TableData(headers, rows))], []);
    }

    private static CellValue? ToCell(Field field) =>
        field.Text.Length == 0 && !field.WasQuoted ? null : new CellValue(field.Text);

    private static Encoding DetectEncoding(Stream stream, CsvEncoding option)
    {
        stream.Position = 0;
        Span<byte> start = stackalloc byte[4];
        int count = stream.ReadAtLeast(start, 4, false);
        ReadOnlySpan<byte> prefix = start[..count];
        (Encoding encoding, int skip) = prefix switch
        {
            _ when prefix.StartsWith(new byte[] { 0xff, 0xfe, 0, 0 }) => (new UTF32Encoding(false, false, true), 4),
            _ when prefix.StartsWith(new byte[] { 0, 0, 0xfe, 0xff }) => (new UTF32Encoding(true, false, true), 4),
            _ when prefix.StartsWith(new byte[] { 0xef, 0xbb, 0xbf }) => (new UTF8Encoding(false, true), 3),
            _ when prefix.StartsWith(new byte[] { 0xff, 0xfe }) => (new UnicodeEncoding(false, false, true), 2),
            _ when prefix.StartsWith(new byte[] { 0xfe, 0xff }) => (new UnicodeEncoding(true, false, true), 2),
            _ when option == CsvEncoding.Big5 =>
                (CodePagesEncodingProvider.Instance.GetEncoding(950, EncoderFallback.ExceptionFallback,
                    DecoderFallback.ExceptionFallback)!, 0),
            _ when option == CsvEncoding.Gb18030 =>
                (CodePagesEncodingProvider.Instance.GetEncoding(54936, EncoderFallback.ExceptionFallback,
                    DecoderFallback.ExceptionFallback)!, 0),
            _ => (new UTF8Encoding(false, true), 0)
        };
        stream.Position = skip;
        return encoding;
    }

    private sealed record Field(string Text, bool WasQuoted);

    private static IEnumerable<(List<Field> Fields, int Line)> ReadRecords(TextReader reader, char delimiter)
    {
        var fields = new List<Field>();
        var value = new StringBuilder();
        var state = FieldState.Start;
        int line = 1;
        int startLine = 1;
        bool hasRecord = false;

        void FinishField()
        {
            string text = value.ToString();
            try { TableLimits.CheckText(text); }
            catch (TableException ex) { throw new TableException($"CSV 第 {startLine:N0} 行：{ex.Message}", ex); }
            fields.Add(new Field(text, state == FieldState.Closed));
            TableLimits.CheckSize(fields.Count, 0);
            value.Clear();
            state = FieldState.Start;
        }

        void Append(char character)
        {
            if (value.Length == TableLimits.MaxText)
                throw new TableException($"CSV 第 {startLine:N0} 行的某个单元格超过 32,767 个字符。");
            value.Append(character);
        }

        while (reader.Read() is int next and >= 0)
        {
            var character = (char)next;
            hasRecord = true;
            if (state == FieldState.Quoted)
            {
                if (character == '"')
                    state = FieldState.Closed;
                else
                {
                    Append(character);
                    if (character == '\r' && reader.Peek() == '\n')
                        Append((char)reader.Read());
                    if (character is '\r' or '\n')
                        line++;
                }
                continue;
            }

            if (character == delimiter)
            {
                FinishField();
                continue;
            }
            if (character is '\r' or '\n')
            {
                if (character == '\r' && reader.Peek() == '\n')
                    reader.Read();
                FinishField();
                yield return (fields, startLine);
                fields = [];
                startLine = ++line;
                hasRecord = false;
                continue;
            }
            if (character == '"' && state is FieldState.Start or FieldState.Closed)
            {
                if (state == FieldState.Closed)
                    Append('"');
                state = FieldState.Quoted;
                continue;
            }
            if (character == '"' || state == FieldState.Closed)
                throw new TableException($"CSV 第 {line:N0} 行的引号位置有误。请将该字段用双引号括起，并将字段内的每个双引号写成两个。");
            Append(character);
            state = FieldState.Plain;
        }
        if (state == FieldState.Quoted)
            throw new TableException($"CSV 第 {startLine:N0} 行开始的字段缺少结束引号。");
        if (hasRecord)
        {
            FinishField();
            yield return (fields, startLine);
        }
    }
}
