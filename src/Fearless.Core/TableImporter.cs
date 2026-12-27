using System.IO.Compression;
using System.Text;

namespace Fearless.Core;

public enum CsvEncoding { Unicode, Big5, Gb18030 }
public sealed record CsvOptions(char Delimiter = ',', CsvEncoding Encoding = CsvEncoding.Unicode);

public static class TableImporter
{
    public static ImportResult Read(string path, CsvOptions options) => ReadFile(path, options, null, null);

    public static ImportResult ReadAutomatically(string path, CsvEncoding? encoding = null, char? delimiter = null) =>
        ReadFile(path, null, encoding, delimiter);

    private static ImportResult ReadFile(string path, CsvOptions? options, CsvEncoding? encoding, char? delimiter)
    {
        var extension = Path.GetExtension(path).ToLowerInvariant();
        if (extension is not (".xlsx" or ".csv"))
            throw new TableException(string.IsNullOrEmpty(extension)
                ? "所选项目没有文件扩展名。请选择 XLSX 或 CSV 文件。"
                : $"不支持“{extension}”格式。请另存为 XLSX 或 CSV 后导入。");
        try
        {
            using var file = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read);
            if (file.Length > TableLimits.MaxFileBytes)
                throw new TableException("文件超过 50 MiB，请拆分后分批导入。");
            if (extension == ".csv")
                return CsvImporter.Read(path, file, options ?? CsvImporter.Detect(file, encoding, delimiter));

            InspectWorkbookSize(file);
            return XlsxImporter.Read(path, file);
        }
        catch (TableException) { throw; }
        catch (DecoderFallbackException ex)
        {
            throw new TableException("无法识别 CSV 编码。请选择正确的编码，或将原文件另存为 UTF-8 CSV。", ex);
        }
        catch (UnauthorizedAccessException ex)
        {
            throw new TableException("无法读取文件。请选择有读取权限的文件。", ex);
        }
        catch (Exception ex) when (extension == ".xlsx" && ex is
            InvalidDataException or System.Xml.XmlException or
            DocumentFormat.OpenXml.Packaging.OpenXmlPackageException or
            FileFormatException or ArgumentException or FormatException or
            InvalidOperationException or KeyNotFoundException or OverflowException)
        {
            throw new TableException("无法识别 XLSX 文件。文件可能已损坏、加密或扩展名有误。请用 Excel 打开并另存为标准 XLSX。", ex);
        }
        catch (IOException ex)
        {
            throw new TableException("无法读取文件。请确认文件仍在原位置、已保存到本地且未被其他程序锁定。", ex);
        }
    }

    internal static void InspectWorkbookSize(Stream file)
    {
        using (var archive = new ZipArchive(file, ZipArchiveMode.Read, leaveOpen: true))
        {
            long total = 0;
            var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (var entry in archive.Entries)
            {
                if (!names.Add(entry.FullName))
                    throw new TableException("工作簿内部有重名文件，无法确认应读取哪一份。请从原始数据重新另存为 XLSX。");
                if (entry.Length > TableLimits.MaxExpandedBytes - total)
                    throw new TableException("XLSX 解压后超过 128 MiB，请拆分为较小的工作簿。");
                total += entry.Length;
            }
        }
        file.Position = 0;
    }
}
