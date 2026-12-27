using System.IO;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using Fearless.Core;

namespace Fearless.Desktop;

internal sealed record RuleEntry(string Name, QuickRules? Rules)
{
    public override string ToString() => Name;
}

internal static class RuleLibrary
{
    private static readonly string Folder = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
        "FEARLESS Excel Assistant", "Rules");

    public static RuleEntry[] BuiltIn() =>
        [
            new("手动选择任务", null),
            new("示例 · 订单汇总", new QuickRules { Task = QuickTask.Summary, GroupColumn = "渠道", SumColumn = "金额" }),
            new("示例 · 名单整理", new QuickRules { Task = QuickTask.Deduplicate, DuplicateColumn = "人员编号" }),
            new("示例 · 同类表格合并", new QuickRules { Task = QuickTask.Merge })
        ];

    public static RuleEntry[] Read()
    {
        var entries = BuiltIn().ToList();
        try
        {
            if (!Directory.Exists(Folder))
                return entries.ToArray();
            foreach (string file in Directory.EnumerateFiles(Folder, "*.json").OrderBy(File.GetCreationTimeUtc).ThenBy(path => path))
            {
                if (new FileInfo(file).Length > 1024 * 1024)
                    throw new TableException($"规则文件“{Path.GetFileName(file)}”过大，无法加载。");
                using var stream = File.OpenRead(file);
                var rule = JsonSerializer.Deserialize<RuleEntry>(stream);
                if (rule?.Rules is null || string.IsNullOrWhiteSpace(rule.Name) || !Enum.IsDefined(rule.Rules.Task))
                    throw new TableException($"规则文件“{Path.GetFileName(file)}”内容无效。");
                entries.Add(rule);
            }
            return entries.ToArray();
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or JsonException)
        {
            throw new TableException("无法读取本机已保存的规则。请检查本机规则文件夹。", ex);
        }
    }

    public static void Save(string name, QuickRules rules)
    {
        name = name.Trim();
        if (name.Length is < 1 or > 80)
            throw new TableException("规则名称需要 1 到 80 个字符。");
        try
        {
            Directory.CreateDirectory(Folder);
            string id = Guid.NewGuid().ToString("N");
            string temporary = Path.Combine(Folder, id + ".tmp");
            string nameKey = Convert.ToHexString(SHA256.HashData(Encoding.UTF8.GetBytes(name.ToUpperInvariant())));
            string destination = Path.Combine(Folder, nameKey + ".json");
            try
            {
                using (var file = new FileStream(temporary, FileMode.CreateNew, FileAccess.Write, FileShare.None))
                    JsonSerializer.Serialize(file, new RuleEntry(name, rules));
                try { File.Move(temporary, destination, false); }
                catch (IOException ex) when (File.Exists(destination))
                {
                    throw new TableException("已有同名规则，请换一个名称。", ex);
                }
            }
            finally
            {
                if (File.Exists(temporary))
                    File.Delete(temporary);
            }
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
        {
            throw new TableException("无法将规则保存到本机。请检查文件夹权限和可用空间。", ex);
        }
    }
}
