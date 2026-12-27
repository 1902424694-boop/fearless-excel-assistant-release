using System.Globalization;
using System.Text.RegularExpressions;

namespace Fearless.Core;

internal static partial class ExcelText
{
    // Excel uses this token for characters escaped at the spreadsheet layer.
    [GeneratedRegex("_x([0-9a-fA-F]{4})_")]
    private static partial Regex EscapeToken();

    public static string Decode(string text) => EscapeToken().Replace(text, match =>
        ((char)ushort.Parse(match.Groups[1].Value, NumberStyles.HexNumber, CultureInfo.InvariantCulture)).ToString());

    public static string Encode(string text) =>
        EscapeToken().Replace(text, match => "_x005F_" + match.Value[1..]).Replace("\r", "_x000D_");
}
