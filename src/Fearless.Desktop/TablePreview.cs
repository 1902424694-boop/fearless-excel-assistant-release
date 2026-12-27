using System.Globalization;
using System.Text.RegularExpressions;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Data;
using Fearless.Core;

namespace Fearless.Desktop;

internal static class TablePreview
{
    internal const int Limit = 200;

    public static void Show(DataGrid grid, TableData? table, bool sheet = false)
    {
        grid.ItemsSource = null;
        grid.Columns.Clear();
        if (table is null)
            return;

        var valueStyle = (Style)grid.FindResource("GridValue");
        var cellStyle = new Style(typeof(TextBlock), valueStyle);
        for (int index = 0; index < table.Headers.Length; index++)
        {
            var textStyle = new Style(typeof(TextBlock), cellStyle);
            var binding = new Binding($"Cells[{index}]") { Mode = BindingMode.OneWay, Converter = PreviewText.Instance };
            textStyle.Setters.Add(new Setter(FrameworkElement.ToolTipProperty, binding));
            grid.Columns.Add(new DataGridTextColumn
            {
                Header = table.Headers[index],
                HeaderStyle = (Style)grid.FindResource(typeof(System.Windows.Controls.Primitives.DataGridColumnHeader)),
                Binding = new Binding($"Cells[{index}]") { Mode = BindingMode.OneWay, Converter = PreviewText.Instance },
                ElementStyle = textStyle,
                MinWidth = 105,
                Width = table.Headers.Length <= 5
                    ? new DataGridLength(1, DataGridLengthUnitType.Star)
                    : Math.Clamp(table.Headers[index].Length * 16 + 30, 105, 220),
                IsReadOnly = true
            });
        }
        grid.ItemsSource = sheet ? table.Rows : table.Rows.Take(Limit).ToArray();
    }

    public static string Size(TableData data) =>
        $"{data.Rows.Count:N0} 条记录 · {data.Headers.Length:N0} 列" +
        (data.Rows.Count > Limit ? $" · 显示前 {Limit} 条" : "");

    public static string Counts(int original, int processed, int output) =>
        $"原始记录 {original:N0} 条 · 成功处理 {processed:N0} 条 · 输出记录 {output:N0} 条";

    private sealed class PreviewText : IValueConverter
    {
        public static readonly PreviewText Instance = new();
        private static readonly CultureInfo DisplayCulture = CultureInfo.GetCultureInfo("zh-CN");
        private static readonly Regex FormatLiterals = new("\"[^\"]*\"|\\\\.|_.|\\*.");
        private static readonly Regex FormatMarkers = new(@"\[(?![hms]+\])[^\]]*\]", RegexOptions.IgnoreCase);
        private static readonly Regex DecimalPlaces = new(@"\.([0#?]+)");

        public object Convert(object value, Type targetType, object parameter, CultureInfo culture)
        {
            if (value is not CellValue cell)
                return "";
            if (cell.Kind == CellKind.Boolean)
                return cell.Raw == "1" ? "是" : "否";
            if (cell.Kind == CellKind.Date && DateTime.TryParse(cell.Raw, CultureInfo.InvariantCulture,
                DateTimeStyles.RoundtripKind, out var date))
                return date.ToString(date.TimeOfDay == TimeSpan.Zero ? "yyyy-MM-dd" : "yyyy-MM-dd HH:mm:ss", DisplayCulture);
            if (cell.Kind != CellKind.Number || cell.Format is not { } format ||
                !decimal.TryParse(cell.Raw, NumberStyles.Float, CultureInfo.InvariantCulture, out var number))
                return cell.Raw;

            string original = format.Code ?? "";
            string tokens = FormatMarkers.Replace(FormatLiterals.Replace(original, ""), "").ToLowerInvariant().Split(';')[0];
            uint id = format.BuiltInId;
            bool hasDate = id is >= 14 and <= 17 or 22 or >= 27 and <= 36 or >= 50 and <= 58 ||
                tokens.Contains('y') || tokens.Contains('d');
            bool hasTime = id is >= 18 and <= 22 or >= 45 and <= 47 || tokens.Contains('h') || tokens.Contains('s');
            double serial = (double)number + (number < 60 ? 1 : 0);
            if ((hasDate || hasTime) && number >= 0 && serial < 2_958_466 && (number < 60 || number >= 61))
            {
                date = DateTime.FromOADate(serial);
                return date.ToString(hasDate ? hasTime ? "yyyy-MM-dd HH:mm:ss" : "yyyy-MM-dd" : "HH:mm:ss", DisplayCulture);
            }
            var fractional = DecimalPlaces.Match(tokens);
            int places = fractional.Success ? Math.Min(fractional.Groups[1].Length, 12) : 0;
            if (id is 9 or 10 || tokens.Contains('%'))
                return number.ToString($"P{(id == 10 ? 2 : places)}", DisplayCulture);

            char symbol = original.FirstOrDefault(character => character is '¥' or '￥' or '$' or '€' or '£');
            if (symbol == '$' && !tokens.Contains('$') && !Regex.IsMatch(original, @"\[\$[^\-\]]+"))
                symbol = '\0';
            if (symbol != '\0' || id is >= 5 and <= 8 or >= 37 and <= 44)
            {
                if (symbol == '\0' && id is >= 5 and <= 8)
                    symbol = '$';
                int decimals = id is 7 or 8 or 39 or 40 or 43 or 44 ? 2 : places;
                return (symbol == '\0' ? "" : symbol.ToString()) + number.ToString($"N{decimals}", DisplayCulture);
            }
            if (id is 2 or 3 or 4 || tokens.StartsWith('0') || tokens.Contains("#,##0", StringComparison.Ordinal))
            {
                int decimals = id is 2 or 4 ? 2 : places;
                string pattern = id is 3 or 4 || tokens.Contains(',') ? "N" : "F";
                return number.ToString($"{pattern}{decimals}", DisplayCulture);
            }
            return cell.Raw;
        }

        public object ConvertBack(object value, Type targetType, object parameter, CultureInfo culture) => Binding.DoNothing;
    }
}
