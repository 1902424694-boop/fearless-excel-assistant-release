using System.IO;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using Fearless.Core;

namespace Fearless.Desktop;

public partial class TemplateSetup : Window
{
    private readonly TemplateFile _file;
    private readonly string[] _headers;
    private TemplateRegion? _region;
    private MappingRow[] _rows = [];
    private int _previewVersion;

    internal TemplateRule? Rule { get; private set; }

    internal TemplateSetup(TemplateFile file, string[] headers)
    {
        _file = file;
        _headers = headers;
        InitializeComponent();
        TemplateName.Text = Path.GetFileName(file.Path);
        TemplateSheet.ItemsSource = file.Sheets;
        TemplateSheet.SelectedIndex = 0;
    }

    private void RegionInputChanged(object sender, RoutedEventArgs e)
    {
        if (ConfirmTemplate is null)
            return;
        _region = null;
        _rows = [];
        ColumnMap.ItemsSource = null;
        MappingPanel.Visibility = Visibility.Collapsed;
        ConfirmTemplate.IsEnabled = false;
        SetMessage("");
    }

    private async void SheetChanged(object sender, SelectionChangedEventArgs e)
    {
        TemplateRange.Text = "";
        PreviewStart.Text = "A1";
        RegionInputChanged(sender, e);
        await LoadPreviewAsync();
    }

    private async void Jump_Click(object sender, RoutedEventArgs e) => await LoadPreviewAsync();

    private async Task LoadPreviewAsync()
    {
        if (TemplateSheet.SelectedItem is not string sheet)
            return;
        int version = ++_previewVersion;
        string start = PreviewStart.Text;
        TablePreview.Show(SheetPreview, null);
        PreviewCaption.Text = "正在读取工作表预览…";
        try
        {
            var preview = await Task.Run(() => TemplateWorkbook.Preview(_file, sheet, start));
            if (version != _previewVersion)
                return;
            TablePreview.Show(SheetPreview, preview, sheet: true);
            PreviewCaption.Text = $"当前显示 {preview.Headers[0]}{preview.Rows[0].Line}:{preview.Headers[^1]}{preview.Rows[^1].Line}";
        }
        catch (TableException ex)
        {
            if (version == _previewVersion)
                PreviewCaption.Text = ex.Message;
        }
    }

    private void PreviewSelectionChanged(object sender, SelectedCellsChangedEventArgs e)
    {
        if (SheetPreview.SelectedCells.Count == 0)
            return;
        var cells = SheetPreview.SelectedCells.Select(cell => (Row: ((DataRow)cell.Item).Line, Column: cell.Column.DisplayIndex)).ToArray();
        int top = cells.Min(cell => cell.Row), bottom = cells.Max(cell => cell.Row);
        int left = cells.Min(cell => cell.Column), right = cells.Max(cell => cell.Column);
        if (cells.Length != (bottom - top + 1) * (right - left + 1))
        {
            TemplateRange.Text = "";
            SetMessage("请拖选相连的一块区域。", error: true);
            return;
        }
        string start = $"{SheetPreview.Columns[left].Header}{top}";
        string end = $"{SheetPreview.Columns[right].Header}{bottom}";
        TemplateRange.Text = start == end ? start : $"{start}:{end}";
    }

    private async void Check_Click(object sender, RoutedEventArgs e)
    {
        if (TemplateSheet.SelectedItem is not string sheet || string.IsNullOrWhiteSpace(TemplateRange.Text))
        {
            SetMessage("请先选工作表，然后拖选列名和下方的空白格。", error: true);
            return;
        }
        RegionInputChanged(sender, e);
        string range = TemplateRange.Text;
        Editor.IsEnabled = false;
        SetMessage("正在检查模板范围…");
        try
        {
            _region = await Task.Run(() => TemplateWorkbook.Inspect(_file, sheet, range));
            _rows = _region.Headers.Select(target => new MappingRow(target, _headers, MappingChanged)).ToArray();
            ColumnMap.ItemsSource = _rows;
            MappingPanel.Visibility = Visibility.Visible;
            ConfirmTemplate.IsEnabled = true;
            int matched = _rows.Count(row => row.Source is not null);
            SetMessage($"可填 {_region.Capacity:N0} 行，已推荐 {matched:N0} 列。" +
                (matched == _rows.Length ? "请核对后确认。" : $"请为其余 {_rows.Length - matched:N0} 列选择来源。"));
        }
        catch (TableException ex) { SetMessage(ex.Message, error: true); }
        finally { Editor.IsEnabled = true; }
    }

    private void MappingChanged()
    {
        if (_region is null)
            return;
        int remaining = _rows.Count(row => row.Source is null);
        SetMessage(remaining == 0 ? "所有列均已对应，请核对后确认。" : $"还有 {remaining:N0} 列需要选择来源。");
    }

    private void Confirm_Click(object sender, RoutedEventArgs e)
    {
        if (_region is not { } region)
            return;
        var missing = _rows.Where(row => row.Source is null).Select(row => row.Target).ToArray();
        if (missing.Length > 0)
        {
            SetMessage($"请为“{string.Join("、", missing.Take(3))}”{(missing.Length > 3 ? $"等 {missing.Length} 列" : "")}选择来源。", error: true);
            return;
        }
        Rule = new TemplateRule(region.Path, region.Fingerprint, region.Sheet, region.Range,
            _rows.Select(row => new TemplateColumn(row.Target, row.Source!, row.WriteNumber)).ToArray());
        DialogResult = true;
    }

    private void SetMessage(string text, bool error = false)
    {
        TemplateStatus.Text = text;
        TemplateStatus.ToolTip = text;
        TemplateStatus.Foreground = (Brush)FindResource(error ? "Error" : "Muted");
    }

    private sealed class MappingRow(string target, string[] choices, Action change)
    {
        private string? _source = choices.FirstOrDefault(name => string.Equals(name, target, StringComparison.OrdinalIgnoreCase));
        public string Target { get; } = target;
        public string[] Choices { get; } = choices;
        public string? Source
        {
            get => _source;
            set
            {
                if (_source == value)
                    return;
                _source = value;
                change();
            }
        }
        public bool WriteNumber { get; set; }
    }
}
