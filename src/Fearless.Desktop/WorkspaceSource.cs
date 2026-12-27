using Fearless.Core;

namespace Fearless.Desktop;

internal sealed class WorkspaceSource
{
    public WorkspaceSource(SourceSheet sheet, Action mappingChanged)
    {
        Sheet = sheet;
        Columns = sheet.Data.Headers.Select((header, index) =>
        {
            var sample = sheet.Data.Rows.Select(row => row.Cells[index])
                .FirstOrDefault(value => !TableProcessor.IsBlank(value));
            return new MappingField(header, sample?.Display ?? "", mappingChanged);
        }).ToArray();
    }

    public SourceSheet Sheet { get; }
    public string Name => Sheet.DisplayName;
    public string FullPath => Sheet.Path;
    public string Details => $"{Sheet.Data.Rows.Count:N0} 条记录 · {Sheet.Data.Headers.Length:N0} 列";
    public MappingField[] Columns { get; }

    public ColumnMapping CaptureMapping() => new(Sheet, Columns.Select(column => column.Target).ToArray());
    public override string ToString() => Name;
}

internal sealed class MappingField
{
    private readonly Action _changed;
    private string _target;

    public MappingField(string original, string sample, Action changed)
    {
        Original = original;
        Sample = sample;
        _target = original;
        _changed = changed;
    }

    public string Original { get; }
    public string Sample { get; }
    public string Target
    {
        get => _target;
        set
        {
            if (_target == value)
                return;
            _target = value;
            _changed();
        }
    }
}
