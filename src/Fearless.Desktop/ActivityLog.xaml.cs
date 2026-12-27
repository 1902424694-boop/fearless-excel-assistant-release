using System.Windows;

namespace Fearless.Desktop;

internal sealed record ActivityEntry(DateTime Time, string File, string Status, string Detail, string Guidance = "");

public partial class ActivityLog : Window
{
    internal ActivityLog(IEnumerable<ActivityEntry> entries)
    {
        InitializeComponent();
        Entries.ItemsSource = entries.Reverse().ToArray();
    }
}
