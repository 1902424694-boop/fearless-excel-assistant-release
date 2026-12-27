using System.IO;
using System.Windows;
using System.Windows.Controls;
using Fearless.Core;

namespace Fearless.Desktop;

internal sealed record ImportIssue(string Path, string Reason)
{
    public string Name => System.IO.Path.GetFileName(Path);
}

internal enum ReviewAction { Retry, Remove, Continue }

public partial class ImportReview : Window
{
    internal ReviewAction Action { get; private set; }
    internal ImportIssue? Issue => IssueList.SelectedItem as ImportIssue;
    internal CsvEncoding? Encoding => RetryOptions.IsEnabled && RetryEncoding.SelectedIndex > 0
        ? (CsvEncoding)(RetryEncoding.SelectedIndex - 1) : null;
    internal char? Delimiter => RetryOptions.IsEnabled && RetryDelimiter.SelectedIndex > 0
        ? ",;\t"[RetryDelimiter.SelectedIndex - 1] : null;

    internal ImportReview(ImportIssue[] issues, bool canContinue)
    {
        InitializeComponent();
        ContinueValid.IsEnabled = canContinue;
        IssueList.ItemsSource = issues;
        IssueList.SelectedIndex = 0;
    }

    private void IssueChanged(object sender, SelectionChangedEventArgs e)
    {
        var issue = Issue;
        RetryFile.IsEnabled = RemoveIssue.IsEnabled = issue is not null;
        RetryOptions.IsEnabled = issue is not null && Path.GetExtension(issue.Path).Equals(".csv", StringComparison.OrdinalIgnoreCase);
        RetryAdvanced.Visibility = RetryOptions.IsEnabled ? Visibility.Visible : Visibility.Collapsed;
        RetryAdvanced.IsExpanded = RetryOptions.IsEnabled &&
            (issue!.Reason.Contains("编码") || issue.Reason.Contains("分隔符"));
        RetryEncoding.SelectedIndex = RetryDelimiter.SelectedIndex = 0;
    }

    private void Retry_Click(object sender, RoutedEventArgs e) => Complete(ReviewAction.Retry);
    private void Remove_Click(object sender, RoutedEventArgs e) => Complete(ReviewAction.Remove);
    private void Continue_Click(object sender, RoutedEventArgs e) => Complete(ReviewAction.Continue);

    private void Complete(ReviewAction action)
    {
        Action = action;
        DialogResult = true;
    }
}
