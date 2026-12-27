using System.Globalization;
using System.Windows;
using System.Windows.Media;
using Fearless.Desktop;

internal static class Program
{
    [STAThread]
    private static void Main(string[] args)
    {
        // Scale the real visual tree without changing the user's Windows display settings.
        double scale = double.Parse(args[0], CultureInfo.InvariantCulture);
        double width = double.Parse(args[1], CultureInfo.InvariantCulture);
        double height = double.Parse(args[2], CultureInfo.InvariantCulture);
        var app = new App();
        var window = new MainWindow();
        if (window.Content is FrameworkElement content)
            content.LayoutTransform = new ScaleTransform(scale, scale);
        window.MinWidth *= scale;
        window.MinHeight *= scale;
        window.Width = width;
        window.Height = height;
        app.Run(window);
    }
}
