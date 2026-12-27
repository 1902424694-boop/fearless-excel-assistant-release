using System.Globalization;
using System.Windows;

namespace Fearless.Desktop;

public partial class App : Application
{
    public App()
    {
        var culture = CultureInfo.GetCultureInfo("zh-CN");
        CultureInfo.CurrentCulture = culture;
        CultureInfo.CurrentUICulture = culture;
    }
}

