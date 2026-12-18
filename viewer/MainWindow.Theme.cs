using System.IO;
using System.Security;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Interop;
using System.Windows.Media;
using ExcelViewer.Controls;
using Microsoft.Win32;

namespace ExcelViewer;

internal enum ViewerTheme { System, Light, Dark }

public partial class MainWindow
{
    private ViewerTheme _preference;
    private bool? _dark;
    private ResourceDictionary? _darkBrushes;

    private static string ThemeFile => Path.Combine(TempWorkspace.Root, "theme.txt");

    private static ViewerTheme ReadTheme()
    {
        try
        {
            if (File.Exists(ThemeFile))
            {
                return File.ReadAllText(ThemeFile).Trim() switch
                {
                    "Dark" => ViewerTheme.Dark,
                    "Light" => ViewerTheme.Light,
                    _ => ViewerTheme.System,
                };
            }
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or SecurityException)
        {
            // 配置目录不可用时仍可正常查看文件。
        }
        return ViewerTheme.System;
    }

    private static bool SystemUsesDarkTheme()
    {
        try
        {
            using var key = Registry.CurrentUser.OpenSubKey(
                @"Software\Microsoft\Windows\CurrentVersion\Themes\Personalize");
            return key?.GetValue("AppsUseLightTheme") is 0;
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or SecurityException)
        {
            return false;
        }
    }

    private void InitializeTheme()
    {
        _preference = ReadTheme();
        ApplyTheme();
        SourceInitialized += (_, _) =>
        {
            if (PresentationSource.FromVisual(this) is HwndSource source)
            {
                source.AddHook(OnThemeMessage);
            }
            ApplyChrome();
        };
        Activated += (_, _) => FollowSystem();
    }

    private IntPtr OnThemeMessage(IntPtr hwnd, int message, IntPtr wParam, IntPtr lParam, ref bool handled)
    {
        const int WmSettingChange = 0x001A;
        const int WmThemeChanged = 0x031A;
        if ((message is WmSettingChange or WmThemeChanged) && _preference == ViewerTheme.System)
        {
            Dispatcher.InvokeAsync(FollowSystem);
        }
        return IntPtr.Zero;
    }

    private void FollowSystem()
    {
        if (_preference == ViewerTheme.System)
        {
            ApplyTheme();
        }
    }

    private void OnThemeClick(object sender, RoutedEventArgs e)
    {
        _preference = sender == MenuThemeLight ? ViewerTheme.Light
            : sender == MenuThemeDark ? ViewerTheme.Dark : ViewerTheme.System;
        ApplyTheme();
        try
        {
            // 保存用户选择，跟随系统时不要把此刻的 Windows 颜色写成固定主题。
            File.WriteAllText(ThemeFile, _preference.ToString());
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or SecurityException)
        {
            MessageBox.Show(this, "主题已切换，但无法保存到用户目录。下次启动将使用原设置。\n" + ex.Message,
                "Excel 查看器", MessageBoxButton.OK, MessageBoxImage.Warning);
        }
    }

    private void ApplyTheme() => ApplyTheme(_preference == ViewerTheme.System && SystemUsesDarkTheme());

    internal void ApplyTheme(bool systemDark)
    {
        MenuThemeLight.IsChecked = _preference == ViewerTheme.Light;
        MenuThemeDark.IsChecked = _preference == ViewerTheme.Dark;
        MenuThemeSystem.IsChecked = _preference == ViewerTheme.System;

        var dark = _preference == ViewerTheme.Dark || (_preference == ViewerTheme.System && systemDark);
        if (_dark == dark)
        {
            return;
        }

        _dark = dark;
        var app = Application.Current;
        // WPF 内置菜单、提示、滚动条等控件由 Fluent 主题统一配色。
#pragma warning disable WPF0001
        app.ThemeMode = dark ? ThemeMode.Dark : ThemeMode.Light;
#pragma warning restore WPF0001
        var dictionaries = Resources.MergedDictionaries;
        if (dark)
        {
            _darkBrushes ??= new ResourceDictionary { Source = new Uri("/ExcelViewer;component/Dark.xaml", UriKind.Relative) };
            dictionaries.Add(_darkBrushes);
        }
        else if (_darkBrushes != null)
        {
            dictionaries.Remove(_darkBrushes);
        }

        foreach (var grid in GridHost.Children.OfType<ExcelGrid>())
        {
            grid.ApplyTheme(dark);
        }

        if (PresentationSource.FromVisual(this) != null)
        {
            ApplyChrome();
        }
    }

    private void ApplyChrome()
    {
        Chrome.Apply(this, _dark == true);
        if (Chrome.MicaApplied)
        {
            ShellRoot.Background = Brushes.Transparent;
        }
        else
        {
            RestoreSolidBase();
        }
    }

    internal void RestoreSolidBase() => ShellRoot.SetResourceReference(Panel.BackgroundProperty, "ChromeBrush");
}
