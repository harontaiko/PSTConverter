using Avalonia.Controls;
using Avalonia.Interactivity;

namespace PSTConverter.Desktop;

/// <summary>About window: version, licence and open-source components.</summary>
public sealed partial class AboutWindow : Window
{
    public AboutWindow()
    {
        InitializeComponent();
        VersionText.Text = $"Version {AppInfo.Version}";
    }

    private async void OpenWebsite(object? sender, RoutedEventArgs e) => await Launcher.LaunchUriAsync(new Uri(AppInfo.Website));

    private void CloseWindow(object? sender, RoutedEventArgs e) => Close();
}
