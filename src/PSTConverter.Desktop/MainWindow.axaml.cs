using Avalonia.Controls;
using Avalonia.Input;
using Avalonia.Input.Platform;
using Avalonia.Interactivity;
using Avalonia.Platform.Storage;

namespace PSTConverter.Desktop;

/// <summary>Connects menus, buttons and pickers to MainViewModel.</summary>
public sealed partial class MainWindow : Window
{
    public MainWindow() => InitializeComponent();

    private MainViewModel ViewModel => (MainViewModel)DataContext!;

    private async void ChooseFolder(object? sender, RoutedEventArgs e)
    {
        if (await PickFolder("Choose the folder with your emails") is { } path)
        {
            await ViewModel.OpenFolderAsync(path);
        }
    }

    private async void InputKeyDown(object? sender, KeyEventArgs e)
    {
        if (e.Key == Key.Enter)
        {
            e.Handled = true;
            await ViewModel.OpenFolderAsync(ViewModel.InputFolder);
        }
    }

    private async void ChooseOutput(object? sender, RoutedEventArgs e)
    {
        if (!ViewModel.IsPst)
        {
            if (await PickFolder("Choose where to save the files") is { } folder)
            {
                ViewModel.OutputPath = folder;
            }

            return;
        }

        var file = await StorageProvider.SaveFilePickerAsync(new FilePickerSaveOptions
        {
            Title = "Save the .pst file as",
            SuggestedFileName = Path.GetFileName(ViewModel.OutputPath),
            DefaultExtension = "pst",
            FileTypeChoices = [new FilePickerFileType("Outlook data file") { Patterns = ["*.pst"] }],
        });

        if (file?.TryGetLocalPath() is { } path)
        {
            ViewModel.OutputPath = path;
        }
    }

    private async Task<string?> PickFolder(string title)
    {
        var folders = await StorageProvider.OpenFolderPickerAsync(new FolderPickerOpenOptions { Title = title, AllowMultiple = false });
        return folders.Count > 0 ? folders[0].TryGetLocalPath() : null;
    }

    private async void Convert(object? sender, RoutedEventArgs e) => await ViewModel.ConvertAsync();

    private void Cancel(object? sender, RoutedEventArgs e) => ViewModel.Cancel();

    private void ShowInFolder(object? sender, RoutedEventArgs e) => ViewModel.ShowResultFolder();

    private void Exit(object? sender, RoutedEventArgs e) => Close();

    private void TickAll(object? sender, RoutedEventArgs e) => ViewModel.SetAllFolders(true);

    private void UntickAll(object? sender, RoutedEventArgs e) => ViewModel.SetAllFolders(false);

    private async void CopyEmail(object? sender, RoutedEventArgs e)
    {
        if (ViewModel.HasPreview && Clipboard is { } clipboard)
        {
            await clipboard.SetTextAsync(ViewModel.PreviewText);
        }
    }

    private void ClearResults(object? sender, RoutedEventArgs e) => ViewModel.ClearResults();

    private async void OpenHelp(object? sender, RoutedEventArgs e) => await Launcher.LaunchUriAsync(new Uri(AppInfo.HelpPage));

    private async void ReportProblem(object? sender, RoutedEventArgs e) => await Launcher.LaunchUriAsync(new Uri(AppInfo.ReportProblemPage));

    private async void OpenReleases(object? sender, RoutedEventArgs e) => await Launcher.LaunchUriAsync(new Uri(AppInfo.ReleasesPage));

    private async void ShowAbout(object? sender, RoutedEventArgs e) => await new AboutWindow().ShowDialog(this);
}
