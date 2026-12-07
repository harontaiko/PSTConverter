using Avalonia.Controls;
using Avalonia.Interactivity;
using Avalonia.Platform.Storage;

namespace PSTConverter.Desktop;

/// <summary>Main window: connects buttons and the system file pickers to <see cref="MainViewModel"/>.</summary>
public sealed partial class MainWindow : Window
{
    public MainWindow() => InitializeComponent();

    private MainViewModel ViewModel => (MainViewModel)DataContext!;

    private async void BrowseInput(object? sender, RoutedEventArgs e)
    {
        var folders = await StorageProvider.OpenFolderPickerAsync(new FolderPickerOpenOptions
        {
            Title = "Choose the folder with your emails",
            AllowMultiple = false,
        });

        if (folders.Count > 0 && folders[0].TryGetLocalPath() is { } path)
        {
            ViewModel.InputFolder = path;
        }
    }

    private async void BrowseOutput(object? sender, RoutedEventArgs e)
    {
        var file = await StorageProvider.SaveFilePickerAsync(new FilePickerSaveOptions
        {
            Title = "Save the .pst file as",
            SuggestedFileName = Path.GetFileName(ViewModel.OutputFile),
            DefaultExtension = "pst",
            FileTypeChoices = [new FilePickerFileType("Outlook data file") { Patterns = ["*.pst"] }],
        });

        if (file?.TryGetLocalPath() is { } path)
        {
            ViewModel.OutputFile = path;
        }
    }

    private async void Convert(object? sender, RoutedEventArgs e) => await ViewModel.ConvertAsync();

    private void Cancel(object? sender, RoutedEventArgs e) => ViewModel.Cancel();

    private void ShowInFolder(object? sender, RoutedEventArgs e) => ViewModel.ShowResultFolder();
}
