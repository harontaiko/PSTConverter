using System.ComponentModel;
using System.Diagnostics;
using System.Runtime.CompilerServices;

namespace PSTConverter.Desktop;

/// <summary>State and actions of the main window, kept free of UI types so it can be tested without a display.</summary>
public sealed class MainViewModel : INotifyPropertyChanged
{
    private const string ReadyText = "Choose the folder with your emails.";

    private string _inputFolder = string.Empty;
    private string _outputFile = string.Empty;
    private string _folderName = string.Empty;
    private bool _outputCustomised;
    private bool _folderNameCustomised;
    private bool _includeSubfolders;
    private bool _overwrite;
    private bool _isBusy;
    private double _progress;
    private string _status = ReadyText;
    private string _log = string.Empty;
    private string? _resultFolder;
    private CancellationTokenSource? _cancellation;

    public event PropertyChangedEventHandler? PropertyChanged;

    public string InputFolder
    {
        get => _inputFolder;
        set
        {
            if (Set(ref _inputFolder, value))
            {
                ApplyDefaults();
            }
        }
    }

    public string OutputFile
    {
        get => _outputFile;
        set
        {
            if (Set(ref _outputFile, value))
            {
                _outputCustomised = true;
            }
        }
    }

    public string FolderName
    {
        get => _folderName;
        set
        {
            if (Set(ref _folderName, value))
            {
                _folderNameCustomised = true;
            }
        }
    }

    public bool IncludeSubfolders
    {
        get => _includeSubfolders;
        set => Set(ref _includeSubfolders, value);
    }

    public bool Overwrite
    {
        get => _overwrite;
        set => Set(ref _overwrite, value);
    }

    public bool IsBusy
    {
        get => _isBusy;
        private set
        {
            if (Set(ref _isBusy, value))
            {
                OnPropertyChanged(nameof(IsIdle));
                OnPropertyChanged(nameof(CanConvert));
            }
        }
    }

    public bool IsIdle => !_isBusy;

    public bool CanConvert =>
        !_isBusy && !string.IsNullOrWhiteSpace(_inputFolder) && !string.IsNullOrWhiteSpace(_outputFile) && !string.IsNullOrWhiteSpace(_folderName);

    public double Progress
    {
        get => _progress;
        private set => Set(ref _progress, value);
    }

    public string Status
    {
        get => _status;
        private set => Set(ref _status, value);
    }

    /// <summary>Files that were skipped, one per line; empty when none were.</summary>
    public string Log
    {
        get => _log;
        private set
        {
            if (Set(ref _log, value))
            {
                OnPropertyChanged(nameof(HasLog));
            }
        }
    }

    public bool HasLog => _log.Length > 0;

    public string? ResultFolder
    {
        get => _resultFolder;
        private set
        {
            if (Set(ref _resultFolder, value))
            {
                OnPropertyChanged(nameof(HasResult));
            }
        }
    }

    public bool HasResult => _resultFolder is not null;

    public async Task ConvertAsync()
    {
        if (!CanConvert)
        {
            return;
        }

        var options = new ConverterOptions
        {
            InputDirectory = Path.GetFullPath(_inputFolder.Trim()),
            OutputFile = Path.GetFullPath(_outputFile.Trim()),
            FolderName = _folderName.Trim(),
            Recursive = _includeSubfolders,
            Overwrite = _overwrite,
        };

        using var cancellation = new CancellationTokenSource();
        _cancellation = cancellation;
        IsBusy = true;
        Progress = 0;
        Log = string.Empty;
        ResultFolder = null;
        Status = "Converting…";

        var progress = new Progress<ConversionProgress>(p =>
        {
            if (_isBusy)
            {
                Progress = 100.0 * p.Done / p.Total;
                Status = $"Converting {p.Done} of {p.Total}: {p.RelativePath}";
            }
        });

        try
        {
            var result = await Task.Run(() => new PstConverter(progress).Convert(options, cancellation.Token), cancellation.Token);
            Progress = 100;
            Log = string.Join(Environment.NewLine, result.Skipped.Select(s => $"Skipped {s.RelativePath}: {s.Reason}"));
            ResultFolder = Path.GetDirectoryName(result.OutputFiles[0]);
            Status = Summary(result);
        }
        catch (ConversionException ex)
        {
            Status = ex.Problem switch
            {
                ConversionProblem.NoMail when !options.Recursive => $"{ex.Message} Tick \"Include subfolders\" to look deeper.",
                ConversionProblem.OutputExists => $"{ex.Message} Choose another name, or tick \"Replace the file if it already exists\".",
                _ => ex.Message,
            };
        }
        catch (OperationCanceledException)
        {
            Progress = 0;
            Status = "Cancelled. No .pst file was saved.";
        }
        catch (UnauthorizedAccessException ex)
        {
            Status = $"We don't have permission to read or write a file: {ex.Message}";
        }
        catch (IOException ex)
        {
            Status = $"We couldn't write {options.OutputFile}: {ex.Message} Close it in Outlook if it's open, then try again.";
        }
        finally
        {
            _cancellation = null;
            IsBusy = false;
        }
    }

    public void Cancel() => _cancellation?.Cancel();

    public void ShowResultFolder()
    {
        if (_resultFolder is not null)
        {
            Process.Start(new ProcessStartInfo(_resultFolder) { UseShellExecute = true });
        }
    }

    private static string Summary(ConversionResult result)
    {
        var added = result.Added == 1 ? "1 message" : $"{result.Added} messages";
        var where = result.OutputFiles.Count == 1
            ? $"to {result.OutputFiles[0]}"
            : $"across {result.OutputFiles.Count} files, because that's too much for one .pst";
        var skipped = result.Skipped.Count switch
        {
            0 => string.Empty,
            1 => " 1 file couldn't be read; see the list below.",
            var n => $" {n} files couldn't be read; see the list below.",
        };
        return $"Done. Added {added} {where}.{skipped}";
    }

    private void ApplyDefaults()
    {
        if (string.IsNullOrWhiteSpace(_inputFolder))
        {
            return;
        }

        var defaults = ConverterOptions.ForFolder(_inputFolder.Trim());
        if (!_outputCustomised)
        {
            Set(ref _outputFile, defaults.OutputFile, nameof(OutputFile));
        }

        if (!_folderNameCustomised)
        {
            Set(ref _folderName, defaults.FolderName, nameof(FolderName));
        }

        OnPropertyChanged(nameof(CanConvert));
    }

    private bool Set<T>(ref T field, T value, [CallerMemberName] string? name = null)
    {
        if (EqualityComparer<T>.Default.Equals(field, value))
        {
            return false;
        }

        field = value;
        OnPropertyChanged(name);
        if (name is nameof(InputFolder) or nameof(OutputFile) or nameof(FolderName))
        {
            OnPropertyChanged(nameof(CanConvert));
        }

        return true;
    }

    private void OnPropertyChanged(string? name) => PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(name));
}
