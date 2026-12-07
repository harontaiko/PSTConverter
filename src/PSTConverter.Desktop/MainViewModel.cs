using System.Collections.ObjectModel;
using System.Diagnostics;
using System.Globalization;

namespace PSTConverter.Desktop;

/// <summary>Main window state and actions, free of UI types for testing.</summary>
public sealed class MainViewModel : Observable
{
    public const int PreviewTab = 0;
    public const int ResultsTab = 1;

    private string _inputFolder = string.Empty;
    private IReadOnlyList<FolderNode> _folders = [];
    private FolderNode? _selectedFolder;
    private IReadOnlyList<MessageRow> _messages = [];
    private MessageRow? _selectedMessage;
    private MailPreview? _preview;
    private string _messagesHint = "Choose a folder to see its emails.";
    private FormatChoice _format;
    private string _outputPath = string.Empty;
    private bool _outputCustomised;
    private string _folderName = string.Empty;
    private bool _folderNameCustomised;
    private bool _split;
    private SplitChoice _splitSize;
    private bool _overwrite;
    private bool _isBusy;
    private double _progress;
    private string _status = "Choose the folder with your emails.";
    private IReadOnlyList<FolderReport> _results = [];
    private string _skipped = string.Empty;
    private string? _resultFolder;
    private int _selectedTab = PreviewTab;
    private CancellationTokenSource? _conversion;
    private CancellationTokenSource? _listLoad;
    private CancellationTokenSource? _previewLoad;

    public MainViewModel()
    {
        _format = Formats[0];
        _splitSize = SplitSizes[1];
    }

    public IReadOnlyList<FormatChoice> Formats { get; } = OutputFormats.All.Select(f => new FormatChoice(f, f.DisplayName())).ToList();

    public IReadOnlyList<SplitChoice> SplitSizes { get; } =
    [
        new("500 MB", 500L << 20),
        new("1 GB", 1L << 30),
        new("2 GB", 2L << 30),
        new("3 GB", 3L << 30),
    ];

    public string InputFolder
    {
        get => _inputFolder;
        set => Set(ref _inputFolder, value);
    }

    public IReadOnlyList<FolderNode> Folders
    {
        get => _folders;
        private set
        {
            if (Set(ref _folders, value))
            {
                OnPropertyChanged(nameof(HasFolders));
            }
        }
    }

    public bool HasFolders => _folders.Count > 0;

    public FolderNode? SelectedFolder
    {
        get => _selectedFolder;
        set
        {
            if (Set(ref _selectedFolder, value))
            {
                MessagesLoading = LoadMessagesAsync(value);
            }
        }
    }

    public IReadOnlyList<MessageRow> Messages
    {
        get => _messages;
        private set
        {
            if (Set(ref _messages, value))
            {
                OnPropertyChanged(nameof(HasMessages));
            }
        }
    }

    public bool HasMessages => _messages.Count > 0;

    internal Task MessagesLoading { get; private set; } = Task.CompletedTask;

    internal Task PreviewLoading { get; private set; } = Task.CompletedTask;

    public string MessagesHint
    {
        get => _messagesHint;
        private set => Set(ref _messagesHint, value);
    }

    public MessageRow? SelectedMessage
    {
        get => _selectedMessage;
        set
        {
            if (Set(ref _selectedMessage, value))
            {
                PreviewLoading = LoadPreviewAsync(value);
            }
        }
    }

    public MailPreview? Preview
    {
        get => _preview;
        private set
        {
            if (Set(ref _preview, value))
            {
                OnPropertyChanged(nameof(HasPreview));
                OnPropertyChanged(nameof(PreviewText));
                OnPropertyChanged(nameof(PreviewDate));
                OnPropertyChanged(nameof(PreviewAttachments));
            }
        }
    }

    public bool HasPreview => _preview is not null;

    public string PreviewText
    {
        get
        {
            if (_preview is not { } p)
            {
                return string.Empty;
            }

            var lines = new List<string> { p.Subject, $"From: {p.From}", $"To: {p.To}" };
            if (!string.IsNullOrEmpty(p.Cc))
            {
                lines.Add($"Cc: {p.Cc}");
            }

            if (PreviewDate.Length > 0)
            {
                lines.Add($"Date: {PreviewDate}");
            }

            if (PreviewAttachments.Length > 0)
            {
                lines.Add($"Attachments: {PreviewAttachments}");
            }

            lines.Add(string.Empty);
            lines.Add(p.Body);
            return string.Join(Environment.NewLine, lines);
        }
    }

    public string PreviewDate => _preview?.Date?.ToString("d MMMM yyyy, HH:mm", CultureInfo.CurrentCulture) ?? string.Empty;

    public string PreviewAttachments => _preview is { Attachments.Count: > 0 } p ? string.Join(", ", p.Attachments) : string.Empty;

    public FormatChoice Format
    {
        get => _format;
        set
        {
            if (Set(ref _format, value))
            {
                OnPropertyChanged(nameof(IsPst));
                OnPropertyChanged(nameof(UsesFolderName));
                OnPropertyChanged(nameof(OutputLabel));
                _outputCustomised = false;
                ApplyDefaultOutput();
            }
        }
    }

    public bool IsPst => _format.Format == OutputFormat.Pst;

    public bool UsesFolderName => _format.Format is OutputFormat.Pst or OutputFormat.Mbox;

    public string OutputLabel => IsPst ? "Save the .pst file as" : "Save the files in this folder";

    public string OutputPath
    {
        get => _outputPath;
        set
        {
            if (Set(ref _outputPath, value))
            {
                _outputCustomised = true;
                OnPropertyChanged(nameof(CanConvert));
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
                OnPropertyChanged(nameof(CanConvert));
            }
        }
    }

    public bool Split
    {
        get => _split;
        set => Set(ref _split, value);
    }

    public SplitChoice SplitSize
    {
        get => _splitSize;
        set => Set(ref _splitSize, value);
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

    public int SelectedCount => _folders.SelectMany(f => f.SelfAndDescendants()).Where(n => n.IsChecked).Sum(n => n.Folder.Files.Count);

    public bool CanConvert =>
        !_isBusy && _folders.Count > 0 && SelectedCount > 0 && !string.IsNullOrWhiteSpace(_outputPath) && !string.IsNullOrWhiteSpace(_folderName);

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

    public IReadOnlyList<FolderReport> Results
    {
        get => _results;
        private set
        {
            if (Set(ref _results, value))
            {
                OnPropertyChanged(nameof(HasResults));
            }
        }
    }

    public string Skipped
    {
        get => _skipped;
        private set
        {
            if (Set(ref _skipped, value))
            {
                OnPropertyChanged(nameof(HasSkipped));
                OnPropertyChanged(nameof(HasResults));
            }
        }
    }

    public bool HasSkipped => _skipped.Length > 0;

    public string? ResultFolder
    {
        get => _resultFolder;
        private set
        {
            if (Set(ref _resultFolder, value))
            {
                OnPropertyChanged(nameof(HasResult));
                OnPropertyChanged(nameof(HasResults));
            }
        }
    }

    public bool HasResult => _resultFolder is not null;

    public bool HasResults => _results.Count > 0 || _skipped.Length > 0 || _resultFolder is not null;

    public int SelectedTab
    {
        get => _selectedTab;
        set => Set(ref _selectedTab, value);
    }

    public async Task OpenFolderAsync(string path)
    {
        if (string.IsNullOrWhiteSpace(path) || _isBusy)
        {
            return;
        }

        InputFolder = path.Trim().Trim('"');
        Status = "Looking for emails…";
        try
        {
            var root = await Task.Run(() => MailboxScanner.Scan(_inputFolder));
            Folders = [new FolderNode(root, SelectionChanged)];
            if (!_outputCustomised || string.IsNullOrWhiteSpace(_outputPath))
            {
                _outputCustomised = false;
                ApplyDefaultOutput();
            }

            SetFolderName(root.Name);
            Status = root.TotalCount == 0
                ? "There are no .eml, .msg, .vcf or .ics files in this folder or its subfolders."
                : $"Found {Plural(root.TotalCount, "file")}. Untick folders you don't want, then convert.";
            SelectedFolder = Folders[0];
        }
        catch (ConversionException ex)
        {
            Folders = [];
            Status = ex.Message;
        }
        catch (UnauthorizedAccessException ex)
        {
            Folders = [];
            Status = $"We don't have permission to read that folder: {ex.Message}";
        }

        OnPropertyChanged(nameof(CanConvert));
    }

    public async Task ConvertAsync()
    {
        if (!CanConvert)
        {
            return;
        }

        var options = new ConverterOptions
        {
            InputDirectory = Path.GetFullPath(_inputFolder),
            OutputPath = Path.GetFullPath(_outputPath.Trim()),
            FolderName = _folderName.Trim(),
            Format = _format.Format,
            Recursive = true,
            Overwrite = _overwrite,
            SplitSizeBytes = IsPst && _split ? _splitSize.Bytes : null,
            IncludedFolders = _folders.SelectMany(f => f.SelfAndDescendants()).Where(n => n.IsChecked).Select(n => n.Folder.RelativePath).ToHashSet(),
        };

        using var cancellation = new CancellationTokenSource();
        _conversion = cancellation;
        IsBusy = true;
        Progress = 0;
        Skipped = string.Empty;
        Results = [];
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
            var result = await Task.Run(() => new MailConverter(progress).Convert(options, cancellation.Token), cancellation.Token);
            Progress = 100;
            Results = result.Folders;
            Skipped = string.Join(Environment.NewLine, result.Skipped.Select(s => $"Skipped {s.RelativePath}: {s.Reason}"));
            ResultFolder = options.Format.IsSingleFile() ? Path.GetDirectoryName(result.OutputFiles[0]) : result.OutputFiles[0];
            Status = Summary(result);
            SelectedTab = ResultsTab;
        }
        catch (ConversionException ex)
        {
            Status = ex.Problem == ConversionProblem.OutputExists
                ? $"{ex.Message} Choose another place, or tick \"Replace existing files\"."
                : ex.Message;
        }
        catch (OperationCanceledException)
        {
            Progress = 0;
            Status = "Cancelled. Nothing was saved.";
        }
        catch (UnauthorizedAccessException ex)
        {
            Status = $"We don't have permission to read or write a file: {ex.Message}";
        }
        catch (IOException ex)
        {
            Status = $"We couldn't save to {options.OutputPath}: {ex.Message} Close it in Outlook if it's open, then try again.";
        }
        finally
        {
            _conversion = null;
            IsBusy = false;
        }
    }

    public void Cancel() => _conversion?.Cancel();

    public void SetAllFolders(bool ticked)
    {
        if (_isBusy)
        {
            return;
        }

        foreach (var root in _folders)
        {
            root.IsChecked = ticked;
        }
    }

    public void ClearResults()
    {
        if (_isBusy || !HasResults)
        {
            return;
        }

        Results = [];
        Skipped = string.Empty;
        ResultFolder = null;
        Progress = 0;
        Status = HasFolders ? "Results cleared. Change your choices and convert again." : "Choose the folder with your emails.";
        SelectedTab = PreviewTab;
    }

    public void ShowResultFolder()
    {
        if (_resultFolder is not null)
        {
            Process.Start(new ProcessStartInfo(_resultFolder) { UseShellExecute = true });
        }
    }

    private async Task LoadMessagesAsync(FolderNode? node)
    {
        _listLoad?.Cancel();
        Messages = [];
        SelectedMessage = null;
        if (node is null)
        {
            return;
        }

        if (node.Folder.Files.Count == 0)
        {
            MessagesHint = "No files directly in this folder. Choose a subfolder to see its emails.";
            return;
        }

        var cancellation = _listLoad = new CancellationTokenSource();
        MessagesHint = "Loading…";
        var files = node.Folder.Files;
        try
        {
            var rows = await Task.Run(() => files.TakeWhile(_ => !cancellation.IsCancellationRequested).Select(Row).ToList(), cancellation.Token);
            if (!cancellation.IsCancellationRequested)
            {
                Messages = rows;
            }
        }
        catch (OperationCanceledException)
        {
        }
    }

    private async Task LoadPreviewAsync(MessageRow? row)
    {
        _previewLoad?.Cancel();
        Preview = null;
        if (row is null)
        {
            return;
        }

        var cancellation = _previewLoad = new CancellationTokenSource();
        MailPreview preview;
        try
        {
            preview = await Task.Run(() => MailReader.Preview(row.File), cancellation.Token);
        }
        catch (OperationCanceledException)
        {
            return;
        }
        catch (Exception ex)
        {
            preview = new MailPreview(string.Empty, string.Empty, string.Empty, row.File.Name, null, $"This file can't be read, so it will be skipped: {ex.Message}", []);
        }

        if (!cancellation.IsCancellationRequested)
        {
            Preview = preview;
        }
    }

    private static MessageRow Row(MailFile file)
    {
        try
        {
            var summary = MailReader.Summarise(file);
            var subject = string.IsNullOrWhiteSpace(summary.Subject) ? "(no subject)" : summary.Subject;
            var date = summary.Date?.ToString("d MMM yyyy HH:mm", CultureInfo.CurrentCulture) ?? string.Empty;
            var from = file.Kind switch
            {
                MailKind.Contact => "Contact",
                MailKind.Calendar => "Calendar",
                _ => summary.From,
            };
            return new MessageRow(file, subject, from, date);
        }
        catch (Exception ex) when (ex is not OutOfMemoryException)
        {
            return new MessageRow(file, file.Name, "Can't be read", string.Empty);
        }
    }

    private void SelectionChanged()
    {
        OnPropertyChanged(nameof(SelectedCount));
        OnPropertyChanged(nameof(CanConvert));
    }

    private void ApplyDefaultOutput()
    {
        if (!_outputCustomised && !string.IsNullOrWhiteSpace(_inputFolder))
        {
            Set(ref _outputPath, ConverterOptions.DefaultOutputPath(_inputFolder, _format.Format), nameof(OutputPath));
            OnPropertyChanged(nameof(CanConvert));
        }
    }

    private void SetFolderName(string name)
    {
        if (!_folderNameCustomised && Set(ref _folderName, name, nameof(FolderName)))
        {
            OnPropertyChanged(nameof(CanConvert));
        }
    }

    private static string Summary(ConversionResult result)
    {
        var where = result.OutputFiles.Count == 1
            ? $"to {result.OutputFiles[0]}"
            : $"across {result.OutputFiles.Count} .pst files";
        var skipped = result.Skipped.Count switch
        {
            0 => string.Empty,
            1 => " 1 file couldn't be read; see Results.",
            var n => $" {n} files couldn't be read; see Results.",
        };
        return $"Done. Saved {Plural(result.Added, "file")} {where}.{skipped}";
    }

    private static string Plural(int count, string noun) => count == 1 ? $"1 {noun}" : $"{count} {noun}s";
}
