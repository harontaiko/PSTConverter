namespace PSTConverter.Desktop;

/// <summary>Folder tree node; ticking it ticks every subfolder.</summary>
public sealed class FolderNode : Observable
{
    private bool _isChecked = true;

    public FolderNode(MailFolder folder, Action selectionChanged)
    {
        Folder = folder;
        SelectionChanged = selectionChanged;
        Children = folder.Children.Select(c => new FolderNode(c, selectionChanged)).ToList();
    }

    public MailFolder Folder { get; }

    public IReadOnlyList<FolderNode> Children { get; }

    public string Label => Folder.Children.Count == 0
        ? $"{Folder.Name} ({Folder.Files.Count})"
        : $"{Folder.Name} ({Folder.Files.Count} of {Folder.TotalCount})";

    public bool IsChecked
    {
        get => _isChecked;
        set
        {
            if (!Set(ref _isChecked, value))
            {
                return;
            }

            foreach (var child in Children)
            {
                child.IsChecked = value;
            }

            SelectionChanged();
        }
    }

    private Action SelectionChanged { get; }

    public IEnumerable<FolderNode> SelfAndDescendants() => Children.SelectMany(c => c.SelfAndDescendants()).Prepend(this);
}

public sealed record MessageRow(MailFile File, string Subject, string From, string Date);

public sealed record FormatChoice(OutputFormat Format, string Name);

public sealed record SplitChoice(string Name, long Bytes);
