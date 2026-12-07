namespace PSTConverter;

public enum MailKind
{
    Email,
    Contact,
    Calendar,
}

public sealed record MailFile(string FullPath, string RelativePath, MailKind Kind)
{
    public string Name => Path.GetFileName(FullPath);
}

public sealed class MailFolder(string name, string relativePath, IReadOnlyList<MailFile> files, IReadOnlyList<MailFolder> children)
{
    public string Name { get; } = name;

    public string RelativePath { get; } = relativePath;

    public IReadOnlyList<MailFile> Files { get; } = files;

    public IReadOnlyList<MailFolder> Children { get; } = children;

    public int TotalCount => Files.Count + Children.Sum(c => c.TotalCount);

    public IEnumerable<MailFolder> SelfAndDescendants()
    {
        yield return this;
        foreach (var descendant in Children.SelectMany(c => c.SelfAndDescendants()))
        {
            yield return descendant;
        }
    }
}

/// <summary>Scans a folder tree for .eml, .msg, .vcf and .ics files.</summary>
public static class MailboxScanner
{
    private static readonly Dictionary<string, MailKind> Kinds = new(StringComparer.OrdinalIgnoreCase)
    {
        [".eml"] = MailKind.Email,
        [".msg"] = MailKind.Email,
        [".vcf"] = MailKind.Contact,
        [".ics"] = MailKind.Calendar,
    };

    public static IReadOnlyCollection<string> Extensions => Kinds.Keys;

    public static bool TryGetKind(string path, out MailKind kind) => Kinds.TryGetValue(Path.GetExtension(path), out kind);

    public static MailFolder Scan(string directory, bool recursive = true)
    {
        var root = Path.TrimEndingDirectorySeparator(Path.GetFullPath(directory));
        if (!Directory.Exists(root))
        {
            throw new ConversionException(ConversionProblem.MissingFolder, $"The folder {root} doesn't exist. Check the path and try again.");
        }

        return ScanFolder(root, root, recursive);
    }

    public static IReadOnlySet<string> Expand(MailFolder root, IEnumerable<string> folders)
    {
        var all = root.SelfAndDescendants().ToDictionary(f => f.RelativePath, StringComparer.OrdinalIgnoreCase);
        var selected = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (var name in folders)
        {
            var key = string.Join('/', name.Split(['/', '\\'], StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries));
            if (!all.TryGetValue(key, out var folder))
            {
                throw new ConversionException(ConversionProblem.MissingFolder, $"There's no folder \"{name}\" with mail in {root.Name}.");
            }

            selected.UnionWith(folder.SelfAndDescendants().Select(f => f.RelativePath));
        }

        return selected;
    }

    private static MailFolder ScanFolder(string root, string directory, bool recursive)
    {
        var relative = Path.GetRelativePath(root, directory);
        relative = relative == "." ? string.Empty : relative.Replace(Path.DirectorySeparatorChar, '/');
        var options = new EnumerationOptions { IgnoreInaccessible = true, AttributesToSkip = FileAttributes.Hidden | FileAttributes.System };

        var files = Directory.EnumerateFiles(directory, "*", options)
            .Where(f => Kinds.ContainsKey(Path.GetExtension(f)))
            .Order(StringComparer.Ordinal)
            .Select(f => new MailFile(f, Path.GetRelativePath(root, f), Kinds[Path.GetExtension(f)]))
            .ToList();

        var children = recursive
            ? Directory.EnumerateDirectories(directory, "*", options)
                .Order(StringComparer.Ordinal)
                .Select(d => ScanFolder(root, d, recursive))
                .Where(c => c.TotalCount > 0)
                .ToList()
            : [];

        return new MailFolder(Path.GetFileName(directory), relative, files, children);
    }
}
