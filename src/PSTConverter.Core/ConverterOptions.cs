namespace PSTConverter;

/// <summary>What to convert and where to write it, shared by the command line and the desktop app.</summary>
public sealed record ConverterOptions
{
    private const string FallbackName = "Imported mail";

    public required string InputDirectory { get; init; }

    /// <summary>The .pst file for <see cref="OutputFormat.Pst"/>; otherwise the folder the files go into.</summary>
    public required string OutputPath { get; init; }

    /// <summary>Top-level folder in the .pst or .mbox. A "/" in the name creates nested folders.</summary>
    public required string FolderName { get; init; }

    public OutputFormat Format { get; init; } = OutputFormat.Pst;

    /// <summary>Include subfolders, recreating them as folders in the output.</summary>
    public bool Recursive { get; init; }

    public bool Overwrite { get; init; }

    public bool Quiet { get; init; }

    /// <summary>Start a new numbered .pst once a file reaches this size. Null keeps one file up to the format's limit.</summary>
    public long? SplitSizeBytes { get; init; }

    /// <summary>Folders to convert, as paths relative to the input ("" is the input folder itself). Null converts all.</summary>
    public IReadOnlySet<string>? IncludedFolders { get; init; }

    /// <summary>Options for a folder with the usual defaults: the output sits next to it and shares its name.</summary>
    public static ConverterOptions ForFolder(string inputDirectory, OutputFormat format = OutputFormat.Pst)
    {
        var input = Path.TrimEndingDirectorySeparator(Path.GetFullPath(inputDirectory));
        var name = Path.GetFileName(input);
        if (string.IsNullOrEmpty(name))
        {
            name = FallbackName;
        }

        return new ConverterOptions
        {
            InputDirectory = input,
            OutputPath = DefaultOutputPath(input, name, format),
            FolderName = name,
            Format = format,
        };
    }

    public static string DefaultOutputPath(string inputDirectory, OutputFormat format)
    {
        var input = Path.TrimEndingDirectorySeparator(Path.GetFullPath(inputDirectory));
        var name = Path.GetFileName(input);
        return DefaultOutputPath(input, string.IsNullOrEmpty(name) ? FallbackName : name, format);
    }

    private static string DefaultOutputPath(string input, string name, OutputFormat format)
    {
        var parent = Path.GetDirectoryName(input) ?? input;
        return format.IsSingleFile()
            ? Path.Combine(parent, name + ".pst")
            : Path.Combine(parent, $"{name}-{format.CommandName()}");
    }
}
