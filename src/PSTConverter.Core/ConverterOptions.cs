namespace PSTConverter;

/// <summary>Conversion settings shared by the command line and desktop app.</summary>
public sealed record ConverterOptions
{
    private const string FallbackName = "Imported mail";

    public required string InputDirectory { get; init; }

    public required string OutputPath { get; init; }

    public required string FolderName { get; init; }

    public OutputFormat Format { get; init; } = OutputFormat.Pst;

    public bool Recursive { get; init; }

    public bool Overwrite { get; init; }

    public bool Quiet { get; init; }

    public long? SplitSizeBytes { get; init; }

    public IReadOnlySet<string>? IncludedFolders { get; init; }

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
