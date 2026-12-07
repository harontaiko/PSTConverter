namespace PSTConverter;

/// <summary>What to convert and where to write it, shared by the command line and the desktop app.</summary>
public sealed record ConverterOptions
{
    private const string FallbackName = "Imported mail";

    public required string InputDirectory { get; init; }

    public required string OutputFile { get; init; }

    /// <summary>Top-level folder in the .pst. A "/" in the name creates nested folders.</summary>
    public required string FolderName { get; init; }

    /// <summary>Include subfolders, recreating them as folders in the .pst.</summary>
    public bool Recursive { get; init; }

    public bool Overwrite { get; init; }

    public bool Quiet { get; init; }

    /// <summary>Options for a folder with the usual defaults: the .pst sits next to it and shares its name.</summary>
    public static ConverterOptions ForFolder(string inputDirectory)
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
            OutputFile = Path.Combine(Path.GetDirectoryName(input) ?? input, name + ".pst"),
            FolderName = name,
        };
    }
}
