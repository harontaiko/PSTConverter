using PstBuilder.Eml;
using PstBuilder.Messaging;

namespace PSTConverter;

/// <summary>Kinds of problem the person running the tool can fix, so each interface can add its own hint.</summary>
public enum ConversionProblem
{
    MissingFolder,
    NoMail,
    OutputExists,
}

/// <summary>A problem the person running the tool can fix, reported without a stack trace.</summary>
public sealed class ConversionException(ConversionProblem problem, string message) : Exception(message)
{
    public ConversionProblem Problem { get; } = problem;
}

/// <summary>A mail file that couldn't be read, and why.</summary>
public sealed record SkippedFile(string RelativePath, string Reason);

/// <summary>Outcome of a conversion. Very large exports are split into numbered .pst files.</summary>
public sealed record ConversionResult(int Added, IReadOnlyList<SkippedFile> Skipped, IReadOnlyList<string> OutputFiles);

/// <summary>One file handled during a conversion; <see cref="Skipped"/> is set when it couldn't be read.</summary>
public sealed record ConversionProgress(int Done, int Total, string RelativePath, SkippedFile? Skipped = null);

/// <summary>Reads .eml and .msg files from a folder and writes them into a new Unicode .pst file.</summary>
public sealed class PstConverter(IProgress<ConversionProgress>? progress = null)
{
    private static readonly string[] SupportedExtensions = [".eml", ".msg"];

    public ConversionResult Convert(ConverterOptions options, CancellationToken cancellationToken = default)
    {
        if (!Directory.Exists(options.InputDirectory))
        {
            throw new ConversionException(ConversionProblem.MissingFolder, $"The folder {options.InputDirectory} doesn't exist. Check the path and try again.");
        }

        var files = FindMessages(options);
        if (files.Count == 0)
        {
            throw new ConversionException(ConversionProblem.NoMail, $"There are no .eml or .msg files in {options.InputDirectory}.");
        }

        if (File.Exists(options.OutputFile))
        {
            if (!options.Overwrite)
            {
                throw new ConversionException(ConversionProblem.OutputExists, $"{options.OutputFile} already exists.");
            }

            File.Delete(options.OutputFile);
        }

        var outputDirectory = Path.GetDirectoryName(options.OutputFile) ?? Directory.GetCurrentDirectory();
        Directory.CreateDirectory(outputDirectory);

        var rootFolder = CleanFolderName(options.FolderName, allowNesting: true);
        var skipped = new List<SkippedFile>();
        var added = 0;
        PstExportResult result;

        try
        {
            using var session = PstExportSession.Create(options.OutputFile, storeDisplayName: options.FolderName);
            for (var i = 0; i < files.Count; i++)
            {
                cancellationToken.ThrowIfCancellationRequested();
                var relative = Path.GetRelativePath(options.InputDirectory, files[i]);

                MessageItem message;
                try
                {
                    message = Load(files[i]);
                }
                catch (Exception ex) when (ex is not OutOfMemoryException)
                {
                    // Malformed mail raises many exception types; one bad file mustn't stop the batch.
                    var skip = new SkippedFile(relative, ex.Message);
                    skipped.Add(skip);
                    progress?.Report(new ConversionProgress(i + 1, files.Count, relative, skip));
                    continue;
                }

                // Outside the try above: a write failure means the .pst itself is broken, so the run stops.
                session.AddMessage(FolderPath(rootFolder, relative), message);
                added++;
                progress?.Report(new ConversionProgress(i + 1, files.Count, relative));
            }

            result = session.Complete();
        }
        catch (OperationCanceledException)
        {
            File.Delete(options.OutputFile);
            throw;
        }

        var outputFiles = result.Parts.Select(p => Path.GetFullPath(p.Name, outputDirectory)).ToList();
        return new ConversionResult(added, skipped, outputFiles.Count > 0 ? outputFiles : [options.OutputFile]);
    }

    private static List<string> FindMessages(ConverterOptions options)
    {
        var search = options.Recursive ? SearchOption.AllDirectories : SearchOption.TopDirectoryOnly;
        return Directory
            .EnumerateFiles(options.InputDirectory, "*", search)
            .Where(f => SupportedExtensions.Contains(Path.GetExtension(f), StringComparer.OrdinalIgnoreCase))
            .Order(StringComparer.Ordinal)
            .ToList();
    }

    private static MessageItem Load(string path) =>
        Path.GetExtension(path).Equals(".msg", StringComparison.OrdinalIgnoreCase)
            ? MsgMapper.ToMessageItem(path)
            : EmlMapper.ToMessageItem(File.ReadAllBytes(path), null, null, null);

    private static string FolderPath(string rootFolder, string relativeFile)
    {
        var directory = Path.GetDirectoryName(relativeFile);
        if (string.IsNullOrEmpty(directory))
        {
            return rootFolder;
        }

        var parts = directory.Split(Path.DirectorySeparatorChar).Select(p => CleanFolderName(p, allowNesting: false));
        return string.Join('/', [rootFolder, .. parts]);
    }

    // PstBuilder splits folder paths on "/" and "\". A chosen folder name may nest on purpose
    // ("Archive/2024"), but a directory on disk is always one folder, so its separators are replaced.
    private static string CleanFolderName(string name, bool allowNesting)
    {
        var cleaned = allowNesting
            ? string.Join('/', name.Split(['/', '\\'], StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries))
            : name.Replace('/', '_').Replace('\\', '_').Trim();
        return cleaned.Length == 0 ? "Imported mail" : cleaned;
    }
}
