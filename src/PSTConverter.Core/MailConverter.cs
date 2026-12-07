namespace PSTConverter;

public enum ConversionProblem
{
    MissingFolder,
    NoMail,
    OutputExists,
}

public sealed class ConversionException(ConversionProblem problem, string message) : Exception(message)
{
    public ConversionProblem Problem { get; } = problem;
}

public sealed record SkippedFile(string RelativePath, string Reason);

public sealed record FolderReport(string Folder, int Found, int Saved)
{
    public int Skipped => Found - Saved;
}

public sealed record ConversionResult(
    int Added,
    IReadOnlyList<SkippedFile> Skipped,
    IReadOnlyList<string> OutputFiles,
    IReadOnlyList<FolderReport> Folders);

public sealed record ConversionProgress(int Done, int Total, string RelativePath, SkippedFile? Skipped = null);

/// <summary>Runs a conversion and reports progress and per-folder results.</summary>
public sealed class MailConverter(IProgress<ConversionProgress>? progress = null)
{
    public ConversionResult Convert(ConverterOptions options, CancellationToken cancellationToken = default)
    {
        var folders = MailboxScanner.Scan(options.InputDirectory, options.Recursive)
            .SelfAndDescendants()
            .Where(f => f.Files.Count > 0 && (options.IncludedFolders?.Contains(f.RelativePath) ?? true))
            .ToList();

        var total = folders.Sum(f => f.Files.Count);
        if (total == 0)
        {
            throw new ConversionException(ConversionProblem.NoMail, $"There are no .eml, .msg, .vcf or .ics files to convert in {options.InputDirectory}.");
        }

        PrepareOutput(options);

        var skipped = new List<SkippedFile>();
        var reports = new List<FolderReport>();
        var done = 0;
        var added = 0;
        IReadOnlyList<string> outputs;

        using (var writer = OutputWriter.Create(options))
        {
            try
            {
                foreach (var folder in folders)
                {
                    var saved = 0;
                    foreach (var file in folder.Files)
                    {
                        cancellationToken.ThrowIfCancellationRequested();
                        done++;
                        try
                        {
                            writer.Add(folder, file);
                            saved++;
                            progress?.Report(new ConversionProgress(done, total, file.RelativePath));
                        }
                        catch (UnreadableMailException ex)
                        {
                            var skip = new SkippedFile(file.RelativePath, ex.Message);
                            skipped.Add(skip);
                            progress?.Report(new ConversionProgress(done, total, file.RelativePath, skip));
                        }
                    }

                    added += saved;
                    var name = folder.RelativePath.Length == 0 ? options.FolderName : $"{options.FolderName}/{folder.RelativePath}";
                    reports.Add(new FolderReport(name, folder.Files.Count, saved));
                }

                outputs = writer.Complete();
            }
            catch (OperationCanceledException)
            {
                writer.Abort();
                throw;
            }
        }

        return new ConversionResult(added, skipped, outputs, reports);
    }

    private static void PrepareOutput(ConverterOptions options)
    {
        if (options.Format.IsSingleFile())
        {
            if (Directory.Exists(options.OutputPath))
            {
                throw new ConversionException(ConversionProblem.OutputExists, $"{options.OutputPath} is a folder. Choose a file name ending in .pst.");
            }

            if (File.Exists(options.OutputPath))
            {
                if (!options.Overwrite)
                {
                    throw new ConversionException(ConversionProblem.OutputExists, $"{options.OutputPath} already exists.");
                }

                File.Delete(options.OutputPath);
            }

            Directory.CreateDirectory(Path.GetDirectoryName(options.OutputPath) ?? Directory.GetCurrentDirectory());
            return;
        }

        if (File.Exists(options.OutputPath))
        {
            throw new ConversionException(ConversionProblem.OutputExists, $"{options.OutputPath} is a file. Choose a folder to save into.");
        }

        if (Directory.Exists(options.OutputPath) && Directory.EnumerateFileSystemEntries(options.OutputPath).Any() && !options.Overwrite)
        {
            throw new ConversionException(ConversionProblem.OutputExists, $"{options.OutputPath} already has files in it.");
        }
    }
}
