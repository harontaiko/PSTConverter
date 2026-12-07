namespace PSTConverter;

/// <summary>A file whose content couldn't be read or converted; the conversion skips it and carries on.</summary>
internal sealed class UnreadableMailException(string message, Exception? inner = null) : Exception(message, inner);

/// <summary>Writes converted files in one output format.</summary>
internal abstract class OutputWriter : IDisposable
{
    public static OutputWriter Create(ConverterOptions options) =>
        options.Format == OutputFormat.Pst ? new PstOutputWriter(options) : new FileOutputWriter(options);

    /// <summary>Converts and writes one file. Throws <see cref="UnreadableMailException"/> when the file itself is the problem.</summary>
    public abstract void Add(MailFolder folder, MailFile file);

    /// <summary>Finishes writing and returns the files or folders created.</summary>
    public abstract IReadOnlyList<string> Complete();

    /// <summary>Removes what this run wrote, after a cancel.</summary>
    public abstract void Abort();

    public virtual void Dispose()
    {
    }

    protected static T Read<T>(Func<T> read)
    {
        try
        {
            return read();
        }
        catch (Exception ex) when (ex is not (OutOfMemoryException or OperationCanceledException or UnreadableMailException))
        {
            throw new UnreadableMailException(ex.Message, ex);
        }
    }

    /// <summary>The chosen top-level folder name, and the input folder's path below it, split into clean segments.</summary>
    protected static (string[] Top, string[] Below) Segments(string folderName, string relativePath)
    {
        var top = folderName.Split(['/', '\\'], StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries).Select(Clean).ToArray();
        var rest = relativePath.Split('/', StringSplitOptions.RemoveEmptyEntries).Select(Clean).ToArray();
        return (top.Length == 0 ? ["Imported mail"] : top, rest);
    }

    // A directory name can hold characters that act as separators or are invalid elsewhere, so replace them.
    private static string Clean(string segment)
    {
        var invalid = Path.GetInvalidFileNameChars().Concat(['/', '\\', ':', '*', '?', '"', '<', '>', '|']).ToHashSet();
        var cleaned = new string(segment.Select(c => invalid.Contains(c) ? '_' : c).ToArray()).Trim().TrimEnd('.');
        return cleaned.Length == 0 ? "_" : cleaned;
    }
}
