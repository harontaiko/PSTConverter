namespace PSTConverter;

internal sealed class UnreadableMailException(string message, Exception? inner = null) : Exception(message, inner);

/// <summary>Base for format writers: create, add, complete or abort.</summary>
internal abstract class OutputWriter : IDisposable
{
    public static OutputWriter Create(ConverterOptions options) =>
        options.Format == OutputFormat.Pst ? new PstOutputWriter(options) : new FileOutputWriter(options);

    public abstract void Add(MailFolder folder, MailFile file);

    public abstract IReadOnlyList<string> Complete();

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

    protected static (string[] Top, string[] Below) Segments(string folderName, string relativePath)
    {
        var top = folderName.Split(['/', '\\'], StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries).Select(Clean).ToArray();
        var rest = relativePath.Split('/', StringSplitOptions.RemoveEmptyEntries).Select(Clean).ToArray();
        return (top.Length == 0 ? ["Imported mail"] : top, rest);
    }

    private static string Clean(string segment)
    {
        var invalid = Path.GetInvalidFileNameChars().Concat(['/', '\\', ':', '*', '?', '"', '<', '>', '|']).ToHashSet();
        var cleaned = new string(segment.Select(c => invalid.Contains(c) ? '_' : c).ToArray()).Trim().TrimEnd('.');
        return cleaned.Length == 0 ? "_" : cleaned;
    }
}
