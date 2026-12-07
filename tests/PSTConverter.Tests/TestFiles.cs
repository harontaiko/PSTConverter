using MsgKit;
using XstReader;

namespace PSTConverter.Tests;

/// <summary>A folder under the system temp directory, with helpers that write small mail files into it.</summary>
internal sealed class TempDirectory : IDisposable
{
    public TempDirectory()
    {
        Path = Directory.CreateTempSubdirectory("pstconverter-tests-").FullName;
    }

    public string Path { get; }

    public string Combine(params string[] parts) => System.IO.Path.Combine([Path, .. parts]);

    public string WriteEml(string relativePath, string subject) =>
        WriteFile(relativePath, $"""
            From: Sender <sender@example.com>
            To: Recipient <recipient@example.com>
            Subject: {subject}
            Date: Mon, 7 Dec 2026 09:00:00 +0300
            MIME-Version: 1.0
            Content-Type: text/plain; charset=utf-8

            Body of {subject}.

            """.ReplaceLineEndings("\r\n"));

    public string WriteMsg(string relativePath, string subject, string attachmentName)
    {
        var path = Prepare(relativePath);
        using var email = new Email(new Sender("alice@example.com", "Alice"), subject);
        email.Recipients.AddTo("bob@example.com", "Bob");
        email.Recipients.AddCc("carol@example.com", "Carol");
        email.BodyText = $"Body of {subject}.";
        email.SentOn = new DateTime(2026, 12, 7, 6, 0, 0, DateTimeKind.Utc);
        using var attachment = new MemoryStream("attached text"u8.ToArray());
        email.Attachments.Add(attachment, attachmentName);
        email.Save(path);
        return path;
    }

    public string WriteFile(string relativePath, string content)
    {
        var path = Prepare(relativePath);
        File.WriteAllText(path, content);
        return path;
    }

    public void Dispose()
    {
        try
        {
            Directory.Delete(Path, recursive: true);
        }
        catch (IOException)
        {
            // A file still held open on Windows shouldn't fail the test; the OS cleans temp folders.
        }
    }

    private string Prepare(string relativePath)
    {
        var path = Combine(relativePath);
        Directory.CreateDirectory(System.IO.Path.GetDirectoryName(path)!);
        return path;
    }
}

/// <summary>A message as read back from a .pst file.</summary>
internal sealed record PstMessage(string Folder, string Subject, string Body, string[] To, string[] Cc, string[] Attachments);

/// <summary>Reads .pst files back with an independent reader, so tests check what Outlook would see.</summary>
internal static class Pst
{
    /// <summary>Folder paths below <paramref name="rootName"/> with message counts, as "Imported=2", "Imported/Sub=1".</summary>
    public static IReadOnlyList<string> Describe(string pstPath, string rootName = "Imported")
    {
        using var file = new XstFile(pstPath);
        var lines = new List<string>();
        Walk(Find(file.RootFolder, rootName), rootName, lines);
        return lines.Order(StringComparer.Ordinal).ToList();
    }

    public static IReadOnlyList<PstMessage> Messages(string pstPath, string rootName = "Imported")
    {
        using var file = new XstFile(pstPath);
        var messages = new List<PstMessage>();
        Collect(Find(file.RootFolder, rootName), rootName, messages);
        return messages;
    }

    private static XstFolder Find(XstFolder folder, string name)
    {
        if (folder.DisplayName == name)
        {
            return folder;
        }

        foreach (var child in folder.Folders)
        {
            if (TryFind(child, name) is { } found)
            {
                return found;
            }
        }

        throw new InvalidOperationException($"No folder named {name} in the .pst.");
    }

    private static XstFolder? TryFind(XstFolder folder, string name)
    {
        if (folder.DisplayName == name)
        {
            return folder;
        }

        return folder.Folders.Select(child => TryFind(child, name)).FirstOrDefault(f => f is not null);
    }

    private static void Walk(XstFolder folder, string path, List<string> lines)
    {
        lines.Add($"{path}={folder.ContentCount}");
        foreach (var sub in folder.Folders)
        {
            Walk(sub, $"{path}/{sub.DisplayName}", lines);
        }
    }

    private static void Collect(XstFolder folder, string path, List<PstMessage> messages)
    {
        foreach (var m in folder.Messages)
        {
            messages.Add(new PstMessage(
                path,
                m.Subject,
                m.Body?.Text ?? string.Empty,
                m.Recipients.To.Select(r => r.Address).ToArray(),
                m.Recipients.Cc.Select(r => r.Address).ToArray(),
                m.Attachments.Select(a => a.LongFileName ?? a.FileName).ToArray()));
        }

        foreach (var sub in folder.Folders)
        {
            Collect(sub, $"{path}/{sub.DisplayName}", messages);
        }
    }
}

/// <summary>Collects progress reports on the converting thread, in order.</summary>
internal sealed class RecordingProgress : IProgress<ConversionProgress>
{
    public List<ConversionProgress> Reports { get; } = [];

    public void Report(ConversionProgress value) => Reports.Add(value);
}
