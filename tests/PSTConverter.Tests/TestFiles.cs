using System.Text;
using MsgKit;
using XstReader;

namespace PSTConverter.Tests;

/// <summary>A folder under the system temp directory, with helpers that write small mail, contact and calendar files.</summary>
internal sealed class TempDirectory : IDisposable
{
    public TempDirectory()
    {
        Path = Directory.CreateTempSubdirectory("pstconverter-tests-").FullName;
    }

    public string Path { get; }

    public string Combine(params string[] parts) => System.IO.Path.Combine([Path, .. parts]);

    public string WriteEml(string relativePath, string subject, string body = "", (string Name, byte[] Content)? attachment = null)
    {
        var text = new StringBuilder($"""
            From: Sender <sender@example.com>
            To: Recipient <recipient@example.com>
            Subject: {subject}
            Date: Mon, 7 Dec 2026 09:00:00 +0300
            MIME-Version: 1.0

            """);

        var content = $"Body of {subject}.\n{body}";
        if (attachment is { } a)
        {
            text.Append($"""
                Content-Type: multipart/mixed; boundary="b"

                --b
                Content-Type: text/plain; charset=utf-8

                {content}
                --b
                Content-Type: application/octet-stream; name="{a.Name}"
                Content-Disposition: attachment; filename="{a.Name}"
                Content-Transfer-Encoding: base64

                {Convert.ToBase64String(a.Content, Base64FormattingOptions.InsertLineBreaks)}
                --b--

                """);
        }
        else
        {
            text.Append($"Content-Type: text/plain; charset=utf-8\n\n{content}\n");
        }

        return WriteFile(relativePath, text.ToString().ReplaceLineEndings("\r\n"));
    }

    /// <summary>An HTML email whose body shows an inline image by content ID.</summary>
    public string WriteHtmlEml(string relativePath, string subject) =>
        WriteFile(relativePath, $"""
            From: Sender <sender@example.com>
            To: Recipient <recipient@example.com>
            Subject: {subject}
            Date: Mon, 7 Dec 2026 09:00:00 +0300
            MIME-Version: 1.0
            Content-Type: multipart/related; boundary="r"

            --r
            Content-Type: text/html; charset=utf-8

            <html><body><p>Hello <b>there</b></p><img src="cid:logo@example"></body></html>
            --r
            Content-Type: image/png; name="logo.png"
            Content-ID: <logo@example>
            Content-Transfer-Encoding: base64

            {Convert.ToBase64String([0x89, 0x50, 0x4E, 0x47])}
            --r--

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

    public string WriteVcf(string relativePath, params string[] names) =>
        WriteFile(relativePath, string.Concat(names.Select(n => $"BEGIN:VCARD\r\nVERSION:3.0\r\nFN:{n}\r\nN:{n};;;;\r\nEMAIL:{n.Replace(' ', '.').ToLowerInvariant()}@example.com\r\nEND:VCARD\r\n")));

    public string WriteIcs(string relativePath, string eventSummary, string? taskSummary = null) =>
        WriteFile(relativePath, "BEGIN:VCALENDAR\r\nVERSION:2.0\r\nPRODID:-//Tests//EN\r\n"
            + "BEGIN:VTIMEZONE\r\nTZID:Africa/Nairobi\r\nBEGIN:STANDARD\r\nDTSTART:19700101T000000\r\nTZOFFSETFROM:+0300\r\nTZOFFSETTO:+0300\r\nEND:STANDARD\r\nEND:VTIMEZONE\r\n"
            + $"BEGIN:VEVENT\r\nUID:e1\r\nDTSTART;TZID=Africa/Nairobi:20261210T090000\r\nDTEND;TZID=Africa/Nairobi:20261210T100000\r\nSUMMARY:{eventSummary}\r\n"
            + "BEGIN:VALARM\r\nACTION:DISPLAY\r\nTRIGGER:-PT15M\r\nEND:VALARM\r\nEND:VEVENT\r\n"
            + (taskSummary is null ? string.Empty : $"BEGIN:VTODO\r\nUID:t1\r\nDUE:20261212T170000Z\r\nSUMMARY:{taskSummary}\r\nEND:VTODO\r\n")
            + "END:VCALENDAR\r\n");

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
    // XstReader re-reads the file on a background thread after Dispose. Reading a copy that lives until the
    // test process exits stops that thread failing when a test deletes its temp folder.
    private static readonly string ReadCopies = CreateReadCopies();

    /// <summary>Folder paths below <paramref name="rootName"/> with item counts, as "Imported=2", "Imported/Sub=1".</summary>
    public static IReadOnlyList<string> Describe(string pstPath, string rootName = "Imported")
    {
        using var file = Open(pstPath);
        var lines = new List<string>();
        Walk(Find(file.RootFolder, rootName), rootName, lines);
        return lines.Order(StringComparer.Ordinal).ToList();
    }

    public static IReadOnlyList<PstMessage> Messages(string pstPath, string rootName = "Imported")
    {
        using var file = Open(pstPath);
        var messages = new List<PstMessage>();
        Collect(Find(file.RootFolder, rootName), rootName, messages);
        return messages;
    }

    private static XstFile Open(string pstPath)
    {
        var copy = System.IO.Path.Combine(ReadCopies, $"{Guid.NewGuid():N}.pst");
        File.Copy(pstPath, copy);
        return new XstFile(copy);
    }

    private static string CreateReadCopies()
    {
        var directory = Directory.CreateTempSubdirectory("pstconverter-read-").FullName;
        AppDomain.CurrentDomain.ProcessExit += (_, _) =>
        {
            try
            {
                Directory.Delete(directory, recursive: true);
            }
            catch (IOException)
            {
                // Still open on Windows while the reader's thread finishes; the OS cleans temp folders.
            }
        };
        return directory;
    }

    private static XstFolder Find(XstFolder folder, string name) =>
        TryFind(folder, name) ?? throw new InvalidOperationException($"No folder named {name} in the .pst.");

    private static XstFolder? TryFind(XstFolder folder, string name) =>
        folder.DisplayName == name ? folder : folder.Folders.Select(child => TryFind(child, name)).FirstOrDefault(f => f is not null);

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
