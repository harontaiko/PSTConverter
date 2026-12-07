using System.Globalization;
using System.Net;
using System.Text;
using System.Text.RegularExpressions;
using MimeKit;
using MsgKit;

namespace PSTConverter;

/// <summary>Writes each email as an .eml, .msg or .html file, or appends it to one .mbox per folder, mirroring the input folders.</summary>
internal sealed partial class FileOutputWriter(ConverterOptions options) : OutputWriter
{
    private readonly List<string> _created = [];
    private readonly HashSet<string> _usedNames = new(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<string, FileStream> _mailboxes = new(StringComparer.OrdinalIgnoreCase);

    public override void Add(MailFolder folder, MailFile file)
    {
        var (top, rest) = Segments(options.FolderName, folder.RelativePath);
        string[] mailbox = [.. top, .. rest];

        // Files mirror the input folders; mailboxes sit under the chosen folder name, as in a .pst.
        var directory = options.Format == OutputFormat.Mbox
            ? Path.Combine([options.OutputPath, .. mailbox])
            : Path.Combine([options.OutputPath, .. rest]);

        if (file.Kind != MailKind.Email)
        {
            var bytes = Read(() => File.ReadAllBytes(file.FullPath));
            WriteFile(directory, Path.GetFileNameWithoutExtension(file.Name), Path.GetExtension(file.Name), bytes);
            return;
        }

        var sameFormat = Path.GetExtension(file.Name).TrimStart('.').Equals(options.Format.CommandName(), StringComparison.OrdinalIgnoreCase);
        var stem = Path.GetFileNameWithoutExtension(file.Name);

        switch (options.Format)
        {
            case OutputFormat.Eml or OutputFormat.Msg when sameFormat:
                WriteFile(directory, stem, Path.GetExtension(file.Name), Read(() => File.ReadAllBytes(file.FullPath)));
                break;
            case OutputFormat.Eml:
                WriteFile(directory, stem, ".eml", Read(() => ToEml(MailReader.LoadMessage(file.FullPath))));
                break;
            case OutputFormat.Msg:
                WriteFile(directory, stem, ".msg", Read(() => ToMsg(MailReader.LoadMessage(file.FullPath))));
                break;
            case OutputFormat.Html:
                WriteHtml(directory, stem, Read(() => MailReader.LoadMessage(file.FullPath)));
                break;
            case OutputFormat.Mbox:
                var parent = Path.Combine([options.OutputPath, .. mailbox[..^1]]);
                AppendToMailbox(Path.Combine(parent, mailbox[^1] + ".mbox"), Read(() => ToMboxEntry(MailReader.LoadMessage(file.FullPath))));
                break;
        }
    }

    public override IReadOnlyList<string> Complete()
    {
        CloseMailboxes();
        return [options.OutputPath];
    }

    public override void Abort()
    {
        CloseMailboxes();
        foreach (var path in Enumerable.Reverse(_created))
        {
            if (File.Exists(path))
            {
                File.Delete(path);
            }
            else if (Directory.Exists(path) && !Directory.EnumerateFileSystemEntries(path).Any())
            {
                Directory.Delete(path);
            }
        }
    }

    public override void Dispose() => CloseMailboxes();

    private static byte[] ToEml(MimeMessage message)
    {
        using var buffer = new MemoryStream();
        message.WriteTo(buffer);
        return buffer.ToArray();
    }

    private static byte[] ToMsg(MimeMessage message)
    {
        var from = message.From.Mailboxes.FirstOrDefault();
        using var email = new Email(new Sender(from?.Address ?? string.Empty, from?.Name ?? from?.Address ?? string.Empty), message.Subject ?? string.Empty);

        foreach (var to in message.To.Mailboxes)
        {
            email.Recipients.AddTo(to.Address, to.Name);
        }

        foreach (var cc in message.Cc.Mailboxes)
        {
            email.Recipients.AddCc(cc.Address, cc.Name);
        }

        foreach (var bcc in message.Bcc.Mailboxes)
        {
            email.Recipients.AddBcc(bcc.Address, bcc.Name);
        }

        email.BodyText = message.TextBody;
        email.BodyHtml = message.HtmlBody;
        if (message.Date != DateTimeOffset.MinValue)
        {
            email.SentOn = message.Date.UtcDateTime;
            email.ReceivedOn = message.Date.UtcDateTime;
        }

        foreach (var (name, content, contentId) in Parts(message))
        {
            email.Attachments.Add(new MemoryStream(content), name, -1, contentId is not null, contentId ?? string.Empty);
        }

        using var buffer = new MemoryStream();
        email.Save(buffer);
        return buffer.ToArray();
    }

    private static byte[] ToMboxEntry(MimeMessage message)
    {
        var format = FormatOptions.Default.Clone();
        format.NewLineFormat = NewLineFormat.Unix;
        using var buffer = new MemoryStream();
        message.WriteTo(format, buffer);

        // mboxrd: a body line starting "From " would read as a new message, so it gains a ">".
        var text = FromLine().Replace(Encoding.Latin1.GetString(buffer.ToArray()), ">$1");
        var sender = message.From.Mailboxes.FirstOrDefault()?.Address is { Length: > 0 } address ? address : "MAILER-DAEMON";
        var date = (message.Date == DateTimeOffset.MinValue ? DateTimeOffset.UtcNow : message.Date).UtcDateTime;
        var separator = $"From {sender} {date.ToString("ddd MMM ", CultureInfo.InvariantCulture)}{date.Day,2} {date.ToString("HH:mm:ss yyyy", CultureInfo.InvariantCulture)}\n";
        return Encoding.Latin1.GetBytes(separator + text.TrimEnd('\n') + "\n\n");
    }

    private void WriteHtml(string directory, string stem, MimeMessage message)
    {
        var name = UniqueName(directory, stem, ".html");
        var filesFolder = Path.GetFileNameWithoutExtension(name) + "_files";
        var links = new List<string>();
        var html = message.HtmlBody;
        var savedNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

        foreach (var (partName, content, contentId) in Parts(message))
        {
            var safe = UniqueIn(savedNames, string.Concat(partName.Select(c => Path.GetInvalidFileNameChars().Contains(c) ? '_' : c)));
            WriteBytes(Path.Combine(directory, filesFolder, safe), content);
            var href = $"{Uri.EscapeDataString(filesFolder)}/{Uri.EscapeDataString(safe)}";
            if (contentId is not null && html is not null)
            {
                html = html.Replace($"cid:{contentId}", href, StringComparison.OrdinalIgnoreCase);
            }
            else
            {
                links.Add($"<a href=\"{href}\">{WebUtility.HtmlEncode(partName)}</a>");
            }
        }

        var body = html ?? $"<pre>{WebUtility.HtmlEncode(message.TextBody ?? string.Empty)}</pre>";
        var page = new StringBuilder()
            .Append("<!DOCTYPE html>\n<html lang=\"en\">\n<head>\n<meta charset=\"utf-8\">\n")
            // Block scripts and remote content: saved mail must not run code or load trackers when opened.
            .Append("<meta http-equiv=\"Content-Security-Policy\" content=\"default-src 'none'; img-src 'self' data: file:; style-src 'unsafe-inline'\">\n")
            .Append("<title>").Append(WebUtility.HtmlEncode(message.Subject ?? string.Empty)).Append("</title>\n")
            .Append("<style>body{font-family:system-ui,sans-serif;margin:2em;max-width:60em}header{border-bottom:1px solid #ccc;padding-bottom:1em;margin-bottom:1em}header p{margin:.2em 0}pre{white-space:pre-wrap}</style>\n")
            .Append("</head>\n<body>\n<header>\n")
            .Append(HeaderLine("From", message.From.ToString()))
            .Append(HeaderLine("To", message.To.ToString()))
            .Append(HeaderLine("Cc", message.Cc.ToString()))
            .Append(HeaderLine("Date", message.Date == DateTimeOffset.MinValue ? string.Empty : message.Date.ToString("d MMMM yyyy HH:mm zzz", CultureInfo.InvariantCulture)))
            .Append(HeaderLine("Subject", message.Subject ?? string.Empty));
        if (links.Count > 0)
        {
            page.Append("<p><b>Attachments:</b> ").Append(string.Join(", ", links)).Append("</p>\n");
        }

        page.Append("</header>\n").Append(body).Append("\n</body>\n</html>\n");
        WriteBytes(Path.Combine(directory, name), Encoding.UTF8.GetBytes(page.ToString()));
    }

    private static string HeaderLine(string label, string value) =>
        value.Length == 0 ? string.Empty : $"<p><b>{label}:</b> {WebUtility.HtmlEncode(value)}</p>\n";

    /// <summary>Attachments and inline images as (file name, bytes, content ID when shown inside the body).</summary>
    private static IEnumerable<(string Name, byte[] Content, string? ContentId)> Parts(MimeMessage message)
    {
        foreach (var entity in message.BodyParts)
        {
            using var content = new MemoryStream();
            switch (entity)
            {
                case MessagePart part when part.Message is not null:
                    part.Message.WriteTo(content);
                    yield return ($"{(string.IsNullOrWhiteSpace(part.Message.Subject) ? "message" : part.Message.Subject)}.eml", content.ToArray(), null);
                    break;
                case MimePart part when part.IsAttachment || (!string.IsNullOrEmpty(part.ContentId) && part is not TextPart):
                    part.Content?.DecodeTo(content);
                    var inline = !part.IsAttachment && !string.IsNullOrEmpty(part.ContentId);
                    yield return (part.FileName ?? part.ContentId ?? "attachment", content.ToArray(), inline ? part.ContentId : null);
                    break;
            }
        }
    }

    private void WriteFile(string directory, string stem, string extension, byte[] content) =>
        WriteBytes(Path.Combine(directory, UniqueName(directory, stem, extension)), content);

    private void WriteBytes(string path, byte[] content)
    {
        EnsureDirectory(Path.GetDirectoryName(path)!);
        File.WriteAllBytes(path, content);
        _created.Add(path);
    }

    private void AppendToMailbox(string path, byte[] entry)
    {
        if (!_mailboxes.TryGetValue(path, out var stream))
        {
            EnsureDirectory(Path.GetDirectoryName(path)!);
            stream = new FileStream(path, FileMode.Create, FileAccess.Write, FileShare.Read);
            _mailboxes[path] = stream;
            _created.Add(path);
        }

        stream.Write(entry);
    }

    private string UniqueName(string directory, string stem, string extension)
    {
        var name = stem + extension;
        for (var n = 2; !_usedNames.Add(Path.Combine(directory, name)); n++)
        {
            name = $"{stem} ({n}){extension}";
        }

        return name;
    }

    private static string UniqueIn(HashSet<string> used, string name)
    {
        var candidate = name;
        for (var n = 2; !used.Add(candidate); n++)
        {
            candidate = $"{Path.GetFileNameWithoutExtension(name)} ({n}){Path.GetExtension(name)}";
        }

        return candidate;
    }

    private void EnsureDirectory(string directory)
    {
        var missing = new Stack<string>();
        for (var d = directory; !string.IsNullOrEmpty(d) && !Directory.Exists(d); d = Path.GetDirectoryName(d))
        {
            missing.Push(d);
        }

        foreach (var d in missing)
        {
            Directory.CreateDirectory(d);
            _created.Add(d);
        }
    }

    private void CloseMailboxes()
    {
        foreach (var stream in _mailboxes.Values)
        {
            stream.Dispose();
        }

        _mailboxes.Clear();
    }

    [GeneratedRegex("(?m)^(>*From )")]
    private static partial Regex FromLine();
}
