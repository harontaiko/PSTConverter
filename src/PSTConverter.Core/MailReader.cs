using MimeKit;
using MimeKit.Text;
using MimeKit.Utils;
using MsgReader.Outlook;

namespace PSTConverter;

/// <summary>Headline details of one file, for listing it before conversion.</summary>
public sealed record MailSummary(MailFile File, string From, string Subject, DateTimeOffset? Date);

/// <summary>Everything the preview shows for one file.</summary>
public sealed record MailPreview(string From, string To, string Cc, string Subject, DateTimeOffset? Date, string Body, IReadOnlyList<string> Attachments);

/// <summary>Reads .eml and .msg files into MIME messages, and summarises any supported file for preview.</summary>
public static class MailReader
{
    private const string OutlookMessageType = "application/vnd.ms-outlook";

    public static MimeMessage LoadMessage(string path) =>
        IsMsg(path) ? FromMsg(path) : MimeMessage.Load(path);

    /// <summary>Reads only what a list row needs; for .eml files that is just the headers.</summary>
    public static MailSummary Summarise(MailFile file)
    {
        switch (file.Kind)
        {
            case MailKind.Email when !IsMsg(file.FullPath):
                using (var stream = File.OpenRead(file.FullPath))
                {
                    var headers = HeaderList.Load(stream);
                    var from = headers[HeaderId.From] is { } f && InternetAddressList.TryParse(f, out var list) ? Describe(list) : string.Empty;
                    DateTimeOffset? date = headers[HeaderId.Date] is { } d && DateUtils.TryParse(d, out var parsed) ? parsed : null;
                    return new MailSummary(file, from, headers[HeaderId.Subject] ?? string.Empty, date);
                }

            case MailKind.Email:
                using (var msg = new Storage.Message(file.FullPath, FileAccess.Read))
                {
                    var from = msg.Sender is { } s ? Display(s.DisplayName, s.Email) : string.Empty;
                    return new MailSummary(file, from, msg.Subject ?? string.Empty, msg.SentOn ?? msg.ReceivedOn);
                }

            case MailKind.Contact:
                var cards = PimReader.SplitVcards(File.ReadAllText(file.FullPath));
                var name = cards.Count > 0 ? PimReader.Property(cards[0], "FN") : null;
                return new MailSummary(file, string.Empty, More(name ?? file.Name, cards.Count - 1, "contact"), null);

            default:
                var entries = PimReader.SplitCalendar(File.ReadAllText(file.FullPath));
                var summary = entries.Count > 0 ? PimReader.Property(entries[0].Text, "SUMMARY") : null;
                return new MailSummary(file, string.Empty, More(summary ?? file.Name, entries.Count - 1, "entry", "entries"), null);
        }
    }

    public static MailPreview Preview(MailFile file)
    {
        if (file.Kind != MailKind.Email)
        {
            return new MailPreview(string.Empty, string.Empty, string.Empty, file.Name, null, File.ReadAllText(file.FullPath), []);
        }

        var message = LoadMessage(file.FullPath);
        var body = message.TextBody;
        if (string.IsNullOrWhiteSpace(body) && message.HtmlBody is { } html)
        {
            body = new HtmlToText().Convert(html);
        }

        var attachments = message.Attachments
            .Select(a => a is MessagePart part ? (part.Message?.Subject ?? "message") + ".eml" : ((MimePart)a).FileName ?? "attachment")
            .ToList();

        return new MailPreview(
            Describe(message.From),
            Describe(message.To),
            Describe(message.Cc),
            message.Subject ?? string.Empty,
            message.Date == DateTimeOffset.MinValue ? null : message.Date,
            body?.Trim() ?? string.Empty,
            attachments);
    }

    private static string More(string first, int others, string noun, string? plural = null) => others switch
    {
        0 => first,
        1 => $"{first} and 1 more {noun}",
        _ => $"{first} and {others} more {plural ?? noun + "s"}",
    };

    private static bool IsMsg(string path) => Path.GetExtension(path).Equals(".msg", StringComparison.OrdinalIgnoreCase);

    private static string Describe(InternetAddressList list) =>
        string.Join(", ", list.Mailboxes.Select(m => Display(m.Name, m.Address)));

    private static string Display(string? name, string? address) =>
        string.IsNullOrWhiteSpace(name) || name == address ? address ?? string.Empty : $"{name} <{address}>";

    private static MimeMessage FromMsg(string path)
    {
        using var msg = new Storage.Message(path, FileAccess.Read);
        var message = new MimeMessage { Subject = msg.Subject ?? string.Empty };

        if (msg.Sender is { } sender)
        {
            message.From.Add(new MailboxAddress(sender.DisplayName ?? sender.Email, sender.Email ?? string.Empty));
        }

        foreach (var recipient in msg.Recipients)
        {
            var address = new MailboxAddress(recipient.DisplayName ?? recipient.Email, recipient.Email ?? string.Empty);
            var list = recipient.Type switch
            {
                RecipientType.Cc => message.Cc,
                RecipientType.Bcc => message.Bcc,
                _ => message.To,
            };
            list.Add(address);
        }

        if ((msg.SentOn ?? msg.ReceivedOn) is { } date)
        {
            message.Date = date;
        }

        if (msg.Headers?.MessageId is { Length: > 0 } messageId)
        {
            message.MessageId = messageId;
        }

        var builder = new BodyBuilder { TextBody = msg.BodyText, HtmlBody = msg.BodyHtml };
        foreach (var attachment in msg.Attachments)
        {
            switch (attachment)
            {
                case Storage.Attachment { Data: not null } file when file.IsInline && !string.IsNullOrEmpty(file.ContentId) && builder.HtmlBody is not null:
                    builder.LinkedResources.Add(file.FileName ?? "image", file.Data).ContentId = file.ContentId;
                    break;
                case Storage.Attachment { Data: not null } file:
                    builder.Attachments.Add(file.FileName ?? "attachment", file.Data);
                    break;
                case Storage.Message embedded:
                    using (var copy = new MemoryStream())
                    {
                        embedded.Save(copy);
                        var name = string.IsNullOrWhiteSpace(embedded.Subject) ? "message" : embedded.Subject;
                        builder.Attachments.Add($"{name}.msg", copy.ToArray(), ContentType.Parse(OutlookMessageType));
                    }

                    break;
            }
        }

        message.Body = builder.ToMessageBody();
        return message;
    }
}
