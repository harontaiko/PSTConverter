using MsgReader.Outlook;
using PstBuilder.Messaging;

namespace PSTConverter;

/// <summary>Turns an Outlook .msg file into the message model PstBuilder writes.</summary>
public static class MsgMapper
{
    // MAPI recipient types (PidTagRecipientType): 1 To, 2 Cc, 3 Bcc.
    private const int MapiTo = 1;
    private const int MapiCc = 2;
    private const int MapiBcc = 3;

    public static MessageItem ToMessageItem(string path)
    {
        using var stream = File.OpenRead(path);
        using var msg = new Storage.Message(stream, FileAccess.Read, leaveStreamOpen: false);

        var sent = msg.SentOn?.UtcDateTime;
        var received = msg.ReceivedOn?.UtcDateTime ?? sent;
        var item = new MessageItem
        {
            Subject = msg.Subject ?? string.Empty,
            Body = msg.BodyText ?? string.Empty,
            BodyHtml = msg.BodyHtml,
            SenderName = msg.Sender?.DisplayName ?? msg.Sender?.Email ?? string.Empty,
            SenderEmail = msg.Sender?.Email ?? string.Empty,
        };

        if (sent is { } s)
        {
            item.SubmitTimeUtc = s;
            item.CreationTimeUtc = s;
        }

        if (received is { } r)
        {
            item.DeliveryTimeUtc = r;
            item.LastModificationTimeUtc = r;
        }

        foreach (var recipient in msg.Recipients)
        {
            item.Recipients.Add(new RecipientItem
            {
                DisplayName = recipient.DisplayName ?? recipient.Email ?? string.Empty,
                EmailAddress = recipient.Email ?? string.Empty,
                AddressType = string.IsNullOrEmpty(recipient.AddressType) ? "SMTP" : recipient.AddressType,
                RecipientType = recipient.Type switch
                {
                    RecipientType.Cc => MapiCc,
                    RecipientType.Bcc => MapiBcc,
                    _ => MapiTo,
                },
            });
        }

        item.DisplayTo = string.Join("; ", item.Recipients.Where(r => r.RecipientType == MapiTo).Select(r => r.DisplayName));

        foreach (var attachment in msg.Attachments)
        {
            switch (attachment)
            {
                case Storage.Attachment file when file.Data is not null:
                    item.Attachments.Add(new AttachmentItem
                    {
                        FileName = file.FileName ?? "attachment",
                        Content = file.Data,
                        MimeType = file.MimeType,
                        ContentId = file.ContentId,
                        IsInline = file.IsInline,
                    });
                    break;
                case Storage.Message embedded:
                    using (var copy = new MemoryStream())
                    {
                        embedded.Save(copy);
                        item.Attachments.Add(new AttachmentItem
                        {
                            FileName = $"{(string.IsNullOrWhiteSpace(embedded.Subject) ? "message" : embedded.Subject)}.msg",
                            Content = copy.ToArray(),
                            MimeType = "application/vnd.ms-outlook",
                        });
                    }

                    break;
            }
        }

        return item;
    }
}
