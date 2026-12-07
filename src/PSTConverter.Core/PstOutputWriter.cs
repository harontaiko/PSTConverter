using System.Reflection;
using PstBuilder.Eml;
using PstBuilder.Messaging;
using PstBuilder.Pim;

namespace PSTConverter;

/// <summary>Writes mail, contacts, calendar entries and tasks into a new Unicode .pst, split into parts when asked.</summary>
internal sealed class PstOutputWriter : OutputWriter
{
    // EmlMapper also has an overload taking MimeKit 4's MimeMessage, which this project can't compile against,
    // so the byte[] overload is bound directly.
    private static readonly Func<byte[], DateTime?, DateTime?, int?, MessageItem> ToMessageItem =
        typeof(EmlMapper).GetMethod(nameof(EmlMapper.ToMessageItem), BindingFlags.Public | BindingFlags.Static, [typeof(byte[]), typeof(DateTime?), typeof(DateTime?), typeof(int?)])!
            .CreateDelegate<Func<byte[], DateTime?, DateTime?, int?, MessageItem>>();

    private readonly ConverterOptions _options;
    private readonly PstExportSession _session;

    public PstOutputWriter(ConverterOptions options)
    {
        _options = options;
        _session = options.SplitSizeBytes is { } size
            ? PstExportSession.CreateSplit(options.OutputPath, size, storeDisplayName: options.FolderName)
            : PstExportSession.Create(options.OutputPath, storeDisplayName: options.FolderName);
    }

    public override void Add(MailFolder folder, MailFile file)
    {
        var (top, rest) = Segments(_options.FolderName, folder.RelativePath);
        var path = string.Join('/', top.Concat(rest));
        var mixed = folder.Files.Select(f => f.Kind).Distinct().Count() > 1;

        switch (file.Kind)
        {
            case MailKind.Email:
                var message = Read(() => ToMessageItem(EmailBytes(file.FullPath), null, null, null));
                _session.AddMessage(path, message);
                break;

            case MailKind.Contact:
                var contacts = Read(() => Require(PimReader.SplitVcards(File.ReadAllText(file.FullPath)), "contacts")
                    .Select(VcardMapper.ToContactItem)
                    .ToList());
                var contactFolder = mixed ? $"{path}/Contacts" : path;
                contacts.ForEach(c => _session.AddContact(contactFolder, c));
                break;

            default:
                var entries = Read(() => Require(PimReader.SplitCalendar(File.ReadAllText(file.FullPath)), "events or tasks")
                    .Select(e => e.IsTask ? (object)IcalMapper.ToTaskItem(e.Text) : IcalMapper.ToAppointmentItem(e.Text))
                    .ToList());
                var calendarFolder = mixed ? $"{path}/Calendar" : path;
                foreach (var entry in entries)
                {
                    if (entry is TaskItem task)
                    {
                        _session.AddTask($"{path}/Tasks", task);
                    }
                    else
                    {
                        _session.AddAppointment(calendarFolder, (AppointmentItem)entry);
                    }
                }

                break;
        }
    }

    public override IReadOnlyList<string> Complete()
    {
        var directory = Path.GetDirectoryName(_options.OutputPath) ?? Directory.GetCurrentDirectory();
        var parts = _session.Complete().Parts.Select(p => Path.GetFullPath(p.Name, directory)).ToList();
        if (parts.Count > 1)
        {
            RemoveEmptyParts(parts);
        }

        return parts.Count > 0 ? parts : [_options.OutputPath];
    }

    public override void Abort()
    {
        _session.Dispose();
        File.Delete(_options.OutputPath);
    }

    public override void Dispose() => _session.Dispose();

    // PstBuilder can roll over to a new part just before finishing, leaving a last part with no items.
    // An empty store has a fixed size for a given name, so any part no larger than that holds nothing.
    private void RemoveEmptyParts(List<string> parts)
    {
        var probe = Path.Combine(Path.GetTempPath(), $"pstconverter-{Guid.NewGuid():N}.pst");
        try
        {
            using (var empty = PstExportSession.Create(probe, storeDisplayName: _options.FolderName))
            {
                empty.Complete();
            }

            var emptySize = new FileInfo(probe).Length;
            foreach (var part in parts.Skip(1).Where(p => new FileInfo(p).Length <= emptySize).ToList())
            {
                File.Delete(part);
                parts.Remove(part);
            }
        }
        finally
        {
            File.Delete(probe);
        }
    }

    private static byte[] EmailBytes(string path)
    {
        if (!Path.GetExtension(path).Equals(".msg", StringComparison.OrdinalIgnoreCase))
        {
            return File.ReadAllBytes(path);
        }

        using var buffer = new MemoryStream();
        MailReader.LoadMessage(path).WriteTo(buffer);
        return buffer.ToArray();
    }

    private static IReadOnlyList<T> Require<T>(IReadOnlyList<T> items, string what) =>
        items.Count > 0 ? items : throw new UnreadableMailException($"No {what} found in the file.");
}
