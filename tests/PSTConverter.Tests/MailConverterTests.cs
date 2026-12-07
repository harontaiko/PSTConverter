using System.Text;
using MimeKit;
using MsgReader.Outlook;

namespace PSTConverter.Tests;

/// <summary>Checks that files end up in each output format with their content, and that problems are handled.</summary>
public sealed class MailConverterTests : IDisposable
{
    private readonly TempDirectory _temp = new();
    private readonly RecordingProgress _progress = new();

    public void Dispose() => _temp.Dispose();

    private string PstPath => _temp.Combine("out", "mail.pst");

    private ConverterOptions Options(
        OutputFormat format = OutputFormat.Pst,
        bool recursive = false,
        bool overwrite = false,
        string folder = "Imported",
        IReadOnlySet<string>? only = null,
        long? split = null) => new()
        {
            InputDirectory = _temp.Combine("in"),
            OutputPath = format == OutputFormat.Pst ? PstPath : _temp.Combine("out"),
            FolderName = folder,
            Format = format,
            Recursive = recursive,
            Overwrite = overwrite,
            IncludedFolders = only,
            SplitSizeBytes = split,
        };

    private ConversionResult Convert(ConverterOptions options, CancellationToken token = default) =>
        new MailConverter(_progress).Convert(options, token);

    [Fact]
    public void Eml_files_land_in_the_named_folder_with_their_content()
    {
        _temp.WriteEml("in/b.eml", "Second");
        _temp.WriteEml("in/a.EML", "First");
        _temp.WriteFile("in/notes.txt", "not mail");

        var result = Convert(Options());

        Assert.Equal(2, result.Added);
        Assert.Empty(result.Skipped);
        Assert.Equal([PstPath], result.OutputFiles);
        Assert.Equal(["a.EML", "b.eml"], _progress.Reports.Select(r => r.RelativePath));

        var messages = Pst.Messages(PstPath);
        Assert.Equal(["First", "Second"], messages.Select(m => m.Subject));
        Assert.All(messages, m => Assert.Equal(["recipient@example.com"], m.To));
        Assert.Contains("Body of First.", messages[0].Body, StringComparison.Ordinal);
    }

    [Fact]
    public void Msg_files_keep_recipients_body_and_attachments()
    {
        _temp.WriteMsg("in/report.msg", "Quarterly report", "figures.txt");

        Assert.Equal(1, Convert(Options()).Added);

        var message = Assert.Single(Pst.Messages(PstPath));
        Assert.Equal("Quarterly report", message.Subject);
        Assert.Equal(["bob@example.com"], message.To);
        Assert.Equal(["carol@example.com"], message.Cc);
        Assert.Equal(["figures.txt"], message.Attachments);
        Assert.Contains("Body of Quarterly report.", message.Body, StringComparison.Ordinal);
    }

    [Fact]
    public void Contacts_events_and_tasks_get_their_own_folders_beside_mail()
    {
        _temp.WriteEml("in/a.eml", "A");
        _temp.WriteVcf("in/people.vcf", "Jane Doe", "John Roe");
        _temp.WriteIcs("in/diary.ics", "Board meeting", "File report");
        _temp.WriteVcf("in/Team/team.vcf", "Ann Lee");

        var result = Convert(Options(recursive: true));

        Assert.Equal(4, result.Added);
        Assert.Equal(
            ["Imported/Calendar=1", "Imported/Contacts=2", "Imported/Tasks=1", "Imported/Team=1", "Imported=1"],
            Pst.Describe(PstPath));
    }

    [Fact]
    public void A_contact_or_calendar_file_without_entries_is_skipped()
    {
        _temp.WriteEml("in/a.eml", "A");
        _temp.WriteFile("in/empty.vcf", "nothing here");

        var result = Convert(Options());

        Assert.Equal("empty.vcf", Assert.Single(result.Skipped).RelativePath);
        Assert.Contains("No contacts", result.Skipped[0].Reason, StringComparison.Ordinal);
    }

    [Fact]
    public void Recursive_recreates_subfolders_and_reports_each_one()
    {
        _temp.WriteEml("in/top.eml", "Top");
        _temp.WriteEml("in/Clients/acme.eml", "Acme");
        _temp.WriteMsg("in/Clients/2026/q4.msg", "Q4", "q4.txt");
        _temp.WriteFile("in/Clients/2026/bad.msg", "junk");

        Assert.Equal(1, Convert(Options()).Added);
        var result = Convert(Options(recursive: true, overwrite: true));

        Assert.Equal(3, result.Added);
        Assert.Equal(
            ["Imported/Clients/2026=1", "Imported/Clients=1", "Imported=1"],
            Pst.Describe(PstPath));
        Assert.Equal(
            [new FolderReport("Imported", 1, 1), new FolderReport("Imported/Clients", 1, 1), new FolderReport("Imported/Clients/2026", 2, 1)],
            result.Folders);
    }

    [Fact]
    public void Only_the_chosen_folders_are_converted()
    {
        _temp.WriteEml("in/top.eml", "Top");
        _temp.WriteEml("in/Clients/acme.eml", "Acme");
        _temp.WriteEml("in/Clients/2026/q4.eml", "Q4");
        var root = MailboxScanner.Scan(_temp.Combine("in"));

        var result = Convert(Options(recursive: true, only: MailboxScanner.Expand(root, ["Clients\\2026"])));

        Assert.Equal(["Q4"], Pst.Messages(PstPath).Select(m => m.Subject));
        Assert.Equal("Imported/Clients/2026", Assert.Single(result.Folders).Folder);
        Assert.Throws<ConversionException>(() => MailboxScanner.Expand(root, ["Nope"]));
    }

    [Fact]
    public void A_slash_in_the_folder_name_nests_folders()
    {
        _temp.WriteEml("in/a.eml", "A");

        Convert(Options(folder: "Archive/2024"));

        Assert.Equal(["Archive/2024=1", "Archive=0"], Pst.Describe(PstPath, "Archive"));
    }

    [Fact]
    public void A_large_conversion_splits_into_numbered_pst_files()
    {
        var random = new Random(7);
        for (var i = 0; i < 4; i++)
        {
            var bytes = new byte[600_000];
            random.NextBytes(bytes);
            _temp.WriteEml($"in/{i}.eml", $"Big {i}", attachment: ($"data{i}.bin", bytes));
        }

        var result = Convert(Options(split: 1L << 20));

        Assert.True(result.OutputFiles.Count > 1, $"Expected several parts, got {result.OutputFiles.Count}.");
        var perPart = result.OutputFiles.Select(f => Pst.Messages(f).Count).ToList();
        Assert.All(perPart, count => Assert.True(count > 0, "A part has no messages."));
        Assert.Equal(4, perPart.Sum());
        Assert.Equal(result.OutputFiles.Count, Directory.GetFiles(_temp.Combine("out"), "*.pst").Length);
    }

    [Fact]
    public void Eml_output_copies_eml_files_and_converts_msg_files()
    {
        var original = _temp.WriteEml("in/a.eml", "A");
        _temp.WriteMsg("in/b.msg", "B", "b.txt");
        _temp.WriteVcf("in/Team/people.vcf", "Jane Doe");

        Convert(Options(OutputFormat.Eml, recursive: true));

        Assert.Equal(File.ReadAllBytes(original), File.ReadAllBytes(_temp.Combine("out", "a.eml")));
        var converted = MimeMessage.Load(_temp.Combine("out", "b.eml"));
        Assert.Equal("B", converted.Subject);
        Assert.Equal("carol@example.com", Assert.Single(converted.Cc.Mailboxes).Address);
        Assert.Equal("b.txt", Assert.Single(converted.Attachments.OfType<MimePart>()).FileName);
        Assert.True(File.Exists(_temp.Combine("out", "Team", "people.vcf")));
    }

    [Fact]
    public void Msg_output_is_readable_by_outlook_message_readers()
    {
        _temp.WriteEml("in/a.eml", "With file", attachment: ("notes.txt", "hello"u8.ToArray()));

        Convert(Options(OutputFormat.Msg));

        using var msg = new Storage.Message(_temp.Combine("out", "a.msg"));
        Assert.Equal("With file", msg.Subject);
        Assert.Equal("recipient@example.com", Assert.Single(msg.Recipients).Email);
        Assert.Equal("notes.txt", Assert.IsType<Storage.Attachment>(Assert.Single(msg.Attachments)).FileName);
    }

    [Fact]
    public void Html_output_shows_headers_inline_images_and_attachments_without_running_scripts()
    {
        _temp.WriteHtmlEml("in/page.eml", "Fish & chips");
        _temp.WriteEml("in/file.eml", "Has file", attachment: ("notes.txt", "hello"u8.ToArray()));

        Convert(Options(OutputFormat.Html));

        var page = File.ReadAllText(_temp.Combine("out", "page.html"));
        Assert.Contains("<title>Fish &amp; chips</title>", page, StringComparison.Ordinal);
        Assert.Contains("Content-Security-Policy", page, StringComparison.Ordinal);
        Assert.Contains("src=\"page_files/logo.png\"", page, StringComparison.Ordinal);
        Assert.True(File.Exists(_temp.Combine("out", "page_files", "logo.png")));

        var withFile = File.ReadAllText(_temp.Combine("out", "file.html"));
        Assert.Contains("<a href=\"file_files/notes.txt\">notes.txt</a>", withFile, StringComparison.Ordinal);
        Assert.Equal("hello", File.ReadAllText(_temp.Combine("out", "file_files", "notes.txt")));
    }

    [Fact]
    public void Mbox_output_holds_one_mailbox_per_folder_and_escapes_from_lines()
    {
        _temp.WriteEml("in/a.eml", "A", body: "From here on, all is well.");
        _temp.WriteEml("in/b.eml", "B");
        _temp.WriteEml("in/Sub/c.eml", "C");

        Convert(Options(OutputFormat.Mbox, recursive: true));

        var mbox = File.ReadAllText(_temp.Combine("out", "Imported.mbox"), Encoding.Latin1);
        Assert.Equal(2, mbox.Split('\n').Count(l => l.StartsWith("From sender@example.com ", StringComparison.Ordinal)));
        Assert.Contains("\n>From here on", mbox, StringComparison.Ordinal);
        Assert.True(File.Exists(_temp.Combine("out", "Imported", "Sub.mbox")));
    }

    [Fact]
    public void A_nested_folder_name_shapes_mailboxes_but_not_file_folders()
    {
        _temp.WriteEml("in/a.eml", "A");

        Convert(Options(OutputFormat.Eml, folder: "Archive/2024"));
        Assert.True(File.Exists(_temp.Combine("out", "a.eml")));

        Convert(Options(OutputFormat.Mbox, folder: "Archive/2024", overwrite: true));
        Assert.True(File.Exists(_temp.Combine("out", "Archive", "2024.mbox")));
    }

    [Fact]
    public void Two_files_with_the_same_name_both_survive()
    {
        _temp.WriteEml("in/note.eml", "From eml");
        _temp.WriteMsg("in/note.msg", "From msg", "x.txt");

        Convert(Options(OutputFormat.Html));

        Assert.True(File.Exists(_temp.Combine("out", "note.html")));
        Assert.True(File.Exists(_temp.Combine("out", "note (2).html")));
    }

    [Fact]
    public void Existing_output_is_kept_unless_overwrite_is_given()
    {
        _temp.WriteEml("in/a.eml", "A");
        _temp.WriteFile("out/mail.pst", "keep me");
        _temp.WriteFile("out/other.txt", "keep me too");

        Assert.Equal(ConversionProblem.OutputExists, Assert.Throws<ConversionException>(() => Convert(Options())).Problem);
        Assert.Equal(ConversionProblem.OutputExists, Assert.Throws<ConversionException>(() => Convert(Options(OutputFormat.Eml))).Problem);
        Assert.Equal("keep me", File.ReadAllText(PstPath));

        Assert.Equal(1, Convert(Options(overwrite: true)).Added);
        Assert.Equal(["Imported=1"], Pst.Describe(PstPath));
        Assert.Equal(1, Convert(Options(OutputFormat.Eml, overwrite: true)).Added);
        Assert.True(File.Exists(_temp.Combine("out", "other.txt")));
    }

    [Fact]
    public void A_missing_folder_or_a_folder_without_mail_is_reported_without_creating_output()
    {
        Assert.Equal(ConversionProblem.MissingFolder, Assert.Throws<ConversionException>(() => Convert(Options())).Problem);

        _temp.WriteEml("in/sub/only-here.eml", "Nested");
        Assert.Equal(ConversionProblem.NoMail, Assert.Throws<ConversionException>(() => Convert(Options())).Problem);
        Assert.False(File.Exists(PstPath));
    }

    [Theory]
    [InlineData(OutputFormat.Pst)]
    [InlineData(OutputFormat.Html)]
    public void Cancelling_removes_what_was_written(OutputFormat format)
    {
        _temp.WriteEml("in/a.eml", "A");
        _temp.WriteEml("in/b.eml", "B");
        using var cancellation = new CancellationTokenSource();
        var converter = new MailConverter(new Progress(() => cancellation.Cancel()));

        Assert.ThrowsAny<OperationCanceledException>(() => converter.Convert(Options(format), cancellation.Token));
        Assert.False(File.Exists(PstPath));
        Assert.False(Directory.Exists(_temp.Combine("out")) && Directory.EnumerateFileSystemEntries(_temp.Combine("out")).Any());
    }

    /// <summary>Runs an action on the first progress report, on the converting thread.</summary>
    private sealed class Progress(Action onFirst) : IProgress<ConversionProgress>
    {
        private bool _done;

        public void Report(ConversionProgress value)
        {
            if (!_done)
            {
                _done = true;
                onFirst();
            }
        }
    }
}
