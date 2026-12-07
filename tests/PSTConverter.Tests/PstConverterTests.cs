namespace PSTConverter.Tests;

/// <summary>Checks that mail files end up in the .pst with their content, and that problems are handled.</summary>
public sealed class PstConverterTests : IDisposable
{
    private readonly TempDirectory _temp = new();
    private readonly RecordingProgress _progress = new();

    public void Dispose() => _temp.Dispose();

    private string OutputFile => _temp.Combine("out", "mail.pst");

    private ConverterOptions Options(bool recursive = false, bool overwrite = false, string folder = "Imported") => new()
    {
        InputDirectory = _temp.Combine("in"),
        OutputFile = OutputFile,
        FolderName = folder,
        Recursive = recursive,
        Overwrite = overwrite,
    };

    private ConversionResult Convert(ConverterOptions options, CancellationToken token = default) =>
        new PstConverter(_progress).Convert(options, token);

    [Fact]
    public void Eml_files_land_in_the_named_folder_with_their_content()
    {
        _temp.WriteEml("in/b.eml", "Second");
        _temp.WriteEml("in/a.EML", "First");
        _temp.WriteFile("in/notes.txt", "not mail");

        var result = Convert(Options());

        Assert.Equal(2, result.Added);
        Assert.Empty(result.Skipped);
        Assert.Equal([OutputFile], result.OutputFiles);
        Assert.Equal(["a.EML", "b.eml"], _progress.Reports.Select(r => r.RelativePath));
        Assert.Equal([1, 2], _progress.Reports.Select(r => r.Done));

        var messages = Pst.Messages(OutputFile);
        Assert.Equal(["First", "Second"], messages.Select(m => m.Subject));
        Assert.All(messages, m => Assert.Equal(["recipient@example.com"], m.To));
        Assert.Contains("Body of First.", messages[0].Body, StringComparison.Ordinal);
    }

    [Fact]
    public void Msg_files_keep_recipients_body_and_attachments()
    {
        _temp.WriteMsg("in/report.msg", "Quarterly report", "figures.txt");

        Assert.Equal(1, Convert(Options()).Added);

        var message = Assert.Single(Pst.Messages(OutputFile));
        Assert.Equal("Quarterly report", message.Subject);
        Assert.Equal(["bob@example.com"], message.To);
        Assert.Equal(["carol@example.com"], message.Cc);
        Assert.Equal(["figures.txt"], message.Attachments);
        Assert.Contains("Body of Quarterly report.", message.Body, StringComparison.Ordinal);
    }

    [Fact]
    public void Recursive_recreates_subfolders_and_plain_runs_ignore_them()
    {
        _temp.WriteEml("in/top.eml", "Top");
        _temp.WriteEml("in/Clients/acme.eml", "Acme");
        _temp.WriteMsg("in/Clients/2026/q4.msg", "Q4", "q4.txt");

        Assert.Equal(1, Convert(Options()).Added);
        Assert.Equal(3, Convert(Options(recursive: true, overwrite: true)).Added);
        Assert.Equal(
            ["Imported/Clients/2026=1", "Imported/Clients=1", "Imported=1"],
            Pst.Describe(OutputFile));
    }

    [Fact]
    public void A_slash_in_the_folder_name_nests_folders()
    {
        _temp.WriteEml("in/a.eml", "A");

        Convert(Options(folder: "Archive/2024"));

        Assert.Equal(["Archive/2024=1", "Archive=0"], Pst.Describe(OutputFile, "Archive"));
    }

    [Fact]
    public void Unreadable_files_are_skipped_and_the_rest_still_convert()
    {
        _temp.WriteEml("in/good.eml", "Good");
        _temp.WriteFile("in/broken.msg", "this is not an Outlook message");

        var result = Convert(Options());

        Assert.Equal(1, result.Added);
        Assert.Equal("broken.msg", Assert.Single(result.Skipped).RelativePath);
        Assert.Equal("broken.msg", Assert.Single(_progress.Reports, r => r.Skipped is not null).RelativePath);
        Assert.Equal(["Good"], Pst.Messages(OutputFile).Select(m => m.Subject));
    }

    [Fact]
    public void An_existing_pst_is_kept_unless_overwrite_is_given()
    {
        _temp.WriteEml("in/a.eml", "A");
        _temp.WriteFile("out/mail.pst", "keep me");

        var refused = Assert.Throws<ConversionException>(() => Convert(Options()));
        Assert.Equal(ConversionProblem.OutputExists, refused.Problem);
        Assert.Equal("keep me", File.ReadAllText(OutputFile));

        Assert.Equal(1, Convert(Options(overwrite: true)).Added);
        Assert.Equal(["Imported=1"], Pst.Describe(OutputFile));
    }

    [Fact]
    public void A_missing_folder_or_a_folder_without_mail_is_reported_without_creating_a_pst()
    {
        Assert.Equal(ConversionProblem.MissingFolder, Assert.Throws<ConversionException>(() => Convert(Options())).Problem);

        _temp.WriteEml("in/sub/only-here.eml", "Nested");
        Assert.Equal(ConversionProblem.NoMail, Assert.Throws<ConversionException>(() => Convert(Options())).Problem);
        Assert.False(File.Exists(OutputFile));
    }

    [Fact]
    public void Cancelling_stops_and_removes_the_unfinished_pst()
    {
        _temp.WriteEml("in/a.eml", "A");
        using var cancellation = new CancellationTokenSource();
        cancellation.Cancel();

        Assert.Throws<OperationCanceledException>(() => Convert(Options(), cancellation.Token));
        Assert.False(File.Exists(OutputFile));
    }
}
