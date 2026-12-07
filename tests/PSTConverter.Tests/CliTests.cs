namespace PSTConverter.Tests;

/// <summary>Checks the command line's messages, prompt and exit codes.</summary>
public sealed class CliTests : IDisposable
{
    private readonly TempDirectory _temp = new();
    private readonly StringWriter _output = new();
    private readonly StringWriter _errors = new();

    public void Dispose() => _temp.Dispose();

    private int Run(string[] args, string input = "", bool interactive = false) =>
        Cli.Run(args, new StringReader(input), _output, _errors, interactive);

    [Fact]
    public void Help_lists_the_options_and_succeeds()
    {
        Assert.Equal(ExitCodes.Success, Run(["--help"]));
        Assert.Contains("--recursive", _output.ToString(), StringComparison.Ordinal);
    }

    [Fact]
    public void Version_prints_the_release_number_without_build_metadata()
    {
        Assert.Equal(ExitCodes.Success, Run(["--version"]));
        Assert.Matches(@"^\d+\.\d+\.\d+(-[\w.]+)?\s*$", _output.ToString());
    }

    [Fact]
    public void Argument_mistakes_go_to_standard_error_and_fail()
    {
        Assert.Equal(ExitCodes.Failed, Run(["--nope"]));
        Assert.Contains("Unknown option", _errors.ToString(), StringComparison.Ordinal);
        Assert.Empty(_output.ToString());
    }

    [Fact]
    public void A_full_conversion_reports_progress_and_a_summary()
    {
        _temp.WriteEml("Inbox/a.eml", "A");

        Assert.Equal(ExitCodes.Success, Run([_temp.Combine("Inbox")]));
        Assert.True(File.Exists(_temp.Combine("Inbox.pst")));
        Assert.Contains("Added 1 of 1: a.eml", _output.ToString(), StringComparison.Ordinal);
        Assert.Contains("Done. Saved 1 file to", _output.ToString(), StringComparison.Ordinal);
        Assert.Empty(_errors.ToString());
    }

    [Fact]
    public void Skipped_files_give_a_distinct_exit_code()
    {
        _temp.WriteEml("Inbox/a.eml", "A");
        _temp.WriteFile("Inbox/b.msg", "junk");

        Assert.Equal(ExitCodes.CompletedWithSkips, Run([_temp.Combine("Inbox"), "-q"]));
        Assert.Contains("Skipped b.msg:", _errors.ToString(), StringComparison.Ordinal);
        Assert.Contains("Skipped 1 file that", _errors.ToString(), StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("missing", false, "doesn't exist")]
    [InlineData("Empty", false, "Add --recursive")]
    [InlineData("Inbox", true, "or add --overwrite")]
    public void Problems_name_the_option_that_fixes_them(string folder, bool existingOutput, string expected)
    {
        Directory.CreateDirectory(_temp.Combine("Empty", "sub"));
        _temp.WriteEml("Empty/sub/a.eml", "A");
        _temp.WriteEml("Inbox/a.eml", "A");
        if (existingOutput)
        {
            _temp.WriteFile("Inbox.pst", "existing");
        }

        Assert.Equal(ExitCodes.Failed, Run([_temp.Combine(folder)]));
        Assert.Contains(expected, _errors.ToString(), StringComparison.Ordinal);
        Assert.DoesNotContain("   at ", _errors.ToString(), StringComparison.Ordinal);
    }

    [Fact]
    public void List_shows_each_folder_with_its_count()
    {
        _temp.WriteEml("Mail/a.eml", "A");
        _temp.WriteEml("Mail/Clients/b.eml", "B");
        _temp.WriteVcf("Mail/Clients/people.vcf", "Jane Doe");

        Assert.Equal(ExitCodes.Success, Run([_temp.Combine("Mail"), "--list"]));
        Assert.Equal(
            ["Mail  (1 file, 3 with subfolders)", "  Clients  (2 files)"],
            _output.ToString().Split(Environment.NewLine, StringSplitOptions.RemoveEmptyEntries));
    }

    [Fact]
    public void Only_and_format_convert_the_chosen_folder_and_report_by_folder()
    {
        _temp.WriteEml("Mail/a.eml", "A");
        _temp.WriteEml("Mail/Clients/b.eml", "B");
        _temp.WriteEml("Mail/Clients/2026/c.eml", "C");

        Assert.Equal(ExitCodes.Success, Run([_temp.Combine("Mail"), "--only", "Clients", "--format", "eml", "-q"]));
        Assert.True(File.Exists(_temp.Combine("Mail-eml", "Clients", "2026", "c.eml")));
        Assert.False(File.Exists(_temp.Combine("Mail-eml", "a.eml")));
        Assert.Contains("Mail/Clients/2026       1       1", _output.ToString(), StringComparison.Ordinal);
    }

    [Fact]
    public void An_unknown_only_folder_points_to_list()
    {
        _temp.WriteEml("Mail/a.eml", "A");

        Assert.Equal(ExitCodes.Failed, Run([_temp.Combine("Mail"), "--only", "Nope"]));
        Assert.Contains("Run with --list", _errors.ToString(), StringComparison.Ordinal);
    }

    [Fact]
    public void Started_without_arguments_it_asks_for_the_folder_and_waits_before_closing()
    {
        _temp.WriteEml("Inbox/a.eml", "A");

        var code = Run([], input: $"\"{_temp.Combine("Inbox")}\"\n\n", interactive: true);

        Assert.Equal(ExitCodes.Success, code);
        Assert.StartsWith("Folder with your .eml or .msg files:", _output.ToString(), StringComparison.Ordinal);
        Assert.EndsWith("Press Enter to close." + Environment.NewLine, _output.ToString(), StringComparison.Ordinal);
    }

    [Fact]
    public void An_empty_answer_to_the_prompt_shows_help()
    {
        Assert.Equal(ExitCodes.Failed, Run([], input: "\n", interactive: true));
        Assert.Contains("Usage:", _output.ToString(), StringComparison.Ordinal);
    }
}
