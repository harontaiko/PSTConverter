namespace PSTConverter.Tests;

/// <summary>Checks how command-line arguments become conversion options.</summary>
public class ArgumentParserTests
{
    private static ConverterOptions ParseOk(params string[] args) =>
        Assert.IsType<ParsedOptions>(ArgumentParser.Parse(args)).Options;

    [Fact]
    public void Defaults_save_next_to_the_input_folder_and_name_the_pst_folder_after_it()
    {
        var input = Path.Combine(Path.GetTempPath(), "Notification2");

        var options = ParseOk(input);

        Assert.Equal(input, options.InputDirectory);
        Assert.Equal(Path.Combine(Path.GetTempPath(), "Notification2.pst"), options.OutputPath);
        Assert.Equal("Notification2", options.FolderName);
        Assert.False(options.Recursive);
        Assert.False(options.Overwrite);
        Assert.False(options.Quiet);
    }

    [Fact]
    public void A_trailing_separator_on_the_input_folder_is_ignored()
    {
        var input = Path.Combine(Path.GetTempPath(), "Inbox") + Path.DirectorySeparatorChar;

        Assert.Equal("Inbox", ParseOk(input).FolderName);
    }

    [Fact]
    public void Every_option_is_applied()
    {
        var options = ParseOk("mail", "-o", "out/archive.pst", "-f", " Archive ", "-r", "--overwrite", "-q");

        Assert.Equal(Path.GetFullPath("out/archive.pst"), options.OutputPath);
        Assert.Equal("Archive", options.FolderName);
        Assert.True(options.Recursive);
        Assert.True(options.Overwrite);
        Assert.True(options.Quiet);
    }

    [Fact]
    public void Format_split_and_only_are_read()
    {
        var parsed = Assert.IsType<ParsedOptions>(ArgumentParser.Parse(["mail", "--format", "HTML", "--only", "Inbox", "--only", "Sent"]));
        var split = Assert.IsType<ParsedOptions>(ArgumentParser.Parse(["mail", "-s", "1.5 GB"]));

        Assert.Equal(OutputFormat.Html, parsed.Options.Format);
        Assert.EndsWith("mail-html", parsed.Options.OutputPath, StringComparison.Ordinal);
        Assert.Equal(["Inbox", "Sent"], parsed.Only);
        Assert.True(parsed.Options.Recursive);
        Assert.Equal((long)(1.5 * (1L << 30)), split.Options.SplitSizeBytes);
    }

    [Fact]
    public void List_implies_recursive()
    {
        var parsed = Assert.IsType<ParsedOptions>(ArgumentParser.Parse(["mail", "--list"]));

        Assert.True(parsed.ListOnly);
        Assert.True(parsed.Options.Recursive);
    }

    [Theory]
    [InlineData("500MB", 500L << 20)]
    [InlineData("2g", 2L << 30)]
    [InlineData("1024 kb", 1L << 20)]
    [InlineData("10", null)]
    [InlineData("0.5KB", null)]
    [InlineData("lots", null)]
    public void Sizes_are_read_in_binary_units(string text, long? expected) =>
        Assert.Equal(expected, ArgumentParser.ParseSize(text));

    [Theory]
    [InlineData("-h")]
    [InlineData("--help")]
    [InlineData("/?")]
    public void Help_wins_over_other_arguments(string flag) =>
        Assert.IsType<HelpRequested>(ArgumentParser.Parse(["mail", flag, "--bogus"]));

    [Theory]
    [InlineData("-v")]
    [InlineData("--version")]
    public void Version_is_recognised(string flag) =>
        Assert.IsType<VersionRequested>(ArgumentParser.Parse([flag]));

    [Theory]
    [InlineData(new string[0], "Give the folder")]
    [InlineData(new[] { "mail", "--bogus" }, "Unknown option --bogus")]
    [InlineData(new[] { "mail", "-o" }, "-o needs a value")]
    [InlineData(new[] { "mail", "--folder", " " }, "--folder needs a value")]
    [InlineData(new[] { "one", "two" }, "Give one input folder only")]
    [InlineData(new[] { "mail", "--format", "pdf" }, "Unknown format pdf")]
    [InlineData(new[] { "mail", "--split", "big" }, "Couldn't read the size big")]
    [InlineData(new[] { "mail", "--format", "eml", "--split", "1GB" }, "--split works only with the pst format")]
    public void Mistakes_are_explained(string[] args, string expected)
    {
        var error = Assert.IsType<ParseError>(ArgumentParser.Parse(args));

        Assert.Contains(expected, error.Message, StringComparison.Ordinal);
    }
}
