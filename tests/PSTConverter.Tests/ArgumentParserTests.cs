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
        Assert.Equal(Path.Combine(Path.GetTempPath(), "Notification2.pst"), options.OutputFile);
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

        Assert.Equal(Path.GetFullPath("out/archive.pst"), options.OutputFile);
        Assert.Equal("Archive", options.FolderName);
        Assert.True(options.Recursive);
        Assert.True(options.Overwrite);
        Assert.True(options.Quiet);
    }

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
    public void Mistakes_are_explained(string[] args, string expected)
    {
        var error = Assert.IsType<ParseError>(ArgumentParser.Parse(args));

        Assert.Contains(expected, error.Message, StringComparison.Ordinal);
    }
}
