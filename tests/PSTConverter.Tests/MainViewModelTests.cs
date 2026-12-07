using PSTConverter.Desktop;

namespace PSTConverter.Tests;

public sealed class MainViewModelTests : IDisposable
{
    private readonly TempDirectory _temp = new();

    public void Dispose() => _temp.Dispose();

    private async Task<MainViewModel> Open(string folder)
    {
        var vm = new MainViewModel();
        await vm.OpenFolderAsync(_temp.Combine(folder));
        await vm.MessagesLoading;
        return vm;
    }

    [Fact]
    public async Task Opening_a_folder_shows_its_tree_and_fills_in_where_to_save()
    {
        _temp.WriteEml("Inbox/a.eml", "A");
        _temp.WriteEml("Inbox/Clients/b.eml", "B");

        var vm = await Open("Inbox");

        var root = Assert.Single(vm.Folders);
        Assert.Equal("Inbox (1 of 2)", root.Label);
        Assert.Equal("Clients (1)", Assert.Single(root.Children).Label);
        Assert.Equal(_temp.Combine("Inbox.pst"), vm.OutputPath);
        Assert.Equal("Inbox", vm.FolderName);
        Assert.True(vm.CanConvert);
    }

    [Fact]
    public async Task Choosing_a_folder_lists_its_emails_and_choosing_an_email_previews_it()
    {
        _temp.WriteHtmlEml("Inbox/a.eml", "Hello page");
        _temp.WriteEml("Inbox/b.eml", "With file", attachment: ("notes.txt", "hi"u8.ToArray()));

        var vm = await Open("Inbox");
        vm.SelectedMessage = vm.Messages[0];
        await vm.PreviewLoading;

        Assert.Equal(("Hello page", "Sender <sender@example.com>"), (vm.Messages[0].Subject, vm.Messages[0].From));
        Assert.Equal("Hello there", vm.Preview!.Body);

        vm.SelectedMessage = vm.Messages[1];
        await vm.PreviewLoading;
        Assert.Equal("notes.txt", vm.PreviewAttachments);
    }

    [Fact]
    public async Task Changing_the_format_moves_the_default_output_but_keeps_a_typed_one()
    {
        _temp.WriteEml("Inbox/a.eml", "A");
        var vm = await Open("Inbox");

        vm.Format = vm.Formats.Single(f => f.Format == OutputFormat.Html);
        Assert.Equal(_temp.Combine("Inbox-html"), vm.OutputPath);
        Assert.False(vm.IsPst);

        vm.OutputPath = _temp.Combine("mine");
        vm.FolderName = "Kept";
        await vm.OpenFolderAsync(_temp.Combine("Inbox"));
        Assert.Equal(_temp.Combine("mine"), vm.OutputPath);
        Assert.Equal("Kept", vm.FolderName);
    }

    [Fact]
    public async Task Unticking_a_folder_unticks_its_subfolders_and_leaves_them_out()
    {
        _temp.WriteEml("Inbox/a.eml", "A");
        _temp.WriteEml("Inbox/Clients/b.eml", "B");
        _temp.WriteEml("Inbox/Clients/2026/c.eml", "C");
        var vm = await Open("Inbox");
        var clients = vm.Folders[0].Children[0];

        clients.IsChecked = false;

        Assert.False(clients.Children[0].IsChecked);
        Assert.Equal(1, vm.SelectedCount);
        await vm.ConvertAsync();
        Assert.Equal(["Inbox=1"], Pst.Describe(vm.OutputPath, "Inbox"));

        vm.Folders[0].IsChecked = false;
        Assert.False(vm.CanConvert);
    }

    [Fact]
    public async Task Converting_shows_results_by_folder_and_the_skipped_files()
    {
        _temp.WriteEml("Inbox/a.eml", "A");
        _temp.WriteFile("Inbox/b.msg", "junk");
        var vm = await Open("Inbox");

        await vm.ConvertAsync();

        Assert.False(vm.IsBusy);
        Assert.Equal(100, vm.Progress);
        Assert.Equal(MainViewModel.ResultsTab, vm.SelectedTab);
        Assert.StartsWith("Done. Saved 1 file to", vm.Status, StringComparison.Ordinal);
        Assert.Equal([new FolderReport("Inbox", 2, 1)], vm.Results);
        Assert.StartsWith("Skipped b.msg:", vm.Skipped, StringComparison.Ordinal);
        Assert.Equal(_temp.Path, vm.ResultFolder);
    }

    [Fact]
    public async Task Problems_explain_which_setting_to_change()
    {
        _temp.WriteEml("Inbox/a.eml", "A");
        _temp.WriteFile("Inbox.pst", "existing");
        var vm = await Open("Inbox");

        await vm.ConvertAsync();

        Assert.Contains("Replace existing files", vm.Status, StringComparison.Ordinal);
        Assert.False(vm.HasResult);
        Assert.True(vm.CanConvert);
    }

    [Fact]
    public async Task A_missing_folder_is_explained()
    {
        var vm = new MainViewModel();

        await vm.OpenFolderAsync(_temp.Combine("missing"));

        Assert.Contains("doesn't exist", vm.Status, StringComparison.Ordinal);
        Assert.Empty(vm.Folders);
        Assert.False(vm.CanConvert);
    }

    [Fact]
    public async Task Tick_all_and_untick_all_cover_every_folder()
    {
        _temp.WriteEml("Inbox/a.eml", "A");
        _temp.WriteEml("Inbox/Clients/b.eml", "B");
        var vm = await Open("Inbox");

        vm.SetAllFolders(false);
        Assert.Equal(0, vm.SelectedCount);
        Assert.False(vm.CanConvert);

        vm.Folders[0].Children[0].IsChecked = false;
        vm.SetAllFolders(true);
        Assert.Equal(2, vm.SelectedCount);
        Assert.True(vm.CanConvert);
    }

    [Fact]
    public async Task Copying_an_email_gives_its_headers_and_body_as_text()
    {
        _temp.WriteEml("Inbox/a.eml", "Hello", attachment: ("notes.txt", "hi"u8.ToArray()));
        var vm = await Open("Inbox");
        Assert.Equal(string.Empty, vm.PreviewText);

        vm.SelectedMessage = vm.Messages[0];
        await vm.PreviewLoading;

        var lines = vm.PreviewText.Split(Environment.NewLine);
        Assert.Equal("Hello", lines[0]);
        Assert.StartsWith("From: Sender", lines[1], StringComparison.Ordinal);
        Assert.Contains("Attachments: notes.txt", lines);
        Assert.Equal(vm.Preview!.Body, lines[^1]);
    }

    [Fact]
    public async Task Clearing_results_empties_the_results_tab()
    {
        _temp.WriteEml("Inbox/a.eml", "A");
        _temp.WriteFile("Inbox/b.msg", "junk");
        var vm = await Open("Inbox");
        Assert.False(vm.HasResults);
        await vm.ConvertAsync();
        Assert.True(vm.HasResults);

        vm.ClearResults();

        Assert.Empty(vm.Results);
        Assert.False(vm.HasSkipped);
        Assert.False(vm.HasResult);
        Assert.False(vm.HasResults);
        Assert.Equal(MainViewModel.PreviewTab, vm.SelectedTab);
        Assert.StartsWith("Results cleared.", vm.Status, StringComparison.Ordinal);
    }

    [Fact]
    public void About_shows_a_plain_version_and_open_source_parts()
    {
        Assert.Matches(@"^\d+\.\d+\.\d+(-[0-9A-Za-z.]+)?$", AppInfo.Version);
        Assert.All(AppInfo.BuiltWith, part => Assert.Contains("(MIT)", part, StringComparison.Ordinal));
        Assert.StartsWith(AppInfo.Website, AppInfo.ReportProblemPage, StringComparison.Ordinal);
    }
}
