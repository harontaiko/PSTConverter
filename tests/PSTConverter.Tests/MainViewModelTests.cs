using PSTConverter.Desktop;

namespace PSTConverter.Tests;

/// <summary>Checks the desktop app's behaviour through its view model, without opening a window.</summary>
public sealed class MainViewModelTests : IDisposable
{
    private readonly TempDirectory _temp = new();

    public void Dispose() => _temp.Dispose();

    [Fact]
    public void Choosing_a_folder_fills_in_the_output_and_folder_name()
    {
        var vm = new MainViewModel();
        Assert.False(vm.CanConvert);

        vm.InputFolder = _temp.Combine("Inbox");

        Assert.Equal(_temp.Combine("Inbox.pst"), vm.OutputFile);
        Assert.Equal("Inbox", vm.FolderName);
        Assert.True(vm.CanConvert);
    }

    [Fact]
    public void Values_the_person_typed_survive_choosing_another_folder()
    {
        var vm = new MainViewModel { InputFolder = _temp.Combine("Inbox") };
        vm.OutputFile = _temp.Combine("backup.pst");

        vm.InputFolder = _temp.Combine("Sent");

        Assert.Equal(_temp.Combine("backup.pst"), vm.OutputFile);
        Assert.Equal("Sent", vm.FolderName);
    }

    [Fact]
    public async Task Converting_shows_a_summary_the_skipped_files_and_where_the_pst_is()
    {
        _temp.WriteEml("Inbox/a.eml", "A");
        _temp.WriteFile("Inbox/b.msg", "junk");
        var vm = new MainViewModel { InputFolder = _temp.Combine("Inbox") };

        await vm.ConvertAsync();

        Assert.False(vm.IsBusy);
        Assert.Equal(100, vm.Progress);
        Assert.StartsWith("Done. Added 1 message to", vm.Status, StringComparison.Ordinal);
        Assert.Contains("1 file couldn't be read", vm.Status, StringComparison.Ordinal);
        Assert.StartsWith("Skipped b.msg:", vm.Log, StringComparison.Ordinal);
        Assert.Equal(_temp.Path, vm.ResultFolder);
        Assert.Equal(["Inbox=1"], Pst.Describe(vm.OutputFile, "Inbox"));
    }

    [Fact]
    public async Task Problems_explain_which_setting_to_change()
    {
        _temp.WriteEml("Inbox/a.eml", "A");
        _temp.WriteFile("Inbox.pst", "existing");
        var vm = new MainViewModel { InputFolder = _temp.Combine("Inbox") };

        await vm.ConvertAsync();

        Assert.Contains("Replace the file if it already exists", vm.Status, StringComparison.Ordinal);
        Assert.False(vm.HasResult);
        Assert.True(vm.CanConvert);
    }
}
