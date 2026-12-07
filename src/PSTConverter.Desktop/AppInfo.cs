using System.Reflection;

namespace PSTConverter.Desktop;

/// <summary>App name, version, licence and links for the menus and About window.</summary>
public static class AppInfo
{
    public const string Name = "PSTConverter";

    public const string Website = "https://github.com/harontaiko/PSTConverter";

    public const string HelpPage = Website + "#use-the-desktop-app";

    public const string ReportProblemPage = Website + "/issues/new";

    public const string ReleasesPage = Website + "/releases";

    public const string Licence = "Free and open source under the MIT licence.";

    public static string Version { get; } = ReadVersion();

    public static IReadOnlyList<string> BuiltWith { get; } =
    [
        "PstBuilder (MIT) writes the .pst file",
        "MimeKit (MIT) reads and writes .eml files",
        "MsgReader (MIT) reads .msg files",
        "MsgKit (MIT) writes .msg files",
        "Avalonia (MIT) draws the window",
    ];

    public static string BuiltWithText => string.Join(Environment.NewLine, BuiltWith);

    private static string ReadVersion()
    {
        var version = typeof(AppInfo).Assembly.GetCustomAttribute<AssemblyInformationalVersionAttribute>()?.InformationalVersion ?? "1.0.0";
        var build = version.IndexOf('+', StringComparison.Ordinal);
        return build < 0 ? version : version[..build];
    }
}
