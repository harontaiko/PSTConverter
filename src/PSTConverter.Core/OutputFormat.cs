namespace PSTConverter;

/// <summary>What a conversion produces.</summary>
public enum OutputFormat
{
    Pst,
    Eml,
    Msg,
    Html,
    Mbox,
}

/// <summary>Names and file conventions for each <see cref="OutputFormat"/>.</summary>
public static class OutputFormats
{
    public static IReadOnlyList<OutputFormat> All { get; } = Enum.GetValues<OutputFormat>();

    /// <summary>True when the output is one file (a .pst); false when it's a folder of files.</summary>
    public static bool IsSingleFile(this OutputFormat format) => format == OutputFormat.Pst;

    public static string DisplayName(this OutputFormat format) => format switch
    {
        OutputFormat.Pst => "Outlook data file (.pst)",
        OutputFormat.Eml => "Email files (.eml)",
        OutputFormat.Msg => "Outlook messages (.msg)",
        OutputFormat.Html => "Web pages (.html)",
        OutputFormat.Mbox => "Mailbox files (.mbox)",
        _ => throw new ArgumentOutOfRangeException(nameof(format)),
    };

    public static string CommandName(this OutputFormat format) => format.ToString().ToLowerInvariant();

    public static bool TryParse(string value, out OutputFormat format) =>
        Enum.TryParse(value.Trim().TrimStart('.'), ignoreCase: true, out format) && Enum.IsDefined(format);
}
