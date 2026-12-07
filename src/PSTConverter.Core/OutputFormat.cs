namespace PSTConverter;

public enum OutputFormat
{
    Pst,
    Eml,
    Msg,
    Html,
    Mbox,
}

public static class OutputFormats
{
    public static IReadOnlyList<OutputFormat> All { get; } = Enum.GetValues<OutputFormat>();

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
