using System.Text;
using System.Text.RegularExpressions;

namespace PSTConverter;

public sealed record CalendarEntry(string Text, bool IsTask);

/// <summary>Splits .vcf and .ics files into single entries for PstBuilder.</summary>
public static partial class PimReader
{
    public static IReadOnlyList<string> SplitVcards(string text) =>
        Blocks(Unfold(text), "VCARD").Select(b => b.Text).ToList();

    public static IReadOnlyList<CalendarEntry> SplitCalendar(string text)
    {
        var unfolded = Unfold(text);
        var timeZones = string.Concat(Blocks(unfolded, "VTIMEZONE").Select(b => b.Text));
        return Blocks(unfolded, "VEVENT", "VTODO")
            .Select(b => new CalendarEntry(
                $"BEGIN:VCALENDAR\r\nVERSION:2.0\r\nPRODID:-//PSTConverter//EN\r\n{timeZones}{b.Text}END:VCALENDAR\r\n",
                b.Component == "VTODO"))
            .ToList();
    }

    public static string? Property(string entry, string name)
    {
        var match = Regex.Match(entry, $@"^{Regex.Escape(name)}(;[^:\r\n]*)?:(?<value>[^\r\n]*)", RegexOptions.Multiline | RegexOptions.IgnoreCase);
        return match.Success ? match.Groups["value"].Value.Replace("\\,", ",").Replace("\\;", ";").Trim() : null;
    }

    private static IEnumerable<(string Component, string Text)> Blocks(string text, params string[] components)
    {
        var block = new StringBuilder();
        string? current = null;
        var depth = 0;

        foreach (var line in text.Split('\n'))
        {
            var trimmed = line.TrimEnd('\r');
            if (current is null)
            {
                current = components.FirstOrDefault(c => trimmed.Equals($"BEGIN:{c}", StringComparison.OrdinalIgnoreCase));
                if (current is null)
                {
                    continue;
                }
            }
            else if (trimmed.Equals($"BEGIN:{current}", StringComparison.OrdinalIgnoreCase))
            {
                depth++;
            }

            block.Append(trimmed).Append("\r\n");

            if (trimmed.Equals($"END:{current}", StringComparison.OrdinalIgnoreCase) && depth-- == 0)
            {
                yield return (current, block.ToString());
                block.Clear();
                current = null;
                depth = 0;
            }
        }
    }

    private static string Unfold(string text) => FoldedLine().Replace(text, string.Empty);

    [GeneratedRegex(@"\r?\n[ \t]")]
    private static partial Regex FoldedLine();
}
