namespace PSTConverter.Tests;

/// <summary>Checks splitting of contact and calendar files, and the summaries shown before converting.</summary>
public sealed class PimReaderTests : IDisposable
{
    private readonly TempDirectory _temp = new();

    public void Dispose() => _temp.Dispose();

    [Fact]
    public void Vcards_split_one_per_contact_and_folded_lines_are_joined()
    {
        var cards = PimReader.SplitVcards("BEGIN:VCARD\nFN:Jane\n  Doe\nEND:VCARD\nBEGIN:VCARD\r\nFN:John\r\nEND:VCARD\r\n");

        Assert.Equal(2, cards.Count);
        Assert.Equal("Jane Doe", PimReader.Property(cards[0], "FN"));
    }

    [Fact]
    public void Calendars_split_into_events_and_tasks_in_order_with_their_time_zones()
    {
        var path = _temp.WriteIcs("a.ics", "Meeting", "Report");

        var entries = PimReader.SplitCalendar(File.ReadAllText(path));

        Assert.Equal([false, true], entries.Select(e => e.IsTask));
        Assert.Contains("BEGIN:VTIMEZONE", entries[0].Text, StringComparison.Ordinal);
        Assert.Contains("BEGIN:VALARM", entries[0].Text, StringComparison.Ordinal);
        Assert.Equal("Meeting", PimReader.Property(entries[0].Text, "SUMMARY"));
    }

    [Fact]
    public void Summaries_and_previews_describe_each_kind_of_file()
    {
        var eml = new MailFile(_temp.WriteHtmlEml("page.eml", "Hello page"), "page.eml", MailKind.Email);
        var vcf = new MailFile(_temp.WriteVcf("people.vcf", "Jane Doe", "John Roe"), "people.vcf", MailKind.Contact);

        var summary = MailReader.Summarise(eml);
        var preview = MailReader.Preview(eml);

        Assert.Equal(("Sender <sender@example.com>", "Hello page"), (summary.From, summary.Subject));
        Assert.Equal(new DateTimeOffset(2026, 12, 7, 9, 0, 0, TimeSpan.FromHours(3)), summary.Date);
        Assert.Equal("Hello there", preview.Body);
        Assert.Equal("Jane Doe and 1 more contact", MailReader.Summarise(vcf).Subject);
    }
}
