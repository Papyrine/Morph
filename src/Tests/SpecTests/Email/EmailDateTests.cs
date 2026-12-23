/// <summary>
/// The date an email's header block shows for what its <c>Date</c> header says (RFC 5322 section 3.3, and
/// the forms before it that section 4.3 has a reader take).
/// </summary>
public class EmailDateTests
{
    [Test]
    [Arguments("Tue, 3 Mar 2026 09:15:00 +1100", "Tuesday, 03 March 2026 09:15 +11:00")]
    [Arguments("3 Mar 2026 09:15 -0330", "Tuesday, 03 March 2026 09:15 -03:30")]
    [Arguments("tue, 03 mar 2026 9:15:00 +0000", "Tuesday, 03 March 2026 09:15 +00:00")]
    // The day of the month and not the day of the week, where they disagree.
    [Arguments("Mon, 3 Mar 2026 09:15:00 +1100", "Tuesday, 03 March 2026 09:15 +11:00")]
    // A leap second, which is a minute .NET has no 60th second for.
    [Arguments("Wed, 31 Dec 2008 23:59:60 +0000", "Wednesday, 31 December 2008 23:59 +00:00")]
    // Comments, which may stand between any two parts, nest, and hold a parenthesis behind a backslash.
    [Arguments("Tue, 3 Mar 2026 09:15:00 +0200 (CEST)", "Tuesday, 03 March 2026 09:15 +02:00")]
    [Arguments("Tue, 3 (third) Mar 2026 09:15:00 +0200 (a \\) (b) c)", "Tuesday, 03 March 2026 09:15 +02:00")]
    [Arguments("Tue, 3 Mar 2026 09:15:00 +0200 CEST", "Tuesday, 03 March 2026 09:15 +02:00")]
    // An offset written after GMT or UTC, which some mailers do, is the offset from it.
    [Arguments("Tue, 3 Mar 2026 09:15:00 GMT+0200", "Tuesday, 03 March 2026 09:15 +02:00")]
    [Arguments("Tue, 3 Mar 2026 09:15:00 UTC-05:30", "Tuesday, 03 March 2026 09:15 -05:30")]
    [Arguments("Tue, 3 Mar 2026 09:15:00 +02:00", "Tuesday, 03 March 2026 09:15 +02:00")]
    // The zones named in section 4.3.
    [Arguments("Tue, 3 Mar 2026 09:15:00 GMT", "Tuesday, 03 March 2026 09:15 +00:00")]
    [Arguments("Tue, 3 Mar 2026 09:15:00 EST", "Tuesday, 03 March 2026 09:15 -05:00")]
    [Arguments("Tue, 3 Mar 2026 09:15:00 PDT", "Tuesday, 03 March 2026 09:15 -07:00")]
    // A zone of any other name, and none, say nothing of where the sender was: as -0000 does.
    [Arguments("Tue, 3 Mar 2026 09:15:00 -0000", "Tuesday, 03 March 2026 09:15 +00:00")]
    [Arguments("Tue, 3 Mar 2026 09:15:00 AEDT", "Tuesday, 03 March 2026 09:15 +00:00")]
    [Arguments("Tue, 3 Mar 2026 09:15:00 +9900", "Tuesday, 03 March 2026 09:15 +00:00")]
    [Arguments("Tue, 3 Mar 2026 09:15:00", "Tuesday, 03 March 2026 09:15 +00:00")]
    // Years of two digits and of three.
    [Arguments("3 Mar 26 09:15 GMT", "Tuesday, 03 March 2026 09:15 +00:00")]
    [Arguments("3 Mar 98 09:15 GMT", "Tuesday, 03 March 1998 09:15 +00:00")]
    [Arguments("3 Mar 126 09:15 GMT", "Tuesday, 03 March 2026 09:15 +00:00")]
    // Not a mail date at all, but plainly one.
    [Arguments("2026-03-03T09:15:00+11:00", "Tuesday, 03 March 2026 09:15 +11:00")]
    [Arguments("2026-03-03 09:15:00", "Tuesday, 03 March 2026 09:15 +00:00")]
    [Arguments("3 Mar 2026 09:15:00 PM +0200", "Tuesday, 03 March 2026 21:15 +02:00")]
    [Arguments("3-Mar-2026 09:15:00.250 +0200", "Tuesday, 03 March 2026 09:15 +02:00")]
    // Folded over two lines.
    [Arguments("Tue, 3 Mar 2026\r\n 09:15:00 +1100", "Tuesday, 03 March 2026 09:15 +11:00")]
    public async Task A_date_is_shown_in_the_senders_time(string header, string shown) =>
        await Assert.That(Shown($"Date: {header}\r\n")).IsEqualTo(shown);

    // As with no header at all. The time it is read at, which stood there, is when nothing happened.
    [Test]
    [Arguments("")]
    [Arguments("yesterday")]
    [Arguments("09:15")]
    [Arguments("3 Mar")]
    [Arguments("Tue, 31 Feb 2026 09:15:00 +1100")]
    [Arguments("Tue, 3 Mar 2026 25:15:00 +1100")]
    [Arguments("Tue, 3 Mar 2026 09:15:61 +1100")]
    [Arguments("Mon, 1 Jan 0001 00:00:00 +0200")]
    [Arguments("99999999999999999999")]
    public async Task An_unreadable_date_is_left_out(string header) =>
        await Assert.That(Shown($"Date: {header}\r\n")).IsNull();

    [Test]
    public async Task A_message_with_no_date_shows_none() =>
        await Assert.That(Shown("")).IsNull();

    // The day it was delivered is a header of its own, whichever comes first.
    [Test]
    public async Task The_day_it_was_delivered_is_not_the_date()
    {
        const string date = "Date: Tue, 3 Mar 2026 09:15:00 +1100\r\n";
        const string delivered = "Delivery-Date: Thu, 5 Mar 2026 10:00:00 +1100\r\n";

        await Assert.That(Shown(date + delivered)).IsEqualTo("Tuesday, 03 March 2026 09:15 +11:00");
        await Assert.That(Shown(delivered + date)).IsEqualTo("Tuesday, 03 March 2026 09:15 +11:00");
        await Assert.That(Shown(delivered)).IsNull();
    }

    // What the header block's Date line says; null when it has none.
    static string? Shown(string headers)
    {
        var message = $"From: a@example.org\r\n{headers}Subject: Hello\r\nContent-Type: text/plain\r\n\r\nHello\r\n";
        using var stream = new MemoryStream(Encoding.ASCII.GetBytes(message));
        var html = EmailConverter.ConvertToHtml(stream);
        var line = Regex.Match(html, "<b>Date:</b> ([^<]*)");
        if (line.Success)
        {
            return line.Groups[1].Value;
        }

        return null;
    }
}
