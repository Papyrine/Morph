using static ReviewDocuments;

/// <summary>
/// <see cref="HtmlExportOptions.TrackedChanges"/>: text a tracked change inserted or deleted is written
/// as Word prints it, as <c>&lt;ins&gt;</c>/<c>&lt;del&gt;</c> in its own look, or as though every
/// change were accepted or rejected.
/// </summary>
public class TrackedChangeExportTests
{
    // A coloured insertion beside a deletion, in a paragraph of plain text.
    static readonly byte[] document = Build(
        P(
            R("Keep "),
            Ins("Ann", 1, "<w:r><w:rPr><w:color w:val=\"00AA00\"/></w:rPr><w:t xml:space=\"preserve\">added </w:t></w:r>"),
            Del("Ann", 2, "dropped "),
            R("end.")));

    static string Html(HtmlTrackedChanges trackedChanges, List<ExportWarning>? warnings = null)
    {
        using var stream = new MemoryStream(document);
        return DocumentConverter.ConvertToHtml(stream, new HtmlExportOptions
        {
            EmitDocument = false,
            TrackedChanges = trackedChanges,
            OnWarning = warnings == null ? null : warnings.Add
        });
    }

    [Test]
    public async Task TheParser_KeepsWhichChangeAndTheOwnLook()
    {
        using var stream = new MemoryStream(document);
        var runs = ((ParagraphElement) DocumentConverter.Parse(stream, null).Elements[0]).Runs;
        var added = runs.Single(_ => _.Text == "added ").Properties;

        await Assert.That(added.Revision).IsEqualTo(TrackedRevision.Inserted);
        await Assert.That(added.ColorHex).IsEqualTo("D13438");
        await Assert.That(added.WithoutRevisionMarkup().ColorHex).IsEqualTo("00AA00");
        await Assert.That(added.WithoutRevisionMarkup().Underline).IsFalse();
        await Assert.That(runs.Single(_ => _.Text == "dropped ").Properties.Revision).IsEqualTo(TrackedRevision.Deleted);
    }

    [Test]
    public async Task Printed_IsWordsMarkup()
    {
        var html = Html(HtmlTrackedChanges.Printed);

        await Assert.That(html).DoesNotContain("<ins>");
        await Assert.That(html).Contains("#d13438");
        await Assert.That(html).Contains("added");
        await Assert.That(html).Contains("dropped");
    }

    [Test]
    public async Task Markup_IsInsAndDelInTheTextsOwnLook()
    {
        var html = Html(HtmlTrackedChanges.Markup);

        await Assert.That(html).Contains("<ins>");
        await Assert.That(html).Contains("</ins><del>");
        await Assert.That(html).Contains("dropped </span></del>");
        await Assert.That(html).DoesNotContain("#d13438");
        await Assert.That(html).Contains("#00aa00");
        await Assert.That(html).DoesNotContain("<s>");
    }

    [Test]
    public async Task Accepted_KeepsInsertionsAndLeavesOutDeletions()
    {
        var html = Html(HtmlTrackedChanges.Accepted);

        await Assert.That(html).Contains("added");
        await Assert.That(html).DoesNotContain("dropped");
        await Assert.That(html).DoesNotContain("#d13438");
        await Assert.That(html).Contains("#00aa00");
    }

    [Test]
    public async Task Rejected_KeepsDeletionsAndLeavesOutInsertions()
    {
        var html = Html(HtmlTrackedChanges.Rejected);

        await Assert.That(html).DoesNotContain("added");
        await Assert.That(html).Contains("dropped");
        await Assert.That(html).DoesNotContain("<s>");
    }

    [Test]
    public async Task OnlyPrinted_WarnsOfTheChanges()
    {
        var printed = new List<ExportWarning>();
        var markup = new List<ExportWarning>();
        Html(HtmlTrackedChanges.Printed, printed);
        Html(HtmlTrackedChanges.Markup, markup);

        await Assert.That(printed.Any(_ => _.Message.Contains("tracked changes"))).IsTrue();
        await Assert.That(markup.Any(_ => _.Message.Contains("tracked changes"))).IsFalse();
    }
}
