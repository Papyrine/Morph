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
        return DocumentConverter.ConvertToHtml(
            stream,
            new()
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

    // A paragraph deleted whole (its text and its mark) and one inserted whole, between two kept.
    static readonly byte[] wholeParagraphs = Build(
        P(R("Before.")) +
        "<w:p>" + Mark("del", "Ann", 3) + Del("Ann", 4, "Gone.") + "</w:p>" +
        "<w:p>" + Mark("ins", "Ann", 5) + Ins("Ann", 6, R("New.")) + "</w:p>" +
        P(R("After.")));

    static string WholeParagraphsHtml(HtmlTrackedChanges trackedChanges)
    {
        using var stream = new MemoryStream(wholeParagraphs);
        return DocumentConverter.ConvertToHtml(stream, new HtmlExportOptions
        {
            EmitDocument = false,
            TrackedChanges = trackedChanges
        });
    }

    static int Paragraphs(string html) =>
        html.Split("<p").Length - 1;

    [Test]
    public async Task Accepted_TakesAParagraphDeletedWhole_Away()
    {
        var html = WholeParagraphsHtml(HtmlTrackedChanges.Accepted);

        await Assert.That(Paragraphs(html)).IsEqualTo(3);
        await Assert.That(html).DoesNotContain("Gone.");
        await Assert.That(html).Contains("New.");
    }

    [Test]
    public async Task Rejected_TakesAParagraphInsertedWhole_Away()
    {
        var html = WholeParagraphsHtml(HtmlTrackedChanges.Rejected);

        await Assert.That(Paragraphs(html)).IsEqualTo(3);
        await Assert.That(html).Contains("Gone.");
        await Assert.That(html).DoesNotContain("New.");
    }

    [Test]
    public async Task Markup_KeepsBothParagraphs()
    {
        var html = WholeParagraphsHtml(HtmlTrackedChanges.Markup);

        await Assert.That(Paragraphs(html)).IsEqualTo(4);
    }

    // A centred paragraph whose mark alone was deleted, then a right-aligned one, as Word's markup has them
    // before the second takes the first's properties (Word-probed: accepting keeps the first's).
    const string centred = "<w:jc w:val=\"center\"/>";

    static readonly byte[] deletedMark = Build(
        "<w:p>" + Mark("del", "Ann", 9, centred) + R("First part") + "</w:p>" +
        P(R("second part")).Replace("<w:p>", "<w:p><w:pPr><w:jc w:val=\"right\"/></w:pPr>") +
        P(R("third")));

    // An Enter typed in "First partsecond part": the first paragraph's mark inserted.
    static readonly byte[] insertedMark = Build(
        "<w:p>" + Mark("ins", "Ann", 10, centred) + R("First part") + "</w:p>" +
        P(R("second part")) +
        P(R("third")));

    static string MarkHtml(byte[] package, HtmlTrackedChanges trackedChanges)
    {
        using var stream = new MemoryStream(package);
        return DocumentConverter.ConvertToHtml(stream, new HtmlExportOptions
        {
            EmitDocument = false,
            TrackedChanges = trackedChanges
        });
    }

    [Test]
    public async Task Accepted_JoinsAParagraphWhoseMarkWasDeleted_ToTheNext()
    {
        var html = MarkHtml(deletedMark, HtmlTrackedChanges.Accepted);

        await Assert.That(Paragraphs(html)).IsEqualTo(2);
        await Assert.That(html).Contains("First partsecond part");
        await Assert.That(html).Contains("text-align: center");
        await Assert.That(html).DoesNotContain("text-align: right");
    }

    [Test]
    public async Task Rejected_KeepsAParagraphWhoseMarkWasDeleted()
    {
        var html = MarkHtml(deletedMark, HtmlTrackedChanges.Rejected);

        await Assert.That(Paragraphs(html)).IsEqualTo(3);
    }

    [Test]
    public async Task Rejected_JoinsAParagraphWhoseMarkWasInserted_ToTheNext()
    {
        var html = MarkHtml(insertedMark, HtmlTrackedChanges.Rejected);

        await Assert.That(Paragraphs(html)).IsEqualTo(2);
        await Assert.That(html).Contains("First partsecond part");
        await Assert.That(html).Contains("text-align: center");
    }

    [Test]
    public async Task Accepted_KeepsAParagraphWhoseMarkWasInserted()
    {
        var html = MarkHtml(insertedMark, HtmlTrackedChanges.Accepted);

        await Assert.That(Paragraphs(html)).IsEqualTo(3);
    }

    [Test]
    public async Task Markup_KeepsAParagraphWhoseMarkWasDeleted()
    {
        var html = MarkHtml(deletedMark, HtmlTrackedChanges.Markup);

        await Assert.That(Paragraphs(html)).IsEqualTo(3);
    }

    // Marks deleted one after another join all three.
    [Test]
    public async Task Accepted_JoinsARunOfDeletedMarks()
    {
        var html = MarkHtml(
            Build(
                "<w:p>" + Mark("del", "Ann", 11) + R("One ") + "</w:p>" +
                "<w:p>" + Mark("del", "Ann", 12) + R("two ") + "</w:p>" +
                P(R("three"))),
            HtmlTrackedChanges.Accepted);

        await Assert.That(Paragraphs(html)).IsEqualTo(1);
        await Assert.That(html).Contains("One two three");
    }

    // Word records no deletion of a mark before a table; one that says so anyway has nothing to join.
    [Test]
    public async Task Accepted_LeavesADeletedMarkBeforeATable()
    {
        var html = MarkHtml(
            Build(
                "<w:p>" + Mark("del", "Ann", 13) + R("Before") + "</w:p>" +
                "<w:tbl><w:tr><w:tc>" + P(R("cell")) + "</w:tc></w:tr></w:tbl>" +
                P(R("after"))),
            HtmlTrackedChanges.Accepted);

        await Assert.That(html).Contains("Before");
        await Assert.That(html).Contains("cell");
    }

    [Test]
    public async Task Accepted_JoinsADeletedMark_InACell()
    {
        var cell = "<w:p>" + Mark("del", "Ann", 14) + R("Cell one ") + "</w:p>" + P(R("cell two"));
        var html = MarkHtml(Build($"<w:tbl><w:tr><w:tc>{cell}</w:tc></w:tr></w:tbl>"), HtmlTrackedChanges.Accepted);

        await Assert.That(html).Contains("Cell one cell two");
        await Assert.That(html).DoesNotContain("<br");
    }

    [Test]
    public async Task Accepted_TakesAParagraphDeletedWhole_OutOfACell()
    {
        var cell = P(R("Kept.")) + "<w:p>" + Mark("del", "Ann", 7) + Del("Ann", 8, "Gone.") + "</w:p>";
        using var stream = new MemoryStream(Build($"<w:tbl><w:tr><w:tc>{cell}</w:tc></w:tr></w:tbl>"));
        var html = DocumentConverter.ConvertToHtml(stream, new HtmlExportOptions
        {
            EmitDocument = false,
            TrackedChanges = HtmlTrackedChanges.Accepted
        });

        await Assert.That(html).Contains("Kept.");
        await Assert.That(html).DoesNotContain("Gone.");
        await Assert.That(html).DoesNotContain("<br");
    }
}
