using static BoundContent;
using static EditDocuments;
using static WrappedContent;

/// <summary>
/// A bound content control shows its XML when the file is read, so an edit of its text is written to the XML
/// too, as Word writes it when the reader leaves the control. Without that the next parse of the file, the
/// editor's own after every edit, would put the text back as it was.
/// </summary>
public class BoundControlEditTests
{
    // The control's text typed over: it is the paragraph's one unit
    static byte[] Typed(byte[] docx, string text, int paragraph = 0) =>
        Rewrite(docx, paragraph, Plain, Reads(T(0, text)));

    static string Text(byte[] docx) =>
        string.Join('/', WrappedContent.Parse(docx).Elements.OfType<ParagraphElement>().Select(_ => _.Runs.Text()));

    [Test]
    public async Task Typing_IsKept_InTheXmlTheControlIsBoundTo()
    {
        var docx = Bind(P(Bound("/x:root/x:a")), "<!--kept--><a>held</a><b>other</b>");

        var edited = Typed(docx, "typed & kept");

        await Assert.That(Text(edited)).IsEqualTo("typed & kept");
        await Assert.That(StoresOf(edited)).Contains("<!--kept--><a>typed &amp; kept</a><b>other</b>");
    }

    [Test]
    public async Task Typing_IsKept_InAnAttribute()
    {
        var edited = Typed(Bind(P(Bound("/x:root/x:a/@value")), "<a value=\"held\"/>"), "typed");

        await Assert.That(Text(edited)).IsEqualTo("typed");
        await Assert.That(StoresOf(edited)).Contains("<a value=\"typed\"");
    }

    // Two controls of one node are both what was typed in one, whose text alone the edit changed
    [Test]
    public async Task TheOtherControlsOfANode_FollowIt()
    {
        var docx = Bind(P(Bound("/x:root/x:a")) + P(Bound("/x:root/x:a")), "<a>held</a>");

        await Assert.That(Text(Typed(docx, "typed"))).IsEqualTo("typed/typed");
    }

    // The text Word last saved is not what the XML says. An edit elsewhere is no reason to write it there.
    [Test]
    public async Task AnEditElsewhere_LeavesTheXmlOfAStaleControl()
    {
        var docx = Bind(P(Bound("/x:root/x:a")) + P(R("beside")), "<a>new value</a>");

        var edited = Typed(docx, "typed", 1);

        await Assert.That(Text(edited)).IsEqualTo("new value/typed");
        await Assert.That(StoresOf(edited)).IsEqualTo(StoresOf(docx));
    }

    // A list's node is its item's value, and a date's the date
    [Test]
    [Arguments("<w:comboBox><w:listItem w:displayText=\"Bee\" w:value=\"b\"/></w:comboBox>", "Bee", "b")]
    [Arguments("<w:comboBox><w:listItem w:displayText=\"Bee\" w:value=\"b\"/></w:comboBox>", "Sea", "Sea")]
    [Arguments("<w:date><w:dateFormat w:val=\"d MMMM yyyy\"/><w:lid w:val=\"en-US\"/><w:storeMappedDataAs w:val=\"date\"/></w:date>", "4 March 2026", "2026-03-04")]
    [Arguments("<w:date><w:dateFormat w:val=\"d MMMM yyyy\"/><w:lid w:val=\"en-US\"/><w:storeMappedDataAs w:val=\"dateTime\"/></w:date>", "4 March 2026", "2026-03-04T00:00:00")]
    [Arguments("<w:date><w:dateFormat w:val=\"d MMMM yyyy\"/><w:lid w:val=\"en-US\"/></w:date>", "soon", "soon")]
    public async Task WhatTheXmlSays_IsTheValueShown(string kind, string typed, string value)
    {
        var edited = Typed(Bind(P(Bound("/x:root/x:a", kind)), "<a>held</a>"), typed);

        await Assert.That(StoresOf(edited)).Contains($"<a>{value}</a>");
        await Assert.That(Text(edited)).IsEqualTo(typed);
    }

    // The title is a property of the file, in a part of its own, and a cover page's field in one Word makes
    [Test]
    public async Task ADocumentsProperty_IsWritten()
    {
        const string title = "xmlns:cp='http://schemas.openxmlformats.org/package/2006/metadata/core-properties' xmlns:dc='http://purl.org/dc/elements/1.1/'";
        const string cover = "xmlns:c='http://schemas.microsoft.com/office/2006/coverPageProps'";
        var body = P(Control(Held, Binding("/cp:coreProperties[1]/dc:title[1]", storeId: CoreId, prefixes: title) + TextOnly)) +
                   P(Control(Held, Binding("/c:CoverPageProperties[1]/c:Abstract[1]", storeId: CoverPageId, prefixes: cover) + TextOnly));

        foreach (var core in (string?[]) ["<dc:title>held</dc:title><dc:creator>Ann</dc:creator>", "<dc:creator>Ann</dc:creator>", null])
        {
            var edited = Typed(Typed(With(Document(body), [], core), "A title"), "In short", 1);

            await Assert.That(Text(edited)).IsEqualTo("A title/In short");
            using var stream = new MemoryStream(edited);
            using var package = WordprocessingDocument.Open(stream, false);
            await Assert.That(package.PackageProperties.Title).IsEqualTo("A title");
            await Assert.That(package.PackageProperties.Creator ?? "").IsEqualTo(core == null ? "" : "Ann");
        }
    }

    // Formatted text's node is a file, whose body becomes what the control now holds: bold in it is kept too
    [Test]
    public async Task FormattedText_IsWrittenAsAFile()
    {
        var node = $"<a>{DataBindingTests.FormattedStart}&lt;w:p&gt;&lt;w:r&gt;&lt;w:t&gt;held&lt;/w:t&gt;&lt;/w:r&gt;&lt;/w:p&gt;{DataBindingTests.FormattedEnd}</a>";
        var docx = Bind(Bound("/x:root/x:a", "", P(R("held")), "w15"), node);

        var edited = Rewrite(docx, 0, Plain, Reads(T(0, "held"), T(-1, " and bold", new() {Bold = true})));

        await Assert.That(Text(edited)).IsEqualTo("held and bold");
        await Assert.That(StoresOf(edited)).Contains(" and bold").And.Contains("&lt;w:b").And.Contains("pkg:package");
    }

    // In a header, whose part an edit of the body does not load
    [Test]
    public async Task AControlInAHeader_IsWritten()
    {
        var docx = With(Document(P(R("body")), header: P(Bound("/x:root/x:a"))), [(Store("<a>held</a>"), StoreId)]);

        var edited = Typed(docx, "typed", 1);

        await Assert.That(StoresOf(edited)).Contains("<a>typed</a>");
        await Assert.That(WrappedContent.Parse(edited).Header!.Elements.OfType<ParagraphElement>().Single().Runs.Text()).IsEqualTo("typed");
    }

    // The editor's own way round: the parse reads the tree the edit left, fills the controls in it and puts
    // it back as it was, and the next edit writes it.
    [Test]
    public async Task ALivePackage_IsReadAndEditedAsItsFileIs()
    {
        var docx = Bind(
            P(Bound("/x:root/x:a") + R(" and ") + Bound("/x:root/x:b")) + P(R("beside")),
            "<a>held</a><b>new value</b>");
        byte[] first;
        byte[] second;
        ParsedDocument? borrowed;
        using (DocumentReading.Capture())
        {
            first = Typed(docx, "typed", 1);
            DocumentReading.Borrow(first, _ => DocumentConverter.Parse(_, null, captureSources: true), out borrowed);
            second = Rewrite(first, 0, Plain, Reads(T(0, "again"), T(1, " and "), T(2, "held")));
            DocumentReading.Release(second);
        }

        await Assert.That(string.Join('/', borrowed!.Elements.OfType<ParagraphElement>().Select(_ => _.Runs.Text()))).IsEqualTo("held and new value/typed");
        await Assert.That(Text(second)).IsEqualTo("again and new value/typed");
        await Assert.That(StoresOf(second)).Contains("<a>again</a><b>new value</b>");
    }

    // Two people each in a control of their own write the same part of XML
    [Test]
    public async Task EditsOfTwoControls_AreBothKept()
    {
        var docx = ParagraphIds.StampAll(Bind(P(Bound("/x:root/x:a")) + P(Bound("/x:root/x:b")), "<a>held</a><b>held</b>"));
        byte[] mine;
        byte[] theirs;
        using (ParagraphIds.Stamping())
        {
            mine = Typed(docx, "mine");
            theirs = Typed(docx, "theirs", 1);
        }

        var outcome = DocumentMerge.Merge(docx, mine, theirs);

        await Assert.That(outcome.Refused).IsFalse().Because(outcome.Reason ?? "");
        await Assert.That(Text(outcome.Document!)).IsEqualTo("mine/theirs");
    }

    // XML that cannot be read is not written, nor is the control's text lost
    [Test]
    public async Task AStoreThatCannotBeRead_IsLeft()
    {
        var docx = With(Document(P(Bound("/x:root/x:a"))), [("<root xmlns=\"urn:x\"><a>held</root>", StoreId)]);

        var edited = Typed(docx, "typed");

        await Assert.That(Text(edited)).IsEqualTo("typed");
        await Assert.That(StoresOf(edited)).IsEqualTo(StoresOf(docx));
    }
}
