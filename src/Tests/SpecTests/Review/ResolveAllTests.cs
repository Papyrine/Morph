using System.IO.Compression;
using System.Text.RegularExpressions;
using static ReviewDocuments;

// Accepting and rejecting everything leaves no revision behind, whatever it was a revision of and
// whichever part it is in. What each comes to was asked of Word (16.0.20625, 2026-12-24,
// Document.AcceptAllRevisions and RejectAllRevisions over COM) with the markup written here.
public partial class ResolveAllTests
{
    static string List(string level) =>
        $"<w:abstractNum w:abstractNumId=\"0\"><w:lvl w:ilvl=\"0\"><w:start w:val=\"1\"/><w:numFmt w:val=\"decimal\"/><w:lvlText w:val=\"%1.\"/>{level}</w:lvl></w:abstractNum>" +
        "<w:num w:numId=\"1\"><w:abstractNumId w:val=\"0\"/></w:num>";

    // Numbering

    // Word counts it as a revision of the paragraph's formatting, and settles it the same way both
    // times: the paragraph stays numbered. What its numbering was is a w:pPrChange's to say.
    [Test]
    [Arguments(true)]
    [Arguments(false)]
    public async Task NumberingInserted_LosesItsMark_AndTheParagraphStaysNumbered(bool accept)
    {
        var docx = Build(P($"<w:pPr><w:numPr><w:ilvl w:val=\"0\"/><w:numId w:val=\"1\"/><w:ins {By("Ann")}/></w:numPr></w:pPr>", R("One")));
        var change = DocumentReview.Read(docx).Changes.Single();
        await Assert.That(change.Kind).IsEqualTo(ReviewChangeKind.ParagraphFormatting);
        await Assert.That(change.Text).IsEqualTo("One");
        await Assert.That(change.Description).IsEqualTo("Bullets and Numbering");

        await Assert.That(BodyXml(ReviewEditor.ResolveAll(docx, accept)))
            .IsEqualTo(BodyXml(Build(P("<w:pPr><w:numPr><w:ilvl w:val=\"0\"/><w:numId w:val=\"1\"/></w:numPr></w:pPr>", R("One")))));
        await Assert.That(Revisions(ReviewEditor.Resolve(docx, [change.Key], accept))).IsEqualTo("");
    }

    [Test]
    public async Task NumberingInserted_WithTheParagraphsChange_IsOneChange_AndGoesWhenRejected()
    {
        var docx = Build(
            P(
                $"<w:pPr><w:numPr><w:ilvl w:val=\"0\"/><w:numId w:val=\"1\"/><w:ins {By("Ann")}/></w:numPr>" +
                $"<w:pPrChange {By("Ann", 2)}><w:pPr><w:jc w:val=\"right\"/></w:pPr></w:pPrChange></w:pPr>",
                R("One")));
        await Assert.That(DocumentReview.Read(docx).Changes.Count).IsEqualTo(1);

        var accepted = ReviewEditor.ResolveAll(docx, accept: true);
        await Assert.That(Revisions(accepted)).IsEqualTo("");
        await Assert.That(BodyXml(accepted)).Contains("<w:numId w:val=\"1\" /></w:numPr></w:pPr>");

        var rejected = ReviewEditor.ResolveAll(docx, accept: false);
        await Assert.That(Revisions(rejected)).IsEqualTo("");
        await Assert.That(BodyXml(rejected)).Contains("<w:pPr><w:jc w:val=\"right\" /></w:pPr>");
    }

    // The properties a change replaced can hold a revision of their own, which comes back settled.
    [Test]
    public async Task ARevisionInWhatAChangeReplaced_IsNotBroughtBack()
    {
        var docx = Build(
            P(
                $"<w:pPr><w:jc w:val=\"center\"/><w:pPrChange {By("Ann", 2)}><w:pPr><w:numPr><w:ilvl w:val=\"0\"/><w:numId w:val=\"1\"/><w:ins {By("Ann")}/></w:numPr></w:pPr></w:pPrChange></w:pPr>",
                R("One")));

        var rejected = ReviewEditor.ResolveAll(docx, accept: false);

        await Assert.That(Revisions(rejected)).IsEqualTo("");
        await Assert.That(BodyXml(rejected)).Contains("<w:pPr><w:numPr><w:ilvl w:val=\"0\" /><w:numId w:val=\"1\" /></w:numPr></w:pPr>");
    }

    // Content controls

    // A control put round text is written as two ranges, one round each of its tags. Rejecting takes
    // the control off and leaves the text.
    [Test]
    public async Task AControlInsertedRoundText_Rejected_GoesAndLeavesTheText()
    {
        var docx = Build(P(R("a "), Control("Ins", "Ann", R("held")), R(" b")));
        var change = DocumentReview.Read(docx).Changes.Single();
        await Assert.That(change.Kind).IsEqualTo(ReviewChangeKind.Insertion);
        await Assert.That(change.Author).IsEqualTo("Ann");
        await Assert.That(change.Text).IsEqualTo("");
        await Assert.That(change.Description).IsEqualTo("Content control");
        await Assert.That(change.Anchor).IsEqualTo(1);

        foreach (var accepted in new[] {ReviewEditor.ResolveAll(docx, accept: true), ReviewEditor.Resolve(docx, [change.Key], accept: true)})
        {
            await Assert.That(Revisions(accepted)).IsEqualTo("");
            await Assert.That(BodyXml(accepted)).Contains($"<w:sdtContent>{R("held")}</w:sdtContent>");
        }

        foreach (var rejected in new[] {ReviewEditor.ResolveAll(docx, accept: false), ReviewEditor.Resolve(docx, [change.Key], accept: false)})
        {
            await Assert.That(Revisions(rejected)).IsEqualTo("");
            await Assert.That(BodyXml(rejected)).IsEqualTo(Written(P(R("a "), R("held"), R(" b"))));
        }
    }

    [Test]
    public async Task AControlInsertedWithItsText_IsOneInsertion()
    {
        var docx = Build(P(R("a "), Ins("Ann", 5, R("one ")), Control("Ins", "Ann", Ins("Ann", 3, R("held"))), Ins("Ann", 6, R(" two")), R(" b")));
        var change = DocumentReview.Read(docx).Changes.Single();
        await Assert.That(change.Text).IsEqualTo("one held two");

        await Assert.That(Describe(ReviewEditor.Resolve(docx, [change.Key], accept: true))).IsEqualTo("a one held two b¶");
        var rejected = ReviewEditor.Resolve(docx, [change.Key], accept: false);
        await Assert.That(BodyXml(rejected)).IsEqualTo(Written(P(R("a "), R(" b"))));
    }

    [Test]
    public async Task AControlDeletedFromRoundText_Accepted_GoesAndLeavesTheText()
    {
        var docx = Build(P(R("a "), Control("Del", "Ann", R("held")), R(" b")));
        var change = DocumentReview.Read(docx).Changes.Single();
        await Assert.That(change.Kind).IsEqualTo(ReviewChangeKind.Deletion);

        var accepted = ReviewEditor.Resolve(docx, [change.Key], accept: true);
        await Assert.That(BodyXml(accepted)).IsEqualTo(Written(P(R("a "), R("held"), R(" b"))));

        var rejected = ReviewEditor.ResolveAll(docx, accept: false);
        await Assert.That(Revisions(rejected)).IsEqualTo("");
        await Assert.That(BodyXml(rejected)).Contains("<w:sdt");
    }

    [Test]
    [Arguments("MoveFrom", true, false)]
    [Arguments("MoveFrom", false, true)]
    [Arguments("MoveTo", true, true)]
    [Arguments("MoveTo", false, false)]
    public async Task AControlMoved_StaysAtTheEndThatIsKept(string kind, bool accept, bool stays)
    {
        var docx = Build(P(R("a "), Control(kind, "Ann", R("held")), R(" b")));

        var resolved = ReviewEditor.ResolveAll(docx, accept);

        await Assert.That(Revisions(resolved)).IsEqualTo("");
        await Assert.That(BodyXml(resolved).Contains("<w:sdt")).IsEqualTo(stays);
        await Assert.That(Describe(resolved)).IsEqualTo("a held b¶");
    }

    // Round whole paragraphs, the ranges stand between them.
    [Test]
    public async Task AControlRoundParagraphs_IsTakenOffThem()
    {
        var docx = Build(P(R("a")) + Control("Ins", "Ann", P(R("one")) + P(R("two"))) + P(R("b")));
        var change = DocumentReview.Read(docx).Changes.Single();

        await Assert.That(BodyXml(ReviewEditor.Resolve(docx, [change.Key], accept: false)))
            .IsEqualTo(Written(P(R("a")) + P(R("one")) + P(R("two")) + P(R("b"))));
        var accepted = ReviewEditor.ResolveAll(docx, accept: true);
        await Assert.That(Revisions(accepted)).IsEqualTo("");
        await Assert.That(Describe(accepted)).IsEqualTo("a¶one¶two¶b¶");
        await Assert.That(BodyXml(accepted)).Contains("<w:sdt");
    }

    // A control inside the one that goes was not part of the change.
    [Test]
    public async Task AControlInsideTheOneInserted_Stays()
    {
        var docx = Build(P(Control("Ins", "Ann", "<w:sdt><w:sdtPr><w:id w:val=\"5\"/></w:sdtPr><w:sdtContent>" + R("inner") + "</w:sdtContent></w:sdt>")));

        var rejected = ReviewEditor.ResolveAll(docx, accept: false);

        await Assert.That(BodyXml(rejected))
            .IsEqualTo(Written(P("<w:sdt><w:sdtPr><w:id w:val=\"5\"/></w:sdtPr><w:sdtContent>" + R("inner") + "</w:sdtContent></w:sdt>")));
    }

    // Merged cells

    // w:vMerge says what the cell is merged as now, w:vMergeOrig what it was: rest starts a merge,
    // cont goes on with the one above, and neither is a cell of its own.
    [Test]
    [Arguments("w:vMerge=\"rest\"", "w:vMerge=\"cont\"", "restart continue", "- -")]
    [Arguments("w:vMergeOrig=\"rest\"", "w:vMergeOrig=\"cont\"", "- -", "restart continue")]
    [Arguments("w:vMerge=\"cont\" w:vMergeOrig=\"rest\"", "w:vMerge=\"rest\" w:vMergeOrig=\"cont\"", "continue restart", "restart continue")]
    public async Task CellsMerged_AreMergedOnceAccepted_AndAsTheyWereOnceRejected(string first, string second, string accepted, string rejected)
    {
        var docx = Build(Rows($"<w:cellMerge {By("Ann")} {first}/>", $"<w:cellMerge {By("Ann", 2)} {second}/>") + P(R("after")));

        await Assert.That(Merges(ReviewEditor.ResolveAll(docx, accept: true))).IsEqualTo(accepted);
        await Assert.That(Merges(ReviewEditor.ResolveAll(docx, accept: false))).IsEqualTo(rejected);
    }

    // The change has the last word over a w:vMerge beside it, and what it writes goes where the
    // schema has it, ahead of the borders and the shading.
    [Test]
    public async Task ACellsMerge_IsWrittenInTheSchemasOrder()
    {
        static string Properties(string merge, string change) => $"<w:tcW w:w=\"3000\" w:type=\"dxa\"/>{merge}<w:shd w:val=\"clear\" w:fill=\"FF0000\"/>{change}";

        var docx = Build(
            Rows(
                Properties("<w:vMerge/>", $"<w:cellMerge {By("Ann")} w:vMerge=\"rest\"/>"),
                Properties("", $"<w:cellMerge {By("Ann", 2)} w:vMerge=\"cont\"/>")) +
            P(R("after")));

        await Assert.That(BodyXml(ReviewEditor.ResolveAll(docx, accept: true)))
            .IsEqualTo(
                Written(
                    Rows(
                        Properties("<w:vMerge w:val=\"restart\"/>", ""),
                        Properties("<w:vMerge/>", "")) +
                    P(R("after"))));
    }

    // With the cell's formatting changed as well, the properties come back first: they would take the
    // merge off again.
    [Test]
    public async Task ACellsMergeUndone_ComesBackWithItsFormatting()
    {
        static string Formatting(string by) => $"<w:tcPrChange {by}><w:tcPr><w:tcW w:w=\"2000\" w:type=\"dxa\"/></w:tcPr></w:tcPrChange>";

        var docx = Build(
            Rows(
                $"<w:tcW w:w=\"3000\" w:type=\"dxa\"/><w:cellMerge {By("Ann")} w:vMergeOrig=\"rest\"/>" + Formatting(By("Ann", 3)),
                $"<w:tcW w:w=\"3000\" w:type=\"dxa\"/><w:cellMerge {By("Ann", 2)} w:vMergeOrig=\"cont\"/>" + Formatting(By("Ann", 4))) +
            P(R("after")));

        var rejected = ReviewEditor.ResolveAll(docx, accept: false);

        await Assert.That(Merges(rejected)).IsEqualTo("restart continue");
        await Assert.That(BodyXml(rejected)).Contains("<w:tcW w:w=\"2000\" w:type=\"dxa\" /><w:vMerge w:val=\"restart\" />");
        await Assert.That(Revisions(rejected)).IsEqualTo("");
    }

    // A deleted paragraph mark with a table after it

    // The mark that goes joins the paragraph to the next one in the document, which is the table's
    // first: an empty paragraph is simply gone, and text that stays heads the first cell.
    [Test]
    public async Task ADeletedParagraph_BeforeATable_Goes()
    {
        var empty = P(Mark("del", "Ann", 1));
        static string Table(string content) => $"<w:tbl><w:tr><w:tc>{content}</w:tc></w:tr></w:tbl>";

        var cell = Table(P(R("cell")));

        await Assert.That(Accepted(P(R("a")) + empty + cell + P(R("b")))).IsEqualTo("a¶<cell>b¶");
        await Assert.That(Accepted(empty + cell + P(R("b")))).IsEqualTo("<cell>b¶");
        await Assert.That(Accepted(P(R("a")) + empty + empty + cell + P(R("b")))).IsEqualTo("a¶<cell>b¶");
        await Assert.That(Accepted(cell + empty + cell + P(R("b")))).IsEqualTo("<cell><cell>b¶");
        await Assert.That(Accepted(P(R("a")) + P(Mark("del", "Ann", 1), Del("Ann", 2, "gone")) + cell + P(R("b")))).IsEqualTo("a¶<cell>b¶");
        await Assert.That(Accepted(P(R("a")) + P(Mark("del", "Ann", 1), R("stays ")) + cell + P(R("b")))).IsEqualTo("a¶<stays cell>b¶");

        // In a cell of its own, before a table inside it.
        await Assert.That(Accepted(Table(empty + cell + P("")) + P(R("b")))).IsEqualTo("<<cell>>b¶");

        // One inserted and then rejected goes the same way, and one that stays is left where it is.
        var inserted = Build(P(R("a")) + P(Mark("ins", "Ann", 1)) + cell + P(R("b")));
        await Assert.That(Describe(ReviewEditor.ResolveAll(inserted, accept: false))).IsEqualTo("a¶<cell>b¶");
        await Assert.That(Describe(ReviewEditor.ResolveAll(inserted, accept: true))).IsEqualTo("a¶¶<cell>b¶");
    }

    // What hangs off no text still marks a place, and that is now in the cell.
    [Test]
    public async Task ADeletedParagraph_BeforeATable_LeavesItsBookmarkInTheTable()
    {
        var docx = Build(
            P(R("a")) +
            P(Mark("del", "Ann", 1), "<w:bookmarkStart w:id=\"0\" w:name=\"here\"/>", "<w:bookmarkEnd w:id=\"0\"/>") +
            $"<w:tbl><w:tr><w:tc>{P(R("cell"))}</w:tc></w:tr></w:tbl>" +
            P(R("b")));

        await Assert.That(BodyXml(ReviewEditor.ResolveAll(docx, accept: true)))
            .IsEqualTo(
                Written(
                    P(R("a")) +
                    $"<w:tbl><w:tr><w:tc>{P("<w:bookmarkStart w:id=\"0\" w:name=\"here\"/>", "<w:bookmarkEnd w:id=\"0\"/>", R("cell"))}</w:tc></w:tr></w:tbl>" +
                    P(R("b"))));
    }

    // A table that goes too is not what follows: its rows go first.
    [Test]
    public async Task ADeletedParagraph_BeforeADeletedTable_JoinsWhatIsAfterTheTable()
    {
        var table = $"<w:tbl><w:tr><w:trPr><w:del {By("Ann", 5)}/></w:trPr><w:tc>{P(R("cell"))}</w:tc></w:tr></w:tbl>";

        await Assert.That(Accepted(P(R("a")) + P(Mark("del", "Ann", 1)) + table + P(R("b")))).IsEqualTo("a¶b¶");
        await Assert.That(Accepted(P(R("a")) + P(Mark("del", "Ann", 1), R("stays ")) + table + P(R("b")))).IsEqualTo("a¶stays b¶");
    }

    // Before a content control an empty paragraph goes as well. With text in it Word joins the two
    // only where the control holds one paragraph, by making it a control within the line; here the
    // paragraph is left apart, as Word leaves it before a control of two.
    [Test]
    public async Task ADeletedParagraph_BeforeAControl_GoesWhenItIsEmpty()
    {
        static string Held(string content) => $"<w:sdt><w:sdtPr><w:id w:val=\"7\"/></w:sdtPr><w:sdtContent>{content}</w:sdtContent></w:sdt>";

        var held = Held(P(R("one")) + P(R("two")));

        await Assert.That(Accepted(P(R("a")) + P(Mark("del", "Ann", 1)) + held + P(R("b")))).IsEqualTo("a¶one¶two¶b¶");
        await Assert.That(Accepted(P(R("a")) + P(Mark("del", "Ann", 1), Del("Ann", 2, "gone")) + held + P(R("b")))).IsEqualTo("a¶one¶two¶b¶");
        await Assert.That(Accepted(P(R("a")) + P(Mark("del", "Ann", 1), R("stays")) + held + P(R("b")))).IsEqualTo("a¶stays¶one¶two¶b¶");
    }

    // Styles, numbering and comments

    [Test]
    public async Task ChangesInAStyle_AreOneChange_AndAreSettled()
    {
        static string Changed(string paragraph, string characters) =>
            "<w:style w:type=\"paragraph\" w:customStyle=\"1\" w:styleId=\"Changed\"><w:name w:val=\"Changed\"/>" +
            $"<w:pPr><w:jc w:val=\"center\"/>{paragraph}</w:pPr><w:rPr><w:b/>{characters}</w:rPr></w:style>";

        var docx = Build(
            P("<w:pPr><w:pStyle w:val=\"Changed\"/></w:pPr>", R("One")),
            styles: Changed(
                $"<w:pPrChange {By("Ann")}><w:pPr><w:jc w:val=\"right\"/></w:pPr></w:pPrChange>",
                $"<w:rPrChange {By("Ann", 2)}><w:rPr><w:i/></w:rPr></w:rPrChange>"));

        var change = DocumentReview.Read(docx).Changes.Single();
        await Assert.That(change.Kind).IsEqualTo(ReviewChangeKind.StyleFormatting);
        await Assert.That(change.Part).IsEqualTo(ReviewPart.Styles);
        await Assert.That(change.Author).IsEqualTo("Ann");
        await Assert.That(change.Text).IsEqualTo("Changed");
        await Assert.That(change.Description).IsEqualTo("Font: Bold, Not Italic, Centered");
        await Assert.That(change.Anchor).IsEqualTo(-1);

        foreach (var accepted in new[] {ReviewEditor.ResolveAll(docx, accept: true), ReviewEditor.Resolve(docx, [change.Key], accept: true)})
        {
            await Assert.That(Revisions(accepted)).IsEqualTo("");
            await Assert.That(Styles(accepted)).IsEqualTo(Styles(Build("", styles: Changed("", ""))));
        }

        foreach (var rejected in new[] {ReviewEditor.ResolveAll(docx, accept: false), ReviewEditor.Resolve(docx, [change.Key], accept: false)})
        {
            await Assert.That(Revisions(rejected)).IsEqualTo("");
            await Assert.That(Styles(rejected))
                .IsEqualTo(Styles(Build("", styles: Changed("", "").Replace("center", "right").Replace("<w:b/>", "<w:i/>"))));
        }
    }

    // Word counts no revision for these, and settles them with the rest.
    [Test]
    public async Task ChangesInTheNumbering_AreSettled()
    {
        var docx = Build(
            P("<w:pPr><w:numPr><w:ilvl w:val=\"0\"/><w:numId w:val=\"1\"/></w:numPr></w:pPr>", R("One")),
            numbering: List(
                $"<w:pPr><w:ind w:left=\"720\"/><w:pPrChange {By("Ann")}><w:pPr><w:ind w:left=\"360\"/></w:pPr></w:pPrChange></w:pPr>" +
                $"<w:rPr><w:b/><w:rPrChange {By("Ann", 2)}><w:rPr><w:i/></w:rPr></w:rPrChange></w:rPr>"));

        await Assert.That(DocumentReview.Read(docx).Changes).IsEmpty();
        await Assert.That(Numbering(ReviewEditor.ResolveAll(docx, accept: true)))
            .IsEqualTo(Numbering(Build("", numbering: List("<w:pPr><w:ind w:left=\"720\"/></w:pPr><w:rPr><w:b/></w:rPr>"))));
        await Assert.That(Numbering(ReviewEditor.ResolveAll(docx, accept: false)))
            .IsEqualTo(Numbering(Build("", numbering: List("<w:pPr><w:ind w:left=\"360\"/></w:pPr><w:rPr><w:i/></w:rPr>"))));

        static string Numbering(byte[] docx) =>
            Read(docx, _ => _.MainDocumentPart!.NumberingDefinitionsPart!.Numbering!.InnerXml);
    }

    [Test]
    public async Task ChangesInAComment_AreSettled()
    {
        var docx = Build(
            P("<w:commentRangeStart w:id=\"0\"/>", R("One"), "<w:commentRangeEnd w:id=\"0\"/>", "<w:r><w:commentReference w:id=\"0\"/></w:r>"),
            comments: $"<w:comment w:id=\"0\" w:author=\"Bob\">{P(R("kept "), Ins("Ann", 1, R("typed ")), Del("Ann", 2, "gone "))}</w:comment>");

        var accepted = ReviewEditor.ResolveAll(docx, accept: true);
        await Assert.That(DescribeComments(accepted)).IsEqualTo("0 Bob: kept typed ");
        await Assert.That(Revisions(accepted)).IsEqualTo("");

        var rejected = ReviewEditor.ResolveAll(docx, accept: false);
        await Assert.That(DescribeComments(rejected)).IsEqualTo("0 Bob: kept gone ");
        await Assert.That(Revisions(rejected)).IsEqualTo("");
    }

    // A part with nothing to settle is not written again: to a session of several editors it would be
    // a change of this one's.
    [Test]
    public async Task APartWithoutRevisions_IsLeftAsItIs()
    {
        const string style = "<w:style w:type=\"paragraph\" w:styleId=\"Kept\"><w:name w:val=\"Kept\"/><w:pPr><w:ind w:left=\"720\"/></w:pPr></w:style>";
        var docx = Build(P(Ins("Ann", 1, R("One"))), styles: style, numbering: List(""));
        var spaced = Rewritten(docx, "word/styles.xml", _ => _.Replace("><", ">\n<"));

        var accepted = ReviewEditor.ResolveAll(spaced, accept: true);

        await Assert.That(Describe(accepted)).IsEqualTo("One¶");
        await Assert.That(Entries(accepted)["word/styles.xml"]).IsEqualTo(Entries(spaced)["word/styles.xml"]);
    }

    static string Styles(byte[] docx) =>
        Read(docx, _ => _.MainDocumentPart!.StyleDefinitionsPart!.Styles!.InnerXml);

    static string Accepted(string body)
    {
        var accepted = ReviewEditor.ResolveAll(Build(body), accept: true);
        if (Revisions(accepted) is { Length: > 0 } left)
        {
            return $"{Describe(accepted)} leaves {left}";
        }

        return Describe(accepted);
    }

    // A content control with a range round each of its tags, as Word writes one put in, taken out or
    // moved under tracking.
    static string Control(string kind, string author, string content) =>
        $"<w:customXml{kind}RangeStart {By(author, 71)}/><w:sdt><w:sdtPr><w:id w:val=\"77\"/></w:sdtPr><w:sdtContent>" +
        $"<w:customXml{kind}RangeEnd w:id=\"71\"/>{content}<w:customXml{kind}RangeStart {By(author, 72)}/>" +
        $"</w:sdtContent></w:sdt><w:customXml{kind}RangeEnd w:id=\"72\"/>";

    static string Rows(params string[] cellProperties) =>
        "<w:tbl>" +
        string.Concat(cellProperties.Select((properties, index) => $"<w:tr><w:tc><w:tcPr>{properties}</w:tcPr>{P(R($"r{index}"))}</w:tc></w:tr>")) +
        "</w:tbl>";

    static string Merges(byte[] docx) =>
        Read(
            docx,
            _ => string.Join(
                ' ',
                _.MainDocumentPart!.Document!.Descendants<DocumentFormat.OpenXml.Wordprocessing.TableCell>()
                    .Select(cell => cell.TableCellProperties?.VerticalMerge is { } merge ? merge.Val?.InnerText ?? "continue" : "-")));

    // The body as the package writes it, to compare an edited one with.
    static string Written(string body) =>
        BodyXml(Build(body));

    // Every revision left in the package, by element name.
    static string Revisions(byte[] docx) =>
        string.Join(
            ' ',
            Entries(docx)
                .Where(_ => _.Key.EndsWith(".xml", StringComparison.Ordinal))
                .SelectMany(_ => Revision().Matches(_.Value).Select(match => match.Groups[1].Value)));

    [GeneratedRegex(@"<w:(ins|del|move(?:From|To)\w*|\w+Change|cell(?:Ins|Del|Merge)|customXml\w+Range\w+)\b")]
    private static partial Regex Revision();

    static Dictionary<string, string> Entries(byte[] docx)
    {
        using var archive = new ZipArchive(new MemoryStream(docx));
        return archive.Entries.ToDictionary(_ => _.FullName, Text);

        static string Text(ZipArchiveEntry entry)
        {
            using var reader = new StreamReader(entry.Open());
            return reader.ReadToEnd();
        }
    }

    static byte[] Rewritten(byte[] docx, string part, Func<string, string> rewrite)
    {
        var text = rewrite(Entries(docx)[part]);
        using var stream = new MemoryStream();
        stream.Write(docx);
        using (var archive = new ZipArchive(stream, ZipArchiveMode.Update, leaveOpen: true))
        {
            archive.GetEntry(part)!.Delete();
            using var writer = new StreamWriter(archive.CreateEntry(part).Open());
            writer.Write(text);
        }

        return stream.ToArray();
    }
}
