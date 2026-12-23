using DocumentFormat.OpenXml.Wordprocessing;
using static EditDocuments;
using static ReviewDocuments;

// What Update Table makes of a TOC field by its instruction. The answers are Word's: 16.0.20625 over COM,
// 2026-12-24, each instruction put in the document below and its field updated.
public class ContentsFieldTests
{
    const string styles =
        "<w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Normal\"><w:name w:val=\"Normal\"/></w:style>" +
        "<w:style w:type=\"paragraph\" w:styleId=\"Heading1\"><w:name w:val=\"heading 1\"/><w:basedOn w:val=\"Normal\"/><w:pPr><w:outlineLvl w:val=\"0\"/></w:pPr></w:style>" +
        "<w:style w:type=\"paragraph\" w:styleId=\"Heading2\"><w:name w:val=\"heading 2\"/><w:basedOn w:val=\"Normal\"/><w:pPr><w:outlineLvl w:val=\"1\"/></w:pPr></w:style>" +
        "<w:style w:type=\"paragraph\" w:styleId=\"Caption\"><w:name w:val=\"caption\"/><w:basedOn w:val=\"Normal\"/></w:style>" +
        "<w:style w:type=\"paragraph\" w:customStyle=\"1\" w:styleId=\"ClauseId\"><w:name w:val=\"Clause\"/><w:basedOn w:val=\"Normal\"/></w:style>" +
        "<w:style w:type=\"paragraph\" w:customStyle=\"1\" w:styleId=\"OtherId\"><w:name w:val=\"Other Clause\"/><w:basedOn w:val=\"ClauseId\"/></w:style>";

    static string Styled(string style, params string[] content) =>
        P([$"<w:pPr><w:pStyle w:val=\"{style}\"/></w:pPr>", .. content]);

    static string Number(string name, string result, string more = "") =>
        $"<w:fldSimple w:instr=\" SEQ {name} \\* ARABIC {more}\">{R(result)}</w:fldSimple>";

    static string Caption(string label, string number, string text) =>
        Styled("Caption", R(label + " "), Number(label, number), R(text));

    static string Mark(string type) =>
        $"<w:r><w:fldChar w:fldCharType=\"{type}\"/></w:r>";

    static string Code(string text) =>
        $"<w:r><w:instrText xml:space=\"preserve\">{text}</w:instrText></w:r>";

    static string Table(string instruction, string result = "old") =>
        Mark("begin") + Code($" {instruction} ") + Mark("separate") + R(result) + Mark("end");

    static readonly string content =
        Styled("Heading1", R("One")) +
        Caption("Figure", "1", " A cat") +
        Caption("Table", "1", " Numbers") +
        Styled("ClauseId", R("A clause")) +
        P("<w:bookmarkStart w:id=\"1\" w:name=\"part\"/>", R("Body")) +
        Styled("Heading2", R("Two")) +
        Caption("Figure", "2", " A dog") +
        Styled("OtherId", R("Another clause")) +
        P("<w:bookmarkEnd w:id=\"1\"/>", R("Body")) +
        Styled("Heading1", R("Three"));

    static byte[] With(string body, string table) =>
        Build(body + table, styles: styles);

    // The paragraphs in a style of a table's, as "style: text", a tab written as >.
    static string Entries(byte[] docx) =>
        Read(
            docx,
            _ => string.Join(
                " | ",
                _.MainDocumentPart!.Document!.Body!.Descendants<Paragraph>()
                    .Where(paragraph => paragraph.ParagraphProperties?.ParagraphStyleId?.Val?.Value is { } style &&
                                        (style.StartsWith("TOC", StringComparison.Ordinal) || style == "TableofFigures"))
                    .Select(paragraph => $"{paragraph.ParagraphProperties!.ParagraphStyleId!.Val!.Value}: {Text(paragraph)}")));

    static string Text(Paragraph paragraph) =>
        string.Concat(
            paragraph.Descendants()
                .Select(_ => _ switch
                {
                    Text text => text.Text,
                    TabChar when _.Parent is DocumentFormat.OpenXml.Wordprocessing.Run => ">",
                    Break => "/",
                    _ => ""
                }));

    [Test]
    [Arguments("TOC \\h \\z \\c \"Figure\"", "TableofFigures: Figure 1 A cat>1 | TableofFigures: Figure 2 A dog>1")]
    [Arguments("TOC \\c \"Figure\"", "TableofFigures: Figure 1 A cat>1 | TableofFigures: Figure 2 A dog>1")]
    [Arguments("TOC \\h \\z \\c \"figure\"", "TableofFigures: Figure 1 A cat>1 | TableofFigures: Figure 2 A dog>1")]
    [Arguments("TOC \\h \\z \\c Figure", "TableofFigures: Figure 1 A cat>1 | TableofFigures: Figure 2 A dog>1")]
    [Arguments("TOC \\h \\z \\c \"Table\"", "TableofFigures: Table 1 Numbers>1")]
    [Arguments("TOC \\o \"1-3\" \\h \\z \\c \"Figure\"", "TableofFigures: One>1 | TableofFigures: Figure 1 A cat>1 | TableofFigures: Two>1 | TableofFigures: Figure 2 A dog>1 | TableofFigures: Three>1")]
    [Arguments("TOC \\u \\h \\z \\c \"Figure\"", "TableofFigures: Figure 1 A cat>1 | TableofFigures: Figure 2 A dog>1")]
    [Arguments("TOC \\h \\z \\c \"Figure\" \\b part", "TableofFigures: Figure 2 A dog>1")]
    [Arguments("TOC \\h \\z \\c \"Figure\" \\t \"Clause,1\"", "TableofFigures: Figure 1 A cat>1 | TableofFigures: A clause>1 | TableofFigures: Figure 2 A dog>1")]
    [Arguments("TOC \\h \\z \\n \\c \"Figure\"", "TableofFigures: Figure 1 A cat | TableofFigures: Figure 2 A dog")]
    [Arguments("TOC \\h \\z \\a \"Figure\"", "TableofFigures: A cat>1 | TableofFigures: A dog>1")]
    [Arguments("TOC \\h \\z \\t \"Clause,1\"", "TOC1: A clause>1")]
    [Arguments("TOC \\h \\z \\t \"Clause,1,Other Clause,2\"", "TOC1: A clause>1 | TOC2: Another clause>1")]
    [Arguments("TOC \\o \"1-3\" \\h \\z \\t \"Clause,2\"", "TOC1: One>1 | TOC2: A clause>1 | TOC2: Two>1 | TOC1: Three>1")]
    [Arguments("TOC \\o \"1-3\" \\h \\z \\b part", "TOC2: Two>1")]
    [Arguments("TOC \\o \"1-3\" \\h \\z \\b \"part\"", "TOC2: Two>1")]
    [Arguments("TOC \\h \\z \\u", "TOC1: One>1 | TOC2: Two>1 | TOC1: Three>1")]
    [Arguments("TOC \\h \\z", "TOC1: One>1 | TOC2: Two>1 | TOC1: Three>1")]
    [Arguments("TOC \\o \\h \\z \\u", "TOC1: One>1 | TOC2: Two>1 | TOC1: Three>1")]
    [Arguments("TOC \\o \"2-2\" \\h \\z", "TOC2: Two>1")]
    [Arguments("TOC \\o \"1-3\" \\h \\z \\n", "TOC1: One | TOC2: Two | TOC1: Three")]
    [Arguments("TOC \\o \"1-3\" \\h \\z \\n \"2-2\"", "TOC1: One>1 | TOC2: Two | TOC1: Three>1")]
    [Arguments("TOC \\o \"1-3\" \\h \\z \\u \\* MERGEFORMAT", "TOC1: One>1 | TOC2: Two>1 | TOC1: Three>1")]
    public async Task ATable_ListsWhatItsInstructionNames(string instruction, string entries)
    {
        var docx = With(content, P(Table(instruction)));

        var updated = DocumentEditor.UpdateContents(docx, Plain);

        await Assert.That(Entries(updated)).IsEqualTo(entries);
        await Assert.That(Xml(updated)).Contains($"{instruction} </w:instrText>");
        await Assert.That(Xml(updated)).DoesNotContain(">old<");
    }

    // Not Word's answers: a list of TC fields, chapter numbers and a separator are not done here, and Word
    // puts an error in place of a table of a bookmark there is none of, and an empty table for \u with \t.
    [Test]
    [Arguments("TOC \\f \\h \\z")]
    [Arguments("TOC \\h \\z \\f C \\l 1-3")]
    [Arguments("TOC \\h \\z \\c \"Figure\" \\s 1 \\d \"-\"")]
    [Arguments("TOC \\h \\z \\p \"-\" \\c \"Figure\"")]
    [Arguments("TOC \\o \"1-3\" \\h \\z \\b nowhere")]
    [Arguments("TOC \\h \\z \\u \\t \"Clause,2\"")]
    [Arguments("TOC \\o \"1-3\" \\q")]
    public async Task ATable_ThatAsksForWhatIsNotDone_IsLeftAsItIs(string instruction)
    {
        var docx = With(content, P(Table(instruction)));

        var updated = DocumentEditor.UpdateContents(docx, Plain);

        await Assert.That(Xml(updated)).IsEqualTo(Xml(docx));
    }

    [Test]
    [Arguments("TOC \\h \\z \\c \"Equation\"", "No table of figures entries found.")]
    [Arguments("TOC \\h \\z \\t \"ClauseId,1\"", "No table of contents entries found.")]
    public async Task ATable_OfNothing_SaysSo(string instruction, string words)
    {
        var docx = With(content, P(Table(instruction)));

        var updated = DocumentEditor.UpdateContents(docx, Plain);

        await Assert.That(Xml(updated)).EndsWith(
            "<w:r><w:fldChar w:fldCharType=\"separate\" /></w:r>" +
            $"<w:r><w:rPr><w:b /><w:bCs /><w:noProof /></w:rPr><w:t>{words}</w:t></w:r>" +
            "<w:r><w:fldChar w:fldCharType=\"end\" /></w:r></w:p>");
    }

    // Everything a figure's entry is made of, and the style Word gives it.
    [Test]
    public async Task ATableOfFigures_IsWrittenAsWordWritesIt()
    {
        var docx = With(Caption("Figure", "1", " A cat"), P(Table("TOC \\h \\z \\c \"Figure\"")));

        var updated = DocumentEditor.UpdateContents(docx, Plain);

        await Assert.That(Xml(updated)).EndsWith(
            "<w:p><w:pPr><w:pStyle w:val=\"TableofFigures\" /><w:tabs><w:tab w:val=\"right\" w:leader=\"dot\" w:pos=\"9350\" /></w:tabs><w:rPr><w:noProof /></w:rPr></w:pPr>" +
            "<w:r><w:fldChar w:fldCharType=\"begin\" /></w:r><w:r><w:instrText xml:space=\"preserve\"> TOC \\h \\z \\c \"Figure\" </w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"separate\" /></w:r>" +
            "<w:hyperlink w:history=\"1\" w:anchor=\"_Toc200000001\"><w:r><w:rPr><w:rStyle w:val=\"Hyperlink\" /><w:noProof /></w:rPr><w:t xml:space=\"preserve\">Figure 1 A cat</w:t></w:r>" +
            "<w:r><w:rPr><w:noProof /><w:webHidden /></w:rPr><w:tab /></w:r>" +
            "<w:r><w:rPr><w:noProof /><w:webHidden /></w:rPr><w:fldChar w:fldCharType=\"begin\" /></w:r>" +
            "<w:r><w:rPr><w:noProof /><w:webHidden /></w:rPr><w:instrText xml:space=\"preserve\"> PAGEREF _Toc200000001 \\h </w:instrText></w:r>" +
            "<w:r><w:rPr><w:noProof /><w:webHidden /></w:rPr></w:r>" +
            "<w:r><w:rPr><w:noProof /><w:webHidden /></w:rPr><w:fldChar w:fldCharType=\"separate\" /></w:r>" +
            "<w:r><w:rPr><w:noProof /><w:webHidden /></w:rPr><w:t>1</w:t></w:r>" +
            "<w:r><w:rPr><w:noProof /><w:webHidden /></w:rPr><w:fldChar w:fldCharType=\"end\" /></w:r></w:hyperlink></w:p>" +
            "<w:p><w:r><w:fldChar w:fldCharType=\"end\" /></w:r></w:p>");
        await Assert.That(Read(updated, _ => _.MainDocumentPart!.StyleDefinitionsPart!.Styles!.OuterXml)).Contains("<w:name w:val=\"table of figures\" />");
    }

    // The page numbers are hidden from Web Layout by \z alone, and nothing links without \h.
    [Test]
    public async Task ATable_ThatDoesNotLink_HasPlainEntries()
    {
        var docx = With(Caption("Figure", "1", " A cat"), P(Table("TOC \\c \"Figure\"")));

        var updated = Xml(DocumentEditor.UpdateContents(docx, Plain));

        await Assert.That(updated).Contains("<w:r><w:rPr><w:noProof /></w:rPr><w:t xml:space=\"preserve\">Figure 1 A cat</w:t></w:r><w:r><w:rPr><w:noProof /></w:rPr><w:tab /></w:r>");
        await Assert.That(updated).DoesNotContain("w:webHidden");
        await Assert.That(updated).DoesNotContain("w:hyperlink");
    }

    // What makes a caption is the field that numbers it, wherever it stands: its whole paragraph is the
    // entry, less what is deleted or hidden, whatever its style. A number that hides itself makes none, and
    // two in a paragraph make one entry. Word keeps the tab, which a space stands for here.
    [Test]
    public async Task ACaption_IsAnyParagraphANumberIsIn()
    {
        var body =
            P(R("Before "), R("bold ", bold: true), Number("Figure", "1"), R(" after"), "<w:r><w:tab/></w:r>", R("tab"), "<w:r><w:br/></w:r>", R("broken")) +
            P(Number("Figure", "2"), R(" and "), Number("Figure", "3")) +
            P(Number("Figure", "4", "\\h "), R("hidden number")) +
            P(Number("Figure", "5"), "<w:r><w:rPr><w:vanish/></w:rPr><w:t xml:space=\"preserve\"> hid</w:t></w:r>", R(" den")) +
            P(R("Figure "), Mark("begin"), Code(" SEQ Fig"), Code("ure \\* ARABIC "), Mark("separate"), R("6"), Mark("end"), Del("A", 9, " struck"), Ins("A", 10, R(" typed"))) +
            $"<w:tbl><w:tr><w:tc>{Caption("Figure", "7", " in a cell")}</w:tc></w:tr></w:tbl>" +
            Styled("Heading1", R("Heading "), Number("Figure", "8"));
        var docx = With(body, P(Table("TOC \\h \\z \\c \"Figure\"")));

        var updated = DocumentEditor.UpdateContents(docx, Plain);

        await Assert.That(Entries(updated).Replace("TableofFigures: ", "")).IsEqualTo(
            "Before bold 1 after tab broken>1 | 2 and 3>1 | 5 den>1 | Figure 6 typed>1 | Figure 7 in a cell>1 | Heading 8>1");
    }

    // \o lists Word's heading styles, and \u the outline levels besides.
    [Test]
    [Arguments("TOC \\o \"1-3\" \\h \\z", "TOC1: One>1")]
    [Arguments("TOC \\o \"1-3\" \\h \\z \\u", "TOC1: Levelled>1 | TOC1: One>1")]
    [Arguments("TOC \\h \\z", "TOC1: One>1")]
    public async Task AnOutlineLevel_IsListedByItsOwnSwitch(string instruction, string entries)
    {
        var docx = With(P("<w:pPr><w:outlineLvl w:val=\"0\"/></w:pPr>", R("Levelled")) + Styled("Heading1", R("One")), P(Table(instruction)));

        await Assert.That(Entries(DocumentEditor.UpdateContents(docx, Plain))).IsEqualTo(entries);
    }

    // A document with both has each listing its own, and neither the other's entries.
    [Test]
    public async Task BothKindsOfTable_AreUpdatedInOneGo()
    {
        var docx = With(content, P(Table("TOC \\o \"1-3\" \\h \\z \\u")) + P(R("between")) + P(Table("TOC \\h \\z \\c \"Figure\"")));

        var updated = DocumentEditor.UpdateContents(DocumentEditor.UpdateContents(docx, Plain), Plain);

        await Assert.That(Entries(updated)).IsEqualTo(
            "TOC1: One>1 | TOC2: Two>1 | TOC1: Three>1 | TableofFigures: Figure 1 A cat>1 | TableofFigures: Figure 2 A dog>1");
    }

    // The styles of a document written by a Word in another language: known by name, whatever their ids.
    [Test]
    public async Task TheEntries_AreInTheDocumentsOwnStyles()
    {
        const string german =
            "<w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Standard\"><w:name w:val=\"Normal\"/></w:style>" +
            "<w:style w:type=\"paragraph\" w:styleId=\"berschrift1\"><w:name w:val=\"heading 1\"/><w:basedOn w:val=\"Standard\"/></w:style>" +
            "<w:style w:type=\"paragraph\" w:styleId=\"Verzeichnis1\"><w:name w:val=\"toc 1\"/></w:style>" +
            "<w:style w:type=\"paragraph\" w:styleId=\"Abbildungsverzeichnis\"><w:name w:val=\"table of figures\"/></w:style>";
        var docx = Build(
            Styled("berschrift1", R("Eins")) + P(R("Abbildung "), Number("Abbildung", "1")) +
            P(Table("TOC \\o \"1-3\" \\h \\z")) + P(Table("TOC \\h \\z \\c \"Abbildung\"")),
            styles: german);

        var updated = DocumentEditor.UpdateContents(docx, Plain);

        await Assert.That(Xml(updated)).Contains("<w:pStyle w:val=\"Verzeichnis1\" />");
        await Assert.That(Xml(updated)).Contains("<w:pStyle w:val=\"Abbildungsverzeichnis\" />");
        await Assert.That(Read(updated, _ => _.MainDocumentPart!.StyleDefinitionsPart!.Styles!.OuterXml)).DoesNotContain("w:styleId=\"TOC1\"");
    }

    // The text round a field is not its result. The first entry has a paragraph of its own only where there
    // is text ahead of the field, and the paragraph its end is in stays what it was.
    [Test]
    public async Task TheTextRoundATable_Stays()
    {
        var docx = With(
            Caption("Figure", "1", " A cat"),
            P("<w:pPr><w:jc w:val=\"center\"/></w:pPr>", R("before "), Table("TOC \\c \"Figure\" \\n"), R(" after")));

        var updated = DocumentEditor.UpdateContents(docx, Plain);

        await Assert.That(Xml(updated)).EndsWith(
            "<w:p><w:pPr><w:jc w:val=\"center\" /></w:pPr><w:r><w:t xml:space=\"preserve\">before </w:t></w:r>" +
            "<w:r><w:fldChar w:fldCharType=\"begin\" /></w:r><w:r><w:instrText xml:space=\"preserve\"> TOC \\c \"Figure\" \\n </w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"separate\" /></w:r></w:p>" +
            "<w:p><w:pPr><w:pStyle w:val=\"TableofFigures\" /><w:tabs><w:tab w:val=\"right\" w:leader=\"dot\" w:pos=\"9350\" /></w:tabs><w:rPr><w:noProof /></w:rPr></w:pPr>" +
            "<w:r><w:rPr><w:noProof /></w:rPr><w:t xml:space=\"preserve\">Figure 1 A cat</w:t></w:r></w:p>" +
            "<w:p><w:pPr><w:jc w:val=\"center\" /></w:pPr><w:r><w:fldChar w:fldCharType=\"end\" /></w:r><w:r><w:t xml:space=\"preserve\"> after</w:t></w:r></w:p>");
    }

    // A heading right behind the field's end, in the end's own paragraph, was taken for part of the table.
    [Test]
    public async Task AHeadingATableEndsIn_Stays_AndIsListed()
    {
        var docx = With(
            P(Mark("begin"), Code(" TOC \\o \"1-3\" "), Mark("separate"), R("old")) + P(R("older")) + Styled("Heading1", Mark("end"), R("Straight after")),
            Styled("Heading1", R("Later")));

        var updated = DocumentEditor.UpdateContents(DocumentEditor.UpdateContents(docx, Plain), Plain);

        await Assert.That(Entries(updated)).IsEqualTo("TOC1: Straight after>1 | TOC1: Later>1");
        await Assert.That(Xml(updated)).Contains(
            "<w:p><w:pPr><w:pStyle w:val=\"Heading1\" /></w:pPr><w:r><w:fldChar w:fldCharType=\"end\" /></w:r>" +
            "<w:bookmarkStart w:name=\"_Toc200000001\" w:id=\"0\" /><w:r><w:t xml:space=\"preserve\">Straight after</w:t></w:r><w:bookmarkEnd w:id=\"0\" /></w:p>");
        await Assert.That(Xml(updated)).DoesNotContain(">old");
    }

    // Tracked, the field stays out of it: its old entries are struck and the new inserted, so that either
    // answer leaves a table that can be updated again.
    [Test]
    public async Task AnUpdate_Tracked_IsAChangeOfTheEntriesAlone()
    {
        var docx = With(Caption("Figure", "1", " A cat"), P(Table("TOC \\c \"Figure\"", "Figure 1 An old cat")));

        var updated = DocumentEditor.UpdateContents(docx, Tracked);

        await Assert.That(Describe(updated)).EndsWith("{+Figure 1 A cat\t1+}¶+{-Figure 1 An old cat-}¶");
        await Assert.That(Xml(ReviewEditor.ResolveAll(updated, false))).Contains(
            "<w:r><w:fldChar w:fldCharType=\"separate\" /></w:r><w:r><w:t xml:space=\"preserve\">Figure 1 An old cat</w:t></w:r><w:r><w:fldChar w:fldCharType=\"end\" /></w:r>");
        var accepted = ReviewEditor.ResolveAll(updated, true);
        await Assert.That(Entries(accepted)).IsEqualTo("TableofFigures: Figure 1 A cat>1");
        await Assert.That(DocumentReview.Read(accepted).Changes).IsEmpty();
        await Assert.That(Entries(DocumentEditor.UpdateContents(accepted, Plain))).IsEqualTo("TableofFigures: Figure 1 A cat>1");
    }

    [Test]
    public async Task APageNumber_InATrackedTable_IsFilledIn()
    {
        var docx = With(Caption("Figure", "1", " A cat"), P(Table("TOC \\h \\z \\c \"Figure\"")));

        var updated = DocumentEditor.SetContentsPages(DocumentEditor.UpdateContents(docx, Tracked), _ => _ == 0 ? 7 : null);

        await Assert.That(Entries(updated)).IsEqualTo("TableofFigures: Figure 1 A cat>7");
    }
}
