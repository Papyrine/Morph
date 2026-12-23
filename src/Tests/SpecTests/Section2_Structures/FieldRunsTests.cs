using static WrappedContent;

/// <summary>
/// A field is read from its characters where they stand, whether it has a run for each of them, shares one run
/// with its own text and the text either side of it, or stands in a link. A page number in a link printed the
/// number Word last saved, and one in a single run nothing at all. Each expectation here is what Word 16
/// printed of the same markup (2026-12-24).
/// </summary>
public class FieldRunsTests
{
    const string url = "@https://example.com/";

    [Test]
    [Arguments("PAGE", "Page")]
    [Arguments("NUMPAGES", "NumberOfPages")]
    [Arguments("SECTIONPAGES", "SectionPages")]
    [Arguments("PAGEREF _Toc1 \\\\h", "PageReference")]
    public async Task APageNumberInALink_IsLive(string instruction, string kind)
    {
        var expected = $"[<|{{{kind}}}{url}|>]";
        await Reads(Line(Link(SimpleField(instruction, R("7")))), expected);
        await Reads(Line(Link(Field(instruction, R("7")))), expected);
        await Reads(Line(Link(Smart(Field(instruction, R("7"))))), expected);
        await Reads(Line(Link(Control(SimpleField(instruction, R("7"))))), expected);
        await Reads(Line(Link($"<w:r>{FieldStart(instruction)}{FieldSeparator}<w:t>7</w:t>{FieldEnd}</w:r>")), expected);
    }

    // The text around a page number keeps its place, and its link.
    [Test]
    public async Task ALink_KeepsTheTextAroundItsPageNumber()
    {
        await Reads(P(Link(R("page ") + Field("PAGE", R("7")) + R(" of ") + SimpleField("NUMPAGES", R("9")))), $"[page {url}|{{Page}}{url}| of {url}|{{NumberOfPages}}{url}]");
        await Reads(P("<w:hyperlink w:anchor=\"_Toc1\"><w:r><w:t>Intro</w:t><w:tab/></w:r>" + Field("PAGEREF _Toc1 \\h", R("7")) + "</w:hyperlink>"), "[Intro@#_Toc1|\t@#_Toc1|{PageReference}@#_Toc1]");

        // A field that starts before the link, or ends after it, is the paragraph's.
        await Reads(Line(Field("PAGE", Link(R("7")))), "[<|{Page}|>]");
    }

    // python-docx's recipe for a page number puts its characters in one run, and other writers the text beside
    // it too.
    [Test]
    public async Task AFieldInOneRun_IsRead()
    {
        await Reads(Line($"<w:r>{FieldStart("PAGE")}{FieldEnd}</w:r>"), "[<|{Page}|>]");
        await Reads(Line($"<w:r>{FieldStart("PAGE")}{FieldSeparator}<w:t>7</w:t>{FieldEnd}</w:r>"), "[<|{Page}|>]");
        await Reads(P($"<w:r><w:t xml:space=\"preserve\">page </w:t>{FieldStart("PAGE")}{FieldSeparator}<w:t>7</w:t>{FieldEnd}<w:t xml:space=\"preserve\"> of </w:t>{FieldStart("NUMPAGES")}{FieldEnd}<w:t>.</w:t></w:r>"), "[page |{Page}| of |{NumberOfPages}|.]");
        await Reads(P($"<w:r><w:t>A</w:t>{FieldStart("QUOTE B")}{FieldSeparator}<w:t>B</w:t>{FieldEnd}<w:t>C</w:t></w:r>"), "[A|B|C]");
        await Reads(P($"<w:r><w:t>A</w:t>{FieldStart("PAGE")}</w:r><w:r>{FieldSeparator}</w:r><w:r><w:t>7</w:t></w:r><w:r>{FieldEnd}<w:t>B</w:t></w:r>"), "[A|{Page}|B]");
    }

    // A field not worked out yet has no result. Word works out a page number as it prints.
    [Test]
    public async Task APageNumberWithNoResult_IsLive()
    {
        await Reads(Line($"<w:r>{FieldStart("PAGE")}</w:r><w:r>{FieldEnd}</w:r>"), "[<|{Page}|>]");
        await Reads(Line(SimpleField("PAGE", "")), "[<|{Page}|>]");
        await Reads(Line($"<w:r>{FieldStart("AUTHOR")}{FieldEnd}</w:r>"), "[<|>]");
    }

    // A field's code is not printed, whatever holds it, nor is a field nested in the code.
    [Test]
    public async Task AFieldsCode_IsNotPrinted()
    {
        await Reads(Line($"<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r>{R("QUOTE")}{R("x")}<w:r>{FieldSeparator}</w:r>{R("A")}<w:r>{FieldEnd}</w:r>"), "[<|A|>]");
        await Reads(Line($"<w:r><w:fldChar w:fldCharType=\"begin\"/><w:instrText>IF </w:instrText></w:r>{Field("PAGE", R("1"))}<w:r><w:instrText> = 1 \"A\" \"B\"</w:instrText>{FieldSeparator}<w:t>A</w:t>{FieldEnd}</w:r>"), "[<|A|>]");
        await Reads(Line(Link($"<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r>{SimpleField("PAGE", R("1"))}<w:r>{FieldSeparator}<w:t>A</w:t>{FieldEnd}</w:r>")), $"[<|A{url}|>]");
    }

    // The result of one field can hold another.
    [Test]
    public async Task APageNumberInAnotherFieldsResult_IsLive()
    {
        await Reads(Line(Field("HYPERLINK \"https://example.com/\"", R("page ") + Field("PAGE", R("7")))), "[<|page |{Page}|>]");
        await Reads(Line(Field("QUOTE", Link(SimpleField("PAGE", R("7"))))), $"[<|{{Page}}{url}|>]");
    }

    // A field that never ends is no field: Word prints what follows its beginning.
    [Test]
    public async Task AFieldThatDoesNotEnd_IsText()
    {
        await Reads(P(R("A") + "<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r>" + R("B")), "[A|B]");

        // A box's fields are the box's, and end none of the paragraph it is anchored in.
        var box = TextBox(P(Field("PAGE", R("7")) + $"<w:r>{FieldEnd}</w:r>") + P(R("C")));
        await Reads(P(R("A") + $"<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r>{box}</w:r>" + R("B")), "box([{Page}] [C]) [A|B]");
    }

    [Test]
    public async Task ACheckBox_KeepsTheTextOfItsRun()
    {
        const string checkBox = "<w:fldChar w:fldCharType=\"begin\"><w:ffData><w:checkBox><w:sizeAuto/><w:checked/></w:checkBox></w:ffData></w:fldChar><w:instrText> FORMCHECKBOX </w:instrText>";
        await Reads(P($"<w:r>{checkBox}{FieldEnd}<w:t>yes</w:t></w:r>"), "[☒(CheckBox)|yes]");
        await Reads(P(Link($"<w:r><w:t>A</w:t>{checkBox}{FieldEnd}<w:t>yes</w:t></w:r>")), $"[A{url}|☒(CheckBox){url}|yes{url}]");
    }

    // The number is set as its result was, or as its code when it has none.
    [Test]
    public async Task APageNumber_TakesTheLookOfItsResult()
    {
        const string bold = "<w:rPr><w:b/></w:rPr>";
        var worked = Field("PAGE", $"<w:r>{bold}<w:t>7</w:t></w:r>");
        var unworked = $"<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r>{bold}<w:instrText>PAGE</w:instrText></w:r><w:r>{FieldEnd}</w:r>";
        await ReadsAlike(Document(P(worked) + P(Link(worked)) + P(unworked)), Bold, "True|True|True");
        return;

        static string Bold(ParsedDocument document) =>
            string.Join('|', document.Elements.OfType<ParagraphElement>().Select(_ => _.Runs.Single().Properties.Bold));
    }

    // The ids of a part's relationships are its own: a header's link is not the document's.
    [Test]
    public async Task ALink_GoesWhereItsOwnPartSays()
    {
        var docx = Document(
            P(Link(R("body")) + "<w:r><w:footnoteReference w:id=\"1\"/></w:r>"),
            header: P(Link(Field("PAGE", R("7")))) + Table($"<w:tr>{Cell(P(Link(R("cell"))))}</w:tr>") + P(""),
            footnote: P("<w:r><w:footnoteRef/></w:r>" + Link(R("note"))));
        await ReadsAlike(docx, _ => Describe(_.Elements), $"[body{url}|1]");
        await ReadsAlike(docx, _ => Describe(_.Header!.Elements.Take(1)), "[{Page}@https://example.com/header]");
        await ReadsAlike(
            docx,
            _ => _.Header!.Elements.OfType<TableElement>().Single().Rows[0].Cells[0].Content.OfType<ParagraphElement>().Single().Runs[0].HyperlinkUrl!,
            "https://example.com/header");
        await ReadsAlike(docx, _ => Describe(_.Footnotes.Single().Elements), "[1|note@https://example.com/note]");
    }
}
