using static WrappedContent;

/// <summary>
/// Text, equations, pictures, paragraphs, rows and cells print the same whatever wraps them: a smart tag, a
/// content control, custom XML markup, a direction, an <c>mc:AlternateContent</c>, a link, a field or a
/// tracked change, one in another in any order. What stood in a wrapper the parser did not look into was
/// dropped from every output without a trace: the date out of the middle of a sentence, the rows out of a
/// repeating section. Each expectation here is what Word printed of the same markup (Word 16, 2026-12-23,
/// compatibility modes 12 and 15), except the text of a deletion, which Word printed without its markup and
/// so not at all. <see cref="Reads"/> parses each document every way there is, and checks that a parse of a
/// package someone else holds leaves it as it was.
/// </summary>
public class WrappedContentTests
{
    [Test]
    public async Task ASmartTagsText_StandsInItsSentence()
    {
        await Reads(Line(Smart(R("PARIS"))), "[<|PARIS|>]");
        await Reads(Line(Smart("<w:smartTagPr><w:attr w:name=\"k\" w:val=\"v\"/></w:smartTagPr>" + R("ROME"))), "[<|ROME|>]");
        await Reads(Line(Smart(Smart(R("OSLO")) + R("LIMA"))), "[<|OSLO|LIMA|>]");
        await Reads(Line(Smart(R("A")) + Smart("") + Smart(R("B")) + R("C") + Smart(R("D"))), "[<|A|B|C|D|>]");
        await Reads(Line(Smart("<w:r><w:t>A</w:t><w:tab/><w:br/><w:t>B</w:t></w:r>")), "[<|A|\t|\n|B|>]");
        await Reads(Line(Smart("<w:r><w:t>A</w:t><w:br w:type=\"page\"/><w:t>B</w:t></w:r>")), "[<|A] page [B|>]");
    }

    // The spaces around it are the sentence's own, and those in it the tag's.
    [Test]
    public async Task ASmartTagsSpaces_AreKept() =>
        await Reads(P(R("on ") + Smart(R("May ") + R(" 3")) + R(" at noon")), "[on |May | 3| at noon]");

    [Test]
    public async Task InlineWrappers_KeepTheirText()
    {
        await Reads(Line(CustomXml(R("A"))), "[<|A|>]");
        await Reads(Line(CustomXml("<w:customXmlPr><w:placeholder w:val=\"click\"/></w:customXmlPr>" + R("A"))), "[<|A|>]");
        await Reads(Line($"<w:dir w:val=\"ltr\">{R("A")}</w:dir>"), "[<|A|>]");
        await Reads(Line($"<w:bdo w:val=\"ltr\">{R("A")}</w:bdo>"), "[<|A|>]");
        await Reads(Line(Control(R("A"))), "[<|A|>]");
        await Reads(Line(Alternate(R("A"), R("not this"))), "[<|A|>]");
        await Reads(Line(Alternate(R("not this"), R("A"), requires: "w16se")), "[<|A|>]");
    }

    [Test]
    public async Task InlineWrappers_InOneAnother_KeepTheirText()
    {
        await Reads(Line(Smart(CustomXml(R("A")))), "[<|A|>]");
        await Reads(Line(CustomXml(Smart(R("A")))), "[<|A|>]");
        await Reads(Line(Control(Smart(R("A")) + Control(R("B")))), "[<|A|B|>]");
        await Reads(Line(Smart(Control(R("A")))), "[<|A|>]");
        await Reads(Line(CustomXml(Control(R("A")))), "[<|A|>]");
    }

    [Test]
    public async Task Equations_AreKeptInEveryWrapper()
    {
        await Reads(Line(Math("A")), "[<|A|>]");
        await Reads(Line(Smart(Math("A"))), "[<|A|>]");
        await Reads(Line(Control(Math("A"), "<w:equation/>")), "[<|A|>]");
        await Reads(Line(Control(Math("A"), "<w:text/>")), "[<|A|>]");
        await Reads(Line(Tracked("ins", Math("A"))), "[<|A|>]");
        await Reads(Line(Link(Math("A"))), "[<|A@https://example.com/|>]");
    }

    [Test]
    public async Task ATrackedChange_MarksWhatItsWrappersHold()
    {
        await Reads(Line(Tracked("ins", Smart(R("A")))), "[<|+A|>]");
        await Reads(Line(Smart(Tracked("ins", R("A")))), "[<|+A|>]");
        await Reads(Line(Tracked("ins", Control(R("A")))), "[<|+A|>]");
        await Reads(Line(Tracked("ins", $"<w:dir w:val=\"ltr\">{R("A")}</w:dir>")), "[<|+A|>]");
        await Reads(Line(Tracked("del", Smart(Deleted("A")))), "[<|-A|>]");
        await Reads(Line(Tracked("del", Control(Deleted("A")))), "[<|-A|>]");
    }

    [Test]
    public async Task ALink_KeepsWhatItsWrappersHold_Linked()
    {
        await Reads(Line(Link(Smart(R("A")))), "[<|A@https://example.com/|>]");
        await Reads(Line(Smart(Link(R("A")))), "[<|A@https://example.com/|>]");
        await Reads(Line(Link(Control(R("A")))), "[<|A@https://example.com/|>]");
        await Reads(Line(Link(CustomXml(R("A")))), "[<|A@https://example.com/|>]");
        await Reads(Line(Link(SimpleField("QUOTE", R("A")))), "[<|A@https://example.com/|>]");
        await Reads(Line(Link(Tracked("ins", Smart(R("A"))))), "[<|+A@https://example.com/|>]");
        await Reads(Line(Control(Link(R("A")))), "[<|A@https://example.com/|>]");
        await Reads(Line(Link("<w:r><w:t>A</w:t><w:br/><w:t>B</w:t></w:r>")), "[<|A@https://example.com/|\n@https://example.com/|B@https://example.com/|>]");
    }

    // A page number is the page's, not the one Word last saved, wherever its field stands.
    [Test]
    public async Task APageNumber_IsLiveInEveryWrapper()
    {
        await Reads(Line(SimpleField("PAGE", R("7"))), "[<|{Page}|>]");
        await Reads(Line(CustomXml(SimpleField("PAGE", R("7")))), "[<|{Page}|>]");
        await Reads(Line(Control(SimpleField("PAGE", R("7")))), "[<|{Page}|>]");
        await Reads(Line(Smart(Field("PAGE", R("7")))), "[<|{Page}|>]");
        await Reads(Line(Field("PAGE", Smart(R("7")))), "[<|{Page}|>]");
    }

    [Test]
    public async Task AFormControl_IsOneInEveryWrapper()
    {
        const string dropDown = "<w:dropDownList><w:listItem w:displayText=\"A\" w:value=\"1\"/></w:dropDownList>";
        await Reads(Line(Control(R("A"), dropDown)), "[<|A(DropDown)|>]");
        await Reads(Line(Smart(Control(R("A"), dropDown))), "[<|A(DropDown)|>]");
        await Reads(Line(CustomXml(Control(R("A"), dropDown))), "[<|A(DropDown)|>]");
        await Reads(Line(Tracked("ins", Control(R("A"), dropDown))), "[<|+A(DropDown)|>]");
    }

    // The text of a run is read in order around the pictures it shares it with, as python-docx writes one.
    [Test]
    public async Task ARunsText_StandsEitherSideOfItsPicture()
    {
        await Reads(P($"<w:r><w:t>A</w:t>{Picture}<w:t>B</w:t></w:r>"), "[A|picture|B]");
        await Reads(P($"<w:r><w:t>A</w:t>{Picture}<w:tab/>{Picture}<w:br/><w:t>B</w:t></w:r>"), "[A|picture|\t|picture|\n|B]");
        await Reads(P($"<w:r><w:t>A</w:t><w:br w:type=\"page\"/>{Picture}<w:t>B</w:t></w:r>"), "[A] page [picture|B]");
        await Reads(P($"<w:r><w:t>A</w:t>{Alternate(Picture, "")}<w:t>B</w:t></w:r>"), "[A|picture|B]");
        await Reads(P(Control($"<w:r><w:br/>{Picture}<w:t>B</w:t></w:r>")), "[\n|picture|B]");
        await Reads(P(SimpleField("QUOTE", $"<w:r><w:t>A</w:t>{Picture}</w:r>")), "[A|picture]");
        await Reads(P(Link($"<w:r><w:t>A</w:t>{Picture}</w:r>")), "[A@https://example.com/|picture@https://example.com/]");
    }

    // Lifted out of the line, a floating box leaves the text either side of it one paragraph.
    [Test]
    public async Task ATextBox_IsReadInEveryWrapper()
    {
        var drawing = TextBox(P(R("IN")) + P(R("BOX")));
        var box = $"<w:r>{drawing}</w:r>";
        foreach (var wrapped in (string[]) [box, Smart(box), CustomXml(box), Control(box), Link(box), SimpleField("QUOTE", box)])
        {
            await Reads(Line(wrapped), "box([IN] [BOX]) [<|>]");
        }

        await Reads(Line($"<w:r><w:t>A</w:t>{drawing}<w:t>B</w:t></w:r>"), "box([IN] [BOX]) [<|A|B|>]");
    }

    [Test]
    public async Task ATextBox_KeepsWhatItsWrappersHold()
    {
        var content = Control(P(R("A"))) + CustomXml(P(Smart(R("B")))) + Control(Table(Row("C"))) + P(R("D"));
        await Reads(P($"<w:r>{TextBox(content)}</w:r>"), "box([A] [B] table(C) [D]) []");
        await Reads(P($"<w:r>{VmlTextBox(content)}</w:r>"), "box([A] [B] table(C) [D]) []");
    }

    // An emoji as Word writes it: named for its newer versions, and the character with its font for the rest.
    [Test]
    public async Task AnEmoji_IsReadFromItsFallback_InItsOwnFont()
    {
        const string emoji =
            """
            <w:r>
              <w:rPr><mc:AlternateContent><mc:Choice Requires="w16se"/><mc:Fallback><w:rFonts w:ascii="Segoe UI Emoji" w:hAnsi="Segoe UI Emoji"/></mc:Fallback></mc:AlternateContent></w:rPr>
              <mc:AlternateContent><mc:Choice Requires="w16se"><w16se:symEx w16se:font="Segoe UI Emoji" w16se:char="1F60A"/></mc:Choice><mc:Fallback><w:t>&#x1F60A;</w:t></mc:Fallback></mc:AlternateContent>
            </w:r>
            """;
        await Reads(Line(emoji), "[<|\U0001F60A|>]");

        var runs = Parse(Document(Line(emoji))).Elements.OfType<ParagraphElement>().First().Runs;
        await Assert.That(runs[1].Properties.FontFamily).IsEqualTo("Segoe UI Emoji");
    }

    [Test]
    public async Task ARunsAlternateContent_KeepsItsPlaceInTheText() =>
        await Reads(
            P($"<w:r><w:t>AB</w:t>{Alternate("<w:t>CD</w:t>", "<w:t>not this</w:t>")}<w:t>EF</w:t></w:r>"),
            "[AB|CD|EF]");

    [Test]
    public async Task BlockWrappers_KeepTheirParagraphsAndTables()
    {
        await Reads(P(R("a")) + CustomXml(P(R("B"))) + P(R("c")), "[a] [B] [c]");
        await Reads(CustomXml(CustomXml(P(R("A"))) + P(R("B"))), "[A] [B]");
        await Reads(CustomXml(Control(P(R("A")))) + Control(CustomXml(P(R("B")))), "[A] [B]");
        await Reads(CustomXml(Table(Row("A", "B"))) + P(""), "table(A,B) []");
        await Reads(Alternate(P(R("A")), P(R("not this"))) + P(R("b")), "[A] [b]");
    }

    [Test]
    public async Task ACellsWrappers_KeepTheirParagraphs() =>
        await Reads(
            Table($"<w:tr>{Cell(CustomXml(P(R("A"))) + Control(CustomXml(P(R("B")))) + Alternate(P(R("C")), P(R("not this"))) + P(R("D")))}</w:tr>") + P(""),
            "table(A+B+C+D) []");

    // Rows in a content control, which each row of a repeating section is in, within the section's own.
    [Test]
    public async Task ATablesWrappers_KeepTheirRows()
    {
        await Reads(Table(Row("A") + Control(Row("B")) + Row("C")) + P(""), "table(A;B;C) []");
        await Reads(
            Table(Row("A") + Control(Control(Row("B"), "<w15:repeatingSectionItem/>") + Control(Row("C"), "<w15:repeatingSectionItem/>"), "<w15:repeatingSection/>")) + P(""),
            "table(A;B;C) []");
        await Reads(Table(CustomXml(Row("A")) + CustomXml(Control(Row("B") + Row("C")))) + P(""), "table(A;B;C) []");
        await Reads(Table(Control(Row("A"))) + P(""), "table(A) []");
    }

    [Test]
    public async Task ARowsWrappers_KeepTheirCells() =>
        await Reads(
            Table($"<w:tr>{Control(Cell(P(R("A"))))}{Control(Control(Cell(P(R("B")))))}{CustomXml(Cell(P(R("C"))))}{Control(CustomXml(Cell(P(R("D"))) + Cell(P(R("E")))))}</w:tr>") + P(""),
            "table(A,B,C,D,E) []");

    // The paragraph that ends a section need not follow a paragraph of the body's own.
    [Test]
    public async Task ASectionsEnd_ComesAfterAWrappedParagraph() =>
        await Reads(
            CustomXml(P(R("A"))) + "<w:p><w:pPr><w:sectPr/></w:pPr><w:r><w:t>B</w:t></w:r></w:p>" + Control(CustomXml(P(R("C")))),
            "[A] [B] section [C]");

    [Test]
    public async Task AHeader_KeepsWhatItsWrappersHold()
    {
        var header = CustomXml(P(R("A"))) + Control(CustomXml(P(Smart(R("B"))))) + P(CustomXml(R("C")) + Smart(R("D")));
        var docx = Document(P(R("body")), header: header);
        await ReadsAlike(docx, _ => Describe(_.Header!.Elements), "[A] [B] [C|D]");
    }

    [Test]
    public async Task ANote_KeepsWhatItsWrappersHold_AndIsCitedFromOne()
    {
        var note = P("<w:r><w:footnoteRef/></w:r>" + Smart(R("A"))) + CustomXml(P(CustomXml(R("B")))) + Control(P(R("C")));
        var docx = Document(P(R("body") + Smart("<w:r><w:footnoteReference w:id=\"1\"/></w:r>")), footnote: note);
        await ReadsAlike(docx, _ => Describe(_.Elements), "[body|1]");
        await ReadsAlike(docx, _ => Describe(_.Footnotes.Single().Elements), "[1|A] [B] [C]");
        await ReadsAlike(docx, _ => _.Footnotes.Single().Text, "A\nB\nC");
    }

    [Test]
    public async Task AComment_KeepsWhatItsWrappersHold()
    {
        var docx = Document(P(R("body")), comment: P(R("see ") + Smart(R("PARIS"))) + CustomXml(P(R("and ROME"))));
        await ReadsAlike(docx, _ => string.Join('|', _.Comments.Single().Paragraphs), "see PARIS|and ROME");
        await ReadsAlike(docx, _ => _.Comments.Single().Text, "see PARISand ROME");
    }

    // A stretch of the body read by itself (BodyReader) knows nothing of the wrappers in the others.
    [Test]
    public async Task ALongBody_KeepsEveryWrappedParagraph()
    {
        var body = string.Concat(Enumerable.Range(0, 60).Select(_ => CustomXml(P(R("a") + Smart(R($"{_}")))) + P(Smart(R("b")))));
        var expected = string.Join(' ', Enumerable.Range(0, 60).Select(_ => $"[a|{_}] [b]"));
        using var stream = new MemoryStream(Document(body));
        var parsed = new DocumentParser
        {
            BodyStretchBytes = 1
        }.Parse(stream);
        await Assert.That(Describe(parsed.Elements)).IsEqualTo(expected);
        await Reads(body, expected);
    }
}
