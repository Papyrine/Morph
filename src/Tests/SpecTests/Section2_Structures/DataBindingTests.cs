using System.Diagnostics;
using static BoundContent;
using static WrappedContent;

/// <summary>
/// A content control bound to XML (<c>w:dataBinding</c>, <c>w15:dataBinding</c>) shows what the XML says
/// when the file is opened, not the text Word saved in it. Every value here is what Word showed of the same
/// control (Word 16, compatibility mode 15, read off its XPS, 2026-12-25), but where a test says otherwise.
/// </summary>
public class DataBindingTests
{
    const string nodes =
        """
        <name>BOUND</name><same>held</same><empty/><blank>   </blank><edges>  two  spaces  </edges><tab>one&#9;two</tab><lines>Line one
        Line two</lines><returns>Line one&#13;&#10;Line two</returns><nested>some <b>bold</b> text</nested><remark>a<!--x-->b</remark><code>a<?q z?>b</code><data><![CDATA[a <b> c]]></data><attributed value="from it"/><list><entry>first</entry><entry>second</entry></list>
        """;

    static string Line(string control) =>
        WrappedContent.Line(control);

    [Test]
    // A node's text, wherever an XPath finds it
    [Arguments("/x:root[1]/x:name[1]", TextOnly, "w", "BOUND")]
    [Arguments("/x:root/x:name", "", "w", "BOUND")]
    [Arguments("/x:root/x:name", "", "w15", "BOUND")]
    [Arguments("//x:name", TextOnly, "w", "BOUND")]
    [Arguments("/x:root/x:list/x:entry[last()]", TextOnly, "w", "second")]
    [Arguments("/x:root/x:list/x:entry", TextOnly, "w", "first")]
    [Arguments("/*[local-name()='root']/*[local-name()='name']", TextOnly, "w", "BOUND")]
    [Arguments("/x:root/x:none | /x:root/x:name", TextOnly, "w", "BOUND")]
    [Arguments("/x:root/x:attributed/@value", TextOnly, "w", "from it")]
    [Arguments("/x:root/x:data", TextOnly, "w", "a <b> c")]
    // White space is kept
    [Arguments("/x:root/x:blank", TextOnly, "w", "   ")]
    [Arguments("/x:root/x:edges", TextOnly, "w", "  two  spaces  ")]
    [Arguments("/x:root/x:tab", TextOnly, "w", "one\ttwo")]
    // Lines are lines where the control takes several, and formatted text always does
    [Arguments("/x:root/x:lines", TextOnly, "w", "Line oneLine two")]
    [Arguments("/x:root/x:lines", "", "w", "Line oneLine two")]
    [Arguments("/x:root/x:lines", Lines, "w", "Line one\nLine two")]
    [Arguments("/x:root/x:returns", Lines, "w", "Line one\nLine two")]
    [Arguments("/x:root/x:lines", "", "w15", "Line one\nLine two")]
    // What is not one text leaves the control as it is, as does an XPath that finds nothing or is none
    [Arguments("/x:root/x:nested", TextOnly, "w", "held")]
    [Arguments("/x:root/x:remark", TextOnly, "w", "held")]
    [Arguments("/x:root/x:code", TextOnly, "w", "held")]
    [Arguments("/x:root", TextOnly, "w", "held")]
    [Arguments("/x:root/x:none", TextOnly, "w", "held")]
    [Arguments("/root/name", TextOnly, "w", "held")]
    [Arguments("/x:root/x:name/text()", TextOnly, "w", "held")]
    [Arguments("count(/x:root/x:name)", TextOnly, "w", "held")]
    [Arguments("string(/x:root/x:name)", TextOnly, "w", "held")]
    [Arguments("/y:root/y:name", TextOnly, "w", "held")]
    [Arguments("/x:root/[", TextOnly, "w", "held")]
    [Arguments("document('/x')/x:root", TextOnly, "w", "held")]
    public Task AControl_ShowsItsNode(string path, string kind, string prefix, string expected) =>
        ReadsAlike(Bind(Line(Bound(path, kind, prefix: prefix)), nodes), Texts, $"<{expected}>");

    static string Texts(ParsedDocument document) =>
        string.Join('/', document.Elements.OfType<ParagraphElement>().Select(_ => _.Runs.Text()));

    // The value is set in the control's own w:rPr, whatever the text it takes the place of was set in, and
    // where the two are alike the control's text is left with its look.
    [Test]
    public async Task ItsText_IsSetInTheControlsOwnLook()
    {
        const string own = "<w:rPr><w:i/><w:sz w:val=\"48\"/></w:rPr>";
        var docx = Bind(
            P(Bound("/x:root/x:name")) +
            P(Control(Held, own + Binding("/x:root/x:name") + TextOnly)) +
            P(Bound("/x:root/x:same")) +
            P(Control(Held, own + Binding("/x:root/x:same") + TextOnly)),
            nodes);

        await ReadsAlike(
            docx,
            _ => string.Join(' ', _.Elements.OfType<ParagraphElement>().SelectMany(paragraph => paragraph.Runs).Select(Look)),
            "BOUND:False,False,12 BOUND:False,True,24 held:True,False,12 held:True,False,12");

        static string Look(Run run) =>
            FormattableString.Invariant($"{run.Text}:{run.Properties.Bold},{run.Properties.Italic},{run.Properties.FontSizePoints}");
    }

    // A control of a paragraph, or in a cell, keeps the paragraph's properties; one of two is left one plain
    // paragraph, and a table is replaced by one.
    [Test]
    public async Task ABlock_KeepsItsParagraph()
    {
        const string centred = "<w:pPr><w:jc w:val=\"center\"/></w:pPr>";
        var one = $"<w:p>{centred}{Held}</w:p>";
        var cell = $"<w:tc><w:tcPr><w:tcW w:w=\"1000\" w:type=\"dxa\"/></w:tcPr>{one}</w:tc>";
        var docx = Bind(
            Bound("/x:root/x:name", content: one) +
            Bound("/x:root/x:name", "", one + one, "w15") +
            Table($"<w:tr>{Bound("/x:root/x:name", content: cell)}</w:tr>") +
            P(R("end")),
            nodes);

        await ReadsAlike(
            docx,
            document => string.Join(' ', document.Elements.Select(_ => _ switch
            {
                ParagraphElement paragraph => Describe(paragraph),
                TableElement table => $"({Describe(table.Rows[0].Cells[0].Content.OfType<ParagraphElement>().Single())})",
                _ => "?"
            })),
            "BOUND:Center BOUND:Left (BOUND:Center) end:Left");

        static string Describe(ParagraphElement paragraph) =>
            $"{paragraph.Runs.Text()}:{paragraph.Properties.Alignment}";
    }

    // The places a control stands in: a header, a note and a text box beside the body.
    [Test]
    public async Task EveryStory_ShowsItsNodes()
    {
        var control = Bound("/x:root/x:name");
        var docx = With(
            Document(
                P(R("body") + "<w:r><w:footnoteReference w:id=\"1\"/></w:r><w:r>" + TextBox(P(control)) + "</w:r>"),
                header: P(control),
                footnote: P(control)),
            [(Store(nodes), StoreId)]);

        await ReadsAlike(
            docx,
            _ => string.Join(
                ' ',
                Describe(_.Header!.Elements),
                Describe(_.Elements.OfType<FloatingTextBoxElement>()),
                Describe(_.Footnotes.Single().Elements)),
            "[BOUND] box([BOUND]) [BOUND]");
    }

    [Test]
    [Arguments("<w:showingPlcHdr/>", Held, "held")]
    [Arguments("", Held, "Click here")]
    [Arguments("<w:showingPlcHdr/>", "", "Click here")]
    public Task ABlankNode_ShowsThePlaceholder(string showing, string held, string expected) =>
        ReadsAlike(
            Bind(Line(Control(held, Names("Prompt") + showing + Binding("/x:root/x:empty") + TextOnly)), nodes, Placeholder("Prompt", P(R("Click ") + R("here")))),
            Texts,
            $"<{expected}>");

    // With no such building block, five spaces stand for it, in the control's own look.
    [Test]
    [Arguments("")]
    [Arguments("<w:placeholder><w:docPart w:val=\"Missing\"/></w:placeholder>")]
    public Task ABlankNode_WithNoPlaceholder_ShowsSpaces(string placeholder) =>
        ReadsAlike(
            Bind(Line(Control(Held, placeholder + Binding("/x:root/x:empty") + TextOnly)), nodes, Placeholder("Prompt", P(R("Click here")))),
            Texts,
            "<     >");

    // A block's placeholder of two paragraphs: the first stands as it is and the last one's text in the
    // control's own paragraph.
    [Test]
    public Task ABlocksPlaceholder_KeepsItsParagraphs() =>
        ReadsAlike(
            Bind(
                Control($"<w:p><w:pPr><w:jc w:val=\"center\"/></w:pPr>{Held}</w:p>", Names("Prompt") + Binding("/x:root/x:empty") + TextOnly) + P(R("end")),
                nodes,
                Placeholder("Prompt", "<w:p><w:pPr><w:jc w:val=\"right\"/></w:pPr><w:r><w:t>one</w:t></w:r></w:p>" + P(R("two")))),
            _ => string.Join(' ', _.Elements.OfType<ParagraphElement>().Select(paragraph => $"{paragraph.Runs.Text()}:{paragraph.Properties.Alignment}")),
            "one:Right two:Center end:Left");

    // The item whose value the node is, by its text; the node's own text when no item has it.
    [Test]
    [Arguments("b", "Bee")]
    [Arguments("Bee", "Bee")]
    [Arguments("B", "B")]
    [Arguments("else", "else")]
    [Arguments("", "Choose one")]
    public async Task AList_ShowsItsItem(string value, string expected)
    {
        const string items = "<w:listItem w:displayText=\"Choose one\" w:value=\"\"/><w:listItem w:displayText=\"Ay\" w:value=\"a\"/><w:listItem w:displayText=\"Bee\" w:value=\"b\"/>";
        foreach (var list in (string[]) ["dropDownList", "comboBox"])
        {
            var kind = list == "dropDownList" ? FormControlKind.DropDown : FormControlKind.ComboBox;
            await ReadsAlike(
                Bind(P(Bound("/x:root/x:a", $"<w:{list}>{items}</w:{list}>")), $"<a>{value}</a>"),
                _ => Describe(_.Elements),
                $"[{expected}({kind})]");
        }
    }

    [Test]
    [Arguments("2026-03-04", "dddd, d MMMM yyyy", "en-US", "Wednesday, 4 March 2026")]
    [Arguments("2026-03-04", "d. MMMM yyyy", "de-DE", "4. März 2026")]
    [Arguments("2026-03-04", "dd/MM/yy", "en-US", "04/03/26")]
    [Arguments("2026-03-04", null, "en-US", "3/4/2026")]
    [Arguments("2026-03-04", "M", "en-US", "3")]
    [Arguments("2026-03-04T15:06:07", "HH:mm:ss h:mm am/pm", "en-US", "15:06:00 3:06 PM")]
    [Arguments("2026-03-04", "yyyy 'on' d\\M", "en-US", "2026 on 4\\3")]
    [Arguments("20260304", "yyyy-MM-dd", "en-US", "2026-03-04")]
    [Arguments("2026-03", "yyyy-MM-dd", "en-US", "2026-03-01")]
    [Arguments("2026", "yyyy-MM-dd", "en-US", "2026-01-01")]
    [Arguments("1850-06-07", "yyyy-MM-dd", "en-US", "1900-01-01")]
    // Word reads none in these and shows the text
    [Arguments("3/4/2026", "yyyy", "en-US", "3/4/2026")]
    [Arguments("2026-02-30", "yyyy", "en-US", "2026-02-30")]
    [Arguments(" 2026-03-04", "yyyy", "en-US", " 2026-03-04")]
    [Arguments("2026-03-04 10:20", "yyyy", "en-US", "2026-03-04 10:20")]
    // In UTC, where Word shows the machine's own time
    [Arguments("2026-03-04T23:30:00-05:00", "yyyy-MM-dd HH:mm", "en-US", "2026-03-05 04:30")]
    public Task ADate_IsWrittenInItsFormat(string value, string? format, string language, string expected) =>
        ReadsAlike(
            Bind(P(Bound("/x:root/x:a", DateControl(format, language, "dateTime"))), $"<a>{value}</a>"),
            Texts,
            expected);

    static string DateControl(string? format, string language, string mapping) =>
        $"<w:date>{(format == null ? "" : $"<w:dateFormat w:val=\"{format}\"/>")}<w:lid w:val=\"{language}\"/><w:storeMappedDataAs w:val=\"{mapping}\"/><w:calendar w:val=\"gregorian\"/></w:date>";

    [Test]
    public Task ADateKeptAsText_IsShownAsItStands() =>
        ReadsAlike(Bind(P(Bound("/x:root/x:a", DateControl("yyyy", "en-US", "text"))), "<a>2026-03-04</a>"), Texts, "2026-03-04");

    const string checkBox = "<w14:checkbox><w14:checked w14:val=\"{0}\"/><w14:checkedState w14:val=\"00FE\" w14:font=\"Wingdings\"/><w14:uncheckedState w14:val=\"00A8\" w14:font=\"Wingdings\"/></w14:checkbox>";

    // Only "true" and "1" check it. The mark is the control's own for the state, and one in that state already
    // keeps its content.
    [Test]
    [Arguments("0", "true", "þ:True")]
    [Arguments("0", "1", "þ:True")]
    [Arguments("1", "0", "¨:False")]
    [Arguments("1", "TRUE", "¨:False")]
    [Arguments("1", "", "¨:False")]
    [Arguments("1", "true", "held:True")]
    [Arguments("0", "no", "held:False")]
    public Task ACheckBox_IsCheckedAsItsNodeSays(string held, string value, string expected) =>
        ReadsAlike(
            Bind(P(Bound("/x:root/x:a", checkBox.Replace("{0}", held))), $"<a>{value}</a>"),
            _ => string.Concat(_.Elements.OfType<ParagraphElement>().Single().Runs.Select(run => $"{run.Text}:{run.FormControl!.Checked}")),
            expected);

    [Test]
    public async Task ACheckBox_WithNoMarksOfItsOwn_HasWords()
    {
        var parsed = Parse(Bind(P(Bound("/x:root/x:a", "<w14:checkbox><w14:checked w14:val=\"0\"/></w14:checkbox>")), "<a>1</a>"));

        var run = parsed.Elements.OfType<ParagraphElement>().Single().Runs.Single();
        await Assert.That(run.Text).IsEqualTo("☒");
        await Assert.That(run.Properties.FontFamily).IsEqualTo("MS Gothic");
    }

    // The node's picture goes in the box of the one the control holds, a 10pt square, at its own
    // proportions. The one that is there stays where the node has no picture.
    [Test]
    [Arguments(80, 20, "10x2.5")]
    [Arguments(20, 80, "2.5x10")]
    [Arguments(8, 8, "10x10")]
    public async Task APicture_IsFittedInItsBox(int width, int height, string expected)
    {
        var bitmap = Bitmap(width, height);
        await ReadsAlike(
            Bind(P(R("a") + Bound("/x:root/x:a", "<w:picture/>", $"<w:r>{Picture}</w:r>") + R("b")), $"<a>{Convert.ToBase64String(bitmap)}</a>"),
            _ => string.Join('|', _.Elements.OfType<ParagraphElement>().Single().Runs.Select(Pictured)),
            $"a|{expected}:{bitmap.Length}|b");
    }

    [Test]
    [Arguments("")]
    [Arguments("not a picture")]
    [Arguments("AAAA")]
    public Task APictureThatIsNone_LeavesTheOneHeld(string value) =>
        ReadsAlike(
            Bind(P(R("a") + Bound("/x:root/x:a", "<w:picture/>", $"<w:r>{Picture}</w:r>") + R("b")), $"<a>{value}</a>"),
            _ => string.Join('|', _.Elements.OfType<ParagraphElement>().Single().Runs.Select(Pictured)),
            "a|10x10:70|b");

    static string Pictured(Run run) =>
        run.InlineImageData is { } data
            ? FormattableString.Invariant($"{run.InlineImageWidthPoints}x{run.InlineImageHeightPoints}:{data.Length}")
            : run.Text;

    // A 24-bit BMP, whose header alone says its size
    static byte[] Bitmap(int width, int height)
    {
        var stride = (width * 3 + 3) / 4 * 4;
        var data = new byte[54 + stride * height];
        using var writer = new BinaryWriter(new MemoryStream(data));
        writer.Write("BM"u8);
        writer.Write(data.Length);
        writer.Write(0);
        writer.Write(54);
        writer.Write(40);
        writer.Write(width);
        writer.Write(height);
        writer.Write((short) 1);
        writer.Write((short) 24);
        return data;
    }

    // The store the control names, and any that has the node when it names none or one that is not there.
    [Test]
    [Arguments("/x:root/x:a", StoreId, "one")]
    [Arguments("/x:root/x:b", StoreId, "held")]
    [Arguments("/x:root/x:b", null, "two")]
    [Arguments("/x:root/x:b", "{99999999-2222-3333-4444-555555555555}", "two")]
    [Arguments("/x:root/x:b", "{abababab-2222-3333-4444-555555555555}", "two")]
    public Task AControl_AsksTheStoreItNames(string path, string? id, string expected) =>
        ReadsAlike(
            With(
                Document(P(Control(Held, Binding(path, storeId: id) + TextOnly))),
                [(Store("<a>one</a>"), StoreId), (Store("<b>two</b>"), "{ABABABAB-2222-3333-4444-555555555555}")]),
            Texts,
            expected);

    const string coreMapping = "xmlns:cp='http://schemas.openxmlformats.org/package/2006/metadata/core-properties' xmlns:dc='http://purl.org/dc/elements/1.1/'";
    const string extendedMapping = "xmlns:p='http://schemas.openxmlformats.org/officeDocument/2006/extended-properties'";
    const string coverMapping = "xmlns:c='http://schemas.microsoft.com/office/2006/coverPageProps'";

    // The stores Word keeps itself hold every element they have whatever the file says, so one the file has
    // no value for is blank and any other is not there.
    [Test]
    [Arguments("/cp:coreProperties[1]/dc:title[1]", CoreId, coreMapping, "The title")]
    [Arguments("/cp:coreProperties[1]/cp:keywords[1]", CoreId, coreMapping, "     ")]
    [Arguments("/cp:coreProperties[1]/dc:language[1]", CoreId, coreMapping, "held")]
    [Arguments("/p:Properties[1]/p:Company[1]", ExtendedId, extendedMapping, "The company")]
    [Arguments("/p:Properties[1]/p:Application[1]", ExtendedId, extendedMapping, "held")]
    [Arguments("/c:CoverPageProperties[1]/c:Abstract[1]", CoverPageId, coverMapping, "     ")]
    [Arguments("/c:CoverPageProperties[1]/c:Other[1]", CoverPageId, coverMapping, "held")]
    public Task AControl_ShowsAPropertyOfTheDocument(string path, string id, string prefixes, string expected) =>
        ReadsAlike(
            With(
                Document(P(Control(Held, Binding(path, storeId: id, prefixes: prefixes) + TextOnly))),
                [],
                "<dc:title>The title</dc:title><dc:language>en</dc:language>",
                "<Application>Word</Application><Company>The company</Company>"),
            Texts,
            expected);

    [Test]
    public Task ACoverPagesField_IsReadFromItsPart() =>
        ReadsAlike(
            With(
                Document(P(Control(Held, Binding("/c:CoverPageProperties[1]/c:Abstract[1]", storeId: CoverPageId, prefixes: coverMapping) + TextOnly))),
                [("<CoverPageProperties xmlns=\"http://schemas.microsoft.com/office/2006/coverPageProps\"><Abstract>In short</Abstract></CoverPageProperties>", CoverPageId)]),
            Texts,
            "In short");

    public const string FormattedStart = "&lt;?xml version=\"1.0\"?&gt;&lt;pkg:package xmlns:pkg=\"http://schemas.microsoft.com/office/2006/xmlPackage\"&gt;&lt;pkg:part pkg:name=\"/word/document.xml\"&gt;&lt;pkg:xmlData&gt;&lt;w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"&gt;&lt;w:body&gt;";
    public const string FormattedEnd = "&lt;w:sectPr/&gt;&lt;/w:body&gt;&lt;/w:document&gt;&lt;/pkg:xmlData&gt;&lt;/pkg:part&gt;&lt;/pkg:package&gt;";

    static string Formatted(string blocks) =>
        $"<a>{FormattedStart}{blocks.Replace("&", "&amp;").Replace("<", "&lt;")}{FormattedEnd}</a>";

    // The formatted text of a w15:dataBinding is a file of its own, whose blocks take the control's place and
    // whose runs do in a line.
    [Test]
    public async Task FormattedText_KeepsItsLook()
    {
        const string rich = "<w:p><w:pPr><w:jc w:val=\"right\"/></w:pPr><w:r><w:t xml:space=\"preserve\">rich </w:t></w:r><w:r><w:rPr><w:b/></w:rPr><w:t>value</w:t></w:r></w:p>";

        await ReadsAlike(
            Bind(Bound("/x:root/x:a", "", P(Held), "w15") + P(R("end")), Formatted(rich + rich)),
            _ => string.Join(' ', _.Elements.OfType<ParagraphElement>().Select(paragraph => $"{string.Join('|', paragraph.Runs.Select(run => $"{run.Text}:{run.Properties.Bold}"))}:{paragraph.Properties.Alignment}")),
            "rich :False|value:True:Right rich :False|value:True:Right end:False:Left");
        await ReadsAlike(
            Bind(Line(Bound("/x:root/x:a", "", prefix: "w15")), Formatted(rich)),
            _ => Describe(_.Elements),
            "[<|rich |value|>]");
    }

    // A picture of the text's own file is not the document's: the control keeps what Word last showed, as one
    // in a line does for text of several paragraphs, which Word sets as that many. (Word shows both.)
    [Test]
    public async Task FormattedTextThatCannotStandThere_LeavesTheControl()
    {
        await ReadsAlike(
            Bind(Bound("/x:root/x:a", "", P(Held), "w15"), Formatted("<w:p><w:r><w:drawing/></w:r></w:p>")),
            Texts,
            "held");
        await ReadsAlike(
            Bind(Line(Bound("/x:root/x:a", "", prefix: "w15")), Formatted(P(R("one")) + P(R("two")))),
            Texts,
            "<held>");
    }

    static string Item(int number) =>
        Control(
            P(Control(R($"held {number}"), Names("None") + Binding($"/x:root[1]/x:row[{number}]/x:n[1]") + TextOnly)),
            "<w15:repeatingSectionItem/>");

    // A repeating section has an item for each node, each bound to its own. With none it is left as it is.
    [Test]
    [Arguments(1, 3, "name 1/name 2/name 3")]
    [Arguments(3, 3, "name 1/name 2/name 3")]
    [Arguments(3, 1, "name 1")]
    [Arguments(2, 0, "held 1/held 2")]
    public Task ARepeatingSection_HasAnItemForEachNode(int items, int rows, string expected) =>
        ReadsAlike(
            Bind(
                Control(string.Concat(Enumerable.Range(1, items).Select(Item)), Binding("/x:root[1]/x:row", "w15") + "<w15:repeatingSection/>"),
                string.Concat(Enumerable.Range(1, rows).Select(_ => $"<row><n>name {_}</n></row>"))),
            Texts,
            expected);

    [Test]
    public Task ARepeatingSectionsRows_AreRowsOfItsTable()
    {
        var item = Control(
            $"<w:tr>{Cell(P(Control(R("held"), Binding("/x:root[1]/x:row[1]/x:n[1]") + TextOnly)))}{Cell(P(R("fixed")))}</w:tr>",
            "<w15:repeatingSectionItem/>");
        return ReadsAlike(
            Bind(
                Table(Control(item, Binding("/x:root[1]/x:row", "w15") + "<w15:repeatingSection/>")) + P(R("end")),
                "<row><n>one</n></row><row><n>two</n></row>"),
            _ => WrappedContent.Describe(_.Elements),
            "table(one,fixed;two,fixed) [end]");
    }

    // A picture control stood on a line of its own, with no picture, and broke the paragraph it was in in two.
    [Test]
    public Task APictureControl_StaysInItsLine() =>
        Reads(P(R("a") + Control($"<w:r>{Picture}</w:r>", "<w:picture/>") + R("b")), "[a|picture|b]");

    // Its text reaches the exports, which read the same model: the HTML form elements too.
    [Test]
    public async Task TheExports_ShowTheNodes()
    {
        var docx = Bind(
            P(Bound("/x:root/x:name")) +
            P(Bound("/x:root/x:on", "<w14:checkbox><w14:checked w14:val=\"0\"/></w14:checkbox>")) +
            P(Bound("/x:root/x:day", DateControl("d MMMM yyyy", "en-US", "dateTime"))),
            "<name>BOUND</name><on>true</on><day>2026-03-04</day>");
        string Html(HtmlExportOptions options)
        {
            using var stream = new MemoryStream(docx);
            return DocumentConverter.ConvertToHtml(stream, options);
        }

        await Assert.That(Html(new())).Contains("BOUND");
        await Assert.That(Html(new())).Contains("4 March 2026");
        await Assert.That(Html(new())).DoesNotContain("held");
        var form = Html(new()
        {
            WriteFormControls = true
        });
        await Assert.That(form).Contains("checked");
        await Assert.That(form).Contains("value=\"2026-03-04\"");
        using var markdown = new MemoryStream(docx);
        await Assert.That(DocumentConverter.ConvertToMarkdown(markdown)).Contains("BOUND").And.Contains("4 March 2026").And.DoesNotContain("held");
    }

    // The runs put in are of no place in the markup, so the editor's index leaves them alone; those of a
    // control that needed none are.
    [Test]
    public async Task OnlyTheRunsHeld_HaveASource()
    {
        using var stream = new MemoryStream(Bind(P(Bound("/x:root/x:name") + Bound("/x:root/x:same")), nodes));
        var parsed = new DocumentParser(captureSources: true).Parse(stream);

        await Assert.That(string.Join(' ', parsed.Elements.OfType<ParagraphElement>().Single().Runs.Select(_ => $"{_.Text}:{_.Source != null}")))
            .IsEqualTo("BOUND:False held:True");
    }

    // The XML and the XPaths come from the file: none may reach outside it, and what they cost is bounded.
    [Test]
    public async Task AStoreWithADocumentType_IsNotRead()
    {
        var secret = Path.GetTempFileName();
        await File.WriteAllTextAsync(secret, "SECRET");
        try
        {
            var docx = With(
                Document(P(Bound("/x:root/x:name"))),
                [($"<!DOCTYPE root [<!ENTITY s SYSTEM \"file:///{secret.Replace('\\', '/')}\">]><root xmlns=\"urn:x\"><name>&s;</name></root>", StoreId)]);

            await Assert.That(Texts(Parse(docx))).IsEqualTo("held");
        }
        finally
        {
            File.Delete(secret);
        }
    }

    [Test]
    [Arguments("//*[//*[//*[//*]]]")]
    [Arguments("//*[count(//*) = 0]")]
    [Arguments("//*[contains(string(/), 'none')]")]
    [Arguments("//*[last() = count(//*[last() = 1])]")]
    public async Task AnXPathThatAsksForTooMuch_IsGivenUp(string path)
    {
        var entries = string.Concat(Enumerable.Range(0, 20_000).Select(_ => $"<e>{_}</e>"));
        var docx = Bind(string.Concat(Enumerable.Repeat(P(Bound(path)), 200)), entries);
        var clock = Stopwatch.StartNew();

        var texts = Texts(Parse(docx));

        await Assert.That(clock.Elapsed).IsLessThan(TimeSpan.FromSeconds(30));
        await Assert.That(texts.Length).IsGreaterThan(0);
    }

    // A long text shown by many controls, and sections in sections that each ask for every node
    [Test]
    public async Task WhatIsPutIn_IsBounded()
    {
        var length = 0L;
        var parsed = Parse(Bind(string.Concat(Enumerable.Repeat(P(Bound("/x:root/x:a")), 100)), $"<a>{new string('x', 1 << 20)}</a>"));
        foreach (var paragraph in parsed.Elements.OfType<ParagraphElement>())
        {
            length += paragraph.Runs.Sum(_ => _.Text.Length);
        }

        await Assert.That(length).IsLessThan(9 << 20);

        var section = P(R("in"));
        for (var i = 0; i < 6; i++)
        {
            section = Control(Control(section, "<w15:repeatingSectionItem/>"), Binding("/x:root/x:row", "w15") + "<w15:repeatingSection/>");
        }

        var repeated = Parse(Bind(section, string.Concat(Enumerable.Repeat("<row/>", 100))));
        await Assert.That(repeated.Elements.Count).IsBetween(100, 500_000);
    }

    // Two hundred copies of a paragraph, or of a control in one, are few elements. A megabyte of text in each,
    // or an XPath of one, counts as many: about 32 million characters are copied, and no more.
    [Test]
    [Arguments("text")]
    [Arguments("path")]
    [Arguments("placeholder")]
    public async Task ACopyOfALongText_CountsItsLength(string kind)
    {
        const int copies = 200;
        var text = new string('x', 1 << 20);
        var rows = string.Concat(Enumerable.Repeat("<row/>", copies));
        var docx = kind switch
        {
            "text" => Bind(Section(P(R(text))), rows),
            "path" => Bind(Section(P(Control(R("in"), Binding($"/x:root/x:row[1]/x:{text}") + TextOnly))), rows),
            _ => Bind(
                string.Concat(Enumerable.Repeat(P(Control(Held, Binding("/x:root/x:a") + Names("Long") + TextOnly)), copies)),
                "<a/>",
                Placeholder("Long", P(R(text))))
        };

        // Those there is no room for are not there, or show five spaces
        var shown = Parse(docx).Elements.OfType<ParagraphElement>().Count(_ => _.Runs.Sum(run => run.Text.Length) != 5);

        await Assert.That(shown).IsBetween(15, 33);

        static string Section(string content) =>
            Control(Control(content, "<w15:repeatingSectionItem/>"), Binding("/x:root/x:row", "w15") + "<w15:repeatingSection/>");
    }

    // How much a placeholder comes to is worked out once, and not for each control that shows it, nor for each
    // there is no room for.
    [Test]
    public async Task ALongPlaceholder_IsMeasuredOnce()
    {
        var docx = Bind(
            string.Concat(Enumerable.Repeat(P(Control(Held, Binding("/x:root/x:a") + Names("Long") + TextOnly)), 500)),
            "<a/>",
            Placeholder("Long", P(R(new string('x', 12 << 20)))));
        using var stream = new MemoryStream(docx);
        var before = GC.GetAllocatedBytesForCurrentThread();

        var parsed = new DocumentParser().Parse(stream);

        var allocated = GC.GetAllocatedBytesForCurrentThread() - before;
        await Assert.That(parsed.Elements.Count).IsEqualTo(500);
        await Assert.That(allocated).IsLessThan(1L << 30);
    }

    [Test]
    public async Task AStoreThatNestsDeep_IsRead()
    {
        const int depth = 50_000;
        var docx = Bind(
            P(Bound("//x:name")),
            string.Concat(Enumerable.Repeat("<d>", depth)) + "<name>BOUND</name>" + string.Concat(Enumerable.Repeat("</d>", depth)));

        await Assert.That(Texts(Parse(docx))).IsEqualTo("BOUND");
    }

    [Test]
    public async Task AnXPathThatNestsDeep_IsNone()
    {
        const int depth = 5000;
        var docx = Bind(
            P(Bound(new string('(', depth) + "/x:root" + new string(')', depth))) +
            P(Bound("/x:root" + string.Concat(Enumerable.Repeat("/..", 2700)))),
            nodes);

        await Assert.That(Texts(Parse(docx))).IsEqualTo("held/held");
    }
}
