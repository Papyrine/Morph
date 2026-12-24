/// <summary>
/// An on/off element is on when it is there, unless its <c>w:val</c> says otherwise (ECMA-376 17.17.4).
/// Some were read by their presence alone, so a section that says <c>w:titlePg w:val="0"</c> had a first
/// page of its own, which Word gives it none of.
/// </summary>
public class OnOffElementTests
{
    [Test]
    [Arguments(null, true)]
    [Arguments("1", true)]
    [Arguments("true", true)]
    [Arguments("on", true)]
    [Arguments("0", false)]
    [Arguments("false", false)]
    [Arguments("off", false)]
    public async Task An_element_is_on_unless_it_says_otherwise(string? value, bool expected)
    {
        string Element(string name) => value == null ? $"<w:{name}/>" : $"<w:{name} w:val=\"{value}\"/>";

        var section =
            $"""<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>{Element("titlePg")}<w:docGrid w:type="lines" w:linePitch="360"/></w:sectPr>""";
        var body =
            $"""<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc><w:tcPr>{Element("noWrap")}{Element("hideMark")}</w:tcPr><w:p><w:r><w:t>Cell</w:t></w:r></w:p></w:tc></w:tr></w:tbl>""" +
            CheckBox(Element("default")) +
            CheckBox(Element("checked")) +
            CheckBox("<w:default w:val=\"0\"/>" + Element("checked")) +
            CheckBox("<w:default w:val=\"1\"/>" + Element("checked")) +
            section;
        var document = RawDocx.Parse(RawDocx.Build(body, settings: $"<w:compat>{Element("adjustLineHeightInTable")}</w:compat>"));

        await Assert.That(document.PageSettings.DifferentFirstPage).IsEqualTo(expected);
        var cell = document.Elements.OfType<TableElement>().Single().Rows.Single().Cells.Single();
        await Assert.That(cell.Properties.NoWrap).IsEqualTo(expected);
        await Assert.That(cell.Properties.HideMark).IsEqualTo(expected);

        // Lines in a table go on the document's grid only where the setting says so
        var inCell = cell.Content.OfType<ParagraphElement>().Single();
        await Assert.That(inCell.Properties.GridLinePitchPoints > 0).IsEqualTo(expected);

        // A box that has no w:checked is as w:default has it, and w:default says nothing beside one
        var boxes = document.Elements.OfType<ParagraphElement>().Select(_ => _.Runs.Single().FormControl!.Checked);
        await Assert.That(boxes).IsEquivalentTo(Enumerable.Repeat(expected, 4));
    }

    // The styles an editor offers: none hidden, and of the semi-hidden only the gallery's own
    [Test]
    [Arguments("hidden", null, false)]
    [Arguments("hidden", "0", true)]
    [Arguments("semiHidden", null, false)]
    [Arguments("semiHidden", "0", true)]
    public async Task A_style_is_offered_unless_it_says_it_is_hidden(string name, string? value, bool expected)
    {
        var element = value == null ? $"<w:{name}/>" : $"<w:{name} w:val=\"{value}\"/>";
        var docx = RawDocx.Build(
            "<w:p/>",
            $"""<w:style w:type="paragraph" w:customStyle="1" w:styleId="Mine"><w:name w:val="Mine"/>{element}</w:style>""");
        using var stream = new MemoryStream(docx);
        using var document = WordprocessingDocument.Open(stream, false);

        await Assert.That(StyleCatalog.Read(document.MainDocumentPart).Any(_ => _.Id == "Mine")).IsEqualTo(expected);
    }

    static string CheckBox(string state) =>
        $"""<w:p><w:r><w:fldChar w:fldCharType="begin"><w:ffData><w:name w:val="Check1"/><w:checkBox><w:sizeAuto/>{state}</w:checkBox></w:ffData></w:fldChar></w:r><w:r><w:instrText> FORMCHECKBOX </w:instrText></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>""";
}
