/// <summary>
/// How a table style aligns the paragraphs of its cells (<c>w:pPr/w:jc</c> of the style, and of a region of it
/// such as the first row). Every expected cell was read off Word 16's XPS of the same table (<c>_probe_tjc</c>,
/// with document defaults that align left, centre and not at all, and <c>_probe_tjcmore</c>, 2026-12-27). Morph
/// passed it over.
/// </summary>
public class TableStyleAlignmentTests
{
    static string TableStyle(string name, string alignment, string regions = "", string basedOn = "TableNormal") =>
        $"""<w:style w:type="table" w:styleId="{name}"><w:name w:val="{name}"/><w:basedOn w:val="{basedOn}"/>{Aligned(alignment)}{regions}</w:style>""";

    static string Region(string kind, string alignment) =>
        $"""<w:tblStylePr w:type="{kind}">{Aligned(alignment)}</w:tblStylePr>""";

    static string ParagraphStyle(string name, string alignment) =>
        $"""<w:style w:type="paragraph" w:styleId="{name}"><w:name w:val="{name}"/><w:basedOn w:val="Normal"/>{Aligned(alignment)}</w:style>""";

    static string Aligned(string alignment) =>
        alignment == "" ? "" : $"<w:pPr>{Alignment(alignment)}</w:pPr>";

    static string Alignment(string alignment) =>
        $"""<w:jc w:val="{alignment}"/>""";

    static readonly string styles =
        $"""
         <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>
         <w:style w:type="table" w:default="1" w:styleId="TableNormal"><w:name w:val="Normal Table"/></w:style>
         {TableStyle("Right", "right")}
         {TableStyle("Centre", "center")}
         {TableStyle("OnRight", "", basedOn: "Right")}
         {TableStyle("CentreOnRight", "center", basedOn: "Right")}
         {TableStyle("First", "", Region("firstRow", "center") + Region("firstCol", "right"))}
         {TableStyle("OnFirst", "", basedOn: "First")}
         {TableStyle("Both", "right", Region("firstRow", "center"))}
         {TableStyle("FirstLeft", "right", Region("firstRow", "left"))}
         {ParagraphStyle("ParagraphCentre", "center")}
         {ParagraphStyle("ParagraphSilent", "")}
         {ParagraphStyle("ParagraphLeft", "left")}
         """;

    // A paragraph in no style, one in each of three, and one aligned left itself
    static readonly string[] five =
    [
        "",
        """<w:pStyle w:val="ParagraphCentre"/>""",
        """<w:pStyle w:val="ParagraphSilent"/>""",
        """<w:pStyle w:val="ParagraphLeft"/>""",
        Alignment("left")
    ];

    static string Table(string style, IEnumerable<string> paragraphs)
    {
        var row = $"<w:tr>{string.Concat(paragraphs.Select(_ => $"""<w:tc><w:tcPr><w:tcW w:w="1800" w:type="dxa"/></w:tcPr><w:p><w:pPr>{_}</w:pPr><w:r><w:t>H</w:t></w:r></w:p></w:tc>"""))}</w:tr>";
        return $"""<w:tbl><w:tblPr><w:tblStyle w:val="{style}"/><w:tblW w:w="0" w:type="auto"/><w:tblLook w:val="04A0" w:firstRow="1" w:lastRow="0" w:firstColumn="1" w:lastColumn="0" w:noHBand="0" w:noVBand="1"/></w:tblPr><w:tblGrid>{string.Concat(paragraphs.Select(_ => """<w:gridCol w:w="1800"/>"""))}</w:tblGrid>{row}{row}</w:tbl>""";
    }

    static ParsedDocument Parse(string body, string documentAlignment = "") =>
        RawDocx.Parse(RawDocx.Build(
            body,
            styles: $"<w:docDefaults><w:pPrDefault>{Aligned(documentAlignment)}</w:pPrDefault></w:docDefaults>{styles}"));

    // Each row's cells by a letter: left, centre, right, justified
    static string Alignments(ParsedDocument document) =>
        string.Join(
            " / ",
            document.Elements.OfType<TableElement>().First().Rows.Select(row =>
                string.Concat(row.Cells.Select(_ => _.Content.FirstParagraph().Properties.Alignment.ToString()[0]))));

    /// <summary>
    /// A paragraph's own style stands over the table's, whatever that says, and its own alignment over them both.
    /// </summary>
    [Test]
    [Arguments("Right", "RCRLL / RCRLL")]
    [Arguments("Centre", "CCCLL / CCCLL")]
    [Arguments("OnRight", "RCRLL / RCRLL")]
    [Arguments("CentreOnRight", "CCCLL / CCCLL")]
    // The corner is in the first row before it is in the first column. A w:jc="left" that only repeats what the
    // paragraph has without the region gives way to the region
    [Arguments("First", "CCCLC / RCLLL")]
    [Arguments("OnFirst", "CCCLC / RCLLL")]
    [Arguments("Both", "CCCLL / RCRLL")]
    [Arguments("FirstLeft", "LCLLL / RCRLL")]
    public async Task TheStyleAlignsWhatNoOtherDoes(string style, string expected)
    {
        await Assert.That(Alignments(Parse(Table(style, five)))).IsEqualTo(expected);
        await Assert.That(Alignments(Parse(Table(style, five), documentAlignment: "left"))).IsEqualTo(expected);
    }

    /// <summary>The document's defaults stand under the table style.</summary>
    [Test]
    [Arguments("Right", "RCRLL / RCRLL")]
    [Arguments("First", "CCCLL / RCCLL")]
    public async Task TheDocumentsDefaults_StandUnderIt(string style, string expected) =>
        await Assert.That(Alignments(Parse(Table(style, five), documentAlignment: "center"))).IsEqualTo(expected);

    /// <summary>A direct alignment other than the paragraph's own stands over a region, over its style's too.</summary>
    [Test]
    public async Task ADirectAlignment_StandsOverARegion()
    {
        var paragraphs = new[]
        {
            five[1] + Alignment("left"),
            Alignment("start"),
            Alignment("both"),
            Alignment("right")
        };

        await Assert.That(Alignments(Parse(Table("First", paragraphs)))).IsEqualTo("LCJR / LLJR");
    }

    /// <summary>What stands after a table, or in a table of another style, is not aligned by it.</summary>
    [Test]
    public async Task ItEndsWithItsTable()
    {
        var plain = Table("TableNormal", five);
        var document = Parse($"{Table("Both", five)}<w:p><w:r><w:t>After</w:t></w:r></w:p>{plain}");

        await Assert.That(document.Elements.OfType<ParagraphElement>().First().Properties.Alignment).IsEqualTo(TextAlignment.Left);

        var tables = document.Elements.OfType<TableElement>().ToList();
        await Assert.That(tables[1].Rows.SelectMany(_ => _.Cells).Count(_ => _.Content.FirstParagraph().Properties.Alignment == TextAlignment.Right)).IsEqualTo(0);
    }

    /// <summary>
    /// A text box in a cell takes nothing of the table's style, nor of a region of it: a red bold 20pt one
    /// aligned right left the box's line at its margin in the document's own look, and so did a first row that
    /// is centred (<c>_probe_tboxlook</c>, <c>_probe_rtlheader15</c>).
    /// </summary>
    [Test]
    public async Task ATextBoxInACell_IsOutsideTheStyle()
    {
        const string box =
            """
            <w:p><w:r><w:drawing>
            <wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="1" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">
            <wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>
            <wp:extent cx="914400" cy="457200"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:wrapNone/><wp:docPr id="1" name="Box"/><wp:cNvGraphicFramePr/>
            <a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">
            <wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="457200"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr>
            <wps:txbx><w:txbxContent><w:p><w:r><w:t>In</w:t></w:r></w:p><w:p><w:r><w:t>it</w:t></w:r></w:p></w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp>
            </a:graphicData></a:graphic></wp:anchor></w:drawing></w:r><w:r><w:t>Beside</w:t></w:r></w:p>
            """;
        const string loud =
            """
            <w:style w:type="table" w:styleId="Loud"><w:name w:val="Loud"/><w:pPr><w:spacing w:before="200" w:after="200"/><w:jc w:val="right"/></w:pPr><w:rPr><w:b/><w:color w:val="FF0000"/><w:sz w:val="40"/></w:rPr>
            <w:tblStylePr w:type="firstRow"><w:pPr><w:jc w:val="center"/></w:pPr></w:tblStylePr></w:style>
            """;
        var document = RawDocx.Parse(RawDocx.Build(
            $"""
             <w:tbl><w:tblPr><w:tblStyle w:val="Loud"/><w:tblW w:w="4000" w:type="dxa"/><w:tblLook w:val="0020" w:firstRow="1"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid>
             <w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>{box}<w:p><w:r><w:t>Below</w:t></w:r></w:p></w:tc></w:tr></w:tbl>
             """,
            styles: loud));
        var cell = document.Elements.OfType<TableElement>().Single().Rows[0].Cells[0];
        var inBox = cell.Floats.OfType<FloatingTextBoxElement>().Single().Content.OfType<ParagraphElement>().First();
        var beside = cell.Content.OfType<ParagraphElement>().ToList();

        await Assert.That(inBox.Properties.Alignment).IsEqualTo(TextAlignment.Left);
        await Assert.That(inBox.Properties.SpacingBeforePoints).IsEqualTo(0);
        await Assert.That(inBox.Runs[0].Properties.Bold).IsFalse();
        await Assert.That(inBox.Runs[0].Properties.ColorHex).IsNull();

        // The cell's own paragraphs, before the box and after it, are in it
        foreach (var paragraph in beside)
        {
            await Assert.That(paragraph.Properties.Alignment).IsEqualTo(TextAlignment.Center);
            await Assert.That(paragraph.Properties.SpacingBeforePoints).IsEqualTo(10);
            await Assert.That(paragraph.Runs[^1].Properties.Bold).IsTrue();
        }
    }
}
