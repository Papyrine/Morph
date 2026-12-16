using System.Text;

/// <summary>
/// A table with no table style, neither a <c>w:tblStyle</c> of its own nor a default in the styles
/// part, takes Word's bare padding: 0.5pt left and right, and an empty cell 0.3pt of content. Read
/// over COM and off Word's XPS (Word 16, 2026-12-16, <c>_probe_pad12</c>, <c>_probe_pad15</c>,
/// <c>_probe_padstyles</c>, <c>_probe_padgrid</c>, <c>_probe_emptycell</c>): a 100% table of an empty
/// cell and a cell of long text lays out 1.3 and 467.7pt wide in mode 12 and 1.3 and 466.7 in mode 15,
/// its border on the margin in both. A style of the document's own that states no sides gives 0
/// (table_default_style).
/// </summary>
public class UnstyledTablePaddingTests
{
    const string wordNamespace = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

    static readonly string longText = string.Join(' ', Enumerable.Repeat("word", 160));

    [Test]
    public async Task Without_a_styles_part_the_sides_are_half_a_point()
    {
        var table = Parse(Build(null, null, "", ["", "a"])).Elements.OfType<TableElement>().Single();

        await Assert.That(table.Properties.DefaultCellPadding).IsEqualTo(new CellSpacing(0, 0.5, 0, 0.5));
        await Assert.That(table.Properties.DefaultCellPaddingDeclared).IsFalse();
    }

    [Test]
    public async Task A_styles_part_with_no_table_style_gives_the_same()
    {
        var styles = "<w:docDefaults><w:rPrDefault><w:rPr><w:sz w:val=\"20\"/></w:rPr></w:rPrDefault></w:docDefaults>";
        var table = Parse(Build(null, styles, "", ["", "a"])).Elements.OfType<TableElement>().Single();

        await Assert.That(table.Properties.DefaultCellPadding).IsEqualTo(new CellSpacing(0, 0.5, 0, 0.5));
    }

    [Test]
    public async Task A_default_table_style_of_the_documents_own_that_states_no_sides_gives_none()
    {
        var styles = "<w:style w:type=\"table\" w:styleId=\"DefaultTbl\" w:default=\"true\" w:customStyle=\"true\">" +
                     "<w:name w:val=\"DefaultTbl\"/><w:tblPr><w:tblBorders><w:insideH w:val=\"single\" w:sz=\"12\"/></w:tblBorders></w:tblPr></w:style>";
        var table = Parse(Build(null, styles, "", ["", "a"])).Elements.OfType<TableElement>().Single();

        await Assert.That(table.Properties.DefaultCellPadding).IsEqualTo(new CellSpacing(0));
    }

    [Test]
    public async Task Top_and_bottom_margins_alone_keep_the_half_point_sides()
    {
        var margins = "<w:tblCellMar><w:top w:w=\"144\" w:type=\"dxa\"/><w:bottom w:w=\"144\" w:type=\"dxa\"/></w:tblCellMar>";
        var table = Parse(Build(null, null, margins, ["", "a"])).Elements.OfType<TableElement>().Single();

        await Assert.That(table.Properties.DefaultCellPadding).IsEqualTo(new CellSpacing(7.2, 0.5, 7.2, 0.5));
    }

    [Test]
    [Arguments(null, 467.7f)]
    [Arguments(15, 466.7f)]
    public async Task An_empty_cell_beside_long_text_is_a_point_and_three_tenths(int? mode, float textCellWidth)
    {
        var document = Parse(Build(mode, null, "", ["", longText]));
        var row = new Fragmenter(LayoutTestFonts.Measurer, document.Compatibility)
            .Layout(document.Elements, document.PageSettings)
            .Pages[0]
            .Items
            .OfType<PlacedTableRow>()
            .First();

        await Assert.That(row.Cells[0].X).IsEqualTo(72f).Within(0.01f);
        await Assert.That(row.Cells[0].Width).IsEqualTo(1.3f).Within(0.01f);
        await Assert.That(row.Cells[1].Width).IsEqualTo(textCellWidth).Within(0.01f);
    }

    [Test]
    [Arguments(null, 489.6f)]
    [Arguments(15, 468f)]
    public async Task A_full_width_table_with_declared_sides_sits_on_the_margin_and_takes_both(int? mode, float total)
    {
        // _probe_pad12 table C: 10.8pt sides, 21.9 and 467.7 in mode 12 and 21.9 and 446.1 in mode 15,
        // the first cell's text at 82.8 in both.
        var margins = "<w:tblCellMar><w:left w:w=\"216\" w:type=\"dxa\"/><w:right w:w=\"216\" w:type=\"dxa\"/></w:tblCellMar>";
        var document = Parse(Build(mode, null, margins, ["", longText]));
        var row = new Fragmenter(LayoutTestFonts.Measurer, document.Compatibility)
            .Layout(document.Elements, document.PageSettings)
            .Pages[0]
            .Items
            .OfType<PlacedTableRow>()
            .First();

        await Assert.That(row.Cells[0].X).IsEqualTo(72f).Within(0.01f);
        await Assert.That(row.Cells[0].Width).IsEqualTo(21.9f).Within(0.01f);
        await Assert.That(row.Cells.Sum(_ => _.Width)).IsEqualTo(total).Within(0.01f);
    }

    static ParsedDocument Parse(MemoryStream stream) =>
        new DocumentParser().Parse(stream);

    // A 100% table of one row in a package with no styles part unless one is given, and no
    // settings part (compatibility mode 12) unless a mode is.
    static MemoryStream Build(int? mode, string? styles, string tableMargins, string[] cells)
    {
        var body = string.Concat(cells.Select(_ => $"<w:tc><w:p>{(_.Length == 0 ? "" : $"<w:r><w:t>{_}</w:t></w:r>")}</w:p></w:tc>"));
        var document = $"<w:document xmlns:w=\"{wordNamespace}\"><w:body>" +
                       $"<w:tbl><w:tblPr><w:tblW w:w=\"5000\" w:type=\"pct\"/>{tableMargins}</w:tblPr><w:tr>{body}</w:tr></w:tbl><w:p/>" +
                       "<w:sectPr><w:pgSz w:w=\"12240\" w:h=\"15840\"/>" +
                       "<w:pgMar w:top=\"1440\" w:right=\"1440\" w:bottom=\"1440\" w:left=\"1440\" w:header=\"720\" w:footer=\"720\" w:gutter=\"0\"/>" +
                       "</w:sectPr></w:body></w:document>";
        var stream = new MemoryStream();
        using (var package = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            var mainPart = package.AddMainDocumentPart();
            Feed(mainPart, document);
            if (styles != null)
            {
                Feed(mainPart.AddNewPart<StyleDefinitionsPart>(), $"<w:styles xmlns:w=\"{wordNamespace}\">{styles}</w:styles>");
            }

            if (mode != null)
            {
                Feed(mainPart.AddNewPart<DocumentSettingsPart>(),
                    $"<w:settings xmlns:w=\"{wordNamespace}\"><w:compat><w:compatSetting w:name=\"compatibilityMode\" " +
                    $"w:uri=\"http://schemas.microsoft.com/office/word\" w:val=\"{mode}\"/></w:compat></w:settings>");
            }
        }

        stream.Position = 0;
        return stream;
    }

    static void Feed(OpenXmlPart part, string xml)
    {
        using var data = new MemoryStream(Encoding.UTF8.GetBytes(xml));
        part.FeedData(data);
    }
}
