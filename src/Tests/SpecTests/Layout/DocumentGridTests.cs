/// <summary>
/// The document grid (<c>w:docGrid</c>) and spacing counted in lines (<c>w:beforeLines</c> /
/// <c>w:afterLines</c>). Word-probed in <c>document_grid_lines</c>, <c>document_grid_table</c> and
/// <c>spacing_line_units</c> (see their notes.md): an auto line takes whole grid pitches and is
/// centred in them, and a line unit is the grid pitch, or 12pt off a grid.
/// </summary>
public class DocumentGridTests
{
    static List<ParagraphElement> Paragraphs(string scenario) =>
        new DocumentParser().Parse(ProjectFiles.ProjectDirectory + "Inputs" + "word" + scenario + "input.docx")
            .Elements.Paragraphs().ToList();

    static ParagraphElement Labelled(List<ParagraphElement> paragraphs, string label) =>
        paragraphs.First(_ => _.Runs.Any(_ => _.Text.StartsWith(label)));

    [Test]
    public async Task A_paragraph_on_a_typed_grid_snaps_to_its_pitch()
    {
        var paragraphs = Paragraphs("document_grid_lines");

        await Assert.That(Labelled(paragraphs, "A0").Properties.GridLinePitchPoints).IsEqualTo(36);
        await Assert.That(Labelled(paragraphs, "E0").Properties.GridLinePitchPoints).IsEqualTo(0);
    }

    // Word sets a line in 36pt with w:pPr or without (asked over COM, 2026-12-24)
    [Test]
    public async Task A_paragraph_without_properties_snaps_too()
    {
        const string body =
            """
            <w:p><w:r><w:t>Bare</w:t></w:r></w:p>
            <w:p><w:pPr/><w:r><w:t>Empty</w:t></w:r></w:p>
            <w:p><w:pPr><w:snapToGrid w:val="0"/></w:pPr><w:r><w:t>Off</w:t></w:r></w:p>
            <w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>Cell</w:t></w:r></w:p></w:tc></w:tr></w:tbl>
            <w:sectPr><w:docGrid w:type="lines" w:linePitch="720"/></w:sectPr>
            """;
        var document = RawDocx.Parse(RawDocx.Build(body));

        await Assert.That(document.Elements.OfType<ParagraphElement>().Select(_ => _.Properties.GridLinePitchPoints)).IsEquivalentTo([36.0, 36.0, 0.0]);
        await Assert.That(document.Elements.OfType<TableElement>().Single().Rows[0].Cells[0].Content.FirstParagraph().Properties.GridLinePitchPoints).IsEqualTo(0);
    }

    [Test]
    public async Task An_untyped_grid_lays_out_nothing()
    {
        var paragraphs = Paragraphs("spacing_line_units");

        await Assert.That(paragraphs.All(_ => _.Properties.GridLinePitchPoints == 0)).IsTrue();
    }

    [Test]
    public async Task A_table_cell_snaps_under_adjustLineHeightInTable()
    {
        var document = new DocumentParser().Parse(ProjectFiles.ProjectDirectory + "Inputs" + "word" + "document_grid_table" + "input.docx");
        var cell = document.Elements.OfType<TableElement>().Single().Rows[0].Cells[0].Content.FirstParagraph();

        await Assert.That(cell.Properties.GridLinePitchPoints).IsEqualTo(36);
    }

    [Test]
    [Arguments("document_grid_lines", "K0", 36.0, 0.0)]
    [Arguments("document_grid_lines", "L0", 0.0, 18.0)]
    [Arguments("document_grid_lines", "M0", 0.0, 24.0)]
    [Arguments("document_grid_lines", "O0", 18.0, 0.0)]
    [Arguments("spacing_line_units", "K0", 12.0, 0.0)]
    [Arguments("spacing_line_units", "L0", 0.0, 6.0)]
    [Arguments("spacing_line_units", "M0", 0.0, 24.0)]
    [Arguments("spacing_line_units", "O0", 6.0, 0.0)]
    public async Task Line_units_count_in_the_grid_pitch_or_twelve_points(string scenario, string label, double before, double after)
    {
        var properties = Labelled(Paragraphs(scenario), label).Properties;

        await Assert.That(properties.SpacingBeforePoints).IsEqualTo(before).Within(0.001);
        await Assert.That(properties.SpacingAfterPoints).IsEqualTo(after).Within(0.001);
    }

    /// <summary>
    /// A line is as many whole pitches as its text takes, or its multiple of ONE pitch where that is more. Text two
    /// pitches tall gains nothing from 1.5 or 2 lines. Read off Word 16's XPS (2026-12-27, Arial at 12, 24 and 36pt
    /// on grids of 15.6, 18 and 36pt); Morph multiplied what the text took, and drew 24pt text at 1.5 lines 46.8pt
    /// apart for Word's 31.2.
    /// </summary>
    [Test]
    [Arguments(13.8, 36.0, 1.0, 36.0)]
    [Arguments(34.4, 36.0, 1.0, 36.0)]
    [Arguments(46.0, 36.0, 1.0, 72.0)]
    [Arguments(82.8, 36.0, 1.0, 108.0)]
    [Arguments(82.8, 25.0, 1.0, 100.0)]
    [Arguments(13.8, 36.0, 1.5, 54.0)]
    [Arguments(13.8, 25.0, 1.5, 37.5)]
    [Arguments(13.8, 36.0, 2.0, 72.0)]
    [Arguments(13.8, 36.0, 0.8, 36.0)]
    [Arguments(27.6, 15.6, 1.0, 31.2)]
    [Arguments(27.6, 15.6, 1.5, 31.2)]
    [Arguments(27.6, 15.6, 2.0, 31.2)]
    [Arguments(27.6, 15.6, 2.5, 39.0)]
    [Arguments(27.6, 15.6, 3.0, 46.8)]
    public async Task An_auto_line_is_its_whole_pitches_or_its_multiple_of_one(double natural, double pitch, double multiple, double height)
    {
        var (lineHeight, shift) = CanonicalTextMeasurer.GridLine(natural, pitch, multiple);

        await Assert.That(lineHeight).IsEqualTo(height).Within(0.001);
        await Assert.That(shift).IsEqualTo((height - natural) / 2).Within(0.001);
    }

    [Test]
    public async Task The_measurer_lays_a_gridded_line_at_the_grid_and_an_exact_one_off_it()
    {
        var gridded = Line(new()
        {
            GridLinePitchPoints = 36,
            LineSpacingMultiplier = 1
        });
        var exact = Line(new()
        {
            GridLinePitchPoints = 36,
            LineSpacingRule = LineSpacingRule.Exactly,
            LineSpacingPoints = 20
        });

        await Assert.That(gridded).IsEqualTo(36f).Within(0.001f);
        await Assert.That(exact).IsEqualTo(20f).Within(0.001f);
    }

    /// <summary>
    /// An at-least line is no shorter than the pitches its text takes, and where it is taller the text stands
    /// at the foot of the box, as it would in those (_probe_gridleast312, _probe_gridleast720, 2026-12-27).
    /// </summary>
    [Test]
    [Arguments(12, 36, 10, 36)]
    [Arguments(12, 36, 32, 36)]
    [Arguments(24, 15.6, 5, 31.2)]
    [Arguments(24, 15.6, 30, 31.2)]
    [Arguments(24, 15.6, 50, 50)]
    public async Task An_at_least_line_is_no_shorter_than_its_pitches(double size, double pitch, double least, double height)
    {
        var line = LineOf(
            new()
            {
                GridLinePitchPoints = pitch,
                LineSpacingRule = LineSpacingRule.AtLeast,
                LineSpacingPoints = least
            },
            size);
        var gridded = LineOf(
            new()
            {
                GridLinePitchPoints = pitch,
                LineSpacingMultiplier = 1
            },
            size);

        await Assert.That((double) line.Height).IsEqualTo(height).Within(0.001);
        await Assert.That(line.Height - line.Ascent).IsEqualTo(gridded.Height - gridded.Ascent).Within(0.001f);
    }

    static float Line(ParagraphProperties properties) =>
        LineOf(properties, 12).Height;

    static LaidOutLine LineOf(ParagraphProperties properties, double size) =>
        LayoutTestFonts.Measurer.LayoutLineContents(
            new()
            {
                Runs =
                [
                    new()
                    {
                        Text = "grid",
                        Properties = new()
                        {
                            FontFamily = "Arial",
                            FontSizePoints = size
                        }
                    }
                ],
                Properties = properties
            },
            400)[0];
}
