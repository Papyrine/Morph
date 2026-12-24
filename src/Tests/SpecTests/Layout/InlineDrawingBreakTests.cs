using static TextBoxProbe;

/// <summary>
/// A line breaks on either side of a picture, a shape or a text box that stands in it, with no space there.
/// Read from Word 16's XPS (2026-12-24), on a line of 468pt, in compatibility modes 12 and 15 alike.
/// </summary>
public class InlineDrawingBreakTests
{
    static readonly string word = new('w', 34);

    public static IEnumerable<Func<(string Kind, int Mode)>> Drawings() =>
        from kind in new[] {"picture", "shape", "box", "group"}
        from mode in new[] {12, 15}
        select (Func<(string, int)>) (() => (kind, mode));

    static string Drawing(string kind, double width) =>
        kind switch
        {
            "picture" => InlinePicture(width),
            "shape" => Inline(null, width, 30, Solid("CC0000")),
            "box" => Inline(Text("Hx"), width, 30, Solid("FFFFCC")),
            _ => InLine(Group(Shape(null, width, 30, Solid("CC0000")), width, 30), width, 30)
        };

    [Test]
    [MethodDataSource(nameof(Drawings))]
    public async Task Drawings_side_by_side_go_to_the_next_line_one_by_one(string kind, int mode)
    {
        var lines = Drawn(string.Concat(Enumerable.Repeat(Drawing(kind, 150), 4)), mode);

        await Assert.That(lines).IsEqualTo("[72][222][372]/[72]");
    }

    [Test]
    [MethodDataSource(nameof(Drawings))]
    public async Task One_is_parted_from_the_word_beside_it(string kind, int mode)
    {
        // A word of 295pt and a drawing of 200pt
        await Assert.That(Drawn(Run("aa " + word) + Drawing(kind, 200), mode)).IsEqualTo($"aa {word}/[72]");
        await Assert.That(Drawn(Drawing(kind, 200) + Run(word), mode)).IsEqualTo($"[72]/{word}");
        await Assert.That(Drawn(Drawing(kind, 100) + Run(word), mode)).IsEqualTo($"{word}[72]");
    }

    [Test]
    [Arguments("x")]
    [Arguments(",")]
    [Arguments(".")]
    [Arguments(")")]
    [Arguments("”")]
    [Arguments("!")]
    [Arguments("-x")]
    [Arguments("/x")]
    public async Task Whatever_follows_it_is_no_reason_to_stay(string text)
    {
        await Assert.That(Drawn(InlinePicture(467) + Run(text + " bb"))).IsEqualTo($"[72]/{text} bb");
        await Assert.That(Drawn(InlinePicture(400) + Run(text + " bb"))).IsEqualTo($"{text} bb[72]");
    }

    [Test]
    public async Task A_bordered_run_after_it_goes_to_the_next_line_whole()
    {
        var bordered = Run(word, """<w:bdr w:val="single" w:sz="8" w:space="4" w:color="auto"/>""");
        var page = Layout(Paragraph(InlinePicture(200) + bordered))[0];

        var line = page.Items.OfType<PlacedLine>().ElementAt(1);
        await Assert.That(line.Runs.Single().Text).IsEqualTo(word);
        await Assert.That(line.Runs.Single().X).IsGreaterThan(74);
    }

    [Test]
    public async Task An_autofit_column_is_as_narrow_as_the_widest()
    {
        // Word gives a column of four 100pt pictures beside one of words 186.8pt of a 468pt table; held
        // together they would take 400
        var words = Paragraph(Run(string.Concat(Enumerable.Repeat("some words that go on for a while ", 6))));
        var cells = string.Concat(
            new[] {Paragraph(string.Concat(Enumerable.Repeat(InlinePicture(100), 4))), words}
                .Select(_ => $"""<w:tc><w:tcPr><w:tcW w:w="0" w:type="auto"/></w:tcPr>{_}</w:tc>"""));
        var table = $"""<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/><w:tblLayout w:type="autofit"/></w:tblPr><w:tblGrid><w:gridCol w:w="4680"/><w:gridCol w:w="4680"/></w:tblGrid><w:tr>{cells}</w:tr></w:tbl>""";

        var row = Layout(table + Paragraph(""))[0].Items.OfType<PlacedTableRow>().Single();

        await Assert.That(row.Cells[0].Width).IsLessThan(240);
        await Assert.That(row.Cells[0].Content.OfType<PlacedLine>().Count()).IsGreaterThan(1);
    }

    // The lines of a paragraph, each its text and where each drawing in it starts.
    static string Drawn(string runs, int mode = 15) =>
        string.Join(
            '/',
            Layout(Paragraph(runs), mode: mode)[0]
                .Items
                .OfType<PlacedLine>()
                .Select(line => string.Concat(line.Runs.Select(_ => _.Text)) + string.Concat(line.Images.Select(_ => $"[{_.X:0}]"))));
}
