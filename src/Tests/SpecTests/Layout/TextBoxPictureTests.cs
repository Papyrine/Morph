using static TextBoxProbe;

/// <summary>
/// Pictures in the text of a text box: each is drawn once, in its line of the box. Word-probed (2026-12-24, a
/// 40x30pt picture between "in" and "box"), the box floating, in a line of text and in a group of either kind;
/// a picture with an anchor of its own stands in its line there as one without does.
/// </summary>
public class TextBoxPictureTests
{
    [Test]
    public async Task It_stands_in_its_line()
    {
        var page = Layout(Paragraph(Run("ANCHOR") + Box(Held(InlinePicture()), 200, 60, Solid("FFFFCC"))))[0];

        await Assert.That(Lines(page).Select(_ => _.Text)).IsEquivalentTo(["in  box", "ANCHOR"]);
        await Assert.That(Pictures(page)).IsEquivalentTo([(true, 40f, 30f)]);
    }

    [Test]
    public async Task In_a_group_it_leaves_the_group_where_it_is()
    {
        var page = Layout(Paragraph(Run("ANCHOR") + Float(Group(Shape(Held(InlinePicture()), 200, 60) + Shape(null, 200, 10, Solid("FF0000"), y: 60), 200, 70), 200, 70)))[0];

        await Assert.That(Lines(page).Select(_ => _.Text)).IsEquivalentTo(["in  box", "ANCHOR"]);
        await Assert.That(Pictures(page)).IsEquivalentTo([(true, 40f, 30f)]);
        await Assert.That(Shapes(page).OfType<PlacedShape>().Single().Y).IsEqualTo(72 + 36 + 60).Within(0.1f);
    }

    [Test]
    public async Task An_anchored_one_stands_in_its_line_too()
    {
        var page = Layout(Paragraph(Run("ANCHOR") + Box(Held(Float(PictureOf(40, 30), 40, 30)), 200, 60)))[0];

        await Assert.That(Lines(page).Select(_ => _.Text)).IsEquivalentTo(["in  box", "ANCHOR"]);
        await Assert.That(Pictures(page)).IsEquivalentTo([(true, 40f, 30f)]);
    }

    [Test]
    public async Task A_box_that_holds_nothing_else_draws_it()
    {
        // Word: a 50pt picture alone in a box at (172, 183.5) is drawn at (179.2, 187.1), over the box's fill
        var only = Paragraph(InlinePicture());
        var cream = Solid("FFFFCC");
        foreach (var drawing in new[]
                 {
                     Box(only, 200, 60, cream),
                     Box(only, 200, 60, cream, behind: true),
                     Float(Group(Shape(only, 200, 60, cream), 200, 60), 200, 60),
                     Inline(only, 200, 60, cream),
                     InLine(Group(Shape(only, 200, 60, cream), 200, 60), 200, 60)
                 })
        {
            var page = Layout(Paragraph(drawing))[0];
            var box = Shapes(page).OfType<PlacedShape>().Single();
            var picture = AllLines(page.Items).SelectMany(_ => _.Images).Single(_ => _.Data != null);

            await Assert.That(box.Shape.FillColorHex).IsEqualTo("FFFFCC");
            await Assert.That(picture.X - box.X).IsEqualTo(7.2f).Within(0.1f);
            await Assert.That(picture.Y - box.Y).IsEqualTo(3.6f).Within(0.7f);
        }
    }

    [Test]
    public async Task And_so_does_one_of_a_Word_file_in_the_box()
    {
        // Word 16, 2026-12-25: a picture anchored 100pt in and down in the file, the box floating or in a line
        var file = File(Held(Float(PictureOf(40, 30), 40, 30)));
        using var stream = new MemoryStream(File(Paragraph(Run("ANCHOR") + Box(EmbeddedFile.Chunk + Paragraph(Run("foot")), 200, 100)), embedded: file));
        var page = Layout(new DocumentParser().Parse(stream))[0];

        await Assert.That(Lines(page).Select(_ => _.Text)).IsEquivalentTo(["in  box", "foot", "ANCHOR"]);
        await Assert.That(Pictures(page)).IsEquivalentTo([(true, 40f, 30f)]);
    }

    [Test]
    public async Task One_in_a_box_of_a_file_with_a_fallback_is_drawn_once()
    {
        var drawing = Box(Held(InlinePicture()), 200, 60).Trim()["<w:r>".Length..^"</w:r>".Length];
        var alternate =
            $"""
             <w:r><mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="wps">{drawing}</mc:Choice>
             <mc:Fallback><w:pict><v:shape xmlns:v="urn:schemas-microsoft-com:vml" style="position:absolute;width:200pt;height:60pt"><v:textbox><w:txbxContent>{Held(InlinePicture())}</w:txbxContent></v:textbox></v:shape></w:pict></mc:Fallback></mc:AlternateContent></w:r>
             """;

        var page = Layout(Paragraph(Run("ANCHOR") + alternate))[0];

        await Assert.That(Lines(page).Select(_ => _.Text)).IsEquivalentTo(["in  box", "ANCHOR"]);
        await Assert.That(Pictures(page)).IsEquivalentTo([(true, 40f, 30f)]);
    }

    static string Held(string picture) =>
        Paragraph(Run("in ") + picture + Run(" box"));

    // Whether each picture of the page stands in a line that has text of the box in it, and its size.
    static IEnumerable<(bool InBox, float Width, float Height)> Pictures(LaidOutPage page) =>
        AllLines(page.Items).SelectMany(line => line.Images.Select(_ => (line.Runs.Any(run => run.Text.Contains("in")), _.Width, _.Height)));

    static IEnumerable<PlacedLine> AllLines(IEnumerable<PlacedItem> items) =>
        items.SelectMany(item => item switch
        {
            PlacedLine line => [line, .. AllLines(line.BoxedItems)],
            PlacedRotatedGroup group => AllLines(group.Items),
            PlacedClipGroup clip => AllLines(clip.Items),
            _ => Enumerable.Empty<PlacedLine>()
        });
}
