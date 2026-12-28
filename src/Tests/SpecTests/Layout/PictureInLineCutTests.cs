using static TextBoxProbe;

/// <summary>
/// Where Word cuts a picture that stands in a line of text, and how tall a line with drawings in it is, as Word 16
/// draws them in modes 12 and 15 (its XPS, 2026-12-28).
/// </summary>
public class PictureInLineCutTests
{
    const float line = 13.8f;

    // How far down an exact line of 20pt its pictures stand
    const float baseline = 16;

    static string Exact(string runs, double before = 0, double after = 0, double height = 20) =>
        $"""<w:p><w:pPr><w:spacing w:before="{before * 20}" w:after="{after * 20}" w:line="{height * 20}" w:lineRule="exact"/></w:pPr>{runs}</w:p>""";

    static PlacedClipGroup Cut(LaidOutPage page) =>
        page.Items
            .OfType<PlacedLine>()
            .SelectMany(_ => _.Images)
            .SelectMany(_ => _.Composed ?? [])
            .OfType<PlacedClipGroup>()
            .Single();

    // From where the paragraph's own space before starts, down to where its space after ends or the picture does
    [Test]
    public async Task ItShowsInItsParagraphsBand()
    {
        var cut = Cut(Layout(Text("above") + Exact(InlinePicture(40, 60), before: 10, after: 6))[0]);

        await Assert.That(cut.Y).IsEqualTo(72 + line).Within(0.1f);
        await Assert.That(cut.Height).IsEqualTo(10 + baseline).Within(0.1f);
        await Assert.That(cut.CutsPicture).IsTrue();

        // The picture is whole in it, and stands on the line's baseline
        var picture = (PlacedImage) cut.Items.Single();
        await Assert.That((picture.Width, picture.Height)).IsEqualTo((40f, 60f));
        await Assert.That(picture.Y).IsLessThan(cut.Y);
    }

    // So one in a paragraph's second line shows over its first
    [Test]
    public async Task ItShowsOverTheLinesOfItsOwnParagraph()
    {
        var cut = Cut(Layout(Text("above") + Exact(Run("one") + "<w:r><w:br/></w:r>" + InlinePicture(40, 60)))[0]);

        await Assert.That(cut.Y).IsEqualTo(72 + line).Within(0.1f);
        await Assert.That(cut.Height).IsEqualTo(20 + baseline).Within(0.1f);
    }

    // Its sides are not cut, however far past the margin it reaches
    [Test]
    public async Task ItsSidesAreWhole()
    {
        var cut = Cut(Layout(Exact(InlinePicture(500, 60)))[0]);
        var picture = cut.Items.Single();

        await Assert.That(cut.X).IsLessThanOrEqualTo(picture.X);
        await Assert.That(cut.X + cut.Width).IsGreaterThanOrEqualTo(picture.X + picture.Width);
    }

    // At the text rectangle of a text box, on every side
    [Test]
    public async Task ATextBox_CutsItAtItsTextRectangle()
    {
        var box = Box(Exact(InlinePicture(300, 30), height: 40), 200, 60, body: """<wps:bodyPr lIns="127000" tIns="63500" rIns="127000" bIns="63500"/>""");
        var page = Layout(Paragraph(Run("ANCHOR") + box))[0];
        var cuts = Clips(page.Items).Where(_ => Shapes(page with {Items = [_]}).OfType<PlacedImage>().Any()).ToList();
        var right = cuts.Min(_ => _.X + _.Width);

        await Assert.That(right).IsEqualTo(72 + 200 - 10).Within(0.1f);
    }

    // A shape, and a picture its line has room for, are not cut
    [Test]
    public async Task AShape_IsNotCut()
    {
        foreach (var content in new[] {Exact(InLine(Shape(null, 40, 60, Solid("FF0000")), 40, 60)), Paragraph(InlinePicture(40, 60))})
        {
            await Assert.That(Clips(Layout(content)[0].Items)).IsEmpty();
        }
    }

    // Blanks beside drawings take none of the line's height, so it is the tallest of them; a no-break space is text
    [Test]
    [Arguments(" ", 50f)]
    [Arguments("   ", 50f)]
    [Arguments("&#160;", 50f + 2.6f)]
    [Arguments("x", 50f + 2.6f)]
    public async Task ALineOfDrawingsAndBlanks_IsAsTallAsTheTallest(string between, float expected)
    {
        var page = Layout(Paragraph(InlinePicture(40, 30) + Run(between) + InlinePicture(40, 50) + Run(" ")) + Text("after"))[0];
        var after = Lines(page).Single(_ => _.Text == "after").Baseline;

        await Assert.That(after - 72 - 11.16f).IsEqualTo(expected).Within(0.3f);
    }

    static IEnumerable<PlacedClipGroup> Clips(IEnumerable<PlacedItem> items) =>
        items.SelectMany(item => item switch
        {
            PlacedClipGroup clip => Clips(clip.Items).Prepend(clip),
            PlacedLine placed => Clips(placed.Images.SelectMany(_ => _.Composed ?? [])),
            _ => []
        });
}
