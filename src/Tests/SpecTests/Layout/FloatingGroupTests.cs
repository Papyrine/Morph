using static TextBoxProbe;

/// <summary>
/// Where the members of a floating group stand, and where a drawing turned a quarter does that is aligned. The rules
/// are read from Word 16's XPS (2026-12-28), modes 12, 14 and 15 alike but where a test names the mode.
/// </summary>
public class FloatingGroupTests
{
    const float left = 72;
    const float top = 72 + 36;

    // A line of 12pt Arial and the insets over and under it
    const float fitted = 13.8f + 7.2f;

    static readonly string cream = Solid("FFFFCC");

    static readonly string fits = Shape(Text("Hx"), 100, 60, cream, body: "<wps:bodyPr><a:spAutoFit/></wps:bodyPr>", x: 30, y: 40);

    static LaidOutPage Page(string group, string wrap = "<wp:wrapNone/>", string after = "", int mode = 15) =>
        Layout(Paragraph(Run("ANCHOR") + Float(group, 200, 100, wrap)) + after, mode: mode)[0];

    // The group's box is the one about its members as they come out, and its corner is what the offset places
    [Test]
    public async Task OneWithABoxThatFitsItsText_StandsByTheBoxAboutItsMembers()
    {
        var shapes = Shapes(Page(Group(Shape(null, 50, 10, cream, x: 30, y: 20) + fits, 200, 100)));

        await Assert.That((shapes[0].X, shapes[0].Y)).IsEqualTo((left, top));
        await Assert.That((shapes[1].X, shapes[1].Y)).IsEqualTo((left, top + 20));
        await Assert.That(shapes[1].Height).IsEqualTo(fitted).Within(0.3f);
    }

    // Where the file has them, with no box that goes by its text
    [Test]
    public async Task OneWithNone_StandsByTheBoxItStates()
    {
        var shape = Shapes(Page(Group(Shape(null, 50, 10, cream, x: 30, y: 20), 200, 100))).Single();

        await Assert.That((shape.X, shape.Y)).IsEqualTo((left + 30, top + 20));
    }

    [Test]
    public async Task TextGoesPastTheBoxAboutTheMembers()
    {
        var after = string.Concat(Enumerable.Range(1, 3).Select(_ => Text($"line {_}")));
        var lines = Lines(Page(Group(Shape(null, 50, 10, cream, x: 30, y: 20) + fits, 200, 100), Top, after));

        // One line has room above the group and the next is under it, 20 for the shape and the gap and then the box
        await Assert.That(lines.Single(_ => _.Text == "line 1").Baseline).IsLessThan(top);
        await Assert.That(lines.Single(_ => _.Text == "line 2").Baseline).IsEqualTo(top + 20 + fitted + 11.16f).Within(0.5f);
    }

    // The place is mirrored with the group; the text is not, but stands on its head in one mirrored up and down
    [Test]
    [Arguments("flipH", 200 - 30 - 100, 20, 0)]
    [Arguments("flipV", 30, 100 - 20 - 40, -180)]
    public async Task AMirroredGroup_MirrorsWhereItsBoxesStand(string flip, float x, float y, float turn)
    {
        var group = Group(Shape(Text("Hx"), 100, 40, cream, x: 30, y: 20), 200, 100)
            .Replace("<wpg:grpSpPr><a:xfrm>", $"""<wpg:grpSpPr><a:xfrm {flip}="1">""");
        var page = Page(group);
        var shape = Shapes(page).Single();

        await Assert.That((shape.X, shape.Y)).IsEqualTo((left + x, top + y));
        await Assert.That(Drawn(page).Single(_ => _.Text == "Hx").Turn).IsEqualTo(turn);
    }

    // Turned about the middle of its extent, its members with it
    [Test]
    public async Task ATurnedGroup_TurnsItsMembersAboutItsMiddle()
    {
        var group = Group(Shape(null, 40, 20, cream), 200, 100)
            .Replace("<wpg:grpSpPr><a:xfrm>", """<wpg:grpSpPr><a:xfrm rot="5400000">""");
        var shape = (PlacedShape) Shapes(Page(group)).Single();

        // The member's middle, 80 left of the group's and 40 above it, comes to be 40 right of it and 80 above
        await Assert.That(shape.X + shape.Width / 2).IsEqualTo(left + 100 + 40).Within(0.01f);
        await Assert.That(shape.Y + shape.Height / 2).IsEqualTo(top + 50 - 80).Within(0.01f);
        await Assert.That(shape.Shape.RotationDegrees).IsEqualTo(90);
    }

    // A member past the group's edge is drawn whole
    [Test]
    public async Task AMemberPastTheEdge_IsNotCut()
    {
        var page = Page(Group(Shape(null, 300, 40, cream, x: -20, y: 80) + PictureOf(250, 120), 200, 100));
        var shapes = Shapes(page);

        await Assert.That((shapes[0].X, shapes[0].Width, shapes[0].Height)).IsEqualTo((left - 20, 300f, 40f));
        await Assert.That((shapes[1].Width, shapes[1].Height)).IsEqualTo((250f, 120f));
        await Assert.That(page.Items.OfType<PlacedClipGroup>()).IsEmpty();
    }

    // A drawing on its side is aligned by the box it is seen in, and in mode 12 by the one it was made with
    [Test]
    [Arguments(12, 612 - 100)]
    [Arguments(14, 612 - 20 - 50)]
    [Arguments(15, 612 - 20 - 50)]
    public async Task AnAlignedDrawingOnItsSide_IsAlignedAsItIsSeen(int mode, float expected)
    {
        const string offset = """<wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH>""";
        const string turn = """rot="5400000" """;
        foreach (var drawing in new[]
                 {
                     Shape(null, 100, 40, cream, turn: turn),
                     PictureOf(100, 40).Replace("<a:xfrm>", $"<a:xfrm {turn}>")
                 })
        {
            var run = Float(drawing, 100, 40).Replace(offset, """<wp:positionH relativeFrom="page"><wp:align>right</wp:align></wp:positionH>""");
            var placed = Shapes(Layout(Paragraph(Run("ANCHOR") + run), mode: mode)[0]).Single();

            await Assert.That(placed.X).IsEqualTo(expected).Within(0.01f);
        }
    }
}
