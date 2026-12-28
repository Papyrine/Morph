using static TextBoxProbe;

/// <summary>
/// A box that fits its text (<c>a:spAutoFit</c>) is as deep as its text, whatever size the file states, and
/// text goes round that. It was drawn at the size stated. The rules are read from Word 16's XPS (2026-12-24),
/// for two lines in boxes 200pt wide stated 14pt and 100pt high; <see cref="TextBoxSize"/> has the numbers. A box
/// turned a quarter round was asked for in compatibility modes 12, 14 and 15 (2026-12-28).
/// </summary>
public class FittedTextBoxTests
{
    const float lineHeight = 13.8f;
    const float left = 72;
    const float top = 72 + 36;

    // Two lines within insets of 3.6pt.
    const float fitted = 2 * lineHeight + 7.2f;

    static readonly string cream = Solid("FFFFCC");
    static readonly string two = Text("Hx one") + Text("Hx two");

    [Test]
    [Arguments(14)]
    [Arguments(100)]
    public async Task It_is_as_deep_as_its_text(double height)
    {
        // the text's own spacing with it, before its first line and after its last
        const string spaced = """<w:p><w:pPr><w:spacing w:before="200" w:after="400" w:line="240" w:lineRule="auto"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/></w:rPr><w:t>Hx</w:t></w:r></w:p>""";

        await Assert.That(Placed(two).Height).IsEqualTo(fitted).Within(0.1f);
        await Assert.That(Placed(Text("Hx")).Height).IsEqualTo(lineHeight + 7.2f).Within(0.1f);
        await Assert.That(Placed(Paragraph("")).Height).IsBetween(11.5f + 7.2f - 0.5f, lineHeight + 7.2f);
        await Assert.That(Placed(spaced).Height).IsEqualTo(10 + lineHeight + 20 + 7.2f).Within(0.1f);
        await Assert.That(Placed(two, Line(12)).Height).IsEqualTo(fitted + 12).Within(0.1f);
        await Assert.That(Placed(two, insets: """tIns="254000" bIns="127000" """).Height).IsEqualTo(2 * lineHeight + 30).Within(0.1f);

        PlacedItem Placed(string content, string line = "", string insets = "") =>
            Shapes(Page(Box(content, 200, height, cream + line, body: Fit(insets)))).Single();
    }

    [Test]
    [Arguments("t")]
    [Arguments("ctr")]
    [Arguments("b")]
    public async Task It_keeps_its_top_however_its_text_is_anchored(string anchor)
    {
        foreach (var height in new[] {14, 100})
        {
            var page = Page(Box(two, 200, height, cream, body: Fit($"""anchor="{anchor}" """)));

            await Assert.That(Shapes(page).Single().Y).IsEqualTo(top).Within(0.1f);
            await Assert.That(Lines(page).Last(_ => _.Text == "Hx one").Baseline).IsEqualTo(top + 3.6f + 11.16f).Within(0.4f);
        }
    }

    [Test]
    // The page is 792pt high and its margins 72pt.
    [Arguments("page", "top", 0)]
    [Arguments("page", "bottom", 792 - fitted)]
    [Arguments("page", "center", (792 - fitted) / 2)]
    [Arguments("margin", "top", 72)]
    [Arguments("margin", "bottom", 720 - fitted)]
    [Arguments("margin", "center", (792 - fitted) / 2)]
    public async Task Aligned_it_is_aligned_at_its_own_height(string relative, string align, float expected)
    {
        foreach (var height in new[] {14, 100})
        {
            var box = Box(two, 200, height, cream, body: Fit()).Replace(down, $"""<wp:positionV relativeFrom="{relative}"><wp:align>{align}</wp:align></wp:positionV>""");

            await Assert.That(Shapes(Page(box)).Single().Y).IsEqualTo(expected).Within(0.1f);
        }
    }

    [Test]
    public async Task A_box_that_does_not_wrap_is_aligned_at_its_own_width()
    {
        // Its text is 35.4pt wide.
        foreach (var (align, part) in new[] {("left", 0f), ("center", 0.5f), ("right", 1f)})
        {
            var box = Box(two, 200, 60, cream, body: """<wps:bodyPr wrap="none"/>""").Replace(across, $"""<wp:positionH relativeFrom="margin"><wp:align>{align}</wp:align></wp:positionH>""");
            var placed = Shapes(Page(box)).Single();

            await Assert.That(placed.Width).IsBetween(45, 55);
            await Assert.That(placed.X).IsEqualTo(72 + (468 - placed.Width) * part).Within(0.1f);
        }
    }

    [Test]
    public async Task One_a_quarter_round_goes_by_the_box_that_is_seen()
    {
        const int mode = 15;
        foreach (var turn in new[] {90, 270})
        {
            // From where it was at its stated size its top left corner as it is seen stays: 100pt high at the
            // column's left, its middle is 100pt in and 50pt down, and it is seen from there 50pt left and 100pt up.
            var offset = Placed(Fitted(turn));
            await Assert.That(offset.Left).IsEqualTo(left + 50).Within(0.1f);
            await Assert.That(offset.Top).IsEqualTo(top - 50).Within(0.1f);
            await Assert.That(offset.Right - offset.Left).IsEqualTo(fitted).Within(0.1f);

            // Aligned, it is the box seen that is, fitted or not.
            var foot = Placed(Fitted(turn).Replace(down, bottomOfMargin));
            await Assert.That(foot.Bottom).IsEqualTo(720).Within(0.1f);
            await Assert.That(foot.Top).IsEqualTo(520).Within(0.1f);
            var box = Box(two, 200, 100, cream, turn: $"rot=\"{turn * 60000}\"").Replace(down, bottomOfMargin);
            var stated = Placed(box);
            await Assert.That(stated.Bottom).IsEqualTo(720).Within(0.1f);
            await Assert.That(stated.Top).IsEqualTo(520).Within(0.1f);

            // Mode 12 goes by the box unturned: 100pt high on the margin's foot, and seen 50pt past it
            var older = Placed(box, 12);
            await Assert.That(older.Bottom).IsEqualTo(770).Within(0.1f);
            await Assert.That(older.Top).IsEqualTo(570).Within(0.1f);
        }

        // Turned less, it keeps the corner it has unturned.
        var tilted = Shapes(Page(Fitted(30))).Single();
        await Assert.That(tilted.X).IsEqualTo(left);
        await Assert.That(tilted.Y).IsEqualTo(top);

        static string Fitted(int turn) =>
            Box(two, 200, 100, cream, body: Fit(), turn: $"rot=\"{turn * 60000}\"");

        // The box as it is seen, a quarter round about its middle.
        static (float Left, float Top, float Right, float Bottom) Placed(string box, int mode = mode)
        {
            var placed = Shapes(Page(box, mode)).Single();
            var middle = (X: placed.X + placed.Width / 2, Y: placed.Y + placed.Height / 2);
            return (middle.X - placed.Height / 2, middle.Y - placed.Width / 2, middle.X + placed.Height / 2, middle.Y + placed.Width / 2);
        }
    }

    [Test]
    [Arguments("vert")]
    [Arguments("vert270")]
    [Arguments("mongolianVert")]
    public async Task With_its_text_turned_its_width_follows_its_lines(string direction)
    {
        var fit = Shapes(Page(Box(two, 200, 90, cream, body: Fit($"""vert="{direction}" """)))).Single();
        await Assert.That(fit.X).IsEqualTo(left);
        await Assert.That(fit.Width).IsEqualTo(2 * lineHeight + 14.4f).Within(0.1f);
        await Assert.That(fit.Height).IsEqualTo(90);

        // and its height its longest line, where they do not wrap
        var unwrapped = Shapes(Page(Box(Text("word one two three four five six seven"), 200, 90, cream, body: $"""<wps:bodyPr vert="{direction}" wrap="none"/>"""))).Single();
        await Assert.That(unwrapped.Width).IsEqualTo(200);
        await Assert.That(unwrapped.Height).IsBetween(200, 220);
    }

    [Test]
    public async Task One_in_a_group_keeps_its_corner_and_moves_nothing()
    {
        var bar = Shape(null, 200, 10, Solid("CC0000"), y: 140);
        var shapes = Shapes(Page(Float(Group(Shape(two, 200, 100, cream, body: Fit("""anchor="b" """)) + bar, 200, 150), 200, 150)));

        await Assert.That(shapes[0].Y).IsEqualTo(top);
        await Assert.That(shapes[0].Height).IsEqualTo(fitted).Within(0.1f);
        await Assert.That(shapes[1].Y).IsEqualTo(top + 140);
    }

    [Test]
    public async Task Its_geometry_is_drawn_at_its_size()
    {
        // The rounded corners of a 100pt box are 16.7pt, and of one of 34.8pt are 5.8pt.
        const string rounded = """<a:prstGeom prst="roundRect"><a:avLst/></a:prstGeom>""";
        var stated = Outline(Box(two, 200, fitted, cream, rounded));
        var fit = Outline(Box(two, 200, 100, cream, rounded, body: Fit()));

        // The room for its text is what it was at the size stated, 16.7pt x 0.29 at each side.
        await Assert.That(fit.Height).IsEqualTo(fitted + 2 * 16.667f * 0.29289f).Within(0.1f);
        await Assert.That(fit.Corner).IsEqualTo(stated.Corner * fit.Height / stated.Height).Within(0.1f);

        static (float Height, double Corner) Outline(string box)
        {
            var placed = (PlacedShape) Shapes(Page(box)).Single();
            return (placed.Height, placed.Shape.Subpaths!.Single().Where(_ => _.Y < 0.001).Min(_ => _.X) * placed.Width);
        }
    }

    [Test]
    public async Task Text_goes_round_the_box_its_text_makes()
    {
        foreach (var (height, look, foot) in new[] {(14, "", fitted), (100, "", fitted), (100, Line(12), fitted + 12)})
        {
            var box = Box(two, 200, height, cream + look, body: Fit(), wrap: Top).Replace(down, """<wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>""");
            var lines = Lines(Layout(Paragraph(box + Run("beside")) + Text("next"))[0]);

            await Assert.That(lines.Single(_ => _.Text == "beside").Baseline).IsEqualTo(72 + foot + 11.16f).Within(0.4f);
        }
    }

    [Test]
    public async Task A_vml_box_that_fits_its_text_does_too()
    {
        foreach (var (stroke, expected) in new[] {(0.75, fitted + 0.75f), (12, fitted + 12)})
        {
            var box = $"""<w:r><w:pict><v:shape xmlns:v="urn:schemas-microsoft-com:vml" style="position:absolute;margin-left:50pt;margin-top:36pt;width:200pt;height:100pt;v-text-anchor:bottom" strokeweight="{stroke.ToString(CultureInfo.InvariantCulture)}pt"><v:textbox style="mso-fit-shape-to-text:t"><w:txbxContent>{two}</w:txbxContent></v:textbox></v:shape></w:pict></w:r>""";
            var placed = Shapes(Page(box)).Single();

            await Assert.That(placed.Y).IsEqualTo(top).Within(0.1f);
            await Assert.That(placed.Height).IsEqualTo(expected).Within(0.1f);

            var foot = Shapes(Page(box.Replace("v-text-anchor:bottom", "mso-position-vertical:bottom;mso-position-vertical-relative:margin"))).Single();
            await Assert.That(foot.Y + foot.Height).IsEqualTo(720).Within(0.1f);
        }
    }

    [Test]
    public async Task Its_html_is_sized_by_the_browser()
    {
        var plain = Html(cream + Line(3), TextBoxProbe.Rectangle, Fit());
        await Assert.That(plain).Contains("width: 200pt; background-color: #ffffcc; border: 3pt solid #0000ff; border-radius: 1.5pt; box-sizing: border-box; padding: 2.1pt 5.7pt;");
        await Assert.That(plain).DoesNotContain("100pt");

        // An outline a style cannot draw is drawn at the size stated, its text no shorter.
        await Assert.That(Html(cream, """<a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom>""", Fit())).Contains("min-height: 100pt");
        await Assert.That(Html(cream, TextBoxProbe.Rectangle, "<wps:bodyPr/>")).Contains("height: 100pt; overflow: hidden");

        static string Html(string look, string geometry, string body) =>
            HtmlExporter.Export(Parse(Paragraph(Run("ANCHOR") + Box(two, 200, 100, look, geometry, body: body))));
    }

    const string across = """<wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH>""";
    const string down = """<wp:positionV relativeFrom="paragraph"><wp:posOffset>457200</wp:posOffset></wp:positionV>""";
    const string bottomOfMargin = """<wp:positionV relativeFrom="margin"><wp:align>bottom</wp:align></wp:positionV>""";

    static string Fit(string attributes = "") =>
        $"<wps:bodyPr {attributes}><a:spAutoFit/></wps:bodyPr>";

    static LaidOutPage Page(string box, int? mode = null) =>
        Layout(Paragraph(Run("ANCHOR") + box), mode: mode)[0];
}
