using static TextBoxProbe;

/// <summary>
/// What stands in a line of an exact height has its foot on the text's baseline, four fifths of the way down it,
/// whether or not text stands beside it, and a picture is cut off at the line's top. Read from Word 16's XPS
/// (2026-12-24): 60pt drawings in lines of 20, 50 and 100pt, over a line of 11.5pt from 83.5 down.
/// </summary>
public class ExactLineDrawingTests
{
    const float top = 72 + 13.8f;

    [Test]
    [Arguments(20)]
    [Arguments(50)]
    [Arguments(100)]
    public async Task It_stands_on_the_baseline_of_the_text(int height)
    {
        foreach (var drawing in new[]
                 {
                     InlinePicture(200, 60),
                     Inline(null, 200, 60, Solid("CC0000")),
                     Inline(Text("Hx"), 200, 60, Solid("FFFFCC")),
                     InLine(Group(Shape(null, 200, 60, Solid("CC0000")), 200, 60), 200, 60)
                 })
        {
            foreach (var runs in new[] {drawing, Run("aa ") + drawing + Run(" bb")})
            {
                var lines = Lines(height, runs);

                await Assert.That(lines[1].Height).IsEqualTo(height).Within(0.01f);
                await Assert.That(lines[1].Baseline).IsEqualTo(top + height * 0.8f).Within(0.5f);
                await Assert.That(lines[1].Images[0].Y + 60).IsEqualTo(lines[1].Baseline).Within(0.01f);
                await Assert.That(lines[2].Y).IsEqualTo(top + height).Within(0.5f);
            }
        }
    }

    [Test]
    public async Task A_picture_shows_from_the_lines_top_and_a_shape_whole()
    {
        var picture = Lines(20, InlinePicture(200, 60))[1];
        var clip = (PlacedClipGroup) picture.Images[0].Composed!.Single();
        await Assert.That(clip.Y).IsEqualTo(picture.Y).Within(0.01f);
        await Assert.That(clip.Height).IsEqualTo(16).Within(0.01f);
        await Assert.That(clip.Items.Single()).IsEqualTo(picture.Images[0] with {Composed = null});

        // One the line has room for is as it was, and so is a shape
        await Assert.That(Lines(100, InlinePicture(200, 60))[1].Images[0].Composed).IsNull();
        await Assert.That(Lines(20, Inline(null, 200, 60, Solid("CC0000")))[1].Images[0].Composed).IsNull();
    }

    [Test]
    // 4pt of the line's 20 are under the picture's foot
    [Arguments("rect", 6, 20)]
    [Arguments("ellipse", 6, 20)]
    [Arguments("rect", 3, 19)]
    public async Task The_line_round_a_picture_runs_past_its_sides_and_is_cut_at_the_lines_bottom(string geometry, int width, float height)
    {
        var picture = InlinePicture(200, 60)
            .Replace("\"rect\"", $"\"{geometry}\"")
            .Replace("</pic:spPr>", $"<a:ln w=\"{width * 12700}\">{Solid("0000FF")}</a:ln></pic:spPr>");
        var line = Lines(20, Run("aa ") + picture + Run(" bb"))[1];
        var clip = (PlacedClipGroup) line.Images[0].Composed!.Single();

        await Assert.That(clip.X).IsEqualTo(line.Images[0].X - width).Within(0.01f);
        await Assert.That(clip.Width).IsEqualTo(200 + 2 * width).Within(0.01f);
        await Assert.That(clip.Y).IsEqualTo(line.Y).Within(0.01f);
        await Assert.That(clip.Height).IsEqualTo(height).Within(0.01f);
    }

    [Test]
    public async Task Every_painter_cuts_the_picture()
    {
        // The picture is red, its foot 16pt down a line that begins 13.8pt under the margin
        var document = Parse(Text("BEFORE") + Exact(20, InlinePicture(200, 60)));
        foreach (var (painter, page) in ShapePainters.Draw(document, 72))
        {
            await Assert.That((int) page.GetPixel(200, 95).Blue).IsLessThan(90).Because(painter);
            await Assert.That((int) page.GetPixel(200, 82).Blue).IsGreaterThan(200).Because(painter);
            await Assert.That((int) page.GetPixel(200, 60).Blue).IsGreaterThan(200).Because(painter);
        }
    }

    static List<PlacedLine> Lines(int height, string runs) =>
        [.. Layout(Text("BEFORE") + Exact(height, runs) + Text("AFTER"))[0].Items.OfType<PlacedLine>()];

    static string Exact(int height, string runs) =>
        $"""<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="{height * 20}" w:lineRule="exact"/></w:pPr>{runs}</w:p>""";
}
