using static TextBoxProbe;

/// <summary>
/// The text of a box in a group stands in from the box as one alone does, by its insets, its line and its
/// geometry, and by its anchor. It lay on the box's edge. The numbers are read from Word 16's XPS (2026-12-24),
/// where Arial of 12pt has its baseline 11.16pt under its line's top, over lines of 13.8pt.
/// </summary>
public class GroupTextBoxTests
{
    const float lineHeight = 13.8f;
    const float left = 72;
    const float top = 72 + 36;

    static readonly string cream = Solid("FFFFCC");
    static readonly string two = Text("Hx one") + Text("Hx two");

    [Test]
    [Arguments("", 7.2f, 3.6f)]
    [Arguments("""lIns="254000" tIns="127000" """, 20, 10)]
    public async Task Its_insets_keep_its_text_off_its_edge(string insets, float across, float down)
    {
        // A second shape's corner is the group's; the box stands 30pt in and 20pt down.
        var lines = Grouped(Shape(two, 200, 100, cream, body: $"<wps:bodyPr {insets}/>", x: 30, y: 20));

        await Assert.That(lines[0].X).IsEqualTo(Pen(left + 30 + across)).Within(0.05f);
        await Assert.That(Top(lines[0])).IsEqualTo(top + 20 + down).Within(0.3f);
    }

    [Test]
    [Arguments("t", 3.6f)]
    [Arguments("ctr", (100 - 2 * lineHeight) / 2)]
    [Arguments("b", 100 - 3.6f - 2 * lineHeight)]
    public async Task Its_anchor_says_where_its_text_stands(string anchor, float down)
    {
        foreach (var lines in new[]
                 {
                     Grouped(Shape(two, 200, 100, cream, body: $"""<wps:bodyPr anchor="{anchor}"/>""")),
                     BoxLines(Box(two, 200, 100, cream, body: $"""<wps:bodyPr anchor="{anchor}"/>""")),
                     BoxLines(Box(two, 200, 100, cream, body: $"""<wps:bodyPr anchor="{anchor}"/>""", behind: true))
                 })
        {
            await Assert.That(Top(lines[0])).IsEqualTo(top + down).Within(0.3f);
        }
    }

    [Test]
    // the width the line states counts, drawn or not
    [Arguments("""<a:ln w="152400"><a:solidFill><a:srgbClr val="0000FF"/></a:solidFill></a:ln>""", 0, 6f)]
    [Arguments("""<a:ln w="152400"><a:noFill/></a:ln>""", 0, 6f)]
    [Arguments("""<a:ln w="152400"/>""", 0, 6f)]
    // or else its style's
    [Arguments("<a:ln><a:noFill/></a:ln>", 2, 0.5f)]
    [Arguments("", 3, 0.75f)]
    // and the width a line of none is drawn with does not
    [Arguments("""<a:ln><a:solidFill><a:srgbClr val="0000FF"/></a:solidFill></a:ln>""", 0, 0f)]
    [Arguments("", 0, 0f)]
    public async Task Half_the_line_its_shape_states_moves_the_text(string line, int styled, float expected)
    {
        var style = Style("", line: styled);
        foreach (var lines in new[]
                 {
                     Grouped(Shape(two, 200, 100, cream + line, style: style)),
                     BoxLines(Box(two, 200, 100, cream + line, style: style)),
                     BoxLines(Box(two, 200, 100, cream + line, style: style, behind: true))
                 })
        {
            await Assert.That(lines[0].X).IsEqualTo(Pen(left + 7.2f + expected)).Within(0.05f);
            await Assert.That(Top(lines[0])).IsEqualTo(top + 3.6f + expected).Within(0.3f);
        }
    }

    [Test]
    public async Task A_box_that_does_not_wrap_is_as_wide_as_its_text()
    {
        var page = Layout(Paragraph(Run("ANCHOR") + Float(Group(Shape(two, 200, 40, cream, body: """<wps:bodyPr wrap="none"/>""", x: 30, y: 20), 230, 60), 230, 60)))[0];
        var box = Shapes(page).Single();

        // The group is then the box about its members, and that one's corner is where the group's is put
        await Assert.That(box.X).IsEqualTo(left);
        await Assert.That(box.Width).IsBetween(14.4f + 34, 14.4f + 40);
    }

    [Test]
    public async Task Html_keeps_the_text_off_the_edge_too()
    {
        var html = HtmlExporter.Export(Parse(Paragraph(Run("ANCHOR") + Float(Group(Shape(two, 200, 40, cream, body: """<wps:bodyPr lIns="254000"/>""", y: 20), 200, 60), 200, 60))), new());

        await Assert.That(html).Contains("width: 200pt; height: 40pt; overflow: hidden; clip-path: inset(3.6pt 0pt); box-sizing: border-box; padding: 3.6pt 7.2pt 3.6pt 20pt;");
    }

    static float Top((string Text, float X, float Baseline, string? Color) line) =>
        line.Baseline - 11.16f;

    static List<(string Text, float X, float Baseline, string? Color)> Grouped(string shapes) =>
        BoxLines(Float(Group(shapes, 230, 120), 230, 120));

    static List<(string Text, float X, float Baseline, string? Color)> BoxLines(string box) =>
        [.. Lines(Layout(Paragraph(Run("ANCHOR") + box))[0]).Where(_ => _.Text.StartsWith("Hx"))];
}
