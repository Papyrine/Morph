using static TextBoxProbe;

/// <summary>
/// A text box's text turns with the box, and runs up or down one that says so (<c>wps:bodyPr/@vert</c>). A box
/// alone was drawn as if it were neither. The numbers are read from Word 16's XPS (2026-12-24), where Arial of
/// 12pt has its baseline 11.16pt from its line's top, over lines of 13.8pt.
/// </summary>
public class TurnedTextBoxTests
{
    const float lineHeight = 13.8f;
    const float ascent = 11.16f;
    const float left = 72;
    const float top = 72 + 36;
    const float right = left + 200;
    const float bottom = top + 90;

    static readonly string cream = Solid("FFFFCC");
    static readonly string two = Text("Hx one") + Text("Hx two");

    [Test]
    // down the box from its top inset, the first line at the right, where the anchor counts from
    [Arguments("vert", "t", right - 10 - ascent, top + 20, 90, -1)]
    [Arguments("eaVert", "t", right - 10 - ascent, top + 20, 90, -1)]
    [Arguments("vert", "ctr", left + 30 + 80 + lineHeight - ascent, top + 20, 90, -1)]
    [Arguments("vert", "b", left + 30 + 2 * lineHeight - ascent, top + 20, 90, -1)]
    // up it from its bottom inset, the first line at the left
    [Arguments("vert270", "t", left + 30 + ascent, bottom - 5, -90, 1)]
    [Arguments("vert270", "ctr", left + 30 + 80 - lineHeight + ascent, bottom - 5, -90, 1)]
    [Arguments("vert270", "b", right - 10 - 2 * lineHeight + ascent, bottom - 5, -90, 1)]
    // down it, the first line at the left
    [Arguments("mongolianVert", "t", left + 30 + lineHeight - ascent, top + 20, 90, 1)]
    [Arguments("wordArtVert", "t", left + 30 + lineHeight - ascent, top + 20, 90, 1)]
    [Arguments("wordArtVertRtl", "b", right - 10 - lineHeight - ascent, top + 20, 90, 1)]
    // across it
    [Arguments("horz", "t", left + 30, top + 20 + ascent, 0, 0)]
    public async Task Its_text_runs_as_its_body_says(string direction, string anchor, float x, float y, float turn, int next)
    {
        var body = $"""<wps:bodyPr vert="{direction}" anchor="{anchor}" lIns="381000" tIns="254000" rIns="127000" bIns="63500"/>""";
        foreach (var lines in new[]
                 {
                     Drawing(Box(two, 200, 90, cream, body: body)),
                     Drawing(Box(two, 200, 90, cream, body: body, behind: true)),
                     Drawing(Float(Group(Shape(two, 200, 90, cream, body: body), 200, 90), 200, 90))
                 })
        {
            await Assert.That(lines.Select(_ => _.Text)).IsEquivalentTo(["Hx one", "Hx two"]);
            await Assert.That(lines[0].Turn).IsEqualTo(turn);
            await Assert.That(lines[0].X).IsEqualTo(x).Within(0.4f);
            await Assert.That(lines[0].Y).IsEqualTo(y).Within(0.4f);
            await Assert.That(lines[1].X - lines[0].X).IsEqualTo(next * lineHeight).Within(0.1f);
        }
    }

    [Test]
    [Arguments("vert")]
    [Arguments("vert270")]
    [Arguments("mongolianVert")]
    public async Task Lines_up_or_down_a_box_are_as_long_as_it_is_tall(string direction)
    {
        var words = Text("word one two three four five six seven");

        await Assert.That(Lines(300)).IsEqualTo(1);
        await Assert.That(Lines(90)).IsGreaterThan(1);

        int Lines(double height) =>
            Drawing(Box(words, 100, height, cream, body: $"""<wps:bodyPr vert="{direction}"/>""")).Count;
    }

    [Test]
    // Word's box of 200 by 100pt at (172, 183.5) had its first line's pen at (365.35, 270.6) half round, at
    // (309, 140.6) a quarter round and at (235.33, 326.35) three quarters round.
    [Arguments("rot=\"10800000\"", right - 7.2f, top + 90 - 3.6f - ascent, -180)]
    [Arguments("rot=\"5400000\"", left + 100 + 45 - 3.6f - ascent, top + 45 - 100 + 7.2f, 90)]
    [Arguments("rot=\"16200000\"", left + 100 - 45 + 3.6f + ascent, top + 45 + 100 - 7.2f, -90)]
    // upside down turns the text half round; mirrored leaves it alone
    [Arguments("flipV=\"1\"", right - 7.2f, top + 90 - 3.6f - ascent, -180)]
    [Arguments("flipH=\"1\"", left + 7.2f, top + 3.6f + ascent, 0)]
    public async Task It_turns_with_its_box(string turn, float x, float y, float degrees)
    {
        var line = Drawing(Box(two, 200, 90, cream, turn: turn))[0];

        await Assert.That(line.Turn).IsEqualTo(degrees);
        await Assert.That(line.X).IsEqualTo(x).Within(0.4f);
        await Assert.That(line.Y).IsEqualTo(y).Within(0.4f);
    }

    [Test]
    public async Task A_turned_box_turns_the_text_that_runs_down_it()
    {
        // The box a quarter round and its text a quarter within it: Word drew the first line from the right
        // edge of the turned box, upside down.
        var line = Drawing(Box(two, 200, 90, cream, body: """<wps:bodyPr vert="vert"/>""", turn: "rot=\"5400000\""))[0];

        await Assert.That(line.Turn).IsEqualTo(-180);
        await Assert.That(line.X).IsEqualTo(left + 100 + 45 - 3.6f).Within(0.4f);
        await Assert.That(line.Y).IsEqualTo(top + 45 + 100 - 7.2f - ascent).Within(0.4f);
    }

    [Test]
    // Word left a hole of the box's own height at 30 degrees, and at 90 and 270 of its width, about the same
    // middle: here, for 100 by 60pt from 36pt below the line's top, down to 96pt and to 116pt. In a document of
    // mode 12, or one that names none, the hole was of its height at 90 and 270 too (2026-12-25).
    [Arguments(0, 15, 96)]
    [Arguments(30, 15, 96)]
    [Arguments(90, 15, 116)]
    [Arguments(270, 15, 116)]
    [Arguments(90, 14, 116)]
    [Arguments(90, 12, 96)]
    [Arguments(270, null, 96)]
    public async Task Text_goes_round_the_box_that_is_seen(int degrees, int? mode, float foot)
    {
        var box = Box(two, 100, 60, cream, turn: $"rot=\"{degrees * 60000}\"", wrap: Top);
        var lines = Drawing(box, string.Concat(Enumerable.Repeat(Text("next"), 20)), mode);

        var below = lines.Where(_ => _.Text == "next").First(_ => _.Y > 72 + 36);
        await Assert.That(below.Y - ascent).IsEqualTo(72 + foot).Within(0.4f);
    }

    [Test]
    public async Task Its_box_is_drawn_turned_and_mirrored()
    {
        var page = Layout(Paragraph(Run("ANCHOR") + Box(two, 200, 90, cream, turn: "rot=\"1800000\" flipH=\"1\" flipV=\"1\"")))[0];
        var box = (PlacedShape) Shapes(page).Single();

        await Assert.That(box.Shape.RotationDegrees).IsEqualTo(30);
        await Assert.That(box.Shape.FlipHorizontal).IsTrue();
        await Assert.That(box.Shape.FlipVertical).IsTrue();
        await Assert.That(Drawn(page).Last().Turn).IsEqualTo(-150);
    }

    [Test]
    [Arguments("vert", "", "writing-mode: vertical-rl; text-orientation: sideways;")]
    [Arguments("vert270", "", "writing-mode: sideways-lr;")]
    [Arguments("mongolianVert", "", "writing-mode: vertical-lr; text-orientation: sideways;")]
    [Arguments("horz", "rot=\"5400000\"", "transform: rotate(90deg);")]
    [Arguments("horz", "flipV=\"1\"", "transform: rotate(180deg);")]
    public async Task Html_turns_it(string direction, string turn, string expected)
    {
        var box = Box(two, 200, 90, cream, body: $"""<wps:bodyPr vert="{direction}"/>""", turn: turn);

        await Assert.That(Html(Paragraph(Run("ANCHOR") + box))).Contains(expected);
        await Assert.That(Html(Table(Paragraph(Run("ANCHOR") + box)))).Contains(expected);
    }

    static string Html(string body) =>
        HtmlExporter.Export(Parse(body));

    static List<(string Text, float X, float Y, float Turn)> Drawing(string box, string after = "", int? mode = null) =>
        [.. Drawn(Layout(Paragraph(Run("ANCHOR") + box) + after, mode: mode)[0]).Where(_ => _.Text != "ANCHOR")];
}
