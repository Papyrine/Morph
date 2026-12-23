/// <summary>
/// Character and paragraph formatting of a slide's text, measured off PowerPoint 16's export of text at
/// 20 to 72pt (2026-12-24).
/// </summary>
public class SlideTextFormatTests
{
    static FloatingTextBoxElement Box(string paragraphs, string body = "<a:bodyPr/>") =>
        (FloatingTextBoxElement) TestDeck.Parse(new TestSlide(
            TestDeck.Shape("", textBody: body).Replace("<a:p></a:p>", paragraphs))
        {
            Link = "https://example.com/page"
        })[0].Single();

    static string Run(string text, string attributes = "", string children = "") =>
        $"<a:r><a:rPr {attributes}>{children}</a:rPr><a:t>{text}</a:t></a:r>";

    // baseline="30000" raises the run 30% of its size (21.7pt of 72) and draws it at two thirds, its
    // line staying as it was.
    [Test]
    [Arguments(30000, true, 21.6)]
    [Arguments(100000, true, 72)]
    [Arguments(-25000, false, -18)]
    public async Task Baseline_raises_and_shrinks_the_run(int baseline, bool raised, double shift)
    {
        var box = Box($"<a:p>{Run("H", """sz="7200" """)}{Run("2", $"""sz="7200" baseline="{baseline}" """)}</a:p>");
        var runs = box.Content.FirstParagraph().Runs;

        await Assert.That(runs[0].Properties.VerticalAlignment).IsEqualTo(VerticalRunAlignment.Baseline);
        await Assert.That(runs[1].Properties.VerticalAlignment).IsEqualTo(raised ? VerticalRunAlignment.Superscript : VerticalRunAlignment.Subscript);
        await Assert.That(VerticalRunPosition.RenderSizePoints(runs[1].Properties)).IsEqualTo(48).Within(0.001);
        await Assert.That(VerticalRunPosition.BaselineShiftPoints(runs[1].Properties, 10)).IsEqualTo((float) shift).Within(0.001f);
    }

    [Test]
    public async Task Highlight_stands_behind_the_run()
    {
        var box = Box($"""<a:p>{Run("Marked", children: """<a:highlight><a:srgbClr val="FFFF00"/></a:highlight>""")}</a:p>""");

        await Assert.That(box.Content.FirstParagraph().Runs[0].Properties.BackgroundColorHex).IsEqualTo("FFFF00");
    }

    // A linked run takes the theme's link colour over its own, and a line under it whatever its own u
    // says; hlinkClr val="tx" keeps its own colour. An action with no address looks the same.
    [Test]
    [Arguments("""<a:hlinkClick r:id="rIdLink"/>""", "0563C1", "https://example.com/page")]
    [Arguments("""<a:hlinkClick r:id="" action="ppaction://hlinkshowjump?jump=nextslide"/>""", "0563C1", null)]
    [Arguments("""<a:hlinkMouseOver r:id="rIdLink"/>""", "0563C1", null)]
    [Arguments("""<a:hlinkClick r:id="rIdLink"><a:extLst><a:ext uri="{A12FA001-AC4F-418D-AE19-62706E023703}"><ahyp:hlinkClr xmlns:ahyp="http://schemas.microsoft.com/office/drawing/2018/hyperlinkcolor" val="tx"/></a:ext></a:extLst></a:hlinkClick>""", "FF0000", "https://example.com/page")]
    public async Task Links_take_the_themes_colour_and_an_underline(string link, string color, string? url)
    {
        var box = Box($"""<a:p>{Run("Link", """u="none" """, """<a:solidFill><a:srgbClr val="FF0000"/></a:solidFill>""" + link)}</a:p>""");
        var run = box.Content.FirstParagraph().Runs[0];

        await Assert.That(run.Properties.ColorHex).IsEqualTo(color);
        await Assert.That(run.Properties.Underline).IsTrue();
        await Assert.That(run.HyperlinkUrl).IsEqualTo(url);
    }

    // Percentage spacing is of a single line, 1.2 em, of the largest text on the paragraph's first line
    // (before) or last (after), and is not itself scaled by the paragraph's line spacing.
    [Test]
    [Arguments("""<a:lnSpc><a:spcPct val="200000"/></a:lnSpc><a:spcBef><a:spcPct val="100000"/></a:spcBef>""", 24, 0)]
    [Arguments("""<a:spcBef><a:spcPct val="50000"/></a:spcBef>""", 12, 0)]
    [Arguments("""<a:spcAft><a:spcPct val="100000"/></a:spcAft>""", 0, 48)]
    public async Task Percentage_spacing_follows_the_text_size(string spacing, double before, double after)
    {
        const string size20 = """sz="2000" """;
        const string size40 = """sz="4000" """;
        var box = Box($"<a:p>{Run("One", size20)}</a:p><a:p><a:pPr>{spacing}</a:pPr>{Run("Two", size20)}<a:br/>{Run("a", size20)}{Run("b", size40)}</a:p><a:p>{Run("Three", size20)}</a:p>");
        var properties = box.Content.Paragraphs().ElementAt(1).Properties;

        await Assert.That(properties.SpacingBeforePoints).IsEqualTo(before).Within(0.001);
        await Assert.That(properties.SpacingAfterPoints).IsEqualTo(after).Within(0.001);
    }

    // Text at the foot of its box stands there whatever space its last paragraph asks for after it.
    [Test]
    [Arguments("""<a:spcPct val="100000"/>""")]
    [Arguments("""<a:spcPts val="2400"/>""")]
    public async Task The_last_paragraph_keeps_no_space_after_it(string spacing)
    {
        var box = Box($"<a:p><a:pPr><a:spcAft>{spacing}</a:spcAft></a:pPr>{Run("One")}</a:p>");

        await Assert.That(box.Content.Paragraphs().Single().Properties.SpacingAfterPoints).IsEqualTo(0);
    }

    // The autofit's font scale shrinks it with the text, and its line reduction does not.
    [Test]
    public async Task Percentage_spacing_shrinks_with_the_autofit()
    {
        var box = Box(
            $"""<a:p>{Run("One", """sz="4000" """)}</a:p><a:p><a:pPr><a:spcBef><a:spcPct val="100000"/></a:spcBef></a:pPr>{Run("Two", """sz="4000" """)}</a:p>""",
            """<a:bodyPr><a:normAutofit fontScale="50000" lnSpcReduction="20000"/></a:bodyPr>""");

        await Assert.That(box.Content.Paragraphs().Last().Properties.SpacingBeforePoints).IsEqualTo(24).Within(0.001);
    }
}
