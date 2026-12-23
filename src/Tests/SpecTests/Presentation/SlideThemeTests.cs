/// <summary>
/// A deck merged from several templates holds a master for each, and each master its own theme. A
/// slide takes its colours and fonts from the theme of the master it stands on (checked against
/// PowerPoint 16's export of a two-master deck, 2026-12-24).
/// </summary>
public class SlideThemeTests
{
    [Test]
    public async Task Each_slide_takes_its_own_masters_theme()
    {
        var shape = TestDeck.Shape("""<a:solidFill><a:schemeClr val="accent1"/></a:solidFill>""", "Text");
        var slides = TestDeck.Parse(
            new TestSlide(shape),
            new TestSlide(shape)
            {
                Accent1 = "C00000",
                BodyFont = "Courier New"
            });

        var first = (FloatingTextBoxElement) slides[0].Single();
        var second = (FloatingTextBoxElement) slides[1].Single();

        await Assert.That(first.BackgroundColorHex).IsEqualTo("4472C4");
        await Assert.That(first.Content.FirstParagraph().Runs[0].Properties.FontFamily).IsEqualTo("Calibri");
        await Assert.That(second.BackgroundColorHex).IsEqualTo("C00000");
        await Assert.That(second.Content.FirstParagraph().Runs[0].Properties.FontFamily).IsEqualTo("Courier New");
    }
}
