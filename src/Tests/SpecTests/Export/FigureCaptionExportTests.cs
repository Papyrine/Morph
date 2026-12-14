/// <summary>
/// A paragraph in Word's Caption style beside what it names: beside a paragraph holding only a
/// picture it makes the two a <c>&lt;figure&gt;</c> with a <c>&lt;figcaption&gt;</c>, and beside a
/// table it is the table's <c>&lt;caption&gt;</c>.
/// </summary>
public class FigureCaptionExportTests
{
    static ParagraphElement Caption(string text) =>
        new()
        {
            Runs = [TextRun(text)],
            Properties = new()
            {
                StyleId = "Caption"
            }
        };

    static ParagraphElement Picture() =>
        Para(new Run
        {
            Text = "",
            Properties = new(),
            InlineImageData = "PNG"u8.ToArray(),
            InlineImageContentType = "image/png",
            InlineImageWidthPoints = 100,
            InlineImageHeightPoints = 50,
            InlineImageDescription = "A chart"
        });

    static TableElement Table() =>
        new()
        {
            Rows =
            [
                new()
                {
                    Cells =
                    [
                        new()
                        {
                            Content = [Para(TextRun("Cell"))]
                        }
                    ]
                }
            ]
        };

    static readonly ParagraphElement prose = Para(TextRun("A paragraph of prose."));

    static string Html(params DocumentElement[] elements) =>
        HtmlExporter.Export(Doc(elements), new() {EmitDocument = false});

    static int Count(string html, string text) =>
        html.Split(text).Length - 1;

    [Test]
    public async Task ACaptionBelowAPicture_MakesAFigure()
    {
        var html = Html(prose, Picture(), Caption("Figure 1: Sales"), prose);

        await Assert.That(Count(html, "<figure")).IsEqualTo(1);
        await Assert.That(html.IndexOf("<img", StringComparison.Ordinal)).IsLessThan(html.IndexOf("<figcaption>", StringComparison.Ordinal));
        await Assert.That(html).Contains("Figure 1: Sales");
        await Assert.That(Count(html, "Figure 1: Sales")).IsEqualTo(1);
        await Assert.That(html.IndexOf("</figure>", StringComparison.Ordinal)).IsLessThan(html.LastIndexOf("A paragraph of prose.", StringComparison.Ordinal));
    }

    [Test]
    public async Task ACaptionAboveAPicture_MakesAFigure()
    {
        var html = Html(prose, Caption("Figure 1: Sales"), Picture(), prose);

        await Assert.That(Count(html, "<figure")).IsEqualTo(1);
        await Assert.That(html.IndexOf("<figcaption>", StringComparison.Ordinal)).IsLessThan(html.IndexOf("<img", StringComparison.Ordinal));
    }

    [Test]
    public async Task ACaptionBetweenTwoPictures_GoesWithTheOneAbove()
    {
        var html = Html(Picture(), Caption("Figure 1"), Picture());

        await Assert.That(Count(html, "<figure")).IsEqualTo(1);
        await Assert.That(Count(html, "<img")).IsEqualTo(2);
        await Assert.That(html.IndexOf("</figure>", StringComparison.Ordinal)).IsLessThan(html.LastIndexOf("<img", StringComparison.Ordinal));
    }

    [Test]
    public async Task ACaptionBesideProse_IsAParagraph()
    {
        var html = Html(prose, Caption("Not a caption of anything"), prose);

        await Assert.That(html).DoesNotContain("<figure");
        await Assert.That(html).DoesNotContain("<caption");
        await Assert.That(html).Contains("Not a caption of anything");
    }

    [Test]
    public async Task APictureWithText_IsNoFigure()
    {
        var withText = Para(
            TextRun("See "),
            new Run
            {
                Text = "",
                Properties = new(),
                InlineImageData = "PNG"u8.ToArray(),
                InlineImageContentType = "image/png",
                InlineImageWidthPoints = 10,
                InlineImageHeightPoints = 10
            });

        await Assert.That(Html(withText, Caption("Figure 1"))).DoesNotContain("<figure");
    }

    [Test]
    public async Task ACaptionAboveATable_IsItsCaption()
    {
        var html = Html(prose, Caption("Table 1: Results"), Table(), prose);

        await Assert.That(html).Contains("<caption style=\"text-align: start\">");
        await Assert.That(html.IndexOf("<table", StringComparison.Ordinal)).IsLessThan(html.IndexOf("<caption", StringComparison.Ordinal));
        await Assert.That(html.IndexOf("</caption>", StringComparison.Ordinal)).IsLessThan(html.IndexOf("<tr", StringComparison.Ordinal));
        await Assert.That(Count(html, "Table 1: Results")).IsEqualTo(1);
    }

    [Test]
    public async Task ACaptionBelowATable_IsItsCaptionAtTheBottom()
    {
        var html = Html(prose, Table(), Caption("Table 1: Results"), prose);

        await Assert.That(html).Contains("caption-side: bottom");
        await Assert.That(Count(html, "Table 1: Results")).IsEqualTo(1);
    }

    [Test]
    public async Task ACaptionBetweenTwoTables_GoesWithTheOneBelow()
    {
        var html = Html(Table(), Caption("Table 2"), Table());

        await Assert.That(Count(html, "<caption")).IsEqualTo(1);
        await Assert.That(html).DoesNotContain("caption-side: bottom");
        await Assert.That(html.IndexOf("<caption", StringComparison.Ordinal)).IsGreaterThan(html.IndexOf("</table>", StringComparison.Ordinal));
    }

    [Test]
    public async Task ANestedTable_DoesNotTakeTheOuterCaption()
    {
        var outer = new TableElement
        {
            Rows =
            [
                new()
                {
                    Cells =
                    [
                        new()
                        {
                            Content = [Table()]
                        }
                    ]
                }
            ]
        };

        var html = Html(Caption("Outer"), outer);

        await Assert.That(Count(html, "<caption")).IsEqualTo(1);
        await Assert.That(html.IndexOf("<caption", StringComparison.Ordinal)).IsLessThan(html.LastIndexOf("<table", StringComparison.Ordinal));
    }
}
