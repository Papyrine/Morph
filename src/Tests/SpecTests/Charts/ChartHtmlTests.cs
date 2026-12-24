/// <summary>
/// A chart's text in HTML. The chart is an <c>svg</c> whose unit is the point, and a browser draws text
/// sized in <c>pt</c> inside one at 4/3 of that many units: the labels were a third larger than the boxes
/// they are measured into, and ran into each other.
/// </summary>
public class ChartHtmlTests
{
    [Test]
    [Arguments("word/chart_anchored/input.docx")]
    [Arguments("word/chart_column_line/input.docx")]
    public async Task ALabel_IsSizedInTheChartsOwnUnits(string document)
    {
        var html = DocumentConverter.ConvertToHtml(new MemoryStream(ChartPackage.Change(document, _ => _)));
        var labels = Regex.Matches(html, "<foreignObject [^>]* height=\"([\\d.]+)\"[^>]*><div [^>]*font-size: ([\\d.]+)(\\w+)");

        await Assert.That(labels.Count).IsGreaterThan(5);
        foreach (Match label in labels)
        {
            var height = double.Parse(label.Groups[1].Value, CultureInfo.InvariantCulture);
            var size = double.Parse(label.Groups[2].Value, CultureInfo.InvariantCulture);

            await Assert.That(label.Groups[3].Value).IsEqualTo("px");
            await Assert.That(height / size).IsBetween(1.1, 1.4);
        }
    }

    // business-plans/12's SWOT ring: four quarters round a hole half its width, each the colour and the white
    // outline its c:dPt gives it, and the title in the middle
    [Test]
    public async Task AnInlineDoughnut_IsDrawnWithItsTitle()
    {
        var html = DocumentConverter.ConvertToHtml(new MemoryStream(ChartPackage.Change("word/business-plans/12/input.docx", _ => _)));
        var title = html.IndexOf(">SWOT</div></foreignObject>", StringComparison.Ordinal);
        var chart = html[html.LastIndexOf("<svg style=", title, StringComparison.Ordinal)..title];
        var slices = Regex.Matches(chart, "<(?:path|polygon)[^>]* fill=\"(#\\w+)\"[^>]*>");

        await Assert.That(slices.Select(_ => _.Groups[1].Value).Distinct().Count()).IsEqualTo(4);
        foreach (Match slice in slices)
        {
            await Assert.That(slice.Value).Contains("stroke=\"#ffffff\"");
        }
    }
}
