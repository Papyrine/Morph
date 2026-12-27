/// <summary>
/// A chart on a slide sets its text on the line Word gives it, the face's own, and not on the 1.2 em the
/// slide's own text stands on (<see cref="CanonicalParagraphMeasurer.ChartText"/>). Read off PowerPoint 16's
/// pictures at 4px a point (2026-12-24): of a title of three lines, as the first baseline under the chart's
/// top and the distance between two, and of a legend of four entries, as the distance between two.
/// </summary>
public class SlideChartTextTests
{
    static readonly CompatibilitySettings slide = new()
    {
        UsesSlideLinePitch = true
    };

    [Test]
    [Arguments("Arial", 24, 30, 27.625)]
    [Arguments("Arial", 48, 52.5, 55.25)]
    [Arguments("Calibri", 24, 30.25, 29.375)]
    [Arguments("Calibri", 48, 53.5, 58.625)]
    [Arguments("Batang", 24, 31.75, 31.125)]
    [Arguments("Batang", 48, 56, 62.375)]
    [Arguments("Impact", 24, 31.75, 29.25)]
    [Arguments("Impact", 48, 56, 58.5)]
    public async Task ATitle_StandsOnItsFacesOwnLines(string face, double size, double first, double pitch)
    {
        var lines = Lines(face, size).ToList();

        await Assert.That(lines.Count).IsEqualTo(3);
        await Assert.That(lines[0].Baseline).IsEqualTo((float) first).Within(0.5f);
        await Assert.That((lines[2].Baseline - lines[0].Baseline) / 2).IsEqualTo((float) pitch).Within(0.2f);
    }

    // A side legend's entries stand their text's own ascent and descent and 5.8pt apart, where 1.48 lines
    // was right at 12pt alone
    [Test]
    [Arguments("Arial", 12, 19.25)]
    [Arguments("Arial", 18, 25.917)]
    [Arguments("Arial", 36, 45.833)]
    [Arguments("Calibri", 12, 20.5)]
    [Arguments("Calibri", 18, 27.75)]
    [Arguments("Calibri", 36, 49.5)]
    [Arguments("Batang", 12, 17.917)]
    [Arguments("Batang", 18, 23.75)]
    [Arguments("Batang", 36, 41.583)]
    public async Task ALegendsEntries_StandAConstantApart(string face, double size, double pitch)
    {
        var lines = Lines(face, size, legend: true).ToList();

        await Assert.That(lines.Count).IsEqualTo(4);
        await Assert.That((lines[3].Baseline - lines[0].Baseline) / 3).IsEqualTo((float) pitch).Within(0.3f);
    }

    static IEnumerable<PlacedLine> Lines(string face, double size, bool legend = false)
    {
        var text = new ChartTextStyle(face, size, "000000", false, false);
        var chart = new FloatingChartElement
        {
            Chart = new()
            {
                Kind = ChartKind.Pie,
                Title = legend ? null : new("HH\nHH\nHH", text),
                Legend = legend ? new(ChartLegendPosition.Right, null, text) : null,
                Categories = ["One", "Two", "Three", "Four"],
                Series =
                [
                    new()
                    {
                        Values = [4, 3, 2, 1],
                        Fill = new("4472C4")
                    }
                ],
                ListsPoints = true,
                Text = text
            },
            WidthPoints = 840,
            HeightPoints = 460,
            HorizontalAnchor = HorizontalAnchor.Page,
            VerticalAnchor = VerticalAnchor.Page
        };
        var laidOut = new Fragmenter(new(LayoutTestFonts.Resolve, compatibility: slide), slide)
            .Layout([chart], new()
            {
                WidthPoints = 960,
                HeightPoints = 540
            });
        return laidOut.Pages[0].Items.OfType<PlacedLine>().Where(_ => _.Runs.Count > 0);
    }
}
