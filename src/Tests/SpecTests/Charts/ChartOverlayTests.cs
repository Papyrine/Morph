/// <summary>
/// The room a chart's title and legend take from its plot: what they would take where they stand by
/// themselves, wherever the file puts them, and none where they overlay it. The plot's sides are PowerPoint
/// 16's (2026-12-24), of a chart 400 by 300pt with a title and a legend of three "HH" at 24pt.
/// </summary>
public class ChartOverlayTests
{
    const string plotColor = "FF00FF";

    static readonly ChartTextStyle text = new("Calibri", 24, "000000", false, false);

    static readonly ChartRect elsewhere = new(0.05, 0.1, 0.2, 0.2);

    static readonly ChartAxis deleted = new()
    {
        Deleted = true,
        Text = text
    };

    static ChartLegend Legend(string position, bool overlay = false, bool dragged = false, bool sized = false) =>
        new(Enum.Parse<ChartLegendPosition>(position), dragged ? elsewhere : null, text)
        {
            Overlay = overlay,
            Sized = sized
        };

    static ChartText Title(bool overlay = false, bool dragged = false) =>
        new("T", text, dragged ? elsewhere : null)
        {
            Overlay = overlay
        };

    static async Task PlotIs(ChartText? title, ChartLegend? legend, double left, double top, double right, double bottom)
    {
        var chart = new ChartModel
        {
            Kind = ChartKind.Bar,
            Categories = ["1"],
            Series =
            [
                .. Enumerable.Repeat(
                    new ChartSeries
                    {
                        Name = "HH",
                        Values = [1],
                        Fill = new("0000FF")
                    },
                    3)
            ],
            Text = text,
            Plot = new(new ChartPaint(plotColor), null),
            CategoryAxis = deleted,
            ValueAxis = deleted,
            Title = title,
            Legend = legend
        };
        var plot = ChartDrawing.Of(chart, 400, 300).Filled(plotColor).Single();

        await Assert.That(plot.X).IsEqualTo((float) left).Within(0.3f);
        await Assert.That(plot.Y).IsEqualTo((float) top).Within(0.3f);
        await Assert.That(plot.X + plot.Width).IsEqualTo((float) right).Within(0.3f);
        await Assert.That(plot.Y + plot.Height).IsEqualTo((float) bottom).Within(0.3f);
    }

    [Test]
    [Arguments(false, false, 49.3)]
    [Arguments(false, true, 49.3)]
    [Arguments(true, false, 11)]
    [Arguments(true, true, 11)]
    public Task ATitle(bool overlay, bool dragged, double top) =>
        PlotIs(Title(overlay, dragged), null, 11, top, 389, 289);

    [Test]
    [Arguments(nameof(ChartLegendPosition.Right), 11, 11, 320.7, 289)]
    [Arguments(nameof(ChartLegendPosition.Left), 79.3, 11, 389, 289)]
    [Arguments(nameof(ChartLegendPosition.Top), 11, 52, 389, 289)]
    [Arguments(nameof(ChartLegendPosition.Bottom), 11, 11, 389, 248)]
    public async Task ALegend(string position, double left, double top, double right, double bottom)
    {
        await PlotIs(null, Legend(position), left, top, right, bottom);
        await PlotIs(null, Legend(position, dragged: true), left, top, right, bottom);
        await PlotIs(null, Legend(position, dragged: true, sized: true), left, top, right, bottom);
        await PlotIs(null, Legend(position, overlay: true), 11, 11, 389, 289);
        await PlotIs(null, Legend(position, overlay: true, dragged: true, sized: true), 11, 11, 389, 289);
    }

    // Each goes by its own setting
    [Test]
    public async Task OneOverlaid_LeavesTheOthersRoom()
    {
        await PlotIs(Title(), Legend(nameof(ChartLegendPosition.Top), overlay: true), 11, 49.3, 389, 289);
        await PlotIs(Title(overlay: true), Legend(nameof(ChartLegendPosition.Top)), 11, 52, 389, 289);
        await PlotIs(Title(), Legend(nameof(ChartLegendPosition.Top)), 11, 90.3, 389, 289);
    }

    // PowerPoint takes one that says nothing for one that overlays
    [Test]
    [Arguments("<c:overlay val=\"0\"/>", false)]
    [Arguments("<c:overlay val=\"1\"/>", true)]
    [Arguments("<c:overlay/>", true)]
    [Arguments("", true)]
    public async Task WhatTheFileSays(string overlay, bool overlaid)
    {
        var title = $"<c:title><c:tx><c:rich><a:bodyPr/><a:p><a:r><a:t>T</a:t></a:r></a:p></c:rich></c:tx>{overlay}</c:title>";
        var space = ChartXml
            .Space(ChartXml.Bars(ChartXml.Series(0, "1 2")), chart: $"<c:legend><c:legendPos val=\"r\"/>{overlay}</c:legend>")
            .Replace("<c:autoTitleDeleted val=\"1\"/>", title);
        var chart = ChartXml.Read(space);

        await Assert.That(chart.Legend!.Overlay).IsEqualTo(overlaid);
        await Assert.That(chart.Title!.Overlay).IsEqualTo(overlaid);
    }
}
