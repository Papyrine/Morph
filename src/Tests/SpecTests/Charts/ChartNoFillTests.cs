using static ChartXml;
using TUnit.Assertions.Enums;

/// <summary>
/// A series or a point with <c>a:noFill</c> paints nothing but still holds its place: PowerPoint 16 leaves
/// the base of a waterfall chart clear with the steps standing on it, draws the outline and the labels it
/// has, and keeps its name in the legend with no key beside it. A series that names no fill takes the
/// theme's accent instead, which is what these were painted in.
/// </summary>
public class ChartNoFillTests
{
    const string outline = "<a:noFill/><a:ln w=\"12700\"><a:solidFill><a:srgbClr val=\"123456\"/></a:solidFill></a:ln>";

    static readonly string[] accents = ["4472C4", "ED7D31", "A5A5A5", "FFC000", "5B9BD5", "70AD47"];

    static string PointFill(int index, string fill) => $"<c:dPt><c:idx val=\"{index}\"/>{Properties(fill)}</c:dPt>";

    static async Task PaintsOnly(ChartDrawing drawing, params string[] colors)
    {
        var painted = drawing.Shapes.Select(_ => _.Shape.FillColorHex).OfType<string>().Distinct().Order().ToList();
        await Assert.That(painted).IsEquivalentTo(colors.Order());
    }

    [Test]
    [Arguments("col")]
    [Arguments("bar")]
    public async Task AWaterfallsBase_IsClear(string direction)
    {
        var drawing = Draw(Space(Bars(Series(0, "0 2 3", properties: NoFill) + Series(1, "2 1 1"), "stacked", direction)));

        await PaintsOnly(drawing, Colors[1]);

        // The second step, from 2 to 3, stands clear of the axis by the base it does not show
        var step = drawing.Filled(Colors[1])[1];
        if (direction == "col")
        {
            await Assert.That(step.Y).IsEqualTo(150f).Within(0.01f);
            await Assert.That(step.Height).IsEqualTo(100f).Within(0.01f);
        }
        else
        {
            await Assert.That(step.X).IsEqualTo(250f).Within(0.01f);
            await Assert.That(step.Width).IsEqualTo(100f).Within(0.01f);
        }
    }

    [Test]
    public async Task AnOutline_IsStillDrawn()
    {
        var drawing = Draw(Space(Bars(Series(0, "2", properties: outline))));
        var bar = drawing.Shapes.Single();

        await Assert.That(bar.Shape.FillColorHex).IsNull();
        await Assert.That(bar.Shape.LineColorHex).IsEqualTo("123456");
        await Assert.That(bar.Height).IsEqualTo(200f).Within(0.01f);
    }

    [Test]
    public async Task ALabel_IsStillDrawn()
    {
        const string labels = "<c:dLbls><c:showVal val=\"1\"/><c:showCatName val=\"0\"/><c:showSerName val=\"0\"/><c:showPercent val=\"0\"/></c:dLbls>";
        var drawing = Draw(Space(Bars(Series(0, "2 3", labels, NoFill))));

        await Assert.That(drawing.Shapes.Count).IsEqualTo(0);
        await Assert.That(drawing.Texts).IsEquivalentTo(["2", "3"]);
    }

    [Test]
    public async Task APoint_IsClearInAFilledSeries()
    {
        var drawing = Draw(Space(Bars(Series(0, "1 2 3", PointFill(1, NoFill)))));

        await Assert.That(drawing.Filled(Colors[0]).Select(_ => _.Height)).IsEquivalentTo([100f, 300f]);
        await PaintsOnly(drawing, Colors[0]);
    }

    [Test]
    public async Task APoint_IsFilledInAClearSeries()
    {
        var drawing = Draw(Space(Bars(Series(0, "1 2 3", PointFill(1, Solid("ABCDEF")), NoFill))));

        await Assert.That(drawing.Shapes.Single().Shape.FillColorHex).IsEqualTo("ABCDEF");
    }

    [Test]
    [Arguments("pieChart")]
    [Arguments("doughnutChart")]
    [Arguments("pie3DChart")]
    [Arguments("ofPieChart")]
    public async Task ASlice_IsClear(string kind)
    {
        var chart = Space(Pie(Series(0, "1 2 3 4", PointFill(1, NoFill), ""), kind, "<c:splitType val=\"pos\"/><c:splitPos val=\"1\"/>"), "");
        var drawing = Draw(chart);

        // The second point's accent, and its rim's in 3-D, which is a darker shade of it
        await Assert.That(drawing.Filled(accents[1]).Count).IsEqualTo(0);
        await Assert.That(drawing.Filled("8E4B1D").Count).IsEqualTo(0);
        await Assert.That(drawing.Filled(accents[0]).Count).IsGreaterThan(0);
        await Assert.That(drawing.Filled(accents[2]).Count).IsGreaterThan(0);
    }

    [Test]
    public async Task AnArea_IsClearUnderTheNext()
    {
        var drawing = Draw(Space(Areas(Series(0, "1 2 1", properties: NoFill) + Series(1, "1 1 1"), "stacked")));

        await PaintsOnly(drawing, Colors[1]);
        await Assert.That(drawing.Shapes.Single().Y).IsEqualTo(150f).Within(0.01f);
    }

    [Test]
    [Arguments("<c:radarChart><c:radarStyle val=\"filled\"/><c:varyColors val=\"0\"/>SERIES<c:axId val=\"1\"/><c:axId val=\"2\"/></c:radarChart>")]
    [Arguments("<c:bar3DChart><c:barDir val=\"col\"/><c:grouping val=\"clustered\"/><c:varyColors val=\"0\"/>SERIES<c:axId val=\"1\"/><c:axId val=\"2\"/></c:bar3DChart>")]
    [Arguments("<c:area3DChart><c:grouping val=\"standard\"/><c:varyColors val=\"0\"/>SERIES<c:axId val=\"1\"/><c:axId val=\"2\"/></c:area3DChart>")]
    public async Task ASeries_IsClearInEveryKindThatFills(string plot)
    {
        var categories = Categories(["a", "b", "c"]);
        var clear = Draw(Space(plot.Replace("SERIES", Series(0, "1 2 3", properties: NoFill, categories: categories))));
        var filled = Draw(Space(plot.Replace("SERIES", Series(0, "1 2 3", categories: categories))));

        await Assert.That(clear.Shapes.Count).IsEqualTo(0);
        await Assert.That(filled.Shapes.Count).IsGreaterThan(0);
    }

    [Test]
    public async Task ABubble_IsClear()
    {
        const string points = "<c:xVal><c:numRef><c:numCache><c:ptCount val=\"1\"/><c:pt idx=\"0\"><c:v>1</c:v></c:pt></c:numCache></c:numRef></c:xVal><c:yVal><c:numRef><c:numCache><c:ptCount val=\"1\"/><c:pt idx=\"0\"><c:v>1</c:v></c:pt></c:numCache></c:numRef></c:yVal><c:bubbleSize><c:numRef><c:numCache><c:ptCount val=\"1\"/><c:pt idx=\"0\"><c:v>1</c:v></c:pt></c:numCache></c:numRef></c:bubbleSize>";
        var drawing = Draw(Space(
            $"<c:bubbleChart><c:varyColors val=\"0\"/><c:ser><c:idx val=\"0\"/>{Properties(outline)}{points}</c:ser><c:axId val=\"1\"/><c:axId val=\"2\"/></c:bubbleChart>",
            ValueAxis(id: "1", position: "b") + ValueAxis()));

        await Assert.That(drawing.Shapes.Single().Shape.FillColorHex).IsNull();
        await Assert.That(drawing.Shapes.Single().Shape.LineColorHex).IsEqualTo("123456");
    }

    // The slices the HTML exporter draws an inline doughnut with, on business-plans/12's: its second point
    // told to paint nothing
    [Test]
    public async Task AWordChartsSlice_IsClear()
    {
        var slices = ChartPackage.Slices(_ => Regex.Replace(_, "(<c:idx val=\"1\"/><c:bubble3D val=\"0\"/><c:spPr>)<a:solidFill>.*?</a:solidFill>", "$1<a:noFill/>"));

        await Assert.That(slices.Select(_ => _.FillColorHex == null)).IsEquivalentTo([false, true, false, false], CollectionOrdering.Matching);
    }

    [Test]
    public async Task TheLegend_KeepsTheNameWithoutAKey()
    {
        const string legend = "<c:legend><c:legendPos val=\"b\"/></c:legend>";
        ChartDrawing Legend(string? first) =>
            Draw(Space(Bars(Series(0, "0 0 0", properties: first) + Series(1, "0 0 0"), "stacked"), chart: legend));

        var clear = Legend(NoFill);
        var filled = Legend(null);

        await Assert.That(clear.Texts).IsEquivalentTo(["S0", "S1"]);
        await Assert.That(clear.Label("S0").X).IsEqualTo(filled.Label("S0").X);
        await Assert.That(clear.Label("S1").X).IsEqualTo(filled.Label("S1").X);
        var keys = clear.Shapes.Where(_ => _.Width > 0 && _.Height > 0).ToList();
        await Assert.That(keys.Count).IsEqualTo(1);
        await Assert.That(keys[0].Shape.FillColorHex).IsEqualTo(Colors[1]);

        var outlined = Legend(outline).Shapes.Where(_ => _.Width > 0 && _.Height > 0 && _.Shape.LineColorHex == "123456").ToList();
        await Assert.That(outlined.Count).IsEqualTo(1);
        await Assert.That(outlined[0].Shape.FillColorHex).IsNull();
    }
}
