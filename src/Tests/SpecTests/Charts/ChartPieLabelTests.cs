using static ChartXml;

/// <summary>
/// Where the labels of a pie's slices stand. Every expected place is the middle of a label's box as PowerPoint 16's
/// PDF of the same chart outlines it (2026-12-25), Calibri, the slices from the top. The outline is a part of the
/// chart: a label without one is fitted by its text alone.
/// </summary>
public class ChartPieLabelTests
{
    const string outlined = "<c:spPr><a:ln w=\"9525\"><a:solidFill><a:srgbClr val=\"FF00FF\"/></a:solidFill></a:ln></c:spPr>";

    static string Labels(string place, int size, string shows, string own = "") =>
        $"""
         <c:dLbls>
           {own}
           {outlined}
           <c:txPr><a:bodyPr/><a:p><a:pPr><a:defRPr sz="{size * 100}"><a:latin typeface="Calibri"/></a:defRPr></a:pPr></a:p></c:txPr>
           {(place == "" ? "" : $"<c:dLblPos val=\"{place}\"/>")}
           <c:showLegendKey val="0"/><c:showVal val="{(shows == "value" ? 1 : 0)}"/><c:showCatName val="{(shows == "value" ? 0 : 1)}"/><c:showSerName val="0"/><c:showPercent val="{(shows == "both" ? 1 : 0)}"/><c:showBubbleSize val="0"/>
         </c:dLbls>
         """;

    static List<ChartLabel> Drawn(string place, string values, float width = 420, float height = 300, int size = 12, string names = "", string shows = "value", int start = 0, string own = "")
    {
        var categories = names == "" ? "" : Categories(names.Split('/'));
        var plot = Pie(Series(0, values, own + Labels(place, size, shows), categories: categories)).Replace("<c:firstSliceAng val=\"0\"/>", $"<c:firstSliceAng val=\"{start}\"/>");
        return [.. Draw(Space(plot, "", automaticLayout: true), width, height).Labels];
    }

    static async Task Stand(List<ChartLabel> labels, string places, float within)
    {
        var expected = places.Split(' ').Select(_ => _.Split(',').Select(part => float.Parse(part, CultureInfo.InvariantCulture)).ToList()).ToList();
        await Assert.That(labels.Count).IsEqualTo(expected.Count);
        foreach (var (label, place) in labels.Zip(expected))
        {
            await Assert.That(label.CentreX).IsEqualTo(place[0]).Within(within);
            await Assert.That(label.CentreY).IsEqualTo(place[1]).Within(within);
        }
    }

    [Test]
    [Arguments("ctr", 200, 150, "130.4,65.1 90.1,105.4 69.6,65.1 90.1,44.6")]
    [Arguments("ctr", 640, 480, "428.9,204.6 284.6,348.9 211.1,204.6 284.6,131.1")]
    [Arguments("inEnd", 200, 150, "149.5,58.9 83.8,124.8 50.5,58.9 83.8,25.2")]
    [Arguments("inEnd", 640, 480, "520.7,174.8 254.7,440.9 119.4,174.8 254.7,39.1")]
    [Arguments("outEnd", 200, 150, "163.9,54.6 73.2,137.9 36.1,54.6 73.2,12.1")]
    [Arguments("outEnd", 640, 480, "528.1,173.2 246.3,445.7 111.9,173.2 246.3,34.3")]
    public async Task APlaceOfItsOwn(string place, int width, int height, string places) =>
        await Stand(Drawn(place, "40 30 20 10", width, height), places, 0.15f);

    // Against both sides of its slice, and out to 3.75pt from the rim; the default place is the same
    [Test]
    [Arguments(200, 150, "132.8,58.3 86.3,111.6 62.3,64.3 89.3,37.3")]
    [Arguments(300, 240, "220.6,91.3 124.6,194.1 74.3,96.6 126.8,44.8")]
    [Arguments(700, 520, "537.1,193.3 286.6,450.6 158.3,198.6 288.8,68.1")]
    public async Task TheBestPlace_IsInItsSlice(int width, int height, string places)
    {
        await Stand(Drawn("bestFit", "40 30 20 10", width, height), places, 0.8f);
        await Stand(Drawn("", "40 30 20 10", width, height), places, 0.8f);
    }

    // One that shows no box is fitted by its text, whatever insets that has: here in the middles of their texts
    [Test]
    [Arguments(outlined, "", "587.6,281.0 252.9,284.0 287.4,115.1 374.5,58.8")]
    [Arguments("", "", "590.6,281.0 249.9,285.5 285.2,112.8 373.7,56.5")]
    [Arguments("", "lIns=\"0\" tIns=\"0\" rIns=\"0\" bIns=\"0\"", "590.3,281.0 249.6,285.5 284.9,112.8 373.4,56.5")]
    [Arguments("", "lIns=\"127000\" tIns=\"127000\" rIns=\"127000\" bIns=\"127000\"", "590.6,281.3 249.1,285.8 285.1,113.1 372.9,56.8")]
    public async Task TheBestPlace_IsForWhatIsSeen(string shape, string insets, string places)
    {
        var labels = Labels("", 9, "value").Replace(outlined, shape).Replace("<a:bodyPr/>", $"<a:bodyPr {insets}/>");
        await Stand([.. Draw(Space(Pie(Series(0, "8.2 3.2 1.4 1.2", labels)), "", automaticLayout: true), 840, 460).Labels], places, 0.9f);
    }

    // A slice of half the pie or more has a corner of the label on its middle, and one straight across a side's middle
    [Test]
    [Arguments("50 50", "306.9,150.4 112.7,150.4")]
    [Arguments("60 40", "293.4,188.7 126.2,112.2")]
    [Arguments("75 25", "276.2,217.9 143.4,82.9")]
    [Arguments("90 10", "246.9,235.2 183.2,58.2")]
    [Arguments("100", "209.5,244.2")]
    public async Task TheBestPlace_InAWideSlice(string values, string places) =>
        await Stand(Drawn("bestFit", values, size: 24), places, 1.1f);

    [Test]
    [Arguments("30 20 40 10", "279.2,103.9 262.4,229.9 139.8,187.7 183.3,58.1")]
    [Arguments("25 25 25 25", "273.9,97.9 275.9,219.4 150.3,205.7 143.6,83.7")]
    public async Task ANameOverItsPercent(string values, string places) =>
        await Stand(Drawn("bestFit", values, names: "Marketing/IT/Human resources/Sales", shows: "both"), places, 1.1f);

    // A label too wide for its slice is broken into the widest lines that go in it
    [Test]
    public async Task ANameTooWideForItsSlice_IsBroken()
    {
        var labels = Drawn("bestFit", "8 12 10 15 14 16 12 13", names: "Alpha bravo/bravo charlie/charlie delta/delta echo/echo foxtrot/foxtrot golf/golf hotel/hotel india", shows: "name");
        await Stand(labels, "230.8,56.6 277.5,104.8 292.6,150.6 276.0,206.8 196.2,247.3 130.6,179.8 124.4,125.8 171.4,65.1", 1.1f);
        await Assert.That(string.Join(' ', labels.Select(_ => Math.Round(_.Height / 14.65)))).IsEqualTo("2 1 1 1 1 1 1 1");

        labels = Drawn("bestFit", "30 20 40 10", names: "A/Extraordinarily/Mid/Quite long", shows: "both");
        await Stand(labels, "283.4,90.4 259.9,207.4 125.1,189.4 187.5,64.0", 1.1f);
        await Assert.That(string.Join(' ', labels.Select(_ => Math.Round(_.Height / 14.65)))).IsEqualTo("2 2 2 3");
    }

    // One that goes in in no lines is past the rim in those it had, 3.75pt inside the chart and clear of the pie
    [Test]
    public async Task ALabelTooBigForItsSlice_IsOutside()
    {
        var labels = Drawn("bestFit", "90 10", size: 48);
        await Stand([labels[0]], "247.8,213.8", 1.1f);
        await Stand([labels[1]], "92.6,34.6", 3.6f);

        var name = Drawn("bestFit", "30 20 40 10", names: "A/B/C/delta echo foxtrot golf hotel", shows: "name")[3];
        await Assert.That(name.Height).IsEqualTo(3 * 14.65f).Within(0.1f);
        await Assert.That(name.Y).IsEqualTo(3.75f + 1.5f).Within(0.1f);

        // Its box is 60.8 wide ("foxtrot golf" and 3 at each side) and its corner a point past the rim, 120.25 from the middle
        var foot = 150 - (3.75f + 3 * 14.65f + 3);
        await Assert.That(name.CentreX).IsEqualTo(210 - MathF.Sqrt(121.25f * 121.25f - foot * foot) - 30.4f).Within(0.2f);
    }

    // A slice too thin for any label, and a pie of thousands of them
    [Test]
    public async Task ThinSlices()
    {
        var labels = Drawn("bestFit", $"1 {string.Join(' ', Enumerable.Repeat("1E-300", 50))}");

        await Assert.That(labels.All(_ => float.IsFinite(_.X) && float.IsFinite(_.Y) && _.X >= 0 && _.X + _.Width <= 422)).IsTrue();
    }

    [Test]
    public async Task ALabelMoves_WithItsSlice()
    {
        const string pulled = "<c:dPt><c:idx val=\"3\"/><c:bubble3D val=\"0\"/><c:explosion val=\"20\"/></c:dPt>";
        var still = Drawn("inEnd", "40 30 20 10")[3];
        var moved = Drawn("inEnd", "40 30 20 10", own: pulled)[3];

        // The slice's middle is at 342 degrees: a fifth of the 139pt of radius up that way, less what the chart's edge holds
        await Assert.That(moved.CentreX).IsLessThan(still.CentreX);
        await Assert.That(moved.CentreY).IsLessThan(still.CentreY);
        await Assert.That((still.CentreY - moved.CentreY) / (still.CentreX - moved.CentreX)).IsEqualTo(3.08f).Within(0.05f);
    }
}
