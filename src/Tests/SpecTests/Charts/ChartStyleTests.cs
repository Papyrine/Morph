/// <summary>
/// What each of the 48 chart styles has for a chart that says nothing of itself. Every value is PowerPoint 16's own
/// (2026-12-27), read out of its PDFs of some 600 charts; those with a red dark 1 and a yellow light 1 tell apart the
/// theme's colours from black and white.
/// </summary>
public class ChartStyleTests
{
    static readonly ThemeColors redAndYellow = new()
    {
        Dark1 = "7F0000",
        Light1 = "FFFF99"
    };

    static ChartStyle Style(int number, bool onSlide = true) =>
        new(number, redAndYellow, onSlide);

    // A line as its colour and its width, and with round ends or without
    internal static string Line(ChartStroke? line) =>
        line == null
            ? "none"
            : string.Create(CultureInfo.InvariantCulture, $"{line.ColorHex} {line.WidthPoints}{(line.RoundCap ? " round" : "")}");

    internal static string Fill(ChartFill fill) =>
        $"{fill.FillHex ?? "none"}, {Line(fill.Line)}";

    // Fewer than a turn of the greys or the accents are those colours. From a turn on each turn is lighter than the
    // one before, and the shades of one accent run from dark to light however many there are.
    [Test]
    [Arguments(1, 5, "616161 B3B3B3 818181 505050 959595 DADADA")]
    [Arguments(1, 6, "555555 9E9E9E 727272 464646 838383")]
    [Arguments(2, 5, "4472C4 ED7D31 A5A5A5 FFC000 5B9BD5 70AD47")]
    [Arguments(2, 6, "3B64AD D26E2A 929292 E2AA00 5089BC 62993E")]
    [Arguments(2, 12, "375DA1")]
    [Arguments(3, 2, "3B64AD 8FA2D4")]
    [Arguments(3, 4, "335899 3F6AB7 7991CE B3BEDF")]
    [Arguments(3, 5, "315493 3B64AD 4472C4 8FA2D4 BAC4E2 DCE1EF")]
    [Arguments(3, 6, "2F528F 3960A7 406DBB 6D89CB 9EADD8")]
    [Arguments(5, 4, "818181 9A9A9A B5B5B5 D1D1D1")]
    [Arguments(35, 4, "335899 3F6AB7 7991CE B3BEDF")]
    [Arguments(42, 5, "4472C4 ED7D31 A5A5A5 FFC000 5B9BD5 70AD47")]
    public async Task ItsColours(int number, int count, string colors)
    {
        var style = new ChartStyle(number, null, true);
        var expected = colors.Split(' ');

        await Assert.That(string.Join(' ', expected.Select((_, index) => style.Color(index, count)))).IsEqualTo(colors);
    }

    // The greys are of the theme's dark 1, and other ones where the chart is black
    [Test]
    [Arguments(33, "966161 C6B3B3 A78181 8F5050 B39595 E2DADA")]
    [Arguments(41, "FBF9F9 C6B3B3 A78181 F1EDED B39595 E2DADA")]
    public async Task ItsGreys_AreTheThemes(int number, string colors) =>
        await Assert.That(string.Join(' ', Enumerable.Range(0, 6).Select(_ => Style(number).Color(_, 5)))).IsEqualTo(colors);

    [Test]
    [Arguments(0)]
    [Arguments(49)]
    [Arguments(-1)]
    public async Task ANumberThereIsNoStyleOf_IsTheDefault(int number)
    {
        await Assert.That(Style(number).Color(0, 1)).IsEqualTo(Style(2).Color(0, 1));
        await Assert.That(Style(number).MarkerSize).IsEqualTo(5);
    }

    // In lines of three, five or seven times the theme's first one, and markers of 5, 7 or 9pt
    [Test]
    [Arguments(2, 1.5, 5)]
    [Arguments(10, 2.5, 7)]
    [Arguments(18, 2.5, 7)]
    [Arguments(26, 3.5, 9)]
    [Arguments(34, 2.5, 7)]
    [Arguments(42, 2.5, 7)]
    public async Task ItsLinesAndMarkers(int number, double width, double marker)
    {
        await Assert.That(Style(number).Series("ABCDEF")).IsEqualTo(new("ABCDEF", width, 1, true));
        await Assert.That(Style(number).MarkerSize).IsEqualTo(marker);
        await Assert.That(Style(number).MarkerOutline("ABCDEF")).IsEqualTo(new("ABCDEF", 0.5, 1));
    }

    // All lines are as many times wider as the theme's first is
    [Test]
    public async Task ItsLines_GoByTheThemes()
    {
        var style = new ChartStyle(
            2,
            new()
            {
                LineStyleWidthsEmu = [0, 25400, 12700, 19050]
            },
            true);

        await Assert.That(style.Series("ABCDEF").WidthPoints).IsEqualTo(6);
        await Assert.That(style.Rule.WidthPoints).IsEqualTo(2);
    }

    // What a bar in 4472C4 is outlined with
    [Test]
    [Arguments(2, "none")]
    [Arguments(10, "FFFF99 0.5")]
    [Arguments(18, "none")]
    [Arguments(26, "none")]
    [Arguments(33, "5C0000 0.5")]
    [Arguments(34, "2F528F 0.5")]
    [Arguments(35, "2F528F 0.5")]
    [Arguments(36, "AE5A21 0.5")]
    [Arguments(42, "none")]
    public async Task ItsOutline(int number, string line) =>
        await Assert.That(Line(Style(number).Outline("4472C4"))).IsEqualTo(line);

    [Test]
    public async Task ItsMarkers_GoByTheSeriesPlace() =>
        await Assert.That(string.Join(' ', Enumerable.Range(0, 10).Select(ChartStyle.MarkerSymbol))).IsEqualTo("diamond square triangle x star circle plus dot dash diamond");

    [Test]
    [Arguments(2, "7F0000", "7F0000 0.5", "CCBCBC 0.5")]
    [Arguments(26, "7F0000", "7F0000 0.5", "CCBCBC 0.5")]
    [Arguments(34, "7F0000", "7F0000 0.5", "CCBCBC 0.5")]
    [Arguments(42, "FFFF99", "7F0000 0.5", "935959 0.5")]
    public async Task ItsTextAxesAndGridlines(int number, string text, string axis, string minor)
    {
        await Assert.That(Style(number).Text).IsEqualTo(text);
        await Assert.That(Line(Style(number).Rule)).IsEqualTo(axis);
        await Assert.That(Line(Style(number).MinorRule)).IsEqualTo(minor);
    }

    // A chart of the first 32 stands on its slide, but on white on a page and a sheet
    [Test]
    [Arguments(2, true, "none, none", "none", "none, AB8989 0.5")]
    [Arguments(2, false, "FFFF99, AB8989 0.5", "FFFF99", "none, AB8989 0.5")]
    [Arguments(26, true, "none, none", "none", "none, AB8989 0.5")]
    [Arguments(33, true, "FFFF99, AB8989 0.5", "ECE7E7", "ECE7E7, AB8989 0.5")]
    [Arguments(34, false, "FFFF99, AB8989 0.5", "ECE7E7", "ECE7E7, AB8989 0.5")]
    [Arguments(35, true, "FFFF99, AB8989 0.5", "4472C4", "4472C4, AB8989 0.5")]
    [Arguments(37, true, "FFFF99, AB8989 0.5", "A5A5A5", "A5A5A5, AB8989 0.5")]
    [Arguments(41, true, "7F0000, none", "893F3F", "893F3F, none")]
    [Arguments(43, false, "7F0000, none", "893F3F", "893F3F, none")]
    public async Task WhatItStandsOn(int number, bool onSlide, string area, string plot, string floor)
    {
        var style = Style(number, onSlide);

        await Assert.That(Fill(style.Area)).IsEqualTo(area);
        await Assert.That(style.Plot?.ColorHex ?? "none").IsEqualTo(plot);
        await Assert.That(Fill(new(style.Walls, style.FloorOutline))).IsEqualTo(floor);
    }

    // The bars up and down of a stock chart, and the line between its highest and its lowest
    [Test]
    [Arguments(2, "FBF9F9, 7F0000 0.5", "893F3F, 7F0000 0.5", "7F0000 0.5")]
    [Arguments(10, "FBF9F9, 7F0000 0.5", "893F3F, 7F0000 0.5", "7F0000 0.5")]
    [Arguments(18, "FBF9F9, none", "893F3F, none", "7F0000 0.5")]
    [Arguments(26, "FBF9F9, none", "893F3F, none", "7F0000 0.5")]
    [Arguments(33, "FFFF99, 7F0000 0.5", "9C6C6C, 7F0000 0.5", "7F0000 0.5")]
    [Arguments(34, "FFFF99, 7F0000 0.5", "893F3F, 7F0000 0.5", "7F0000 0.5")]
    [Arguments(35, "FFFF99, 203A68 0.5", "203A68, 203A68 0.5", "410000 0.5")]
    [Arguments(37, "FFFF99, 565656 0.5", "565656, 565656 0.5", "410000 0.5")]
    [Arguments(41, "E8E1E1, none", "9C6C6C, none", "FFFF99 0.5")]
    [Arguments(42, "FFFF99, none", "7F0000, none", "FFFF99 0.5")]
    [Arguments(43, "E3E6F2, none", "203A68, none", "FFFF99 0.5")]
    public async Task ItsStockBars(int number, string up, string down, string between)
    {
        await Assert.That(Fill(Style(number).UpBar)).IsEqualTo(up);
        await Assert.That(Fill(Style(number).DownBar)).IsEqualTo(down);
        await Assert.That(Line(Style(number).Join)).IsEqualTo(between);
    }

    // In the text's colour of the theme's map, which a slide on black turns over
    [Test]
    public async Task ItsTextIsTheMappedOne()
    {
        var turned = redAndYellow.WithColorMap(new Dictionary<string, string>
        {
            ["tx1"] = "lt1",
            ["bg1"] = "dk1"
        });

        await Assert.That(new ChartStyle(2, turned, true).Text).IsEqualTo("FFFF99");
        await Assert.That(new ChartStyle(2, turned, true).Rule.ColorHex).IsEqualTo("FFFF99");
        await Assert.That(new ChartStyle(34, turned, true).Text).IsEqualTo("7F0000");
        await Assert.That(new ChartStyle(34, turned, true).Rule.ColorHex).IsEqualTo("7F0000");
    }
}
