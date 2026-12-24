using System.Globalization;
using A = DocumentFormat.OpenXml.Drawing;

/// <summary>
/// The colours between a gradient's stops, against what PowerPoint 16 drew and which gradients Word 16,
/// PowerPoint 16 and Excel 16 all drew so (2026-12-24).
/// </summary>
public class GradientBlendTests
{
    // Each stop as colour@position, with /opacity where it says one, both in thousandths of a percent
    static GradientFill Read(string stops, string run = """<a:lin ang="0"/>""")
    {
        var list = string.Concat(
            stops.Split(' ').Select(_ =>
            {
                var parts = _.Split('@', '/');
                var alpha = parts.Length == 3 ? $"""<a:alpha val="{parts[2]}"/>""" : "";
                return $"""<a:gs pos="{parts[1]}"><a:srgbClr val="{parts[0]}">{alpha}</a:srgbClr></a:gs>""";
            }));
        var gradient = new A.GradientFill($"""<a:gradFill xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:gsLst>{list}</a:gsLst>{run}</a:gradFill>""");
        return ShapeParser.ExtractGradientFill(gradient, null)!;
    }

    static int[] Channels(string hex) =>
        [.. Enumerable.Range(0, 3).Select(_ => int.Parse(hex.AsSpan(_ * 2, 2), NumberStyles.HexNumber, CultureInfo.InvariantCulture))];

    // What a painter draws there: a straight run between the stops either side
    static double[] At(GradientFill gradient, double position)
    {
        var stops = gradient.AllStops;
        var next = stops.Index().First(_ => _.Index > 0 && _.Item.Position >= position).Index;
        var (from, to) = (stops[next - 1], stops[next]);
        var share = (position - from.Position) / (to.Position - from.Position);
        return
        [
            .. Channels(from.ColorHex).Zip(Channels(to.ColorHex), (first, second) => first + (second - first) * share)
        ];
    }

    // PowerPoint's export at each sixteenth of the way, red and blue with no green
    [Test]
    [Arguments(
        "FF0000@0 0000FF@100000",
        "253,42 250,63 245,84 238,105 229,127 217,147 203,168 186,186 168,203 147,217 127,229 105,238 84,245 63,250 42,253")]
    [Arguments(
        "FF0000@0 0000FF@30000 FF0000@100000",
        "243,91.5 208,161.5 147.5,217 77.5,247 21.5,255 57,251 87,244 117,233 147,217 176,196 200,170 221,142 235,111 245,81 252,50")]
    [Arguments(
        "FF0000@0 0000FF@80000 FF0000@100000",
        "252,47 247,73 240,100 229,127 214,152 195,177 172,199 147,217 121,231 94,242 68,249 42,253 42,253 147,217.5 229,127")]
    public async Task The_colours_between_are_powerpoints(string stops, string seen)
    {
        var gradient = Read(stops);

        foreach (var (index, pair) in seen.Split(' ').Index())
        {
            var expected = pair.Split(',').Select(_ => double.Parse(_, CultureInfo.InvariantCulture)).ToArray();
            var drawn = At(gradient, (index + 1) / 16.0);

            await Assert.That(drawn[0]).IsEqualTo(expected[0]).Within(2).Because($"red at {index + 1} of 16");
            await Assert.That(drawn[1]).IsEqualTo(0);
            await Assert.That(drawn[2]).IsEqualTo(expected[1]).Within(2).Because($"blue at {index + 1} of 16");
        }
    }

    // Out from the middle of a square to its corner, or its side, where PowerPoint eases a gradient of two
    // colours as it does along a line, and one that comes back to its first colour not at all
    [Test]
    [Arguments("circle", "FF0000@0 0000FF@100000", "250,62 238,104 218,146 187,185 148,216 106,237 64,249")]
    [Arguments("circle", "FF0000@0 0000FF@50000 FF0000@100000", "225,134 187,185 137,223 25,254 134,225 185,187 223,137")]
    [Arguments("circle", "FF0000@0 0000FF@20000 FF0000@100000", "166,204 70,248 127,228 163,206 191,181 214,151 236,111")]
    [Arguments("rect", "FF0000@0 0000FF@20000 FF0000@100000", "169,202 68,249 126,229 162,207 190,182 214,152 235,112")]
    public async Task The_colours_between_along_a_path_are_powerpoints(string path, string stops, string seen)
    {
        var gradient = Read(stops, $"""<a:path path="{path}"><a:fillToRect l="50000" t="50000" r="50000" b="50000"/></a:path>""");

        foreach (var (index, pair) in seen.Split(' ').Index())
        {
            var expected = pair.Split(',').Select(_ => double.Parse(_, CultureInfo.InvariantCulture)).ToArray();
            var drawn = At(gradient, (index + 1) / 8.0);

            // A pixel is 1/160 of the way, which is 3% of the shortest run, and at the very turn it is not
            // wholly the colour there
            var within = expected[0] < 30 ? 26 : 6.5;
            await Assert.That(drawn[0]).IsEqualTo(expected[0]).Within(within).Because($"red at {index + 1} of 8");
            await Assert.That(drawn[2]).IsEqualTo(expected[1]).Within(6.5).Because($"blue at {index + 1} of 8");
        }
    }

    // Halfway to the next colour is 186 of 255 in the eased blend, and 128 in the plain one
    [Test]
    [Arguments("FF0000@0 0000FF@100000", 0.5, true)]
    [Arguments("0000FF@100000 FF0000@0", 0.5, true)]
    [Arguments("FF0000@0/100000 0000FF@100000/100000", 0.5, true)]
    [Arguments("FF0000@0/99850 0000FF@100000/99850", 0.5, true)]
    [Arguments("FF0000@0/99800 0000FF@100000/99800", 0.5, false)]
    [Arguments("FF0000@0/50000 0000FF@100000", 0.5, false)]
    [Arguments("FF0000@0 0000FF@100000/99000", 0.5, false)]
    [Arguments("FF0000@0 0000FF@90000", 0.45, false)]
    [Arguments("FF0000@10000 0000FF@100000", 0.55, false)]
    [Arguments("FF0000@0 0000FF@50000 FF0000@100000", 0.25, true)]
    [Arguments("FF0000@0 0000FF@50000 FF0000@100000", 0.75, true)]
    [Arguments("FF0000@0 0000FF@1000 FF0000@100000", 0.505, true)]
    [Arguments("FF0000@0 0000FF@99000 FF0000@100000", 0.495, true)]
    [Arguments("FF0000@0 0000FF@50000 FE0000@100000", 0.25, false)]
    [Arguments("FF0000@0/50000 0000FF@50000/50000 FF0000@100000/50000", 0.25, false)]
    [Arguments("FF0000@0 0000FF@50000 FF0000@90000", 0.25, false)]
    [Arguments("FF0000@0 0000FF@30000 0000FF@70000 FF0000@100000", 0.15, false)]
    [Arguments("FF0000@0 0000FF@25000 FF0000@50000 0000FF@75000 FF0000@100000", 0.125, false)]
    [Arguments("FF0000@0 FF0000@0 0000FF@100000", 0.5, false)]
    [Arguments("FF0000@0 0000FF@100000 0000FF@100000", 0.5, false)]
    [Arguments("FF0000@0 FF0000@50000 0000FF@100000", 0.75, false)]
    public async Task Which_gradients_are_eased(string stops, double halfway, bool eased)
    {
        var drawn = At(Read(stops), halfway);

        await Assert.That(drawn[0]).IsEqualTo(eased ? 186 : 127.5).Within(1);
        await Assert.That(drawn[2]).IsEqualTo(eased ? 186 : 127.5).Within(1);
    }

    // However it is laid out, it begins and ends with the colours it is given and runs forward
    [Test]
    [Arguments("000000@0 FFFFFF@100000", 25)]
    [Arguments("DDEBF7@0 BDD7EE@100000", 8)]
    [Arguments("4472C4@0 4472C4@100000", 2)]
    [Arguments("FF0000@0 0000FF@40000 FF0000@100000", 45)]
    public async Task It_is_laid_out_in_few_stops(string stops, int most)
    {
        var gradient = Read(stops);
        var drawn = gradient.AllStops;

        await Assert.That(drawn.Count).IsLessThanOrEqualTo(most);
        await Assert.That(drawn[0]).IsEqualTo(new(0, gradient.StartColorHex, 1));
        await Assert.That(drawn[^1]).IsEqualTo(new(1, gradient.EndColorHex, 1));
        for (var index = 1; index < drawn.Count; index++)
        {
            await Assert.That(drawn[index].Position).IsGreaterThan(drawn[index - 1].Position);
        }
    }
}
