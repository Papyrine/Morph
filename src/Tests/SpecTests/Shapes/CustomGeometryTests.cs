using static ShapeFiles;

/// <summary>
/// Shapes with a geometry of their own (<c>a:custGeom</c>), as PowerPoint 16, Word 16 and Excel 16 draw them
/// (2026-12-24): the three agree but where a test says otherwise.
/// </summary>
public class CustomGeometryTests
{
    // A curve was twelve chords in Word and Excel however long: a page-wide wave drew as facets
    [Test]
    [Arguments(Word)]
    [Arguments(PowerPoint)]
    [Arguments(Excel)]
    public async Task A_curve_is_cut_by_its_length(string program)
    {
        const string wave = """<a:moveTo><a:pt x="0" y="100"/></a:moveTo><a:cubicBezTo><a:pt x="0" y="0"/><a:pt x="200" y="0"/><a:pt x="200" y="100"/></a:cubicBezTo><a:close/>""";
        var shape = Shape(program, Geometry($"""<a:path w="200" h="100">{wave}</a:path>""") + Solid("4472C4"));

        var contour = shape.Subpaths!.Single();
        var longest = contour.Zip(contour.Skip(1), (from, to) => Math.Sqrt(Math.Pow(200 * (to.X - from.X), 2) + Math.Pow(100 * (to.Y - from.Y), 2))).Max();

        await Assert.That(longest).IsLessThan(6);
        // The middle of the curve, three quarters of the way up its handles
        await Assert.That(contour.Min(_ => _.Y)).IsEqualTo(0.25).Within(0.001);
    }
}
