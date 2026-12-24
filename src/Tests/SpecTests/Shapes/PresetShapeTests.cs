using A = DocumentFormat.OpenXml.Drawing;

/// <summary>
/// The outlines of DrawingML's preset shapes. Every one was laid over PowerPoint 16's own picture of it, at
/// two proportions and with its handles moved both ways (2026-12-24); the numbers here are of those pictures.
/// </summary>
public class PresetShapeTests
{
    static A.PresetGeometry Preset(string name, params (string Name, long Value)[] handles)
    {
        var values = new A.AdjustValueList();
        foreach (var (handle, value) in handles)
        {
            values.AppendChild(new A.ShapeGuide
            {
                Name = handle,
                Formula = $"val {value}"
            });
        }

        return new(values)
        {
            Preset = new(new A.ShapeTypeValues(name))
        };
    }

    static IEnumerable<string> StandardNames() =>
        typeof(A.ShapeTypeValues)
            .GetProperties(BindingFlags.Public | BindingFlags.Static)
            .Where(_ => _.PropertyType == typeof(A.ShapeTypeValues))
            .Select(_ => ((IEnumValue) _.GetValue(null)!).Value);

    static async Task HasCorner(IReadOnlyList<IReadOnlyList<(double X, double Y)>> contours, double x, double y) =>
        await Assert.That(contours.SelectMany(_ => _).Any(_ => Math.Abs(_.X - x) < 1e-4 && Math.Abs(_.Y - y) < 1e-4)).IsTrue();

    // An unknown preset was drawn as its box. The painters draw the two straight lines themselves.
    [Test]
    public async Task Every_preset_of_the_standard_is_known()
    {
        var names = StandardNames().ToList();

        await Assert.That(names.Count).IsGreaterThan(180);
        await Assert.That(names.Where(_ => PresetShapeDefinition.Find(_) == null)).IsEquivalentTo(["line", "straightConnector1"]);
        await Assert.That(PresetShapeDefinition.Names).Count().IsEqualTo(names.Count - 2);
    }

    // Whatever a file sets the handles to, and however thin the shape: a painter is never handed a point
    // that is no number.
    [Test]
    [Arguments(200, 100)]
    [Arguments(100, 200)]
    [Arguments(1000, 0.01)]
    [Arguments(0.01, 1000)]
    public async Task Any_handle_gives_an_outline_of_numbers(double width, double height)
    {
        string[] handles = ["adj", "adj1", "adj2", "adj3", "adj4", "adj5", "adj6", "adj7", "adj8", "hf", "vf"];
        long[] values = [-2000000000, -50000, 0, 1, 50000, 100000, 21600000, 2000000000];

        var wrong = new List<string>();
        foreach (var name in PresetShapeDefinition.Names)
        {
            foreach (var value in values)
            {
                var preset = Preset(name, [.. handles.Select(_ => (_, value))]);
                var outline = PresetShapeGeometry.TryBuild(preset, width, height) ?? [];
                var layers = PresetShapeGeometry.TryBuildLayers(preset, width, height) ?? [];
                var insets = PresetShapeGeometry.TextInsets(preset, width, height);
                if (outline.Concat(layers.SelectMany(_ => _.Subpaths))
                        .SelectMany(_ => _)
                        .Any(_ => !double.IsFinite(_.X) || !double.IsFinite(_.Y)) ||
                    !double.IsFinite(insets.Left + insets.Top + insets.Right + insets.Bottom))
                {
                    wrong.Add($"{name} {value}");
                }
            }
        }

        await Assert.That(wrong).IsEmpty();
    }

    // Arrowheads, slants and corners follow the shorter side, so they are worked out at the shape's size:
    // here 200 by 100.
    [Test]
    [Arguments("rightArrow", 0.75, 0.25)]
    [Arguments("leftArrow", 0.25, 0.75)]
    [Arguments("downArrow", 0.75, 0.5)]
    [Arguments("leftRightArrow", 0.25, 0.25)]
    [Arguments("notchedRightArrow", 0.125, 0.5)]
    [Arguments("trapezoid", 0.125, 0)]
    [Arguments("parallelogram", 0.125, 0)]
    [Arguments("diamond", 0.5, 0)]
    [Arguments("plus", 0.125, 0.25)]
    [Arguments("flowChartDecision", 1, 0.5)]
    [Arguments("flowChartPreparation", 0.2, 0)]
    [Arguments("flowChartManualInput", 0, 0.2)]
    [Arguments("flowChartOffpageConnector", 1, 0.8)]
    [Arguments("wedgeRectCallout", 0.29167, 1.125)]
    public async Task A_preset_has_its_corners(string name, double x, double y)
    {
        var outline = PresetShapeGeometry.TryBuild(Preset(name), 200, 100)!;

        await Assert.That(outline).Count().IsEqualTo(1);
        await HasCorner(outline, x, y);
    }

    [Test]
    public async Task A_handle_moves_what_it_is_on()
    {
        var arrow = PresetShapeGeometry.TryBuild(Preset("rightArrow", ("adj1", 80000), ("adj2", 25000)), 200, 100)!;
        await HasCorner(arrow, 0.875, 0.1);

        var callout = PresetShapeGeometry.TryBuild(Preset("wedgeRectCallout", ("adj1", 80000), ("adj2", -10000)), 200, 100)!;
        await HasCorner(callout, 1.3, 0.4);
    }

    // Its ends are ellipses without a height then, which were taken to have no width either
    [Test]
    public async Task A_can_without_a_lid_is_a_box()
    {
        var can = PresetShapeGeometry.TryBuild(Preset("can", ("adj", 0)), 200, 100)!;

        await HasCorner(can, 0, 0);
        await HasCorner(can, 1, 0);
        await HasCorner(can, 1, 1);
        await HasCorner(can, 0, 1);
    }

    // A can is a body, a paler lid and an outline over both; a cube has a paler top and a darker side. Read
    // off PowerPoint's fills of 4472C4.
    [Test]
    public async Task A_solids_faces_are_shaded()
    {
        var can = PresetShapeGeometry.TryBuildLayers(Preset("can"), 200, 100)!;

        await Assert.That(can.Select(_ => (_.Filled, _.Stroked, "4472C4".Shaded(_.Shade)))).IsEquivalentTo(
        [
            (true, false, "4472C4"),
            (true, false, "8FAADC"),
            (false, true, "4472C4")
        ]);

        var cube = PresetShapeGeometry.TryBuildLayers(Preset("cube"), 200, 100)!;

        await Assert.That(cube.Where(_ => _.Filled).Select(_ => "4472C4".Shaded(_.Shade))).IsEquivalentTo(["4472C4", "698ED0", "375C9E"]);
        await Assert.That("804472C4".Shaded(-0.4)).IsEqualTo("80294476");
    }

    // A bracket's line is open and its fill is not, and an arc is a line round a slice.
    [Test]
    [Arguments("leftBrace")]
    [Arguments("rightBracket")]
    [Arguments("arc")]
    public async Task An_open_preset_is_filled_closed_and_stroked_open(string name)
    {
        var layers = PresetShapeGeometry.TryBuildLayers(Preset(name), 100, 200)!;

        await Assert.That(layers.Select(_ => (_.Filled, _.Stroked, _.Open))).IsEquivalentTo(
        [
            (true, false, false),
            (false, true, true)
        ]);
    }

    // One closed path says all there is, so nothing changes for the presets the painters had before.
    [Test]
    [Arguments("rect")]
    [Arguments("ellipse")]
    [Arguments("roundRect")]
    [Arguments("rightArrow")]
    [Arguments("donut")]
    public async Task A_plain_preset_has_no_layers(string name) =>
        await Assert.That(PresetShapeGeometry.TryBuildLayers(Preset(name), 200, 100)).IsNull();

    // PowerPoint's TextRange.BoundLeft and its fellows of a letter in each corner, 84 by 56pt with no insets
    [Test]
    [Arguments("rect", 0, 0, 84, 56)]
    [Arguments("ellipse", 12.3, 8.2, 71.7, 47.8)]
    [Arguments("rightArrow", 0, 14, 70, 42)]
    [Arguments("can", 0, 14, 84, 49)]
    [Arguments("leftUpArrow", 7, 35, 70, 49)]
    [Arguments("flowChartDecision", 21, 14, 63, 42)]
    [Arguments("gear6", 18.17, 14.18, 65.83, 41.82)]
    [Arguments("circularArrow", 14.78, 10.68, 69.22, 45.32)]
    [Arguments("wedgeRectCallout", 0, 0, 84, 56)]
    public async Task Text_stands_in_the_presets_own_rectangle(string name, double left, double top, double right, double bottom)
    {
        var insets = PresetShapeGeometry.TextInsets(Preset(name), 84, 56);

        await Assert.That(insets.Left).IsEqualTo(left).Within(0.05);
        await Assert.That(insets.Top).IsEqualTo(top).Within(0.05);
        await Assert.That(84 - insets.Right).IsEqualTo(right).Within(0.05);
        await Assert.That(56 - insets.Bottom).IsEqualTo(bottom).Within(0.05);
    }
}
