using SkiaSharp;

/// <summary>
/// A gradient that runs out from a point drawn by every painter, against the rules read off PowerPoint 16's
/// export (<see cref="GradientPlacement"/>). Three stops, so the blend is a straight one: black to red over
/// the first half and red to white over the second.
/// </summary>
public class PathGradientPaintTests
{
    const double left = 40;
    const double top = 60;
    const double width = 200;
    const double height = 120;

    static GradientFill Gradient(GradientPath path, GradientBox focus) =>
        new()
        {
            StartColorHex = "000000",
            EndColorHex = "FFFFFF",
            Stops = [new(0, "000000", 1), new(0.5, "FF0000", 1), new(1, "FFFFFF", 1)],
            DirectionDegrees = 0,
            Path = path,
            Focus = focus
        };

    static FloatingShapeElement Shape(GradientPath path, GradientBox focus, PresetShape preset = PresetShape.Rect) =>
        ShapePainters.Shape(left, top, width, height, Gradient(path, focus), preset: preset);

    // From the focus to the circle through the box's corners, along the ray through the point
    static double Circle(double x, double y, double focusX, double focusY)
    {
        var (centreX, centreY) = (left + width / 2, top + height / 2);
        var radius = Math.Sqrt(width * width + height * height) / 2;
        var (acrossX, acrossY) = (x - focusX, y - focusY);
        var (fromX, fromY) = (focusX - centreX, focusY - centreY);
        var length = acrossX * acrossX + acrossY * acrossY;
        var along = acrossX * fromX + acrossY * fromY;
        var reaches = (-along + Math.Sqrt(along * along - length * (fromX * fromX + fromY * fromY - radius * radius))) / length;
        return 1 / reaches;
    }

    static (double Red, double Other) Color(double position) =>
        position < 0.5 ? (position * 510, 0) : (255, (position - 0.5) * 510);

    static async Task AssertDrawn(FloatingShapeElement shape, Func<double, double, double> position, Func<double, double, bool>? within = null)
    {
        foreach (var (painter, page) in ShapePainters.Draw(ShapePainters.Document(shape), 72))
        {
            using (page)
            {
                var worst = 0d;
                for (var y = (int) top + 2; y < top + height - 2; y += 3)
                {
                    for (var x = (int) left + 2; x < left + width - 2; x += 3)
                    {
                        if (within?.Invoke(x + 0.5, y + 0.5) == false)
                        {
                            continue;
                        }

                        // A PDF's reader samples a pixel's corner rather than its middle
                        var pixel = page.GetPixel(x, y);
                        var off = Off(pixel, x + 0.5, y + 0.5);
                        if (painter == "PDF")
                        {
                            foreach (var (across, down) in ((double, double)[]) [(-0.5, -0.5), (0.5, 0.5), (-0.5, 0.5), (0.5, -0.5)])
                            {
                                off = Math.Min(off, Off(pixel, x + 0.5 + across, y + 0.5 + down));
                            }
                        }

                        worst = Math.Max(worst, off);
                    }
                }

                await Assert.That(worst).IsLessThan(painter == "PDF" ? 14 : 6).Because(painter);
            }
        }

        double Off(SKColor pixel, double x, double y)
        {
            var (red, other) = Color(Math.Clamp(position(x, y), 0, 1));
            return Math.Max(Math.Abs(pixel.Red - red), Math.Abs(pixel.Green - other));
        }
    }

    [Test]
    [Arguments(0.5, 0.5, 0.5, 0.5, 140, 120)]
    [Arguments(0.3, 0.2, 0.7, 0.8, 100, 84)]
    // How large the focus rectangle is plays no part in a circle: its middle does
    [Arguments(0.2, 0.2, 0.4, 0.6, 106.6667, 90)]
    public async Task Circle_runs_to_the_circle_through_the_corners(double near, double above, double far, double below, double focusX, double focusY) =>
        await AssertDrawn(
            Shape(GradientPath.Circle, new(near, above, far, below)),
            (x, y) => Circle(x, y, focusX, focusY));

    [Test]
    [Arguments(0.5, 0.5, 0.5, 0.5)]
    [Arguments(0.3, 0.2, 0.7, 0.8)]
    [Arguments(0.2, 0.2, 0.4, 0.6)]
    // Reaching two sides, and all but filling the box
    [Arguments(0.2, 0.4, 0, 0)]
    [Arguments(0.1, 0.1, 0.1, 0.1)]
    public async Task Rectangle_runs_to_the_sides(double near, double above, double far, double below) =>
        await AssertDrawn(
            Shape(GradientPath.Rectangle, new(near, above, far, below)),
            (x, y) =>
            {
                var (across, down) = ((x - left) / width, (y - top) / height);
                return new[]
                {
                    near > 0 ? (near - across) / near : 0,
                    above > 0 ? (above - down) / above : 0,
                    far > 0 ? (across - 1 + far) / far : 0,
                    below > 0 ? (down - 1 + below) / below : 0
                }.Max();
            });

    // An ellipse's own outline: the ellipse drawn in about the focus
    [Test]
    [Arguments(0.5, 0.5)]
    [Arguments(0.35, 0.3)]
    public async Task Outline_runs_to_the_shapes_own_edge(double across, double down) =>
        await AssertDrawn(
            Shape(GradientPath.Outline, new(across, down, 1 - across, 1 - down), PresetShape.Ellipse),
            (x, y) =>
            {
                var (toX, toY) = (((x - left) / width - across) * 2, ((y - top) / height - down) * 2);
                var (fromX, fromY) = (across * 2 - 1, down * 2 - 1);
                var length = toX * toX + toY * toY;
                var along = toX * fromX + toY * fromY;
                return length / (-along + Math.Sqrt(along * along - length * (fromX * fromX + fromY * fromY - 1)));
            },
            (x, y) => Math.Pow((x - left) / width * 2 - 1, 2) + Math.Pow((y - top) / height * 2 - 1, 2) < 0.95);

    // A rectangle's outline is its sides
    [Test]
    public async Task Outline_of_a_rectangle_is_the_rectangles()
    {
        var focus = new GradientBox(0.3, 0.2, 0.7, 0.8);
        var outline = ShapePainters.Draw(ShapePainters.Document(Shape(GradientPath.Outline, focus)), 72).First().Page;
        var rectangle = ShapePainters.Draw(ShapePainters.Document(Shape(GradientPath.Rectangle, focus)), 72).First().Page;

        await Assert.That(outline.Bytes.SequenceEqual(rectangle.Bytes)).IsTrue();
    }

    [Test]
    public async Task The_svg_and_the_html_use_their_own_radial_gradients()
    {
        var document = ShapePainters.Document(Shape(GradientPath.Circle, new(0.3, 0.2, 0.7, 0.8)));

        await Assert.That(ShapePainters.Svg(document)).Contains("<radialGradient ");
        await Assert.That(HtmlExporter.Export(document)).Contains("<radialGradient ");
    }

    // The stops once, and a linear gradient of them for each of the four sides, inside the shape
    [Test]
    public async Task The_svg_and_the_html_draw_a_rectangles_gradient_a_side_at_a_time()
    {
        var document = ShapePainters.Document(Shape(GradientPath.Rectangle, new(0.3, 0.2, 0.7, 0.8)));

        foreach (var markup in (string[]) [ShapePainters.Svg(document), HtmlExporter.Export(document)])
        {
            await Assert.That(markup.Split("<linearGradient ").Length - 1).IsEqualTo(5);
            await Assert.That(markup).Contains("<clipPath ");
        }
    }
}
