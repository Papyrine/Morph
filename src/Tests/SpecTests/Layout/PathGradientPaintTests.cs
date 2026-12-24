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

    // Where a place in a repeat mirrored from start on stands in the first
    static double Mirrored(double place, double start, double length)
    {
        var turn = ((place - start) % (2 * length) + 2 * length) % (2 * length);
        return start + (turn > length ? 2 * length - turn : turn);
    }

    static FloatingShapeElement Tiled(GradientPath? path, GradientBox focus, GradientBox tile, double rotation = 0) =>
        ShapePainters.Shape(
            left,
            top,
            width,
            height,
            Gradient(GradientPath.Circle, focus) with
            {
                Path = path,
                Tile = tile
            },
            rotation: rotation);

    // Two gradients and a half across the shape, each the mirror image of the next. The half pixels about a
    // seam are the painter's own
    [Test]
    [Arguments(0.3, 0.3)]
    [Arguments(0.6, -0.1)]
    public async Task A_line_over_a_part_of_the_shape_is_repeated(double near, double far) =>
        await AssertDrawn(
            Tiled(null, GradientBox.Centre, new(near, 0, far, 0)),
            (x, _) => (Mirrored(x, left + near * width, width * (1 - near - far)) - left - near * width) / (width * (1 - near - far)));

    [Test]
    [Arguments(0.5, 0.5, 0, 0)]
    [Arguments(0.2, 0.3, 0.4, 0.1)]
    public async Task A_rectangle_over_a_part_of_the_shape_is_repeated(double near, double above, double far, double below)
    {
        var (boxLeft, boxTop) = (left + near * width, top + above * height);
        var (boxRight, boxBottom) = (left + (1 - far) * width, top + (1 - below) * height);
        var (focusX, focusY) = (left + 0.55 * width, top + 0.6 * height);
        await AssertDrawn(
            Tiled(GradientPath.Rectangle, new(0.55, 0.6, 0.45, 0.4), new(near, above, far, below)),
            (x, y) =>
            {
                var (across, down) = (Mirrored(x, boxLeft, boxRight - boxLeft), Mirrored(y, boxTop, boxBottom - boxTop));
                return new[]
                {
                    (focusX - across) / (focusX - boxLeft),
                    (across - focusX) / (boxRight - focusX),
                    (focusY - down) / (focusY - boxTop),
                    (down - focusY) / (boxBottom - focusY)
                }.Max();
            });
    }

    // The circle through the box's corners, and the square round it repeated. Outside the circle is the last
    // stop
    [Test]
    public async Task A_circle_over_a_part_of_the_shape_is_repeated()
    {
        var (centreX, centreY, radius) = (left + 0.75 * width, top + height / 2, Math.Sqrt(100 * 100 + 120 * 120) / 2);
        await AssertDrawn(
            Tiled(GradientPath.Circle, new(0.7, 0.4, 0.3, 0.6), new(0.5, 0, 0, 0)),
            (x, y) =>
            {
                var (across, down) = (Mirrored(x, centreX - radius, 2 * radius) - centreX, Mirrored(y, centreY - radius, 2 * radius) - centreY);
                var (fromX, fromY) = (left + 0.7 * width - centreX, top + 0.4 * height - centreY);
                var (toX, toY) = (across - fromX, down - fromY);
                var length = toX * toX + toY * toY;
                var along = toX * fromX + toY * fromY;
                return Math.Min(1, length / (-along + Math.Sqrt(along * along - length * (fromX * fromX + fromY * fromY - radius * radius))));
            },
            // The rays of the pieces are a pixel's width of any colour at the focus
            (x, y) => Math.Abs(x - left - 0.7 * width) > 3 || Math.Abs(y - top - 0.4 * height) > 3);
    }

    // A piece for each side of the box and each of its mirror images, whose own a reader shows no seam between
    [Test]
    public async Task The_svg_and_the_html_repeat_it_as_well()
    {
        var linear = ShapePainters.Document(Tiled(null, GradientBox.Centre, new(0.5, 0, 0, 0)));
        var rectangle = ShapePainters.Document(Tiled(GradientPath.Rectangle, GradientBox.Centre, new(0.5, 0.5, 0, 0)));

        foreach (var draw in (Func<ParsedDocument, string>[]) [ShapePainters.Svg, _ => HtmlExporter.Export(_)])
        {
            await Assert.That(draw(linear).Split("<stop ").Length - 1).IsEqualTo(6);
            await Assert.That(draw(rectangle).Split("<linearGradient ").Length - 1).IsGreaterThan(9);
        }
    }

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
