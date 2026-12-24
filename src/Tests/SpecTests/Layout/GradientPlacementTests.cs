/// <summary>
/// Where a shape's gradient stands (<see cref="GradientPlacement"/>), by the rules read off PowerPoint 16's
/// export (2026-12-24). The painters' own drawing of it is <see cref="PathGradientPaintTests"/>.
/// </summary>
public class GradientPlacementTests
{
    static readonly GradientFill line = new()
    {
        StartColorHex = "000000",
        EndColorHex = "FFFFFF",
        DirectionDegrees = 0
    };

    static GradientFill Path(GradientPath path, GradientBox focus) =>
        line with
        {
            Path = path,
            Focus = focus
        };

    static readonly GradientBox corner = new(0.3, 0.2, 0.7, 0.8);

    static FloatingShapeElement Shape(IReadOnlyList<(double X, double Y)>? outline = null, double rotation = 0, bool flip = false) =>
        new()
        {
            WidthPoints = 200,
            HeightPoints = 100,
            Subpaths = outline == null ? null : [outline],
            RotationDegrees = rotation,
            FlipHorizontal = flip
        };

    static PlacedGradient Place(GradientFill gradient, FloatingShapeElement shape) =>
        GradientPlacement.Of(gradient, shape, 100, 100, 200, 100);

    static async Task At((double X, double Y) point, double x, double y)
    {
        await Assert.That(point.X).IsEqualTo(x).Within(0.001);
        await Assert.That(point.Y).IsEqualTo(y).Within(0.001);
    }

    // The bounds of the outline, not the box the file gives: a freeform over the left half of its box, and a
    // callout whose tail leaves it
    [Test]
    [Arguments(0.5, 100, 200)]
    [Arguments(1.4, 100, 380)]
    public async Task A_line_runs_over_the_outlines_bounds(double far, double start, double end)
    {
        var placed = (PlacedLinearGradient) Place(line, Shape([(0, 0), (far, 0.5), (0, 1)]));

        await Assert.That(placed.Start.X).IsEqualTo(start).Within(0.001);
        await Assert.That(placed.End.X).IsEqualTo(end).Within(0.001);
    }

    [Test]
    public async Task A_circle_goes_through_the_boxs_corners()
    {
        var placed = (PlacedRadialGradient) Place(Path(GradientPath.Circle, corner), Shape());

        await At(placed.Centre, 200, 150);
        await At(placed.Focus, 160, 120);
        await Assert.That(placed.Radius).IsEqualTo(Math.Sqrt(200 * 200 + 100 * 100) / 2).Within(0.001);
    }

    // The far sides are held to what the near ones leave of the box: 60% in and 80% in from the other side
    // stand at 60%, the middle of nothing
    [Test]
    [Arguments(0.6, 0.6, 0.8, 0.8, 0.6, 0.6)]
    [Arguments(0, 0, 0, 0, 0, 0)]
    [Arguments(0.25, 0, 0.25, 0, 0.5, 0)]
    public async Task The_focus_divides_the_box(double left, double top, double right, double bottom, double across, double down)
    {
        var placed = (PlacedRadialGradient) Place(Path(GradientPath.Circle, new(left, top, right, bottom)), Shape());

        // On the circle itself, as at a corner of the box, it is taken a thousandth in
        await Assert.That(placed.Focus.X).IsEqualTo(100 + 200 * across).Within(0.2);
        await Assert.That(placed.Focus.Y).IsEqualTo(100 + 100 * down).Within(0.2);
    }

    [Test]
    public async Task A_box_reaching_outside_the_shape_is_what_the_circle_goes_through()
    {
        var gradient = Path(GradientPath.Circle, new(1, 1, 0, 0)) with
        {
            Tile = new(0, 0, -1, -1)
        };

        var placed = (PlacedRadialGradient) Place(gradient, Shape());

        await At(placed.Centre, 300, 200);
        await At(placed.Focus, 300, 200);
        await Assert.That(placed.Radius).IsEqualTo(Math.Sqrt(200 * 200 + 100 * 100)).Within(0.001);
    }

    static async Task Stops(PlacedGradient placed, params (double Position, string ColorHex)[] expected)
    {
        await Assert.That(placed.Stops.Select(_ => _.ColorHex)).IsEquivalentTo(expected.Select(_ => _.ColorHex));
        for (var index = 0; index < expected.Length; index++)
        {
            await Assert.That(placed.Stops[index].Position).IsEqualTo(expected[index].Position).Within(0.0001);
        }
    }

    // Over the right half of the shape, the left half is its mirror image, and a box as wide that reaches
    // past the right side shows as much of itself
    [Test]
    [Arguments(0.5, 0, 100, 300)]
    [Arguments(0.5, -0.5, 0, 400)]
    public async Task A_line_over_a_part_of_the_shape_is_mirrored_to_fill_it(double left, double right, double start, double end)
    {
        var gradient = line with
        {
            Tile = new(left, 0, right, 0)
        };

        var placed = (PlacedLinearGradient) Place(gradient, Shape());

        await Assert.That((placed.Start.X, placed.End.X)).IsEqualTo((start, end));
        await Stops(placed, (0, "FFFFFF"), (0.5, "000000"), (0.5, "000000"), (1, "FFFFFF"));
    }

    // Runs of one look are drawn as one, and a gradient over another part of its box is another look
    [Test]
    public async Task Gradients_are_one_where_they_are_drawn_alike()
    {
        var gradient = line with
        {
            Stops = [new(0, "000000", 1), new(0.3, "FF0000", 1), new(1, "FFFFFF", 1)],
            Tile = new(0.5, 0, 0, 0)
        };

        await Assert.That(gradient with { Stops = [.. gradient.Stops!] }).IsEqualTo(gradient);
        await Assert.That(gradient with { Stops = [.. gradient.Stops!.Reverse()] }).IsNotEqualTo(gradient);
        await Assert.That(gradient with { Tile = new(0, 0, 0.5, 0) }).IsNotEqualTo(gradient);
        await Assert.That(gradient with { Tile = default }).IsNotEqualTo(gradient);
        await Assert.That(gradient with { DirectionDegrees = 90 }).IsNotEqualTo(gradient);
        await Assert.That(gradient with { Scaled = true }).IsNotEqualTo(gradient);
        await Assert.That(gradient with { Path = GradientPath.Circle }).IsNotEqualTo(gradient);
        await Assert.That(gradient with { Focus = corner }).IsNotEqualTo(gradient);
        await Assert.That(gradient with { TurnsWithShape = !gradient.TurnsWithShape }).IsNotEqualTo(gradient);
    }

    // Two and a half of them, from the middle one out
    [Test]
    public async Task A_line_over_the_middle_of_the_shape_is_mirrored_both_ways()
    {
        var gradient = line with
        {
            Tile = new(0.3, 0, 0.3, 0)
        };

        var placed = (PlacedLinearGradient) Place(gradient, Shape());

        await Assert.That(placed.Start.X).IsEqualTo(80).Within(0.001);
        await Assert.That(placed.End.X).IsEqualTo(320).Within(0.001);
        await Stops(placed, (0, "FFFFFF"), (1 / 3d, "000000"), (1 / 3d, "000000"), (2 / 3d, "FFFFFF"), (2 / 3d, "FFFFFF"), (1, "000000"));
    }

    // 60% in from both sides is a box a fifth as wide the other way round, from 60% back to 40%
    [Test]
    public async Task A_box_whose_sides_have_passed_each_other_runs_backwards()
    {
        var gradient = line with
        {
            Tile = new(0.6, 0, 0.6, 0)
        };

        var placed = (PlacedLinearGradient) Place(gradient, Shape());

        await Assert.That(placed.Start.X).IsEqualTo(300).Within(0.001);
        await Assert.That(placed.End.X).IsEqualTo(100).Within(0.001);
        await Assert.That(placed.Stops.Count).IsEqualTo(10);
    }

    // PowerPoint fills the shape grey from a box without a width, and one too fine to draw is as good as that
    [Test]
    [Arguments(0.5, 0.5)]
    [Arguments(0.4999999, 0.5)]
    public async Task A_box_without_a_width_is_the_average(double left, double right)
    {
        var gradient = line with
        {
            Tile = new(left, 0, right, 0)
        };

        await Stops(Place(gradient, Shape()), (0, "808080"));
    }

    // 40% of the first colour, which the first stop runs on over, and a blend for the rest
    [Test]
    public async Task An_average_weighs_its_stops_by_their_places()
    {
        var gradient = line with
        {
            Stops = [new(0.2, "000000", 1), new(0.6, "FF0000", 0.5), new(1, "FFFFFF", 0)]
        };

        var average = gradient.Average();

        await Assert.That(average.ColorHex).IsEqualTo("993333");
        await Assert.That(average.Alpha).IsEqualTo(0.6).Within(0.0001);
    }

    // Where the gradients of the pieces begin that do so on the shape: there are more round it, for its edge
    static IEnumerable<(double X, double Y)> Starts(PlacedFanGradient placed) =>
        placed.Pieces
            .Where(_ => _.Start is {X: >= 100 and <= 300, Y: >= 100 and <= 200})
            .Select(_ => (Math.Round(_.Start.X, 3), Math.Round(_.Start.Y, 3)))
            .Distinct();

    // The box a half of the shape each way stands four times over the shape. The focus is where it is on the
    // shape, which is the corner they share, so each is two sides of the box
    [Test]
    public async Task A_rectangle_over_a_part_of_the_shape_is_mirrored_across_and_down()
    {
        var gradient = Path(GradientPath.Rectangle, GradientBox.Centre) with
        {
            Tile = new(0.5, 0.5, 0, 0)
        };

        var placed = (PlacedFanGradient) Place(gradient, Shape());

        await Assert.That(Starts(placed)).IsEquivalentTo([(200d, 150d)]);
        await Assert.That(placed.Pieces.Select(_ => _.End.X)).Contains(100).And.Contains(300);
        await Assert.That(placed.Pieces.Select(_ => _.End.Y)).Contains(100).And.Contains(200);
    }

    // The square round the circle through the box's corners is what repeats: with a box of 60 by 80 that is a
    // hundred wide, its first a hundred across from the middle of the box
    [Test]
    public async Task A_circle_over_a_part_of_the_shape_repeats_by_the_square_round_it()
    {
        var gradient = Path(GradientPath.Circle, new(0.15, 0.4, 0.85, 0.6)) with
        {
            Tile = new(0, 0, 0.7, 0.2)
        };

        var placed = (PlacedFanGradient) Place(gradient, Shape());

        // In the box, mirrored in the square's right side at 180, and back again from 280
        await Assert.That(Starts(placed)).IsEquivalentTo([(130d, 140d), (230d, 140d)]);
    }

    // A two hundredth of the shape each way is 40,000 of them
    [Test]
    [Arguments(nameof(GradientPath.Circle))]
    [Arguments(nameof(GradientPath.Rectangle))]
    public async Task A_path_repeated_too_finely_to_draw_is_the_average(string path)
    {
        var gradient = Path(Enum.Parse<GradientPath>(path), GradientBox.Centre) with
        {
            Tile = new(0.995, 0.995, 0, 0)
        };

        await Stops(Place(gradient, Shape()), (0, "808080"));
    }

    // PowerPoint cannot draw a slide with this at all
    [Test]
    public async Task A_path_over_a_box_without_a_size_runs_over_the_shape()
    {
        var gradient = Path(GradientPath.Circle, GradientBox.Centre);

        var placed = (PlacedRadialGradient) Place(gradient with {Tile = new(0.5, 0.5, 0.5, 0.5)}, Shape());

        await At(placed.Centre, 200, 150);
        await Assert.That(placed.Radius).IsEqualTo(Math.Sqrt(200 * 200 + 100 * 100) / 2).Within(0.001);
    }

    // The Office 2007 theme's background runs from above its top: no format has that circle, so it is drawn a
    // chord at a time
    [Test]
    public async Task A_focus_outside_the_circle_runs_to_its_far_side()
    {
        var placed = (PlacedFanGradient) Place(Path(GradientPath.Circle, new(0.5, -2, 0.5, 3)), Shape());

        await Assert.That(placed.Pieces.Count).IsBetween(10, 59);
        foreach (var piece in placed.Pieces)
        {
            await At(piece.Outline[0], 200, -100);
        }
    }

    // One side of the box is one piece, and one the focus rectangle reaches shows the first stop alone
    [Test]
    public async Task A_rectangle_is_a_piece_for_each_side()
    {
        var placed = (PlacedFanGradient) Place(Path(GradientPath.Rectangle, new(0.2, 0.4, 0, 0.1)), Shape());

        await Assert.That(placed.Pieces.Count).IsEqualTo(4);
        var (top, right, bottom, left) = (placed.Pieces[0], placed.Pieces[1], placed.Pieces[2], placed.Pieces[3]);
        await Assert.That((top.Start.Y, top.End.Y)).IsEqualTo((140d, 100d));
        await Assert.That((bottom.Start.Y, bottom.End.Y)).IsEqualTo((190d, 200d));
        await Assert.That((left.Start.X, left.End.X)).IsEqualTo((140d, 100d));
        await Assert.That(right.Start.X).IsGreaterThan(300);
    }

    // A triangle's three edges, each straight across from the focus
    [Test]
    public async Task An_outline_is_a_piece_for_each_edge()
    {
        var placed = (PlacedFanGradient) Place(Path(GradientPath.Outline, GradientBox.Centre), Shape([(0.5, 0), (1, 1), (0, 1)]));

        await Assert.That(placed.Pieces.Count).IsEqualTo(3);
        await At(placed.Pieces[1].Start, 200, 150);
        await At(placed.Pieces[1].End, 200, 200);
    }

    [Test]
    public async Task An_ellipses_outline_is_a_circle_stretched()
    {
        var ellipse = ShapePainters.Shape(100, 100, 200, 100, preset: PresetShape.Ellipse);
        var placed = (PlacedRadialGradient) Place(Path(GradientPath.Outline, corner), ellipse);

        await Assert.That((placed.Shape.M11, placed.Shape.M22)).IsEqualTo((100f, 50f));
        await Assert.That((placed.Shape.M31, placed.Shape.M32)).IsEqualTo((200f, 150f));
    }

    // A quarter turn and a mirroring carry the focus with the shape, and a gradient that does not turn stays
    // level over the bounds of the shape as it stands: 100 by 200 about the same middle
    [Test]
    [Arguments(90, false, true, 230, 110)]
    [Arguments(0, true, true, 240, 120)]
    [Arguments(90, false, false, 180, 90)]
    public async Task A_gradient_turns_with_its_shape_or_stays_level(double rotation, bool flip, bool turns, double x, double y)
    {
        var gradient = Path(GradientPath.Circle, corner) with
        {
            TurnsWithShape = turns
        };

        var placed = (PlacedRadialGradient) Place(gradient, Shape(rotation: rotation, flip: flip));

        await At(placed.Focus, x, y);
        await At(placed.Centre, 200, 150);
    }

    // For a format that turns the shape and its fill as one: the same place once turned
    [Test]
    [Arguments(true)]
    [Arguments(false)]
    public async Task Unturned_is_the_same_before_the_turn(bool turns)
    {
        var gradient = Path(GradientPath.Circle, corner) with
        {
            TurnsWithShape = turns
        };
        var shape = Shape(rotation: 30);

        var before = (PlacedRadialGradient) GradientPlacement.Of(gradient, shape, 100, 100, 200, 100, unturned: true);
        var after = (PlacedRadialGradient) Place(gradient, shape);
        var turned = (PlacedRadialGradient) before.Transformed(GradientPlacement.Turn(shape, 100, 100, 200, 100));

        await At(turned.Focus, after.Focus.X, after.Focus.Y);
        await At(turned.Centre, after.Centre.X, after.Centre.Y);
    }

    // Each part of a shape painted in several takes its share of the gradient of the whole. A cube's face
    // runs through to the cube's edges, and a can's body out to its own rim
    [Test]
    [Arguments(false, 4)]
    [Arguments(true, 3)]
    public async Task A_part_of_a_shape_shares_the_wholes_gradient(bool ownEdges, int pieces)
    {
        var shape = new FloatingShapeElement
        {
            WidthPoints = 200,
            HeightPoints = 100,
            Gradient = Path(GradientPath.Outline, GradientBox.Centre),
            Subpaths = [[(0, 0), (1, 0), (1, 1), (0, 1)]],
            Layers = [new([[(0, 0), (1, 0), (0, 1)]], Filled: true, Stroked: false, HasOwnEdges: ownEdges)]
        };

        // The part's long side goes through the focus, so it has two edges the gradient runs out to
        var placed = (PlacedFanGradient) Place(shape.Gradient!, shape.Parts().Single());

        await Assert.That(placed.Pieces.Count).IsEqualTo(ownEdges ? pieces - 1 : pieces);
        await At(placed.Pieces[0].Start, 200, 150);
    }
}
