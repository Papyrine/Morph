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
