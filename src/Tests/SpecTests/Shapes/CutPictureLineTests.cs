/// <summary>
/// Where the line round a picture that is cut to an outline runs (<see cref="CutPictureLine"/>), on a picture 100
/// points wide and 200 high with a line of 8. What is expected of each is what Word 16 wrote in its XPS for such a
/// picture (2026-12-28).
/// </summary>
public class CutPictureLineTests
{
    static readonly IReadOnlyList<(double X, double Y)> box = [(0, 0), (1, 0), (1, 1), (0, 1), (0, 0)];
    static readonly IReadOnlyList<(double X, double Y)> star = [(0.5, 0), (0.794, 0.905), (0.024, 0.345), (0.976, 0.345), (0.206, 0.905)];

    // Moved out of what is shown, into a hole as well, which is one however it is wound. Dashes begin at the top left
    // of each, and go clockwise round the outside
    [Test]
    [Arguments(false)]
    [Arguments(true)]
    public async Task ALine_IsMovedOutOfThePicture(bool isReversed)
    {
        IReadOnlyList<(double X, double Y)> hole = [(0.25, 0.25), (0.75, 0.25), (0.75, 0.75), (0.25, 0.75)];
        var contours = Contours([box, isReversed ? [.. hole.Reverse()] : hole]);

        await Assert.That(contours).IsEquivalentTo(
            [
                "-4 -4, 104 -4, 104 204, -4 204",
                "29 54, 29 146, 71 146, 71 54"
            ]);
    }

    // A path that crosses itself covers what it goes round an odd number of times
    [Test]
    public async Task AStar_IsLinedRoundItsPointsAndRoundItsMiddle()
    {
        var contours = Contours([star]);

        await Assert.That(contours.Select(_ => _.Split(',').Length)).IsEquivalentTo([10, 5]);
    }

    [Test]
    public async Task ABowTie_IsLinedAsOne()
    {
        var contours = Contours([[(0, 0), (1, 1), (1, 0), (0, 1)]]);

        await Assert.That(contours.Single().Split(',')).Count().IsEqualTo(6);
    }

    // Which has nothing in it to be outside of
    [Test]
    public async Task AnOpenPath_IsLinedAllRound()
    {
        var open = new ShapeLayer([[(0, 0.5), (1, 0.5)]], Filled: true, Stroked: true, Open: true);

        await Assert.That(Contours([], open)).IsEquivalentTo(["0 96, 100 96, 100 104, 0 104"]);
    }

    [Test]
    public async Task EachPath_HasALineOfItsOwn()
    {
        var contours = Contours(
            [],
            new([[(0, 0), (0.5, 0), (0.5, 1), (0, 1)]], Filled: true, Stroked: true),
            new([[(0.5, 0), (1, 0), (1, 1), (0.5, 1)]], Filled: true, Stroked: true),
            new([[(0.25, 0), (0.75, 0), (0.75, 1)]], Filled: true, Stroked: false));

        await Assert.That(contours).IsEquivalentTo(
            [
                "-4 -4, 54 -4, 54 204, -4 204",
                "46 -4, 104 -4, 104 204, 46 204"
            ]);
    }

    // The inner lines of a can, a cube and a bevel, and any path of a freeform with extrusionOk="false"
    [Test]
    public async Task APathNoEffectGoesBy_IsLinedAlongItsMiddle()
    {
        var centred = new ShapeLayer([[(0, 0), (1, 0), (1, 1)]], Filled: false, Stroked: true, LineCentred: true);

        await Assert.That(Contours([], centred)).IsEquivalentTo(["0 0, 100 0, 100 200"]);
    }

    // A bevelled picture's line lies where it says
    [Test]
    public async Task ACentredLine_IsLeftOnTheCut()
    {
        var line = CutPictureLine.Of(100, 200, new(8, "000000", 1, ImageOutlinePlacement.Centred), false, [box], null);

        await Assert.That(line.Subpaths![0]).IsSameReferenceAs(box);
        await Assert.That(line.Layers).IsNull();
    }

    [Test]
    [Arguments(false)]
    [Arguments(true)]
    public async Task APictureCutToNoContours_IsLinedRoundItsBox(bool isEllipse)
    {
        var line = CutPictureLine.Of(100, 200, new(8, "000000", 1), isEllipse, null, null, 30, true);

        await Assert.That(line.Preset).IsEqualTo(isEllipse ? PresetShape.Ellipse : PresetShape.Rect);
        await Assert.That((line.HorizontalPositionPoints, line.VerticalPositionPoints, line.WidthPoints, line.HeightPoints)).IsEqualTo((-4, -4, 108, 208));
        await Assert.That((line.RotationDegrees, line.FlipHorizontal, line.FlipVertical)).IsEqualTo((30, true, false));
        await Assert.That(line.Subpaths).IsNull();
    }

    // Where a shape's own dashes begin at its left
    [Test]
    public async Task TheDashesOfAnEllipse_BeginAtItsTop()
    {
        var line = CutPictureLine.Of(100, 200, new(8, "000000", 1, Dashes: [4, 3]), true, null, null);

        await Assert.That(line.LineDashPattern).IsEquivalentTo([4d, 3d]);
        await Assert.That(line.Subpaths![0][0]).IsEqualTo((0.5, 0));
        await Assert.That(line.Subpaths[0][1].X).IsGreaterThan(0.5);
    }

    static List<string> Contours(IReadOnlyList<IReadOnlyList<(double X, double Y)>> cut, params IReadOnlyList<ShapeLayer> layers)
    {
        // Pointed whatever the line's join
        var line = CutPictureLine.Of(100, 200, new(8, "000000", 1), false, cut, layers.Count == 0 ? null : layers);
        return [.. line.Layers!.SelectMany(_ => _.Subpaths).Select(Points)];
    }

    static string Points(IReadOnlyList<(double X, double Y)> contour) =>
        string.Join(", ", contour.Select(_ => string.Create(CultureInfo.InvariantCulture, $"{_.X * 100:0.##} {_.Y * 200:0.##}")));
}
