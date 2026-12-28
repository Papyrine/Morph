/// <summary>
/// The edge of what crossing contours cover by the even-odd rule (<see cref="EvenOddOutline"/>).
/// </summary>
public class EvenOddOutlineTests
{
    static List<string> Of(params IReadOnlyList<IReadOnlyList<(double X, double Y)>> contours) =>
        [.. EvenOddOutline.Of(contours).Select(Points)];

    // From its topmost point, then its leftmost, so the same contour reads the same wherever it began
    static string Points(IReadOnlyList<(double X, double Y)> contour)
    {
        var first = contour.Index().MinBy(_ => (_.Item.Y, _.Item.X)).Index;
        return string.Join(", ", contour.Skip(first).Concat(contour.Take(first)).Select(_ => string.Create(CultureInfo.InvariantCulture, $"{_.X:0.##} {_.Y:0.##}")));
    }

    // Clockwise down the page, whichever way it was drawn
    [Test]
    [Arguments(false)]
    [Arguments(true)]
    public async Task ABox_IsItsOwnEdge(bool isReversed)
    {
        IReadOnlyList<(double X, double Y)> box = [(0, 0), (10, 0), (10, 10), (0, 10)];

        await Assert.That(Of(isReversed ? [.. box.Reverse()] : box)).IsEquivalentTo(["0 0, 10 0, 10 10, 0 10"]);
    }

    // The hole the other way round
    [Test]
    public async Task ABoxWithinAnother_IsAHole() =>
        await Assert.That(Of(
                [(0, 0), (10, 0), (10, 10), (0, 10)],
                [(2, 2), (8, 2), (8, 8), (2, 8)]))
            .IsEquivalentTo(["0 0, 10 0, 10 10, 0 10", "2 2, 2 8, 8 8, 8 2"]);

    // What both cover is empty, and one edge goes round all that is left
    [Test]
    public async Task BoxesThatOverlap_LeaveWhatBothCoverEmpty()
    {
        var edges = Of(
            [(0, 0), (6, 0), (6, 6), (0, 6)],
            [(4, 4), (10, 4), (10, 10), (4, 10)]);

        await Assert.That(Area(edges)).IsEqualTo(36 + 36 - 2 * 4).Within(0.001);
        await Assert.That(edges).Contains("0 0, 6 0, 6 4, 10 4, 10 10, 4 10, 4 6, 0 6");
        await Assert.That(edges).Contains("4 4, 4 6, 6 6, 6 4");
    }

    // A side two boxes share parts nothing from anything
    [Test]
    public async Task BoxesSideBySide_AreOne() =>
        await Assert.That(Area(Of(
                [(0, 0), (5, 0), (5, 10), (0, 10)],
                [(5, 0), (10, 0), (10, 10), (5, 10)])))
            .IsEqualTo(100).Within(0.001);

    // Five points and an empty middle, drawn in one stroke
    [Test]
    public async Task AStar_IsItsPointsRoundItsMiddle()
    {
        var edges = Of([(50, 0), (79.4, 90.5), (2.4, 34.5), (97.6, 34.5), (20.6, 90.5)]);

        await Assert.That(edges.Select(_ => _.Split(',').Length)).IsEquivalentTo([10, 5]);
    }

    [Test]
    public async Task ABowTie_IsOneContour()
    {
        var edges = Of([(0, 0), (10, 10), (10, 0), (0, 10)]);

        await Assert.That(edges.Single().Split(',').Length).IsEqualTo(6);
        await Assert.That(Area(edges)).IsEqualTo(50).Within(0.001);
    }

    static double Area(List<string> contours) =>
        contours.Sum(contour =>
        {
            var points = contour
                .Split(", ")
                .Select(_ => _.Split(' ').Select(number => double.Parse(number, CultureInfo.InvariantCulture)).ToArray())
                .ToList();
            return points
                .Select((point, index) => (From: point, To: points[(index + 1) % points.Count]))
                .Sum(_ => _.From[0] * _.To[1] - _.To[0] * _.From[1]) / 2;
        });
}
