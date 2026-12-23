/// <summary>
/// Where a linear gradient starts and ends in its box. The expected lengths and angles are fitted to
/// PowerPoint 16's export of a black-to-white gradient in a 220 by 110pt box (2026-12-24).
/// </summary>
public class GradientAxisTests
{
    [Test]
    [Arguments(0, false, 0, 220)]
    [Arguments(30, false, 30, 245.5)]
    [Arguments(45, false, 45, 233.3)]
    [Arguments(90, false, 90, 110)]
    [Arguments(135, false, 135, 233.3)]
    [Arguments(30, true, 49.1, 227.2)]
    [Arguments(45, true, 63.4, 196.8)]
    [Arguments(210, false, -150, 245.5)]
    public async Task Axis_reaches_the_boxs_corners(double direction, bool scaled, double angle, double length)
    {
        var gradient = new GradientFill
        {
            StartColorHex = "000000",
            EndColorHex = "FFFFFF",
            DirectionDegrees = direction,
            Scaled = scaled
        };

        var (start, end) = gradient.Axis(10, 20, 220, 110);

        var across = end.X - start.X;
        var down = end.Y - start.Y;
        await Assert.That(Math.Atan2(down, across) * 180 / Math.PI).IsEqualTo(angle).Within(0.1);
        await Assert.That(Math.Sqrt(across * across + down * down)).IsEqualTo(length).Within(0.1);
        await Assert.That((start.X + end.X) / 2).IsEqualTo(120).Within(1e-9);
        await Assert.That((start.Y + end.Y) / 2).IsEqualTo(75).Within(1e-9);
    }
}
