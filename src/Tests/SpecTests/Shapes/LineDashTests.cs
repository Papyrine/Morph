/// <summary>
/// The dashes a DrawingML line says it has (<see cref="LineDashReader"/>), in multiples of its width, as Word 16
/// writes them in its XPS (2026-12-28).
/// </summary>
public class LineDashTests
{
    static IReadOnlyList<double>? Dashes(string dash, string cap = "") =>
        ShapeFiles.Shape(
                ShapeFiles.Word,
                $"""<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:ln w="50800" {cap}>{ShapeFiles.Solid("000000")}{dash}</a:ln>""")
            .LineDashPattern;

    static string Custom(params ReadOnlySpan<(string Dash, string Gap)> stops)
    {
        var builder = new StringBuilder("<a:custDash>");
        foreach (var (dash, gap) in stops)
        {
            builder.Append(CultureInfo.InvariantCulture, $"""<a:ds d="{dash}" sp="{gap}"/>""");
        }

        return builder.Append("</a:custDash>").ToString();
    }

    [Test]
    [Arguments("dash", new[] {4d, 3})]
    [Arguments("sysDot", new[] {1d, 1})]
    [Arguments("lgDashDot", new[] {8d, 3, 1, 3})]
    public async Task APreset_HasItsOwnDashes(string preset, double[] expected) =>
        await Assert.That(Dashes($"""<a:prstDash val="{preset}"/>""")).IsEquivalentTo(expected);

    // A round end is within the dash, where a painter puts it past the dash's length
    [Test]
    [Arguments("dash", new[] {3d, 4})]
    [Arguments("sysDot", new[] {0d, 2})]
    public async Task ARoundCap_IsWithinItsDash(string preset, double[] expected) =>
        await Assert.That(Dashes($"""<a:prstDash val="{preset}"/>""", """cap="rnd" """)).IsEquivalentTo(expected);

    // A square cap is that of the line's two ends
    [Test]
    public async Task ASquareCap_LeavesTheDashes() =>
        await Assert.That(Dashes("""<a:prstDash val="dash"/>""", """cap="sq" """)).IsEquivalentTo([4d, 3d]);

    [Test]
    public async Task ACustomDash_HasTheLengthsItsStopsSay()
    {
        await Assert.That(Dashes(Custom(("300000", "100000"), ("100000", "200000")))).IsEquivalentTo([3d, 1d, 1d, 2d]);
        await Assert.That(Dashes(Custom(("300%", "100%")))).IsEquivalentTo([3d, 1d]);
    }

    [Test]
    public async Task ADashThatSaysNothing_IsAWholeLine()
    {
        await Assert.That(Dashes("")).IsNull();
        await Assert.That(Dashes("""<a:prstDash val="solid"/>""")).IsNull();
        await Assert.That(Dashes(Custom())).IsNull();
        await Assert.That(Dashes(Custom(("0", "0")))).IsNull();
        await Assert.That(Dashes(Custom(("-100000", "100000")))).IsNull();
    }
}
