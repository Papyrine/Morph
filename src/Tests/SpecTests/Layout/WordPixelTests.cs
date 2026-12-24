using static PixelProbe;

/// <summary>
/// The pixel of Word's 120-dpi grid that a line of text starts on (<see cref="WordPixel"/>), read off
/// Word's XPS (2026-12-24) with indents, right indents and page margins stepped a twip at a time: a pixel
/// is 12 of them.
/// </summary>
public class WordPixelTests
{
    /// <summary>What is exactly half way goes up from pixels 0, 2 and 3 of every five, and down from 1 and 4.</summary>
    [Test]
    [Arguments(0, 1)]
    [Arguments(1, 1)]
    [Arguments(2, 3)]
    [Arguments(3, 4)]
    [Arguments(4, 4)]
    [Arguments(94, 94)]
    [Arguments(100, 101)]
    [Arguments(-1, -1)]
    public async Task HalfWay_GoesByThePixel(int pixel, int expected)
    {
        await Assert.That(WordPixel.Nearest((pixel + 0.5) * 0.6) / 0.6).IsEqualTo(expected).Within(0.0001);

        // A twip either side of it is not half way
        await Assert.That(WordPixel.Nearest((pixel + 0.5) * 0.6 - 0.05) / 0.6).IsEqualTo(pixel).Within(0.0001);
        await Assert.That(WordPixel.Nearest((pixel + 0.5) * 0.6 + 0.05) / 0.6).IsEqualTo(pixel + 1).Within(0.0001);
    }

    [Test]
    [Arguments("left", 720, 180)]
    [Arguments("left", 725, 180)]
    [Arguments("left", 726, 181)]
    [Arguments("left", 738, 181)]
    [Arguments("left", 739, 182)]
    public async Task ALine_StartsOnAPixel(string side, int indent, double pixel) =>
        await Assert.That(Texts(15, Line("L", $"""<w:ind w:{side}="{indent}"/>"""))).IsEquivalentTo([pixel]);

    /// <summary>A right-aligned line ends on a whole pixel, so it starts one less its own width from one.</summary>
    [Test]
    public async Task ARightAlignedLine_EndsOnAPixel()
    {
        var starts = new[] {720, 725, 726, 738, 739}.Select(Start).ToArray();

        // The right edge is pixel 900 less 60 to 61.6, and goes from 840 to 839 at the half and on to 838
        await Assert.That(starts.Select(_ => starts[0] - _)).IsEquivalentTo([0d, 0, 1, 1, 2]);

        static double Start(int indent) =>
            Texts(12, Line("R", $"""<w:ind w:right="{indent}"/><w:jc w:val="right"/>"""))[0];
    }

    /// <summary>
    /// A centred line has a whole number of pixels before it, half those left over in a room whose two ends
    /// are on whole pixels: moving the left end a pixel moves the text at every other one.
    /// </summary>
    [Test]
    public async Task ACentredLine_LeavesTheOddPixelAtItsRight()
    {
        var starts = Enumerable.Range(0, 8)
            .Select(_ => Texts(15, Line("C", $"""<w:ind w:left="{720 + _ * 12}"/><w:jc w:val="center"/>"""))[0])
            .ToArray();
        var steps = starts.Zip(starts.Skip(1), (before, after) => after - before).ToArray();

        await Assert.That(starts.All(_ => _ == Math.Round(_))).IsTrue();
        await Assert.That(steps.Distinct().Order()).IsEquivalentTo([0d, 1d]);
        await Assert.That(steps.Zip(steps.Skip(1), (before, after) => before + after).Distinct()).IsEquivalentTo([1d]);
    }

    /// <summary>A 2cm page margin is 94.5 pixels, and its text starts at 94.</summary>
    [Test]
    public async Task APageMargin_IsPutOnAPixel() =>
        await Assert.That(Texts(15, Line("T"), margin: 1134)).IsEquivalentTo([94d]);

    /// <summary>A slide's and a workbook's text stays where its box says.</summary>
    [Test]
    public async Task OnlyAWordPage_IsOnTheGrid()
    {
        await Assert.That(new CompatibilitySettings().DrawsOnWordPixels).IsTrue();
        await Assert.That(new CompatibilitySettings {UsesSlideLinePitch = true}.DrawsOnWordPixels).IsFalse();
        await Assert.That(new CompatibilitySettings {DrawsAtLinearAdvances = true}.DrawsOnWordPixels).IsFalse();
    }
}
