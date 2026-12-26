/// <summary>
/// Inline drawings as Word draws them, each rule read off Word's XPS: a line that declares no cap ends
/// flat, an inline line reserves its effect edges as a picture does, and a turned group turns about the
/// centre of its extent.
/// </summary>
public class InlineDrawingRulesTests
{
    static IEnumerable<Run> Runs(string scenario)
    {
        var path = ProjectFiles.ProjectDirectory + "Inputs" + "word" + scenario + "input.docx";
        using var stream = File.OpenRead(path);
        var document = new DocumentParser().Parse(stream);
        return Paragraphs(document.Elements).SelectMany(_ => _.Runs);
    }

    static IEnumerable<ParagraphElement> Paragraphs(IEnumerable<DocumentElement> elements)
    {
        foreach (var element in elements)
        {
            switch (element)
            {
                case ParagraphElement paragraph:
                    yield return paragraph;
                    break;
                case TableElement table:
                    foreach (var paragraph in Paragraphs(table.Rows.SelectMany(_ => _.Cells).SelectMany(_ => _.Content)))
                    {
                        yield return paragraph;
                    }

                    break;
            }
        }
    }

    // newsletters/07's 5pt rule under its subtitle declares no cap, and Word strokes it from 41.4 to
    // 131.6pt, its extent's 90.2, flat at both ends.
    [Test]
    public async Task A_line_that_declares_no_cap_ends_flat()
    {
        var rule = Runs(Path.Combine("newsletters", "07")).First(_ => _.InlineShapeGroup?.Shapes.SingleOrDefault()?.Geometry == GroupShapeGeometry.Line);
        var line = rule.InlineShapeGroup!.Shapes.Single();

        await Assert.That(line.SquareCap).IsFalse();
        await Assert.That(line.RoundCap).IsFalse();
        await Assert.That(rule.InlineImageWidthPoints).IsEqualTo(1145540 / 12700.0).Within(1e-6);
    }

    // The connector lines of Word's arrow icons declare cap="sq", and keep it.
    [Test]
    public async Task A_line_that_declares_a_square_cap_keeps_it() =>
        await Assert.That(Runs("inline_shape_arrows")
                .SelectMany(_ => _.InlineShapeGroup?.Shapes ?? [])
                .Where(_ => _.Geometry == GroupShapeGeometry.Line)
                .All(_ => _.SquareCap))
            .IsTrue();

    // The same rule reserves its effect edges (1.5pt above, 3pt below) about its extent, which has no
    // height, as a picture does: Word centres it 3pt over the baseline.
    [Test]
    public async Task An_inline_line_reserves_its_effect_edges()
    {
        var rule = Runs(Path.Combine("newsletters", "07")).First(_ => _.InlineShapeGroup?.Shapes.SingleOrDefault()?.Geometry == GroupShapeGeometry.Line);

        await Assert.That(rule.InlineImageHeightPoints).IsEqualTo(0);
        await Assert.That(rule.InlineImageEffectExtent!.Top).IsEqualTo(19050 / 12700.0).Within(1e-6);
        await Assert.That(rule.InlineImageEffectExtent.Bottom).IsEqualTo(38100 / 12700.0).Within(1e-6);
    }

    // inline_group_rotation's dessert group, turned 200°, has 7.3pt of effect edge right and below and
    // none left or above: it turns about its extent's centre, short of its box's.
    [Test]
    public async Task A_turned_group_turns_about_its_extents_centre()
    {
        var group = Runs("inline_group_rotation")
            .Select(_ => _.InlineShapeGroup)
            .Single(_ => _ != null && Math.Abs(_.RotationDegrees - 200) < 0.01)!;

        await Assert.That(group.PivotX).IsEqualTo(1393190 / 2.0 / (1393190 + 92710)).Within(1e-9);
        await Assert.That(group.PivotY).IsEqualTo(1336040 / 2.0 / (1336040 + 92710)).Within(1e-9);
    }
}
