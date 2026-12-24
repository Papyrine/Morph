/// <summary>
/// A Word document's charts are read as the model a sheet's charts use (<see cref="ChartReader"/>) and composed
/// at layout (<see cref="ChartComposer"/>): an inline chart is a run whose line carries it, an anchored one a
/// float at its anchor's position. chart_column_line and chart_anchored were authored for this, with Word's
/// renders as their references.
/// </summary>
public class WordChartTests
{
    static ParsedDocument Parse(string scenario) =>
        new DocumentParser().Parse(ProjectFiles.ProjectDirectory + "Inputs" + "word" + scenario + "input.docx");

    [Test]
    public async Task An_inline_chart_is_a_run_carrying_its_model()
    {
        var charts = Parse("chart_column_line").Elements.Paragraphs()
            .Runs()
            .Where(_ => _.InlineChart != null)
            .ToList();

        await Assert.That(charts.Count).IsEqualTo(2);
        var column = charts[0].InlineChart!;
        await Assert.That(column.Kind).IsEqualTo(ChartKind.Bar);
        await Assert.That(column.Title!.Runs.Single().Text).IsEqualTo("Quarterly Sales");
        await Assert.That(column.Series.Select(_ => _.Name ?? "")).IsEquivalentTo(["North", "South"]);
        await Assert.That(column.Legend!.Position).IsEqualTo(ChartLegendPosition.Bottom);
        await Assert.That(charts[0].InlineImageWidthPoints).IsEqualTo(432).Within(0.01);
        await Assert.That(charts[1].InlineChart!.Kind).IsEqualTo(ChartKind.Line);
    }

    [Test]
    public async Task An_inline_chart_is_composed_into_its_box_on_the_line()
    {
        var document = Parse("chart_column_line");
        var laidOut = new Fragmenter(LayoutTestFonts.Measurer, document.Compatibility)
            .Layout(document.Elements, document.PageSettings);
        var boxes = laidOut.Pages[0].Items.OfType<PlacedLine>().SelectMany(_ => _.Images).Where(_ => _.Composed != null).ToList();

        await Assert.That(boxes.Count).IsEqualTo(2);
        foreach (var box in boxes)
        {
            // Everything drawn stands inside the chart's box, and its text includes the title.
            await Assert.That(box.Composed!
                .All(_ => _.X >= box.X - 0.5f &&
                          _.X + _.Width <= box.X + box.Width + 0.5f)).IsTrue();
            await Assert.That(box.Composed!.OfType<PlacedLine>()
                .Any(_ => _.Runs.Any(_ => _.Text is "Quarterly Sales" or "Web Traffic"))).IsTrue();
        }
    }

    // A legend across the foot of a Word chart is a box 4.1pt taller than its line at each edge
    // (_probe_legend): the column chart's legend line ends 4.1pt above the chart's 5pt padding.
    [Test]
    public async Task A_bottom_legend_stands_in_its_box_above_the_padding()
    {
        var document = Parse("chart_column_line");
        var laidOut = new Fragmenter(LayoutTestFonts.Measurer, document.Compatibility)
            .Layout(document.Elements, document.PageSettings);
        var column = laidOut.Pages[0].Items.OfType<PlacedLine>().SelectMany(_ => _.Images).First(_ => _.Composed != null);
        var legend = column.Composed!.OfType<PlacedLine>().First(_ => _.Runs.Any(_ => _.Text == "North"));

        await Assert.That(legend.Y + legend.Height).IsEqualTo(column.Y + column.Height - 5 - 4.1f).Within(0.5f);
    }

    // A Word chart's legend key is 0.549 of its legend's size, its text drawn 0.275 of it after the
    // key less 0.38pt (_probe_legsz, _probe_leg10/20/30): the column chart's 10pt legend keys North
    // with a 5.49pt square 2.37pt short of the text.
    [Test]
    public async Task A_legend_key_and_its_gap_scale_with_the_legend()
    {
        var document = Parse("chart_column_line");
        var laidOut = new Fragmenter(LayoutTestFonts.Measurer, document.Compatibility)
            .Layout(document.Elements, document.PageSettings);
        var column = laidOut.Pages[0].Items.OfType<PlacedLine>().SelectMany(_ => _.Images).First(_ => _.Composed != null);
        var legend = column.Composed!.OfType<PlacedLine>().First(_ => _.Runs.Any(_ => _.Text == "North"));
        var key = column.Composed!.OfType<PlacedShape>()
            .Where(_ => _.Y >= legend.Y && _.Y + _.Height <= legend.Y + legend.Height && _.X + _.Width <= legend.X + 0.01f)
            .MaxBy(_ => _.X)!;

        await Assert.That((double) key.Width).IsEqualTo(5.49).Within(0.01);
        await Assert.That((double) (legend.X - key.X - key.Width)).IsEqualTo(2.37).Within(0.01);
    }

    // A legend across a Word chart leads with its swatch-to-text gap and 1.51pt more, and centres the
    // whole (_probe_leg10/20/30): the column chart's 10pt legend, from North's swatch to the end of
    // "South", stands half of that 4.26pt lead right of the chart's centre, less the 0.19 its text is
    // drawn before its place.
    [Test]
    public async Task A_legend_across_the_chart_is_centred_with_a_gap_before_its_first_swatch()
    {
        var document = Parse("chart_column_line");
        var laidOut = new Fragmenter(LayoutTestFonts.Measurer, document.Compatibility)
            .Layout(document.Elements, document.PageSettings);
        var column = laidOut.Pages[0].Items.OfType<PlacedLine>().SelectMany(_ => _.Images).First(_ => _.Composed != null);
        var north = column.Composed!.OfType<PlacedLine>().First(_ => _.Runs.Any(_ => _.Text == "North"));
        var south = column.Composed!.OfType<PlacedLine>().First(_ => _.Runs.Any(_ => _.Text == "South"));
        var key = column.Composed!.OfType<PlacedShape>()
            .Where(_ => _.Y >= north.Y && _.Y + _.Height <= north.Y + north.Height && _.X + _.Width <= north.X + 0.01f)
            .MaxBy(_ => _.X)!;
        var end = south.Runs[^1].X + south.Runs[^1].Width;

        // The placed run is the drawn text, about 0.14pt wider than the width the composer centred.
        await Assert.That((double) ((key.X + end) / 2 - (column.X + column.Width / 2))).IsEqualTo(2.08).Within(0.2);
    }

    [Test]
    public async Task An_anchored_chart_floats_at_its_anchor()
    {
        var chart = Parse("chart_anchored").Elements.OfType<FloatingChartElement>().Single();

        await Assert.That(chart.Chart.Horizontal).IsTrue();
        await Assert.That(chart.HorizontalAnchor).IsEqualTo(HorizontalAnchor.Page);
        await Assert.That(chart.HorizontalPositionPoints).IsEqualTo(108).Within(0.01);
        await Assert.That(chart.VerticalPositionPoints).IsEqualTo(216).Within(0.01);
        await Assert.That(chart.WidthPoints).IsEqualTo(396).Within(0.01);
    }
}
