/// <summary>
/// Draws a <see cref="ChartModel"/> into its box as placed shapes and laid-out label paragraphs — the
/// items every painter already draws, so a chart needs nothing of its own downstream.
///
/// What it draws, in paint order: the chart area's fill and border, the plot area's fill, the value
/// axis's gridlines, the bars, areas, lines, markers or slices, the axis lines, the tick labels, the data
/// labels, the legend and the title. A scatter chart scales both of its axes as values; a radar chart
/// lays its categories round a circle, with the value axis's gridlines drawn as a web.
///
/// The plot box is the manual layout's when the chart has one (<c>layoutTarget="inner"</c> is the box
/// the axes span; otherwise the box their labels are taken off). Without one it is the chart less the
/// title, the legend, a margin (<see cref="plotMargin"/>), and the widest value or category label beside
/// the axis that carries it. A value axis scales itself as PowerPoint's does (see
/// <see cref="ChartScale.Automatic"/>), unless it fixes its own minimum, maximum or unit.
/// </summary>
sealed partial class ChartComposer(
    CanonicalParagraphMeasurer measurer,
    Func<IReadOnlyList<DocumentElement>, float, float, float, float, CellVerticalAlignment, IReadOnlyList<PlacedItem>> layoutText)
{
    // Where Word and PowerPoint stand a plot inside the chart, or inside what its title and its legend
    // leave of it: 11pt from every side, whatever its kind and the chart's size. An axis's labels come
    // out of those 11, to 6.5pt from the side they stand along and 6 from the foot, and one that hangs half
    // over the end of its axis comes to 5. Probed in both (2026-12-24), which agree to 0.25pt, over charts
    // of 840 by 460, 420 by 230 and 300 by 460 with their text at 12 to 48pt.
    const float plotMargin = 11f;
    const float besideMargin = 6.5f;
    const float underMargin = 6f;
    const float overhangMargin = 5f;

    // How much smaller than life the chart is drawn, which its margins shrink with
    float shrunk = 1f;

    // The space Excel leaves between a label and what it labels, at the chart's own scale.
    float labelGap = 4f;

    // The chart's own box, which its data labels are kept inside
    (float X, float Y, float Width, float Height) bounds;

    // How far an axis's labels stand from the plot: beside it 0.925 of their size, under it 0.632 and half
    // a point. Read off Word 16's PDFs (2026-12-24) with the labels at 12 and 24pt, exact at both, after
    // PowerPoint's pictures of chart-scatter's slide at 8, 12 and 24pt had given 0.95 and 0.63.
    static float Beside(ChartTextStyle style) => (float) (0.925 * style.SizePoints);

    float Under(ChartTextStyle style) => (float) (0.632 * style.SizePoints) + 0.5f * shrunk;

    // The top of a line that stands beside a tick or a legend's key, whose middle is here. Its baseline is
    // higher than centring the line there puts it, by 0.27 of what the face's ascent and descent have over
    // its size less a quarter of a point: read off Word 16's PDFs (2026-12-24) in fourteen faces, within
    // 0.01em in all of them, and at 12 to 48pt.
    float BesideMiddle(float middle, float lineHeight, ChartTextStyle style)
    {
        var cell = Cell(style);
        return middle + cell / 2 - lineHeight - 0.27f * (cell - (float) style.SizePoints) + 0.26f * shrunk;
    }

    // What the face's own ascent and descent come to
    float Cell(ChartTextStyle style) =>
        measurer.CellPoints(style.FontFamily, style.SizePoints, style.Bold, style.Italic);

    /// <summary>
    /// The chart in its box. <paramref name="scale"/> shrinks its text, rules and spacing with a sheet
    /// printed smaller than life (<see cref="FloatingChartElement.Scale"/>).
    /// </summary>
    public List<PlacedItem> Compose(ChartModel chart, float x, float y, float width, float height, double scale = 1)
    {
        var items = new List<PlacedItem>();
        if (width <= 0 || height <= 0)
        {
            return items;
        }

        chart = Scaled(chart, scale);
        shrunk = (float) scale;
        labelGap = 4f * shrunk;
        bounds = (x, y, width, height);

        if (chart.Area.Fill != null || chart.Area.Line != null)
        {
            items.Add(Rectangle(x, y, width, height, chart.Area.Fill, chart.Area.Line));
        }

        // What the title and the legend leave of the chart
        var room = (X: x, Y: y, Width: width, Height: height);

        // The title is drawn last, over the plot, as Word layers it: business-plans/12's "SWOT" sits in its
        // doughnut's hole, which the plot, laid out over the whole chart, would otherwise paint over. With a
        // manual layout it stands where that puts its box's top-left, and without one it heads the chart. The
        // plot goes below where it would head it either way, unless it overlays the plot (PowerPoint 16,
        // 2026-12-24).
        var titleItems = new List<PlacedItem>();
        if (chart.Title is { } title)
        {
            var block = TitleBlock.Of(measurer, title, title.Rotation ?? 0, titleLine * width, height / 2, shrunk);
            var (left, top) = (x + (width - block.Across) / 2, y + TitleBlock.Edge * shrunk);
            if (title.Layout is { } at)
            {
                (left, top) = (x + (float) at.X * width, y + (float) at.Y * height);
            }

            titleItems.AddRange(Title(block, left, top));
            if (!title.Overlay)
            {
                var band = block.Down + TitleBlock.Margins * shrunk;
                room = (x, y + band, width, height - band);
            }
        }

        if (chart.Legend is { } legend)
        {
            room = Legend(chart, legend, room, items);
        }

        var margin = plotMargin * shrunk;
        var inner = (X: room.X + margin, Y: room.Y + margin, Width: room.Width - 2 * margin, Height: room.Height - 2 * margin);

        if (chart.Kind is ChartKind.Pie or ChartKind.Doughnut)
        {
            var box = chart.PlotLayout is { } manual ? Absolute(manual, x, y, width, height) : inner;
            if (chart is {Kind: ChartKind.Pie, View3D: not null})
            {
                Pie3D(chart, box, items);
            }
            else if (chart.OfPie is {SecondPlot.Count: > 0} split)
            {
                OfPie(chart, split, box, items);
            }
            else
            {
                if (chart.PlotLayout == null &&
                    KeepsRoomForLabels(chart))
                {
                    var (across, down) = (room.Width / 16, room.Height / 16);
                    box = (box.X + across, box.Y + down, box.Width - 2 * across, box.Height - 2 * down);
                }

                Pie(chart, box, x, y, width, height, items);
            }

            items.AddRange(titleItems);
            return items;
        }

        if (chart is {Kind: ChartKind.Surface, View3D: null})
        {
            Contour(chart, inner, x, y, width, height, items);
            items.AddRange(titleItems);
            return items;
        }

        if (chart.View3D != null)
        {
            Plot3D(chart, inner, x, y, width, height, items);
            items.AddRange(titleItems);
            return items;
        }

        if (chart.Kind == ChartKind.Radar)
        {
            var box = chart.PlotLayout is { } manual ? Absolute(manual, x, y, width, height) : inner;
            Radar(chart, box, items);
            items.AddRange(titleItems);
            return items;
        }

        if (chart.Kind is ChartKind.Scatter or ChartKind.Bubble)
        {
            Scatter(chart, inner, x, y, width, height, items);
            items.AddRange(titleItems);
            return items;
        }

        Plot(chart, inner, x, y, width, height, items);
        items.AddRange(titleItems);
        return items;
    }

    // How much of the chart a title's lines take along it before they wrap
    const float titleLine = 0.8f;

    // A title with its box's top-left at a place, turned about its middle
    IReadOnlyList<PlacedItem> Title(TitleBlock block, float left, float top)
    {
        var (sine, cosine) = ((float, float)) Math.SinCos(block.Rotation * Math.PI / 180);
        var x = left + (block.Across - block.Width) / 2 + block.Hang * cosine;
        var y = top + (block.Down - block.Height) / 2 + block.Hang * sine;
        var items = layoutText([Paragraph(block.Runs, block.Alignment)], x, y, block.Width, block.Height, CellVerticalAlignment.Center);
        if (block.Rotation == 0)
        {
            return items;
        }

        return [new PlacedRotatedGroup(x, y, block.Width, block.Height, items, block.Rotation)];
    }

    // A bar, area or line plot whose series stack, and whether they stack to 100%.
    static bool Stacked(ChartModel plot) =>
        plot is
        {
            Grouping: not ChartGrouping.Clustered,
            Kind: ChartKind.Bar or ChartKind.Area or ChartKind.Line
        };

    static bool Percent(ChartModel plot) =>
        Stacked(plot) &&
        plot.Grouping == ChartGrouping.PercentStacked;

    // How far an axis's labels come out of the margin its plot stands in: beside the plot, under it, and
    // hanging over the end of an axis. A plot whose box the chart's layout gives has none to come out of.
    (float Beside, float Under, float Over) LabelMargins(ChartModel chart)
    {
        if (chart.PlotLayout != null)
        {
            return default;
        }

        return ((plotMargin - besideMargin) * shrunk, (plotMargin - underMargin) * shrunk, (plotMargin - overhangMargin) * shrunk);
    }

    // A bar, line, area or stock chart, with any plots a combination chart lays over it: every plot
    // shares the category axis, and each is scaled by the primary value axis at the plot's left or, when
    // it is on the secondary one, by that axis at its right.
    void Plot(ChartModel chart, (float X, float Y, float Width, float Height) inner, float chartX, float chartY, float chartWidth, float chartHeight, List<PlacedItem> items)
    {
        var secondaryAxis = chart.Overlays.FirstOrDefault(_ => _.Secondary)?.ValueAxis;
        List<ChartModel> plots =
        [
            .. chart.Overlays
                .Prepend(chart)
                .Select(_ => Measurable(_, _.Secondary ? secondaryAxis : chart.ValueAxis))
        ];
        var categoryCount = plots.Max(_ => Math.Max(_.Categories.Count, _.Series.Max(series => series.Values.Count)));
        if (categoryCount == 0)
        {
            return;
        }

        var valueAxis = chart.ValueAxis;
        var primaryPlots = plots.Where(_ => !_.Secondary).ToList();
        var percent = primaryPlots.All(Percent);
        var valueStyle = valueAxis?.Text ?? chart.Text;
        var valueFormat = AxisFormat(valueAxis, percent ? "0%" : chart.Series[0].FormatCode);
        var horizontal = chart is
        {
            Horizontal: true,
            Kind: ChartKind.Bar
        };

        var categoryAxis = chart.CategoryAxis;
        var valueNames = Names(valueAxis, categoryAxis, !horizontal);
        var secondaryNames = Names(secondaryAxis, categoryAxis, !horizontal);
        var categoryNames = Names(categoryAxis, valueAxis, horizontal);
        var categoryBand = Taken(categoryNames);

        // The axes' box: a manual inner layout is it; otherwise the labels come off the box.
        var plot = chart.PlotLayout is { } manual ? Absolute(manual, chartX, chartY, chartWidth, chartHeight) : inner;
        var acrossRoom = plot.Width - (chart.PlotLayout == null ? categoryBand : 0);
        var values = horizontal
            ? ScaleAcross(acrossRoom, valueStyle, _ => AxisScale(primaryPlots, categoryCount, valueAxis, _))
            : AxisScale(primaryPlots, categoryCount, valueAxis, StepsDown(inner.Height - categoryBand, valueStyle));
        var ticks = values.Ticks();
        var valueLabels = ticks.ConvertAll(_ => TickText(chart, valueAxis, _, valueFormat));

        var secondaryPlots = plots.Where(_ => _.Secondary).ToList();
        var secondaryPercent = secondaryPlots.Count > 0 && secondaryPlots.All(Percent);
        var secondaryStyle = secondaryAxis?.Text ?? chart.Text;
        var secondaryFormat = AxisFormat(secondaryAxis, secondaryPercent ? "0%" : secondaryPlots.FirstOrDefault()?.Series[0].FormatCode);
        var secondary = horizontal
            ? ScaleAcross(acrossRoom, secondaryStyle, _ => AxisScale(secondaryPlots, categoryCount, secondaryAxis, _))
            : AxisScale(secondaryPlots, categoryCount, secondaryAxis, StepsDown(inner.Height - categoryBand, secondaryStyle));
        var secondaryTicks = secondaryPlots.Count > 0 ? secondary.Ticks() : [];
        var secondaryLabels = secondaryTicks.ConvertAll(_ => TickText(chart, secondaryAxis, _, secondaryFormat));
        var showSecondaryLabels = secondaryAxis is {Deleted: false, ShowLabels: true} &&
                                  secondaryLabels.Count > 0;

        var showValueLabels = valueAxis is {Deleted: false, ShowLabels: true};
        var showCategoryLabels = categoryAxis is not {Deleted: true} &&
                                 categoryAxis?.ShowLabels != false;
        var categoryStyle = categoryAxis?.Text ?? chart.Text;

        // A category's point stands mid-band, or on the band's ticks when the value axis crosses between
        // categories (an area chart's points run edge to edge).
        var onTicks = chart.PointsOnTicks &&
                      categoryCount > 1;

        // Where along the plot an axis that crosses the categories stands: before the first, past the last, or
        // before the one it names, or on that one's point
        double Crossed(ChartAxis? axis)
        {
            var at = axis switch
            {
                {CrossesAt: { } category} => Math.Clamp((category - 1) / (onTicks ? categoryCount - 1 : categoryCount), 0, 1),
                {Crosses: ChartCrossing.Maximum} => 1,
                _ => 0
            };
            return categoryAxis?.Reversed == true ? 1 - at : at;
        }

        var valuePlace = Placed(valueAxis, categoryAxis, Crossed(valueAxis));
        var secondaryPlace = Placed(secondaryAxis, categoryAxis, Crossed(secondaryAxis));
        var categoryPlace = Placed(categoryAxis, valueAxis, values.Fraction(values.Crossing(categoryAxis)));
        var categoryLabels = Labels(showCategoryLabels && !horizontal ? chart.AxisCategories : [], categoryAxis, categoryStyle, categoryPlace.Beyond, chart.CategoryLevels.Count == 0);
        var sideLabels = new SideLabels(measurer, showCategoryLabels && horizontal ? chart.AxisCategories : [], categoryAxis, categoryStyle, LineHeight("0", categoryStyle), categoryPlace.Beyond);
        var tiers = new CategoryTiers(
            measurer,
            showCategoryLabels ? chart.CategoryLevels : [],
            categoryCount,
            horizontal,
            categoryStyle,
            LineHeight("0", categoryStyle),
            horizontal ? Beside(categoryStyle) : Under(categoryStyle),
            shrunk);

        // How far the innermost names reach from their axis, and how far every level's do
        float NamesAcross() =>
            tiers.Inner(
                horizontal
                    ? Across(sideLabels, categoryStyle)
                    : showCategoryLabels ? Math.Max(LineHeight("0", categoryStyle), categoryLabels.Depth) + Under(categoryStyle) : 0);

        float CategoryAcross() => NamesAcross() + tiers.Depth;

        // The tiers beside a plot so high, or under one so wide, that has no less than a tenth of the chart left
        void FitTiers(float length)
        {
            var (chartLength, taken) = horizontal
                ? (chartWidth, Across(sideLabels, categoryStyle))
                : (chartHeight, LineHeight("0", categoryStyle) + Under(categoryStyle));
            tiers.Fit(length / categoryCount, chartLength, 0.9f * chartLength - taken);
        }

        // How far along the plot a category stands, of its whole length
        double Place(int category)
        {
            var slot = categoryAxis?.Reversed == true ? categoryCount - 1 - category : category;
            return onTicks ? (double) slot / (categoryCount - 1) : (slot + 0.5) / categoryCount;
        }

        // The same down the plot, for categories that run up it
        double Down(int category) =>
            ((categoryAxis?.Reversed == true ? category : categoryCount - 1 - category) + 0.5) / categoryCount;

        // A secondary axis at the same end as the primary one stands a point and a half past its labels
        var valueAcross = Across(showValueLabels, !horizontal, valueLabels, valueStyle);
        var secondaryAcross = Across(showSecondaryLabels, !horizontal, secondaryLabels, secondaryStyle);
        var stacked = valueAcross > 0 &&
                      (valuePlace.Before && secondaryPlace.Before || valuePlace.After && secondaryPlace.After);
        var outside = stacked ? valueAcross + 1.5f * shrunk : 0;

        // The names of two axes at one end stand past each other, the primary one's inmost
        var valueBand = Taken(valueNames);
        var secondaryBand = Taken(secondaryNames);
        var further = valueNames.Beyond == secondaryNames.Beyond ? secondaryBand : 0;
        if (!chart.PlotLayoutIsInner || chart.PlotLayout == null)
        {
            var margins = LabelMargins(chart);
            var boxed = chart.PlotLayout != null;

            // Several levels of names come as near the chart's edge as an axis's title does
            var categoryMargin = tiers.Any && !boxed
                ? (plotMargin - CategoryTiers.Edge) * shrunk
                : horizontal ? margins.Beside : margins.Under;
            var valueMargin = horizontal ? margins.Under : margins.Beside;
            var valueRoom = horizontal ? plot.Height : plot.Width;
            var valueEnds = Yield(default, secondaryPlace, secondaryAcross > 0 ? outside + secondaryAcross : 0, valueMargin, valueRoom, boxed);
            valueEnds = Yield(valueEnds, valuePlace, valueAcross, valueMargin, valueRoom, boxed);
            if (!boxed)
            {
                valueEnds = Yield(valueEnds, valueNames, valueBand + further, valuePlace, valueAcross, valueMargin);
                valueEnds = Yield(valueEnds, secondaryNames, secondaryBand + (further > 0 ? valueBand : 0), secondaryPlace, secondaryAcross > 0 ? outside + secondaryAcross : 0, valueMargin);
            }

            // Half a label overhangs each end of the axis that carries them along its length, and as long a one
            // as it would be in no units
            List<string> Whole(ChartAxis? axis, List<double> marks, string format) =>
                marks.ConvertAll(_ => TickText(chart, axis == null ? null : axis with { Unit = 1 }, _, format));

            var halves = Overhang(showValueLabels, !horizontal, Whole(valueAxis, ticks, valueFormat), valueStyle, valueAxis, margins.Over);
            var secondaryHalves = Overhang(showSecondaryLabels, !horizontal, Whole(secondaryAxis, secondaryTicks, secondaryFormat), secondaryStyle, secondaryAxis, margins.Over);
            var overhang = (Math.Max(halves.Before, secondaryHalves.Before), Math.Max(halves.After, secondaryHalves.After));
            if (horizontal)
            {
                // The names have half of what the plot is wide with no more than the value labels past its ends,
                // a point and a half inside a box of the layout's own
                var half = (plot.Width - (boxed ? 3 * shrunk : categoryBand) - overhang.Item1 - overhang.Item2) / 2;
                var (top, bottom) = SettleBeside(sideLabels, plot.Height, valueEnds.After, valueEnds.Before, margins.Over, half, categoryCount, Down);
                FitTiers(plot.Height - top - bottom);
                var categoryAcross = CategoryAcross();
                var (left, right) = Yield(overhang, categoryPlace, categoryAcross, categoryMargin, plot.Width, boxed);
                if (!boxed)
                {
                    (left, right) = Yield((left, right), categoryNames, categoryBand, categoryPlace, categoryAcross, categoryMargin);
                }

                plot = (plot.X + left, plot.Y + top, plot.Width - left - right, plot.Height - bottom - top);
            }
            else
            {
                // Points on the ticks put the last category's label on the plot's right edge, half of it
                // past the plot, which keeps it clear of the legend: chart-area's "1/09/2002" ends 21px
                // short of the legend in PowerPoint's export, where the plot ran on to the legend's gap
                // and the label under the legend's keys
                // and the first's on its left edge, where the plot stands in by the larger of that half and
                // the value labels' room: chart-area's "1/05/2002" (65px) centres on a plot edge 32px in from
                // the value labels' left in PowerPoint's export, where those labels and their gap take 30
                FitTiers(plot.Width - valueEnds.Before - valueEnds.After);
                var (left, right) = Settle(
                    categoryLabels,
                    plot.Width,
                    valueEnds.Before,
                    valueEnds.After,
                    (categoryPlace.Beyond
                        ? bounds.Y + bounds.Height / 2 - plot.Y + margins.Under - Over(categoryStyle)
                        : HalfUnder(plot.Y + plot.Height + margins.Under, Under(categoryStyle))) -
                    (boxed ? 0 : categoryBand) -
                    tiers.Depth,
                    onTicks ? categoryCount - 1 : categoryCount,
                    Place);
                FitTiers(plot.Width - left - right);
                var categoryAcross = CategoryAcross();
                var (bottom, top) = Yield(overhang, categoryPlace, categoryAcross, categoryMargin, plot.Height, boxed);
                if (!boxed)
                {
                    (bottom, top) = Yield((bottom, top), categoryNames, categoryBand, categoryPlace, categoryAcross, categoryMargin);
                }

                plot = (plot.X + left, plot.Y + top, plot.Width - left - right, plot.Height - bottom - top);
            }
        }
        else if (horizontal)
        {
            // In a box of the layout's own they have what is left of the chart
            var axis = plot.X + (float) categoryPlace.Labels * plot.Width;
            sideLabels.Fit(plot.Height / categoryCount, (categoryPlace.Beyond ? bounds.X + bounds.Width - axis : axis - bounds.X) - Beside(categoryStyle));
            FitTiers(plot.Height);

            // Several levels of names push the plot in until they are inside the chart (PowerPoint 16, 2026-12-25)
            if (tiers.Any && categoryPlace.Before)
            {
                var past = Math.Clamp(bounds.X + CategoryAcross() - plot.X, 0, plot.Width / 2);
                plot = plot with {X = plot.X + past, Width = plot.Width - past};
            }
        }
        else
        {
            plot = FitBeyond(categoryLabels, categoryPlace, onTicks ? categoryCount - 1 : categoryCount, plot, Under(categoryStyle));
            FitTiers(plot.Width);
        }

        if (plot.Width <= 0 || plot.Height <= 0)
        {
            return;
        }

        if (horizontal)
        {
            (values, ticks, valueLabels) = Thinned(values, ticks, valueLabels, valueAxis, valueStyle, plot.Width);
            (secondary, secondaryTicks, secondaryLabels) = Thinned(secondary, secondaryTicks, secondaryLabels, secondaryAxis, secondaryStyle, plot.Width);
        }

        if (chart.Plot.Fill != null || chart.Plot.Line != null)
        {
            items.Add(Rectangle(plot.X, plot.Y, plot.Width, plot.Height, chart.Plot.Fill, chart.Plot.Line));
        }

        // The page coordinate of a value on a scale: x when the bars run across, y when they stand up.
        float Reached(ChartScale scale, double value)
        {
            var along = (float) scale.Fraction(value);
            return horizontal ? plot.X + along * plot.Width : plot.Y + plot.Height - along * plot.Height;
        }

        float ValueAt(double value) => Reached(values, value);

        float SecondaryAt(double value) => Reached(secondary, value);

        // Gridlines, at every tick across the plot.
        if (valueAxis?.MajorGridlines is { } gridlines)
        {
            foreach (var tick in ticks)
            {
                var at = ValueAt(tick);
                items.Add(horizontal
                    ? Rule(at, plot.Y, at, plot.Y + plot.Height, gridlines)
                    : Rule(plot.X, at, plot.X + plot.Width, at, gridlines));
            }
        }

        // Categories run from the axis origin: up the plot when the bars run across, unless reversed.
        var band = (horizontal ? plot.Height : plot.Width) / categoryCount;
        var categoryReversed = categoryAxis?.Reversed == true;

        float BandStart(int category)
        {
            var slot = categoryReversed != horizontal ? categoryCount - 1 - category : category;
            if (horizontal)
            {
                return plot.Y + slot * band;
            }

            return plot.X + slot * band;
        }

        // Where a category's point stands along the category axis
        var pitch = onTicks ? plot.Width / (categoryCount - 1) : band;

        float Along(int category)
        {
            if (!onTicks)
            {
                return BandStart(category) + band / 2;
            }

            var slot = categoryReversed ? categoryCount - 1 - category : category;
            return plot.X + slot * pitch;
        }

        // Each plot in the order the plot area lists them, so a combination chart's lines stand over its
        // columns; every data label goes over all of them.
        var dataLabels = new List<PlacedItem>();
        foreach (var layer in plots)
        {
            Func<double, float> at = layer.Secondary ? SecondaryAt : ValueAt;
            var origin = (layer.Secondary ? secondary : values).Crossing(layer.CategoryAxis);
            switch (layer.Kind)
            {
                case ChartKind.Bar:
                    Bars(layer, categoryCount, band, Stacked(layer), Percent(layer), BandStart, at, horizontal, origin, plot, items, dataLabels);
                    break;
                case ChartKind.Area:
                    Areas(layer, categoryCount, Stacked(layer), Percent(layer), Along, at, origin, plot, items, dataLabels);
                    break;
                case ChartKind.Stock:
                    Stock(layer, categoryCount, band, Along, at, plot, items, dataLabels);
                    break;
                default:
                    Lines(layer, categoryCount, Along, at, horizontal, plot, items, dataLabels);
                    break;
            }
        }

        items.AddRange(dataLabels);

        // Axis lines, a secondary one past the labels of the primary where they share an end
        var shift = secondaryPlace.Before ? -outside : outside;
        if (categoryAxis is {Deleted: false, Line: { } categoryLine})
        {
            items.Add(AxisLine(plot, horizontal, categoryPlace.Line, categoryLine));
        }

        if (valueAxis is {Deleted: false, Line: { } valueLine})
        {
            items.Add(AxisLine(plot, !horizontal, valuePlace.Line, valueLine));
        }

        if (secondaryAxis is {Deleted: false, Line: { } secondaryLine})
        {
            items.Add(AxisLine(plot, !horizontal, secondaryPlace.Line, secondaryLine, shift));
        }

        if (showSecondaryLabels)
        {
            TickLabels(plot, !horizontal, secondaryPlace, secondary, secondaryTicks, secondaryLabels, secondaryStyle, items, shift);
        }

        if (showValueLabels)
        {
            TickLabels(plot, !horizontal, valuePlace, values, ticks, valueLabels, valueStyle, items);
        }

        if (horizontal)
        {
            LabelsBeside(sideLabels, categoryStyle, _ => BandStart(_) + band / 2, plot.X + (float) categoryPlace.Labels * plot.Width, items);
        }

        // An upright label has the whole length of axis that is its own to be centred in
        (float X, float Width) Own(int category)
        {
            var start = onTicks ? Along(category) - pitch / 2 : BandStart(category);
            return (start - (categoryLabels.Step - 1) * pitch / 2, categoryLabels.Step * pitch);
        }

        var margin = plotMargin * shrunk;
        var room = (inner.X - margin, inner.Y - margin, inner.Width + 2 * margin, inner.Height + 2 * margin);
        AxisNameItems(valueNames, valuePlace, valueAcross, further, plot, room, chart.PlotLayout != null, items);
        AxisNameItems(secondaryNames, secondaryPlace, secondaryAcross > 0 ? outside + secondaryAcross : 0, 0, plot, room, chart.PlotLayout != null, items);
        AxisNameItems(
            categoryNames,
            categoryPlace,
            CategoryAcross(),
            0,
            plot,
            room,
            chart.PlotLayout != null,
            items);

        var from = plot.Y + (float) (1 - categoryPlace.Labels) * plot.Height;
        items.AddRange(LabelItems(categoryLabels, categoryStyle, Along, categoryPlace.Beyond ? from - Over(categoryStyle) : from + Under(categoryStyle), Own));
        TierItems(tiers, categoryPlace, categoryStyle, NamesAcross(), horizontal ? sideLabels.Step : categoryLabels.Step, categoryCount, categoryAxis, horizontal, plot, items);
    }

    // The labels under a plot, to be settled into the room there is for them.
    CategoryLabels Labels(IReadOnlyList<string> texts, ChartAxis? axis, ChartTextStyle style, bool over = false, bool slants = true) =>
        new(measurer, texts, axis, style, LineHeight("0", style))
        {
            Over = over,
            Slants = slants
        };

    // The room labels have under a plot whose foot could be as low as this: PowerPoint 16 never gives more
    // than the lower half of the chart to them (names of 25 words and more, 2026-12-24).
    float HalfUnder(float foot, float gap) =>
        foot - gap - bounds.Y - bounds.Height / 2;

    // Settles the labels of an axis whose plot's box the chart's layout gives, and gives the box that leaves
    // them their room. One inside the plot has the room to the chart's edge and moves nothing.
    (float X, float Y, float Width, float Height) FitBeyond(CategoryLabels labels, AxisPlace place, int span, (float X, float Y, float Width, float Height) plot, float gap)
    {
        var pitch = plot.Width / span;
        if (place.Before)
        {
            plot.Height -= FitUnder(labels, pitch, plot, gap);
            return plot;
        }

        var from = plot.Y + (float) (1 - place.Labels) * plot.Height;
        var half = bounds.Height / 2 - gap;
        var room = place.Beyond ? from - bounds.Y - gap : bounds.Y + bounds.Height - from - gap;
        labels.Fit(pitch, room, place.After ? half : Math.Min(room, half));
        if (place.After && labels.Wrapped)
        {
            var lowered = Math.Clamp(labels.Depth - room, 0, plot.Height / 2);
            return (plot.X, plot.Y + lowered, plot.Width, plot.Height - lowered);
        }

        return plot;
    }

    // Settles the labels under a plot whose box the chart's layout gives, and says how far its foot has to
    // rise for them. In PowerPoint 16 upright labels of several lines push the foot up until they are inside
    // the chart, and turned ones lose what does not fit in the room there is ("Northern Territory sales 0"
    // under five columns and "Telecommunications 0" under twelve, in boxes 0.65 to 0.85 of the chart high,
    // 2026-12-24).
    float FitUnder(CategoryLabels labels, float pitch, (float X, float Y, float Width, float Height) plot, float gap)
    {
        var end = bounds.Y + bounds.Height;
        var room = end - plot.Y - plot.Height - gap;
        labels.Fit(pitch, room, HalfUnder(end, gap));
        return labels.Wrapped ? Math.Clamp(labels.Depth - room, 0, plot.Height / 2) : 0;
    }

    // Settles the labels under a plot as wide as it could be less what is taken at each end, a number of
    // categories to that width, and gives what is taken once the labels keep inside it too. Taking more
    // leaves the labels less, so they are settled again, which is soon steady. Once turned they stay as they
    // are, and take what they need themselves rather than what they would have upright (PowerPoint 16,
    // 2026-12-24).
    static (float Left, float Right) Settle(CategoryLabels labels, float width, float left, float right, float room, double span, Func<int, double> place)
    {
        var taken = (left, right);
        for (var pass = 0;; pass++)
        {
            labels.Fit((float) ((width - left - right) / span), room);
            if (labels.Rotation != 0)
            {
                return labels.Overhang(width, taken.left, taken.right, place);
            }

            var grown = labels.Overhang(width, left, right, place);
            if (grown == (left, right) ||
                pass == 4)
            {
                return (left, right);
            }

            (left, right) = grown;
        }
    }

    // The same for the names up the side of a plot so high, less what is taken at its top and its foot. Upright ones
    // pass neither, and turned ones stay as they are set first. A slanted one is worked out from where its category
    // would stand on an axis that comes as near the chart's ends as a value's label does (PowerPoint 16, 2026-12-24).
    static (float Top, float Bottom) SettleBeside(SideLabels labels, float height, float top, float bottom, float margin, float room, int count, Func<int, double> place)
    {
        labels.Fit((height - top - bottom) / count, room);
        return labels.Turned?.Overhang(height, top, bottom, place, height + 2 * margin) ?? (top, bottom);
    }

    // The labels under a plot, or over it, each hung under the middle of its category or stood on it, a gap
    // from its axis. An upright one is centred in the box its category gives it, or else in one of its own width.
    IEnumerable<PlacedItem> LabelItems(CategoryLabels labels, ChartTextStyle style, Func<int, float> middle, float edge, Func<int, (float X, float Width)>? box = null) =>
        labels.Drawn.SelectMany(label =>
        {
            var centre = middle(label.Category);
            if (labels.Rotation == 0)
            {
                var width = Math.Min(label.Width + 2, labels.Room);
                var (left, across) = box?.Invoke(label.Category) ?? (centre - width / 2, width);
                return Label(label.Text, style, left, labels.Over ? edge - label.Height : edge, across, label.Height, TextAlignment.Center);
            }

            var (x, y) = labels.Middle(label, centre, edge);
            x -= label.Width / 2;
            y -= label.Height / 2;
            return [new PlacedRotatedGroup(x, y, label.Width, label.Height, Label(label.Text, style, x, y, label.Width, label.Height, TextAlignment.Center), labels.Rotation)];
        });

    // How many categories there are to a label where they run up the side of a plot: as many as keep a line
    // clear of the next, unless the axis says.
    static int LabelStep(ChartAxis? axis, float line, float band, int categoryCount) =>
        Math.Clamp(axis?.LabelSkip ?? (int) Math.Min(Math.Ceiling(line / band), categoryCount), 1, categoryCount);

    // The scale of a value axis over the plots measured against it
    static ChartScale AxisScale(IReadOnlyList<ChartModel> plots, int categoryCount, ChartAxis? axis, double most, ChartPadding padding = ChartPadding.Far)
    {
        var reached = plots.SelectMany(_ => Reached(_, categoryCount)).DefaultIfEmpty(0).ToList();
        if (axis?.LogBase != null)
        {
            return ChartScale.Powers(reached.Where(_ => _ > 0).DefaultIfEmpty(0).Min(), reached.Max(), axis, most);
        }

        return ChartScale.Automatic(reached.Min(), reached.Max(), axis, most, padding, shares: plots.Count > 0 && plots.All(Percent));
    }

    // The most steps an automatic axis takes up a chart whose title and legend leave its plot and its labels
    // this much inside their margins: two fewer than the lines of its labels that would fill it. A box of the
    // plot's own makes no difference, however low. PowerPoint 16 (2026-12-24), exact to 0.1pt of height in
    // seven faces at 6 to 48pt.
    double StepsDown(double height, ChartTextStyle style) =>
        Steps(height / LineHeight("0", style) - 2);

    // The most it takes across one, or across the plot's own box: a step for every seven and a half noughts,
    // whatever the names up its side take
    double StepsAcross(double width, ChartTextStyle style) =>
        Steps(width / (7.5 * TextWidth("0", style)));

    // The scale of an axis across a chart, in no more steps than that, nor than its numbers leave room for: nine
    // eighths of the longest to a step, and 0.6 of it more. They count as they are, whatever the axis's format
    // or its units make of them, so what these make long can run together. PowerPoint 16 (2026-12-24), numbers of
    // 5 to 9 digits and seven formats at 12pt in 13 widths of chart from 160 to 640pt. A logarithmic one's are not
    // counted, so the powers up to 100000000 run together in a chart 400 to 520pt wide.
    ChartScale ScaleAcross(double width, ChartTextStyle style, Func<double, ChartScale> scaled)
    {
        var most = StepsAcross(width, style);
        while (true)
        {
            var scale = scaled(most);
            if (scale.Logarithmic)
            {
                return scale;
            }

            var ticks = scale.Ticks();
            var longest = LongestNumber(ticks, style);
            if (longest <= 0)
            {
                return scale;
            }

            var fitting = Steps((width - 0.6 * longest) / (1.125 * longest));
            if (ticks.Count - 1 <= fitting ||
                fitting >= most)
            {
                return scale;
            }

            most = fitting;
        }
    }

    float LongestNumber(List<double> ticks, ChartTextStyle style) =>
        ticks.Select(_ => TextWidth(General(_), style)).DefaultIfEmpty(0).Max();

    // That is before the names up its side have taken theirs. Where the plot these leave has less to a step than
    // the longest number is wide, only every second tick is drawn, and between the same ends. One up a chart keeps
    // them all, however near its labels come. PowerPoint 16 (2026-12-24): steps of 0.98 of a number and less are
    // doubled, and of 1.005 and more are not, in 128 charts of 200 to 560pt.
    (ChartScale Scale, List<double> Ticks, List<string> Labels) Thinned(ChartScale scale, List<double> ticks, List<string> labels, ChartAxis? axis, ChartTextStyle style, float width)
    {
        if (axis?.MajorUnit != null ||
            scale.Logarithmic ||
            ticks.Count < 3)
        {
            return (scale, ticks, labels);
        }

        var every = (int) Math.Clamp(Math.Ceiling(LongestNumber(ticks, style) * (ticks.Count - 1) / width - 1e-6), 1, ticks.Count - 1);
        return (scale with { Step = scale.Step * every }, [.. ticks.Where((_, index) => index % every == 0)], [.. labels.Where((_, index) => index % every == 0)]);
    }

    static double Steps(double fitting) =>
        Math.Max(Math.Floor(fitting + 1e-6), 1);

    // The plot as an axis can place it: on a logarithmic one, what is nothing or less has no place, and
    // leaves a gap. What stacks is placed by its totals, not its values.
    static ChartModel Measurable(ChartModel plot, ChartAxis? axis)
    {
        if (axis?.LogBase == null || Stacked(plot))
        {
            return plot;
        }

        return plot with
        {
            Blanks = plot.Blanks == ChartBlanks.Zero ? ChartBlanks.Gap : plot.Blanks,
            Series =
            [
                .. plot.Series.Select(_ => _ with
                {
                    Values = [.. _.Values.Select(value => value > 0 ? value : null)]
                })
            ]
        };
    }

    // A series' shapes, cut at the plot's edge where an axis's fixed bounds, or a thick stroke along the
    // axis, take them past it; one wholly outside is left out. PowerPoint 16 cuts bars, lines, areas and
    // bubbles alike, their outlines with them (probed 2026-12-24).
    static void AddClipped(List<PlacedItem> items, List<PlacedShape> shapes, (float X, float Y, float Width, float Height) plot)
    {
        const float tolerance = 0.02f;
        var right = plot.X + plot.Width;
        var bottom = plot.Y + plot.Height;
        var shown = new List<PlacedShape>();
        var cut = false;
        foreach (var shape in shapes)
        {
            var stroke = shape.Shape.LineColorHex == null ? 0 : (float) ShapeStroke.WidthPoints(shape.Shape.LineWidthPoints) / 2;
            var from = (X: shape.X - stroke, Y: shape.Y - stroke);
            var to = (X: shape.X + shape.Width + stroke, Y: shape.Y + shape.Height + stroke);
            if (from.X < plot.X - tolerance ||
                from.Y < plot.Y - tolerance ||
                to.X > right + tolerance ||
                to.Y > bottom + tolerance)
            {
                if (to.X <= plot.X + tolerance ||
                    to.Y <= plot.Y + tolerance ||
                    from.X >= right - tolerance ||
                    from.Y >= bottom - tolerance)
                {
                    continue;
                }

                cut = true;
            }

            shown.Add(shape);
        }

        if (cut)
        {
            items.Add(new PlacedClipGroup(plot.X, plot.Y, plot.Width, plot.Height, shown));
        }
        else
        {
            items.AddRange(shown);
        }
    }

    void Bars(
        ChartModel chart,
        int categoryCount,
        float band,
        bool stacked,
        bool percent,
        Func<int, float> bandStart,
        Func<double, float> valueAt,
        bool horizontal,
        double baseline,
        (float X, float Y, float Width, float Height) plot,
        List<PlacedItem> items,
        List<PlacedItem> labels)
    {
        var bars = new List<PlacedShape>();

        // A category's band holds its bars and one gap: n bars overlapping by `overlap` of a bar, and a gap
        // of `gap` bars split either side.
        var slots = stacked ? 1 : chart.Series.Count;
        var overlap = stacked ? 1 : Math.Clamp(chart.OverlapPercent / 100, -1, 1);
        var gap = Math.Max(0, chart.GapWidthPercent / 100);
        var barWidth = (float) (band / (slots - (slots - 1) * overlap + gap));

        // Which way along the page the values grow
        var onward = valueAt(1e300) > valueAt(baseline);

        // A bar's label: past its end, just inside it, in the middle of the bar or at its foot, the places of
        // a bar that hangs down being the same turned over
        void Label(ChartSeries series, int category, ChartDataLabels look, string text, double from, double to, float across, string place)
        {
            var labelWidth = TextWidth(text, look.Text) + 2;
            var labelHeight = LineHeight(text, look.Text);
            var size = horizontal ? labelWidth : labelHeight;
            var start = valueAt(from);
            var end = valueAt(to);
            var outward = to >= from == onward;
            var (at, after) = place switch
            {
                "ctr" => ((start + end) / 2 - size / 2, (bool?) null),
                "inEnd" => outward ? (end - labelGap - size, false) : (end + labelGap, true),
                "inBase" => outward ? (start + labelGap, true) : (start - labelGap - size, false),
                _ => outward ? (end + labelGap, true) : (end - labelGap - size, false)
            };
            var moved = Moved(series, category);
            labels.AddRange(horizontal
                ? DataLabel(
                    text,
                    look.Text,
                    at + moved.X,
                    across + barWidth / 2 - labelHeight / 2 + moved.Y,
                    labelWidth,
                    labelHeight,
                    after switch
                    {
                        null => TextAlignment.Center,
                        true => TextAlignment.Left,
                        false => TextAlignment.Right
                    })
                : DataLabel(text, look.Text, across + barWidth / 2 - labelWidth / 2 + moved.X, at + moved.Y, labelWidth, labelHeight, TextAlignment.Center));
        }

        for (var category = 0; category < categoryCount; category++)
        {
            var groupStart = bandStart(category) + (float) (barWidth * gap / 2);
            var total = percent ? chart.Series.Sum(_ => Math.Abs(At(_, category))) : 1;
            double positive = 0;
            double negative = 0;
            for (var index = 0; index < chart.Series.Count; index++)
            {
                var series = chart.Series[index];
                var slot = stacked ? 0 : index;
                var across = groupStart + (float) (slot * barWidth * (1 - overlap));

                // In a horizontal chart the bars of one category stack downward in series order when
                // categories run up the axis, so the first series sits nearest the axis origin.
                if (horizontal &&
                    !stacked)
                {
                    across = groupStart + (float) ((slots - 1 - slot) * barWidth * (1 - overlap));
                }

                if (Drawn(chart, series, category) is not { } raw)
                {
                    // Over the axis, for one whose cell held an error
                    if (series.Unavailable.Contains(category) && series.Labels?.For(category) is {ShowValue: true} missing)
                    {
                        var at = stacked ? positive : baseline;
                        Label(series, category, missing, "#N/A", at, at, across, "outEnd");
                    }

                    continue;
                }

                var value = percent &&
                            total > 0
                    ? raw / total
                    : raw;
                double from;
                double to;
                if (stacked)
                {
                    from = value >= 0 ? positive : negative;
                    to = from + value;
                    if (value >= 0)
                    {
                        positive = to;
                        from = Math.Max(from, baseline);
                    }
                    else
                    {
                        negative = to;
                    }
                }
                else
                {
                    from = baseline;
                    to = value;
                }

                var start = valueAt(from);
                var end = valueAt(to);
                var fill = PointPaint(chart, series, index, category);
                var line = series.Outline(category);
                if (fill != null || line != null)
                {
                    bars.Add(horizontal
                        ? Rectangle(Math.Min(start, end), across, Math.Abs(end - start), barWidth, fill, line)
                        : Rectangle(across, Math.Min(start, end), barWidth, Math.Abs(end - start), fill, line));
                }

                if (PointText(chart, series, category, raw, 0) is var (look, text))
                {
                    var place = look.Position is "ctr" or "inEnd" or "inBase" or "outEnd"
                        ? look.Position
                        : stacked ? "ctr" : "outEnd";
                    Label(series, category, look, text, from, to, across, place);
                }
            }
        }

        AddClipped(items, bars, plot);
    }

    void Lines(ChartModel chart, int categoryCount, Func<int, float> along, Func<double, float> valueAt, bool horizontal, (float X, float Y, float Width, float Height) plot, List<PlacedItem> items, List<PlacedItem> labels)
    {
        var levels = Levels(chart, categoryCount);
        for (var index = 0; index < chart.Series.Count; index++)
        {
            var series = chart.Series[index];
            var points = new List<(float X, float Y)?>();
            for (var category = 0; category < categoryCount; category++)
            {
                if (levels[index][category] is not { } value)
                {
                    points.Add(null);
                    continue;
                }

                var at = along(category);
                points.Add(horizontal ? (valueAt(value), at) : (at, valueAt(value)));
            }

            SeriesLine(chart, series, index, points, false, plot, items);
            PointLabels(chart, series, points, "r", labels);
        }
    }

    // A series' data labels, each against its point where Position (or else the kind's own place) puts it.
    void PointLabels(ChartModel chart, ChartSeries series, IReadOnlyList<(float X, float Y)?> points, string place, List<PlacedItem> labels)
    {
        for (var point = 0; point < points.Count; point++)
        {
            if (points[point] is { } at &&
                Drawn(chart, series, point) is { } value &&
                PointText(chart, series, point, value, 0) is var (look, text))
            {
                var moved = Moved(series, point);
                labels.AddRange(PointLabel(text, look.Text, at.X + moved.X, at.Y + moved.Y, look.Position ?? place));
            }
        }
    }

    // How far a point's label has been dragged from its place, which the file keeps as a part of the chart.
    (float X, float Y) Moved(ChartSeries series, int point)
    {
        if (series.Labels?.Offsets.TryGetValue(point, out var offset) == true)
        {
            return ((float) (offset.X * bounds.Width), (float) (offset.Y * bounds.Height));
        }

        return (0, 0);
    }

    // A label against a point: right or left of it, above or below it, or centred on it (c:dLblPos). A
    // label beside its point starts 8pt off it, and one above or below 4pt, as PowerPoint sets a line's
    // and a scatter's (chart-labels).
    IReadOnlyList<PlacedItem> PointLabel(string text, ChartTextStyle style, float x, float y, string position)
    {
        var width = TextWidth(text, style) + 2;
        var height = LineHeight(text, style);
        var beside = labelGap * 2;
        return position switch
        {
            "l" => DataLabel(text, style, x - beside - width, y - height / 2, width, height, TextAlignment.Right),
            "t" or "outEnd" => DataLabel(text, style, x - width / 2, y - labelGap - height, width, height, TextAlignment.Center),
            "b" or "inBase" => DataLabel(text, style, x - width / 2, y + labelGap, width, height, TextAlignment.Center),
            "ctr" or "inEnd" => DataLabel(text, style, x - width / 2, y - height / 2, width, height, TextAlignment.Center),
            _ => DataLabel(text, style, x + beside, y - height / 2, width, height, TextAlignment.Left)
        };
    }

    // A label set where its point puts it, then moved in to stay 1.5pt inside the chart: PowerPoint keeps
    // the label of a value past the axis's end, at the chart's edge however far out the value lies. The lines
    // of a label of several are centred on each other, whichever side of its point it is.
    IReadOnlyList<PlacedItem> DataLabel(string text, ChartTextStyle style, float x, float y, float width, float height, TextAlignment alignment)
    {
        if (text.Contains('\n'))
        {
            alignment = TextAlignment.Center;
        }

        var inset = 1.5f * shrunk;

        float Inside(float at, float size, float start, float length) =>
            Math.Max(start + inset, Math.Min(at, start + length - inset - size));

        return Label(text, style, Inside(x, width, bounds.X, bounds.Width), Inside(y, height, bounds.Y, bounds.Height), width, height, alignment);
    }

    // A stock chart: each category's high-low line from its highest value to its lowest, then its up-down
    // bar from the first series (the open) to the last (the close) — open where the close is higher,
    // filled where it is lower — then any line or marker the series draw themselves.
    void Stock(ChartModel chart, int categoryCount, float band, Func<int, float> along, Func<double, float> valueAt, (float X, float Y, float Width, float Height) plot, List<PlacedItem> items, List<PlacedItem> labels)
    {
        var shapes = new List<PlacedShape>();
        for (var category = 0; category < categoryCount; category++)
        {
            var values = chart.Series
                .Select(_ => category < _.Values.Count ? _.Values[category] : null)
                .OfType<double>()
                .ToList();
            if (values.Count == 0)
            {
                continue;
            }

            var x = along(category);
            if (chart.HighLowLines is { } highLow)
            {
                shapes.Add(Rule(x, valueAt(values.Max()), x, valueAt(values.Min()), highLow));
            }

            if (chart is {UpDownBars: { } bars, Series.Count: >= 2} &&
                category < chart.Series[0].Values.Count &&
                chart.Series[0].Values[category] is { } open &&
                category < chart.Series[^1].Values.Count &&
                chart.Series[^1].Values[category] is { } close)
            {
                var width = (float) (band / (1 + bars.GapWidthPercent / 100));
                var top = valueAt(Math.Max(open, close));
                var bottom = valueAt(Math.Min(open, close));
                var fill = close >= open ? bars.Up : bars.Down;
                shapes.Add(Rectangle(x - width / 2, top, width, Math.Max(bottom - top, 0.01f), fill.Fill, fill.Line));
            }
        }

        AddClipped(items, shapes, plot);
        Lines(chart, categoryCount, along, valueAt, false, plot, items, labels);
    }

    // The value a point is drawn at: its own, or nothing for a blank in a chart that shows blanks so. Null
    // where nothing is drawn.
    static double? Drawn(ChartModel chart, ChartSeries series, int point)
    {
        if (point >= series.Values.Count)
        {
            return null;
        }

        if (chart.Blanks == ChartBlanks.Zero &&
            !series.Unavailable.Contains(point))
        {
            return series.Values[point] ?? 0;
        }

        return series.Values[point];
    }

    // Whether a line runs on past a point it does not draw, from the one before to the one after, rather
    // than stopping there: past an error always, past a blank where the chart spans them.
    static bool Passed(ChartModel chart, ChartSeries series, int point) =>
        chart.Blanks == ChartBlanks.Span ||
        series.Unavailable.Contains(point);

    // A line, scatter or radar series: its line through the points in turn (a gap breaks it; a radar's
    // closes on its first point), then a marker on each point, over the line. The line is cut at the plot's
    // edge, where it has one, and a marker drawn whole or, for a point outside, not at all.
    static void SeriesLine(ChartModel chart, ChartSeries series, int index, List<(float X, float Y)?> points, bool closed, (float X, float Y, float Width, float Height)? plot, List<PlacedItem> items)
    {
        var color = SeriesColor(chart, series, index);
        if (!series.NoLine)
        {
            var stroke = series.Line ?? new ChartStroke(color, 2.25, 1);
            var path = points
                .Where((_, point) => _ != null || !Passed(chart, series, point))
                .ToList();
            if (closed &&
                path.Count > 0 &&
                points.Count > 2)
            {
                path.Add(path[0]);
            }

            var strokes = new List<PlacedShape>();
            if (series.Smooth)
            {
                Smoothed(path, stroke, strokes);
            }
            else
            {
                for (var point = 1; point < path.Count; point++)
                {
                    if (path[point - 1] is { } from &&
                        path[point] is { } to)
                    {
                        strokes.Add(Rule(from.X, from.Y, to.X, to.Y, stroke));
                    }
                }
            }

            if (plot is { } box)
            {
                AddClipped(items, strokes, box);
            }
            else
            {
                items.AddRange(strokes);
            }
        }

        if (series.Marker is { } marker)
        {
            foreach (var point in points)
            {
                if (point is { } at &&
                    (plot is not { } box || Within(box, at)))
                {
                    items.Add(Marker(marker, at.X, at.Y, color));
                }
            }
        }
    }

    // A smoothed line, a curve to each run of its points with no gap in it
    static void Smoothed(List<(float X, float Y)?> path, ChartStroke stroke, List<PlacedShape> strokes)
    {
        var run = new List<(float X, float Y)>();
        var start = 0;
        for (var index = 0; index <= path.Count; index++)
        {
            if (index < path.Count &&
                path[index] is { } point)
            {
                run.Add(point);
                continue;
            }

            if (run.Count > 1)
            {
                strokes.Add(Trace(SmoothedLine.Curve(run, startsAtGap: start > 0, endsAtGap: index < path.Count), stroke));
            }

            run.Clear();
            start = index + 1;
        }
    }

    // A line through page points, stroked and not closed, in the box that bounds them
    static PlacedShape Trace(List<(float X, float Y)> points, ChartStroke stroke)
    {
        var left = points.Min(_ => _.X);
        var top = points.Min(_ => _.Y);
        var width = Math.Max(points.Max(_ => _.X) - left, 0.01f);
        var height = Math.Max(points.Max(_ => _.Y) - top, 0.01f);
        return new(
            left,
            top,
            width,
            height,
            new()
            {
                WidthPoints = width,
                HeightPoints = height,
                LineColorHex = stroke.ColorHex,
                LineWidthPoints = stroke.WidthPoints,
                LineAlpha = stroke.Alpha,
                RoundCap = stroke.RoundCap,
                OpenOutline = true,
                Subpaths = [[.. points.Select(_ => ((double) (_.X - left) / width, (double) (_.Y - top) / height))]]
            });
    }

    static bool Within((float X, float Y, float Width, float Height) box, (float X, float Y) point)
    {
        const float tolerance = 0.02f;
        return point.X >= box.X - tolerance &&
               point.X <= box.X + box.Width + tolerance &&
               point.Y >= box.Y - tolerance &&
               point.Y <= box.Y + box.Height + tolerance;
    }

    // An area chart's series, each a polygon from its line down to the axis, or to the series under it
    // when stacked. Later series paint over earlier ones, as Office draws them.
    // A label stands in the middle of its series' band at each point, between the band's top and its
    // bottom, as PowerPoint centres an area's labels (chart-labels-area-radar).
    void Areas(ChartModel chart, int categoryCount, bool stacked, bool percent, Func<int, float> along, Func<double, float> valueAt, double baseline, (float X, float Y, float Width, float Height) plot, List<PlacedItem> items, List<PlacedItem> labels)
    {
        var below = new double[categoryCount];
        var totals = Enumerable.Range(0, categoryCount)
            .Select(category => percent ? chart.Series.Sum(_ => Math.Abs(At(_, category))) : 1)
            .ToList();
        for (var index = 0; index < chart.Series.Count; index++)
        {
            var series = chart.Series[index];
            var top = new double[categoryCount];
            for (var category = 0; category < categoryCount; category++)
            {
                var value = At(series, category);
                if (percent &&
                    totals[category] > 0)
                {
                    value /= totals[category];
                }

                top[category] = stacked ? below[category] + value : value;
            }

            // A gap parts the area, each piece falling straight down from its end points. Stacked, a blank
            // is always nothing, and so is a blank the chart would have a line join over
            bool Gap(int category) =>
                !stacked &&
                chart.Blanks == ChartBlanks.Gap &&
                (category >= series.Values.Count || series.Values[category] == null);

            for (var first = 0; first < categoryCount; first++)
            {
                if (Gap(first))
                {
                    continue;
                }

                var last = first;
                while (last + 1 < categoryCount && !Gap(last + 1))
                {
                    last++;
                }

                var outline = new List<(float X, float Y)>();
                for (var category = first; category <= last; category++)
                {
                    outline.Add((along(category), valueAt(top[category])));
                }

                for (var category = last; category >= first; category--)
                {
                    outline.Add((along(category), valueAt(stacked ? below[category] : baseline)));
                }

                if (Polygon(outline, SeriesPaint(chart, series, index), series.Line) is { } shape)
                {
                    AddClipped(items, [shape], plot);
                }

                first = last;
            }

            var middles = Enumerable.Range(0, categoryCount)
                .Select(category => ((float X, float Y)?) (along(category), valueAt(((stacked ? below[category] : baseline) + top[category]) / 2)))
                .ToList();
            PointLabels(chart, series, middles, "ctr", labels);

            if (stacked)
            {
                below = top;
            }
        }
    }

    // A scatter or bubble chart: both axes are value axes, scaled as the value axis of any other chart is,
    // the horizontal one (the model's category axis) by the series' x values, which default to 1, 2, 3….
    //
    // A bubble's diameter is a quarter of the plot's shorter side for the largest bubble, at the default
    // c:bubbleScale, and the others are sized from it by area (or by width, with sizeRepresents="w"). Office
    // then pads each axis so a bubble near its top still fits inside: it is scaled again over every point's
    // value plus its bubble's diameter, in that axis's units under the first scale. chart-bubble's points
    // reach 2.6 and 3.2, which a scatter chart's axes end at 3 and 3.5, and its bubbles' axes at 3.5 and 4.
    void Scatter(ChartModel chart, (float X, float Y, float Width, float Height) inner, float chartX, float chartY, float chartWidth, float chartHeight, List<PlacedItem> items)
    {
        var bubbles = chart.Kind == ChartKind.Bubble;

        // Whether the axis has a place for the value: a logarithmic one has none for nothing or less
        static bool Has(ChartAxis? axis, double value) =>
            axis?.LogBase == null || value > 0;

        var points = chart.Series
            .Select(_ =>
            {
                var xs = _.XValues.Count > 0 ? _.XValues : [.. Enumerable.Range(1, _.Values.Count).Select(number => (double?) number)];
                var ys = bubbles ? _.Values : Enumerable.Range(0, _.Values.Count).Select(point => Drawn(chart, _, point));
                return xs.Zip(ys)
                    .Select(pair => pair is ({ } x, { } y) && Has(chart.CategoryAxis, x) && Has(chart.ValueAxis, y) ? (X: x, Y: y) : ((double X, double Y)?) null)
                    .ToList();
            })
            .ToList();
        var present = points.SelectMany(_ => _).OfType<(double X, double Y)>().ToList();
        if (present.Count == 0)
        {
            return;
        }

        var xAxis = chart.CategoryAxis;
        var yAxis = chart.ValueAxis;

        // The largest bubble is 0.3 of what it leaves of the chart's shorter side, times the bubbles' scale.
        // The title and the legend are off that side and 5pt at each end, and the axes and a box of the
        // plot's own make no difference (PowerPoint 16, 2026-12-24, 100 to 640pt at 10 to 300%).
        var share = 0.3f * (float) (chart.BubbleScalePercent / 100);

        // An axis over bubbles leaves half of what the largest is of the plot past the outmost points, whatever
        // their own sizes (PowerPoint 16, 2026-12-24, twelve sets of points at 10 to 300%)
        ChartScale Along(ChartAxis? axis, IReadOnlyList<double> values, double most)
        {
            if (axis?.LogBase != null)
            {
                return ChartScale.Powers(values.Min(), values.Max(), axis, most);
            }

            return ChartScale.Automatic(values.Min(), values.Max(), axis, most, ChartPadding.Both, bubbles ? share / 2 : 0);
        }

        var xStyle = xAxis?.Text ?? chart.Text;
        var yStyle = yAxis?.Text ?? chart.Text;
        var plot = chart.PlotLayout is { } manual ? Absolute(manual, chartX, chartY, chartWidth, chartHeight) : inner;
        var xNames = Names(xAxis, yAxis, false);
        var yNames = Names(yAxis, xAxis, true);
        var (xBand, yBand) = (Taken(xNames), Taken(yNames));
        var across = ScaleAcross(plot.Width - yBand, xStyle, _ => Along(xAxis, present.ConvertAll(point => point.X), _));
        var up = Along(yAxis, present.ConvertAll(_ => _.Y), StepsDown(inner.Height - xBand, yStyle));
        var xTicks = across.Ticks();
        var yTicks = up.Ticks();
        var xLabels = xTicks.ConvertAll(_ => TickText(chart, xAxis, _, AxisFormat(xAxis, null)));
        var yLabels = yTicks.ConvertAll(_ => TickText(chart, yAxis, _, AxisFormat(yAxis, chart.Series[0].FormatCode)));
        var showX = xAxis is {Deleted: false, ShowLabels: true};
        var showY = yAxis is {Deleted: false, ShowLabels: true};
        var xPlace = Placed(xAxis, yAxis, up.Fraction(up.Crossing(xAxis)));
        var yPlace = Placed(yAxis, xAxis, across.Fraction(across.Crossing(yAxis)));
        var (xAcross, yAcross) = (Across(showX, false, xLabels, xStyle), Across(showY, true, yLabels, yStyle));
        if (!chart.PlotLayoutIsInner || chart.PlotLayout == null)
        {
            var margins = LabelMargins(chart);
            var boxed = chart.PlotLayout != null;
            var (left, right) = Yield(Overhang(showX, false, xTicks.ConvertAll(_ => NumberFormat.Format(_, AxisFormat(xAxis, null), chart.DateSystem).Text), xStyle, xAxis, 0), yPlace, yAcross, margins.Beside, plot.Width, boxed);
            var (bottom, top) = Yield(Overhang(showY, true, yLabels, yStyle, yAxis, margins.Over), xPlace, xAcross, margins.Under, plot.Height, boxed);
            if (!boxed)
            {
                (left, right) = Yield((left, right), yNames, yBand, yPlace, yAcross, margins.Beside);
                (bottom, top) = Yield((bottom, top), xNames, xBand, xPlace, xAcross, margins.Under);
            }

            plot = (plot.X + left, plot.Y + top, plot.Width - left - right, plot.Height - bottom - top);
        }

        if (plot.Width <= 0 || plot.Height <= 0)
        {
            return;
        }

        (across, xTicks, xLabels) = Thinned(across, xTicks, xLabels, xAxis, xStyle, plot.Width);

        var largest = bubbles
            ? chart.Series.SelectMany(_ => _.BubbleSizes).OfType<double>().DefaultIfEmpty(0).Max()
            : 0;
        var widest = share / (1 + share) * (Math.Min(inner.Width, inner.Height) + 2 * (plotMargin - overhangMargin) * shrunk);

        float Diameter(double size)
        {
            if (size <= 0 ||
                largest <= 0)
            {
                return 0;
            }

            if (chart.BubbleSizeIsWidth)
            {
                return widest * (float) (size / largest);
            }

            return widest * (float) Math.Sqrt(size / largest);
        }

        double? SizeOf(int series, int point)
        {
            var sizes = chart.Series[series].BubbleSizes;
            if (point < sizes.Count)
            {
                return sizes[point];
            }

            return null;
        }

        if (chart.Plot.Fill != null || chart.Plot.Line != null)
        {
            items.Add(Rectangle(plot.X, plot.Y, plot.Width, plot.Height, chart.Plot.Fill, chart.Plot.Line));
        }

        float XAt(double value) =>
            plot.X + (float) across.Fraction(value) * plot.Width;

        float YAt(double value) =>
            plot.Y + plot.Height - (float) up.Fraction(value) * plot.Height;

        if (yAxis?.MajorGridlines is { } rows)
        {
            foreach (var tick in yTicks)
            {
                items.Add(Rule(plot.X, YAt(tick), plot.X + plot.Width, YAt(tick), rows));
            }
        }

        if (xAxis?.MajorGridlines is { } columns)
        {
            foreach (var tick in xTicks)
            {
                items.Add(Rule(XAt(tick), plot.Y, XAt(tick), plot.Y + plot.Height, columns));
            }
        }

        var dataLabels = new List<PlacedItem>();
        for (var index = 0; index < chart.Series.Count; index++)
        {
            var series = chart.Series[index];
            var placed = points[index]
                .Select(_ => _ is { } point ? (XAt(point.X), YAt(point.Y)) : ((float X, float Y)?) null)
                .ToList();
            if (bubbles)
            {
                // Larger bubbles go behind smaller ones, so none is hidden.
                var order = Enumerable.Range(0, placed.Count)
                    .Where(point => placed[point] != null && SizeOf(index, point) is > 0)
                    .OrderByDescending(point => SizeOf(index, point));
                var shapes = new List<PlacedShape>();
                foreach (var point in order)
                {
                    var at = placed[point]!.Value;
                    if (Bubble(chart, series, index, point, at.X, at.Y, Diameter(SizeOf(index, point)!.Value)) is { } bubble)
                    {
                        shapes.Add(bubble);
                    }
                }

                AddClipped(items, shapes, plot);
            }
            else
            {
                SeriesLine(chart, series, index, placed, false, plot, items);
            }

            PointLabels(chart, series, placed, "r", dataLabels);
        }

        if (xAxis is {Deleted: false, Line: { } xLine})
        {
            items.Add(AxisLine(plot, false, xPlace.Line, xLine));
        }

        if (yAxis is {Deleted: false, Line: { } yLine})
        {
            items.Add(AxisLine(plot, true, yPlace.Line, yLine));
        }

        if (showY)
        {
            TickLabels(plot, true, yPlace, up, yTicks, yLabels, yStyle, items);
        }

        if (showX)
        {
            TickLabels(plot, false, xPlace, across, xTicks, xLabels, xStyle, items);
        }

        var margin = plotMargin * shrunk;
        var room = (inner.X - margin, inner.Y - margin, inner.Width + 2 * margin, inner.Height + 2 * margin);
        AxisNameItems(xNames, xPlace, xAcross, 0, plot, room, chart.PlotLayout != null, items);
        AxisNameItems(yNames, yPlace, yAcross, 0, plot, room, chart.PlotLayout != null, items);

        items.AddRange(dataLabels);
    }

    // A bubble, in its series' colour and opacity. A 3-D bubble (c:bubble3D) is shaded as a sphere lit from
    // its top left, which a gradient from a lighter tint to a darker shade of its colour stands in for. Null
    // where it has neither fill nor outline.
    static PlacedShape? Bubble(ChartModel chart, ChartSeries series, int index, int point, float x, float y, float diameter)
    {
        var fill = PointPaint(chart, series, index, point);
        var line = series.Outline(point);
        if (fill == null && line == null)
        {
            return null;
        }

        if (chart.Bubble3D &&
            fill is {ColorHex: { } color})
        {
            fill = new(color)
            {
                Gradient = new()
                {
                    StartColorHex = Shade(color, 0.45),
                    EndColorHex = Shade(color, -0.45),
                    DirectionDegrees = 45,
                    StartAlpha = fill.Alpha,
                    EndAlpha = fill.Alpha
                }
            };
        }

        return Shape(x - diameter / 2, y - diameter / 2, diameter, diameter, fill, line, [Circle(0.5)]);
    }

    // A colour lightened towards white (a positive amount) or darkened towards black (a negative one).
    static string Shade(string hex, double amount)
    {
        var value = Convert.ToInt32(hex, 16);

        int Channel(int shift)
        {
            var channel = (value >> shift) & 0xFF;
            if (amount >= 0)
            {
                return (int) Math.Round(channel + (255 - channel) * amount);
            }

            return (int) Math.Round(channel * (1 + amount));
        }

        return $"{Channel(16):X2}{Channel(8):X2}{Channel(0):X2}";
    }

    // A circle of the given radius in the unit square, centred in it, as a polygon of so many sides: a
    // marker's few points need fewer than a bubble.
    static IReadOnlyList<(double X, double Y)> Circle(double radius, int sides = 48) =>
    [
        .. Enumerable.Range(0, sides)
            .Select(_ => (0.5 + radius * Math.Sin(_ * 2 * Math.PI / sides), 0.5 - radius * Math.Cos(_ * 2 * Math.PI / sides)))
    ];

    // A radar chart: the categories are spokes clockwise from twelve o'clock, each value a distance out
    // along its spoke, with the value axis's labels up the first spoke and its gridlines a web of
    // polygons. The circle takes the box less room for the category labels round it.
    void Radar(ChartModel chart, (float X, float Y, float Width, float Height) box, List<PlacedItem> items)
    {
        chart = Measurable(chart, chart.ValueAxis);
        var categoryCount = Math.Max(chart.Categories.Count, chart.Series.Max(_ => _.Values.Count));
        if (categoryCount < 3)
        {
            return;
        }

        var dataLabels = new List<PlacedItem>();

        var valueAxis = chart.ValueAxis;
        var categoryAxis = chart.CategoryAxis;
        var valueStyle = valueAxis?.Text ?? chart.Text;
        var categoryStyle = categoryAxis?.Text ?? chart.Text;
        var showCategoryLabels = categoryAxis is not {Deleted: true} &&
                                 categoryAxis?.ShowLabels != false &&
                                 chart.Categories.Count > 0;
        var categoryWidth = showCategoryLabels ? chart.Categories.Max(_ => TextWidth(_, categoryStyle)) : 0;
        var categoryHeight = showCategoryLabels ? LineHeight("0", categoryStyle) : 0;

        // Without labels the web fills its box. With them it gives up a label's width at each side, or its
        // line and 0.32 of its size less the 5.6pt the label comes out of the margin: probed in PowerPoint 16
        // and Word 16 (2026-12-24) on chart-radar's slide with its labels at 12 and 24pt, 840pt wide and 300
        var beside = categoryWidth;
        var over = showCategoryLabels ? Math.Max(0, categoryHeight + 0.317f * (float) categoryStyle.SizePoints - 5.6f * shrunk) : 0;
        if (chart.PlotLayout != null)
        {
            beside = categoryWidth + 2 + labelGap;
            over = categoryHeight + labelGap;
        }

        var radius = Math.Min(box.Width / 2 - beside, box.Height / 2 - over);
        if (radius <= 0)
        {
            return;
        }

        // As many steps as set their labels 1.11 of a line apart, 19pt past the rim (PowerPoint 16, 2026-12-24,
        // at three sizes)
        var most = Steps((radius + 19 * shrunk) / (1.1127 * LineHeight("0", valueStyle)));
        var values = AxisScale([chart], categoryCount, valueAxis, most, ChartPadding.None);
        var ticks = values.Ticks();
        var centreX = box.X + box.Width / 2;
        var centreY = box.Y + box.Height / 2;
        var direction = categoryAxis?.Reversed == true ? -1 : 1;

        double Angle(int category) =>
            direction * category * 2 * Math.PI / categoryCount;

        (float X, float Y) At(int category, double distance) =>
            (centreX + (float) (distance * Math.Sin(Angle(category))), centreY - (float) (distance * Math.Cos(Angle(category))));

        float Distance(double value) =>
            radius * (float) Math.Clamp(values.Fraction(value), 0, 1);

        if (valueAxis?.MajorGridlines is { } web)
        {
            foreach (var tick in ticks)
            {
                for (var category = 0; category < categoryCount; category++)
                {
                    var from = At(category, Distance(tick));
                    var to = At((category + 1) % categoryCount, Distance(tick));
                    items.Add(Rule(from.X, from.Y, to.X, to.Y, web));
                }
            }
        }

        // Spokes are the category axis's gridlines; its line alone draws none, as PowerPoint renders it.
        if (categoryAxis is {Deleted: false, MajorGridlines: { } spokes})
        {
            for (var category = 0; category < categoryCount; category++)
            {
                var end = At(category, radius);
                items.Add(Rule(centreX, centreY, end.X, end.Y, spokes));
            }
        }

        for (var index = 0; index < chart.Series.Count; index++)
        {
            var series = chart.Series[index];
            var placed = Enumerable.Range(0, categoryCount)
                .Select(category => Drawn(chart, series, category) is { } value ? At(category, Distance(value)) : ((float X, float Y)?) null)
                .ToList();
            if (chart.RadarFilled)
            {
                AddShape(items, Polygon([.. placed.Select(_ => _ ?? (centreX, centreY))], SeriesPaint(chart, series, index), series.Line));
            }
            else
            {
                SeriesLine(chart, series, index, placed, true, null, items);
            }

            // A label stands out along its spoke past its point, by a fifth of the radius: PowerPoint
            // sets chart-labels-area-radar's 50px past each point on a 251px radius, whatever the value.
            var labelled = Enumerable.Range(0, categoryCount)
                .Select(category => Drawn(chart, series, category) is { } value ? At(category, Distance(value) + radius / 5) : ((float X, float Y)?) null)
                .ToList();
            PointLabels(chart, series, labelled, "ctr", dataLabels);
        }

        items.AddRange(dataLabels);

        if (valueAxis is {Deleted: false, ShowLabels: true})
        {
            var format = AxisFormat(valueAxis, chart.Series[0].FormatCode);
            var labelHeight = LineHeight("0", valueStyle);
            foreach (var tick in ticks)
            {
                var text = TickText(chart, valueAxis, tick, format);
                var labelWidth = TextWidth(text, valueStyle) + 2;
                var at = At(0, Distance(tick));
                items.AddRange(Label(text, valueStyle, at.X - (float) valueStyle.SizePoints - labelWidth, at.Y - labelHeight / 2, labelWidth, labelHeight, TextAlignment.Right));
            }
        }

        if (!showCategoryLabels)
        {
            return;
        }

        // A category's label stands 8.1pt out from its spoke's end, its near side there and its middle level
        // with it, or over or under it where the spoke stands upright: read off Word 16's PDFs (2026-12-24)
        // with the labels of chart-radar's five spokes at 12 and 24pt, within 0.7pt at both.
        for (var category = 0; category < Math.Min(categoryCount, chart.Categories.Count); category++)
        {
            var text = chart.Categories[category];
            var labelWidth = TextWidth(text, categoryStyle) + 2;
            var end = At(category, radius + 8.1f * shrunk);
            var sine = Math.Sin(Angle(category));
            var cosine = Math.Cos(Angle(category));
            var left = end.X - labelWidth / 2;
            var alignment = TextAlignment.Center;
            if (sine > 0.1)
            {
                left = end.X;
                alignment = TextAlignment.Left;
            }
            else if (sine < -0.1)
            {
                left = end.X - labelWidth;
                alignment = TextAlignment.Right;
            }

            var top = BesideMiddle(end.Y, categoryHeight, categoryStyle);
            if (alignment == TextAlignment.Center)
            {
                top = cosine > 0 ? end.Y - categoryHeight : end.Y;
            }

            items.AddRange(Label(text, categoryStyle, left, top, labelWidth, categoryHeight, alignment));
        }
    }

    // Whether a pie or a doughnut stands a sixteenth of the room it has further in at every side: where any of
    // its labels could go outside it, and round a doughnut where it has a label at all, though none of them
    // ever does. PowerPoint 16 (2026-12-24), at any size of label.
    static bool KeepsRoomForLabels(ChartModel chart) =>
        Rings(chart).Any(series => Enumerable
            .Range(0, series.Labels == null ? 0 : series.Values.Count)
            .Select(_ => series.Labels!.For(_))
            .Any(_ => _ != null && (chart.Kind == ChartKind.Doughnut || _.Position is not ("ctr" or "inEnd"))));

    // A pie draws its first series alone, and a doughnut a ring of each, the first inmost
    static IReadOnlyList<ChartSeries> Rings(ChartModel chart) =>
        chart.Kind == ChartKind.Doughnut ? chart.Series : [chart.Series[0]];

    // A pie or a doughnut, whose rings share what the hole leaves alike, one without a value keeping its
    // place. Only the outermost is pulled apart, by its series' explosion and its points', and the rest shrink
    // with it (PowerPoint 16, 2026-12-24, one ring to five round holes of 1 to 90%).
    void Pie(ChartModel chart, (float X, float Y, float Width, float Height) box, float chartX, float chartY, float chartWidth, float chartHeight, List<PlacedItem> items)
    {
        var rings = Rings(chart);
        var diameter = (float) PieExplosion.Shrink(Math.Min(box.Width, box.Height), rings[^1].ExplosionPercent);
        if (diameter <= 0)
        {
            return;
        }

        var pieX = box.X + (box.Width - diameter) / 2;
        var pieY = box.Y + (box.Height - diameter) / 2;
        var hole = Math.Clamp(chart.HolePercent / 100, 0, 0.9);
        var labels = new List<PlacedItem>();
        for (var ring = 0; ring < rings.Count; ring++)
        {
            Ring(
                ring,
                hole + (1 - hole) * ring / rings.Count,
                hole + (1 - hole) * (ring + 1) / rings.Count);
        }

        items.AddRange(labels);

        // One series' slices between two parts of the radius
        void Ring(int index, double hole, double rim)
        {
            var series = rings[index];
            var values = series.Values.Select(_ => Math.Abs(_ ?? 0)).ToList();
            var total = values.Sum();
            if (total <= 0)
            {
                return;
            }

            var angle = chart.FirstSliceDegrees;
            for (var point = 0; point < values.Count; point++)
            {
                if (values[point] <= 0)
                {
                    continue;
                }

                var sweep = values[point] / total * 360;
                Slice(series, index, point, values[point], total, angle, sweep, hole, rim);
                angle += sweep;
            }
        }

        void Slice(ChartSeries series, int index, int point, double value, double total, double angle, double sweep, double hole, double rim)
        {
            var fill = PointPaint(chart, series, index, point);
            var outline = series.Outline(point);
            var contour = SliceContour(angle, sweep, hole, rim);
            var pulled = index == rings.Count - 1 ? series.Explosion(point) : 0;
            var (circleX, circleY) = Pulled(pulled, angle + sweep / 2, contour, pieX, pieY, diameter);
            AddShape(items, ChartComposer.Slice(circleX, circleY, diameter, diameter, fill, outline, contour));

            // A label sits mid-slice, halfway across its ring (a third of the way in from a pie's rim),
            // then moves by its manual offset, which is a fraction of the chart.
            if (PointText(chart, series, point, value, total) is var (look, text))
            {
                var radius = chart.Kind == ChartKind.Doughnut ? (rim + hole) / 4 : 1 / 3.0;
                var middle = (angle + sweep / 2) * Math.PI / 180;
                var centreX = circleX + diameter * (float) (0.5 + radius * Math.Sin(middle));
                var centreY = circleY + diameter * (float) (0.5 - radius * Math.Cos(middle));
                var moved = Moved(series, point);
                centreX += moved.X;
                centreY += moved.Y;

                // A resized label is a box of its own, centred where the label would be and kept
                // inside the chart, with its text centred in it. personal-budget's "62%" is a box
                // 99.5% of the chart's width and height, so the chart's edges hold it and its text
                // sits in the doughnut's hole, where Excel draws it, whatever its slice.
                if (series.Labels!.Sizes.TryGetValue(point, out var size))
                {
                    var boxWidth = (float) (size.Width * chartWidth);
                    var boxHeight = (float) (size.Height * chartHeight);
                    var boxX = Math.Clamp(centreX - boxWidth / 2, chartX, Math.Max(chartX, chartX + chartWidth - boxWidth));
                    var boxY = Math.Clamp(centreY - boxHeight / 2, chartY, Math.Max(chartY, chartY + chartHeight - boxHeight));
                    centreX = boxX + boxWidth / 2;
                    centreY = boxY + boxHeight / 2;
                }

                var labelWidth = TextWidth(text, look.Text) + 2;
                var labelHeight = LineHeight(text, look.Text);
                labels.AddRange(Label(text, look.Text, centreX - labelWidth / 2, centreY - labelHeight / 2, labelWidth, labelHeight, TextAlignment.Center));
            }
        }
    }

    // Where a slice's circle stands once the slice is pulled out of the pie at the given place.
    (float X, float Y) Pulled(double percent, double middle, IReadOnlyList<(double X, double Y)> contour, float x, float y, float diameter)
    {
        var (across, down) = PieExplosion.Offset(percent, middle, contour, (x, y, diameter), bounds);
        return (x + (float) across, y + (float) down);
    }

    /// <summary>
    /// A pie of pie or bar of pie: the first pie with the second plot's points drawn as one slice, and
    /// beside it the second plot breaking that slice out — a smaller pie, or a stacked bar — with two
    /// lines joining them. Measured on PowerPoint's renders of chart-pie-of-pie and chart-bar-of-pie
    /// (2026-11-01, four points, the last two broken out, second plot 75%, gap 100):
    /// <list type="bullet">
    /// <item>the combined slice is centred at three o'clock, and the first pie's slices run clockwise
    /// from its lower edge; the second pie starts its first slice at that same angle, and the bar
    /// stacks its points from the top;</item>
    /// <item>the second pie is <c>secondPieSize</c> of the first's diameter across; the bar is that
    /// tall and half that wide;</item>
    /// <item>the gap is 0.68 of the second plot's width at <c>gapWidth</c> 100 (0.51 and 0.256 of the
    /// first pie's diameter), scaled by <c>gapWidth</c> — the scaling unprobed;</item>
    /// <item>the two stand centred across the plot area on one horizontal centre line, the first pie
    /// as large as both fit.</item>
    /// </list>
    /// The combined slice takes the colour of the point after the last. Data labels are not drawn.
    /// </summary>
    void OfPie(ChartModel chart, OfPieSplit split, (float X, float Y, float Width, float Height) box, List<PlacedItem> items)
    {
        var series = chart.Series[0];
        var values = series.Values.Select(_ => _ is > 0 ? _.Value : 0).ToList();
        var total = values.Sum();
        var second = split.SecondPlot.Where(_ => _ < values.Count).ToList();
        var otherValue = second.Sum(_ => values[_]);
        if (total <= 0 || otherValue <= 0)
        {
            Pie(chart, box, box.X, box.Y, box.Width, box.Height, items);
            return;
        }

        var size = (float) (split.SecondSizePercent / 100);
        var secondWidth = split.Bar ? size / 2 : size;
        var gap = (float) (split.GapWidthPercent / 100 * 2 / 3) * secondWidth;
        var diameter = Math.Min(box.Height, box.Width / (1 + gap + secondWidth));
        if (diameter <= 0)
        {
            return;
        }

        var left = box.X + (box.Width - diameter * (1 + gap + secondWidth)) / 2;
        var centreY = box.Y + box.Height / 2;
        var circleY = centreY - diameter / 2;

        // Each pie shrinks about its own centre as its slices are pulled out, the combined one with them
        void Place(float x, float y, float across, float start, float sweep, int point)
        {
            var contour = SliceContour(start, sweep, 0);
            var shrunk = (float) PieExplosion.Shrink(across, series.ExplosionPercent);
            var pie = (across - shrunk) / 2;
            var (circleX, sliceY) = Pulled(series.Explosion(point), start + sweep / 2, contour, x + pie, y + pie, shrunk);
            AddShape(
                items,
                Slice(
                    circleX,
                    sliceY,
                    shrunk,
                    shrunk,
                    PointPaint(chart, series, 0, point),
                    series.Outline(point),
                    contour));
        }

        var otherSweep = (float) (otherValue / total * 360);
        var otherStart = 90 - otherSweep / 2;
        var firstStart = 90 + otherSweep / 2;
        Place(left, circleY, diameter, otherStart, otherSweep, values.Count);
        var angle = firstStart;
        for (var point = 0; point < values.Count; point++)
        {
            if (second.Contains(point) || values[point] <= 0)
            {
                continue;
            }

            var sweep = (float) (values[point] / total * 360);
            Place(left, circleY, diameter, angle, sweep, point);
            angle += sweep;
        }

        var secondX = left + diameter * (1 + gap);
        var secondHeight = diameter * size;
        var secondTop = centreY - secondHeight / 2;
        (float X, float Y) upper;
        (float X, float Y) lower;
        if (split.Bar)
        {
            var barWidth = diameter * secondWidth;
            var top = secondTop;
            foreach (var point in second)
            {
                var height = (float) (values[point] / otherValue) * secondHeight;
                var outline = series.Outline(point);
                if (PointPaint(chart, series, 0, point) is var fill &&
                    (fill != null || outline != null))
                {
                    items.Add(Rectangle(secondX, top, barWidth, height, fill, outline));
                }

                top += height;
            }

            upper = (secondX, secondTop);
            lower = (secondX, secondTop + secondHeight);
        }
        else
        {
            angle = firstStart;
            foreach (var point in second)
            {
                var sweep = (float) (values[point] / otherValue * 360);
                Place(secondX, secondTop, secondHeight, angle, sweep, point);
                angle += sweep;
            }

            upper = (secondX + secondHeight / 2, secondTop);
            lower = (secondX + secondHeight / 2, secondTop + secondHeight);
        }

        (float X, float Y) Rim(float degrees) =>
            (left + diameter / 2 * (1 + (float) Math.Sin(degrees * Math.PI / 180)),
                centreY - diameter / 2 * (float) Math.Cos(degrees * Math.PI / 180));

        var joining = new ChartStroke("595959", 0.75, 1);
        var rimUpper = Rim(otherStart);
        var rimLower = Rim(firstStart);
        items.Add(Rule(rimUpper.X, rimUpper.Y, upper.X, upper.Y, joining));
        items.Add(Rule(rimLower.X, rimLower.Y, lower.X, lower.Y, joining));
    }

    // Whether a chart lists its categories in its legend, in its first series' looks, rather than its series.
    // A pie does, and so does a doughnut that varies its colours, and a chart of one series, but an area, that
    // varies them or gives any point of it a look of its own. A doughnut that lists its rings keys each in
    // its first slice's colour (PowerPoint 16, 2026-12-24).
    static bool KeysCategories(ChartModel chart) =>
        chart.Kind == ChartKind.Pie ||
        Varied(chart) ||
        SplitByPoint(chart) && chart.Series[0].Points.Count > 0;

    // A chart of one series whose points are drawn apart, which an area's and a filled radar's are not
    static bool SplitByPoint(ChartModel chart) =>
        chart is
        {
            Series.Count: 1,
            Combined: false,
            RadarFilled: false,
            Kind: not (ChartKind.Area or ChartKind.Surface)
        };

    // Whether each point takes the next of the theme's accents
    static bool Varied(ChartModel chart) =>
        chart.VaryColors &&
        (chart.Kind is ChartKind.Pie or ChartKind.Doughnut || SplitByPoint(chart));

    // Whether a legend lists a plot's series last to first, as they stand in it from the top down: bars across a
    // chart side by side, whose first is lowest in each category unless that axis is reversed, wherever the
    // legend is; and what is stacked, but for bars across, in a legend beside the plot. Each plot of a
    // combination is listed so on its own. PowerPoint 16 (2026-12-25), 58 charts.
    static bool ListedBackwards(ChartModel plot, ChartLegend legend) =>
        plot is {Kind: ChartKind.Bar, Horizontal: true}
            ? !Stacked(plot) && plot.CategoryAxis is not {Reversed: true}
            : Stacked(plot) && legend.Beside;

    // Lays the legend out and returns what is left of the chart beside it.
    (float X, float Y, float Width, float Height) Legend(ChartModel chart, ChartLegend legend, (float X, float Y, float Width, float Height) room, List<PlacedItem> items)
    {
        var byCategory = KeysCategories(chart);

        // Each entry keys a category of a pie, a band of a surface (the highest first where they are one over
        // another), or a series of whichever plot it belongs to, in the plots' order: a combination chart lists
        // its columns, then its lines.
        List<(string Text, ChartPaint? Fill, ChartStroke? Line, ChartSeries? Series, ChartModel Plot)> entries;
        if (chart.Kind == ChartKind.Surface)
        {
            var categoryCount = Math.Max(chart.Categories.Count, chart.Series.Max(_ => _.Values.Count));
            var format = AxisFormat(chart.ValueAxis, chart.Series[0].FormatCode);
            entries =
            [
                .. Bands(chart, SurfaceScale(chart, categoryCount))
                    .Select(_ => (Text: $"{TickText(chart, chart.ValueAxis, _.Low, format)}-{TickText(chart, chart.ValueAxis, _.High, format)}", (ChartPaint?) new ChartPaint(_.Color), (ChartStroke?) null, (ChartSeries?) null, chart))
            ];
            if (legend.Beside)
            {
                entries.Reverse();
            }
        }
        else if (byCategory)
        {
            // Points in no category are named by their number
            var series = chart.Series[0];
            var names = chart.Categories.Count > 0
                ? chart.Categories
                : [.. Enumerable.Range(1, series.Values.Count).Select(_ => _.ToString(CultureInfo.InvariantCulture))];
            entries =
            [
                .. names.Select((_, index) => (
                    Text: _,
                    PointPaint(chart, series, 0, index),
                    series.Outline(index),
                    (ChartSeries?) null,
                    chart))
            ];
        }
        else
        {
            entries =
            [
                .. new[]
                    {
                        chart
                    }
                    .Concat(chart.Overlays)
                    .SelectMany(plot =>
                    {
                        var listed = plot.Series.Select((_, index) => (
                            Text: _.Name ?? $"Series{(_.PaletteIndex ?? index) + 1}",
                            // A series told to paint no fill is named without a key, and the key's place kept
                            KeyPaint(plot, _, index),
                            _.Line,
                            (ChartSeries?) _,
                            plot));
                        return ListedBackwards(plot, legend) ? listed.Reverse() : listed;
                    })
            ];
        }

        // An entry taken out leaves no gap (PowerPoint 16, 2026-12-25)
        entries = [.. entries.Where((_, index) => !legend.Deleted.Contains(index))];

        var style = legend.Text;
        var lineHeight = LineHeight("0", style);

        // A line series is keyed by a stroke of its line. A scatter or unfilled radar series is keyed as a
        // line is, and a marked series carries its marker on the key; a scatter series of markers alone is
        // keyed by the marker, and a stock series that draws neither by nothing. A bubble series is keyed by a
        // dot of its colour. Anything else takes a square swatch of its fill. A 3-D line's ribbons are keyed
        // by swatches, as its columns' are.
        static bool LineKey(ChartModel plot) =>
            plot.View3D == null &&
            (plot.Kind is ChartKind.Line or ChartKind.Scatter or ChartKind.Stock ||
             plot is
             {
                 Kind: ChartKind.Radar,
                 RadarFilled: false
             });

        static ChartPaint? KeyPaint(ChartModel plot, ChartSeries series, int index)
        {
            if (plot.Kind == ChartKind.Doughnut)
            {
                return PointPaint(plot, series, index, 0);
            }

            if (LineKey(plot))
            {
                return new(SeriesColor(plot, series, index));
            }

            return SeriesPaint(plot, series, index);
        }

        // Beside square keys the text is drawn 0.38pt before the place its entry keeps for it
        var strokeKeys = entries.Any(_ => _.Series is {NoLine: false} && LineKey(_.Plot));
        var textShift = strokeKeys ? 0f : -0.38f * shrunk;
        var layout = new LegendLayout(measurer, style, strokeKeys, shrunk);
        var key = layout.Key;
        var keyWidth = layout.KeyWidth;
        var keyGap = layout.KeyGap;
        var (placed, remaining) = layout.Place([.. entries.Select(_ => _.Text)], legend, bounds, room);
        foreach (var entry in placed)
        {
            var (_, fill, line, series, plot) = entries[entry.Index];
            var x = entry.X;
            var middle = entry.Middle;
            if (series != null &&
                LineKey(plot))
            {
                var color = fill!.ColorHex!;
                if (!series.NoLine)
                {
                    var stroke = (float) (series.Line?.WidthPoints ?? 2.25);
                    items.Add(Rectangle(x, middle - stroke / 2, keyWidth, stroke, fill, null));
                }

                if (series.Marker is { } marker)
                {
                    items.Add(Marker(marker, x + keyWidth / 2, middle, color));
                }
            }
            else if (fill == null &&
                     line == null)
            {
                // Nothing to key
            }
            else if (plot.Kind == ChartKind.Bubble)
            {
                items.Add(Shape(x + (keyWidth - key) / 2, middle - key / 2, key, key, fill, line, [Circle(0.5, 24)]));
            }
            else if (strokeKeys)
            {
                // Beside line keys, a column's key is a bar 1.5pt shorter than theirs at each end: probed in
                // PowerPoint 16 (2026-11-22) on chart-combo's slide with its legend at 8, 12 and 24pt, the
                // line keys 29, 29 and 28px long (96 dpi) and the bars 25, 25 and 26
                var inset = 1.5f * shrunk;
                items.Add(Rectangle(x + inset, middle - key / 2, keyWidth - 2 * inset, key, fill, line));
            }
            else
            {
                items.Add(Rectangle(x, middle - key / 2, key, key, fill, line));
            }

            items.AddRange(Label(entry.Text, style, x + keyWidth + keyGap + textShift, BesideMiddle(middle, lineHeight, style), entry.Room ?? entry.Width, entry.Lines * lineHeight, TextAlignment.Left));
        }

        return remaining;
    }

    const int mostTicks = 1000;

    // The scale of a surface, whose bands are a step of its axis apart: an ordinary one, even where the axis
    // is logarithmic
    static ChartScale SurfaceScale(ChartModel chart, int categoryCount)
    {
        var reached = Reached(chart, categoryCount).DefaultIfEmpty(0).ToList();
        return ChartScale.Automatic(reached.Min(), reached.Max(), chart.ValueAxis, chart.View3D == null ? 0.999 * ChartScale.MostSteps : ChartScale.MostSteps, ChartPadding.None);
    }

    // Every value a plot reaches: its points', or where they stack the totals each series takes them to, those
    // of its bars piled up apart above the axis and below it.
    static IEnumerable<double> Reached(ChartModel chart, int categoryCount)
    {
        if (!Stacked(chart) || chart.Kind != ChartKind.Bar)
        {
            return Levels(chart, categoryCount).SelectMany(_ => _).OfType<double>();
        }

        var totals = Totals(chart, categoryCount);
        return Enumerable
            .Range(0, categoryCount)
            .SelectMany(category =>
            {
                double above = 0;
                double below = 0;
                return chart.Series.Select(series =>
                {
                    var value = At(series, category) / totals[category];
                    if (value < 0)
                    {
                        return below += value;
                    }

                    return above += value;
                });
            });
    }

    // Where each series' line stands at each category: at its value or, stacked, at the running total of the
    // series up to it, a negative value taking from it; stacked to 100%, at that total's share of the sum of
    // the sizes. Null where there is no point: a stacked series has one everywhere, a blank adding nothing.
    static List<double?[]> Levels(ChartModel chart, int categoryCount)
    {
        if (!Stacked(chart))
        {
            return
            [
                .. chart.Series.Select(series => Enumerable.Range(0, categoryCount)
                    .Select(_ => Drawn(chart, series, _))
                    .ToArray())
            ];
        }

        var levels = new List<double?[]>();
        var running = new double[categoryCount];
        var totals = Totals(chart, categoryCount);
        foreach (var series in chart.Series)
        {
            var level = new double?[categoryCount];
            for (var category = 0; category < categoryCount; category++)
            {
                running[category] += At(series, category) / totals[category];
                level[category] = running[category];
            }

            levels.Add(level);
        }

        return levels;
    }

    // What each category's values are divided by: the sum of their sizes in a plot stacked to 100%, where it
    // is not nothing, and 1 in any other.
    static double[] Totals(ChartModel chart, int categoryCount)
    {
        var totals = new double[categoryCount];
        Array.Fill(totals, 1);
        if (Percent(chart))
        {
            for (var category = 0; category < categoryCount; category++)
            {
                var total = chart.Series.Sum(_ => Math.Abs(At(_, category)));
                if (total > 0)
                {
                    totals[category] = total;
                }
            }
        }

        return totals;
    }

    static double At(ChartSeries series, int category)
    {
        if (category < series.Values.Count)
        {
            return series.Values[category] ?? 0;
        }

        return 0;
    }


    // The format an axis's tick labels are in: its own, unless that is General, then what the data is cached in.
    static string AxisFormat(ChartAxis? axis, string? fallback)
    {
        if (axis?.FormatCode is { } code &&
            code != "General")
        {
            return code;
        }

        return fallback ?? "General";
    }

    // A series' own colour: its fill, else its line's, else its marker's (a scatter series with its line
    // off), else its turn in the theme's accents.
    static string SeriesColor(ChartModel chart, ChartSeries series, int index)
    {
        if (series.Fill?.ColorHex is { } fill)
        {
            return fill;
        }

        if (series is
            {
                NoLine: false,
                Line.ColorHex: { } line
            })
        {
            return line;
        }

        var marker = series.Marker;

        return marker?.Fill?.ColorHex ??
               marker?.Line?.ColorHex ??
               chart.Palette[(series.PaletteIndex ?? index) % chart.Palette.Count];
    }

    // A point's marker, centred on it, in its own fill and outline or else the series' colour.
    static PlacedShape Marker(ChartMarker marker, float x, float y, string color)
    {
        var size = (float) marker.SizePoints;
        var outline = marker.Line ?? new ChartStroke(color, 0.75, 1);
        IReadOnlyList<IReadOnlyList<(double X, double Y)>> paths;
        var open = false;
        switch (marker.Symbol)
        {
            case "square":
                paths = [[(0, 0), (1, 0), (1, 1), (0, 1)]];
                break;
            case "diamond":
                paths = [[(0.5, 0), (1, 0.5), (0.5, 1), (0, 0.5)]];
                break;
            case "triangle":
                paths = [[(0.5, 0), (1, 1), (0, 1)]];
                break;
            case "dash":
                paths = [[(0, 0.4), (1, 0.4), (1, 0.6), (0, 0.6)]];
                break;
            case "dot":
                paths = [Circle(0.25, 24)];
                break;
            case "x":
                paths = [[(0, 0), (1, 1)], [(1, 0), (0, 1)]];
                open = true;
                break;
            case "plus":
                paths = [[(0.5, 0), (0.5, 1)], [(0, 0.5), (1, 0.5)]];
                open = true;
                break;
            case "star":
                paths = [[(0, 0), (1, 1)], [(1, 0), (0, 1)], [(0.5, 0), (0.5, 1)]];
                open = true;
                break;
            default:
                paths = [Circle(0.5, 24)];
                break;
        }

        return Shape(x - size / 2, y - size / 2, size, size, open ? null : marker.Fill ?? new(color), outline, paths);
    }

    // A filled polygon through page points, in the box that bounds them; null where it has no area, or
    // neither a fill nor a line to show it.
    static PlacedShape? Polygon(List<(float X, float Y)> points, string? fill, ChartStroke? line) =>
        Polygon(points, fill == null ? null : new ChartPaint(fill), line);

    static PlacedShape? Polygon(List<(float X, float Y)> points, ChartPaint? fill, ChartStroke? line)
    {
        if (fill == null && line == null)
        {
            return null;
        }

        var left = points.Min(_ => _.X);
        var top = points.Min(_ => _.Y);
        var width = points.Max(_ => _.X) - left;
        var height = points.Max(_ => _.Y) - top;
        if (width <= 0 || height <= 0)
        {
            return null;
        }

        return Shape(left, top, width, height, fill, line, [[.. points.Select(_ => ((double) (_.X - left) / width, (double) (_.Y - top) / height))]]);
    }

    // The one colour a point is painted in where only one can be; a picture has none, and leaves the accent.
    static string? PointColor(ChartModel chart, ChartSeries series, int seriesIndex, int point)
    {
        if (PointPaint(chart, series, seriesIndex, point) is not { } paint)
        {
            return null;
        }

        return paint.ColorHex ??
               chart.Palette[(series.PaletteIndex ?? seriesIndex) % chart.Palette.Count];
    }

    // What a point is filled with: what its series is or, where it has a look of its own, what that says, and
    // the theme accent its turn brings where neither names a fill; null where it is told to paint none.
    static ChartPaint? PointPaint(ChartModel chart, ChartSeries series, int seriesIndex, int point)
    {
        if (series.Points.TryGetValue(point, out var own))
        {
            return own.NoFill ? null : own.Fill ?? Automatic();
        }

        return series.NoFill ? null : series.Fill ?? Automatic();

        ChartPaint Automatic() =>
            new(chart.Palette[(Varied(chart) ? point : series.PaletteIndex ?? seriesIndex) % chart.Palette.Count]);
    }

    // What a series drawn as one shape, an area or a filled radar, is filled with, whatever its points are given
    static ChartPaint? SeriesPaint(ChartModel chart, ChartSeries series, int index) =>
        series.NoFill ? null : series.Fill ?? new ChartPaint(chart.Palette[(series.PaletteIndex ?? index) % chart.Palette.Count]);

    // The label settings a point goes by and what its label says: the text typed over it, its fields filled
    // in, or the parts it shows in the order Office gives them. Null where it has none, or it says nothing.
    // The total is what the point is a part of, or nothing in a chart whose points are not parts of a whole.
    static (ChartDataLabels Look, string Text)? PointText(ChartModel chart, ChartSeries series, int point, double value, double total)
    {
        if (series.Labels?.For(point) is not { } labels)
        {
            return null;
        }

        string Shown(double number, string? format, ChartAxis? axis = null) =>
            NumberFormat.Format(number / (axis?.Unit ?? 1), format, chart.DateSystem).Text;

        string? Value() =>
            Shown(value, labels.FormatCode is { } own && own != "General" ? own : series.FormatCode, chart.ValueAxis);

        string? Percent() =>
            total > 0 ? Shown(value / total, "0%") : null;

        string Name() =>
            series.Name ?? $"Series {(series.PaletteIndex ?? 0) + 1}";

        // A scatter chart's points have no category but their x
        string? Category()
        {
            if (chart.Kind is ChartKind.Scatter or ChartKind.Bubble)
            {
                var across = series.XValues.Count == 0 ? point + 1 : series.XValues.ElementAtOrDefault(point);
                return across is { } x ? Shown(x, null, chart.CategoryAxis) : null;
            }

            return chart.Categories.ElementAtOrDefault(point);
        }

        string text;
        if (labels.Typed != null)
        {
            text = string.Concat(labels.Typed.Select(_ => _.Field switch
            {
                "VALUE" or "YVALUE" => Value(),
                "CATEGORYNAME" or "XVALUE" => Category(),
                "SERIESNAME" => Name(),
                "PERCENTAGE" => Percent(),
                _ => _.Text
            }));
        }
        else
        {
            // A pie's category stands over its percent when they are all it shows
            var stood = labels is {ShowCategory: true, ShowPercent: true, ShowValue: false, ShowSeries: false} && total > 0;
            var parts = new[]
            {
                labels.ShowSeries ? Name() : null,
                labels.ShowCategory ? Category() : null,
                labels.ShowValue ? Value() : null,
                labels.ShowPercent ? Percent() : null
            };
            text = string.Join(labels.Separator ?? (stood ? "\n" : ", "), parts.Where(_ => !string.IsNullOrEmpty(_)));
        }

        if (string.IsNullOrWhiteSpace(text))
        {
            return null;
        }

        return (labels, text);
    }

    // A slice of a pie, an outline in the unit square of the box its circle fills; null where it shows
    // neither a fill nor a line.
    static PlacedShape? Slice(float x, float y, float width, float height, ChartPaint? fill, ChartStroke? outline, IReadOnlyList<(double X, double Y)> contour)
    {
        if (fill == null && outline == null)
        {
            return null;
        }

        // A picture is stretched over the slice, not over the circle it is cut from
        if (fill?.Picture != null)
        {
            return Polygon([.. contour.Select(_ => (x + (float) _.X * width, y + (float) _.Y * height))], fill, outline);
        }

        return Shape(x, y, width, height, fill, outline, [contour]);
    }

    // One slice's outline in the unit square of the plot circle: the outer arc clockwise from
    // startDegrees past twelve o'clock, then back along the hole's arc (or to the centre for a pie). Where
    // the arcs are is said in parts of the circle's radius.
    static IReadOnlyList<(double X, double Y)> SliceContour(double startDegrees, double sweepDegrees, double hole, double rim = 1)
    {
        var steps = Math.Max(2, (int) Math.Ceiling(sweepDegrees / 2));
        var points = new List<(double X, double Y)>(steps * 2 + 2);

        static (double X, double Y) At(double degrees, double radius)
        {
            var radians = degrees * Math.PI / 180;
            return (0.5 + radius * Math.Sin(radians), 0.5 - radius * Math.Cos(radians));
        }

        for (var step = 0; step <= steps; step++)
        {
            points.Add(At(startDegrees + sweepDegrees * step / steps, 0.5 * rim));
        }

        if (hole <= 0)
        {
            points.Add((0.5, 0.5));
            return points;
        }

        for (var step = steps; step >= 0; step--)
        {
            points.Add(At(startDegrees + sweepDegrees * step / steps, 0.5 * hole));
        }

        return points;
    }

    // The chart with every text size and rule width multiplied by the scale it is printed at.
    static ChartModel Scaled(ChartModel chart, double scale)
    {
        if (Math.Abs(scale - 1) < 1e-9)
        {
            return chart;
        }

        ChartTextStyle Text(ChartTextStyle style) =>
            style with
            {
                SizePoints = style.SizePoints * scale
            };

        ChartStroke? Stroke(ChartStroke? stroke)
        {
            if (stroke == null)
            {
                return null;
            }

            return stroke with
            {
                WidthPoints = stroke.WidthPoints * scale
            };
        }

        ChartText? Titled(ChartText? title)
        {
            if (title == null)
            {
                return null;
            }

            return title with
            {
                Runs =
                [
                    .. title.Runs.Select(_ => _ with
                    {
                        Style = Text(_.Style)
                    })
                ]
            };
        }

        ChartAxis? Axis(ChartAxis? axis)
        {
            if (axis == null)
            {
                return null;
            }

            return axis with
            {
                Text = Text(axis.Text),
                Title = Titled(axis.Title),
                UnitName = Titled(axis.UnitName),
                Line = Stroke(axis.Line),
                MajorGridlines = Stroke(axis.MajorGridlines)
            };
        }

        return chart with
        {
            Text = Text(chart.Text),
            Title = Titled(chart.Title),
            Legend = chart.Legend is { } legend
                ? legend with
                {
                    Text = Text(legend.Text)
                }
                : null,
            CategoryAxis = Axis(chart.CategoryAxis),
            ValueAxis = Axis(chart.ValueAxis),
            Area = chart.Area with
            {
                Line = Stroke(chart.Area.Line)
            },
            Plot = chart.Plot with
            {
                Line = Stroke(chart.Plot.Line)
            },
            Series =
            [
                .. chart.Series
                    .Select(_ => _ with
                    {
                        Line = Stroke(_.Line),
                        Marker = _.Marker is { } marker
                            ? marker with
                            {
                                SizePoints = marker.SizePoints * scale,
                                Line = Stroke(marker.Line)
                            }
                            : null,
                        Points = _.Points.ToDictionary(
                            point => point.Key,
                            point => point.Value with
                            {
                                Line = Stroke(point.Value.Line)
                            }),
                        Labels = _.Labels is { } labels
                            ? labels with
                            {
                                Text = Text(labels.Text),
                                Points = labels.Points.ToDictionary(
                                    point => point.Key,
                                    point => point.Value with
                                    {
                                        Text = Text(point.Value.Text)
                                    })
                            }
                            : null
                    })
            ]
        };
    }

    static (float X, float Y, float Width, float Height) Absolute(ChartRect rect, float x, float y, float width, float height) =>
        (x + (float) rect.X * width, y + (float) rect.Y * height, (float) rect.Width * width, (float) rect.Height * height);

    static PlacedShape Rectangle(float x, float y, float width, float height, ChartPaint? fill, ChartStroke? line) =>
        Shape(x, y, width, height, fill, line, null);

    // An outline in its box, filled over that box and stroked
    static PlacedShape Shape(float x, float y, float width, float height, ChartPaint? fill, ChartStroke? line, IReadOnlyList<IReadOnlyList<(double X, double Y)>>? subpaths) =>
        new(
            x,
            y,
            width,
            height,
            new()
            {
                WidthPoints = width,
                HeightPoints = height,
                FillColorHex = fill?.ColorHex,
                FillAlpha = fill?.Alpha ?? 1,
                Gradient = fill?.Gradient,
                Pattern = fill?.Pattern,
                ImageData = fill?.Picture?.Data,
                ImageContentType = fill?.Picture?.ContentType,
                ImageCrop = fill?.Picture?.Crop,
                ImageTile = fill?.Picture?.Tile,
                ImageOpacity = fill?.Picture?.Opacity ?? 1,
                LineColorHex = line?.ColorHex,
                LineWidthPoints = line?.WidthPoints,
                LineAlpha = line?.Alpha ?? 1,
                Subpaths = subpaths
            });

    // A straight rule from one point to another, as a stroked two-point path in the box between them.
    static PlacedShape Rule(float x0, float y0, float x1, float y1, ChartStroke stroke)
    {
        var left = Math.Min(x0, x1);
        var top = Math.Min(y0, y1);
        var width = Math.Max(Math.Abs(x1 - x0), 0.01f);
        var height = Math.Max(Math.Abs(y1 - y0), 0.01f);
        return new(
            left,
            top,
            width,
            height,
            new()
            {
                WidthPoints = width,
                HeightPoints = height,
                LineColorHex = stroke.ColorHex,
                LineWidthPoints = stroke.WidthPoints,
                LineAlpha = stroke.Alpha,
                RoundCap = stroke.RoundCap,
                Subpaths = [[((x0 - left) / width, (y0 - top) / height), ((x1 - left) / width, (y1 - top) / height)]]
            });
    }

    IReadOnlyList<PlacedItem> Label(string text, ChartTextStyle style, float x, float y, float width, float height, TextAlignment alignment) =>
        layoutText([Paragraph(text, style, alignment)], x, y, width, height, CellVerticalAlignment.Center);

    float TextWidth(string text, ChartTextStyle style) =>
        measurer.MeasureParagraphNaturalWidth(Paragraph(text, style, TextAlignment.Left), 10000);

    float LineHeight(string text, ChartTextStyle style)
    {
        var lines = measurer.LayoutLines(Paragraph(text, style, TextAlignment.Left), 10000);
        if (lines.Count == 0)
        {
            return (float) style.SizePoints * 1.2f;
        }

        return lines.Sum(_ => _.Height);
    }

    internal static ParagraphElement Paragraph(string text, ChartTextStyle style, TextAlignment alignment) =>
        Paragraph([new(text, style)], alignment);

    internal static ParagraphElement Paragraph(IReadOnlyList<ChartTextRun> runs, TextAlignment alignment) =>
        new()
        {
            Runs =
            [
                .. runs.Select(_ => new Run
                {
                    Text = _.Text,
                    Properties = new()
                    {
                        FontFamily = _.Style.FontFamily,
                        FontSizePoints = _.Style.SizePoints,
                        ColorHex = _.Style.ColorHex,
                        Bold = _.Style.Bold,
                        Italic = _.Style.Italic,
                        Underline = _.Style.Underline
                    }
                })
            ],
            Properties = new()
            {
                Alignment = alignment,
                LineSpacingMultiplier = 1
            }
        };
}
