/// <summary>
/// 3-D charts and surface charts. A 3-D bar, line, area or surface chart stands in a box (<see cref="ChartStage"/>)
/// that is drawn as PowerPoint 16 draws it: in perspective or with its axes at right angles
/// (<see cref="ChartCamera"/>), each face shaded by the way it is turned to the light (<see cref="ChartLight"/>), what
/// is further from the viewer under what is nearer. A 2-D surface chart is the same box seen from straight above.
///
/// A surface is split by value into bands at the value axis's major unit, each in its band's colour.
/// </summary>
sealed partial class ChartComposer
{
    // A surface's pieces are outlined in their own colour, this wide, so the antialiased edges where two
    // meet do not show the page through as a hairline.
    const double seam = 0.5;

    // How thick a 3-D line's ribbon is, for every 1 the chart is across (PowerPoint 16, 2026-12-25: 2pt in a chart
    // 760pt across, 1 in one of 367 and a half in one of 255)
    const double ribbon = 0.0025;

    // The most pieces a surface is cut into. One of more cells than that has every second, third and so on
    // of its points drawn.
    const int mostPieces = 50_000;

    // How steep the foot of the depth axis, or of the categories', has to be on the page for its labels to stand
    // beside it and not under it: as steep as this, or as the other where a line of them fits between two.
    const double steep = 40;
    const double steepEnough = 34;

    // The fewest steps the axis of a surface is given room for, however low it is
    const double fewestSurfaceSteps = 4;

    static readonly Vector3 rightwards = new(1, 0, 0);
    static readonly Vector3 upwards = new(0, 1, 0);
    static readonly Vector3 backwards = new(0, 0, 1);

    // The most steps the value axis of a 3-D chart takes. They go by the axis as it would stand with no labels to make
    // room for: in the box the chart's layout gives, or else inside the margins, in the proportions of the chart less
    // what is kept clear at the axes' ends. Up the chart that is two fewer than the lines of its labels that would fill
    // it. A surface is never given room for fewer than four, and it is for five where the axis is seen end on, from straight
    // above, and has no height. PowerPoint 16 (2026-12-27), 66 charts drawn at up to 52 sizes each.
    double Steps3D(ChartModel chart, int categoryCount, (float X, float Y, float Width, float Height) inner)
    {
        var box = PlotBox(chart, inner);
        if (box.Width <= 0 || box.Height <= 0)
        {
            return 1;
        }

        var view = chart.View3D!;
        var past = chart.PlotLayout == null ? 2 * (plotMargin - overhangMargin) * shrunk : 0;
        var stage = new ChartStage(chart, view, categoryCount, view.SeriesInRows ? chart.Series.Count : 1, shrunk, box, (box.Height + past) / (box.Width + past));
        var style = chart.ValueAxis?.Text ?? chart.Text;
        if (stage.Horizontal)
        {
            return StepsAcross(Math.Abs(stage.At(0, 1, stage.AcrossBack).X - stage.At(0, 0, stage.AcrossBack).X), style);
        }

        var tall = Math.Abs(stage.At(0, 1, stage.UprightBack).Y - stage.At(0, 0, stage.UprightBack).Y);
        var steps = Steps(tall / LineHeight("0", style) - 2);
        if (chart.Kind != ChartKind.Surface)
        {
            return steps;
        }

        return tall < shrunk ? 5 : Math.Max(steps, fewestSurfaceSteps);
    }

    /// <summary>
    /// A 3-D bar, line, area or surface chart. Clustered bars stand in one row; a standard 3-D chart, and
    /// every 3-D line, area or surface, stands each series in a row of its own, the first at the front.
    /// </summary>
    void Plot3D(ChartModel chart, (float X, float Y, float Width, float Height) inner, List<PlacedItem> items)
    {
        var view = chart.View3D!;
        var surface = chart.Kind == ChartKind.Surface;

        var valueAxis = surface ? BandAxis(chart) : chart.ValueAxis;
        chart = Measurable(chart, valueAxis);
        var categoryCount = CategoryCount(chart);
        if (categoryCount == 0)
        {
            return;
        }

        var rows = view.SeriesInRows ? chart.Series.Count : 1;
        var percent = Percent(chart);
        var valueStyle = valueAxis?.Text ?? chart.Text;
        var valueFormat = AxisFormat(valueAxis, percent ? "0%" : chart.Series[0].FormatCode);
        ChartScale values;
        List<double> ticks;
        List<string> valueLabels;

        void ScaleValues(double most)
        {
            values = AxisScale([chart], categoryCount, valueAxis, most, ChartPadding.None);
            ticks = values.Ticks();
            valueLabels = [.. ticks.Select(_ => TickText(chart, valueAxis, _, valueFormat))];
        }

        ScaleValues(Steps3D(chart, categoryCount, inner));
        var categoryAxis = chart.CategoryAxis;
        var categoryStyle = categoryAxis?.Text ?? chart.Text;
        var seriesAxis = chart.SeriesAxis;
        var seriesStyle = seriesAxis?.Text ?? chart.Text;
        var horizontal = chart is
        {
            Kind: ChartKind.Bar,
            Horizontal: true
        };
        var showValueLabels = valueAxis is {Deleted: false, ShowLabels: true};
        var showCategoryLabels = categoryAxis is not {Deleted: true} &&
                                 categoryAxis?.ShowLabels != false &&
                                 chart.AxisCategories.Count > 0 &&
                                 (view.RotateX >= 0 || horizontal);
        var showSeriesLabels = view.SeriesInRows &&
                               seriesAxis is {Deleted: false, ShowLabels: true} &&
                               view.RotateX >= 0;

        // Points on the category ticks (an area's, a surface's) span one category fewer than bands do, and
        // a surface's rows stand on the ticks of the depth axis always.
        var onTicks = chart.PointsOnTicks && categoryCount > 1;
        var span = onTicks ? categoryCount - 1 : categoryCount;
        var rowSpan = surface && rows > 1 ? rows - 1 : rows;

        double Along(int category) =>
            onTicks ? category / (double) span : (category + 0.5) / span;

        double Deep(int row) =>
            surface && rows > 1 ? row / (double) rowSpan : (row + 0.5) / rowSpan;

        double Up(double value) =>
            Math.Clamp(values.Fraction(value), 0, 1);

        // How high the categories' labels stand: at the level their axis crosses the values
        double Level() =>
            categoryAxis?.LabelPlace == ChartLabelPlace.Low ? 0 : Up(values.Crossing(categoryAxis));

        var categoryLabels = Labels(showCategoryLabels ? chart.AxisCategories : [], categoryAxis, categoryStyle);
        var seriesLabels = Labels(showSeriesLabels ? [.. chart.Series.Select((_, index) => _.Name ?? $"Series {index + 1}")] : [], seriesAxis, seriesStyle);
        var valueLine = LineHeight("0", valueStyle);

        // The labels take their room from the box, but not from one that the chart's layout gives as the axes' own.
        // How the box stands depends on what is left, and whether the depth axis's labels stand beside it or under it on that.
        var room = PlotBox(chart, inner);
        var margins = LabelMargins(chart);
        var boxed = chart is {PlotLayoutIsInner: true, PlotLayout: not null};
        var plot = room;
        var categorySide = 0;
        var seriesSide = 1;
        var valueSide = 0;
        ChartStage stage;
        for (var pass = 0;; pass++)
        {
            if (plot.Width <= 0 || plot.Height <= 0)
            {
                return;
            }

            stage = new(chart, view, categoryCount, rows, shrunk, plot);
            if (pass == 4)
            {
                break;
            }

            // The names of horizontal bars are where their values come from. Those along the foot go by how steep the
            // foot is, however high up their axis stands (PowerPoint 16, 2026-12-25, 35 charts turned all round).
            categorySide = horizontal
                ? stage.At(0, 0, stage.UprightBack).X <= stage.At(0, 1, stage.UprightBack).X ? -1 : 1
                : Side(stage, stage.At(0, 0, stage.AcrossBack), stage.At(1, 0, stage.AcrossBack), categoryCount, categoryStyle);
            valueSide = horizontal ? Side(stage, stage.At(0, 0, stage.AcrossBack), stage.At(0, 1, stage.AcrossBack), ticks.Count, valueStyle) : 0;
            var ends = Ends(stage);
            seriesSide = Side(stage, ends.Near, ends.Far, rows, seriesStyle);
            var fitted = Fitted();
            if (Math.Abs(fitted.X - plot.X) + Math.Abs(fitted.Y - plot.Y) + Math.Abs(fitted.Width - plot.Width) + Math.Abs(fitted.Height - plot.Height) < 0.05 * shrunk)
            {
                break;
            }

            plot = fitted;
        }

        // The foot of the depth axis, from its front to its back
        static ((float X, float Y) Near, (float X, float Y) Far) Ends(ChartStage at)
        {
            var side = at.Turned ? 0 : 1;
            return (at.Camera.At(at.Space(side, 0, 0)), at.Camera.At(at.Space(side, 0, 1)));
        }

        // What the labels leave of the room
        (float X, float Y, float Width, float Height) Fitted()
        {
            var bottom = room.Y + room.Height + margins.Under;
            var hanging = 0f;
            if (categorySide == 0 && showCategoryLabels)
            {
                var (from, to) = (stage.At(0, Level(), stage.AcrossBack), stage.At(1, Level(), stage.AcrossBack));
                categoryLabels.Fit(Math.Abs(to.X - from.X) / span, HalfUnder(bottom, Under(categoryStyle)));

                // Those of an axis that crosses higher up hang inside the chart
                var above = stage.At(0, 0, stage.AcrossBack).Y - from.Y;
                hanging = categoryLabels.Depth + Under(categoryStyle) - above;
            }

            if (seriesSide == 0 && showSeriesLabels)
            {
                var (from, to) = Ends(stage);
                seriesLabels.Fit(Math.Abs(to.X - from.X) / rowSpan, HalfUnder(bottom, Under(seriesStyle)));
                hanging = Math.Max(hanging, seriesLabels.Depth + Under(seriesStyle));
            }

            if (boxed)
            {
                // Long names push the foot up until they are inside the chart
                var lost = Math.Clamp(hanging - (bounds.Y + bounds.Height - room.Y - room.Height), 0, room.Height / 2);
                return (room.X, room.Y, room.Width, room.Height - (categoryLabels.Wrapped ? lost : 0));
            }

            float left = 0, top = 0, right = 0;
            if (showValueLabels && valueSide != 0)
            {
                // Beside a steep foot they take their width and nothing under it (the same charts, within 0.7pt)
                var taken = valueLabels.Max(_ => TextWidth(_, valueStyle)) + 0.61f * (float) valueStyle.SizePoints;
                (left, right) = valueSide < 0 ? (taken, 0f) : (0f, taken);
            }
            else if (showValueLabels && horizontal)
            {
                hanging = Math.Max(hanging, valueLine + Under(valueStyle));

                // The first of them and the last hang over the ends, and not in the margin (PowerPoint 16, 2026-12-25)
                left = TextWidth(valueLabels[0], valueStyle) / 2;
                right = TextWidth(valueLabels[^1], valueStyle) / 2;
            }
            else if (showValueLabels)
            {
                top = Math.Max(0, valueLine / 2 - margins.Over);
                hanging = Math.Max(hanging, valueLine / 2 - margins.Over + margins.Under);

                // Those on the right, of a chart turned half round, are given none and are cut off
                if (stage.At(0, 0, stage.UprightBack).X <= stage.At(1, 0, stage.UprightBack).X)
                {
                    left = Math.Max(0, valueLabels.Max(_ => TextWidth(_, valueStyle)) + Beside(valueStyle) - margins.Beside);
                }
            }

            // On the right they are given no room either
            if (showCategoryLabels && horizontal && categorySide < 0 && stage.At(0, Level(), stage.UprightBack).X is var axis)
            {
                var names = chart.AxisCategories.Max(_ => TextWidth(_, categoryStyle)) + Beside(categoryStyle);
                left = Math.Max(left, names - (axis - stage.At(0, 0, stage.UprightBack).X) - margins.Beside);
            }

            // Names beside an axis along the foot come out of the margin only where they are the series'
            Spare(seriesLabels, seriesStyle, seriesSide, margins.Beside);
            if (!horizontal)
            {
                Spare(categoryLabels, categoryStyle, categorySide, 0);
            }

            void Spare(CategoryLabels names, ChartTextStyle style, int side, float margin)
            {
                if (side == 0 || names.Count == 0)
                {
                    return;
                }

                var taken = Enumerable.Range(0, names.Count).Max(_ => TextWidth(names[_], style)) + 0.61f * (float) style.SizePoints - margin;
                left = side < 0 ? Math.Max(left, taken) : left;
                right = side > 0 ? Math.Max(right, taken) : right;
            }

            // Those that reach out past the first category or the last are given their room as if the axis went the
            // whole way across (PowerPoint 16, 2026-12-25: chart-3d-area's first date, and chart-surface's name)
            if (categorySide == 0 && showCategoryLabels)
            {
                (left, right) = categoryLabels.Overhang(room.Width, left, right, Along);
            }

            return (room.X + left, room.Y + top, room.Width - left - right, room.Height - top - Math.Max(0, hanging - margins.Under));
        }

        Walls(view, stage, items);
        if (valueAxis?.MajorGridlines is { } gridlines)
        {
            var side = stage.Turned ? 1 : 0;
            foreach (var up in ticks.Select(Up))
            {
                var points = horizontal
                    ? new[] {stage.Space(up, 0, 1 - stage.WallBack), stage.Space(up, 0, stage.WallBack), stage.Space(up, 1, stage.WallBack)}
                    : [stage.Space(side, up, 1 - stage.WallBack), stage.Space(side, up, stage.WallBack), stage.Space(1 - side, up, stage.WallBack)];
                for (var part = horizontal && !stage.FromAbove ? 1 : 0; part < 2; part++)
                {
                    AddRule(stage.Camera.At(points[part]), stage.Camera.At(points[part + 1]), gridlines, items);
                }
            }
        }

        // An axis that crosses the values higher up has its line at the front of the chart and at the back, and that of
        // the series' axis, even one that is deleted, joins them at both sides. The two further from the viewer are
        // under everything and the two nearer over it. That of horizontal bars, whose marks may be on the further one,
        // has the nearer at the foot of the values too (PowerPoint 16, 2026-12-25, 35 charts turned all round).
        var level = Up(values.Crossing(categoryAxis));
        var acrossBack = horizontal ? stage.UprightBack : stage.AcrossBack;
        var marksAreNear = acrossBack == stage.AcrossBack;
        var nearSide = stage.Turned ? 0 : 1;
        var categoryLine = categoryAxis is {Deleted: false} && (stage.FromAbove || horizontal) ? categoryAxis.Line : null;
        var sideLine = categoryLine != null && level > 0 ? seriesAxis?.Line : null;

        void CategoryLine(double at, bool marked)
        {
            if (marked)
            {
                EdgeLine(categoryAxis, Marks(categoryAxis, span), _ => stage.At(_, level, at), categorySide, items);
            }
            else
            {
                AddRule(stage.At(0, level, at), stage.At(1, level, at), categoryLine, items);
            }
        }

        if (categoryLine != null && (level > 0 || !marksAreNear))
        {
            CategoryLine(1 - stage.AcrossBack, !marksAreNear);
        }

        if (sideLine != null)
        {
            AddRule(stage.At(1 - nearSide, level, 0), stage.At(1 - nearSide, level, 1), sideLine, items);
        }

        // The data labels, set after every shape so none is drawn over, whatever is behind them (PowerPoint 16,
        // 2026-12-25, 39 charts at 9 and 18pt, at right angles and in perspective at five turns: within 1.4pt).
        List<PlacedItem> pointLabels = [];

        void PointLabel(int index, int point, double value, string place, (float X, float Y) at)
        {
            var series = chart.Series[index];
            if (PointText(chart, series, point, value, 0) is not var (look, text))
            {
                return;
            }

            LabelAt(SetLabel(series, point, look, text), series, point, at.X, at.Y, labelClearance * shrunk, place, pointLabels);
        }

        switch (chart.Kind)
        {
            case ChartKind.Bar:
                Bars3D(chart, stage, categoryCount, rows, percent, Up, values.Crossing(categoryAxis), items, PointLabel);
                break;
            case ChartKind.Area:
                Areas3D(chart, stage, categoryCount, rows, percent, Along, Up, values.Crossing(categoryAxis), items, pointLabels);
                break;
            case ChartKind.Surface:
                Surface3D(chart, stage, categoryCount, Along, Deep, Up, values, items);
                break;
            default:
                Lines3D(chart, stage, categoryCount, rows, Along, Up, items, PointLabel);
                break;
        }

        // The axes. The marks of one along the foot go straight down where its labels are under it, and out
        // where they are beside it.
        var valueBack = horizontal ? stage.AcrossBack : stage.UprightBack;
        if (!horizontal || stage.FromAbove)
        {
            EdgeLine(valueAxis, Marks(valueAxis, values, ticks), _ => stage.At(0, _, valueBack), horizontal ? valueSide : Aside(stage, stage.At(0, 0.5, valueBack)), items);
        }

        if (categoryLine != null)
        {
            if (level > 0 && stage.FromAbove)
            {
                // It is along the foot as well, with its marks where that is on the right of horizontal bars
                if (horizontal && categorySide > 0)
                {
                    EdgeLine(categoryAxis, Marks(categoryAxis, span), _ => stage.At(_, 0, acrossBack), categorySide, items);
                }
                else
                {
                    AddRule(stage.At(0, 0, acrossBack), stage.At(1, 0, acrossBack), categoryLine, items);
                }
            }

            CategoryLine(stage.AcrossBack, marksAreNear);
        }

        if (sideLine != null)
        {
            AddRule(stage.At(nearSide, level, 0), stage.At(nearSide, level, 1), sideLine, items);
        }

        if (stage.FromAbove)
        {
            EdgeLine(seriesAxis, Marks(seriesAxis, rowSpan), _ => stage.Camera.At(stage.Space(nearSide, 0, _)), seriesSide, items);
        }

        if (showValueLabels && horizontal)
        {
            var away = Away(valueStyle, stage.At(0, 0, stage.AcrossBack), stage.At(0, 1, stage.AcrossBack));
            foreach (var (tick, text) in ticks.Zip(valueLabels))
            {
                var at = stage.At(0, Up(tick), stage.AcrossBack);
                if (valueSide == 0)
                {
                    LabelsAlong([(text, at.X)], valueStyle, at.Y, false, items);
                }
                else
                {
                    LabelFrom(text, valueStyle, at.X + valueSide * away, at.Y, valueSide, items);
                }
            }
        }
        else if (showValueLabels)
        {
            foreach (var (tick, text) in ticks.Zip(valueLabels))
            {
                var at = stage.At(0, Up(tick), stage.UprightBack);
                var side = Aside(stage, at);
                LabelFrom(text, valueStyle, at.X + side * Beside(valueStyle), at.Y, side, items);
            }
        }

        if (showCategoryLabels && horizontal)
        {
            var line = LineHeight("0", categoryStyle);
            var band = Math.Abs(stage.At(1, 0, stage.UprightBack).Y - stage.At(0, 0, stage.UprightBack).Y) / span;
            var step = LabelStep(categoryAxis, line, band, categoryCount);
            for (var category = 0; category < Math.Min(categoryCount, chart.AxisCategories.Count); category += step)
            {
                var text = chart.AxisCategories[category];
                var at = stage.At(Along(category), Level(), stage.UprightBack);
                LabelFrom(text, categoryStyle, at.X + categorySide * Beside(categoryStyle), at.Y, categorySide, items);
            }
        }
        else
        {
            FootLabels(categoryLabels, categoryStyle, _ => stage.At(Along(_), Level(), stage.AcrossBack), stage.At(0, Level(), stage.AcrossBack), stage.At(1, Level(), stage.AcrossBack), categorySide, items);
        }

        var depthAxis = Ends(stage);
        FootLabels(seriesLabels, seriesStyle, _ => stage.Camera.At(stage.Space(stage.Turned ? 0 : 1, 0, Deep(_))), depthAxis.Near, depthAxis.Far, seriesSide, items);
        items.AddRange(pointLabels);
    }

    // Which side of the box a place on its edge is: right (1) or left (-1)
    static int Aside(ChartStage stage, (float X, float Y) place) =>
        place.X > stage.Camera.At(stage.Space(0.5, 0.5, 0.5)).X ? 1 : -1;

    // Which side of an axis along the foot of the box its labels stand: right of it, left, or (0) under it. They
    // stand beside one that is steep on the page (PowerPoint 16, 2026-12-25, 75 charts tilted by 0 to 90 degrees and
    // turned all round: under every axis up to 33 degrees, beside those of 34 with a line to a label
    // and all from 43).
    int Side(ChartStage stage, (float X, float Y) from, (float X, float Y) to, int count, ChartTextStyle style)
    {
        var (across, down) = (Math.Abs(to.X - from.X), Math.Abs(to.Y - from.Y));
        var slope = Math.Atan2(down, across) * 180 / Math.PI;
        return slope >= steep || slope >= steepEnough && (stage.RightAngled || down / count >= LineHeight("0", style))
            ? Aside(stage, ((from.X + to.X) / 2, 0))
            : 0;
    }

    // The labels of an axis along the foot of the box, each hung under its place or stood beside it. Under a slanted
    // axis an upright one hangs so much lower that its corner is as clear of it as its middle would be of a level
    // one. Beside the axis they are 0.73 of their size away, and more the less steep it is, so as to be clear of it
    // (PowerPoint 16, 2026-12-25, at 9 to 36pt within a point).
    void FootLabels(CategoryLabels labels, ChartTextStyle style, Func<int, (float X, float Y)> place, (float X, float Y) from, (float X, float Y) to, int side, List<PlacedItem> items)
    {
        if (side == 0)
        {
            var slope = Math.Abs((to.Y - from.Y) / Math.Max(Math.Abs(to.X - from.X), 1e-3f));
            foreach (var label in labels.Drawn)
            {
                var (x, y) = place(label.Category);
                var lower = labels.Rotation == 0 ? label.Width / 2 * slope : 0;
                items.AddRange(LabelItem(labels, label, style, x, y + Under(style) + lower));
            }

            return;
        }

        if (labels.Count == 0)
        {
            return;
        }

        var line = LineHeight("0", style);
        var step = LabelStep(null, line, Math.Abs(to.Y - from.Y) / labels.Count, labels.Count);
        var away = Away(style, from, to);
        for (var index = 0; index < labels.Count; index += step)
        {
            var (x, y) = place(index);
            LabelFrom(labels[index], style, x + side * away, y, side, items);
        }
    }

    static float Away(ChartTextStyle style, (float X, float Y) from, (float X, float Y) to) =>
        (float) style.SizePoints * (0.73f + 0.355f * Math.Abs((to.X - from.X) / (to.Y - from.Y)));

    // A label that starts at a place, or ends there, its lines about the middle of it: a flat chart's stand a little
    // higher (PowerPoint 16, 2026-12-25, at 9 to 36pt)
    void LabelFrom(string text, ChartTextStyle style, float x, float y, int side, List<PlacedItem> items)
    {
        var line = LineHeight("0", style);
        var width = TextWidth(text, style) + 2;
        var height = line * (text.Count(_ => _ == '\n') + 1);
        var top = y + (Cell(style) - line - height) / 2;
        items.AddRange(Label(text, style, side > 0 ? x : x - width, top, width, height, side > 0 ? TextAlignment.Left : TextAlignment.Right));
    }

    // An axis's line along an edge of the box, and its marks: level where its labels are to a side of it, and
    // otherwise straight down, as long as those of a flat chart's axis.
    void EdgeLine(ChartAxis? axis, AxisMarks marks, Func<double, (float X, float Y)> at, int side, List<PlacedItem> items)
    {
        if (axis is not {Deleted: false, Line: { } line})
        {
            return;
        }

        AddRule(at(0), at(1), line, items);
        var ascent = measurer.ExtentPoints(axis.Text.FontFamily, axis.Text.SizePoints, axis.Text.Bold, axis.Text.Italic).Ascent;
        var strokes = new List<(float, float, float, float)>();
        Add(marks.Minor, axis.MinorTicks, ascent / 4);
        Add(marks.Major, axis.MajorTicks, ascent / 3);
        AddRules(strokes, line, items);

        void Add(IReadOnlyList<double> places, ChartTickMark mark, float length)
        {
            if (mark == ChartTickMark.None)
            {
                return;
            }

            var before = mark == ChartTickMark.Outside ? 0 : length;
            var after = mark == ChartTickMark.Inside ? 0 : length;
            foreach (var place in places)
            {
                var (x, y) = at(place);
                strokes.Add(side == 0 ? (x, y - before, x, y + after) : (x - side * before, y, x + side * after, y));
            }
        }
    }

    static void AddRule((float X, float Y) from, (float X, float Y) to, ChartStroke stroke, List<PlacedItem> items) =>
        items.Add(Rule(from.X, from.Y, to.X, to.Y, stroke));

    // The two walls behind the chart and the floor under it, lit as its bars are
    static void Walls(ChartView3D view, ChartStage stage, List<PlacedItem> items)
    {
        var side = stage.Turned ? 1 : 0;
        var back = stage.WallBack;
        Face(stage, [stage.Space(0, 0, back), stage.Space(1, 0, back), stage.Space(1, 1, back), stage.Space(0, 1, back)], back > 0 ? -backwards : backwards, view.BackWall.FillHex, view.BackWall.Line, items);
        Face(stage, [stage.Space(side, 0, 0), stage.Space(side, 0, 1), stage.Space(side, 1, 1), stage.Space(side, 1, 0)], side > 0 ? -rightwards : rightwards, view.SideWall.FillHex, view.SideWall.Line, items);
        if (stage.FromAbove)
        {
            Face(stage, [stage.Space(0, 0, 0), stage.Space(1, 0, 0), stage.Space(1, 0, 1), stage.Space(0, 0, 1)], upwards, view.Floor.FillHex, view.Floor.Line, items);
        }
    }

    // One flat face, lit, where its front is to the viewer
    static void Face(ChartStage stage, IReadOnlyList<Vector3> points, Vector3 front, string? color, ChartStroke? line, List<PlacedItem> items)
    {
        if (color == null && line == null ||
            !stage.Camera.Sees(front, points[0]))
        {
            return;
        }

        var fill = color == null ? null : new ChartPaint(stage.Light.Lit(color, front));
        AddShape(items, Polygon([.. points.Select(stage.Camera.At)], fill, line));
    }

    // A 3-D chart's bars as boxes, those further from the viewer under those nearer
    static void Bars3D(
        ChartModel chart,
        ChartStage stage,
        int categoryCount,
        int rows,
        bool percent,
        Func<double, double> up,
        double baseline,
        List<PlacedItem> items,
        Action<int, int, double, string, (float X, float Y)> label)
    {
        var bars = new List<(Vector3 Low, Vector3 High, string Color, ChartStroke? Line)>();
        var stacked = Stacked(chart);
        var apart = rows == 1 && !stacked ? stage.BarWidth : 0;
        for (var category = 0; category < categoryCount; category++)
        {
            var total = percent ? chart.Series.Sum(_ => Math.Abs(At(_, category))) : 1;

            // Those above the axis and those under it pile up apart, as in a flat chart
            double above = 0;
            double below = 0;
            for (var index = 0; index < chart.Series.Count; index++)
            {
                var series = chart.Series[index];
                if (Drawn(chart, series, category) is not { } raw)
                {
                    continue;
                }

                var value = percent && total > 0 ? raw / total : raw;
                var from = !stacked ? baseline : value < 0 ? below : above;
                var to = stacked ? from + value : value;
                if (stacked && value < 0)
                {
                    below = to;
                }
                else if (stacked)
                {
                    above = to;
                }

                var (front, back) = stage.Row(rows > 1 ? index : 0);
                var first = category + (1 - stage.BarWidth - apart * (chart.Series.Count - 1)) / 2 + apart * index;
                var (left, right) = (first / categoryCount, (first + stage.BarWidth) / categoryCount);
                if (PointColor(series, category) is { } fill)
                {
                    var (one, other) = (stage.Place(left, up(from), front), stage.Place(right, up(to), back));
                    bars.Add((Vector3.Min(one, other), Vector3.Max(one, other), fill, series.Look(category).Line));
                }

                // Its label is in the middle of its front face where it is one of a stack. Any other is over that
                // middle, or under or beside it, clear of the bar's end where the face's first corner is.
                var end = stage.At(left, up(to), front);
                List<(float X, float Y)> face = [end, stage.At(left, up(from), front), stage.At(right, up(to), front), stage.At(right, up(from), front)];
                var middle = (X: (face.Min(_ => _.X) + face.Max(_ => _.X)) / 2, Y: (face.Min(_ => _.Y) + face.Max(_ => _.Y)) / 2);
                var falls = to < from;
                if (stacked)
                {
                    label(index, category, raw, "ctr", middle);
                }
                else if (stage.Horizontal)
                {
                    // Seen from behind, its values run to the left
                    var turned = stage.At(left, 1, front).X < stage.At(left, 0, front).X;
                    label(index, category, raw, falls == turned ? "r" : "l", (end.X, middle.Y));
                }
                else
                {
                    label(index, category, raw, falls ? "b" : "outEnd", (middle.X, end.Y));
                }
            }
        }

        // They stand clear of each other in rows, in each row side by side, and in each place over one another
        var eye = stage.Camera.Eye;
        foreach (var bar in bars
                     .OrderByDescending(_ => ChartStage.Gap(_.Low.Z, _.High.Z, eye.Z))
                     .ThenByDescending(_ => stage.Horizontal ? ChartStage.Gap(_.Low.Y, _.High.Y, eye.Y) : ChartStage.Gap(_.Low.X, _.High.X, eye.X))
                     .ThenByDescending(_ => stage.Horizontal ? ChartStage.Gap(_.Low.X, _.High.X, eye.X) : ChartStage.Gap(_.Low.Y, _.High.Y, eye.Y)))
        {
            Box(stage, bar.Low, bar.High, bar.Color, bar.Line, items);
        }
    }

    // The faces of a box that are seen: three of them at most
    static void Box(ChartStage stage, Vector3 low, Vector3 high, string color, ChartStroke? line, List<PlacedItem> items)
    {
        Vector3 Corner(int right, int top, int back) =>
            new(right > 0 ? high.X : low.X, top > 0 ? high.Y : low.Y, back > 0 ? high.Z : low.Z);

        for (var far = 0; far <= 1; far++)
        {
            var way = far > 0 ? 1 : -1;
            Face(stage, [Corner(far, 0, 0), Corner(far, 0, 1), Corner(far, 1, 1), Corner(far, 1, 0)], way * rightwards, color, line, items);
            Face(stage, [Corner(0, far, 0), Corner(1, far, 0), Corner(1, far, 1), Corner(0, far, 1)], way * upwards, color, line, items);
            Face(stage, [Corner(0, 0, far), Corner(1, 0, far), Corner(1, 1, far), Corner(0, 1, far)], way * backwards, color, line, items);
        }
    }

    // The rows of a chart, those further from the viewer first
    static IEnumerable<int> FromTheBack(ChartStage stage, int rows) =>
        Enumerable.Range(0, rows).OrderByDescending(_ =>
        {
            var (front, back) = stage.Row(_);
            return ChartStage.Gap(stage.Space(0, 0, front).Z, stage.Space(0, 0, back).Z, stage.Camera.Eye.Z);
        });

    // A 3-D line chart's series as ribbons, each lying in its row and a little thick. They are filled as its bars
    // would be, not in the colour of its line, which outlines them.
    static void Lines3D(ChartModel chart, ChartStage stage, int categoryCount, int rows, Func<int, double> along, Func<double, double> up, List<PlacedItem> items, Action<int, int, double, string, (float X, float Y)> label)
    {
        var levels = Levels(chart, categoryCount);
        foreach (var row in FromTheBack(stage, rows))
        {
            // Those that stack share the one row
            foreach (var index in rows > 1 ? [row] : Enumerable.Range(0, chart.Series.Count))
            {
                var series = chart.Series[index];
                var level = levels[index];
                var (front, back) = stage.Row(row);
                List<List<(double Along, double Up)>> runs = [[]];
                for (var category = 0; category < categoryCount; category++)
                {
                    if (level[category] is { } at)
                    {
                        runs[^1].Add((along(category), up(at)));
                        if (Drawn(chart, series, category) is { } value)
                        {
                            label(index, category, value, "r", stage.At(along(category), up(at), (front + back) / 2));
                        }
                    }
                    else if (!Passed(chart, series, category))
                    {
                        runs.Add([]);
                    }
                }

                if (series.Fill == null)
                {
                    continue;
                }

                var color = series.Fill.ColorHex ?? series.ColorHex;
                foreach (var run in runs.Where(_ => _.Count > 1))
                {
                    Ribbon(stage, run, front, back, color, series.Line, items);
                }
            }
        }
    }

    // A thin band through points in a row, its stretches from the furthest
    static void Ribbon(ChartStage stage, List<(double Along, double Up)> run, double front, double back, string color, ChartStroke? line, List<PlacedItem> items)
    {
        var points = run.ConvertAll(_ => stage.Space(_.Along, _.Up, 0));
        var tops = new List<Vector3>();
        for (var index = 1; index < points.Count; index++)
        {
            var way = Vector3.Normalize(points[index] - points[index - 1]);
            tops.Add(new(-way.Y, way.X, 0));
        }

        // Half its thickness off a point, where the edges of the stretches on both sides of it meet
        Vector3 Off(int point)
        {
            var before = tops[Math.Max(point - 1, 0)];
            var after = tops[Math.Min(point, tops.Count - 1)];
            var both = before + after;
            return both / Math.Max(Vector3.Dot(both, before), 0.25f) * (float) (ribbon / 2);
        }

        Vector3 At(int point, int side, double depth) =>
            points[point] with {Z = stage.Space(0, 0, depth).Z} + side * Off(point);

        var eye = stage.Camera.Eye.X;
        foreach (var index in Enumerable.Range(1, points.Count - 1).OrderByDescending(_ => ChartStage.Gap(points[_ - 1].X, points[_].X, eye)))
        {
            var before = index - 1;
            Face(stage, [At(before, 1, front), At(index, 1, front), At(index, 1, back), At(before, 1, back)], tops[before], color, line, items);
            Face(stage, [At(before, -1, front), At(index, -1, front), At(index, -1, back), At(before, -1, back)], -tops[before], color, line, items);
            Face(stage, [At(before, -1, front), At(index, -1, front), At(index, 1, front), At(before, 1, front)], -backwards, color, line, items);
            Face(stage, [At(before, -1, back), At(index, -1, back), At(index, 1, back), At(before, 1, back)], backwards, color, line, items);
        }

        End(0, -rightwards);
        End(points.Count - 1, rightwards);

        void End(int point, Vector3 way) =>
            Face(stage, [At(point, -1, front), At(point, 1, front), At(point, 1, back), At(point, -1, back)], way, color, line, items);
    }

    // A 3-D area chart's series as slabs. Stacked series share a row, each standing on the one before.
    void Areas3D(ChartModel chart, ChartStage stage, int categoryCount, int rows, bool percent, Func<int, double> along, Func<double, double> up, double baseline, List<PlacedItem> items, List<PlacedItem> labels)
    {
        var stacked = Stacked(chart);
        var below = new double[categoryCount];
        var slabs = new List<(double[] Bottom, double[] Top)>();
        foreach (var series in chart.Series)
        {
            var top = new double[categoryCount];
            for (var category = 0; category < categoryCount; category++)
            {
                var value = At(series, category);
                if (percent)
                {
                    var total = chart.Series.Sum(_ => Math.Abs(At(_, category)));
                    value = total > 0 ? value / total : 0;
                }

                top[category] = stacked ? below[category] + value : value;
            }

            slabs.Add((stacked ? below : Enumerable.Repeat(baseline, categoryCount).ToArray(), top));
            if (stacked)
            {
                below = top;
            }
        }

        foreach (var row in FromTheBack(stage, rows))
        {
            // From above the lowest of those that stack is furthest off, and from below the highest
            var shared = Enumerable.Range(0, chart.Series.Count);
            foreach (var index in rows > 1 ? [row] : stage.FromAbove ? shared : shared.Reverse())
            {
                var series = chart.Series[index];
                if (series.Fill != null)
                {
                    var (front, back) = stage.Row(row);
                    Slab(slabs[index].Bottom, slabs[index].Top, front, back, series.Fill.ColorHex ?? series.ColorHex, series.Line);
                    AreaLabels(chart, series, [.. Enumerable.Range(0, categoryCount).Select(_ => stage.At(along(_), (up(slabs[index].Bottom[_]) + up(slabs[index].Top[_])) / 2, (front + back) / 2))], labels);
                }
            }
        }

        void Slab(double[] bottom, double[] top, double front, double back, string color, ChartStroke? line)
        {
            var last = categoryCount - 1;
            var eye = stage.Camera.Eye.X;
            foreach (var category in Enumerable.Range(1, last).OrderByDescending(_ => ChartStage.Gap(stage.Space(along(_ - 1), 0, 0).X, stage.Space(along(_), 0, 0).X, eye)))
            {
                foreach (var (edge, side) in new[] {(bottom, -1), (top, 1)})
                {
                    var from = stage.Space(along(category - 1), up(edge[category - 1]), front);
                    var to = stage.Space(along(category), up(edge[category]), front);
                    var way = Vector3.Normalize(to - from);
                    Face(stage, [from, to, stage.Space(along(category), up(edge[category]), back), stage.Space(along(category - 1), up(edge[category - 1]), back)], side * new Vector3(-way.Y, way.X, 0), color, line, items);
                }
            }

            foreach (var (category, way) in new[] {(0, -rightwards), (last, rightwards)})
            {
                Face(stage, [stage.Space(along(category), up(bottom[category]), front), stage.Space(along(category), up(bottom[category]), back), stage.Space(along(category), up(top[category]), back), stage.Space(along(category), up(top[category]), front)], way, color, line, items);
            }

            foreach (var (depth, way) in new[] {(back, backwards), (front, -backwards)})
            {
                List<Vector3> face =
                [
                    .. Enumerable.Range(0, categoryCount).Select(_ => stage.Space(along(_), up(top[_]), depth)),
                    .. Enumerable.Range(0, categoryCount).Reverse().Select(_ => stage.Space(along(_), up(bottom[_]), depth))
                ];
                Face(stage, face, way, color, line, items);
            }
        }
    }

    // A 3-D surface: each cell of the grid of categories and series split into two triangles, and each
    // triangle into the parts of it in each band, the cells from the furthest.
    void Surface3D(ChartModel chart, ChartStage stage, int categoryCount, Func<int, double> along, Func<int, double> deep, Func<double, double> up, ChartScale scale, List<PlacedItem> items)
    {
        var bands = Bands(chart, scale);
        var (across, back) = (new List<int>(), new List<int>());
        for (var step = 1;; step++)
        {
            across = Every(categoryCount, step);
            back = Every(chart.Series.Count, step);
            if (Pieces(chart, across, back, bands) <= mostPieces || step > Math.Max(categoryCount, chart.Series.Count))
            {
                break;
            }
        }

        var eye = stage.Camera.Eye;
        var columns = Enumerable.Range(1, Math.Max(0, across.Count - 1))
            .OrderByDescending(_ => ChartStage.Gap((float) along(across[_ - 1]) - 0.5f, (float) along(across[_]) - 0.5f, eye.X))
            .ToList();
        foreach (var row in Enumerable.Range(1, Math.Max(0, back.Count - 1))
                     .OrderByDescending(_ => ChartStage.Gap(stage.Space(0, 0, deep(back[_ - 1])).Z, stage.Space(0, 0, deep(back[_])).Z, eye.Z)))
        {
            foreach (var column in columns)
            {
                foreach (var triangle in CellTriangles(chart, (across[column - 1], across[column]), (back[row - 1], back[row]))
                             .Select(_ => _.ConvertAll(corner => (Point: stage.Space(along(corner.Category), up(corner.Value), deep(corner.Row)), corner.Value)))
                             .OrderByDescending(Away))
                {
                    var front = Vector3.Normalize(Vector3.Cross(triangle[1].Point - triangle[0].Point, triangle[2].Point - triangle[0].Point));
                    if (float.IsNaN(front.X))
                    {
                        continue;
                    }

                    // It is lit on whichever side is seen
                    front = stage.Camera.Sees(front, triangle[0].Point) ? front : -front;
                    foreach (var (low, high, color) in Spanned(bands, triangle.Min(_ => _.Value), triangle.Max(_ => _.Value)))
                    {
                        var piece = Clip(triangle, low, high);
                        if (piece.Count >= 3)
                        {
                            var (fill, line, _) = chart.Style.Band(color, chart.Wireframe);
                            var lit = fill == null ? null : stage.Light.Lit(color, front);
                            line = line == null
                                ? new(lit ?? color, seam * shrunk, 1)
                                : line with
                                {
                                    WidthPoints = line.WidthPoints * shrunk
                                };
                            AddShape(items, Polygon([.. piece.Select(_ => stage.Camera.At(_.Point))], lit, line));
                        }
                    }
                }
            }
        }

        // How far a cell's triangle is on the other side of the upright through its longest edge, which it shares
        // with the other: the one the viewer is not on is under it
        float Away(List<(Vector3 Point, double Value)> triangle)
        {
            var edge = triangle[2].Point - triangle[0].Point;
            var outwards = Vector3.Cross(edge, upwards);
            var own = Vector3.Dot(triangle[1].Point - triangle[0].Point, outwards);
            return -Math.Sign(own) * Math.Sign(Vector3.Dot(eye - triangle[0].Point, outwards));
        }

        // The points of so many that are drawn, always the last with them
        static List<int> Every(int count, int step)
        {
            var kept = Enumerable.Range(0, (count - 1) / step + 1).Select(_ => _ * step).ToList();
            if (kept[^1] != count - 1)
            {
                kept.Add(count - 1);
            }

            return kept;
        }
    }

    // How many pieces a surface of these points comes to
    static long Pieces(ChartModel chart, List<int> across, List<int> back, List<(double Low, double High, string Color)> bands)
    {
        var pieces = 0L;
        for (var row = 1; row < back.Count; row++)
        {
            for (var column = 1; column < across.Count; column++)
            {
                foreach (var triangle in CellTriangles(chart, (across[column - 1], across[column]), (back[row - 1], back[row])))
                {
                    pieces += Spanned(bands, triangle.Min(_ => _.Value), triangle.Max(_ => _.Value)).Count();
                }

                if (pieces > mostPieces)
                {
                    return pieces;
                }
            }
        }

        return pieces;
    }

    // The bands that reach between two values
    static IEnumerable<(double Low, double High, string Color)> Spanned(List<(double Low, double High, string Color)> bands, double least, double most)
    {
        if (bands.Count == 0)
        {
            return [];
        }

        var step = bands[0].High - bands[0].Low;
        var first = (int) Math.Clamp(Math.Floor((least - bands[0].Low) / step - 1e-6), 0, bands.Count);
        var last = (int) Math.Clamp(Math.Ceiling((most - bands[0].Low) / step + 1e-6), 0, bands.Count);
        return bands.Skip(first).Take(last - first);
    }

    /// <summary>
    /// A surface chart's bands: one for each major unit of its value axis, from the lowest, each in its
    /// <c>c:bandFmt</c> colour or else the one its style has for a series of that place among so many. Those that no
    /// value reaches count too (PowerPoint 16, 2026-12-27).
    /// </summary>
    internal static List<(double Low, double High, string Color)> Bands(ChartModel chart, ChartScale scale)
    {
        var lows = new List<double>();
        for (var low = scale.Minimum; low < scale.Maximum - scale.Step * 1e-6 && lows.Count < mostTicks; low += scale.Step)
        {
            lows.Add(low);
        }

        return
        [
            .. lows.Select((low, index) => (low, low + scale.Step, chart.BandFills.GetValueOrDefault(index) ?? chart.Style.Color(index, lows.Count)))
        ];
    }

    // The two triangles a cell of a surface splits into, between two categories and two series: along the diagonal
    // whose ends stand higher together (PowerPoint 16, 2026-12-25, in all of 232 cells). Each has that diagonal
    // from its first corner to its last. A cell with a missing corner draws nothing.
    static IEnumerable<List<(int Category, int Row, double Value)>> CellTriangles(ChartModel chart, (int From, int To) categories, (int From, int To) rows)
    {
        double? Corner(int row, int category)
        {
            var points = chart.Series[row].Values;
            return category < points.Count ? points[category] : null;
        }

        if (Corner(rows.From, categories.From) is not { } first ||
            Corner(rows.From, categories.To) is not { } second ||
            Corner(rows.To, categories.To) is not { } third ||
            Corner(rows.To, categories.From) is not { } fourth)
        {
            yield break;
        }

        var a = (categories.From, rows.From, first);
        var b = (categories.To, rows.From, second);
        var c = (categories.To, rows.To, third);
        var d = (categories.From, rows.To, fourth);
        if (first + third >= second + fourth)
        {
            yield return [a, b, c];
            yield return [a, d, c];
            yield break;
        }

        yield return [b, a, d];
        yield return [b, c, d];
    }

    // The part of a triangle whose value lies between low and high, the value varying linearly across it:
    // clipped against each bound in turn (Sutherland-Hodgman).
    static List<(Vector3 Point, double Value)> Clip(List<(Vector3 Point, double Value)> polygon, double low, double high)
    {
        static List<(Vector3 Point, double Value)> Keep(List<(Vector3 Point, double Value)> points, Func<double, bool> inside, double bound)
        {
            var kept = new List<(Vector3 Point, double Value)>();
            for (var index = 0; index < points.Count; index++)
            {
                var current = points[index];
                var next = points[(index + 1) % points.Count];
                if (inside(current.Value))
                {
                    kept.Add(current);
                }

                if (inside(current.Value) != inside(next.Value))
                {
                    var share = (bound - current.Value) / (next.Value - current.Value);
                    kept.Add((Vector3.Lerp(current.Point, next.Point, (float) share), bound));
                }
            }

            return kept;
        }

        // An edge is added up a step at a time, so that ten steps of 0.2 end a hair short of 2
        var hair = (high - low) * 1e-6;
        var above = Keep(polygon, _ => _ >= low - hair, low);
        if (above.Count < 3)
        {
            return above;
        }

        return Keep(above, _ => _ <= high + hair, high);
    }

    // How thick a 3-D pie is, for every 1 it is across, before c:hPercent has its say
    const float pieThickness = 0.12f;

    // How much of its width the outline of a 3-D pie's slice is drawn with, in a pie as wide as its plot: the lines
    // between two slices are 3.0, 3.3, 3.3, 3.1, 2.0, 2.0 and 1.4pt of 8 in pies 731, 391, 275, 799, 471, 428 and
    // 347pt across, in plots of 818, 398, 278, 818, 818, 818 and 818 (PowerPoint 16, 2026-12-25)
    const double pieOutline = 0.41;

    // A 3-D pie: a disc 0.12 of its width thick, by c:hPercent, tilted and in perspective as any other 3-D chart but
    // fitted to its own rims, and lit from over the viewer's left shoulder. It is never drawn at right angles, a turn
    // only starts its first slice elsewhere, and its depth percent counts for nothing. One with slices pulled out is
    // fitted to the disc that would hold all of them pulled out as far as the furthest. Read off PowerPoint 16's
    // pictures (2026-12-25) of 36 pies tilted by 5 to 90 degrees in boxes of three shapes: their extents within 0.7pt.
    void Pie3D(ChartModel chart, (float X, float Y, float Width, float Height) box, List<PlacedItem> items)
    {
        var view = chart.View3D!;
        var series = chart.Series[0];
        var values = series.Values.Select(_ => _ is > 0 ? _.Value : 0).ToList();
        var total = values.Sum();
        if (total <= 0 || box.Width <= 0 || box.Height <= 0)
        {
            return;
        }

        var furthest = Enumerable.Range(0, values.Count).Where(_ => values[_] > 0).Max(series.Explosion);
        var thickness = pieThickness * (float) ((view.HeightPercent ?? 100) / 100);
        var camera = ChartCamera.Of(view, 0.5 * (1 + furthest / 100), thickness, box);
        var across = camera.At(new(0.5f, 0, 0)).X - camera.At(new(-0.5f, 0, 0)).X;
        var light = ChartLight.OnPie(camera);
        var angle = view.RotateY;
        var under = new List<PlacedItem>();
        var over = new List<PlacedItem>();
        var apart = new List<(double Near, List<PlacedItem> Items)>();
        var labels = new List<PlacedItem>();
        for (var point = 0; point < values.Count; point++)
        {
            if (values[point] <= 0)
            {
                continue;
            }

            var sweep = values[point] / total * 360;
            var halfway = angle + sweep / 2;
            var pulled = Around(halfway) * (float) (series.Explosion(point) / 200);

            // Pulled apart, the slices are drawn whole from the furthest, each with its cut sides
            var (sides, tops) = (under, over);
            if (furthest > 0)
            {
                sides = [];
                tops = sides;
                apart.Add((pulled.Z + Around(halfway).Z / 1000, sides));
            }

            var line = series.Look(point).Line is { } outlined
                ? outlined with
                {
                    WidthPoints = outlined.WidthPoints * pieOutline * across / box.Width
                }
                : null;
            if (PointColor(series, point) is { } fill)
            {
                if (furthest > 0 && sweep < 360)
                {
                    Cut(angle, -1);
                    Cut(angle + sweep, 1);
                }

                Rim(angle, sweep, fill);
            }

            // The end that is seen, its middle left out where it is all the pie
            var steps = Math.Max(2, (int) Math.Ceiling(sweep / 2));
            foreach (var way in new[] {1, -1})
            {
                var end = way * upwards;
                if (camera.Sees(end, pulled + end * thickness / 2) &&
                    series.Look(point).Fill is var paint &&
                    (paint != null || line != null))
                {
                    List<(float X, float Y)> outline = [.. Enumerable.Range(0, steps + 1).Select(_ => Edge(angle + sweep * _ / steps, way))];
                    if (sweep < 360 - 1e-6)
                    {
                        outline.Add(camera.At(pulled + end * thickness / 2));
                    }

                    if (paint is {Picture: null, Gradient: null, Pattern: null, ColorHex: { } color})
                    {
                        paint = paint with
                        {
                            ColorHex = light.Lit(color, end)
                        };
                    }

                    AddShape(tops, Polygon(outline, paint, line));
                }
            }

            if (PointText(chart, series, point, values[point], total) is var (look, text))
            {
                var (block, x, y) = TiltedPieLabel(series, point, look, text, camera, pulled, thickness, angle, sweep);
                LabelAt(block, series, point, x, y, 0, "ctr", labels);
            }

            angle += sweep;

            (float X, float Y) Edge(double degrees, int way) =>
                camera.At(pulled + Around(degrees) / 2 + upwards * way * thickness / 2);

            // The side of a cut, from the pie's middle to its rim. PowerPoint lights it as if it faced into its slice.
            void Cut(double degrees, int way)
            {
                var outwards = Around(degrees);
                var front = new Vector3(outwards.Z, 0, -outwards.X) * way;
                if (camera.Sees(front, pulled))
                {
                    AddShape(sides, Polygon([camera.At(pulled + upwards * thickness / 2), Edge(degrees, 1), Edge(degrees, -1), camera.At(pulled - upwards * thickness / 2)], new ChartPaint(light.Lit(fill, -front)), line));
                }
            }

            // The rim as far as it is seen, its shade changing across it
            void Rim(double start, double round, string color)
            {
                var parts = Math.Max(2, (int) Math.Ceiling(round / 2));
                var seen = new List<double>();
                for (var part = 0; part <= parts; part++)
                {
                    var degrees = start + round * part / parts;
                    if (camera.Sees(Around(degrees), pulled + Around(degrees) / 2))
                    {
                        seen.Add(degrees);
                    }

                    if ((part == parts || seen.Count > 0 && seen[^1] < degrees) && seen.Count > 1)
                    {
                        AddShape(sides, Polygon([.. seen.Select(_ => Edge(_, 1)), .. Enumerable.Reverse(seen).Select(_ => Edge(_, -1))], Shaded(seen), line));
                    }

                    if (seen.Count > 0 && seen[^1] < degrees)
                    {
                        seen = [];
                    }
                }

                ChartPaint Shaded(List<double> across)
                {
                    var from = Math.Min(Edge(across[0], 1).X, Edge(across[^1], 1).X);
                    var width = Math.Abs(Edge(across[^1], 1).X - Edge(across[0], 1).X);
                    var stops = across
                        .Select(_ => new GradientStop(width > 0 ? Math.Clamp((Edge(_, 1).X - from) / width, 0, 1) : 0, light.Lit(color, Around(_)), 1))
                        .OrderBy(_ => _.Position)
                        .ToList();
                    return new(light.Lit(color, Around((across[0] + across[^1]) / 2)))
                    {
                        Gradient = new()
                        {
                            StartColorHex = stops[0].ColorHex,
                            EndColorHex = stops[^1].ColorHex,
                            Stops = [new(0, stops[0].ColorHex, 1), .. stops.Where(_ => _.Position is > 0 and < 1), new(1, stops[^1].ColorHex, 1)],
                            DirectionDegrees = 0
                        }
                    };
                }
            }
        }

        items.AddRange(furthest > 0 ? apart.OrderByDescending(_ => _.Near).SelectMany(_ => _.Items) : under);
        items.AddRange(over);
        items.AddRange(labels);
    }

    // Adds a shape that may have come out empty (a polygon with no area, a series that paints nothing).
    static void AddShape(List<PlacedItem> items, PlacedShape? shape)
    {
        if (shape != null)
        {
            items.Add(shape);
        }
    }
}
