// A pie of pie and a bar of pie: the first pie with the points of the second plot drawn as one slice, and beside it the
// second plot, a pie or a stacked bar, that breaks that slice out.
sealed partial class ChartComposer
{
    /// <summary>
    /// Read off PowerPoint 16's PDFs of 65 charts (2026-12-25), of gaps from 0 to 500%, second plots from 5 to 200% and
    /// boxes of six shapes: every circle and bar is where these put it, to a tenth of a point.
    /// <list type="bullet">
    /// <item>The combined slice is centred at three o'clock, and the first pie's others run clockwise from its lower
    /// edge. The second pie starts its first slice at that same angle, and the bar stacks its points from the top.</item>
    /// <item>The second pie's radius is <c>secondPieSize</c> of the first's, and the bar is as wide as that and twice as
    /// high. The gap is <c>gapWidth</c> of the first's radius to a pie, and half that to a bar.</item>
    /// <item>The two stand centred in the box, the first pie as large as it holds both across, but no higher than it
    /// is. A second pie larger than the first runs out over the box's top and foot. A bar that would is as high as the
    /// box and half as wide, and the first pie half as high.</item>
    /// <item>Lines join the two only where the file has <c>c:serLines</c>, from the ends of the combined slice's rim:
    /// to the bar's corners, or as tangents to the second pie.</item>
    /// </list>
    /// The combined slice takes the colour of the point after the last, and is labelled as that point: its category is
    /// "Other". Labels are where a pie's are; the bar's, but for those told to be in it, are beside it.
    /// </summary>
    void OfPie(ChartModel chart, OfPieSplit split, (float X, float Y, float Width, float Height) box, List<PlacedItem> items)
    {
        var series = chart.Series[0];
        var values = series.Values.Select(_ => _ is > 0 ? _.Value : 0).ToList();
        var total = values.Sum();
        var second = split.SecondPlot.Where(_ => _ < values.Count && values[_] > 0).ToList();
        var apart = second.ToHashSet();
        var other = second.Sum(_ => values[_]);
        if (total <= 0 || other <= 0)
        {
            Pie(chart, box, box.X, box.Y, box.Width, box.Height, items);
            return;
        }

        var size = split.SecondSizePercent / 100;
        var gap = split.GapWidthPercent / 100 / (split.Bar ? 2 : 1);
        var radius = Math.Min(box.Height / 2, box.Width / (2 + gap + (split.Bar ? size : 2 * size)));
        var reach = radius * size;
        if (split.Bar && reach > box.Height / 2 + 0.001)
        {
            radius = box.Height / 4;
            reach = box.Height / 2;
        }

        if (radius <= 0)
        {
            return;
        }

        gap *= radius;
        var across = split.Bar ? reach : 2 * reach;
        var firstX = box.X + (box.Width - 2 * radius - gap - across) / 2 + radius;
        var middleY = box.Y + box.Height / 2;
        var otherSweep = other / total * 360;
        var turned = 90 + otherSweep / 2;
        List<PlacedItem> labels = [];

        // The first pie's own points, and then the second plot's
        List<PlacedItem> slices = [];
        var angle = turned;
        for (var point = 0; point < values.Count; point++)
        {
            if (values[point] > 0 && !apart.Contains(point))
            {
                var sweep = values[point] / total * 360;
                Place(point, values[point], firstX, radius, angle, sweep);
                angle += sweep;
            }
        }

        var secondX = firstX + radius + gap;
        var broken = new List<(double X, double Y, double Start, double Sweep)>();
        if (split.Bar)
        {
            Bar();
        }
        else
        {
            angle = turned;
            foreach (var point in second)
            {
                var sweep = values[point] / other * 360;
                var (x, y) = Place(point, values[point], secondX + reach, reach, angle, sweep);
                broken.Add((x, y, angle, sweep));
                angle += sweep;
            }
        }

        var combined = Place(values.Count, other, firstX, radius, 90 - otherSweep / 2, otherSweep);

        // PowerPoint draws the lines first, under the slices
        if (split.Join is { } line)
        {
            Join(-1, line);
            Join(1, line);
        }

        items.AddRange(slices);
        items.AddRange(labels);

        // A slice of either pie, and the middle it is drawn about. Each pie shrinks about its own as its slices are
        // pulled out of it.
        (double X, double Y) Place(int point, double value, double x, double whole, double start, double sweep)
        {
            var contour = SliceContour(start, sweep, 0);
            var held = PieExplosion.Shrink(whole, series.ExplosionPercent);
            var (left, top) = Pulled(series.Explosion(point), start + sweep / 2, contour, (float) (x - held), (float) (middleY - held), (float) (2 * held));
            AddShape(slices, Slice(left, top, (float) (2 * held), (float) (2 * held), PointPaint(chart, series, 0, point), series.Outline(point), contour));
            var middle = (X: left + held, Y: top + held);
            if (PointText(chart, series, point, value, total) is var (look, text))
            {
                var (block, labelX, labelY) = PieLabel(series, point, look, text, (float) middle.X, (float) middle.Y, held, start, sweep);
                LabelAt(block, series, point, labelX, labelY, 0, "ctr", labels);
            }

            return middle;
        }

        void Bar()
        {
            var top = middleY - reach;
            foreach (var point in second)
            {
                var height = values[point] / other * 2 * reach;
                var outline = series.Outline(point);
                if (PointPaint(chart, series, 0, point) is var fill &&
                    (fill != null || outline != null))
                {
                    slices.Add(Rectangle((float) secondX, (float) top, (float) reach, (float) height, fill, outline));
                }

                if (PointText(chart, series, point, values[point], total) is var (look, text))
                {
                    var middle = (X: (float) (secondX + reach / 2), Y: (float) (top + height / 2));
                    var (x, y, place) = look.Position switch
                    {
                        "ctr" => (middle.X, middle.Y, "ctr"),
                        "inEnd" => (middle.X, (float) top, "b"),
                        _ => ((float) (secondX + reach), middle.Y, "r")
                    };
                    LabelAt(SetLabel(series, point, look, text), series, point, x, y, labelClearance * shrunk, place, labels);
                }

                top += height;
            }
        }

        // From the upper end of the combined slice's rim (-1), or the lower
        void Join(int way, ChartStroke stroke)
        {
            var held = PieExplosion.Shrink(radius, series.ExplosionPercent);
            var (sine, cosine) = Math.SinCos((90 + way * otherSweep / 2) * Math.PI / 180);
            var from = (X: combined.X + held * sine, Y: combined.Y - held * cosine);
            var to = split.Bar ? (secondX, middleY + way * reach) : Tangent(from, way);
            items.Add(Rule((float) from.X, (float) from.Y, (float) to.Item1, (float) to.Item2, stroke));
        }

        // Where a line touches the second pie above or below, on the slice it has there
        (double, double) Tangent((double X, double Y) from, int way)
        {
            var held = PieExplosion.Shrink(reach, series.ExplosionPercent);
            var touched = (from.X, from.Y);
            foreach (var (x, y, start, sweep) in broken)
            {
                var far = double.Hypot(from.X - x, from.Y - y);
                if (far <= held)
                {
                    continue;
                }

                var towards = Math.Atan2(from.Y - y, from.X - x) - way * Math.Acos(held / far);
                touched = (x + held * Math.Cos(towards), y + held * Math.Sin(towards));
                var past = towards * 180 / Math.PI + 90 - start;
                if (past - Math.Floor(past / 360) * 360 <= sweep)
                {
                    break;
                }
            }

            return touched;
        }
    }
}
