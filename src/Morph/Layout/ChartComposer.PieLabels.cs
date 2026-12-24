// Where the labels of a flat pie's slices stand. Read off PowerPoint 16's PDFs of 200 pies of 54 to 250pt of radius,
// labels at 12, 24 and 48pt (2026-12-25): the places a file names are exact to a tenth of a point, and those bestFit
// finds in a slice are within a point where the label has one line or two.
sealed partial class ChartComposer
{
    // From the rim to a label that fits in its slice, and from the chart's edge to one that does not
    const float labelToRim = 3.75f;

    // How many ways of breaking a label into narrower lines are tried
    const int labelBreaks = 20;

    /// <summary>
    /// A slice's label in its lines, and the middle of its box by <c>c:dLblPos</c>: half way out, against the rim
    /// inside or outside, or where the label fits best, which is also where one goes that names no place. That is in
    /// its slice, broken into the widest lines that go in there, and past the rim where none do.
    /// </summary>
    (DataLabelBlock Block, float X, float Y) PieLabel(ChartSeries series, int point, ChartDataLabels look, string text, float centreX, float centreY, double radius, double start, double sweep)
    {
        var middle = (start + sweep / 2) * Math.PI / 180;
        var (sine, cosine) = (Math.Sin(middle), Math.Cos(middle));
        var block = SetLabel(series, point, look, text);
        var (x, y) = look.Position switch
        {
            "ctr" => (sine * radius / 2, cosine * radius / 2),
            "inEnd" => InsideEnd(),
            "outEnd" => Outside(1.0508, 1.04),
            _ => Best()
        };
        return (block, centreX + (float) x, centreY - (float) y);

        (double X, double Y) Best()
        {
            foreach (var broken in Broken(series, point, look, text, block))
            {
                if (InSlice(broken.Across / 2.0, broken.Down / 2.0) is { } place)
                {
                    block = broken;
                    return place;
                }
            }

            return Beside(Outside(1.02, 1.02));
        }

        // Out along the slice's middle until its box ends short of the rim there
        (double X, double Y) InsideEnd()
        {
            var ends = Math.Min(
                Math.Abs(sine) < 1e-6 ? double.MaxValue : block.Across / 2 / Math.Abs(sine),
                Math.Abs(cosine) < 1e-6 ? double.MaxValue : block.Down / 2 / Math.Abs(cosine));
            var at = radius * 26 / 27 - ends;
            return (sine * at, cosine * at);
        }

        // Past the rim, over the middle of its slice at the top and the foot of the pie and beside it at the sides
        (double X, double Y) Outside(double beside, double over)
        {
            var aside = Math.Abs(cosine) <= 3 * Math.Abs(sine) ? 1 : 3 * Math.Abs(sine / cosine);
            var above = Math.Abs(sine) <= Math.Abs(cosine) ? 1 : Math.Abs(cosine / sine);
            return (
                beside * radius * sine + Math.Sign(sine) * aside * 0.51 * block.Across,
                over * radius * cosine + Math.Sign(cosine) * above * block.Down / 2);
        }

        // Kept in the chart, and where that takes it down over the pie, to the side of it. PowerPoint also moves apart
        // the labels of small slices beside each other, by a rule not found, and joins each it moves to its slice.
        (double X, double Y) Beside((double X, double Y) place)
        {
            static double Held(double at, double least, double most) =>
                Math.Max(least, Math.Min(at, most));

            var (across, down, edge) = (block.Across / 2.0, block.Down / 2.0, labelToRim * shrunk);

            double Across(double at) =>
                Held(at, bounds.X + edge + across - centreX, bounds.X + bounds.Width - edge - across - centreX);

            var x = Across(place.X);
            var y = Held(place.Y, centreY - bounds.Y - bounds.Height + edge + down, centreY - bounds.Y - edge - down);
            var near = Math.Max(Math.Abs(y) - down, 0);
            var clear = radius + shrunk;
            if (near < clear &&
                double.Hypot(Math.Max(Math.Abs(x) - across, 0), near) < clear)
            {
                x = Across(Math.CopySign(Math.Sqrt(clear * clear - near * near) + across, sine));
            }

            return (x, y);
        }

        // As deep in its slice's corner as it goes, against both its sides, and from there out along the slice's
        // middle, by what its furthest corner then leaves of the radius. Null where it is too big for the slice. A
        // slice of half the pie or more holds a corner of the box at the pie's middle, or one side's middle.
        (double X, double Y)? InSlice(double across, double down)
        {
            var (x, y) = (Towards(sine) * across, Towards(cosine) * down);
            if (sweep < 179.99)
            {
                var half = sweep * Math.PI / 360;
                var (first, last) = (start * Math.PI / 180, (start + sweep) * Math.PI / 180);
                var fromFirst = Math.Abs(Math.Cos(first)) * across + Math.Abs(Math.Sin(first)) * down;
                var fromLast = Math.Abs(Math.Cos(last)) * across + Math.Abs(Math.Sin(last)) * down;
                var aside = (fromFirst - fromLast) / (2 * Math.Cos(half));
                var along = (fromFirst + fromLast) / (2 * Math.Sin(half));
                (x, y) = (sine * along + cosine * aside, cosine * along - sine * aside);
            }

            var room = radius - labelToRim * shrunk - double.Hypot(Math.Abs(x) + across, Math.Abs(y) + down);
            return room >= 0 ? (x + sine * room, y + cosine * room) : null;
        }

        static int Towards(double side) => Math.Abs(side) < 1e-6 ? 0 : Math.Sign(side);
    }

    // A label as it is, and then in lines each time narrower, no word broken and nothing left out
    IEnumerable<DataLabelBlock> Broken(ChartSeries series, int point, ChartDataLabels look, string text, DataLabelBlock block)
    {
        yield return block;
        if (!look.Wraps ||
            block.Text != text ||
            series.Labels!.Sizes.ContainsKey(point))
        {
            yield break;
        }

        var beside = (look.Insets.Left + look.Insets.Right) * shrunk;
        var word = text.Split([' ', '\n'], StringSplitOptions.RemoveEmptyEntries).Max(_ => TextWidth(_, look.Text));
        for (var count = 0; count < labelBreaks; count++)
        {
            var within = block.Width - beside - 0.01f;
            if (within < word)
            {
                yield break;
            }

            block = SetLabel(series, point, look, text, within);
            if (block.Text != text)
            {
                yield break;
            }

            yield return block;
        }
    }
}
