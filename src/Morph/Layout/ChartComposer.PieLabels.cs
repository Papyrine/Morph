using System.Numerics;

// Where the labels of a pie's slices stand. Read off PowerPoint 16's PDFs of 200 pies of 54 to 250pt of radius,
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
            "inEnd" => InsideEnd(block, sine, cosine, radius),
            "outEnd" => Outside(block, sine, cosine, radius, 1.0508, 1.04),
            _ => Best()
        };
        return (block, centreX + (float) x, centreY - (float) y);

        (double X, double Y) Best()
        {
            foreach (var broken in Broken(series, point, look, text, block))
            {
                var (across, down) = Fitted(broken);
                if (InSlice(across, down) is { } place)
                {
                    block = broken;
                    return place;
                }
            }

            return Beside(Outside(block, sine, cosine, radius, 1.02, 1.02));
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

    // Half of what has to go into a slice: a label's box where that is seen, and where it is not the text alone, whatever
    // insets the file gives (PowerPoint 16, 2026-12-25: labels with insets of 0, 3 and 10pt stand alike, and those with
    // an outline 3pt further in)
    (float Across, float Down) Fitted(DataLabelBlock block)
    {
        var look = block.Look;
        if (look.Shape is not (null or {Fill: null, Line: null}))
        {
            return (block.Across / 2, block.Down / 2);
        }

        var bare = block with
        {
            Width = block.Width - (look.Insets.Left + look.Insets.Right) * shrunk,
            Height = block.Height - (look.Insets.Top + look.Insets.Bottom) * shrunk
        };
        return (bare.Across / 2, bare.Down / 2);
    }

    // Out along the slice's middle until its box ends short of the rim there
    static (double X, double Y) InsideEnd(DataLabelBlock block, double sine, double cosine, double radius)
    {
        var ends = Math.Min(
            Math.Abs(sine) < 1e-6 ? double.MaxValue : block.Across / 2 / Math.Abs(sine),
            Math.Abs(cosine) < 1e-6 ? double.MaxValue : block.Down / 2 / Math.Abs(cosine));
        var at = radius * 26 / 27 - ends;
        return (sine * at, cosine * at);
    }

    // Past the rim, over the middle of its slice at the top and the foot of the pie and beside it at the sides
    static (double X, double Y) Outside(DataLabelBlock block, double sine, double cosine, double radius, double beside, double over)
    {
        var aside = Math.Abs(cosine) <= 3 * Math.Abs(sine) ? 1 : 3 * Math.Abs(sine / cosine);
        var above = Math.Abs(sine) <= Math.Abs(cosine) ? 1 : Math.Abs(cosine / sine);
        return (
            beside * radius * sine + Math.Sign(sine) * aside * 0.51 * block.Across,
            over * radius * cosine + Math.Sign(cosine) * above * block.Down / 2);
    }

    // How far out on a 3-D pie's top the furthest corner of a label in its slice is, with so much round its text
    const float labelReach = 0.495f;
    const float besideTilted = 3;
    const float overTilted = 1.5f;

    // How many times a place there is bettered
    const int labelSteps = 20;

    /// <summary>
    /// A 3-D pie's label and the middle of its box: the flat pie's places on the disc's top as the page shows it, which
    /// is the end that has them whether it is seen or not. One past the rim stands off the pie's outline, and so off
    /// the other rim where the slice's own wall is seen. Read off PowerPoint 16's PDFs of 22 pies tilted by -30 to 90
    /// degrees, labels at 9 and 18pt (2026-12-25): the places a file names within 2pt, those in a slice within 3, and
    /// those past one too narrow within 8.
    /// </summary>
    (DataLabelBlock Block, float X, float Y) TiltedPieLabel(ChartSeries series, int point, ChartDataLabels look, string text, ChartCamera camera, Vector3 pulled, float thickness, double start, double sweep)
    {
        var middle = Around(start + sweep / 2);
        var top = pulled + upwards * thickness / 2;
        var block = SetLabel(series, point, look, text);
        var (x, y) = look.Position switch
        {
            "ctr" => camera.At(top + middle / 4),
            "inEnd" => Off(top, (sine, cosine, radius) => InsideEnd(block, sine, cosine, radius)),
            "outEnd" => PastRim(1.0508, 1.04),
            _ => Best()
        };
        return (block, x, y);

        // By a flat pie's rule for the way from the middle of an end of the disc to its rim there
        (float X, float Y) Off(Vector3 end, Func<double, double, double, (double X, double Y)> place)
        {
            var from = camera.At(end);
            var rim = camera.At(end + middle / 2);
            var radius = double.Hypot(rim.X - from.X, rim.Y - from.Y);
            if (radius < 1e-6)
            {
                return rim;
            }

            var at = place((rim.X - from.X) / radius, (from.Y - rim.Y) / radius, radius);
            return (from.X + (float) at.X, from.Y - (float) at.Y);
        }

        (float X, float Y) PastRim(double beside, double over)
        {
            var above = camera.Viewer.Y >= 0;
            var near = camera.Sees(middle, pulled + middle / 2);
            return Off(above == near ? pulled - upwards * thickness / 2 : top, (sine, cosine, radius) => Outside(block, sine, cosine, radius, beside, over));
        }

        (float X, float Y) Best()
        {
            foreach (var broken in Broken(series, point, look, text, block))
            {
                var (across, down) = Fitted(broken);
                if (InSlice(across + besideTilted * shrunk, down + overTilted * shrunk) is { } place)
                {
                    block = broken;
                    return place;
                }
            }

            return PastRim(1.02, 1.02);
        }

        // Its box as far from the one side of its slice as from the other, and its furthest corner so far out, all as
        // they are on the disc. Null where it is too big for the slice, or the disc is seen edge on.
        (float X, float Y)? InSlice(float across, float down)
        {
            var half = Math.Min(sweep * Math.PI / 360, Math.PI / 2);
            var (first, last) = (Around(start), Around(start + sweep));
            var aside = new Vector3(middle.Z, 0, -middle.X);
            var place = middle * labelReach / 2;
            var page = camera.At(top + place);
            var least = 0f;
            for (var step = 0; step < labelSteps; step++)
            {
                page = camera.At(top + place);
                var (fromFirst, fromLast, furthest) = (float.MaxValue, float.MaxValue, 0f);
                for (var corner = 0; corner < 4; corner++)
                {
                    var x = page.X + ((corner & 1) == 0 ? across : -across);
                    var y = page.Y + (corner < 2 ? down : -down);
                    if (camera.At(x, y, thickness / 2) is not { } seen)
                    {
                        return null;
                    }

                    seen -= pulled;
                    fromFirst = Math.Min(fromFirst, seen.X * first.Z - seen.Z * first.X);
                    fromLast = Math.Min(fromLast, seen.Z * last.X - seen.X * last.Z);
                    furthest = Math.Max(furthest, new Vector2(seen.X, seen.Z).Length());
                }

                // A slice of half the pie or more has no corner to keep out of
                least = 0;
                if (sweep < 179.99)
                {
                    least = Math.Min(fromFirst, fromLast);
                    place += aside * (fromLast - fromFirst) / 2 / (float) Math.Max(Math.Cos(half), 0.2);
                }

                place += middle * (labelReach - furthest);
            }

            return least >= 0 && place.Length() <= labelReach && Vector3.Dot(place, middle) >= 0 ? page : null;
        }
    }

    // From the middle of a 3-D pie towards its rim, so many degrees past twelve
    static Vector3 Around(double degrees)
    {
        var (across, back) = Math.SinCos(degrees * Math.PI / 180);
        return new((float) across, 0, (float) back);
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
