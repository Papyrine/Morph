// The titles of a flat chart's axes, and the names of the units their labels are in. Read off PowerPoint 16's
// PDFs of 130 charts (2026-12-24): titles of one line to thirteen at 12, 18 and 24pt, level, slanted and
// upright, with the axis moved, reversed and deleted and its labels at either end or left out.
sealed partial class ChartComposer
{
    // From the chart's edge to the first of an axis's names
    const float nameMargin = 5f;

    // Between an axis's line, or its labels, and the box of the name of its units
    const float unitGap = 0.15f;
    const float unitLabelGap = 1.65f;

    // How much of the chart an axis's title takes along the axis before it wraps, and across it before it is cut
    const float axisTitleAlong = 0.8f;
    const float axisTitleAcross = 0.2f;

    // What the name of an axis's units leaves of the chart along the axis
    const float unitMargin = 17.6f;

    /// <summary>
    /// An axis's title and the name of its units, each in its lines, and the end of the plot that keeps room for
    /// them: the one the axis's labels are at in a chart where nothing moves them there.
    /// </summary>
    readonly record struct AxisNames(ChartAxis? Axis, TitleBlock? Title, TitleBlock? Unit, bool Upright, bool Beyond);

    AxisNames Names(ChartAxis? axis, ChartAxis? other, bool upright)
    {
        var (length, depth) = upright ? (bounds.Height, bounds.Width) : (bounds.Width, bounds.Height);
        return new(
            axis,
            axis?.Title is { } title ? Set(title, axisTitleAlong * length, axisTitleAcross * depth) : null,
            axis is {Deleted: false, UnitName: { } unit} ? Set(unit, length - unitMargin * shrunk, depth - unitMargin * shrunk) : null,
            upright,
            axis != null && Default(axis, other).Beyond);

        // One that reads across its axis wraps in what one along it has for its lines
        TitleBlock Set(ChartText text, float along, float across)
        {
            var rotation = text.Rotation ?? (upright ? -90 : 0);
            var beside = Math.Abs(Math.Sin(rotation * Math.PI / 180)) > 0.7;
            return TitleBlock.Of(measurer, text, rotation, beside == upright ? along : across, beside == upright ? across : along, shrunk);
        }
    }

    // Where an axis's labels would be if its own settings did not move them
    static AxisPlace Default(ChartAxis axis, ChartAxis? other) =>
        Placed(
            axis with
            {
                LabelPlace = ChartLabelPlace.Beside
            },
            other,
            0);

    // How far a name reaches across from its axis
    static float Extent(TitleBlock block, bool upright) =>
        upright ? block.Across : block.Down;

    // What an axis's names take off the plot, wherever the file puts them
    float Taken(AxisNames names)
    {
        var taken = 0f;
        if (names is {Title: { } title, Axis.Title.Overlay: false})
        {
            taken += Extent(title, names.Upright) + TitleBlock.Margins * shrunk;
        }

        if (names.Unit is { } unit)
        {
            taken += Extent(unit, names.Upright) + TitleBlock.Margins * shrunk;
        }

        return taken;
    }

    // What a plot gives up for the names of an axis, whose labels reach so far across: these stand past them
    // where they are at the same end, and otherwise have the margin to themselves
    (float Before, float After) Yield((float Before, float After) taken, AxisNames names, float band, AxisPlace place, float across, float margin)
    {
        if (band <= 0)
        {
            return taken;
        }

        var labelled = across > 0 && (names.Beyond ? place.After : place.Before);
        var needed = band + (labelled ? across - margin : (nameMargin - plotMargin) * shrunk);
        return names.Beyond
            ? (taken.Before, Math.Max(taken.After, needed))
            : (Math.Max(taken.Before, needed), taken.After);
    }

    // The title heads its side of the room, so far in and in the middle of the plot, or from its start where it is
    // the longer, and the units are named at the end of the axis where it is highest, against its labels wherever those are, which reach so far across
    // from it. In a plot whose box the chart's layout gives both stand against the labels.
    void AxisNameItems(
        AxisNames names,
        AxisPlace place,
        float across,
        float further,
        (float X, float Y, float Width, float Height) plot,
        (float X, float Y, float Width, float Height) room,
        bool boxed,
        List<PlacedItem> items)
    {
        var from = names.Upright
            ? plot.X + (float) place.Labels * plot.Width
            : plot.Y + (float) (1 - place.Labels) * plot.Height;
        var beside = across + (across > 0 ? unitLabelGap : unitGap) * shrunk;
        if (names.Unit is { } unit)
        {
            var (left, top) = names.Upright
                ? (Beside(unit, place.Beyond, beside), plot.Y)
                : (plot.X + plot.Width - unit.Across, Beside(unit, place.Beyond, beside));
            Add(unit, names.Axis!.UnitName!.Layout, left, top);
            beside += Extent(unit, names.Upright) + TitleBlock.Margins * shrunk;
        }

        if (names.Title is { } title)
        {
            var edge = (nameMargin + TitleBlock.Edge) * shrunk + further;
            float outward;
            if (boxed)
            {
                // No further out than the chart goes
                var (start, end) = names.Upright ? (bounds.X, bounds.X + bounds.Width) : (bounds.Y, bounds.Y + bounds.Height);
                outward = Math.Max(Math.Min(Beside(title, place.Beyond, beside), end - Extent(title, names.Upright)), start);
            }
            else if (names.Upright)
            {
                outward = names.Beyond ? room.X + room.Width - edge - title.Across : room.X + edge;
            }
            else
            {
                outward = names.Beyond ? room.Y + edge : room.Y + room.Height - edge - title.Down;
            }

            var (left, top) = names.Upright
                ? (outward, plot.Y + Math.Max(0, (plot.Height - title.Down) / 2))
                : (plot.X + Math.Max(0, (plot.Width - title.Across) / 2), outward);
            Add(title, names.Axis!.Title!.Layout, left, top);
        }

        // The side of a box so far out from the axis, to the right of an upright one or over a level one, or
        // else the other way
        float Beside(TitleBlock block, bool beyond, float distance)
        {
            var extent = Extent(block, names.Upright);
            return beyond == names.Upright ? from + distance : from - distance - extent;
        }

        void Add(TitleBlock block, ChartRect? layout, float left, float top)
        {
            if (layout is { } at)
            {
                (left, top) = (bounds.X + (float) at.X * bounds.Width, bounds.Y + (float) at.Y * bounds.Height);
            }

            items.AddRange(Title(block, left, top));
        }
    }

    // What an axis's tick reads as, in the units the axis is in
    static string TickText(ChartModel chart, ChartAxis? axis, double value, string? format)
    {
        value /= axis?.Unit ?? 1;
        return format is null or "" || format.Equals("General", StringComparison.OrdinalIgnoreCase)
            ? General(value)
            : NumberFormat.Format(value, format, chart.DateSystem).Text;
    }

    // A tick in no format of its own. It has nine characters at the most, where a cell and a data label have
    // eleven: 800000000 and 0.0000001 are written out, and 1E+09, -8E+08 and 1E-08 are not (PowerPoint 16,
    // 2026-12-24).
    static string General(double value)
    {
        var text = NumberFormat.Format(value, "General", DateSystem.From1900).Text;
        return text.Length > 9 &&
               Math.Abs(value) is >= 1e8 or < 1e-7
            ? value.ToString("0.#####E+00", CultureInfo.InvariantCulture)
            : text;
    }
}
