// Where a flat chart's axes stand and where their labels do. Read off PowerPoint 16's PDFs of 150 charts
// (2026-12-24): columns and bars over values of either sign and both, each axis crossing the other at its least,
// its greatest and a value between, either of them reversed, their labels beside, low and high at 12, 24 and 36pt.
sealed partial class ChartComposer
{
    // How near the chart's edge the labels of an axis inside the plot come
    const float insideMargin = 5.5f;

    /// <summary>
    /// Where an axis stands across the other one, and where its labels do: parts of the plot from its left or its
    /// foot. <paramref name="Beyond"/> puts the labels to the right of the axis or over it, not to its left or
    /// under it.
    /// </summary>
    readonly record struct AxisPlace(double Line, double Labels, bool Beyond)
    {
        /// <summary>The labels are outside the plot, at its left or its foot.</summary>
        public bool Before => Labels <= 0 && !Beyond;

        /// <summary>The labels are outside the plot, at its right or its top.</summary>
        public bool After => Labels >= 1 && Beyond;
    }

    // An axis that crosses the other so far along it. Its labels are beside it, on the side a chart usually has
    // them or on the other where that axis is reversed, and turned over again by a crossing at its greatest,
    // though not by one at a value that happens to be; or they are at the end where the other axis is least or
    // greatest (c:tickLblPos).
    static AxisPlace Placed(ChartAxis? axis, ChartAxis? other, double at)
    {
        var reversed = other?.Reversed == true;
        return axis?.LabelPlace switch
        {
            ChartLabelPlace.Low => new(at, reversed ? 1 : 0, reversed),
            ChartLabelPlace.High => new(at, reversed ? 0 : 1, !reversed),
            _ => new(at, at, reversed != (axis is {Crosses: ChartCrossing.Maximum, CrossesAt: null}))
        };
    }

    // What a plot gives up at each end of a room for labels that reach so far across from their axis, at least
    // what it does already. Outside the plot they come that much out of its margin. Inside it they take room only
    // where they would pass the chart's edge.
    (float Before, float After) Yield((float Before, float After) taken, AxisPlace place, float across, float margin, float room, bool boxed)
    {
        if (across <= 0)
        {
            return taken;
        }

        if (place.Before)
        {
            return (Math.Max(taken.Before, across - margin), taken.After);
        }

        if (place.After)
        {
            return (taken.Before, Math.Max(taken.After, across - margin));
        }

        // What is past the plot's own margin, or past the box its layout gives it with its labels
        var past = across - (boxed ? 0 : (plotMargin - insideMargin) * shrunk);

        // Half the room is the plot's, however far they reach
        float Needed(double at, float other) =>
            at >= 1 ? 0 : (float) Math.Min((past - at * (room - other)) / (1 - at), room / 2);

        return place.Beyond
            ? (taken.Before, Math.Max(taken.After, Needed(1 - place.Labels, taken.Before)))
            : (Math.Max(taken.Before, Needed(place.Labels, taken.After)), taken.After);
    }

    // How far half of the first and the last label of an axis hangs over the plot's ends: of a level one its
    // width, and of an upright one what of its height the margin does not take
    (float Before, float After) Overhang(bool shown, bool upright, List<string> labels, ChartTextStyle style, ChartAxis? axis, float margin)
    {
        if (!shown || labels.Count == 0)
        {
            return default;
        }

        if (upright)
        {
            var half = Math.Max(0, LineHeight("0", style) / 2 - margin);
            return (half, half);
        }

        var (first, last) = (TextWidth(labels[0], style) / 2, TextWidth(labels[^1], style) / 2);
        return axis?.Reversed == true ? (last, first) : (first, last);
    }

    // How far an axis's labels reach across from it
    float Across(bool shown, bool upright, IReadOnlyList<string> labels, ChartTextStyle style)
    {
        if (!shown || labels.Count == 0)
        {
            return 0;
        }

        return upright ? labels.Max(_ => TextWidth(_, style)) + Beside(style) : LineHeight("0", style) + Under(style);
    }

    // The labels of a value axis at its ticks
    void TickLabels((float X, float Y, float Width, float Height) plot, bool upright, AxisPlace place, ChartScale scale, List<double> ticks, List<string> labels, ChartTextStyle style, List<PlacedItem> items, float shift = 0)
    {
        if (upright)
        {
            var levels = ticks.Zip(labels, (tick, label) => (label, plot.Y + (float) (1 - scale.Fraction(tick)) * plot.Height));
            LabelsBeside(levels, style, plot.X + (float) place.Labels * plot.Width + shift, place.Beyond, items);
            return;
        }

        var places = ticks.Zip(labels, (tick, label) => (label, plot.X + (float) scale.Fraction(tick) * plot.Width));
        LabelsAlong(places, style, plot.Y + (float) (1 - place.Labels) * plot.Height - shift, place.Beyond, items);
    }

    // An upright axis's line at a part of the plot's width, or a level one's at a part of its height, moved so
    // far right or up
    static PlacedShape AxisLine((float X, float Y, float Width, float Height) plot, bool upright, double at, ChartStroke line, float shift = 0)
    {
        if (upright)
        {
            var x = plot.X + (float) at * plot.Width + shift;
            return Rule(x, plot.Y, x, plot.Y + plot.Height, line);
        }

        var y = plot.Y + (float) (1 - at) * plot.Height - shift;
        return Rule(plot.X, y, plot.X + plot.Width, y, line);
    }

    // The labels of an upright axis, each level with its tick
    void LabelsBeside(IEnumerable<(string Text, float Y)> labels, ChartTextStyle style, float x, bool beyond, List<PlacedItem> items)
    {
        var height = LineHeight("0", style);
        foreach (var (text, y) in labels)
        {
            var width = TextWidth(text, style) + 2;
            items.AddRange(beyond
                ? Label(text, style, x + Beside(style), BesideMiddle(y, height, style), width, height, TextAlignment.Left)
                : Label(text, style, x - Beside(style) - width, BesideMiddle(y, height, style), width, height, TextAlignment.Right));
        }
    }

    // How far the names up the side of bars reach across from their axis
    static float Across(SideLabels labels, ChartTextStyle style) =>
        labels.Across is > 0 and var across ? across + Beside(style) : 0;

    // Names up the side of bars, each level with its category: the lines of one centred on each other, in a block
    // that ends at the axis
    void LabelsBeside(SideLabels labels, ChartTextStyle style, Func<int, float> middle, float axis, List<PlacedItem> items)
    {
        var line = LineHeight("0", style);
        var way = labels.Beyond ? 1 : -1;
        var from = axis + way * Beside(style);
        foreach (var label in labels.Upright)
        {
            Block(label, style, from + way * label.Width / 2, BesideMiddle(middle(label.Category), line, style) - (label.Height - line) / 2, items);
        }

        foreach (var label in labels.Turned?.Drawn ?? [])
        {
            var level = middle(label.Category);
            var (along, across) = labels.Turned!.Rotation == 0
                ? (level, -way * label.Height / 2)
                : labels.Turned.Middle(label, level, 0);
            var left = from - across - label.Width / 2;
            var top = along - label.Height / 2;
            items.Add(new PlacedRotatedGroup(left, top, label.Width, label.Height, Label(label.Text, style, left, top, label.Width, label.Height, TextAlignment.Center), labels.Rotation));
        }
    }

    // The lines of a label in the middle of its block
    void Block(SideLabel label, ChartTextStyle style, float centre, float top, List<PlacedItem> items)
    {
        var line = LineHeight("0", style);
        if (label.Text.Length > 0)
        {
            // A box a little wider than the longest line breaks them no differently
            var width = Math.Min(label.Width + 2, label.Room);
            items.AddRange(Label(label.Text, style, centre - width / 2, top, width, label.Height - (label.Ending == null ? 0 : line), TextAlignment.Center));
        }

        if (label.Ending is { } ending)
        {
            var width = label.EndingWidth + 2;
            items.AddRange(Label(ending, style, centre + label.Hang - width / 2, top + label.Height - line, width, line, TextAlignment.Center));
        }
    }

    // The outer levels of categories, past the innermost names, which reach so far across from their axis. The names
    // beside an upright axis read up it, their first line outmost. The lines between groups are the axis's own,
    // and the innermost names are parted where the level after them is. A name whose first category's label is
    // skipped is left out with it (PowerPoint 16, 2026-12-25).
    void TierItems(CategoryTiers tiers, AxisPlace place, ChartTextStyle style, float across, int step, int categoryCount, ChartAxis? axis, bool upright, (float X, float Y, float Width, float Height) plot, List<PlacedItem> items)
    {
        if (tiers.Drawn.Count == 0)
        {
            return;
        }

        // A place along the axis counted in categories from its start
        float Along(double categories)
        {
            var part = (float) (categories / categoryCount);
            if (upright)
            {
                return axis?.Reversed == true ? plot.Y + part * plot.Height : plot.Y + (1 - part) * plot.Height;
            }

            return axis?.Reversed == true ? plot.X + (1 - part) * plot.Width : plot.X + part * plot.Width;
        }

        // Away from the axis: to the right of an upright one or down from a level one
        var way = place.Beyond == upright ? 1 : -1;
        var near = upright
            ? plot.X + (float) place.Labels * plot.Width
            : plot.Y + (float) (1 - place.Labels) * plot.Height;

        void Part(IReadOnlyList<int> bounds, float from, float to)
        {
            if (axis is not {Deleted: false, Line: { } line})
            {
                return;
            }

            foreach (var bound in bounds)
            {
                var at = Along(bound);
                items.Add(upright ? Rule(from, at, to, at, line) : Rule(at, from, at, to, line));
            }
        }

        Part(tiers.Drawn[0].Bounds, near, near + way * across);
        near += way * across;
        foreach (var (depth, labels, bounds) in tiers.Drawn)
        {
            Part(bounds, near, near + way * depth);
            foreach (var (label, middle) in labels.Where(_ => _.Label.Category % step == 0))
            {
                var centre = Along(middle);
                if (!upright)
                {
                    Block(label, style, centre, way > 0 ? near + Under(style) : near - Over(style) - label.Height, items);
                    continue;
                }

                // Its last line has the gap at its right, on either side of the plot
                Turned(label, style, Math.Max(near, near + way * depth) - Beside(style) - label.Height / 2, centre, items);
            }

            near += way * depth;
        }
    }

    // A label's lines reading up the chart, each turned in a box of its own
    void Turned(SideLabel label, ChartTextStyle style, float centreX, float centreY, List<PlacedItem> items)
    {
        var line = LineHeight("0", style);
        void Add(string text, float width, float height, float from, float along)
        {
            var (x, y) = (centreX - label.Height / 2 + from + height / 2, centreY - along);
            var (left, top) = (x - width / 2, y - height / 2);
            items.Add(new PlacedRotatedGroup(left, top, width, height, Label(text, style, left, top, width, height, TextAlignment.Center), -90));
        }

        var head = label.Height - (label.Ending == null ? 0 : line);
        if (label.Text.Length > 0)
        {
            Add(label.Text, Math.Min(label.Width + 2, label.Room), head, 0, 0);
        }

        if (label.Ending is { } ending)
        {
            Add(ending, label.EndingWidth + 2, line, head, label.Hang);
        }
    }

    // The labels of a level axis, each over or under its tick
    void LabelsAlong(IEnumerable<(string Text, float X)> labels, ChartTextStyle style, float y, bool beyond, List<PlacedItem> items)
    {
        var height = LineHeight("0", style);
        var top = beyond ? y - Over(style) - height : y + Under(style);
        foreach (var (text, x) in labels)
        {
            var width = TextWidth(text, style) + 2;
            items.AddRange(Label(text, style, x - width / 2, top, width, height, TextAlignment.Center));
        }
    }

    // How far over an axis its labels' last line ends: 8.9pt at 12pt and 17.7 at 24
    static float Over(ChartTextStyle style) => (float) (0.742 * style.SizePoints);
}
