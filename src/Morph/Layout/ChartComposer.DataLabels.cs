// The labels of a chart's points. Each is set in a box of its own, its text a little inside it, and it is the box that
// stands against the point and that the chart's edges hold. Read off PowerPoint 16's PDFs of 290 charts
// (2026-12-25), which outline every label's box, exact to a tenth of a point.
sealed partial class ChartComposer
{
    // From a label's box to the bar, the marker or the bubble it is for
    const float labelClearance = 3f;

    // What a label's box is at most, as parts of the chart, where the file gives it no size of its own
    const float labelAcross = 0.2f;
    const float labelDown = 0.5f;

    /// <summary>
    /// A point's label in its lines. They are broken in what its insets leave of its box, a word too long for that
    /// too, and there are as many as have room.
    /// </summary>
    DataLabelBlock SetLabel(ChartSeries series, int point, ChartDataLabels look, string text, float within = float.MaxValue)
    {
        var insets = look.Insets;
        var (beside, over) = ((insets.Left + insets.Right) * shrunk, (insets.Top + insets.Bottom) * shrunk);
        var size = (Width: labelAcross * bounds.Width, Height: labelDown * bounds.Height);
        var sized = series.Labels!.Sizes.TryGetValue(point, out var given);
        if (sized)
        {
            size = ((float) (given.Width * bounds.Width), (float) (given.Height * bounds.Height));
        }

        var (along, deep) = Inscribed(size.Width, size.Height, look.Rotation);
        var room = look.Wraps ? Math.Min(Math.Max(along - beside, 1), within) : 10000;
        var most = look.Wraps ? Math.Max(1, (int) ((deep - over) / LineHeight("0", look.Text) + 0.001f)) : int.MaxValue;

        IReadOnlyList<MeasuredLine> Lines(string part) =>
            measurer.LayoutLines(Paragraph(part, look.Text, TextAlignment.Center), room);

        var lines = Lines(text);
        if (lines.Count > most)
        {
            text = ChartTextCut.Shortened(measurer, [new(text, look.Text)], room, _ => Lines(_[0].Text).Count <= most, backByWords: false)[0].Text;
            lines = Lines(text);
        }

        var filled = sized && Math.Abs(look.Rotation) < 0.01;
        var width = measurer.MeasureParagraphNaturalWidth(Paragraph(text, look.Text, TextAlignment.Center), room);
        return new(
            text,
            look,
            filled ? size.Width : Math.Min(width + beside, Math.Max(along, beside + 1)),
            filled ? size.Height : lines.Sum(_ => _.Height) + over)
        {
            // Text broken into lines breaks alike in the room it was measured in, and in less it might not
            Room = lines.Count > 1 ? room : width + 2,
            Apart = lines.Count > 1 || sized || width + beside > along
        };
    }

    // The box of the most area that goes into another turned so far: held by the width alone, by the height alone,
    // or by both. PowerPoint's labels at 10 to 90 degrees in charts of 420 and 640pt fit no other.
    static (float Along, float Deep) Inscribed(float width, float height, double degrees)
    {
        var sine = (float) Math.Abs(Math.Sin(degrees * Math.PI / 180));
        var cosine = (float) Math.Abs(Math.Cos(degrees * Math.PI / 180));
        if (sine < 0.001f)
        {
            return (width, height);
        }

        if (cosine < 0.001f)
        {
            return (height, width);
        }

        var both = 2 * sine * cosine;
        if (width <= height * both)
        {
            return (width / (2 * cosine), width / (2 * sine));
        }

        if (height <= width * both)
        {
            return (height / (2 * sine), height / (2 * cosine));
        }

        var difference = cosine * cosine - sine * sine;
        return ((width * cosine - height * sine) / difference, (height * cosine - width * sine) / difference);
    }

    // A label with its box's corner here and then as far as it has been dragged, all of the box kept inside the
    // chart: a label of a value past the axis's end is at the chart's edge however far out the value lies. The lines
    // of a label of several are in the middle of each other, and one that does not wrap runs out of its box alike at
    // both sides.
    void PlaceLabel(DataLabelBlock block, ChartSeries series, int point, float x, float y, TextAlignment alignment, List<PlacedItem> items)
    {
        static float Inside(float at, float size, float start, float length) =>
            Math.Max(start, Math.Min(at, start + length - size));

        var moved = Moved(series, point);
        var look = block.Look;
        x = Inside(x + moved.X, block.Across, bounds.X, bounds.Width);
        y = Inside(y + moved.Y, block.Down, bounds.Y, bounds.Height);

        items.AddRange(Boxed(look.Shape, x + block.Across / 2, y + block.Down / 2, block.Width, block.Height, look.Rotation));

        // Turned about its middle, which its text is in the middle of
        var insets = look.Insets;
        var left = x + (block.Across - block.Width) / 2 + insets.Left * shrunk;
        var top = y + (block.Down - block.Height) / 2 + insets.Top * shrunk;
        var width = block.Width - (insets.Left + insets.Right) * shrunk;
        var height = Math.Max(block.Height - (insets.Top + insets.Bottom) * shrunk, 1);
        if (block.Apart)
        {
            alignment = TextAlignment.Center;
        }

        left += alignment switch
        {
            TextAlignment.Left => 0,
            TextAlignment.Right => width - block.Room,
            _ => (width - block.Room) / 2
        };
        var text = layoutText([Paragraph(block.Text, look.Text, alignment)], left, top, block.Room, height, CellVerticalAlignment.Center);
        if (Math.Abs(look.Rotation) < 0.01)
        {
            items.AddRange(text);
            return;
        }

        items.Add(new PlacedRotatedGroup(left, top, block.Room, height, text, look.Rotation));
    }

    // A series' data labels, each against its point where Position (or else the kind's own place) puts it. A label
    // beside its point, or over or under it, is clear of a marker, of which one that is not drawn has 5pt, and a
    // bubble has that besides its own reach.
    void PointLabels(ChartModel chart, ChartSeries series, IReadOnlyList<(float X, float Y)?> points, string place, List<PlacedItem> labels, Func<int, float>? reach = null)
    {
        for (var point = 0; point < points.Count; point++)
        {
            if (points[point] is { } at &&
                Drawn(chart, series, point) is { } value &&
                PointText(chart, series, point, value, 0) is var (look, text))
            {
                var marker = reach == null ? series.Marker?.SizePoints : null;
                var away = labelClearance * shrunk + (float) (marker ?? 5 * shrunk) / 2 + (reach?.Invoke(point) ?? 0);
                LabelAt(SetLabel(series, point, look, text), series, point, at.X, at.Y, away, look.Position ?? place, labels);
            }
        }
    }

    // A label against a point: right or left of it, above or below it, or centred on it (c:dLblPos)
    void LabelAt(DataLabelBlock block, ChartSeries series, int point, float x, float y, float away, string position, List<PlacedItem> labels)
    {
        var (across, down) = (block.Across, block.Down);
        var (left, top, alignment) = position switch
        {
            "l" => (x - away - across, y - down / 2, TextAlignment.Right),
            "t" or "outEnd" => (x - across / 2, y - away - down, TextAlignment.Center),
            "b" or "inBase" => (x - across / 2, y + away, TextAlignment.Center),
            "ctr" or "inEnd" => (x - across / 2, y - down / 2, TextAlignment.Center),
            _ => (x + away, y - down / 2, TextAlignment.Left)
        };
        PlaceLabel(block, series, point, left, top, alignment, labels);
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

        // A label's own format is that of each number in it, and those of one without are in the format of their cells
        // (PowerPoint 16, 2026-12-27)
        string? Format(string? cells) =>
            labels.FormatCode is { } own && own != "General" ? own : cells;

        string? Value() =>
            Shown(value, Format(series.FormatCode), chart.ValueAxis);

        string? Size() =>
            series.BubbleSizes.ElementAtOrDefault(point) is { } size ? Shown(size, Format(series.SizeFormatCode)) : null;

        string? Percent() =>
            total > 0 ? Shown(value / total, "0%") : null;

        string Name() =>
            series.Name ?? $"Series {(series.Index ?? 0) + 1}";

        // A scatter chart's points have no category but their x
        string? Category()
        {
            if (chart.Kind is ChartKind.Scatter or ChartKind.Bubble)
            {
                var across = series.XValues.Count == 0 ? point + 1 : series.XValues.ElementAtOrDefault(point);
                return across is { } x ? Shown(x, Format(series.XFormatCode), chart.CategoryAxis) : null;
            }

            // The slice that stands for the second plot of a pie of pie or a bar of pie
            return chart.OfPie != null && point == series.Values.Count
                ? "Other"
                : chart.Categories.ElementAtOrDefault(point);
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
                "BUBBLESIZE" => Size(),
                _ => _.Text
            }));
        }
        else
        {
            // A pie's category stands over its percent when they are all it shows
            var stood = labels is {ShowCategory: true, ShowPercent: true, ShowValue: false, ShowSeries: false, ShowBubbleSize: false} && total > 0;
            var parts = new[]
            {
                labels.ShowSeries ? Name() : null,
                labels.ShowCategory ? Category() : null,
                labels.ShowValue ? Value() : null,
                labels.ShowPercent ? Percent() : null,
                labels.ShowBubbleSize ? Size() : null
            };
            text = string.Join(labels.Separator ?? (stood ? "\n" : ", "), parts.Where(_ => !string.IsNullOrEmpty(_)));
        }

        if (string.IsNullOrWhiteSpace(text))
        {
            return null;
        }

        return (labels, text);
    }
}
