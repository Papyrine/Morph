/// <summary>
/// Where the entries of a chart's legend stand, and what of the chart they leave. Read off PowerPoint 16's
/// PDFs of 300 charts (2026-12-24), with one entry to forty at 12, 24 and 36pt and charts 60 to 800pt wide,
/// and exact to a quarter of a point. A legend across the chart is a row where its entries take no more than
/// nine tenths of the chart's width, and otherwise as few rows as they go in, each entry as wide as the
/// widest; one down the side is a single column, and what passes nine tenths of the height is left out.
/// </summary>
sealed class LegendLayout(CanonicalParagraphMeasurer measurer, ChartTextStyle style, bool strokes, float shrunk)
{
    readonly float cell = measurer.CellPoints(style.FontFamily, style.SizePoints, style.Bold, style.Italic);

    /// <summary>The side of a square key: 0.45 of its text's ascent and descent.</summary>
    public float Key => 0.45f * cell;

    /// <summary>
    /// What every key takes. A legend that keys any series by a stroke gives each the room of one, 21.75pt
    /// whatever its text's size.
    /// </summary>
    public float KeyWidth => strokes ? 21.75f * shrunk : Key;

    /// <summary>Between a key and its text.</summary>
    public float KeyGap => strokes ? 0.75f * shrunk : Key / 2;

    // What an entry takes beside its text, of which its key and the gap after it leave some over
    float Beside => strokes ? 24f * shrunk : 2 * Key;

    float Spare => Beside - KeyWidth - KeyGap;

    float Height(int lines) => 0.99f * lines * cell + 6.02f * shrunk;

    // What is measured for a place is taken to fit it
    const float rounding = 0.001f;

    // How many whole ones there are in a number, and always one
    static int Whole(float number) =>
        (int) Math.Clamp(MathF.Floor(number + rounding), 1, 1_000_000);

    // A legend's box stands this far from the chart's edge
    float Margin => 6f * shrunk;

    List<LegendEntry> entries = [];

    float Widest => entries.Max(_ => _.Width) + Beside;

    float Tallest => Height(entries.Max(_ => _.Lines));

    float Shortest => Height(entries.Min(_ => _.Lines));

    /// <summary>
    /// The entries that are drawn of <paramref name="texts"/>, in the <paramref name="room"/> the title
    /// leaves of a <paramref name="chart"/>, the box they are in, and what that leaves of the room.
    /// </summary>
    public (IReadOnlyList<LegendEntry> Entries, (float X, float Y, float Width, float Height) Box, (float X, float Y, float Width, float Height) Remaining) Place(
        IReadOnlyList<string> texts,
        ChartLegend legend,
        (float X, float Y, float Width, float Height) chart,
        (float X, float Y, float Width, float Height) room)
    {
        if (texts.Count == 0)
        {
            return ([], default, legend.Overlay ? room : Empty(legend.Position, room));
        }

        var across = !legend.Beside;
        var (box, remaining) = across
            ? Across(texts, legend.Position == ChartLegendPosition.Top, room)
            : Down(texts, legend.Position, room);

        // The plot keeps clear of where the legend would stand, wherever the file puts it
        if (legend.Overlay)
        {
            remaining = room;
        }

        if (legend is {Layout: { } given, Sized: true})
        {
            var (width, height) = ((float) given.Width * chart.Width, (float) given.Height * chart.Height);
            var (x, y) = Dragged(given, chart, (box.X + (box.Width - width) / 2, box.Y + (box.Height - height) / 2, width, height));

            // The box is drawn this far on, where the chart has the room
            var further = Math.Min(x + 0.75f * shrunk, Math.Max(chart.X + chart.Width - width, chart.X));
            box = (further, y, width, height);
            Boxed(texts, across, (further - 0.75f * shrunk, y, width, height));
            return (entries, box, remaining);
        }

        // Dragged from its place it is set as it would be there
        if (legend.Layout is { } place)
        {
            var (x, y) = Dragged(place, chart, box);
            var (right, down) = (x - box.X, y - box.Y);
            box = (x, y, box.Width, box.Height);
            entries =
            [
                .. entries.Select(_ => _ with
                {
                    X = _.X + right,
                    Middle = _.Middle + down
                })
            ];
        }

        return (entries, box, remaining);
    }

    /// <summary>
    /// Where a layout puts the box of a legend or a title that would be at <paramref name="box"/>. It is held inside the
    /// chart (PowerPoint 16, 2026-12-25).
    /// </summary>
    public static (float X, float Y) Dragged(ChartRect place, (float X, float Y, float Width, float Height) chart, (float X, float Y, float Width, float Height) box)
    {
        var (x, y) = place.Moves ? (box.X, box.Y) : (chart.X, chart.Y);
        x = Math.Min(x + (float) place.X * chart.Width, chart.X + chart.Width - box.Width);
        y = Math.Min(y + (float) place.Y * chart.Height, chart.Y + chart.Height - box.Height);
        return (Math.Max(x, chart.X), Math.Max(y, chart.Y));
    }

    // What a legend leaves that has every entry taken out: its margin at both sides of nothing (PowerPoint 16,
    // 2026-12-25)
    (float X, float Y, float Width, float Height) Empty(ChartLegendPosition position, (float X, float Y, float Width, float Height) room)
    {
        var taken = 2 * Margin;
        return position switch
        {
            ChartLegendPosition.Top => room with {Y = room.Y + taken, Height = room.Height - taken},
            ChartLegendPosition.Bottom => room with {Height = room.Height - taken},
            ChartLegendPosition.Left => room with {X = room.X + taken, Width = room.Width - taken},
            _ => room with {Width = room.Width - taken}
        };
    }

    // Over or under the plot. Returns the legend's box, and what it leaves
    ((float X, float Y, float Width, float Height) Box, (float X, float Y, float Width, float Height) Remaining) Across(IReadOnlyList<string> texts, bool top, (float X, float Y, float Width, float Height) room)
    {
        // Its text takes no more than 0.57 of the height, and no row starts under the middle of it. Both are
        // where PowerPoint lets one more row in, as a chart of ten entries grows from 60pt tall to 420
        var width = 0.9f * room.Width;
        var lines = 0.57f * room.Height / cell;
        Fit(texts, width, Whole(lines));
        var tallest = Tallest;
        var shortest = Shortest;
        var all = entries.Sum(_ => _.Width + Beside);
        if (all <= width + rounding)
        {
            // The row is a fifth wider than its entries where it has the room
            var row = Math.Min(1.2f * all, width);
            var single = Box(row, tallest);
            Row(single.X, row, 0.75f * shrunk, single.Y);
            return (single, Left(tallest));
        }

        var (rows, columns) = Grid(
            entries.Count,
            width,
            Math.Min(Whole(lines / entries.Max(_ => _.Lines)), 1 + (int) Math.Max(0, (room.Height / 2 - 3f * shrunk) / tallest)));
        var taken = rows;
        if (rows * columns < entries.Count)
        {
            entries.RemoveRange(rows * columns, entries.Count - rows * columns);

            // The place of the first row there is no room to draw is kept
            taken = rows > 1 ? rows + 1 : 1;
        }

        var step = Widest;
        var box = Box(columns * step, taken == 1 ? tallest : (taken - 1) * tallest + shortest - 1.5f * shrunk);
        Table(rows, columns, box.X + Spare + 0.75f * shrunk, step, box.Y, tallest);
        return (box, Left(box.Height));

        // Where a box of a size stands, and what one so deep leaves
        (float X, float Y, float Width, float Height) Box(float across, float depth) =>
            (room.X + (room.Width - across) / 2, top ? room.Y + Margin : room.Y + room.Height - Margin - depth, across, depth);

        (float X, float Y, float Width, float Height) Left(float depth) =>
            (room.X, top ? room.Y + Margin + depth : room.Y, room.Width, room.Height - depth - Margin);
    }

    // Beside the plot
    ((float X, float Y, float Width, float Height) Box, (float X, float Y, float Width, float Height) Remaining) Down(IReadOnlyList<string> texts, ChartLegendPosition position, (float X, float Y, float Width, float Height) room)
    {
        var height = 0.9f * room.Height;
        Fit(texts, room.Width / 3, Whole((height - 6.02f * shrunk) / (0.99f * cell)));
        var tallest = Tallest;
        var shortest = Shortest;
        var width = Math.Min(Widest + (strokes ? 6.1f : 6.05f) * shrunk, room.Width / 3 + 3.07f * shrunk);
        var shown = entries.Count;
        var depth = shown * tallest;
        if (depth > height + rounding)
        {
            shown = (int) Math.Clamp(1 + MathF.Floor((height - shortest) / tallest + rounding), 1, shown);
            depth = shown == 1 ? tallest : (shown - 1) * tallest + shortest;
        }

        var x = position == ChartLegendPosition.Left ? room.X + Margin : room.X + room.Width - Margin - width;
        var remaining = (X: position == ChartLegendPosition.Left ? room.X + width + Margin : room.X, room.Y, Width: room.Width - width - Margin, room.Height);
        var y = room.Y + (room.Height - depth) / 2;

        // In the corner one that is short enough stands over the plot as well as beside it
        if (position == ChartLegendPosition.TopRight)
        {
            if (depth + 3f * shrunk <= room.Height / 3)
            {
                y = room.Y + Margin;
                remaining = (remaining.X, room.Y + depth, remaining.Width, room.Height - depth - Margin);
            }
            else
            {
                y = room.Y + 2 * Margin;
                remaining = (remaining.X, room.Y + Margin, remaining.Width, room.Height - Margin);
            }
        }

        Table(shown, 1, x + (strokes ? 3.5f * shrunk : Key / 2 + 2.2f * shrunk), 0, y, tallest);
        return ((x, y, width, depth), remaining);
    }

    // In a box of the file's own size, whose rows and columns share all of it
    void Boxed(IReadOnlyList<string> texts, bool across, (float X, float Y, float Width, float Height) box)
    {
        if (box.Width <= Beside)
        {
            entries = [];
            return;
        }

        Fit(texts, box.Width, Whole(box.Height / cell));
        var tallest = Tallest;
        if (entries.Sum(_ => _.Width + Beside) <= box.Width + rounding)
        {
            Row(box.X, box.Width, 1.5f * shrunk, box.Y + (box.Height - tallest) / 2);
            return;
        }

        var lines = entries.Max(_ => _.Lines);
        var (rows, columns) = Grid(entries.Count, box.Width, Whole(box.Height / (cell * lines)));
        var width = box.Width / columns;
        var height = box.Height / rows;
        Table(
            rows,
            columns,
            box.X + (width - (Widest - Spare) + Spare) / 2 + (across || rows == 1 ? 1.5f * shrunk : 0),
            width,
            box.Y + (height - tallest) / 2,
            height);
    }

    // As few rows as the entries go in, and then as few columns, unless there are more rows than have the room
    (int Rows, int Columns) Grid(int count, float width, int most)
    {
        var columns = Math.Min(Whole(width / Widest), count);
        var rows = (count + columns - 1) / columns;
        if (rows > most)
        {
            return (most, columns);
        }

        return (rows, (count + rows - 1) / rows);
    }

    // One row, with the same gap between all its entries and before the first and after the last
    void Row(float left, float width, float inset, float top)
    {
        var drawn = entries.Sum(_ => KeyWidth + KeyGap + _.Width);
        var gap = (width + Spare - drawn) / (entries.Count + 1);
        var x = left + gap + inset;
        for (var index = 0; index < entries.Count; index++)
        {
            entries[index] = entries[index] with
            {
                X = x,
                Middle = top + Height(1) / 2
            };
            x += KeyWidth + KeyGap + entries[index].Width + gap;
        }
    }

    // Rows of columns, the entries going along each row in turn. Those past the last are left out
    void Table(int rows, int columns, float left, float right, float top, float down) =>
        entries =
        [
            .. entries
                .Take(rows * columns)
                .Select((_, index) => _ with
                {
                    X = left + index % columns * right,
                    Middle = top + index / columns * down + Height(1) / 2
                })
        ];

    // Each name on as many lines as it takes in an entry of a width, words broken where they are longer than
    // a line, and one of too many lines shortened
    void Fit(IReadOnlyList<string> texts, float width, int most)
    {
        width = Math.Max(width - Beside - 1.5f * shrunk, 1);
        entries = [.. texts.Select((_, index) => Fitted(index, _, width, most))];
    }

    LegendEntry Fitted(int index, string text, float width, int most)
    {
        var natural = Width(text, 10000);
        if (natural <= width &&
            !text.Contains('\n'))
        {
            return new(index, text, natural, 1);
        }

        var lines = Lines(text, width);
        if (lines <= most)
        {
            // A box a little wider than its longest line breaks the text no differently
            natural = Width(text, width);
            return new(index, text, natural, lines)
            {
                Room = Math.Min(width, natural + 0.5f)
            };
        }

        // The entry is as wide as what is left of it is without the ellipsis
        var shortened = Shortened(text, width, most);
        return new(index, shortened, Width(shortened[..^1], width), Lines(shortened, width))
        {
            Room = width
        };
    }

    string Shortened(string text, float width, int most) =>
        ChartTextCut.Shortened(measurer, [new(text, style)], width, _ => Lines(_[0].Text, width) <= most)[0].Text;

    float Width(string text, float room) =>
        measurer.MeasureParagraphNaturalWidth(ChartComposer.Paragraph(text, style, TextAlignment.Left), room);

    int Lines(string text, float room) =>
        Math.Max(1, measurer.LayoutLines(ChartComposer.Paragraph(text, style, TextAlignment.Left), room).Count);
}
