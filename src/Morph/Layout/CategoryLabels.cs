/// <summary>
/// The labels under a chart's plot, one to a category, and how they are set where they have not the room to
/// stand side by side. Read off PowerPoint 16 (2026-12-24) on charts of 2 to 200 categories with names of one
/// word and of several: it tries every label, then every second, every third and so on, each time upright and
/// wrapped at its spaces, then half turned (-45°), then turned a quarter (-90°), and stops at the first that
/// keeps each label clear of the next. So upright labels need their longest word's width, half turned ones a
/// line's height along the slant, and quarter turned ones a line's height. An axis that says how many to
/// leave out (<see cref="ChartAxis.LabelSkip"/>) or how far to turn them (<see cref="ChartAxis.LabelRotation"/>)
/// settles that and leaves the rest.
/// </summary>
sealed class CategoryLabels(CanonicalParagraphMeasurer measurer, IReadOnlyList<string> texts, ChartAxis? axis, ChartTextStyle style, float line)
{
    readonly float[] widths = [.. texts.Select(_ => measurer.MeasureParagraphNaturalWidth(ChartComposer.Paragraph(_, style, TextAlignment.Left), 10000))];
    List<CategoryLabel> drawn = [];
    float limit;
    float uprightLimit;
    float? longestWord;

    /// <summary>How many there are, those left out counted.</summary>
    public int Count => texts.Count;

    public string this[int index] => texts[index];

    /// <summary>The labels that are drawn, and the box each takes before it is turned.</summary>
    public IReadOnlyList<CategoryLabel> Drawn => drawn;

    /// <summary>How far they are turned, in degrees clockwise.</summary>
    public double Rotation { get; private set; }

    /// <summary>
    /// They stand over their axis and not under it, as if turned about where they hang from: the last line of an
    /// upright one is next to the axis, and one turned half way runs up from it.
    /// </summary>
    public bool Over { get; init; }

    /// <summary>
    /// They can be half turned to make room. Those with tiers of outer levels under them never are, and go straight
    /// to a quarter (PowerPoint 16, 2026-12-25).
    /// </summary>
    public bool Slants { get; init; } = true;

    /// <summary>How many categories there are to a label drawn.</summary>
    public int Step { get; private set; } = 1;

    /// <summary>The length of axis each label drawn has to itself.</summary>
    public float Room { get; private set; }

    /// <summary>How far down the deepest of them reaches from where they hang.</summary>
    public float Depth { get; private set; }

    /// <summary>
    /// There are some and none has any text. They take no line under their axis, only the gap over one (PowerPoint
    /// 16, 2026-12-27).
    /// </summary>
    public bool Blank { get; } = texts.Count > 0 && texts.All(string.IsNullOrEmpty);

    double Along => Math.Abs(Math.Cos(Rotation * Math.PI / 180));

    double Down => Math.Abs(Math.Sin(Rotation * Math.PI / 180));

    bool Quarter => Math.Abs(Rotation) == 90;

    readonly bool broken = texts.Any(_ => _.Contains('\n'));

    float Widest => widths.Max();

    // PowerPoint keeps a hyphenated word whole, though a line of one that is wrapped anyway may break there
    float LongestWord => longestWord ??= texts.Max(
        _ => Math.Max(
            measurer.MeasureLongestTokenWidth(Paragraph(_)),
            _.Split([' ', '\n'])
                .Where(word => word.Contains('-'))
                .Select(NaturalWidth)
                .DefaultIfEmpty()
                .Max()));

    /// <summary>Whether any stands upright on more than one line.</summary>
    public bool Wrapped => Rotation == 0 && Depth > line;

    /// <summary>
    /// Settles how the labels are set, with a <paramref name="pitch"/> of the axis to each category and
    /// <paramref name="room"/> to hang in, or <paramref name="uprightRoom"/> for upright ones. What is turned
    /// and longer than that loses its last words.
    /// </summary>
    public void Fit(float pitch, float room, float? uprightRoom = null)
    {
        limit = Math.Max(room, line);
        uprightLimit = Math.Max(uprightRoom ?? room, line);
        Rotation = 0;
        drawn = [];
        Depth = 0;
        if (texts.Count == 0 ||
            pitch <= 0)
        {
            return;
        }

        Step = Choose(pitch);
        Room = Step * pitch;
        drawn = [.. Enumerable.Range(0, (texts.Count - 1) / Step + 1).Select(_ => Box(_ * Step))];
        Depth = Blank ? 0 : drawn.Max(_ => Quarter ? _.Width : (float) (_.Width * Down + _.Height * Along));
    }

    // Which way the labels are turned, and how many categories there are to one
    int Choose(float pitch)
    {
        // The least number of categories with so much of the axis between them
        int Least(double length) =>
            (int) Math.Clamp(Math.Ceiling(length / pitch), 1, texts.Count);

        // The least number upright labels can do with, or none up to a greatest
        int? Upright(int greatest)
        {
            if (!Stands(greatest * pitch))
            {
                return null;
            }

            var least = 1;
            while (least < greatest)
            {
                var middle = least + (greatest - least) / 2;
                if (Stands(middle * pitch))
                {
                    greatest = middle;
                }
                else
                {
                    least = middle + 1;
                }
            }

            return least;
        }

        var own = axis?.LabelSkip is { } skip ? Math.Min(skip, texts.Count) : (int?) null;
        if (axis?.LabelRotation is { } turn)
        {
            Rotation = turn;
            if (turn == 0)
            {
                return own ?? Upright(texts.Count) ?? texts.Count;
            }

            return own ?? Least(Quarter ? line : Math.Min(line / Down, Widest * Along + line * Down));
        }

        var step = own ?? Least(line);
        if (own == null &&
            Upright(step) is { } upright)
        {
            return upright;
        }

        if (!Stands(step * pitch))
        {
            Rotation = Slants && step * pitch >= line * Math.Sqrt(2) ? -45 : -90;
        }

        return step;
    }

    // Whether every label stands upright in so much of the axis, on as many lines as there is height for
    bool Stands(float room) =>
        Widest <= room && !broken ||
        LongestWord <= room &&
        texts.All(_ => Lines(_, room) * line <= uprightLimit);

    CategoryLabel Box(int category)
    {
        var text = texts[category];
        var width = widths[category];
        if (Rotation == 0)
        {
            return width <= Room && !broken
                ? new(category, text, width, line)
                : new(category, text, WrappedWidth(text, Room), Lines(text, Room) * line);
        }

        if (broken)
        {
            text = text.Replace('\n', ' ');
            width = NaturalWidth(text);
        }

        // How long a turned label may be before its corner passes the foot
        var length = (float) Math.Max(0, Quarter ? limit : (limit - line * Along) / Down);
        if (width <= length)
        {
            return new(category, text, width, line);
        }

        // One turned a quarter still wraps where the axis has the room for its lines
        if (Quarter &&
            LongestWord <= length &&
            Lines(text, length) * line <= Room)
        {
            return new(category, text, WrappedWidth(text, length), Lines(text, length) * line);
        }

        text = Shortened(text, length);
        return new(category, text, NaturalWidth(text), line);
    }

    /// <summary>
    /// How far the plot's ends have to stand in from the ends of the <paramref name="width"/> it could take,
    /// so that no label passes them: at least as far as they do already. A label's place is where along the
    /// plot its category stands, from 0 to 1, and turned ones are worked out over <paramref name="along"/>, or else
    /// what is left of the width. PowerPoint 16 (2026-12-24, 60 charts at 12 to 24pt) works turned
    /// labels out from where the categories stood before the plot gave way for them, takes those over an axis to
    /// lean as those under it do, and gives none a quarter turned any room.
    /// </summary>
    public (float Left, float Right) Overhang(float width, float left, float right, Func<int, double> place, float? along = null)
    {
        // However long the labels, half the width is the plot's
        float Grown(float already, double needed) =>
            Math.Max(already, (float) Math.Min(needed, width / 2));

        var span = along ?? width - left - right;
        foreach (var label in Quarter ? [] : drawn)
        {
            // The last one drawn has the room it would need at the very end, as PowerPoint leaves it
            var at = place(label == drawn[^1] ? texts.Count - 1 : label.Category);
            var (before, after) = Reach(label);
            if (Rotation != 0)
            {
                right = Grown(right, after - (1 - at) * span);
                left = Grown(left, before - at * span);
                continue;
            }

            if (at > 0)
            {
                right = Grown(right, (after - (1 - at) * (width - left)) / at);
            }

            if (at < 1)
            {
                left = Grown(left, (before - at * (width - right)) / (1 - at));
            }
        }

        return (left, right);
    }

    // How far a label reaches to either side of the middle of its category
    (double Before, double After) Reach(CategoryLabel label)
    {
        if (Rotation == 0)
        {
            return (label.Width / 2, label.Width / 2);
        }

        var length = label.Width * Along;
        var slant = label.Height * Down;
        return Rotation < 0 ? (length, slant) : (slant, length);
    }

    /// <summary>
    /// The middle of a turned label that hangs from <paramref name="edge"/> under <paramref name="centre"/>, or
    /// stands on it: by the middle of its end when it is turned a quarter, and otherwise by the corner nearest
    /// the axis.
    /// </summary>
    public (float X, float Y) Middle(CategoryLabel label, float centre, float edge)
    {
        var way = Over ? -1 : 1;
        if (Quarter)
        {
            return (centre, edge + way * label.Width / 2);
        }

        var side = way * Math.Sign(Rotation);
        return (
            (float) (centre + side * (label.Width * Along - label.Height * Down) / 2),
            (float) (edge + way * (label.Width * Down + label.Height * Along) / 2));
    }

    // What of a text fits a length with an ellipsis after it: as many whole words as do, or failing one,
    // as many characters
    string Shortened(string text, float length)
    {
        if (text.Length == 1)
        {
            return text;
        }

        List<int> words = [.. Enumerable.Range(1, text.Length - 1).Where(_ => text[_] == ' ' || text[_ - 1] == '-')];
        var fitting = Fitting(words.Count, _ => words[_ - 1]);
        if (fitting > 0)
        {
            return Cut(words[fitting - 1]);
        }

        return Cut(Math.Max(1, Fitting(text.Length - 1, _ => _)));

        // How many of the places a text could be cut at leave it short enough
        int Fitting(int count, Func<int, int> place)
        {
            var least = 0;
            while (least < count)
            {
                var middle = least + (count - least + 1) / 2;
                if (NaturalWidth(Cut(place(middle))) <= length)
                {
                    least = middle;
                }
                else
                {
                    count = middle - 1;
                }
            }

            return least;
        }

        string Cut(int end)
        {
            if (char.IsHighSurrogate(text[end - 1]))
            {
                end = end > 1 ? end - 1 : end + 1;
            }

            return text[..end] + '…';
        }
    }

    ParagraphElement Paragraph(string text) =>
        ChartComposer.Paragraph(text, style, TextAlignment.Left);

    float NaturalWidth(string text) =>
        WrappedWidth(text, 10000);

    float WrappedWidth(string text, float room) =>
        measurer.MeasureParagraphNaturalWidth(Paragraph(text), room);

    int Lines(string text, float room) =>
        Math.Max(1, measurer.LayoutLines(Paragraph(text), room).Count);
}
