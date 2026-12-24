/// <summary>
/// The rows a paragraph is set in where floats may stand in its way: each line as wide as the floats it meets
/// leave it, and the full measure again from the first line below them. A row beside a float in the middle has
/// a stretch of text on either side of it, on one baseline, filled from the left (from the right in a
/// right-to-left paragraph).
///
/// <para>Word-probed (Word 16, modes 14 and 15, its XPS, 2026-12-25, Arial 10 on a 468pt measure). A line meets
/// a float when its box does, the leading a multiple adds under it left out and the first line's space before
/// taken in: a 20pt float under a 40pt space before narrowed the line below it. A row that a taller word grows
/// into a float is set again beside it. A word that fits no stretch goes to the next and at last below the
/// float, and is only ever broken at the full measure. Text put off to below a float keeps its space before
/// under the float's foot. The indents count from the column and not from the float, so that a hanging first
/// line starts at the later of the float's edge and its own place, and a first-line indent is added to where
/// the first stretch starts.</para>
///
/// <para>While no float is in the way the rows are the lines <see cref="CanonicalParagraphMeasurer"/> has for
/// the paragraph at its measure, and nothing more is worked out. Once one is, they are set one at a time as
/// they are asked for, from where the page has got to (<see cref="Start"/>).</para>
/// </summary>
sealed class ParagraphRows
{
    // Setting a row again for having grown into a float ends here at the latest
    const int mostTries = 8;

    // How often a row steps down beside outlines that leave it no room, and by how much at the least: past any page
    const int mostSteps = 2000;
    const float leastStep = 1;

    const float tolerance = 0.01f;

    // Above is how far below the row before it the row stands, for the floats it was put off by. Number is its
    // first stretch's place among the paragraph's lines, and Stretches is null for a row at the full measure.
    readonly record struct Row(float Above, LaidOutLine Line, IReadOnlyList<RowStretch>? Stretches, int Number, float Foot, CanonicalParagraphMeasurer.LinePlace Next);

    readonly CanonicalParagraphMeasurer measurer;
    readonly ParagraphElement paragraph;
    readonly ParagraphProperties properties;
    readonly float width;
    readonly DropCapCut cut;
    readonly WrapObstacles? obstacles;
    readonly IReadOnlyList<LaidOutLine> lines;

    // Set once a float is in the way: the rows so far, and where the text starts
    List<Row>? rows;
    CanonicalParagraphMeasurer.LinePlace? firstPlace;

    int startRow;
    float left;
    float startTop;
    float startLead;

    public ParagraphRows(CanonicalParagraphMeasurer measurer, ParagraphElement paragraph, float width, WrapObstacles? obstacles, DropCapCut cut = default)
    {
        this.measurer = measurer;
        this.paragraph = paragraph;
        this.width = width;
        this.cut = cut;
        this.obstacles = obstacles;
        properties = paragraph.Properties;
        lines = measurer.LayoutLineContents(paragraph, width, cut);
    }

    /// <summary>
    /// Sets the rows from <paramref name="row"/> on from <paramref name="top"/> in the column that starts at
    /// <paramref name="columnLeft"/>. <paramref name="lead"/> is the space above the first of them that is the
    /// paragraph's own.
    /// </summary>
    public void Start(int row, float columnLeft, float top, float lead)
    {
        startRow = row;
        left = columnLeft;
        startTop = top;
        startLead = lead;
        if (rows == null)
        {
            if (obstacles is not {Any: true} ||
                lines.Count == 0)
            {
                return;
            }

            var bottom = top;
            for (var index = row; index < lines.Count; index++)
            {
                bottom += lines[index].Height;
            }

            var (boundLeft, boundRight) = Bounds(row == 0);
            if (!obstacles.Meet(boundLeft, boundRight, top - lead, bottom))
            {
                return;
            }

            // The rows already placed stood clear of every float, and are the lines at the full measure
            firstPlace = measurer.FirstPlace(paragraph, width, cut)!;
            rows = [];
            for (var index = 0; index < row; index++)
            {
                var (line, next) = measurer.NextLine(paragraph, width, cut, index == 0 ? firstPlace : rows[index - 1].Next, new(index, null, false));
                rows.Add(new(0, line ?? lines[index], null, index, 0, next));
            }

            return;
        }

        rows.RemoveRange(row, rows.Count - row);
    }

    /// <summary>Whether the paragraph has a row at <paramref name="index"/>, setting those up to it.</summary>
    public bool Has(int index)
    {
        if (rows == null)
        {
            return index < lines.Count;
        }

        while (rows.Count <= index)
        {
            if (Set() is not { } row)
            {
                return false;
            }

            rows.Add(row);
        }

        return true;
    }

    /// <summary>
    /// How many rows the paragraph has from <paramref name="index"/> on, counting no further than one past
    /// <paramref name="taken"/> of them where floats are in the way.
    /// </summary>
    public int Remaining(int index, int taken)
    {
        if (rows == null)
        {
            return lines.Count - index;
        }

        var last = index + taken + 1;
        while (last >= index &&
               !Has(last))
        {
            last--;
        }

        return last + 1 - index;
    }

    /// <summary>The row's height, baseline and notes; its text too where it is at the full measure.</summary>
    public LaidOutLine Line(int index) =>
        rows == null ? lines[index] : rows[index].Line;

    /// <summary>How far below the row before it the row stands, having been put off to below a float.</summary>
    public float Above(int index) =>
        rows == null ? 0 : rows[index].Above;

    /// <summary>The row's stretches in the order they are read in, or null for a row at the full measure.</summary>
    public IReadOnlyList<RowStretch>? Stretches(int index) =>
        rows?[index].Stretches;

    /// <summary>The place of the row's first line among the paragraph's, each stretch being a line.</summary>
    public int Number(int index) =>
        rows == null ? index : rows[index].Number;

    float IndentLeft => left + (float) properties.LeftIndentPoints;

    // How far the first line starts from the LeftIndent; a list's marker is what starts there
    float FirstShift()
    {
        if (properties.Numbering is {Text.Length: > 0})
        {
            return measurer.MarkerPlacement(paragraph).MarkerOffset;
        }

        return (float) (properties.FirstLineIndentPoints - properties.HangingIndentPoints);
    }

    // What a row's text may stand between with no float in the way
    (float Left, float Right) Bounds(bool first)
    {
        var from = IndentLeft;
        var to = left + width - (float) properties.RightIndentPoints;
        if (!first)
        {
            return (from, to);
        }

        // A first line that starts before the others does. A right-to-left one is indented from the right.
        var outdent = Math.Min(0, FirstShift());
        return properties.IsRightToLeft ? (from, to - outdent) : (from + outdent, to);
    }

    // The next row, or null where the text has ended
    Row? Set()
    {
        var index = rows!.Count;
        var from = index == 0 ? firstPlace! : rows[index - 1].Next;
        if (from.Ended)
        {
            return null;
        }

        var starts = index == startRow;
        var bottomOfLast = starts ? startTop : rows[index - 1].Foot;
        var lead = starts ? startLead : 0;
        var number = 0;
        if (index > 0)
        {
            var last = rows[index - 1];
            number = last.Number + (last.Stretches?.Count ?? 1);
        }

        var (boundLeft, boundRight) = Bounds(index == 0);
        if (cut.Cuts(index))
        {
            boundLeft += cut.Inset;
        }

        var top = bottomOfLast - lead;
        var step = 0f;
        var steps = 0;
        while (true)
        {
            // Nothing says how tall the row is until something is set in it, and only then which floats it meets
            var reach = lead + 2 * tolerance;
            var stretches = Free(top, reach);
            (LaidOutLine Line, IReadOnlyList<RowStretch>? Stretches, CanonicalParagraphMeasurer.LinePlace Next)? set = null;
            for (var tries = 0; tries < mostTries; tries++)
            {
                set = Fill(index, from, stretches);
                if (set is not { } filled)
                {
                    break;
                }

                var needs = lead + filled.Line.Height - filled.Line.Overhang;
                if (needs <= reach)
                {
                    break;
                }

                reach = needs;
                var again = Free(top, reach);
                if (Alike(again, stretches))
                {
                    break;
                }

                stretches = again;
            }

            if (set is not { } found)
            {
                if (step == 0)
                {
                    step = Math.Max(leastStep, lead + Beginning(index, from));
                }

                // The first line's space before is part of what it steps down by
                if (steps++ < mostSteps &&
                    obstacles!.Below(boundLeft, boundRight, top, top + reach, step) is { } below &&
                    below > top)
                {
                    top = below;
                    continue;
                }

                // Nothing to go below: set as if there were no float
                if (Fill(index, from, null) is not { } whole)
                {
                    return null;
                }

                found = whole;
            }

            var above = top + lead - bottomOfLast;
            return new(above, found.Line, found.Stretches, number, top + lead + found.Line.Height, found.Next);
        }

        // Null where no float is met
        IReadOnlyList<(float Left, float Right)>? Free(float from, float reach)
        {
            if (obstacles!.Meet(boundLeft, boundRight, from, from + reach))
            {
                return obstacles.Stretches(boundLeft, boundRight, from, from + reach);
            }

            return null;
        }

        static bool Alike(IReadOnlyList<(float Left, float Right)>? one, IReadOnlyList<(float Left, float Right)>? other)
        {
            if (one == null ||
                other == null)
            {
                return ReferenceEquals(one, other);
            }

            return one.SequenceEqual(other);
        }
    }

    // How tall a row is with only its first word, a multiple's leading left out: a line of Arial 10 with a 20pt
    // word further on stepped down by 11.5pt and one that starts with it by 23, at one and a half lines as at
    // single ones (Word-probed 2026-12-25)
    float Beginning(int index, CanonicalParagraphMeasurer.LinePlace from) =>
        measurer.NextLine(paragraph, width, cut, from, new(index, new(0, 0, null), MayRefuse: false)).Line is { } line
            ? line.Height - line.Overhang
            : 0;

    // A row's text set in the stretches it has, null when none of them takes any
    (LaidOutLine Line, IReadOnlyList<RowStretch>? Stretches, CanonicalParagraphMeasurer.LinePlace Next)? Fill(int index, CanonicalParagraphMeasurer.LinePlace from, IReadOnlyList<(float Left, float Right)>? stretches)
    {
        if (stretches == null)
        {
            var (line, next) = measurer.NextLine(paragraph, width, cut, from, new(index, null, false));
            if (line is { } whole)
            {
                return (whole, null, next);
            }

            return null;
        }

        var filled = new List<RowStretch>(stretches.Count);
        var place = from;
        for (var step = 0; step < stretches.Count && !place.Ended; step++)
        {
            var room = stretches[properties.IsRightToLeft ? stretches.Count - 1 - step : step];
            var stretch = Room(index, room, first: index == 0 && filled.Count == 0);
            var textLeft = stretch.TextLeft;
            var textWidth = stretch.Left + stretch.Shift + stretch.Room - textLeft;
            if (textWidth <= 0)
            {
                continue;
            }

            float? end = stretch.EndsAtFloat ? room.Right - left : null;
            var (line, next) = measurer.NextLine(paragraph, width, cut, place, new(index, new(textWidth, textLeft - IndentLeft, end), MayRefuse: true));
            place = next;
            if (line is { } text)
            {
                filled.Add(new(text, stretch.Left, stretch.Shift, stretch.Room, stretch.AtFloat, stretch.MarkerX, Math.Max(room.Left, IndentLeft), room.Right));
            }
        }

        if (filled.Count == 0)
        {
            return null;
        }

        return (OneLine(filled), filled, place);
    }

    // How a stretch is set: where its text starts, and the marker with it, in the paragraph's first line
    (float Left, float Shift, float Room, float TextLeft, bool AtFloat, float? MarkerX, bool EndsAtFloat) Room(int index, (float Left, float Right) room, bool first)
    {
        var (boundLeft, boundRight) = Bounds(index == 0);
        var own = IndentLeft;
        if (cut.Cuts(index))
        {
            boundLeft += cut.Inset;
            own += cut.Inset;
        }

        var atFloat = room.Left > boundLeft + tolerance;
        var endsAtFloat = room.Right < boundRight - tolerance;
        if (!first)
        {
            var start = Math.Max(room.Left, own);
            return (start, 0, room.Right - start, start, atFloat, null, endsAtFloat);
        }

        var shift = FirstShift();
        if (properties.IsRightToLeft)
        {
            return (room.Left, 0, room.Right - Math.Max(0, shift) - room.Left, room.Left, atFloat, null, endsAtFloat);
        }

        if (properties.Numbering is not {Text.Length: > 0})
        {
            if (!atFloat)
            {
                return (own, shift, room.Right - own - shift, own + shift, false, null, endsAtFloat);
            }

            var start = room.Left + Math.Max(0, shift);
            return (start, 0, room.Right - start, start, true, null, endsAtFloat);
        }

        if (!atFloat)
        {
            return (own, 0, room.Right - own, own + measurer.MarkerTextShift(paragraph), false, null, endsAtFloat);
        }

        var (offset, textShift) = measurer.MarkerPlacement(paragraph, room.Left + Math.Max(0, shift) - own);
        var text = own + textShift;
        return (text, 0, room.Right - text, text, true, own + offset, endsAtFloat);
    }

    // The stretches of a row stand on one baseline and are as tall as the tallest of them: a 20pt word in either
    // moved both (Word 16, 2026-12-25). Each is given the row's box, and what comes back is the row as one line.
    static LaidOutLine OneLine(List<RowStretch> stretches)
    {
        if (stretches.Count == 1)
        {
            return stretches[0].Line;
        }

        var ascent = 0f;
        var below = 0f;
        var naturalBelow = 0f;
        foreach (var stretch in stretches)
        {
            var line = stretch.Line;
            ascent = Math.Max(ascent, line.Ascent);
            below = Math.Max(below, line.Height - line.Ascent);
            naturalBelow = Math.Max(naturalBelow, line.Height - line.Overhang - line.Ascent);
        }

        List<string>? footnotes = null;
        List<string>? endnotes = null;
        for (var index = 0; index < stretches.Count; index++)
        {
            var line = stretches[index].Line;
            if (line.FootnoteReferenceIds is { } footnoteIds)
            {
                (footnotes ??= []).AddRange(footnoteIds);
            }

            if (line.EndnoteReferenceIds is { } endnoteIds)
            {
                (endnotes ??= []).AddRange(endnoteIds);
            }

            stretches[index] = stretches[index] with
            {
                Line = line with
                {
                    Ascent = ascent,
                    Height = ascent + below,
                    Overhang = below - naturalBelow
                }
            };
        }

        return stretches[0].Line with
        {
            FootnoteReferenceIds = footnotes,
            EndnoteReferenceIds = endnotes
        };
    }
}
