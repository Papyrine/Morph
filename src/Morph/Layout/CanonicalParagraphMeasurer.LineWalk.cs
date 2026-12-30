// A paragraph set a line at a time, each line in the room its caller finds for it: what text beside a
// float needs, whose lines are as wide as the float leaves them (ParagraphRows). A line comes out as the
// wrap of the whole paragraph at one width would set it (BuildWrap), since it is that wrap, stopped after
// one line.
sealed partial class CanonicalParagraphMeasurer
{
    /// <summary>
    /// Where in a paragraph's text a line starts. It holds nothing that setting a line changes, so a line can
    /// be set again from it in other room. <see cref="Ended"/> is past the paragraph's last line.
    /// </summary>
    internal abstract class LinePlace
    {
        public bool Started { get; init; }
        public bool Ended { get; init; }
    }

    // Ahead is what a broken word became, set in front of Source from Index on: a word cut in two is the
    // place's own, and Source is the paragraph's, shared by every place in it. Gap is what the line opens with
    // of what stood before its first word (OpenLine), and AfterBreak that a w:br ended the line before.
    sealed class TextPlace : LinePlace
    {
        public required List<Piece> Source { get; init; }
        public int Index { get; init; }
        public IReadOnlyList<Piece> Ahead { get; init; } = [];
        public IReadOnlyList<Piece> Gap { get; init; } = [];
        public bool Reopening { get; init; }
        public bool AfterBreak { get; init; }
        public int HyphenatedLines { get; init; }
    }

    /// <summary>
    /// The room a line is set in. <paramref name="Row"/> is the number of the row it stands in, and
    /// <paramref name="Beside"/> the part of it a float leaves, null for the paragraph's own measure.
    /// <paramref name="MayRefuse"/> has a word too long for the room left for the next, where at the
    /// paragraph's own measure it is set for want of anywhere longer.
    /// </summary>
    internal readonly record struct LineRoom(int Row, StretchRoom? Beside, bool MayRefuse);

    /// <summary>
    /// The part of a line beside a float: how wide its text may be, where the text starts right of the
    /// paragraph's LeftIndent, and, where the float cuts the line short, where it ends right of the measure's
    /// left edge.
    /// </summary>
    internal readonly record struct StretchRoom(float Width, float TextStart, float? End);

    // One line being set: the pieces it can draw on and what comes of it.
    sealed class LineWalk(TextPlace from, LineRoom room, List<Piece> window, bool windowIsAll)
    {
        // The window's pieces up to here are the place's own, and Source goes on from sourceIndex after them.
        int ownEnd = from.Ahead.Count;
        int sourceIndex = from.Index;

        public TextPlace From { get; } = from;
        public LineRoom Room { get; } = room;
        public List<Piece> Window { get; } = window;
        public bool WindowIsAll { get; } = windowIsAll;

        // The window ended before the line did, and has to be longer
        public bool Short { get; private set; }

        // The line's first word does not fit the room (LineRoom.MayRefuse)
        public bool Refused { get; private set; }

        public TextPlace? Next { get; private set; }

        public bool RunsShort(int reached)
        {
            Short |= !WindowIsAll && reached >= Window.Count;
            return Short;
        }

        public void Refuse() =>
            Refused = true;

        // A word of the window was broken, and what it was replaced by is longer or shorter
        public void Replaced(int start, int count, int by)
        {
            var end = start + count;
            if (end > ownEnd)
            {
                sourceIndex += end - ownEnd;
                ownEnd = start + by;
            }
            else
            {
                ownEnd += by - count;
            }
        }

        public void Finish(int index, bool reopening, bool afterBreak, IReadOnlyList<Piece> gap, int hyphenatedLines)
        {
            var ahead = index < ownEnd ? Window.GetRange(index, ownEnd - index) : [];
            var resume = sourceIndex + Math.Max(0, index - ownEnd);
            Next = new()
            {
                Source = From.Source,
                Index = resume,
                Ahead = ahead,
                Gap = gap,
                Reopening = reopening,
                AfterBreak = afterBreak,
                HyphenatedLines = hyphenatedLines,
                Started = true,
                Ended = !afterBreak &&
                        ahead.Count == 0 &&
                        resume >= From.Source.Count
            };
        }
    }

    // How many pieces a line is given to start with, and how many times more when it needs more than that
    const int walkWindow = 96;
    const int walkWindowGrowth = 4;

    /// <summary>
    /// Where a paragraph set a line at a time starts, null when it takes no line. A word too long for the
    /// paragraph's own measure is cut as it is there, whatever room its lines get.
    /// </summary>
    internal LinePlace? FirstPlace(ParagraphElement paragraph, float maxWidth, DropCapCut cut = default)
    {
        if (TakesNoLine(paragraph))
        {
            return null;
        }

        return new TextPlace
        {
            Source = WholeWords(paragraph, maxWidth, cut)
        };
    }

    /// <summary>
    /// Sets one line from <paramref name="from"/> in the room given. The line is null when the room was refused
    /// (<see cref="LineRoom.MayRefuse"/>), where the place stays as it was, and when nothing is left to set,
    /// where the place has ended.
    /// </summary>
    internal (LaidOutLine? Line, LinePlace Next) NextLine(ParagraphElement paragraph, float maxWidth, DropCapCut cut, LinePlace from, LineRoom room)
    {
        var place = (TextPlace) from;
        if (place.Ended)
        {
            return (null, place);
        }

        for (var size = walkWindow;; size *= walkWindowGrowth)
        {
            var left = place.Source.Count - place.Index;
            var take = Math.Min(size, left);
            List<Piece> window =
            [
                with(place.Ahead.Count + take + 2),
                .. place.Ahead,
                .. place.Source.GetRange(place.Index, take)
            ];
            var walk = new LineWalk(place, room, window, take == left);
            var lines = BuildWrap(paragraph, maxWidth, buildItems: true, cut: cut, walk: walk);
            if (walk.Short)
            {
                continue;
            }

            if (walk.Refused)
            {
                return (null, place);
            }

            var next = walk.Next!;
            if (lines.Count == 0)
            {
                return (null, next);
            }

            var line = lines[0];
            if (!place.Started)
            {
                line = RaiseForLabel(paragraph, [line])[0];
            }

            return (Contents(paragraph, line, first: !place.Started, last: next.Ended), next);
        }
    }
}
