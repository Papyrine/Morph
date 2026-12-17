/// <summary>
/// Shared tab-stop snapping math used by both rendering backends.
/// All coordinates are in points, measured from the left margin.
/// </summary>
static class TabStopResolver
{
    /// <summary>
    /// Resolves the destination X coordinate for a tab character starting at <paramref name="cursorX"/>.
    /// </summary>
    /// <param name="cursorX">Current cursor X (points from left margin).</param>
    /// <param name="measureFollowingWidth">
    /// Measures the width of the text fragment that follows the tab, up to the next tab or
    /// end-of-line. Only Center and Right stops (and Decimal without a prefix) need it, so it is
    /// invoked lazily — Left/default tabs, the common case, skip the measurement entirely (the
    /// layout loop re-measures the same text word-by-word right after).
    /// </param>
    /// <param name="tabStops">Paragraph tab stops sorted ascending by <see cref="TabStop.PositionPoints"/>.</param>
    /// <param name="defaultTabStopPoints">Document-level default tab width (typically 36 pt = 0.5").</param>
    /// <param name="leftIndentPoints">Paragraph left indent; default tabs are multiples of this base.</param>
    /// <param name="decimalPrefixWidth">
    /// Width of the following text up to (but excluding) its decimal point, used to align
    /// <see cref="TabAlignment.Decimal"/> stops. When null or no decimal point is present,
    /// decimal stops fall back to right-alignment.
    /// </param>
    /// <param name="availableEndX">
    /// Optional right-edge X (absolute, in points) of the visible content area — the paragraph's
    /// cell or column content width, NOT reduced by the paragraph's right indent (Word honours
    /// explicit stops inside the indent zone, <see cref="ReachesMargin"/>). A Right/Center/Decimal
    /// stop past this edge clamps to the line's end, the right indent where there is one and this edge
    /// where there is not — Word right-aligns TOC page numbers at the cell edge when the TOC style's
    /// stop exceeds the cell (business-plans/12/13, table_of_contents/03, verified against Word). Only
    /// compatibility mode 15 clamps; the measurer passes null in older modes, where Word sets the
    /// text at the stop wherever it lies (<see cref="CompatibilitySettings.ClampsTabStops"/>).
    /// </param>
    /// <param name="indentEndX">
    /// Optional X (absolute, in points) of the paragraph's right indent: the content area's edge less
    /// the right indent. Centre or decimal text that would run past it from a stop inside it is pulled
    /// back to end there (<see cref="PullBackEnd"/>). In mode 14 a stop at or past it runs over
    /// (<see cref="RunsOver"/>); in mode 15 one between it and the margin lets the line reach the margin.
    /// </param>
    /// <returns>
    /// The destination in points, the matched <see cref="TabStop"/> (null for default-tab snap), and
    /// whether the text after the tab runs over, set as the stop says however far it runs so the line
    /// is not charged for it (<see cref="RunsOver"/>), or reaches the margin (<see cref="ReachesMargin"/>).
    /// If no valid destination is found past the cursor, the destination is the cursor and the stop
    /// null — the tab collapses.
    /// </returns>
    public static TabResolution Resolve(
        double cursorX,
        Func<double> measureFollowingWidth,
        IReadOnlyList<TabStop> tabStops,
        double defaultTabStopPoints,
        double leftIndentPoints,
        double? decimalPrefixWidth = null,
        double? availableEndX = null,
        double? indentEndX = null)
    {
        double? measuredFollowingWidth = null;
        double FollowingWidth() => measuredFollowingWidth ??= measureFollowingWidth();

        // Try each explicit stop whose position is strictly beyond the cursor.
        // For Right/Center/Decimal, the effective destination may land behind the cursor if the
        // measured following text is too wide — in that case skip to the next stop.
        foreach (var stop in tabStops)
        {
            // A bar stop draws a rule and is no stop: Word sends a tab past it (IsStop).
            if (!IsStop(stop))
            {
                continue;
            }

            var stopPosition = stop.PositionPoints;
            var reachesMargin = ReachesMargin(stopPosition, availableEndX, indentEndX);

            // Word CLAMPS a Right/Center/Decimal stop past the paragraph's wrap width to the wrap
            // width itself: business-plans/12's TOC cell inherits TOC1's 539.5pt stop inside a
            // ~310pt cell, and Word right-aligns the page numbers at the CELL's edge (verified
            // against its render; business-plans/13's stop sits just past its cell and lands the
            // same way). table_of_contents/03 — dot leaders to the cell edge and no number — is
            // the same clamp: that fixture's entries have NO text after the tab at all, so the
            // leader filling to the clamped stop is everything Word shows, not a rule that drops
            // the following text when it would start past the edge. Under a right indent the stop
            // clamps to the indent, not the margin, and is then a stop there like any other
            // (ClampedEnd), unless it is past the margin by no more than the tolerance that lets it
            // reach the margin.
            if (availableEndX is { } endX &&
                stopPosition > endX &&
                stop.Alignment is TabAlignment.Right or TabAlignment.Center or TabAlignment.Decimal)
            {
                stopPosition = reachesMargin ? endX : ClampedEnd(endX, indentEndX);
            }

            var pullBackEnd = reachesMargin ? availableEndX : PullBackEnd(stopPosition, availableEndX, indentEndX);

            var destination = stop.Alignment switch
            {
                TabAlignment.Center => stopPosition - FollowingWidth() / 2.0,
                TabAlignment.Right => stopPosition - FollowingWidth(),
                // Decimal: align the decimal point of the following text at the tab position.
                // If the caller didn't measure a decimal-prefix width (or the following text has no
                // decimal point), behave like Right — that's what Word does as a fallback.
                TabAlignment.Decimal => stopPosition - (decimalPrefixWidth ?? FollowingWidth()),
                _ => stopPosition
            };

            // Compatibility mode 14 sets the text of a stop at or past the right indent as the stop says,
            // wherever it runs, and never wraps the line for it: a right stop's text that does not fit
            // before the stop starts at the pen instead (RunsOver).
            if (RunsOver(stopPosition, cursorX, availableEndX, indentEndX))
            {
                return new(Math.Max(destination, cursorX), stop, true);
            }

            // Centre or decimal text that would run past the end it may reach is pulled back to end there,
            // set as a right stop at that end would set it — and so, like one, collapses on to the next
            // stop when that leaves it behind the pen (Word then wraps the tab, as it does a right one).
            if (pullBackEnd is { } end &&
                stop.Alignment is TabAlignment.Center or TabAlignment.Decimal &&
                destination + FollowingWidth() > end)
            {
                destination = end - FollowingWidth();
            }

            if (stopPosition <= cursorX)
            {
                continue;
            }

            // A stop that lets the line reach the margin is never passed over: text that cannot end where
            // the stop sets it starts at the pen instead, and the line wraps at the margin.
            if (reachesMargin)
            {
                return new(Math.Max(destination, cursorX), stop, false)
                {
                    ReachesMargin = true
                };
            }

            if (destination > cursorX)
            {
                return new(destination, stop, false);
            }
        }

        // No explicit stop matched — fall through to default tab stops.
        // Defaults are only consulted past the last explicit stop (per OOXML).
        if (defaultTabStopPoints <= 0)
        {
            return new(cursorX, null, false);
        }

        var lastExplicit = leftIndentPoints;
        foreach (var stop in tabStops)
        {
            if (IsStop(stop))
            {
                lastExplicit = stop.PositionPoints;
            }
        }

        var basePosition = Math.Max(leftIndentPoints, lastExplicit);

        // Snap to the next multiple of defaultTabStopPoints past cursorX, measured from basePosition.
        var offsetFromBase = cursorX - basePosition;
        var nextMultipleIndex = Math.Floor(offsetFromBase / defaultTabStopPoints) + 1;
        var destinationX = basePosition + nextMultipleIndex * defaultTabStopPoints;

        // A cursor standing on a default stop goes on to the next one, even where the division above
        // lands a hair under the multiple it stands on. So a default tab always moves the pen on: with
        // defaultTabStopPoints above zero, it never collapses.
        if (destinationX <= cursorX + 1e-6)
        {
            destinationX += defaultTabStopPoints;
        }

        return new(destinationX, null, false);
    }

    /// <summary>
    /// Whether the text after a tab to a stop at <paramref name="stopPosition"/> runs on as the stop sets it,
    /// uncharged. Only compatibility mode 14 does this (the mode that does not clamp,
    /// <paramref name="availableEndX"/> null), and only for a stop ahead of the pen and at or past the right
    /// indent (the margin without one). Word-probed by rendering (Word 16, 2026-12-15 and 16, read off its
    /// XPS): "NameName…" (eight, 256pt) then a tab and 300pt of "M", Arial 12 on a 468pt measure. A right
    /// stop at 468 or 500pt, or at 432, 440 or 468pt under a 36pt right indent, set the text at the pen and
    /// ran it past the margin on the one line, as it did six spaced words and, after "Name", twelve; a later
    /// left or right stop was not used. A centre stop at 468pt centred the text on it (from 315pt) and a
    /// decimal one stood its point on it, each past the margin, as they did at 432 and 500pt under the
    /// indent. A left stop at the margin, or at 432, 440 or 480pt under the indent, set the text at the stop
    /// and ran it past the margin too. A right stop at 467 or 460pt sent the tab to the next line, as a
    /// left one at 440pt did, and as a right one at 420pt did under the indent.
    /// </summary>
    static bool RunsOver(double stopPosition, double cursorX, double? availableEndX, double? indentEndX) =>
        availableEndX == null &&
        indentEndX is { } indentEnd &&
        stopPosition >= indentEnd - 0.01 &&
        stopPosition > cursorX;

    /// <summary>
    /// Whether a stop at <paramref name="stopPosition"/> lets the line reach the margin: in compatibility
    /// mode 15, a stop at or past a right indent and not past the margin. Text set at such a stop may run
    /// into the indent as far as the margin, and the line wraps there rather than at the indent. Word-probed
    /// by rendering (Word 16, 2026-12-16, read off its XPS): "NameName…" (eight, 256pt) then a tab and "M"s,
    /// Arial 12 on a 468pt measure with a 36pt right indent. A right stop at 432, 440 or 468pt kept the tab
    /// on the line however long its text: 180pt of "M" went from the pen to 436.5, and 300pt broke at the
    /// margin, 21 "M"s on the line and the rest on the next, where it wrapped at the indent again; six
    /// spaced "MMMMM" set four on the line. Right-aligned text that fits ends at the stop (440). A centre or
    /// decimal stop there set its text likewise, pulled back to end at the margin rather than the indent,
    /// and a left stop at 432 or 440pt set three or two "M"s before the margin. A right stop at 420pt, inside
    /// the indent, wrapped the tab, as every stop at the margin does without an indent; one past the margin
    /// (480 or 500pt) is clamped to the indent (<see cref="ClampedEnd"/>).
    /// </summary>
    static bool ReachesMargin(double stopPosition, double? availableEndX, double? indentEndX) =>
        availableEndX is { } end &&
        indentEndX is { } indentEnd &&
        indentEnd < end - 0.01 &&
        stopPosition >= indentEnd - 0.01 &&
        stopPosition <= end + 0.01;

    /// <summary>
    /// Where a right, centre or decimal stop past the margin is clamped to in mode 15: the right indent,
    /// where there is one. Word-probed by rendering (Word 16, 2026-12-16): under a 36pt right indent, right,
    /// centre and decimal stops at 480 and 500pt on a 468pt measure ended 100pt of "M" at 432, as a right
    /// stop at 432 does, and with 300pt sent the tab to the next line, where it ended there too.
    /// </summary>
    static double ClampedEnd(double availableEndX, double? indentEndX)
    {
        if (indentEndX is { } indentEnd && indentEnd < availableEndX)
        {
            return indentEnd;
        }

        return availableEndX;
    }

    /// <summary>
    /// Where centre or decimal text from a stop at <paramref name="stopPosition"/> has to end, or null where
    /// it may run on. Word-probed over COM (Word 16, Arial 12 on a 468pt measure, 2026-12-15), with
    /// "Name⇥" then text 32pt and 82pt too long for a centre stop at 400pt, and a decimal one: both modes 14
    /// and 15 end the text at the margin, exactly where a right stop at 468pt sets it (centre 268.2 and 168.0,
    /// decimal 358.2 and 298.2); with a 36pt right indent, a centre stop at 380pt ends it at 432, the
    /// indent. A stop past the indent is where the modes part: at 440pt (past 432) or 500pt (past the
    /// margin) mode 14 centres the text on the stop and lets it run over, while mode 15 ends it at the
    /// margin from a stop that reaches it (<see cref="ReachesMargin"/>) and at the indent from one clamped
    /// there (<see cref="ClampedEnd"/>).
    /// </summary>
    static double? PullBackEnd(double stopPosition, double? availableEndX, double? indentEndX)
    {
        if (indentEndX is { } indentEnd &&
            stopPosition <= indentEnd + 0.01)
        {
            return indentEnd;
        }

        return availableEndX;
    }

    /// <summary>
    /// Whether a tab can stop at <paramref name="stop"/>. A bar stop cannot: it only draws a rule, and
    /// Word neither stops a tab at it nor counts the default stops from it. Word-probed over COM (Word 16,
    /// modes 14 and 15, 2026-12-06): with a bar stop at 100pt and a left stop at 200pt, "A⇥TARGET" set
    /// TARGET at 199.8pt; with the bar stop alone it went to the 36pt default, and from text ending near
    /// 136pt to 144pt, the next 36pt multiple from the margin rather than from the bar.
    /// </summary>
    public static bool IsStop(TabStop stop) =>
        stop.Alignment is not (TabAlignment.Bar or TabAlignment.Clear);
}
