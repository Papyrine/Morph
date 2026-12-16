/// <summary>
/// What a drop cap takes out of the paragraph it drops into: its first <see cref="Lines"/> lines are
/// set <see cref="Inset"/> points narrower, and start that far in, beside the cap. Word-probed
/// (_probe_dropcap, 2026-12-17, read off its XPS): the inset is the cap's advance plus the frame's
/// w:hSpace — 59.44pt for a 67.25pt "W" with none, 124.92pt for a 120.1pt one with 18pt — and line
/// N + 1 returns to the margin. The default cuts nothing.
/// </summary>
readonly record struct DropCapCut(int Lines, float Inset)
{
    public bool Cuts(int line) =>
        line < Lines &&
        Inset > 0;
}
