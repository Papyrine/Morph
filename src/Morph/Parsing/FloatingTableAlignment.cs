/// <summary>
/// Which side of what it is anchored to a floating table stands at (w:tblpPr/@w:tblpXSpec). Inside is the
/// left of an odd page and the right of an even one, and outside the other way about: Word put
/// <c>outside</c> at the right of page 1 and the left of page 2 (<c>_probe_cells5</c>, 2026-12-24).
/// </summary>
enum FloatingTableAlignment
{
    Left,
    Center,
    Right,
    Inside,
    Outside
}
