/// <summary>
/// One stretch of a row of text that stands beside a float (<see cref="ParagraphRows"/>): the text set in it
/// and where it stands on the page. <paramref name="Line"/> has the row's own height and baseline, which its
/// stretches share. <paramref name="Left"/> and <paramref name="Shift"/> say where the text starts, the shift
/// being the first line's indent, and <paramref name="Room"/> how wide it may be from there.
/// <paramref name="AtFloat"/> is whether a float's edge and not the paragraph's own is what it starts at,
/// <paramref name="MarkerX"/> where the marker of a list goes that a float has moved, and
/// <paramref name="ShadeLeft"/> and <paramref name="ShadeRight"/> what the paragraph's shading covers.
/// </summary>
readonly record struct RowStretch(LaidOutLine Line, float Left, float Shift, float Room, bool AtFloat, float? MarkerX, float ShadeLeft, float ShadeRight);
