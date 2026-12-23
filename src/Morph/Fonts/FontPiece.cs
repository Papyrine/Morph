/// <summary>
/// A stretch of a run's text set in one font (<see cref="GlyphBorrower"/>).
/// </summary>
/// <param name="Text">The stretch as it is laid out, without the characters that only chose how to draw it.</param>
/// <param name="Borrowed">The properties it is drawn with in a font it borrows; null in the run's own.</param>
/// <param name="Metrics">The metrics of the font it is in.</param>
readonly record struct FontPiece(string Text, RunProperties? Borrowed, FontMetrics Metrics);
