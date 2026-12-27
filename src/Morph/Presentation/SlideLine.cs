/// <summary>
/// The line round a slide's shape: its colour, its width in points where it says one, how it is broken, and how it
/// goes round its corners.
/// </summary>
sealed record SlideLine(string ColorHex, double? WidthPoints, IReadOnlyList<double>? Dashes, bool RoundCap, StrokeJoin Join);
