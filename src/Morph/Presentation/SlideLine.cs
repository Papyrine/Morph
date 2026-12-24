/// <summary>The line round a slide's shape: its colour, its width in points where it says one, and how it is broken.</summary>
sealed record SlideLine(string ColorHex, double? WidthPoints, IReadOnlyList<double>? Dashes, bool RoundCap);
