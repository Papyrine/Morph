/// <summary>
/// A colour of a <see cref="PatternFill"/>'s cell and the rectangles it fills, in pattern pixels.
/// </summary>
sealed record PatternLayer(string ColorHex, double Alpha, IReadOnlyList<(int X, int Y, int Width, int Height)> Rectangles);
