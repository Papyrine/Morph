/// <summary>
/// Where the fonts of a conversion come from, and how it draws their glyphs: what a raster backend needs to
/// draw a part of its pages in pixels of its own (<see cref="IImageEffects.Draw"/>) as the rest is drawn.
/// </summary>
sealed record RenderFonts(double WidthScale = 1, Func<string, string?>? Fallback = null, string? Directory = null, bool? Deterministic = null);
