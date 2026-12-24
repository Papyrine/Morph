namespace Morph;

/// <summary>
/// An entry of the colour table: <c>RRGGBB</c>, or null for the automatic colour, and the theme's colour it
/// follows with its tint and shade out of 255.
/// </summary>
readonly record struct RtfColor(string? Hex, string? Theme = null, int Tint = 255, int Shade = 255);
