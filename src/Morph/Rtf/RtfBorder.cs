namespace Morph;

/// <summary>
/// A border as RTF gives it: its kind by its OOXML name (null while none is given, which draws nothing), its
/// width and its distance from what it is round in twips, and its colour by its place in the colour table.
/// </summary>
sealed record RtfBorder(string? Kind = null, int Width = 0, int Space = 0, int Color = 0);
