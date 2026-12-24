namespace Morph;

/// <summary>
/// A font of the font table: its name, the Windows character set its text is in, null where the table does not
/// say, the code page where it gives one, and the theme's font it stands for (<c>minorHAnsi</c>).
/// </summary>
sealed record RtfFont(string Name, int? Charset = null, int? CodePage = null, string? Theme = null);
