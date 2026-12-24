namespace Morph;

/// <summary>
/// The page of a section, in twips. What a file says nothing of is an American letter page with an inch all round,
/// though the specification has an inch and a quarter on its sides (Word 16, 2026-12-24).
/// </summary>
sealed record RtfSection
{
    public int Width { get; init; } = 12240;
    public int Height { get; init; } = 15840;
    public int Left { get; init; } = 1440;
    public int Right { get; init; } = 1440;
    public int Top { get; init; } = 1440;
    public int Bottom { get; init; } = 1440;
    public int Header { get; init; } = 720;
    public int Footer { get; init; } = 720;
    public int Gutter { get; init; }
    public bool Landscape { get; init; }
    public int Columns { get; init; } = 1;
    public int ColumnSpacing { get; init; } = 720;
    public bool LineBetween { get; init; }
    public bool TitlePage { get; init; }

    /// <summary>The value of <c>w:type</c>.</summary>
    public string Break { get; init; } = "nextPage";

    /// <summary>The value of <c>w:vAlign</c>, null for the top.</summary>
    public string? Alignment { get; init; }

    /// <summary>The value of <c>w:pgNumType/@w:fmt</c>, null for plain numbers.</summary>
    public string? NumberFormat { get; init; }

    /// <summary>The page's number, null where the section goes on from the one before.</summary>
    public int? FirstNumber { get; init; }
}
