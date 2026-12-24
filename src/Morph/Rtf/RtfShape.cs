namespace Morph;

/// <summary>
/// A drawing that stands on the page beside the text, or a group of them, as far as it has been read. What is not
/// said of one is what Word takes for it: it stands from the page's margins, and text goes round it (Word 16,
/// 2026-12-24).
/// </summary>
sealed class RtfShape(bool isGroup)
{
    public bool IsGroup { get; } = isGroup;

    /// <summary>Its edges in twips, from what it stands from.</summary>
    public int Left { get; set; }

    public int Top { get; set; }

    public int Right { get; set; }

    public int Bottom { get; set; }

    /// <summary>What it stands from across the page and down it, by its control words.</summary>
    public string Across { get; set; } = "margin";

    public string Down { get; set; } = "margin";

    /// <summary>Whether its properties say what it stands from instead.</summary>
    public bool IgnoresAcross { get; set; }

    public bool IgnoresDown { get; set; }

    /// <summary>How text goes round it: 1 above and below, 3 not at all, and any other number on its sides.</summary>
    public int Wrap { get; set; } = 2;

    /// <summary>Which sides: 0 both, 1 the left, 2 the right, 3 the wider.</summary>
    public int Sides { get; set; }

    public bool IsBehindText { get; set; }

    /// <summary>Its place in the pile, from the bottom.</summary>
    public int Order { get; set; }

    /// <summary>What Office's own names for a shape's properties say, in Office's units.</summary>
    public Dictionary<string, string> Properties { get; } = [];

    /// <summary>The relationships of the pictures among those properties.</summary>
    public Dictionary<string, string> Pictures { get; } = [];

    /// <summary>The paragraphs in it.</summary>
    public StringBuilder? Text { get; set; }

    /// <summary>The markup of a group's shapes.</summary>
    public StringBuilder Members { get; } = new();

    public long Number(string property, long otherwise = 0) =>
        Properties.TryGetValue(property, out var value) &&
        long.TryParse(value, NumberStyles.Integer, CultureInfo.InvariantCulture, out var number)
            ? Math.Clamp(number, int.MinValue, uint.MaxValue)
            : otherwise;

    public bool Is(string property, bool otherwise = false) =>
        Number(property, otherwise ? 1 : 0) != 0;
}
