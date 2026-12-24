namespace Morph;

/// <summary>A level of a list.</summary>
sealed record RtfLevel
{
    /// <summary>How it is numbered: Word's own number for the format, 23 for bullets and 255 for none.</summary>
    public int Format { get; init; }

    public int Start { get; init; } = 1;

    /// <summary>What stands before the text, a level's number written as <c>%1</c>.</summary>
    public string Text { get; init; } = "";

    /// <summary>What is after the number: 0 for a tab, 1 for a space and 2 for nothing.</summary>
    public int Follow { get; init; }

    /// <summary>0 for a number at the left of its place, 1 for one in the middle and 2 for one at the right.</summary>
    public int Justification { get; init; }

    /// <summary>Whether it goes on counting after a level above it has.</summary>
    public bool NoRestart { get; init; }

    /// <summary>Whether the levels above it are in digits in its number.</summary>
    public bool Legal { get; init; }

    /// <summary>The paragraph style that goes with it, null for none.</summary>
    public int? Style { get; init; }

    /// <summary>The look of the number.</summary>
    public RtfCharacter Character { get; init; }

    /// <summary>The paragraph's indents and stops, null where the level gives none.</summary>
    public RtfParagraph? Paragraph { get; init; }
}
