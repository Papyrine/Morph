namespace Morph;

/// <summary>What a group's control words change, which its closing brace puts back.</summary>
readonly record struct RtfState(RtfCharacter Character, RtfParagraph Paragraph)
{
    /// <summary>The font whose character set the bytes of text are in.</summary>
    public int TextFont { get; init; }

    /// <summary>Which of a run's fonts <c>\f</c> and <c>\af</c> name: the word of its slot, null for no one of them.</summary>
    public string? FontSlot { get; init; }

    /// <summary>Whether the words are of what the text looks like in a complex script.</summary>
    public bool Complex { get; init; }

    /// <summary>How many characters after a <c>\u</c> stand in for it.</summary>
    public int Fallback { get; init; } = 1;

    /// <summary>The relationship of the link the text is part of, or its bookmark after a <c>#</c>.</summary>
    public string? Link { get; init; }

    /// <summary>Whether what is said of a row is of a table's in a table.</summary>
    public bool InNestedRow { get; init; }

    /// <summary>What the end of the group ends with it.</summary>
    public RtfEnding Ending { get; init; }
}
