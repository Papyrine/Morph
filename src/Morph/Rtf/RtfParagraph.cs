namespace Morph;

/// <summary>
/// The format of a paragraph, as the control words so far leave it. Lengths are in twips, and the kinds go by
/// their OOXML names.
/// </summary>
sealed record RtfParagraph
{
    /// <summary>
    /// What a paragraph of a file that defines no style of its own is formatted against: the Normal of Word's own
    /// blank document. A paragraph that says nothing says <c>after="0"</c> and <c>line="240"</c> of itself then,
    /// and leaves the space above it, which is the same in both, to the document's Normal (Word 16, 2026-12-24).
    /// </summary>
    public static RtfParagraph WordNormal { get; } = new()
    {
        After = 160,
        Line = 259,
        LineIsMultiple = true
    };

    public int Style { get; init; }

    /// <summary>The value of <c>w:jc</c>, as for text that runs to the right.</summary>
    public string Alignment { get; init; } = "left";

    public int Left { get; init; }
    public int Right { get; init; }

    /// <summary>What the first line is moved by, less than nothing for one that hangs out.</summary>
    public int First { get; init; }

    public int Before { get; init; }
    public int After { get; init; }
    public bool BeforeAuto { get; init; }
    public bool AfterAuto { get; init; }

    /// <summary>
    /// The line spacing: in twips, an exact one less than nothing, or in 240ths of a line with
    /// <see cref="LineIsMultiple"/>.
    /// </summary>
    public int Line { get; init; }

    public bool LineIsMultiple { get; init; }

    public bool KeepLines { get; init; }
    public bool KeepNext { get; init; }
    public bool PageBreakBefore { get; init; }
    public bool WidowControl { get; init; } = true;
    public bool Contextual { get; init; }
    public bool RightToLeft { get; init; }
    public bool NoLineNumbers { get; init; }
    public bool NoHyphens { get; init; }

    /// <summary>The outline level from 0, and 9 for the body's text.</summary>
    public int OutlineLevel { get; init; } = 9;

    /// <summary>The stops in order. A list of its own for each change, so formats can share one.</summary>
    public IReadOnlyList<RtfTab> Tabs { get; init; } = [];

    public RtfBorder? Top { get; init; }
    public RtfBorder? LeftSide { get; init; }
    public RtfBorder? Bottom { get; init; }
    public RtfBorder? RightSide { get; init; }
    public RtfBorder? Between { get; init; }

    public RtfShading Shading { get; init; }

    /// <summary>The numbering (<c>\ls</c>), or 0.</summary>
    public int List { get; init; }

    public int ListLevel { get; init; }

    /// <summary>How many tables deep it stands.</summary>
    public int Nesting { get; init; }

    /// <summary>The style of the table it is in, 0 for none.</summary>
    public int TableStyle { get; init; }

    /// <summary>The parts of that style (<c>firstRow</c>) that its cell is one of.</summary>
    public RtfTableParts TableParts { get; init; }
}
