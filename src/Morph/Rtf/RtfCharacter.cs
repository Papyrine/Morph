namespace Morph;

/// <summary>
/// The look of text, as the control words so far leave it. Fonts and colours are places in their tables, lengths
/// are in the units RTF gives them in, and the kinds go by their OOXML names.
/// </summary>
readonly record struct RtfCharacter
{
    /// <summary>What a font or a size is that nothing says.</summary>
    public const int Unsaid = -1;

    public RtfCharacter()
    {
    }

    public int Style { get; init; }

    public int Font { get; init; } = Unsaid;
    public int HighFont { get; init; } = Unsaid;
    public int EastAsiaFont { get; init; } = Unsaid;
    public int ComplexFont { get; init; } = Unsaid;

    /// <summary>In half points.</summary>
    public int Size { get; init; } = Unsaid;

    public int ComplexSize { get; init; } = Unsaid;

    public bool Bold { get; init; }
    public bool ComplexBold { get; init; }
    public bool Italic { get; init; }
    public bool ComplexItalic { get; init; }
    public bool Caps { get; init; }
    public bool SmallCaps { get; init; }
    public bool Strike { get; init; }
    public bool DoubleStrike { get; init; }
    public bool Outline { get; init; }
    public bool Shadow { get; init; }
    public bool Emboss { get; init; }
    public bool Imprint { get; init; }
    public bool Hidden { get; init; }
    public bool RightToLeft { get; init; }

    /// <summary>Text a tracked change took out, which is not printed.</summary>
    public bool Deleted { get; init; }

    public int Color { get; init; }

    /// <summary>In twips.</summary>
    public int Spacing { get; init; }

    /// <summary>In percent.</summary>
    public int Scale { get; init; } = 100;

    /// <summary>The size kerning starts at, in half points.</summary>
    public int Kerning { get; init; }

    /// <summary>How far it is raised, in half points.</summary>
    public int Position { get; init; }

    public int Highlight { get; init; }
    public string? Underline { get; init; }
    public int UnderlineColor { get; init; }
    public RtfBorder? Border { get; init; }
    public RtfShading Shading { get; init; }

    /// <summary><c>superscript</c> or <c>subscript</c>.</summary>
    public string? Vertical { get; init; }

    /// <summary>
    /// This laid over <paramref name="below"/>: what it says that <paramref name="plain"/>, the look of text
    /// nothing is said of, does not, and the rest as it is below.
    /// </summary>
    public RtfCharacter Over(RtfCharacter below, RtfCharacter plain) =>
        new()
        {
            Style = Pick(Style, below.Style, plain.Style),
            Font = Pick(Font, below.Font, plain.Font),
            HighFont = Pick(HighFont, below.HighFont, plain.HighFont),
            EastAsiaFont = Pick(EastAsiaFont, below.EastAsiaFont, plain.EastAsiaFont),
            ComplexFont = Pick(ComplexFont, below.ComplexFont, plain.ComplexFont),
            Size = Pick(Size, below.Size, plain.Size),
            ComplexSize = Pick(ComplexSize, below.ComplexSize, plain.ComplexSize),
            Bold = Bold || below.Bold,
            ComplexBold = ComplexBold || below.ComplexBold,
            Italic = Italic || below.Italic,
            ComplexItalic = ComplexItalic || below.ComplexItalic,
            Caps = Caps || below.Caps,
            SmallCaps = SmallCaps || below.SmallCaps,
            Strike = Strike || below.Strike,
            DoubleStrike = DoubleStrike || below.DoubleStrike,
            Outline = Outline || below.Outline,
            Shadow = Shadow || below.Shadow,
            Emboss = Emboss || below.Emboss,
            Imprint = Imprint || below.Imprint,
            Hidden = Hidden || below.Hidden,
            RightToLeft = RightToLeft || below.RightToLeft,
            Color = Pick(Color, below.Color, plain.Color),
            Spacing = Pick(Spacing, below.Spacing, plain.Spacing),
            Scale = Pick(Scale, below.Scale, plain.Scale),
            Kerning = Pick(Kerning, below.Kerning, plain.Kerning),
            Position = Pick(Position, below.Position, plain.Position),
            Highlight = Pick(Highlight, below.Highlight, plain.Highlight),
            Underline = Pick(Underline, below.Underline, plain.Underline),
            UnderlineColor = Pick(UnderlineColor, below.UnderlineColor, plain.UnderlineColor),
            Border = Pick(Border, below.Border, plain.Border),
            Shading = Pick(Shading, below.Shading, plain.Shading),
            Vertical = Pick(Vertical, below.Vertical, plain.Vertical)
        };

    static T Pick<T>(T own, T below, T plain) =>
        EqualityComparer<T>.Default.Equals(own, plain) ? below : own;
}
