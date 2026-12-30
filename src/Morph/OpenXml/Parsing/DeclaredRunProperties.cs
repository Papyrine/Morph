/// <summary>
/// Run properties as DECLARED by one rung of the style ladder, as against the resolved values
/// <see cref="RunProperties"/> carries. Every member is nullable so "this rung said nothing" stays
/// distinguishable from "this rung said the default" — the distinction the table-style cascade turns on,
/// since a table style outranks the document defaults but is itself outranked by a paragraph style
/// (ECMA-376 §17.7.2).
/// </summary>
sealed record DeclaredRunProperties
{
    public string? FontFamily { get; init; }
    public double? FontSizePoints { get; init; }
    public string? ColorHex { get; init; }
    public bool? Bold { get; init; }
    public bool? Italic { get; init; }
    public bool? Underline { get; init; }
    public bool? Strikethrough { get; init; }
    public bool? AllCaps { get; init; }
    public bool? SmallCaps { get; init; }
    public bool? Emboss { get; init; }
    public bool? Imprint { get; init; }
    public bool? OutlineOnly { get; init; }
    public bool? Hidden { get; init; }

    // Not a toggle, for all that it is on or off: the nearest rung that declares it decides.
    public bool? DoubleStrikethrough { get; init; }

    public EmphasisMark? EmphasisMark { get; init; }

    public DeclaredAspects Aspects { get; init; }

    // The rung's w:kern as a size threshold in points; zero is an explicit "kerning off".
    public double? KerningMinFontSizePoints { get; init; }

    // The rung's typographic features, which say for themselves what it left unsaid.
    public DeclaredTypography Typography { get; init; }

    // The rung's w14:textFill as it stands in the file (DocumentParser.Filled reads it).
    public OpenXmlElement? TextFill { get; init; }

    public bool HasAny =>
        FontFamily != null ||
        FontSizePoints != null ||
        ColorHex != null ||
        Bold != null ||
        Italic != null ||
        Underline != null ||
        Strikethrough != null ||
        AllCaps != null ||
        SmallCaps != null ||
        Emboss != null ||
        Imprint != null ||
        OutlineOnly != null ||
        Hidden != null ||
        DoubleStrikethrough != null ||
        EmphasisMark != null ||
        KerningMinFontSizePoints != null ||
        Aspects != DeclaredAspects.None ||
        Typography.Named != TypographicFeatures.None ||
        TextFill != null;

    /// <summary>
    /// Layers <paramref name="over"/> on top of this rung — anything it declares wins, anything it
    /// leaves unsaid falls through. Used to fold a table style's whole-table rPr and the matching
    /// conditional region into one set, the conditional winning.
    /// </summary>
    public DeclaredRunProperties Layer(DeclaredRunProperties? over)
    {
        if (over == null)
        {
            return this;
        }

        return new()
        {
            FontFamily = over.FontFamily ?? FontFamily,
            FontSizePoints = over.FontSizePoints ?? FontSizePoints,
            ColorHex = over.ColorHex ?? ColorHex,
            Bold = over.Bold ?? Bold,
            Italic = over.Italic ?? Italic,
            Underline = over.Underline ?? Underline,
            Strikethrough = over.Strikethrough ?? Strikethrough,
            AllCaps = over.AllCaps ?? AllCaps,
            SmallCaps = over.SmallCaps ?? SmallCaps,
            Emboss = over.Emboss ?? Emboss,
            Imprint = over.Imprint ?? Imprint,
            OutlineOnly = over.OutlineOnly ?? OutlineOnly,
            Hidden = over.Hidden ?? Hidden,
            DoubleStrikethrough = over.DoubleStrikethrough ?? DoubleStrikethrough,
            EmphasisMark = over.EmphasisMark ?? EmphasisMark,
            Aspects = over.Aspects | Aspects,
            KerningMinFontSizePoints = over.KerningMinFontSizePoints ?? KerningMinFontSizePoints,
            Typography = Typography.Layer(over.Typography),
            TextFill = over.TextFill ?? TextFill
        };
    }

    /// <summary>
    /// Combines a toggle property (<c>w:b</c>, <c>w:i</c>, <c>w:caps</c>, …) across STYLE rungs:
    /// <paramref name="below"/> is what those below come to, <paramref name="declared"/> what the next
    /// declares, and <paramref name="documentDefault"/> the document defaults' own value.
    ///
    /// Toggles do not override — they XOR (ECMA-376 §17.7.3), and Word really does behave this way:
    /// probed with a table style's firstRow declaring <c>w:b</c>, a paragraph style that also declares
    /// <c>w:b</c> renders NOT bold, while one declaring <c>w:b w:val="0"</c> renders bold. A character
    /// style is a rung like the others, and <c>w:val="0"</c> in one leaves a bold paragraph style's text
    /// bold. What a rung turns over is the document defaults' state: with bold defaults, a style that
    /// declares <c>w:b</c> changes nothing and one that declares <c>w:val="0"</c> turns it over
    /// (<c>StyleLevelTests</c>). Direct run formatting is not a style rung and overrides the result outright.
    /// </summary>
    public static bool ToggleAcross(bool below, bool? declared, bool? documentDefault) =>
        below ^ (declared is { } value && value != (documentDefault ?? false));

    /// <summary>
    /// Reads a style rung's <c>w:rPr</c> as DECLARED values — only what the element actually states,
    /// so the table-style rung can be layered between the document defaults and a paragraph style
    /// without inventing values neither declared. Returns null when the rung says nothing usable.
    /// </summary>
    public static DeclaredRunProperties? Read(OpenXmlElement? rPr)
    {
        if (rPr == null)
        {
            return null;
        }

        string? fontFamily = null;
        var fonts = rPr.GetFirstChild<RunFonts>();
        if (fonts?.Ascii?.HasValue == true)
        {
            fontFamily = fonts.Ascii.Value;
        }

        var size = rPr.GetFirstChild<FontSize>();
        var sizePoints = OoxmlUnits.FontSizeHalfPointsToPoints(size?.Val?.Value);

        string? colorHex = null;
        var color = rPr.GetFirstChild<Color>();
        if (color?.Val?.HasValue == true &&
            color.Val.Value != "auto")
        {
            colorHex = color.Val.Value;
        }

        // A toggle element PRESENT with no w:val means on; w:val="0"/"false" means off. Absent stays
        // null so it contributes nothing to the XOR.
        static bool? Toggle<T>(OpenXmlElement rPr)
            where T : OnOffType
        {
            if (rPr.GetFirstChild<T>() is { } element)
            {
                return element.Val?.Value ?? true;
            }

            return null;
        }

        var declared = new DeclaredRunProperties
        {
            FontFamily = fontFamily,
            FontSizePoints = sizePoints,
            ColorHex = colorHex,
            Bold = Toggle<Bold>(rPr),
            Italic = Toggle<Italic>(rPr),
            Strikethrough = Toggle<Strike>(rPr),
            AllCaps = Toggle<Caps>(rPr),
            SmallCaps = Toggle<SmallCaps>(rPr),
            Emboss = Toggle<Emboss>(rPr),
            Imprint = Toggle<Imprint>(rPr),
            OutlineOnly = Toggle<Outline>(rPr),
            Hidden = Toggle<Vanish>(rPr),
            DoubleStrikethrough = Toggle<DoubleStrike>(rPr),
            EmphasisMark = EmphasisMarkOf(rPr),
            Aspects = AspectsOf(rPr),
            Underline = rPr.GetFirstChild<Underline>() is {Val.HasValue: true} u
                ? u.Val.Value != UnderlineValues.None
                : null,
            KerningMinFontSizePoints = KerningMinPoints(rPr),
            Typography = DeclaredTypography.Read(rPr),
            TextFill = TextFillOf(rPr)
        };

        if (declared.HasAny)
        {
            return declared;
        }

        return null;
    }

    static DeclaredAspects AspectsOf(OpenXmlElement rPr)
    {
        var aspects = DeclaredAspects.None;
        foreach (var child in rPr.ChildElements)
        {
            aspects |= child switch
            {
                RunFonts fonts when fonts.Ascii?.HasValue == true || fonts.AsciiTheme?.HasValue == true => DeclaredAspects.Font,
                FontSize => DeclaredAspects.FontSize,
                Color => DeclaredAspects.Color,
                Shading => DeclaredAspects.Shading,
                // w:val and w:color come down the ladder apart
                Underline underline =>
                    (underline.Val?.HasValue == true ? DeclaredAspects.UnderlineLine : DeclaredAspects.None) |
                    (string.IsNullOrEmpty(underline.Color?.Value) ? DeclaredAspects.None : DeclaredAspects.UnderlineColor),
                Spacing => DeclaredAspects.CharacterSpacing,
                CharacterScale => DeclaredAspects.CharacterScale,
                Kern => DeclaredAspects.Kerning,
                VerticalTextAlignment => DeclaredAspects.VerticalAlignment,
                Position => DeclaredAspects.Position,
                Border => DeclaredAspects.Border,
                _ => DeclaredAspects.None
            };
        }

        return aspects;
    }

    // Read as written, since the SDK throws for a kind it does not know. A run that says "none" takes its
    // style's mark off.
    public static EmphasisMark? EmphasisMarkOf(OpenXmlElement? rPr) =>
        rPr?.GetFirstChild<Emphasis>()?.Val?.InnerText switch
        {
            "none" => global::EmphasisMark.None,
            "dot" => global::EmphasisMark.Dot,
            "comma" => global::EmphasisMark.Comma,
            "circle" => global::EmphasisMark.Circle,
            "underDot" => global::EmphasisMark.UnderDot,
            _ => null
        };

    // By name, since the SDK types the element in a run's w:rPr and leaves it unknown in a style's.
    public static OpenXmlElement? TextFillOf(OpenXmlElement? rPr)
    {
        foreach (var child in (IEnumerable<OpenXmlElement>?) rPr?.ChildElements ?? [])
        {
            if (child is
                {
                    LocalName: "textFill",
                    NamespaceUri: DeclaredTypography.Word2010
                })
            {
                return child;
            }
        }

        return null;
    }

    // What one rung's w:rPr says about kerning: the w:kern threshold in points (zero switches it
    // off), or null when the rung does not mention it.
    public static double? KerningMinPoints(OpenXmlElement? rPr) =>
        rPr?.GetFirstChild<Kern>()?.Val.HalfPointsToPoints();
}
