/// <summary>
/// What one rung of the style ladder says about the typographic features: those it names, and those of
/// them it asks for rather than switches off. Each comes down the ladder by itself, as any run property
/// does: a run's <c>w14:ligatures</c> of <c>none</c> takes back its style's ligatures and not its
/// style's old-style figures (Word 16, 2026-12-24: 22 runs, each under document defaults that say
/// nothing, ligatures and old-style figures). <c>Ligatures</c> is which ligatures they are: none where no
/// rung names any, which is where Word sets none (<see cref="RunProperties.Ligatures"/>).
/// </summary>
readonly record struct DeclaredTypography(TypographicFeatures Named, TypographicFeatures Asked, LigatureMode Ligatures)
{
    public const string Word2010 = "http://schemas.microsoft.com/office/word/2010/wordml";

    /// <summary>This rung with <paramref name="over"/> on top of it: what that one names, it decides.</summary>
    public DeclaredTypography Layer(DeclaredTypography over) =>
        new(
            Named | over.Named,
            (Asked & ~over.Named) | over.Asked,
            over.Named.HasFlag(TypographicFeatures.Ligatures) ? over.Ligatures : Ligatures);

    /// <summary>
    /// Reads any <c>rPr</c>-shaped element. By name, since the SDK types these elements in a run's
    /// <c>w:rPr</c> and leaves them unknown in a style's.
    /// </summary>
    public static DeclaredTypography Read(OpenXmlElement? runProperties)
    {
        var named = TypographicFeatures.None;
        var asked = TypographicFeatures.None;
        var ligatures = LigatureMode.None;
        foreach (var child in (IEnumerable<OpenXmlElement>?) runProperties?.ChildElements ?? [])
        {
            var feature = child.LocalName switch
            {
                "ligatures" => TypographicFeatures.Ligatures,
                "numForm" => TypographicFeatures.NumberForm,
                "numSpacing" => TypographicFeatures.NumberSpacing,
                "stylisticSets" => TypographicFeatures.StylisticSets,
                "cntxtAlts" => TypographicFeatures.ContextualAlternates,
                _ => TypographicFeatures.None
            };
            if (feature == TypographicFeatures.None ||
                child.NamespaceUri != Word2010)
            {
                continue;
            }

            // The first of two alike is the one read, as with every other run property.
            if (named.HasFlag(feature))
            {
                continue;
            }

            named |= feature;
            if (feature == TypographicFeatures.Ligatures)
            {
                ligatures = LigaturesOf(Value(child));
            }

            asked |= feature switch
            {
                TypographicFeatures.StylisticSets => SetsOf(child),
                TypographicFeatures.ContextualAlternates => IsOn(child) ? feature : TypographicFeatures.None,
                TypographicFeatures.Ligatures => Value(child) is null or "none" ? TypographicFeatures.None : feature,
                _ => Value(child) switch
                {
                    "oldStyle" => TypographicFeatures.OldStyleFigures,
                    "lining" => TypographicFeatures.LiningFigures,
                    "proportional" => TypographicFeatures.ProportionalFigures,
                    "tabular" => TypographicFeatures.TabularFigures,
                    _ => TypographicFeatures.None
                }
            };
        }

        return new(named, asked, ligatures);
    }

    // The sets that are on, a font having twenty of them (ss01 to ss20).
    static TypographicFeatures SetsOf(OpenXmlElement sets)
    {
        var asked = TypographicFeatures.None;
        foreach (var set in sets.ChildElements.Where(IsOn))
        {
            var id = set
                .GetAttributes()
                .FirstOrDefault(_ => _.LocalName == "id")
                .Value;
            if (int.TryParse(id, CultureInfo.InvariantCulture, out var number) &&
                number is >= 1 and <= 20)
            {
                asked |= GlyphFeatures.StylisticSet(number);
            }
        }

        return asked;
    }

    // The value names each kind it switches on (standardContextualHistorical), or is all or none.
    static LigatureMode LigaturesOf(string? value)
    {
        if (value == null)
        {
            return LigatureMode.None;
        }

        if (value == "all")
        {
            return LigatureMode.All;
        }

        var mode = LigatureMode.None;
        foreach (var (name, kind) in ligatureKinds)
        {
            if (value.Contains(name, StringComparison.OrdinalIgnoreCase))
            {
                mode |= kind;
            }
        }

        return mode;
    }

    static readonly (string Name, LigatureMode Kind)[] ligatureKinds =
    [
        ("standard", LigatureMode.Standard),
        ("contextual", LigatureMode.Contextual),
        ("historical", LigatureMode.Historical),
        ("discretional", LigatureMode.Discretional)
    ];

    static bool IsOn(OpenXmlElement element) =>
        Value(element) is not ("0" or "false" or "off");

    static string? Value(OpenXmlElement element) =>
        element
            .GetAttributes()
            .FirstOrDefault(_ => _.LocalName == "val")
            .Value;
}
