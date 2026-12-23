/// <summary>
/// What one rung of the style ladder says about the typographic features: those it names, and those of
/// them it asks for rather than switches off. Each comes down the ladder by itself, as any run property
/// does: a run's <c>w14:ligatures</c> of <c>none</c> takes back its style's ligatures and not its
/// style's old-style figures (Word 16, 2026-12-24: 22 runs, each under document defaults that say
/// nothing, ligatures and old-style figures).
/// </summary>
readonly record struct DeclaredTypography(TypographicFeatures Named, TypographicFeatures Asked)
{
    const string word2010 = "http://schemas.microsoft.com/office/word/2010/wordml";

    /// <summary>This rung with <paramref name="over"/> on top of it: what that one names, it decides.</summary>
    public DeclaredTypography Layer(DeclaredTypography over) =>
        new(Named | over.Named, (Asked & ~over.Named) | over.Asked);

    /// <summary>
    /// Reads any <c>rPr</c>-shaped element. By name, since the SDK types these elements in a run's
    /// <c>w:rPr</c> and leaves them unknown in a style's.
    /// </summary>
    public static DeclaredTypography Read(OpenXmlElement? runProperties)
    {
        var named = TypographicFeatures.None;
        var asked = TypographicFeatures.None;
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
                child.NamespaceUri != word2010)
            {
                continue;
            }

            named |= feature;
            var asks = feature switch
            {
                TypographicFeatures.StylisticSets => child.ChildElements.Any(IsOn),
                TypographicFeatures.ContextualAlternates => IsOn(child),
                _ => Value(child) is not (null or "none" or "default")
            };
            if (asks)
            {
                asked |= feature;
            }
        }

        return new(named, asked);
    }

    static bool IsOn(OpenXmlElement element) =>
        Value(element) is not ("0" or "false" or "off");

    static string? Value(OpenXmlElement element) =>
        element
            .GetAttributes()
            .FirstOrDefault(_ => _.LocalName == "val")
            .Value;
}
