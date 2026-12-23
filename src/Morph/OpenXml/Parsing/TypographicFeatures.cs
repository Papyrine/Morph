/// <summary>
/// The typographic features Word 2010 added to a run's properties, each a property of its own.
/// </summary>
[Flags]
enum TypographicFeatures
{
    None = 0,

    /// <summary><c>w14:ligatures</c>, of any kind.</summary>
    Ligatures = 1 << 0,

    /// <summary><c>w14:numForm</c>: lining or old-style figures.</summary>
    NumberForm = 1 << 1,

    /// <summary><c>w14:numSpacing</c>: proportional or tabular figures.</summary>
    NumberSpacing = 1 << 2,

    /// <summary><c>w14:stylisticSets</c>.</summary>
    StylisticSets = 1 << 3,

    /// <summary><c>w14:cntxtAlts</c>.</summary>
    ContextualAlternates = 1 << 4
}
