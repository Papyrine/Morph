/// <summary>
/// The typographic features Word 2010 added to a run's properties. Each property is one member: a property
/// of several values is the values together, so what a rung of the style ladder names takes the whole
/// property over and what it asks for is one of its values (<see cref="DeclaredTypography"/>).
/// </summary>
[Flags]
enum TypographicFeatures
{
    None = 0,

    /// <summary><c>w14:ligatures</c>, of any kind.</summary>
    Ligatures = 1 << 0,

    OldStyleFigures = 1 << 1,
    LiningFigures = 1 << 2,

    /// <summary><c>w14:numForm</c>.</summary>
    NumberForm = OldStyleFigures | LiningFigures,

    ProportionalFigures = 1 << 3,
    TabularFigures = 1 << 4,

    /// <summary><c>w14:numSpacing</c>.</summary>
    NumberSpacing = ProportionalFigures | TabularFigures,

    /// <summary><c>w14:cntxtAlts</c>.</summary>
    ContextualAlternates = 1 << 5,

    /// <summary><c>w14:stylisticSets</c>: a bit for each of the twenty sets, the first the lowest.</summary>
    StylisticSets = 0xFFFFF << 6
}
