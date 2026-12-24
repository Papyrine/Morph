/// <summary>
/// Which of a run's properties a rung of the style ladder declares, a style's with those of the styles it
/// is based on. The values are in the style's resolved <see cref="RunProperties"/>, which cannot say
/// whether a value is the style's own or the document's default.
/// </summary>
[Flags]
enum DeclaredAspects
{
    None = 0,
    Font = 1 << 0,
    FontSize = 1 << 1,
    Color = 1 << 2,
    Shading = 1 << 3,
    UnderlineLine = 1 << 4,
    UnderlineColor = 1 << 5,
    CharacterSpacing = 1 << 6,
    CharacterScale = 1 << 7,
    Kerning = 1 << 8,
    VerticalAlignment = 1 << 9,
    Position = 1 << 10,
    Border = 1 << 11
}
