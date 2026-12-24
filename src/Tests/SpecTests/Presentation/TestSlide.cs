/// <summary>
/// One slide of a <see cref="TestDeck"/>, with a layout, master and theme of its own. Each part is
/// the markup of its shapes, empty by default.
/// </summary>
sealed record TestSlide(string Shapes)
{
    public string LayoutShapes { get; init; } = "";

    /// <summary>The slide's own <c>p:bg</c>.</summary>
    public string Background { get; init; } = "";

    /// <summary>The slide master's <c>p:bg</c>.</summary>
    public string MasterBackground { get; init; } = "";

    /// <summary>The deck's picture part, embedded on the slide as <c>rIdPicture</c>.</summary>
    public byte[]? Picture { get; init; }

    /// <summary>The type of <see cref="Picture"/>.</summary>
    public string PictureType { get; init; } = "image/png";

    /// <summary>The drawing <see cref="Picture"/> is a picture of, embedded as <c>rIdSvg</c>.</summary>
    public byte[]? Svg { get; init; }

    /// <summary>The shapes of a SmartArt drawing, whose frame names its data as <c>rIdDiagram</c>.</summary>
    public string? Diagram { get; init; }

    /// <summary>An address the slide's shapes can link to, as <c>rIdLink</c>.</summary>
    public string? Link { get; init; }

    public string Accent1 { get; init; } = "4472C4";

    public string Accent2 { get; init; } = "ED7D31";

    public string BodyFont { get; init; } = "Calibri";

    /// <summary>The theme's three <c>a:fillStyleLst</c> fills.</summary>
    public string Fills { get; init; } = TestDeck.PlaceholderFills;

    /// <summary>The widths of the theme's three <c>a:lnStyleLst</c> lines, in points.</summary>
    public int[] LineWidths { get; init; } = [1, 1, 1];

    /// <summary>The theme's three <c>a:bgFillStyleLst</c> fills.</summary>
    public string BackgroundFills { get; init; } = TestDeck.PlaceholderFills;
}
