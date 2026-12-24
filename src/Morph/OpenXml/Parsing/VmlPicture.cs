/// <summary>
/// The picture a VML shape holds, an OLE object's preview or one of a <c>w:pict</c>'s own
/// (<see cref="OlePreviewParser"/>): its bytes and type, the drawing a metafile plays into, its size in
/// points and its alt text.
/// </summary>
sealed record VmlPicture(
    byte[] Data,
    string ContentType,
    MetafileDrawing? Metafile,
    double WidthPoints,
    double HeightPoints,
    string? Description)
{
    /// <summary>Where it floats, or null for one that stands in the line.</summary>
    public VmlFloat? Float { get; init; }

    public ImageCrop? Crop { get; init; }
    public ImageRecolor? Recolor { get; init; }

    /// <summary>How far it is turned clockwise, once mirrored.</summary>
    public double RotationDegrees { get; init; }

    public bool FlipHorizontal { get; init; }
    public bool FlipVertical { get; init; }

    /// <summary>The line round it, which Word draws round one that floats and not round one in the line.</summary>
    public ImageOutline? Outline { get; init; }

    public bool ClipToEllipse { get; init; }

    /// <inheritdoc cref="FloatingImageElement.ClipSubpaths"/>
    public IReadOnlyList<IReadOnlyList<(double X, double Y)>>? ClipSubpaths { get; init; }
}
