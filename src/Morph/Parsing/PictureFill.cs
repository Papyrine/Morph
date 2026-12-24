/// <summary>
/// The picture a text box or a part of a chart is filled with (<c>a:blipFill</c>), as a
/// <see cref="FloatingShapeElement"/> holds one.
/// </summary>
sealed record PictureFill(byte[] Data, string? ContentType)
{
    /// <summary>As <see cref="FloatingShapeElement.ImageOpacity"/>.</summary>
    public double Opacity { get; init; } = 1;

    /// <summary>As <see cref="FloatingShapeElement.ImageCrop"/>.</summary>
    public ImageCrop? Crop { get; init; }

    /// <summary>As <see cref="FloatingShapeElement.ImageTile"/>.</summary>
    public ImageTile? Tile { get; init; }

    /// <summary>As <see cref="FloatingShapeElement.ImageRecolor"/>.</summary>
    public ImageRecolor? Recolor { get; init; }
}
