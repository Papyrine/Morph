/// <summary>
/// Represents an inline image.
/// </summary>
sealed class ImageElement : DocumentElement
{
    public required byte[] ImageData { get; init; }
    public required double WidthPoints { get; init; }
    public required double HeightPoints { get; init; }
    public string? ContentType { get; init; }

    /// <summary>Alt text from <c>wp:docPr</c> / <c>pic:cNvPr</c> (@descr, else @title). Null when
    /// the source supplies none. The text exporters surface it as the image's alt / caption.</summary>
    public string? Description { get; init; }

    /// <summary>
    /// The raster Office saved beside the picture when <see cref="ContentType"/> is "image/svg+xml";
    /// see <see cref="FloatingImageElement.RasterFallbackData"/>.
    /// </summary>
    public byte[]? RasterFallbackData { get; init; }

    public string? RasterFallbackContentType { get; init; }

    /// <summary>Rotation in degrees (clockwise). 0 means no rotation.</summary>
    public double RotationDegrees { get; init; }

    /// <summary>Horizontal mirror (a:xfrm/@flipH).</summary>
    public bool FlipHorizontal { get; init; }

    /// <summary>Vertical mirror (a:xfrm/@flipV).</summary>
    public bool FlipVertical { get; init; }

    /// <summary>Source-rectangle crop (a:srcRect). Null = no crop.</summary>
    public ImageCrop? Crop { get; init; }

    /// <summary>What the blip does to the picture's colours, null for nothing (<see cref="ImageRecolor"/>).</summary>
    public ImageRecolor? Recolor { get; init; }

    /// <summary>Constant transparency from <c>a:alphaModFix</c> as a multiplier on the picture's
    /// alpha; 1 (the default) draws it opaque. Independent of <see cref="Recolor"/> — a blip
    /// may declare both.</summary>
    public double Opacity { get; init; } = 1;

    /// <summary>The picture's soft edges and blur; see <see cref="FloatingImageElement.Softening"/>.</summary>
    public ImageSoftening? Softening { get; init; }
}
