/// <summary>
/// What a blip does to its picture's colours (<c>a:clrChange</c>, <c>a:biLevel</c>, <c>a:grayscl</c>,
/// <c>a:duotone</c>, <c>a:lum</c>), as the steps Office takes one after another. Carried on the laid-out
/// image so every painter and the HTML export recolour from one recipe.
/// </summary>
/// <remarks>
/// Most pictures that carry any are only <see cref="Matrices"/>, which a painter hangs on its draw as a
/// colour filter, with no pass over the pixels. A step that is no matrix (<see cref="NeedsPixels"/>) is
/// worked out on the decoded picture by <see cref="Apply"/>, before anything scales it, which is where
/// Office does it: a picture of alternate key and blue columns, a colour change to green and a tenth of
/// the size, prints as the halfway of green and blue in Word and in PowerPoint (2026-12-24).
/// </remarks>
sealed class ImageRecolor : IEquatable<ImageRecolor>
{
    // The pixels a step goes over before the next one takes them: 64 KB, which stays in the cache, so
    // several steps are still one pass over a large picture's memory.
    const int blockBytes = 1 << 16;

    readonly ImageRecolorStep[] steps;

    ImageRecolor(ImageRecolorStep[] steps)
    {
        this.steps = steps;
        Matrices = steps.OfType<ImageColorMatrix>().ToArray();
    }

    /// <summary>
    /// The recolour made of these steps, or null when there are none, which leaves a plain picture every
    /// painter's untouched fast path. They are taken in the order Office works in, whatever order the
    /// blip lists them in: the colour changes on the picture's own colours, then black and white, then
    /// the matrices in document order (PowerPoint 16 and Word 16, sixteen pairs both ways round,
    /// 2026-12-24).
    /// </summary>
    public static ImageRecolor? For(params IEnumerable<ImageRecolorStep> steps)
    {
        var ordered = steps.OrderBy(_ => _.Rank).ToArray();
        return ordered.Length == 0 ? null : new(ordered);
    }

    /// <summary>The recolour that shades (<see cref="ImageColorMatrix.Shade"/>) what this one, if any, leaves.</summary>
    public static ImageRecolor? Shaded(ImageRecolor? recolor, double shade)
    {
        if (shade == 0)
        {
            return recolor;
        }

        return For([.. recolor?.Steps ?? [], ImageColorMatrix.Shade(shade)]);
    }

    public IReadOnlyList<ImageRecolorStep> Steps => steps;

    /// <summary>The steps that are colour matrices: all there are, unless <see cref="NeedsPixels"/>.</summary>
    public IReadOnlyList<ImageColorMatrix> Matrices { get; }

    /// <summary>Whether a step is a rule about each pixel that no colour matrix states.</summary>
    public bool NeedsPixels => Matrices.Count < steps.Length;

    /// <summary>
    /// Recolours a decoded picture where it lies: four bytes to a pixel, red, green, blue and an alpha the
    /// colours are not multiplied by.
    /// </summary>
    public void Apply(Span<byte> pixels)
    {
        for (var offset = 0; offset < pixels.Length; offset += blockBytes)
        {
            var block = pixels.Slice(offset, Math.Min(blockBytes, pixels.Length - offset));
            foreach (var step in steps)
            {
                step.Apply(block);
            }
        }
    }

    public bool Equals(ImageRecolor? other) =>
        other is not null &&
        steps.AsSpan().SequenceEqual(other.steps);

    public override bool Equals(object? other) =>
        Equals(other as ImageRecolor);

    public override int GetHashCode()
    {
        var hash = new HashCode();
        foreach (var step in steps)
        {
            hash.Add(step);
        }

        return hash.ToHashCode();
    }
}
