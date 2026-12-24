/// <summary>One step of an <see cref="ImageRecolor"/>.</summary>
abstract record ImageRecolorStep
{
    /// <summary>Where Office takes the step among the others of a blip; those of one rank keep their order.</summary>
    public abstract int Rank { get; }

    /// <summary>
    /// Applies the step to pixels of four bytes each: red, green, blue and an alpha the colours are not
    /// multiplied by.
    /// </summary>
    public abstract void Apply(Span<byte> pixels);
}
