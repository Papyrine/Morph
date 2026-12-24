/// <summary>Counts what it is asked to draw, and hands back opaque pixels.</summary>
sealed class CountedEffects : IImageEffects
{
    public int Drawn { get; private set; }

    public int Width { get; private set; }

    public int Height { get; private set; }

    public RenderFonts? Fonts { get; private set; }

    public byte[]? Bake(byte[] data, ImageRecolor? recolor, double opacity) => null;

    public byte[]? Draw(IReadOnlyList<PlacedItem> items, int width, int height, int dpi, RenderFonts fonts)
    {
        Drawn++;
        Width = width;
        Height = height;
        Fonts = fonts;
        var pixels = new byte[width * height * 4];
        pixels.AsSpan().Fill(255);
        return pixels;
    }
}
