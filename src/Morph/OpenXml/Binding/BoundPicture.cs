/// <summary>The picture a bound picture control shows, out of the base64 text of its node.</summary>
sealed record BoundPicture(byte[] Data, string ContentType, double WidthPoints, double HeightPoints)
{
    /// <summary>
    /// The picture, or null when the text is not base64 or holds no PNG, JPEG, GIF or BMP: Word then draws
    /// the mark of a picture it cannot show, 2.4pt across, and Morph leaves the picture the control holds.
    /// </summary>
    public static BoundPicture? Read(string text)
    {
        byte[] data;
        try
        {
            data = Convert.FromBase64String(text);
        }
        catch (FormatException)
        {
            return null;
        }

        return ImageHeader.TryReadSizePoints(data, out var width, out var height)
            ? new(data, ContentTypeOf(data), width, height)
            : null;
    }

    static string ContentTypeOf(byte[] data) =>
        data[0] switch
        {
            0x89 => "image/png",
            0xFF => "image/jpeg",
            (byte) 'G' => "image/gif",
            _ => "image/bmp"
        };
}
