/// <summary>
/// Asks an export's image handler once per distinct picture: a picture repeated (a logo in every
/// table row, one image part cited many times) is the same byte array each time, and at the same
/// size and type it gets the source the handler gave it the first time, so a handler writing files
/// or uploading writes each picture once. A picture shown at another size is asked about again,
/// since a handler may size what it makes.
/// </summary>
sealed class HandledImages(Func<EmbeddedImage, string> handler)
{
    Dictionary<byte[], Dictionary<(string? ContentType, double Width, double Height), string>> sources = new(ReferenceEqualityComparer.Instance);
    int index;

    public string Source(byte[] data, string? contentType, double widthPoints, double heightPoints)
    {
        if (!sources.TryGetValue(data, out var sizes))
        {
            sources[data] = sizes = [];
        }

        var key = (contentType, widthPoints, heightPoints);
        if (!sizes.TryGetValue(key, out var source))
        {
            sizes[key] = source = handler(new(data, contentType, widthPoints, heightPoints, index++));
        }

        return source;
    }
}
