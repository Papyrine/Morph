namespace Morph;

/// <summary>Reads an embedded file out of its part.</summary>
static class EmbeddedBytes
{
    /// <summary>
    /// The file, or null where it is longer than there is room for or cannot be read: a part of a damaged
    /// package can be there and not unpack.
    /// </summary>
    public static byte[]? Read(OpenXmlPart part, EmbeddedBudget budget)
    {
        try
        {
            using var content = part.GetStream(FileMode.Open, FileAccess.Read);
            return Read(content, budget.Left);
        }
        catch (Exception exception) when (exception is IOException or InvalidDataException)
        {
            return null;
        }
    }

    /// <summary>All a stream holds, or null where that is more than <paramref name="limit"/> bytes.</summary>
    public static byte[]? Read(Stream content, long limit)
    {
        var bytes = new MemoryStream();
        var buffer = ArrayPool<byte>.Shared.Rent(32 << 10);
        try
        {
            for (var read = content.Read(buffer); read > 0; read = content.Read(buffer))
            {
                if (bytes.Length + read > limit)
                {
                    return null;
                }

                bytes.Write(buffer, 0, read);
            }
        }
        finally
        {
            ArrayPool<byte>.Shared.Return(buffer);
        }

        return bytes.ToArray();
    }
}
