/// <summary>
/// Where an HTML or Markdown export goes when it is not returned as a string: a stream or a file, in
/// UTF-8 with no byte order mark. The exporters hand their text on as they write it
/// (<see cref="Spill"/>), so the text of a long document is never held whole, and it has no ceiling
/// but the one the caller sets (<see cref="HtmlExportOptions.MaxOutputCharacters"/>,
/// <see cref="MarkdownExportOptions.MaxOutputCharacters"/>). As a string it would stop at .NET's
/// largest string, about a billion characters.
/// </summary>
static class TextOutput
{
    // How much text an exporter holds before it hands it on.
    internal const int SpillAt = 1 << 16;

    // The writer's buffer, in characters: a spill reaches the stream in a few writes rather than
    // one for every kilobyte.
    const int bufferSize = 1 << 14;

    static UTF8Encoding utf8 = new(encoderShouldEmitUTF8Identifier: false);

    // Writes the export to a stream, from its position, and leaves the stream open. What was
    // written before a failure or a cancel stays written.
    internal static void ToStream(Stream output, Action<TextWriter> write)
    {
        ArgumentNullException.ThrowIfNull(output);
        using var writer = new StreamWriter(output, utf8, bufferSize, leaveOpen: true);
        write(writer);
    }

    // Writes the export to a file, which is deleted again when the export fails or is cancelled,
    // rather than left holding part of the document.
    internal static void ToFile(string path, Action<TextWriter> write)
    {
        ArgumentException.ThrowIfNullOrEmpty(path);
        var writer = new StreamWriter(path, append: false, utf8, bufferSize);
        try
        {
            using (writer)
            {
                write(writer);
            }
        }
        catch
        {
            File.Delete(path);
            throw;
        }
    }

    // Hands the first count characters an exporter has built on to output, and takes them out of
    // the builder.
    internal static void Spill(StringBuilder builder, int count, TextWriter output)
    {
        var left = count;
        foreach (var chunk in builder.GetChunks())
        {
            if (left == 0)
            {
                break;
            }

            var take = Math.Min(left, chunk.Length);
            output.Write(chunk.Span[..take]);
            left -= take;
        }

        if (count == builder.Length)
        {
            builder.Clear();
            return;
        }

        var rest = builder.ToString(count, builder.Length - count);
        builder.Clear().Append(rest);
    }
}
