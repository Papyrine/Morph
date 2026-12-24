namespace Morph;

/// <summary>
/// Reads a MIME message (RFC 2045, 2046) held in memory into its parts: as much of it as a web page saved in one
/// file (MHTML, RFC 2557) needs. Every byte is gone over once for each multipart it is in, and those are bounded.
/// </summary>
static class MimeReader
{
    // How deep parts hold parts. A page with its pictures beside a plain text of it, in a message with files
    // attached, is three.
    const int maxDepth = 16;

    const int maxParts = 10_000;

    /// <summary>The parts that hold no others, in the order the file has them.</summary>
    public static List<MimePart> Read(byte[] message)
    {
        var parts = new List<MimePart>();
        Read(message.AsMemory().TrimStart("\r\n"u8), parts, 0);
        return parts;
    }

    static void Read(ReadOnlyMemory<byte> text, List<MimePart> parts, int depth)
    {
        var (headers, body) = ReadHeaders(text);
        var part = new MimePart(headers, body);
        if (!part.Type.Value.StartsWith("multipart/", StringComparison.OrdinalIgnoreCase))
        {
            parts.Add(part);
            return;
        }

        if (depth == maxDepth ||
            part.Type.Parameters.GetValueOrDefault("boundary") is not {Length: > 0} boundary)
        {
            return;
        }

        foreach (var inner in Divide(body, Encoding.Latin1.GetBytes("--" + boundary)))
        {
            if (parts.Count >= maxParts)
            {
                return;
            }

            Read(inner, parts, depth + 1);
        }
    }

    // The stretches between the lines that begin with the delimiter, from the first of them to the one it ends with
    // two dashes on, or the end of a message cut short. The line end before a delimiter belongs to it.
    static IEnumerable<ReadOnlyMemory<byte>> Divide(ReadOnlyMemory<byte> body, byte[] delimiter)
    {
        var start = -1;
        var position = 0;
        while (position < body.Length)
        {
            var line = LineAt(body.Span, position);
            if (Closes(body.Span.Slice(position, line), delimiter) is { } closes)
            {
                if (start >= 0)
                {
                    yield return body[start..Math.Max(start, BeforeLineEnd(body.Span, position))];
                }

                if (closes)
                {
                    yield break;
                }

                start = position + line;
            }

            position += line;
        }

        if (start >= 0)
        {
            yield return body[start..];
        }
    }

    // Null for a line that is no delimiter, and whether it is the last one for one that is
    static bool? Closes(ReadOnlySpan<byte> line, ReadOnlySpan<byte> delimiter)
    {
        if (!line.StartsWith(delimiter))
        {
            return null;
        }

        var rest = line[delimiter.Length..].TrimEnd(" \t\r\n"u8);
        if (rest.IsEmpty)
        {
            return false;
        }

        return rest.SequenceEqual("--"u8) ? true : null;
    }

    static int BeforeLineEnd(ReadOnlySpan<byte> text, int position)
    {
        if (position > 0 &&
            text[position - 1] == '\n')
        {
            position--;
        }

        if (position > 0 &&
            text[position - 1] == '\r')
        {
            position--;
        }

        return position;
    }

    // How long the line that starts here is, its end included
    static int LineAt(ReadOnlySpan<byte> text, int position)
    {
        var end = text[position..].IndexOf((byte) '\n');
        return end < 0 ? text.Length - position : end + 1;
    }

    // The headers, a line that begins with white space going on with the one before it, up to the empty line that ends
    // them. Of two of a name the first stands.
    static (Dictionary<string, string> Headers, ReadOnlyMemory<byte> Body) ReadHeaders(ReadOnlyMemory<byte> text)
    {
        var headers = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        var header = new StringBuilder();
        var position = 0;
        while (position < text.Length)
        {
            var length = LineAt(text.Span, position);
            var line = text.Span.Slice(position, length).TrimEnd("\r\n"u8);
            position += length;
            if (line.IsEmpty)
            {
                break;
            }

            if (line[0] is not ((byte) ' ' or (byte) '\t'))
            {
                Add();
            }

            header.Append(Encoding.Latin1.GetString(line));
        }

        Add();
        return (headers, text[position..]);

        void Add()
        {
            var full = header.ToString();
            header.Clear();
            var colon = full.IndexOf(':');
            if (colon > 0)
            {
                headers.TryAdd(full[..colon].Trim(), full[(colon + 1)..].Trim());
            }
        }
    }
}
