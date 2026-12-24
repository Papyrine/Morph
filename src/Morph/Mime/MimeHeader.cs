namespace Morph;

/// <summary>
/// The value of a MIME header with its parameters, as <c>Content-Type</c> has them:
/// <c>text/html; charset="utf-8"</c>.
/// </summary>
sealed record MimeHeader(string Value, IReadOnlyDictionary<string, string> Parameters)
{
    /// <summary>Whether this names one of these types, whose parameters say nothing of it.</summary>
    public bool Is(params ReadOnlySpan<string> types)
    {
        foreach (var type in types)
        {
            if (Value.Equals(type, StringComparison.OrdinalIgnoreCase))
            {
                return true;
            }
        }

        return false;
    }

    public static MimeHeader Parse(string text)
    {
        var end = text.IndexOf(';');
        var value = end < 0 ? text : text[..end];
        var parameters = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        var position = end < 0 ? text.Length : end;
        while (position < text.Length)
        {
            // Past the semicolon
            position++;
            var stop = text.AsSpan(position).IndexOfAny('=', ';');
            if (stop < 0)
            {
                break;
            }

            var name = text.Substring(position, stop).Trim();
            position += stop;
            if (text[position] == ';')
            {
                continue;
            }

            position++;
            var content = ReadValue(text, ref position);
            if (name.Length > 0)
            {
                parameters.TryAdd(name, content);
            }
        }

        return new(value.Trim(), parameters);
    }

    // A parameter's value, in quotes or as it stands up to the next semicolon, which is where this leaves off
    static string ReadValue(string text, ref int position)
    {
        while (position < text.Length &&
               char.IsWhiteSpace(text[position]))
        {
            position++;
        }

        if (position == text.Length ||
            text[position] != '"')
        {
            var start = position;
            var stop = text.AsSpan(position).IndexOf(';');
            position = stop < 0 ? text.Length : position + stop;
            return text[start..position].Trim();
        }

        var value = new StringBuilder();
        for (position++; position < text.Length && text[position] != '"'; position++)
        {
            if (text[position] == '\\' &&
                position + 1 < text.Length)
            {
                position++;
            }

            value.Append(text[position]);
        }

        var next = position < text.Length ? text.AsSpan(position).IndexOf(';') : -1;
        position = next < 0 ? text.Length : position + next;
        return value.ToString();
    }
}
