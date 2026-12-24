namespace Morph;

/// <summary>One part of a MIME message: its headers, by name, and its body as the file has it.</summary>
sealed class MimePart(IReadOnlyDictionary<string, string> headers, ReadOnlyMemory<byte> body)
{
    /// <summary>The body before its transfer encoding is undone.</summary>
    public ReadOnlyMemory<byte> Encoded => body;

    /// <summary>What the part is; a part that does not say is text (RFC 2045).</summary>
    public MimeHeader Type { get; } = MimeHeader.Parse(headers.GetValueOrDefault("Content-Type") ?? "text/plain");

    /// <summary>The name other parts call it by (<c>cid:</c>), without its brackets.</summary>
    public string? Id { get; } = headers.GetValueOrDefault("Content-ID")?.Trim().TrimStart('<').TrimEnd('>');

    /// <summary>The address it was saved from.</summary>
    public string? Location { get; } = headers.GetValueOrDefault("Content-Location")?.Trim();

    /// <summary>The body with its transfer encoding undone.</summary>
    public byte[] Decode()
    {
        var encoding = headers.GetValueOrDefault("Content-Transfer-Encoding")?.Trim() ?? "";
        if (encoding.Equals("base64", StringComparison.OrdinalIgnoreCase))
        {
            return Base64(body.Span);
        }

        if (encoding.Equals("quoted-printable", StringComparison.OrdinalIgnoreCase))
        {
            return QuotedPrintable(body.Span);
        }

        return body.ToArray();
    }

    // What is no letter of base64, the line ends above all, is passed over, and a group cut short gives the bytes
    // it has.
    static byte[] Base64(ReadOnlySpan<byte> text)
    {
        var bytes = new byte[text.Length / 4 * 3 + 3];
        var length = 0;
        var bits = 0;
        var held = 0;
        foreach (var letter in text)
        {
            var value = letter switch
            {
                >= (byte) 'A' and <= (byte) 'Z' => letter - 'A',
                >= (byte) 'a' and <= (byte) 'z' => letter - 'a' + 26,
                >= (byte) '0' and <= (byte) '9' => letter - '0' + 52,
                (byte) '+' => 62,
                (byte) '/' => 63,
                _ => -1
            };
            if (letter == '=')
            {
                break;
            }

            if (value < 0)
            {
                continue;
            }

            bits = ((bits << 6) | value) & 0xFFFFFF;
            held += 6;
            if (held >= 8)
            {
                held -= 8;
                bytes[length++] = (byte) (bits >> held);
            }
        }

        return bytes[..length];
    }

    static byte[] QuotedPrintable(ReadOnlySpan<byte> text)
    {
        var bytes = new byte[text.Length];
        var length = 0;
        for (var i = 0; i < text.Length; i++)
        {
            if (text[i] != '=')
            {
                bytes[length++] = text[i];
                continue;
            }

            if (i + 2 < text.Length &&
                char.IsAsciiHexDigit((char) text[i + 1]) &&
                char.IsAsciiHexDigit((char) text[i + 2]))
            {
                bytes[length++] = (byte) (Convert.ToInt32($"{(char) text[i + 1]}{(char) text[i + 2]}", 16));
                i += 2;
                continue;
            }

            // An equals sign that ends its line joins it to the next, the spaces some mailers leave after it with it.
            var end = i + 1;
            while (end < text.Length &&
                   text[end] is (byte) ' ' or (byte) '\t' or (byte) '\r')
            {
                end++;
            }

            if (end == text.Length ||
                text[end] == '\n')
            {
                i = end;
                continue;
            }

            bytes[length++] = text[i];
        }

        return bytes[..length];
    }
}
