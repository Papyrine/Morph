namespace Morph;

/// <summary>
/// What an embedded file's bytes read as, in the encoding it says it is in.
///
/// A file that does not say, Word reads in the code page of the Windows it runs on, after a guess that takes
/// "cafés résumés" for Japanese and "Müller" for Chinese (Word 16, 2026-12-24): there is no one print of such a file
/// to match. It is read here as UTF-8 where it is that, and as windows-1252 otherwise.
/// </summary>
static partial class EmbeddedCharset
{
    static readonly UTF8Encoding strict = new(false, throwOnInvalidBytes: true);

    // How much of a page is looked through for its encoding: Word and the browsers write it at the top.
    const int head = 8192;

    /// <summary>
    /// A web page's text: as its byte order mark has it, then its <c>&lt;meta&gt;</c> or XML declaration, then
    /// <paramref name="declared"/>, what the headers around it say. Word goes by the first two, and passes over the
    /// headers.
    /// </summary>
    public static string ReadPage(ReadOnlySpan<byte> bytes, string? declared = null)
    {
        if (Marked(bytes) is { } marked)
        {
            return marked;
        }

        var start = Encoding.Latin1.GetString(bytes[..Math.Min(bytes.Length, head)]);
        return Read(bytes, OwnName(start) ?? declared);
    }

    /// <summary>A text's own words, in the encoding <paramref name="declared"/> if it has no byte order mark.</summary>
    public static string ReadText(ReadOnlySpan<byte> bytes, string? declared = null) =>
        Marked(bytes) ?? Read(bytes, declared);

    static string Read(ReadOnlySpan<byte> bytes, string? declared)
    {
        if (declared != null &&
            Named(declared) is { } encoding)
        {
            return encoding.GetString(bytes);
        }

        try
        {
            return strict.GetString(bytes);
        }
        catch (DecoderFallbackException)
        {
            return CodePage(1252)!.GetString(bytes);
        }
    }

    static string? Marked(ReadOnlySpan<byte> bytes) =>
        bytes switch
        {
            [0xEF, 0xBB, 0xBF, ..] => Encoding.UTF8.GetString(bytes[3..]),
            [0xFF, 0xFE, 0, 0, ..] => Encoding.UTF32.GetString(bytes[4..]),
            [0xFF, 0xFE, ..] => Encoding.Unicode.GetString(bytes[2..]),
            [0xFE, 0xFF, ..] => Encoding.BigEndianUnicode.GetString(bytes[2..]),
            _ => null
        };

    static string? OwnName(string start)
    {
        var name = MetaCharset.Match(start) is {Success: true} meta ? meta : XmlEncoding.Match(start);
        if (!name.Success)
        {
            return null;
        }

        // Markup that can be read a byte at a time is not in the UTF-16 it may say it is.
        var value = name.Groups[1].Value;
        return value.StartsWith("utf-16", StringComparison.OrdinalIgnoreCase) ? "utf-8" : value;
    }

    /// <summary>The encoding of this name, null for one nothing has. The names of ASCII and Latin-1 are windows-1252's, as in every browser.</summary>
    static Encoding? Named(string name)
    {
        name = name.Trim().ToLowerInvariant();
        if (name is "us-ascii" or "ascii" or "iso-8859-1" or "latin1" or "l1" or "iso8859-1")
        {
            return CodePage(1252);
        }

        try
        {
            return CodePagesEncodingProvider.Instance.GetEncoding(name) ?? Encoding.GetEncoding(name);
        }
        catch (Exception exception) when (exception is ArgumentException or NotSupportedException)
        {
            return null;
        }
    }

    /// <summary>The encoding of a Windows code page, null for one there is none of.</summary>
    public static Encoding? CodePage(int number)
    {
        try
        {
            return CodePagesEncodingProvider.Instance.GetEncoding(number) ?? Encoding.GetEncoding(number);
        }
        catch (Exception exception) when (exception is ArgumentException or NotSupportedException)
        {
            return null;
        }
    }

    [GeneratedRegex("""<meta\s[^>]*?charset\s*=\s*["']?\s*([\w.:-]+)""", RegexOptions.IgnoreCase)]
    private static partial Regex MetaCharset { get; }

    [GeneratedRegex("""^\s*<\?xml\s[^>]*?encoding\s*=\s*["']([\w.:-]+)""", RegexOptions.IgnoreCase)]
    private static partial Regex XmlEncoding { get; }
}
