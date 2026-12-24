namespace Morph;

/// <summary>Reads RTF token by token, without going down into its groups.</summary>
sealed class RtfReader(byte[] bytes)
{
    // Word's own longest is 32
    const int longestWord = 32;

    static readonly SearchValues<byte> textEnds = SearchValues.Create("{}\\\r\n\0"u8);

    readonly Dictionary<string, string> words = [];
    int start;
    int length;

    public RtfToken Token { get; private set; }

    /// <summary>The control word without its backslash, or the control symbol's one character.</summary>
    public string Word { get; private set; } = "";

    /// <summary>The number a control word ends in, null where it has none.</summary>
    public int? Parameter { get; private set; }

    // What a byte written in hexadecimal comes to
    readonly byte[] single = new byte[1];

    /// <summary>
    /// The bytes of a <see cref="RtfToken.Text"/> or a <see cref="RtfToken.Binary"/>, and the one of a
    /// <see cref="RtfToken.Byte"/>.
    /// </summary>
    public ReadOnlySpan<byte> Bytes => Token == RtfToken.Byte ? single : bytes.AsSpan(start, length);

    int position;
    int last;

    /// <summary>Whether the file is RTF at all.</summary>
    public static bool IsRtf(ReadOnlySpan<byte> file) =>
        file.TrimStart(" \t\r\n"u8).StartsWith(@"{\rtf"u8);

    /// <summary>Goes back to before the last token, which is read again.</summary>
    public void Unread() =>
        position = last;

    /// <summary>Reads the next token; false at the end of the file.</summary>
    public bool Read()
    {
        last = position;

        // A line's end is where the writer broke a long line, and says nothing
        while (position < bytes.Length &&
               bytes[position] is (byte) '\r' or (byte) '\n' or 0)
        {
            position++;
        }

        if (position >= bytes.Length)
        {
            Token = RtfToken.End;
            return false;
        }

        switch (bytes[position])
        {
            case (byte) '{':
                position++;
                Token = RtfToken.Open;
                break;
            case (byte) '}':
                position++;
                Token = RtfToken.Close;
                break;
            case (byte) '\\':
                position++;
                ReadControl();
                break;
            default:
                start = position;
                var stop = bytes.AsSpan(start).IndexOfAny(textEnds);
                length = stop < 0 ? bytes.Length - start : stop;
                position += length;
                Token = RtfToken.Text;
                break;
        }

        return true;
    }

    /// <summary>Reads past the end of the group the last token stands in.</summary>
    public void SkipGroup()
    {
        var depth = 1;
        while (depth > 0 &&
               Read())
        {
            depth += Token switch
            {
                RtfToken.Open => 1,
                RtfToken.Close => -1,
                _ => 0
            };
        }
    }

    void ReadControl()
    {
        Token = RtfToken.Word;
        Parameter = null;
        if (position >= bytes.Length)
        {
            Word = "";
            return;
        }

        var from = position;
        while (position < bytes.Length &&
               position - from < longestWord &&
               char.IsAsciiLetter((char) bytes[position]))
        {
            position++;
        }

        if (position == from)
        {
            ReadSymbol();
            return;
        }

        Word = Named(bytes.AsSpan(from, position - from));
        Parameter = ReadNumber();
        if (position < bytes.Length &&
            bytes[position] == ' ')
        {
            position++;
        }

        if (Word == "bin")
        {
            start = position;
            length = Math.Clamp(Parameter ?? 0, 0, bytes.Length - position);
            position += length;
            Token = RtfToken.Binary;
        }
    }

    void ReadSymbol()
    {
        var symbol = bytes[position++];
        if (symbol != '\'')
        {
            // A backslash before the end of a line is a paragraph mark, one before a tab a tab
            Word = symbol switch
            {
                (byte) '\r' or (byte) '\n' => "par",
                (byte) '\t' => "tab",
                _ => ((char) symbol).ToString()
            };
            return;
        }

        var value = 0;
        for (var i = 0; i < 2 && position < bytes.Length && char.IsAsciiHexDigit((char) bytes[position]); i++)
        {
            value = value * 16 + Convert.ToInt32(((char) bytes[position++]).ToString(), 16);
        }

        single[0] = (byte) value;
        Token = RtfToken.Byte;
    }

    int? ReadNumber()
    {
        var from = position;
        var negative = position < bytes.Length && bytes[position] == '-';
        if (negative)
        {
            position++;
        }

        long value = 0;
        var digits = position;
        while (position < bytes.Length &&
               char.IsAsciiDigit((char) bytes[position]))
        {
            value = Math.Min(value * 10 + bytes[position++] - '0', int.MaxValue);
        }

        if (position == digits)
        {
            position = from;
            return null;
        }

        return (int) (negative ? -value : value);
    }

    // The same few hundred words make up a file, so each is made a string once
    string Named(ReadOnlySpan<byte> name)
    {
        Span<char> letters = stackalloc char[longestWord];
        letters = letters[..Encoding.ASCII.GetChars(name, letters)];
        var known = words.GetAlternateLookup<ReadOnlySpan<char>>();
        if (!known.TryGetValue(letters, out var word))
        {
            word = letters.ToString();
            words.Add(word, word);
        }

        return word;
    }
}
