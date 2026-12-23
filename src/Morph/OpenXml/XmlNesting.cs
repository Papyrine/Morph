namespace Morph;

/// <summary>
/// Refuses a part whose elements nest deeper than any real document's, before anything recurses into it.
/// The SDK loads a part's tree by recursion, and the parser, the layout and the painters follow it down, so
/// a file of a few kilobytes with 1,000 tables in one another used up a thread's stack, which nothing can
/// catch: the process ended.
/// </summary>
static class XmlNesting
{
    /// <summary>
    /// The deepest an element may stand. The deepest of the test corpus stands 24 deep, and a table in a
    /// table's cell stands three deeper than it. Markup nested to the limit (tables, content controls,
    /// groups, links, equations and more) is read, laid out and edited in 400 KB of stack (.NET 11, x64),
    /// of the megabyte or so a browser gives WebAssembly.
    /// </summary>
    public const int Limit = 256;

    /// <summary>
    /// Reads a part through, and throws when its elements nest too deep. The bytes are only searched for
    /// where elements start and end: over the corpus this takes 1% of the time a conversion parses in,
    /// whose body is checked as it is read (<see cref="PartLoader"/>), and 4% of the time it takes to open a
    /// file for editing; an <see cref="XmlReader"/> took more than twice that.
    /// </summary>
    public static void Check(OpenXmlPart part)
    {
        using var stream = part.GetStream(FileMode.Open, FileAccess.Read);
        var scanner = new Scanner();
        var buffer = ArrayPool<byte>.Shared.Rent(32 << 10);
        try
        {
            var read = stream.ReadAtLeast(buffer, 4, false);

            // UTF-16 or UTF-32, where the bytes of markup are also parts of other characters
            if (buffer.AsSpan(0, Math.Min(read, 4)).Contains((byte) 0))
            {
                CheckReading(part);
                return;
            }

            while (read > 0)
            {
                if (scanner.IsTooDeep(buffer.AsSpan(0, read)))
                {
                    throw TooDeep(part.Uri.ToString());
                }

                read = stream.Read(buffer);
            }
        }
        finally
        {
            ArrayPool<byte>.Shared.Return(buffer);
        }
    }

    /// <summary>Throws when XML in UTF-8 nests its elements too deep.</summary>
    public static void Check(ReadOnlySpan<byte> xml, string part)
    {
        if (new Scanner().IsTooDeep(xml))
        {
            throw TooDeep(part);
        }
    }

    static InvalidDataException TooDeep(string part) =>
        new($"{part} nests its elements more than {Limit} deep.");

    static void CheckReading(OpenXmlPart part)
    {
        using var stream = part.GetStream(FileMode.Open, FileAccess.Read);
        using var reader = XmlReader.Create(
            stream,
            new()
            {
                DtdProcessing = DtdProcessing.Prohibit
            });
        while (reader.Read())
        {
            if (reader.Depth >= Limit)
            {
                throw TooDeep(part.Uri.ToString());
            }
        }
    }

    enum Place
    {
        Text,

        // After "<"
        Tag,
        StartTag,
        Quoted,

        // An end tag or a document type, to its ">"
        Other,

        // After "<!"
        Declaration,

        // After "<!-", and "<![" to its second "["
        CommentStart,
        CharacterDataStart,

        Comment,
        CharacterData,
        Instruction
    }

    // Follows a part's bytes from one buffer to the next
    struct Scanner
    {
        Place place;
        int depth;
        byte quote;

        // The three bytes before, where what ends a place is longer than one
        int last;

        public bool IsTooDeep(ReadOnlySpan<byte> bytes)
        {
            while (!bytes.IsEmpty)
            {
                switch (place)
                {
                    case Place.Text:
                        var start = bytes.IndexOf((byte) '<');
                        if (start < 0)
                        {
                            return false;
                        }

                        bytes = bytes[(start + 1)..];
                        place = Place.Tag;
                        continue;

                    case Place.Quoted:
                        var end = bytes.IndexOf(quote);
                        if (end < 0)
                        {
                            return false;
                        }

                        bytes = bytes[(end + 1)..];
                        last = 0;
                        place = Place.StartTag;
                        continue;

                    case Place.StartTag:
                        var stop = bytes.IndexOfAny((byte) '>', (byte) '"', (byte) '\'');
                        if (stop != 0)
                        {
                            last = bytes[stop < 0 ? ^1 : stop - 1];
                        }

                        if (stop < 0)
                        {
                            return false;
                        }

                        if (bytes[stop] != '>')
                        {
                            quote = bytes[stop];
                            place = Place.Quoted;
                        }
                        else
                        {
                            place = Place.Text;
                            if ((last & 0xFF) == '/')
                            {
                                depth--;
                            }
                        }

                        bytes = bytes[(stop + 1)..];
                        continue;
                }

                var value = bytes[0];
                bytes = bytes[1..];
                last = ((last << 8) | value) & 0xFFFFFF;
                switch (place)
                {
                    case Place.Tag when value == '/':
                        depth--;
                        place = Place.Other;
                        break;
                    case Place.Tag when value == '!':
                        place = Place.Declaration;
                        break;
                    case Place.Tag when value == '?':
                        last = 0;
                        place = Place.Instruction;
                        break;
                    case Place.Tag:
                        place = Place.StartTag;
                        if (++depth > Limit)
                        {
                            return true;
                        }

                        break;
                    case Place.Declaration:
                        place = value switch
                        {
                            (byte) '-' => Place.CommentStart,
                            (byte) '[' => Place.CharacterDataStart,
                            _ => Place.Other
                        };
                        break;
                    case Place.CommentStart:
                        last = 0;
                        place = Place.Comment;
                        break;
                    case Place.CharacterDataStart when value == '[':
                        last = 0;
                        place = Place.CharacterData;
                        break;
                    case Place.Other when value == '>':
                    case Place.Comment when last == (('-' << 16) | ('-' << 8) | '>'):
                    case Place.CharacterData when last == ((']' << 16) | (']' << 8) | '>'):
                    case Place.Instruction when (last & 0xFFFF) == (('?' << 8) | '>'):
                        place = Place.Text;
                        break;
                }
            }

            return false;
        }
    }
}
