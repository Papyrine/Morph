namespace Morph;

partial class RtfImport
{
    // Far past the 200 or so of Word's own files
    const int maxResources = 10_000;

    // Each font is a group with its number, its character set and its name up to a semicolon. A few writers leave the
    // braces out.
    void ReadFonts()
    {
        var depth = 1;
        var font = new RtfFont("");
        var number = 0;
        var name = new ArrayBufferWriter<byte>();
        while (depth > 0 &&
               reader.Read())
        {
            switch (reader.Token)
            {
                case RtfToken.Open:
                    depth++;
                    break;
                case RtfToken.Close:
                    depth--;
                    break;
                case RtfToken.Text:
                    var text = reader.Bytes;
                    for (var end = text.IndexOf((byte) ';'); end >= 0; end = text.IndexOf((byte) ';'))
                    {
                        name.Write(text[..end]);
                        text = text[(end + 1)..];
                        AddFont();
                    }

                    name.Write(text);
                    break;
                case RtfToken.Byte:
                    name.Write(reader.Bytes);
                    break;
                case RtfToken.Word:
                    switch (reader.Word)
                    {
                        case "*":
                            // What it is like, and what to take in its place
                            reader.SkipGroup();
                            depth--;
                            break;
                        case "f":
                            number = Number;
                            break;
                        case "fcharset":
                            font = font with {Charset = Number};
                            break;
                        case "cpg":
                            font = font with {CodePage = Number};
                            break;
                        default:
                            font = font with {Theme = ThemeFontOf(reader.Word) ?? font.Theme};
                            break;
                    }

                    break;
            }
        }

        void AddFont()
        {
            var known = EncodingOf(font).GetString(name.WrittenSpan).Trim();
            name.ResetWrittenCount();
            if (known.Length > 0 &&
                look.Fonts.Count < maxResources)
            {
                look.Fonts[number] = font with {Name = FaceOf(known, font.Charset)};
            }

            font = new("");
        }
    }

    // Word names a font once more for each character set it has beside the first, with the set after its name
    static string FaceOf(string name, int? charset)
    {
        var set = charset switch
        {
            161 => " Greek",
            162 => " Tur",
            163 => " (Vietnamese)",
            177 => " (Hebrew)",
            178 => " (Arabic)",
            186 => " Baltic",
            204 => " Cyr",
            222 => " (Thai)",
            238 => " CE",
            _ => null
        };
        return set != null && name.Length > set.Length && name.EndsWith(set, StringComparison.Ordinal)
            ? name[..^set.Length]
            : name;
    }

    static string? ThemeFontOf(string word) =>
        word switch
        {
            "flomajor" => "majorAscii",
            "fhimajor" => "majorHAnsi",
            "fdbmajor" => "majorEastAsia",
            "fbimajor" => "majorBidi",
            "flominor" => "minorAscii",
            "fhiminor" => "minorHAnsi",
            "fdbminor" => "minorEastAsia",
            "fbiminor" => "minorBidi",
            _ => null
        };

    // Each colour ends in a semicolon, and one with nothing before it is the automatic one
    void ReadColors()
    {
        int? red = null;
        int? green = null;
        int? blue = null;
        var color = new RtfColor(null);
        while (reader.Read() &&
               reader.Token != RtfToken.Close)
        {
            switch (reader.Token)
            {
                case RtfToken.Open:
                    reader.SkipGroup();
                    break;
                case RtfToken.Text:
                    for (var ends = reader.Bytes.Count((byte) ';'); ends > 0 && look.Colors.Count < maxResources; ends--)
                    {
                        look.Colors.Add(
                            color with
                            {
                                Hex = (red ?? green ?? blue) == null
                                    ? null
                                    : $"{Math.Clamp(red ?? 0, 0, 255):X2}{Math.Clamp(green ?? 0, 0, 255):X2}{Math.Clamp(blue ?? 0, 0, 255):X2}"
                            });
                        (red, green, blue, color) = (null, null, null, new(null));
                    }

                    break;
                case RtfToken.Word:
                    switch (reader.Word)
                    {
                        case "red":
                            red = Number;
                            break;
                        case "green":
                            green = Number;
                            break;
                        case "blue":
                            blue = Number;
                            break;
                        case "ctint":
                            color = color with {Tint = Number};
                            break;
                        case "cshade":
                            color = color with {Shade = Number};
                            break;
                        default:
                            color = color with {Theme = ThemeColorOf(reader.Word) ?? color.Theme};
                            break;
                    }

                    break;
            }
        }
    }

    static string? ThemeColorOf(string word) =>
        word switch
        {
            "cmaindarkone" => "dark1",
            "cmainlightone" => "light1",
            "cmaindarktwo" => "dark2",
            "cmainlighttwo" => "light2",
            "caccentone" => "accent1",
            "caccenttwo" => "accent2",
            "caccentthree" => "accent3",
            "caccentfour" => "accent4",
            "caccentfive" => "accent5",
            "caccentsix" => "accent6",
            "chyperlink" => "hyperlink",
            "cfollowedhyperlink" => "followedHyperlink",
            "cbackgroundone" => "background1",
            "cbackgroundtwo" => "background2",
            "ctextone" => "text1",
            "ctexttwo" => "text2",
            _ => null
        };
}
