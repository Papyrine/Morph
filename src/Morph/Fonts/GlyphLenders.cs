/// <summary>
/// The fonts Word draws a character in when the run's own font has no glyph for it, by Unicode block and
/// in the order it tries them. <see cref="GlyphBorrower"/> takes the first that is there and has the
/// character.
///
/// <para>Read off Word 16 on Windows 11 (2026-12-22 and 23): documents of 10,247 characters, each labelled
/// with its code, in Calibri, Arial and Times New Roman, and of 3,469 in Rockwell, Gill Sans MT, Algerian,
/// Baskerville Old Face, Verdana and Georgia, printed and the font of every glyph read from the PDF. The
/// compatibility mode (12 or 15) and the run's language (<c>w:lang</c>) changed nothing, and bold text took
/// the bold face of the same family. Where Word's pick is one font in the middle of a block of another's,
/// it is because the first font lacks that character, so a list per block says it all.</para>
///
/// <para>What does change it is the kind of face the run is in (<see cref="FontKind"/>). Greek, Cyrillic and
/// the rarer Latin letters come from Cambria beside a serif face and from Calibri beside a sans one, and
/// what neither has from Times New Roman and Arial; a fixed-pitch face borrows from Courier New. Script and
/// decorative faces (Mistral, Papyrus, Algerian, Comic Sans MS) go with the serif ones, by a probe of
/// fifteen more fonts.</para>
///
/// <para>The fonts Windows does not have come last: what macOS and the Linux distributions ship for the
/// same characters. A character none of its list has is looked for in every font there is
/// (<see cref="FontFileCache.FamiliesWith"/>).</para>
/// </summary>
static class GlyphLenders
{
    const string msGothic = "MS Gothic";
    const string msMincho = "MS Mincho";

    /// <summary>
    /// The font Word borrows mathematical symbols from. Its own line box is five times its em, and a line
    /// that borrows from it is set as if it had borrowed from <see cref="MathsLine"/>.
    /// </summary>
    public const string Maths = "Cambria Math";

    /// <summary>The face whose line box a character borrowed from <see cref="Maths"/> takes.</summary>
    public const string MathsLine = "Cambria";

    static readonly string[] symbolFonts = ["Segoe UI Symbol", "Apple Symbols", "Noto Sans Symbols 2", "Noto Sans Symbols2", "Noto Sans Symbols", "DejaVu Sans"];

    static readonly string[] mathsFonts = [Maths, .. symbolFonts, "STIX Two Math", "Noto Sans Math"];

    // The East Asian fonts of the other systems, a serif first as Word's own first is.
    static readonly string[] elsewhere = ["Hiragino Mincho ProN", "Songti SC", "Apple SD Gothic Neo", "Noto Serif CJK JP", "Noto Serif CJK SC", "Noto Sans CJK JP", "Noto Sans CJK SC"];

    static readonly LenderList letters = new("Calibri", "Arial", "Segoe UI", "DejaVu Sans");

    // Phonetic letters, accented Greek, marks and ligatures.
    static readonly LenderList rareLetters = new("Arial", "Calibri", "Segoe UI", "DejaVu Sans");

    static readonly LenderList punctuation = new(["Arial", .. symbolFonts]);

    static readonly LenderList symbols = new(symbolFonts);

    static readonly LenderList maths = new(mathsFonts);

    static readonly LenderList plainMaths = new(["Arial", .. mathsFonts]);

    // The symbols the East Asian fonts have.
    static readonly LenderList east = new(
        [msGothic, "Microsoft JhengHei", "Yu Gothic", .. symbolFonts],
        [msMincho, "Yu Gothic", "Microsoft YaHei", .. symbolFonts]);

    static readonly LenderList numberForms = new(
        [msGothic, "Microsoft JhengHei", "Yu Gothic", .. mathsFonts],
        [msMincho, "Yu Gothic", "Microsoft YaHei", .. mathsFonts]);

    static readonly LenderList enclosed = new(
        [Maths, msGothic, .. symbolFonts],
        [Maths, msMincho, "Yu Gothic", .. symbolFonts]);

    static readonly LenderList boxes = new(["Arial", msGothic, .. symbolFonts]);

    static readonly LenderList music = new(["Sans Serif Collection", .. symbolFonts]);

    static readonly LenderList historic = new("Segoe UI Historic", "Sans Serif Collection");

    static readonly LenderList rare = new("Sans Serif Collection", "Segoe UI Historic", "Segoe UI Symbol");

    static readonly LenderList indic = new("Nirmala UI", "Sans Serif Collection");

    static readonly LenderList southEastAsian = new("Leelawadee UI", "Sans Serif Collection");

    static readonly LenderList caucasian = new("Sylfaen", "Segoe UI");

    static readonly LenderList african = new("Ebrima");

    static readonly LenderList american = new("Gadugi");

    static readonly LenderList segoe = new("Segoe UI");

    // Kana, ideographs and their punctuation.
    static readonly LenderList ideographs = new(
        [msMincho, msGothic, "Microsoft JhengHei", "Microsoft YaHei", "Yu Gothic", "Malgun Gothic", "SimSun", .. elsewhere],
        [msMincho, "SimSun", msGothic, "Microsoft JhengHei", "Microsoft YaHei", "Yu Gothic", "Malgun Gothic", .. elsewhere]);

    static readonly LenderList punctuationEastAsian = new([msMincho, msGothic, "Microsoft JhengHei", "Malgun Gothic", "Microsoft YaHei", "Yu Gothic", .. elsewhere]);

    static readonly LenderList extensionA = new(
        [msMincho, msGothic, "Malgun Gothic", "Microsoft JhengHei", "Microsoft YaHei", "Yu Gothic", "SimSun", .. elsewhere],
        [msMincho, "SimSun", msGothic, "Malgun Gothic", "Microsoft JhengHei", "Microsoft YaHei", "Yu Gothic", .. elsewhere]);

    static readonly LenderList extensions = new(["MingLiU-ExtB", "SimSun-ExtB", "SimSun-ExtG", .. elsewhere]);

    // Radicals, strokes and the compatibility forms.
    static readonly LenderList radicals = new(["Yu Gothic", msMincho, msGothic, "Microsoft JhengHei", "Microsoft YaHei", .. elsewhere]);

    static readonly LenderList enclosedEastAsian = new([msMincho, msGothic, "Segoe UI Symbol", "Yu Gothic", .. elsewhere]);

    static readonly LenderList vertical = new(
        ["Microsoft YaHei", "Microsoft JhengHei", "Yu Gothic", .. elsewhere],
        ["SimSun", "Microsoft YaHei", "Microsoft JhengHei", "Yu Gothic", .. elsewhere]);

    static readonly LenderList hangul = new(
        ["Malgun Gothic", msMincho, msGothic, "Yu Gothic", "Batang", .. elsewhere],
        ["Batang", "Malgun Gothic", msMincho, msGothic, "Yu Gothic", .. elsewhere]);

    // The conjoining letters, which Word takes from Malgun Gothic beside a serif too.
    static readonly LenderList jamo = new(["Malgun Gothic", msMincho, msGothic, "Yu Gothic", "Batang", .. elsewhere]);

    // By first character. A block that is not here is set in one of the rare list's fonts.
    static readonly (int First, int Last, LenderList Lenders)[] blocks =
    [
        (0x0020, 0x024F, letters),
        (0x0250, 0x036F, rareLetters),
        (0x0370, 0x052F, letters),
        (0x0530, 0x058F, caucasian),
        (0x0590, 0x077F, rareLetters),
        (0x0780, 0x07BF, new("MV Boli")),
        (0x07C0, 0x07FF, african),
        (0x08A0, 0x08FF, rareLetters),
        (0x0900, 0x0DFF, indic),
        (0x0E00, 0x0EFF, southEastAsian),
        (0x0F00, 0x0FFF, new("Microsoft Himalaya")),
        (0x1000, 0x109F, new("Myanmar Text")),
        (0x10A0, 0x10FF, caucasian),
        (0x1100, 0x11FF, jamo),
        (0x1200, 0x139F, african),
        (0x13A0, 0x167F, american),
        (0x1680, 0x16FF, historic),
        (0x1780, 0x17FF, southEastAsian),
        (0x1800, 0x18AF, new("Mongolian Baiti")),
        (0x18B0, 0x18FF, american),
        (0x1950, 0x197F, new("Microsoft Tai Le")),
        (0x1980, 0x19DF, new("Microsoft New Tai Lue")),
        (0x19E0, 0x1A1F, southEastAsian),
        (0x1C50, 0x1C7F, indic),
        (0x1CD0, 0x1CFF, indic),
        (0x1D00, 0x1DFF, rareLetters),
        (0x1E00, 0x1EFF, letters),
        (0x1F00, 0x1FFF, rareLetters),
        (0x2000, 0x200F, symbols),
        (0x2010, 0x2011, maths),
        (0x2012, 0x2023, punctuation),
        (0x2024, 0x2027, east),
        (0x2028, 0x2034, punctuation),
        (0x2035, 0x2037, east),
        (0x2038, 0x2038, symbols),
        (0x2039, 0x203A, punctuation),
        (0x203B, 0x203B, east),
        (0x203C, 0x203E, punctuation),
        (0x203F, 0x2043, symbols),
        (0x2044, 0x2044, punctuation),
        (0x2045, 0x2046, plainMaths),
        (0x2047, 0x2049, new(["Malgun Gothic", .. symbolFonts])),
        (0x204A, 0x2056, punctuation),
        (0x2057, 0x2057, plainMaths),
        (0x2058, 0x206F, punctuation),
        (0x2070, 0x209F, maths),
        (0x20A0, 0x20CF, plainMaths),
        (0x20D0, 0x20E1, maths),
        (0x20E2, 0x20FF, symbols),
        (0x2100, 0x215F, maths),
        (0x2160, 0x218F, numberForms),
        (0x2190, 0x2195, plainMaths),
        (0x2196, 0x21A7, maths),
        (0x21A8, 0x21A8, plainMaths),
        (0x21A9, 0x23FF, maths),
        (0x2400, 0x245F, symbols),
        (0x2460, 0x24B5, enclosed),
        (0x24B6, 0x24CF, symbols),
        (0x24D0, 0x24F4, enclosed),
        (0x24F5, 0x24FF, symbols),
        (0x2500, 0x2500, boxes),
        (0x2501, 0x254B, east),
        (0x254C, 0x254F, symbols),
        (0x2550, 0x256C, boxes),
        (0x256D, 0x257F, symbols),
        (0x2580, 0x25FF, plainMaths),
        (0x2600, 0x2775, symbols),
        (0x2776, 0x277F, maths),
        (0x2780, 0x27BF, symbols),
        (0x27C0, 0x27FF, maths),
        (0x2800, 0x28FF, symbols),
        (0x2900, 0x2BFF, maths),
        (0x2C60, 0x2C7F, rareLetters),
        (0x2C80, 0x2CFF, historic),
        (0x2D00, 0x2D2F, caucasian),
        (0x2D30, 0x2DDF, african),
        (0x2DE0, 0x2DFF, segoe),
        (0x2E00, 0x2E7F, symbols),
        (0x2E80, 0x2FEF, radicals),
        (0x2FF0, 0x2FFF, vertical),
        (0x3000, 0x312F, punctuationEastAsian),
        (0x3130, 0x318F, hangul),
        (0x3190, 0x319F, radicals),
        (0x31A0, 0x31BF, ideographs),
        (0x31C0, 0x31EF, radicals),
        (0x31F0, 0x31FF, ideographs),
        (0x3200, 0x321F, hangul),
        (0x3220, 0x325F, enclosedEastAsian),
        (0x3260, 0x327F, hangul),
        (0x3280, 0x33FF, enclosedEastAsian),
        (0x3400, 0x4DBF, extensionA),
        (0x4DC0, 0x4DFF, symbols),
        (0x4E00, 0x9FFF, ideographs),
        (0xA000, 0xA4CF, new("Microsoft Yi Baiti")),
        (0xA4D0, 0xA4FF, segoe),
        (0xA500, 0xA63F, african),
        (0xA640, 0xA69F, segoe),
        (0xA6A0, 0xA6FF, african),
        (0xA700, 0xA7FF, rareLetters),
        (0xA840, 0xA87F, new("Microsoft PhagsPa")),
        (0xA8E0, 0xA8FF, indic),
        (0xA960, 0xA97F, hangul),
        (0xA980, 0xA9DF, new("Javanese Text")),
        (0xAA60, 0xAA7F, new("Myanmar Text")),
        (0xAB30, 0xAB6F, rareLetters),
        (0xABC0, 0xABFF, indic),
        (0xAC00, 0xD7FF, hangul),
        (0xF900, 0xF9FF, radicals),
        (0xFA00, 0xFAFF, ideographs),
        (0xFB00, 0xFB12, rareLetters),
        (0xFB13, 0xFB17, new("Sylfaen", "Arial", "Segoe UI")),
        (0xFB1D, 0xFB4F, rareLetters),
        (0xFB50, 0xFDFF, new("Courier New", "Arial")),
        (0xFE10, 0xFE1F, vertical),
        (0xFE20, 0xFE2F, rareLetters),
        (0xFE30, 0xFE4F, radicals),
        (0xFE50, 0xFE6F, ideographs),
        (0xFE70, 0xFEFE, rareLetters),
        (0xFF00, 0xFF9F, ideographs),
        (0xFFA0, 0xFFDF, hangul),
        (0xFFE0, 0xFFEF, ideographs),
        (0x10400, 0x1044F, symbols),
        (0x104B0, 0x104FF, american),
        (0x12000, 0x1254F, historic),
        (0x13000, 0x1342F, historic),
        (0x16800, 0x16A3F, historic),
        (0x1B000, 0x1B16F, ideographs),
        (0x1D000, 0x1D2DF, music),
        (0x1D2E0, 0x1D37F, symbols),
        (0x1D400, 0x1D7FF, maths),
        (0x1F000, 0x1FBFF, symbols),
        (0x20000, 0x3FFFF, extensions)
    ];

    /// <summary>The families that draw emoji as pictures, and the one that draws them in outline.</summary>
    public static IReadOnlyList<string> Emoji { get; } = ["Segoe UI Emoji", "Apple Color Emoji", "Noto Color Emoji", "Segoe UI Symbol"];

    /// <summary>The families Word looks for a character in, in its order.</summary>
    /// <param name="codepoint">The character.</param>
    /// <param name="kind">The kind of the font that lacks it.</param>
    public static IReadOnlyList<string> For(int codepoint, FontKind kind) =>
        Block(codepoint).For(kind);

    /// <summary>
    /// The families Word looks for an East Asian character in where the font named for such text lacks it.
    /// They are a sans face's unless that font is a serif one; MS Mincho, a serif, comes first even so, and
    /// gives way to MS Gothic beside an East Asian face without serifs, and where the named font is a Latin
    /// serif and the run's own is not (Calibri in a document whose defaults name Times New Roman). Word 16,
    /// 2026-12-22, by 28 documents that name the two fonts in every way there is.
    /// </summary>
    /// <param name="codepoint">The character.</param>
    /// <param name="named">
    /// The kind of the font the run names for East Asian text, and whether it is an East Asian one.
    /// </param>
    /// <param name="own">The kind of the run's own font.</param>
    public static IReadOnlyList<string> ForEastAsian(int codepoint, (FontKind Kind, bool EastAsian) named, FontKind own)
    {
        var isSerif = named.Kind == FontKind.Serif;
        if (isSerif &&
            (named.EastAsian || own == FontKind.Serif))
        {
            return For(codepoint, FontKind.Serif);
        }

        var lenders = For(codepoint, FontKind.Sans);
        if (lenders[0] == msMincho &&
            (isSerif || named.EastAsian))
        {
            return [msGothic, .. lenders];
        }

        return lenders;
    }

    /// <summary>
    /// The font Word sets text in where an East Asian font it is to be in is missing, for the one missing
    /// from most of the world's machines: Yu Mincho, the body font of a Japanese theme, comes only with
    /// Windows' Japanese fonts, and Word sets it in Yu Gothic, which every Windows has (2026-12-22). Null for
    /// any other, whose characters are looked for as any (<see cref="For"/>).
    /// </summary>
    public static string? StandIn(string eastAsianFamily)
    {
        if (eastAsianFamily.StartsWith("游明朝", StringComparison.Ordinal) ||
            eastAsianFamily.StartsWith("Yu Mincho", StringComparison.OrdinalIgnoreCase))
        {
            return "Yu Gothic";
        }

        return null;
    }

    static LenderList Block(int codepoint)
    {
        var low = 0;
        var high = blocks.Length - 1;
        while (low <= high)
        {
            var middle = (low + high) / 2;
            var (first, last, lenders) = blocks[middle];
            if (codepoint < first)
            {
                high = middle - 1;
            }
            else if (codepoint > last)
            {
                low = middle + 1;
            }
            else
            {
                return lenders;
            }
        }

        return rare;
    }

    /// <summary>
    /// Whether Word sets the character in the run's East Asian font (<c>w:rFonts/@w:eastAsia</c>) whatever
    /// its other fonts have: the ideographs, kana, hangul and bopomofo with their punctuation, and the
    /// full-width forms. The characters Word reads as either, which take that font under
    /// <c>w:hint="eastAsia"</c>, are not among them.
    /// </summary>
    public static bool IsEastAsian(int codepoint) =>
        codepoint is >= 0x1100 and <= 0x11FF or
            >= 0x2E80 and <= 0x4DBF or
            >= 0x4E00 and <= 0x9FFF or
            >= 0xA960 and <= 0xA97F or
            >= 0xAC00 and <= 0xD7FF or
            >= 0xF900 and <= 0xFAFF or
            >= 0xFE10 and <= 0xFE1F or
            >= 0xFE30 and <= 0xFE6F or
            >= 0xFF00 and <= 0xFFEF or
            >= 0x1B000 and <= 0x1B16F or
            >= 0x20000 and <= 0x3FFFF;
}
