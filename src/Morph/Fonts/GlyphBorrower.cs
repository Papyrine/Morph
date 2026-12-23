using System.Runtime.CompilerServices;

/// <summary>
/// Finds each character of a run a font that has it. A font holds a fraction of Unicode, and a character
/// its run's font lacks would be drawn as that font's empty box; Word borrows it from another
/// (<see cref="GlyphLenders"/>), and so does the layout, which measures the borrowed glyph and names its
/// font on the piece of text, so that every painter draws what was measured.
///
/// <para>What Word 16 does (2026-12-22 and 23, characters labelled with their codes and the font of each
/// glyph read from the PDF):</para>
/// <list type="bullet">
/// <item>A character the run's font has is drawn in it, East Asian text apart: that is set in the run's East
/// Asian font (<see cref="RunProperties.EastAsiaFontFamily"/>) whatever the other has.</item>
/// <item>A character that is a picture by default (😀, ⌚) comes from Segoe UI Emoji before the other
/// lenders. U+FE0F after one that is not (☎, ❤) asks for the picture even where the run's font has the
/// character, but only from U+2600 on: ↔ and ©, which are emoji too, stay in the run's font.</item>
/// <item>U+FE0E asks for the character as text, and Segoe UI Symbol draws it.</item>
/// <item>A selector takes no room, and an emoji put together of several characters (a keycap, a skin tone, a
/// joined profession) is one glyph wide.</item>
/// </list>
///
/// <para>Two things are not as in Word. A character Word finds in none of its lenders it prints as a box,
/// where any other font here that has it is used. And the pieces of a family or a couple, which Segoe UI
/// Emoji puts together by contextual rules, stand side by side.</para>
/// </summary>
sealed class GlyphBorrower(
    Func<string, bool, bool, FontMetrics?> resolveFont,
    Func<string, bool> covers,
    Func<int, IEnumerable<string>> familiesWith)
{
    const int joiner = 0x200D;
    const int textSelector = 0xFE0E;
    const int emojiSelector = 0xFE0F;

    // The font each character went to, as asked: a document asks for the same few over and over.
    readonly ConcurrentDictionary<(string Family, bool Bold, bool Italic, string? EastAsia, string Element), (string? Family, string Text)> choices = new();

    // One record per run and font, so that the pieces of a run in one font stay one stretch of it
    // (CanonicalParagraphMeasurer.BuildLineItems compares them by reference).
    readonly ConditionalWeakTable<RunProperties, ConcurrentDictionary<string, RunProperties>> borrowed = [];

    /// <summary>
    /// <paramref name="text"/> split where its font changes, or null when all of it is drawn as it stands in
    /// the run's own.
    /// </summary>
    /// <param name="text">The text, or a part of it that no character straddles.</param>
    /// <param name="properties">The run's properties.</param>
    /// <param name="own">The metrics of the font they name.</param>
    public IReadOnlyList<FontPiece>? Split(string text, RunProperties properties, FontMetrics own)
    {
        if (properties.Borrower != null ||
            IsOwn(text, properties, own))
        {
            return null;
        }

        var pieces = new List<FontPiece>();
        var gathered = new StringBuilder();
        string? gatheredFamily = null;
        var index = 0;
        while (index < text.Length)
        {
            var length = StringInfo.GetNextTextElementLength(text.AsSpan(index));
            var (family, laid) = choices.GetOrAdd(
                (properties.FontFamily, properties.Bold, properties.Italic, properties.EastAsiaFontFamily, text.Substring(index, length)),
                key => Choose(key.Element, properties, own));
            index += length;
            if (laid.Length == 0)
            {
                continue;
            }

            if (family != gatheredFamily)
            {
                Flush();
                gatheredFamily = family;
            }

            gathered.Append(laid);
        }

        Flush();
        if (pieces is [{Borrowed: null} only] &&
            only.Text == text)
        {
            return null;
        }

        return pieces;

        void Flush()
        {
            if (gathered.Length == 0)
            {
                return;
            }

            if (gatheredFamily == null)
            {
                pieces.Add(new(gathered.ToString(), null, own));
            }
            else
            {
                var metrics = Resolve(gatheredFamily, properties)!;
                pieces.Add(new(gathered.ToString(), Borrow(properties, gatheredFamily, metrics), metrics));
            }

            gathered.Clear();
        }
    }

    RunProperties Borrow(RunProperties properties, string family, FontMetrics metrics) =>
        borrowed
            .GetOrCreateValue(properties)
            .GetOrAdd(
                family,
                _ => properties with
                {
                    FontFamily = _,
                    Bold = IsBold(_, properties),
                    Borrower = properties,
                    // An emoji is as bold as its picture.
                    SyntheticBold = metrics.Compositions == null
                        ? BoldSimulation.For(properties.Bold, metrics)
                        : SyntheticBold.None
                });

    FontMetrics? Resolve(string family, RunProperties properties) =>
        resolveFont(family, IsBold(family, properties), properties.Italic);

    // Cambria Math has no bold face, and Word emboldens the one it has. Asked for a bold one, the resolver
    // gives Cambria's, which lacks nearly all that is borrowed from it.
    static bool IsBold(string family, RunProperties properties) =>
        properties.Bold &&
        family != GlyphLenders.Maths;

    // Whether all of the text is plainly the run's own font's, which nearly all text is: a look at each
    // character, without splitting the text into what the reader sees as one.
    static bool IsOwn(string text, RunProperties properties, FontMetrics own)
    {
        foreach (var ch in text)
        {
            if (ch <= '~' && own.HasAscii)
            {
                continue;
            }

            if (char.IsSurrogate(ch) ||
                IsIgnorable(ch) ||
                (properties.EastAsiaFontFamily != null && GlyphLenders.IsEastAsian(ch)) ||
                (!own.Has(ch) && IsLendable(ch)))
            {
                return false;
            }
        }

        return true;
    }

    // The font one character as the reader sees it is drawn in, null for the run's own, and the text it is
    // laid out as.
    (string? Family, string Text) Choose(string element, RunProperties properties, FontMetrics own)
    {
        var codepoints = element.EnumerateRunes().Select(_ => _.Value).ToArray();
        var needed = Array.FindAll(codepoints, _ => !IsIgnorable(_));
        if (needed.Length == 0 ||
            !IsLendable(needed[0]))
        {
            return (null, Laid(codepoints, own));
        }

        var candidates = Candidates(codepoints, needed, properties, own).ToList();
        if (Find(needed) is { } whole)
        {
            return whole;
        }

        // No font has all of it, such as a letter with a rare mark on it: the font that has the letter.
        if (needed.Length > 1 &&
            Find([needed[0]]) is { } first)
        {
            return first;
        }

        // No font here has it at all. It stays as it is: a browser drawing the page has fonts of its own.
        return (null, element);

        (string? Family, string Text)? Find(int[] sought)
        {
            foreach (var family in candidates.Concat(familiesWith(sought[0])))
            {
                if (family == properties.FontFamily)
                {
                    if (Array.TrueForAll(sought, own.Has))
                    {
                        return (null, Laid(codepoints, own));
                    }

                    continue;
                }

                if (IsHere(family) &&
                    Resolve(family, properties) is {AdvanceWidths.Count: > 0} metrics &&
                    Array.TrueForAll(sought, metrics.GlyphForCodepoint.ContainsKey))
                {
                    return (family, Laid(codepoints, metrics));
                }
            }

            return null;
        }
    }

    // The two that are in Morph.dll are always here; any other has to be found, since a painter given a
    // family that is not would draw another, or none.
    bool IsHere(string family) =>
        family == SymbolFonts.Fallback ||
        family == DefaultFontSettings.DefaultFont ||
        covers(family);

    // The fonts to look for a character in, in order.
    IEnumerable<string> Candidates(int[] codepoints, int[] needed, RunProperties properties, FontMetrics own)
    {
        var first = needed[0];
        if (GlyphLenders.IsEastAsian(first))
        {
            foreach (var family in EastAsianCandidates(first, properties, own))
            {
                yield return family;
            }
        }
        else
        {
            var asText = codepoints.Contains(textSelector);
            var asEmoji = !asText &&
                          (codepoints.Contains(emojiSelector) ||
                           codepoints.Skip(1).Any(EmojiCharacters.IsSkinTone) ||
                           (codepoints.Contains(joiner) && EmojiCharacters.IsEmoji(first)));
            var asPicture = asEmoji && EmojiCharacters.IsEmoji(first);
            if (asPicture)
            {
                foreach (var family in GlyphLenders.Emoji)
                {
                    yield return family;
                }
            }

            yield return properties.FontFamily;

            // From U+2600 on, a selector after a character that is no emoji (☐, ✓) asks for nothing.
            if (!asPicture &&
                !asText &&
                ((asEmoji && first < 0x2600) || EmojiCharacters.IsPicture(first)))
            {
                foreach (var family in GlyphLenders.Emoji)
                {
                    yield return family;
                }
            }

            // Of a letter and the marks on it, it is what the run's font lacks that Word looks for, and the
            // letter goes with it.
            var lacking = Array.Find(needed, _ => !own.Has(_));
            foreach (var family in GlyphLenders.For(lacking == 0 ? first : lacking, own.Kind))
            {
                yield return family;
            }
        }

        yield return SymbolFonts.Fallback;
        yield return DefaultFontSettings.DefaultFont;
    }

    IEnumerable<string> EastAsianCandidates(int first, RunProperties properties, FontMetrics own)
    {
        // A sheet, a slide or a web page names no font for it: the run's own may be one that has it.
        if (properties.EastAsiaFontFamily is not { } eastAsian)
        {
            return [properties.FontFamily, .. GlyphLenders.For(first, own.Kind)];
        }

        var lenders = GlyphLenders.ForEastAsian(first, NamedKind(eastAsian, properties), own.Kind);
        if (eastAsian.Length == 0)
        {
            return [.. lenders, properties.FontFamily];
        }

        if (GlyphLenders.StandIn(eastAsian) is { } standIn)
        {
            return [eastAsian, standIn, .. lenders, properties.FontFamily];
        }

        return [eastAsian, .. lenders, properties.FontFamily];
    }

    // The kind of the font named for East Asian text, and whether it is made for it.
    (FontKind Kind, bool EastAsian) NamedKind(string family, RunProperties properties)
    {
        if (covers(family) &&
            Resolve(family, properties) is { } metrics)
        {
            return (metrics.Kind, metrics.EastAsian);
        }

        // Of the faces that are not here, the serif ones documents name most.
        return family switch
        {
            "Times New Roman" => (FontKind.Serif, false),
            "SimSun" or "宋体" or "MS Mincho" or "ＭＳ 明朝" or "Batang" or "바탕" or "PMingLiU" or "新細明體" => (FontKind.Serif, true),
            _ => (FontKind.Sans, false)
        };
    }

    // What the characters are laid out as in a font. A variation selector has chosen the font and draws
    // nothing. Nor do a joiner and a mark of direction, though many fonts have a visible glyph for each,
    // which a painter that places a glyph per character would draw: a joiner stays only where the font puts
    // the characters it joins into one glyph, and in the scripts that shape around it.
    static string Laid(int[] codepoints, FontMetrics metrics)
    {
        if (!Array.Exists(codepoints, _ => IsIgnorable(_) || EmojiCharacters.IsSkinTone(_)))
        {
            return ToText(codepoints);
        }

        var shown = Array.FindAll(codepoints, _ => !IsVariationSelector(_));
        if (shown.Length > 1 &&
            metrics.Compositions is { } compositions &&
            compositions.Substitute([.. shown.Select(metrics.GlyphId)]).Count == 1)
        {
            return ToText(shown);
        }

        var isShaped = Array.Exists(codepoints, IsShaped);
        return ToText(Array.FindAll(shown, IsLaid));

        bool IsLaid(int codepoint)
        {
            if (IsIgnorable(codepoint))
            {
                return isShaped && metrics.Has(codepoint);
            }

            return !EmojiCharacters.IsSkinTone(codepoint) || metrics.Has(codepoint);
        }
    }

    // A letter of a script whose letters take their form from those beside them: Hebrew and Arabic to
    // Myanmar, Khmer and Mongolian, the later Indic blocks, and Arabic's ready-made forms.
    static bool IsShaped(int codepoint) =>
        codepoint is >= 0x0590 and <= 0x109F or
            >= 0x1780 and <= 0x18AF or
            >= 0xA800 and <= 0xABFF or
            >= 0xFB50 and <= 0xFDFF or
            >= 0xFE70 and <= 0xFEFE &&
        !IsIgnorable(codepoint);

    static string ToText(int[] codepoints) =>
        string.Concat(codepoints.Select(char.ConvertFromUtf32));

    /// <summary>
    /// Whether the character only says how those around it are drawn: a variation selector, a joiner, a mark
    /// of direction. A font need not have it for text that holds it.
    /// </summary>
    internal static bool IsIgnorable(int codepoint) =>
        codepoint is 0x034F or
            >= 0x180B and <= 0x180F or
            >= 0x200B and <= 0x200F or
            >= 0x202A and <= 0x202E or
            >= 0x2060 and <= 0x206F or
            0xFEFF ||
        IsVariationSelector(codepoint);

    static bool IsVariationSelector(int codepoint) =>
        codepoint is >= 0xFE00 and <= 0xFE0F or
            >= 0xE0100 and <= 0xE01EF;

    // Whether another font could have the character. A space and the characters set as an ordinary space or
    // hyphen are the run's own, and what a private character looks like only its own font says.
    static bool IsLendable(int codepoint)
    {
        if (codepoint is ' ' or 0xA0 or 0xAD or 0x2011)
        {
            return false;
        }

        return CharUnicodeInfo.GetUnicodeCategory(codepoint) is not
            (UnicodeCategory.Control or
            UnicodeCategory.PrivateUse or
            UnicodeCategory.Surrogate or
            UnicodeCategory.OtherNotAssigned or
            UnicodeCategory.LineSeparator or
            UnicodeCategory.ParagraphSeparator);
    }
}
