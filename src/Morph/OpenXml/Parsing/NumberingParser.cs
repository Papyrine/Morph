/// <summary>
/// Reads the numbering part into <see cref="NumberingLevelDefinition"/>s and formats list
/// numbers (decimal, roman, letter, …). The per-paragraph counters stay in
/// <see cref="DocumentParser"/>, since they are state of one parse.
/// </summary>
static class NumberingParser
{
    public static Dictionary<int, Dictionary<int, NumberingLevelDefinition>> ExtractNumberingDefinitions(MainDocumentPart mainPart, Dictionary<int, int> numIdToAbstract, HashSet<(int numId, int ilvl)> startOverrides)
    {
        var result = new Dictionary<int, Dictionary<int, NumberingLevelDefinition>>();
        var numberingPart = mainPart.NumberingDefinitionsPart;
        if (numberingPart?.Numbering == null)
        {
            return result;
        }

        var numbering = numberingPart.Numbering;

        // First, collect abstract numbering definitions (abstractNumId -> levels)
        var abstractNums = new Dictionary<int, Dictionary<int, NumberingLevelDefinition>>();
        foreach (var abstractNum in numbering.Elements<AbstractNum>())
        {
            var abstractNumId = abstractNum.AbstractNumberId?.Value ?? 0;
            var levels = new Dictionary<int, NumberingLevelDefinition>();

            foreach (var level in abstractNum.Elements<Level>())
            {
                levels[level.LevelIndex?.Value ?? 0] = ReadLevel(level);
            }

            abstractNums[abstractNumId] = levels;
        }

        var numInstanceAbstracts = new Dictionary<int, int>();
        foreach (var numInstance in numbering.Elements<NumberingInstance>())
        {
            if (numInstance.NumberID?.Value is { } id)
            {
                numInstanceAbstracts[id] = numInstance.AbstractNumId?.Val?.Value ?? 0;
            }
        }

        var numStyleLinks = NumStyleLinkTargets(mainPart, numbering, numInstanceAbstracts);

        // Now map numId to abstractNumId, applying any level overrides
        foreach (var numInstance in numbering.Elements<NumberingInstance>())
        {
            var numId = numInstance.NumberID?.Value ?? 0;
            var abstractNumIdRef = numInstance.AbstractNumId?.Val?.Value ?? 0;

            // A definition that only carries w:numStyleLink takes its levels from the abstractNum
            // the numbering style points at, but keeps a counter of its own: probed over COM,
            // two link-only definitions on one style each count from A, and so does the style's
            // own list, while two w:num on one link-only definition count on together.
            var levelsAbstractId = abstractNumIdRef;
            if (numStyleLinks.TryGetValue(abstractNumIdRef, out var linkedAbstractId))
            {
                levelsAbstractId = linkedAbstractId;
            }

            if (!abstractNums.TryGetValue(levelsAbstractId, out var abstractLevels))
            {
                continue;
            }

            numIdToAbstract[numId] = abstractNumIdRef;

            // Check for level overrides (w:lvlOverride)
            var overrides = numInstance.Elements<LevelOverride>().ToList();
            if (overrides.Count == 0)
            {
                result[numId] = abstractLevels;
                continue;
            }

            // Clone levels and apply overrides
            var levels = new Dictionary<int, NumberingLevelDefinition>(abstractLevels);
            foreach (var lvlOverride in overrides)
            {
                var overrideIlvl = lvlOverride.LevelIndex?.Value ?? 0;
                var startOverride = lvlOverride.StartOverrideNumberingValue?.Val?.Value;
                levels.TryGetValue(overrideIlvl, out var level);

                // A w:lvl in the override takes the level's place in this list, but not in how it is
                // counted: the count goes on where the abstract list stands, first starts where the
                // abstract level starts, and restarts when that level says. (Word over COM, 2026-12-24,
                // ListLevelOverrideTests: a "(%1)" starting at 7 after "1." and "2." is "(3)".)
                if (lvlOverride.GetFirstChild<Level>() is { } replacement)
                {
                    var own = ReadLevel(replacement);
                    level = own with
                    {
                        FirstNumber = level?.FirstNumber ?? own.FirstNumber,
                        LevelRestart = level == null ? own.LevelRestart : level.LevelRestart
                    };

                    // Beside a level that says where it starts, w:startOverride only says to restart
                    if (startOverride != null &&
                        replacement.StartNumberingValue?.Val?.Value is { } ownStart)
                    {
                        startOverride = ownStart;
                    }
                }

                if (level == null)
                {
                    continue;
                }

                if (startOverride != null)
                {
                    startOverrides.Add((numId, overrideIlvl));
                    level = level with
                    {
                        StartNumber = startOverride.Value
                    };
                }

                levels[overrideIlvl] = level;
            }

            result[numId] = levels;
        }

        return result;
    }

    static NumberingLevelDefinition ReadLevel(Level level)
    {
        var numFmt = level.NumberingFormat?.Val?.Value;

        string? fontFamily = null;
        double? fontSizePoints = null;
        string? markerColorHex = null;
        var runProps = level.NumberingSymbolRunProperties;
        if (runProps != null)
        {
            // The level's own label size (w:lvl/w:rPr/w:sz, half-points).
            fontSizePoints = OoxmlUnits.FontSizeHalfPointsToPoints(runProps.GetFirstChild<FontSize>()?.Val?.Value);

            var fonts = runProps.GetFirstChild<RunFonts>();
            if (fonts?.Ascii?.HasValue == true)
            {
                fontFamily = fonts.Ascii.Value;
            }
            else if (fonts?.HighAnsi?.HasValue == true)
            {
                fontFamily = fonts.HighAnsi.Value;
            }

            // The level's own marker colour (w:lvl/w:rPr/w:color). Direct hex only:
            // "auto" keeps the paragraph fallback.
            var levelColor = runProps.GetFirstChild<Color>()?.Val?.Value;
            if (levelColor != null &&
                !levelColor.Equals("auto", StringComparison.OrdinalIgnoreCase))
            {
                markerColorHex = levelColor;
            }
        }

        double leftIndent = 0;
        double hangingIndent = 0;
        var pPr = level.GetFirstChild<PreviousParagraphProperties>();
        var indentation = pPr?.GetFirstChild<Indentation>() ?? level.GetFirstChild<Indentation>();
        if (indentation != null)
        {
            leftIndent = indentation.LeftPoints() ?? leftIndent;

            hangingIndent = indentation.Hanging.TwipsToPoints() ?? hangingIndent;
        }

        // A level that does not say starts at nought (ECMA-376 17.9.25, and so does Word)
        var startNumber = level.StartNumberingValue?.Val?.Value ?? 0;

        return new()
        {
            LevelText = level.LevelText?.Val?.Value ?? "",
            FontFamily = fontFamily,
            FontSizePoints = fontSizePoints,
            ColorHex = markerColorHex,
            LeftIndentPoints = leftIndent,
            HangingIndentPoints = hangingIndent,
            IsBullet = numFmt == NumberFormatValues.Bullet,
            StartNumber = startNumber,
            FirstNumber = startNumber,
            NumberFormat = numFmt ?? NumberFormatValues.Decimal,
            IsLegal = level.IsLegalNumberingStyle.IsOn(),
            LevelRestart = level.LevelRestart?.Val?.Value,
            Suffix = MarkerSuffix(level),
            // "end" is a Strict file's name for it, which the SDK's enumeration does not have
            RightAligned = level.LevelJustification?.Val?.InnerText is "right" or "end"
        };
    }

    /// <summary>
    /// The format a label writes a level's number in. Under <c>w:isLgl</c> that is decimal whatever the
    /// level's own is, save for a "01" and for a level that shows no number, which Word leaves so.
    /// </summary>
    public static NumberFormatValues LabelFormat(NumberFormatValues format, bool legal)
    {
        if (!legal ||
            format == NumberFormatValues.DecimalZero ||
            format == NumberFormatValues.Bullet ||
            format == NumberFormatValues.None)
        {
            return format;
        }

        return NumberFormatValues.Decimal;
    }

    /// <summary>
    /// Whether a level's text names a level under it, which has no number for it to show. Word writes no
    /// label at all then.
    /// </summary>
    public static bool NamesLevelBelow(string levelText, int ilvl)
    {
        for (var index = 0; index + 1 < levelText.Length; index++)
        {
            if (levelText[index] == '%' &&
                char.IsAsciiDigit(levelText[index + 1]) &&
                levelText[index + 1] - '0' > ilvl + 1)
            {
                return true;
            }
        }

        return false;
    }

    /// <summary>
    /// Resolves each abstractNum that has no levels of its own but a w:numStyleLink: the named
    /// numbering style (w:style w:type="numbering") carries a w:numPr/w:numId, whose abstractNum
    /// holds the real w:lvl definitions (usually marked with w:styleLink). Word and LibreOffice
    /// number such lists from those levels; without this the list draws no markers at all.
    /// </summary>
    static Dictionary<int, int> NumStyleLinkTargets(MainDocumentPart mainPart, Numbering numbering, Dictionary<int, int> numInstanceAbstracts)
    {
        var targets = new Dictionary<int, int>();
        var styles = mainPart.StyleDefinitionsPart?.Styles;
        if (styles == null)
        {
            return targets;
        }

        // The last definition of a repeated id wins, as it does for the levels read above.
        var abstracts = new Dictionary<int, AbstractNum>();
        foreach (var definition in numbering.Elements<AbstractNum>())
        {
            abstracts[definition.AbstractNumberId?.Value ?? 0] = definition;
        }

        // Word matches w:numStyleLink to the style id ordinally: probed over COM, a link that
        // differs from the id only in case leaves the list unnumbered.
        var numberingStyles = new Dictionary<string, Style>(StringComparer.Ordinal);
        foreach (var style in styles.Elements<Style>())
        {
            if (style.Type?.Value == StyleValues.Numbering &&
                style.StyleId?.Value is { } styleId)
            {
                numberingStyles.TryAdd(styleId, style);
            }
        }

        // The abstractNum with levels that names a style as its own (w:styleLink).
        var styleLinked = new Dictionary<string, int>(StringComparer.Ordinal);
        foreach (var (abstractId, definition) in abstracts)
        {
            if (definition.GetFirstChild<StyleLink>()?.Val?.Value is { } link &&
                definition.Elements<Level>().Any())
            {
                styleLinked.TryAdd(link, abstractId);
            }
        }

        int? StyleAbstract(string styleId)
        {
            if (!numberingStyles.ContainsKey(styleId))
            {
                return null;
            }

            // A numbering style can take its w:numPr from the style it is based on (probed over
            // COM), so walk w:basedOn, bounded against cycles.
            var current = styleId;
            for (var hop = 0; hop < 8; hop++)
            {
                if (!numberingStyles.TryGetValue(current, out var style))
                {
                    break;
                }

                if (style.StyleParagraphProperties?.NumberingProperties?.NumberingId?.Val?.Value is { } numId)
                {
                    if (numInstanceAbstracts.TryGetValue(numId, out var abstractId))
                    {
                        return abstractId;
                    }

                    break;
                }

                if (style.BasedOn?.Val?.Value is not { } basedOn)
                {
                    break;
                }

                current = basedOn;
            }

            // With no w:numPr to follow, Word takes the abstractNum whose w:styleLink names the
            // style (probed over COM).
            if (styleLinked.TryGetValue(styleId, out var linked))
            {
                return linked;
            }

            return null;
        }

        foreach (var (abstractId, definition) in abstracts)
        {
            if (definition.Elements<Level>().Any())
            {
                continue;
            }

            // Follow the chain (a style may point at another link-only definition), bounded
            // against cycles.
            var current = definition;
            int? resolved = null;
            for (var hop = 0; hop < 8; hop++)
            {
                var link = current.GetFirstChild<NumberingStyleLink>()?.Val?.Value;
                if (link == null ||
                    StyleAbstract(link) is not { } next ||
                    !abstracts.TryGetValue(next, out var nextDefinition))
                {
                    break;
                }

                if (nextDefinition.Elements<Level>().Any())
                {
                    resolved = next;
                    break;
                }

                current = nextDefinition;
            }

            if (resolved is { } target && target != abstractId)
            {
                targets[abstractId] = target;
            }
        }

        return targets;
    }

    // The five counter styles CSS list-style-type can name directly; everything else (ordinal,
    // cardinal text, hex, decimal-enclosed variants) has no faithful CSS equivalent and falls
    // through to Decimal, which is also the browser default.
    public static ListNumberFormat MapNumberFormat(NumberFormatValues format)
    {
        if (format == NumberFormatValues.UpperRoman)
        {
            return ListNumberFormat.UpperRoman;
        }

        if (format == NumberFormatValues.LowerRoman)
        {
            return ListNumberFormat.LowerRoman;
        }

        if (format == NumberFormatValues.UpperLetter)
        {
            return ListNumberFormat.UpperLetter;
        }

        if (format == NumberFormatValues.LowerLetter)
        {
            return ListNumberFormat.LowerLetter;
        }

        return ListNumberFormat.Decimal;
    }

    public static string FormatNumber(int number, NumberFormatValues format)
    {
        // A label that names a bullet's level finds no number there
        if (format == NumberFormatValues.None ||
            format == NumberFormatValues.Bullet)
        {
            return "";
        }

        if (format == NumberFormatValues.UpperRoman)
        {
            return ToRoman(number);
        }

        if (format == NumberFormatValues.LowerRoman)
        {
            return ToRoman(number).ToLowerInvariant();
        }

        if (format == NumberFormatValues.UpperLetter)
        {
            return ToLetter(number);
        }

        if (format == NumberFormatValues.LowerLetter)
        {
            return ToLetter(number).ToLowerInvariant();
        }

        if (number <= 0)
        {
            return number.ToString(CultureInfo.InvariantCulture);
        }

        if (format == NumberFormatValues.DecimalZero)
        {
            if (number < 10)
            {
                return $"0{number}";
            }

            return number.ToString(CultureInfo.InvariantCulture);
        }

        if (format == NumberFormatValues.Ordinal)
        {
            return $"{number}{OrdinalSuffix(number)}";
        }

        if (format == NumberFormatValues.CardinalText)
        {
            return Capitalized(NumberWords.Cardinal(number));
        }

        if (format == NumberFormatValues.OrdinalText)
        {
            return Capitalized(NumberWords.Ordinal(number));
        }

        if (format == NumberFormatValues.DecimalEnclosedCircle && number <= 20)
        {
            return ((char) (0x2460 + number - 1)).ToString();
        }

        if (format == NumberFormatValues.DecimalFullWidth || format == NumberFormatValues.DecimalFullWidth2)
        {
            return string.Concat(number.ToString(CultureInfo.InvariantCulture).Select(_ => (char) (_ - '0' + 0xFF10)));
        }

        if (format == NumberFormatValues.Hebrew1)
        {
            return HebrewNumeral(number);
        }

        if (format == NumberFormatValues.Hebrew2)
        {
            return Repeated(hebrewLetters, number);
        }

        if (format == NumberFormatValues.ArabicAlpha)
        {
            return Repeated(arabicAlphabet, number);
        }

        if (format == NumberFormatValues.ArabicAbjad)
        {
            return Repeated(arabicAbjad, number);
        }

        if (format == NumberFormatValues.Aiueo)
        {
            return Repeated(aiueoHalfWidth, number);
        }

        if (format == NumberFormatValues.AiueoFullWidth)
        {
            return Repeated(aiueoFullWidth, number);
        }

        if (format == NumberFormatValues.Iroha)
        {
            return Repeated(irohaHalfWidth, number);
        }

        if (format == NumberFormatValues.IrohaFullWidth)
        {
            return Repeated(irohaFullWidth, number);
        }

        if (format == NumberFormatValues.Chicago)
        {
            return Repeated(chicagoMarks, number);
        }

        return number.ToString(CultureInfo.InvariantCulture);
    }

    // The letter sequences Word counts with. Past the last letter Word starts again with each
    // letter doubled, then tripled, as it does for a, b … z, aa, bb.
    static readonly string[] hebrewLetters = ["א", "ב", "ג", "ד", "ה", "ו", "ז", "ח", "ט", "י", "כ", "ל", "מ", "נ", "ס", "ע", "פ", "צ", "ק", "ר", "ש", "ת"];
    static readonly string[] arabicAlphabet = ["أ", "ب", "ت", "ث", "ج", "ح", "خ", "د", "ذ", "ر", "ز", "س", "ش", "ص", "ض", "ط", "ظ", "ع", "غ", "ف", "ق", "ك", "ل", "م", "ن", "ه", "و", "ي"];
    static readonly string[] arabicAbjad = ["أ", "ب", "ج", "د", "ه", "و", "ز", "ح", "ط", "ي", "ك", "ل", "م", "ن", "س", "ع", "ف", "ص", "ق", "ر", "ش", "ت", "ث", "خ", "ذ", "ض", "ظ", "غ"];
    static readonly string[] aiueoFullWidth = "アイウエオカキクケコサシスセソタチツテトナニヌネノハヒフヘホマミムメモヤユヨラリルレロワヲン".Select(_ => _.ToString()).ToArray();
    static readonly string[] aiueoHalfWidth = "ｱｲｳｴｵｶｷｸｹｺｻｼｽｾｿﾀﾁﾂﾃﾄﾅﾆﾇﾈﾉﾊﾋﾌﾍﾎﾏﾐﾑﾒﾓﾔﾕﾖﾗﾘﾙﾚﾛﾜｦﾝ".Select(_ => _.ToString()).ToArray();
    static readonly string[] irohaFullWidth = "イロハニホヘトチリヌルヲワカヨタレソツネナラムウヰノオクヤマケフコエテアサキユメミシヱヒモセス".Select(_ => _.ToString()).ToArray();
    static readonly string[] irohaHalfWidth = "ｲﾛﾊﾆﾎﾍﾄﾁﾘﾇﾙｦﾜｶﾖﾀﾚｿﾂﾈﾅﾗﾑｳヰﾉｵｸﾔﾏｹﾌｺｴﾃｱｻｷﾕﾒﾐｼヱﾋﾓｾｽ".Select(_ => _.ToString()).ToArray();
    static readonly string[] chicagoMarks = ["*", "†", "‡", "§"];

    static string Repeated(string[] letters, int number)
    {
        var letter = letters[(number - 1) % letters.Length];
        return string.Concat(Enumerable.Repeat(letter, (number - 1) / letters.Length + 1));
    }

    static string OrdinalSuffix(int number)
    {
        if (number % 100 is 11 or 12 or 13)
        {
            return "th";
        }

        return (number % 10) switch
        {
            1 => "st",
            2 => "nd",
            3 => "rd",
            _ => "th"
        };
    }

    static string Capitalized(string text)
    {
        if (text.Length == 0)
        {
            return text;
        }

        return char.ToUpperInvariant(text[0]) + text[1..];
    }

    // Hebrew numerals: hundreds, tens and units added up, with 15 and 16 written ט״ו and ט״ז
    // rather than spelling a name of God; past 400 the hundreds stack (ת, then the rest).
    static string HebrewNumeral(int number)
    {
        var result = new StringBuilder();
        var rest = number % 1000;
        while (rest >= 400)
        {
            result.Append('ת');
            rest -= 400;
        }

        CharSpan hundreds = ['\0', 'ק', 'ר', 'ש'];
        result.Append(rest >= 100 ? hundreds[rest / 100].ToString() : "");
        rest %= 100;
        if (rest is 15 or 16)
        {
            result.Append('ט').Append(rest == 15 ? 'ו' : 'ז');
            return result.ToString();
        }

        CharSpan tens = ['\0', 'י', 'כ', 'ל', 'מ', 'נ', 'ס', 'ע', 'פ', 'צ'];
        CharSpan units = ['\0', 'א', 'ב', 'ג', 'ד', 'ה', 'ו', 'ז', 'ח', 'ט'];
        if (rest >= 10)
        {
            result.Append(tens[rest / 10]);
        }

        if (rest % 10 > 0)
        {
            result.Append(units[rest % 10]);
        }

        return result.ToString();
    }

    static string ToLetter(int number)
    {
        if (number <= 0)
        {
            return number.ToString();
        }

        // 1=A, 2=B, ..., 26=Z, 27=AA, 28=AB, ...
        var result = new StringBuilder();
        while (number > 0)
        {
            number--;
            result.Insert(0, (char) ('A' + number % 26));
            number /= 26;
        }

        return result.ToString();
    }

    static string ToRoman(int number)
    {
        if (number is <= 0 or > 3999)
        {
            return number.ToString();
        }

        ReadOnlySpan<(int value, string numeral)> romanNumerals =
        [
            (1000, "M"),
            (900, "CM"),
            (500, "D"),
            (400, "CD"),
            (100, "C"),
            (90, "XC"),
            (50, "L"),
            (40, "XL"),
            (10, "X"),
            (9, "IX"),
            (5, "V"),
            (4, "IV"),
            (1, "I")
        ];

        var result = new StringBuilder();
        foreach (var (value, numeral) in romanNumerals)
        {
            while (number >= value)
            {
                result.Append(numeral);
                number -= value;
            }
        }

        return result.ToString();
    }

    // w:lvl/w:suff — what follows a list marker; absent is a tab (ECMA-376 §17.9.29).
    static ListMarkerSuffix MarkerSuffix(Level level)
    {
        var suffix = level.LevelSuffix?.Val?.Value;
        if (suffix == LevelSuffixValues.Space)
        {
            return ListMarkerSuffix.Space;
        }

        if (suffix == LevelSuffixValues.Nothing)
        {
            return ListMarkerSuffix.Nothing;
        }

        return ListMarkerSuffix.Tab;
    }

    /// <summary>
    /// Maps a single Private Use Area bullet character to a Unicode glyph that
    /// <c>Bullets.ttf</c> (and most system fonts) can actually render.
    /// </summary>
    /// <remarks>
    /// Word stores bullet glyphs as PUA codepoints in the level's declared font - the
    /// renderer must therefore use that font, but in our pipeline bullets are drawn from
    /// the bundled <c>Morph Bullets</c> subset which only carries Unicode codepoints. The
    /// same PUA codepoint maps to a different glyph per font, so the lookup branches on
    /// <paramref name="fontFamily"/> first. Multi-character or non-PUA level texts are
    /// returned unchanged - those are e.g. the literal lowercase "o" Word emits at the
    /// second bullet level (font = Courier New).
    /// </remarks>
    public static string MapBulletPuaToUnicode(string levelText, string? fontFamily)
    {
        if (string.IsNullOrEmpty(levelText) ||
            levelText.Length != 1)
        {
            return levelText;
        }

        var c = levelText[0];
        if (c is < '' or > '')
        {
            return levelText;
        }

        // Wingdings and its siblings - codepoints reflect the standard Wingdings encoding
        // shifted into the F000 PUA block (so 0xA7 -> U+F0A7, etc.).
        if (fontFamily != null &&
            fontFamily.StartsWith("Wingdings", StringComparison.OrdinalIgnoreCase))
        {
            return c switch
            {
                // Wingdings 0x76 - small filled square
                '' => "▪",
                // Wingdings 0xA7 - black small square (Word's default bullet at ilvl 2)
                '' => "▪",
                // Wingdings 0xA8 - white square, which is how a Word template draws an empty
                // checkbox. U+2610 rather than U+25A2 white square: Bullets.ttf carries the
                // ballot box and not the square, so the closer codepoint rendered as nothing.
                '' => "☐",
                // Wingdings 0xFE - ballot box with check, the checked half of that pair (the font
                // draws a tick in the box, not a cross: that is 0xFD, and 0x78)
                '' => "☑",
                // Wingdings 0xFC - check mark
                '' => "✓",
                // Wingdings 0xFB - ballot X
                '' => "✗",
                // Wingdings 0xD8 - black right-pointing pointer
                '' => "►",
                // Default Wingdings bullet to a small square
                _ => "▪"
            };
        }

        // Symbol font (and unknown/unspecified fonts - Symbol is by far the most common
        // bullet font in Word templates, so it's the safest default).
        return c switch
        {
            // Symbol 0xB7 - bullet operator
            '' => "•",
            // Symbol 0x6C - filled circle
            '' => "●",
            // Symbol 0xA8 - hollow circle
            '' => "○",
            // Symbol 0xD8 - diamond
            '' => "◆",
            _ => "•"
        };
    }
}
