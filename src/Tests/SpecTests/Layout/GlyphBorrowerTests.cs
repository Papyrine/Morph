/// <summary>
/// Which font each character of a run is drawn in (<see cref="GlyphBorrower"/>), over made-up fonts: the
/// ones Word borrows from most (Segoe UI Symbol, Segoe UI Emoji, MS Mincho, Yu Gothic) are not among
/// <c>src/Fonts</c>. Every expectation is what Word 16 did with the same text.
/// </summary>
public class GlyphBorrowerTests
{
    const int joiner = 0x200D;
    const int keycap = 0x20E3;
    const int skinTone = 0x1F3FD;

    static readonly int[] emoji = ['1', keycap, 0x1F44D, skinTone, 0x1F469, joiner, 0x1F680, 0x1F600, 0x260E, 0x26A0, 0x2610, 0x2713, 0x231A];

    static readonly Dictionary<string, FontMetrics> fonts = new()
    {
        ["Calibri"] = Font(FontKind.Sans, "Aé☎Ωג"),
        ["Times New Roman"] = Font(FontKind.Serif, "A☎"),
        ["Malgun Gothic"] = Font(FontKind.Sans, "안", eastAsian: true),
        ["Batang"] = Font(FontKind.Serif, "안", eastAsian: true),
        ["MS Mincho"] = Font(FontKind.Serif, "中文", eastAsian: true),
        ["MS Gothic"] = Font(FontKind.Sans, "中文〇", eastAsian: true),
        ["Yu Gothic"] = Font(FontKind.Sans, "中文", eastAsian: true),
        ["SimSun"] = Font(FontKind.Serif, "们", eastAsian: true),
        ["Microsoft JhengHei"] = Font(FontKind.Sans, "们", eastAsian: true),
        ["Segoe UI Symbol"] = Font(FontKind.Sans, "✓☐☎😀⚠⌚"),
        ["Segoe UI Emoji"] = Emoji(),
        ["Cambria Math"] = Font(FontKind.Serif, "∑", weight: 400),
        ["Cambria"] = Font(FontKind.Serif, "A"),
        ["Rare"] = Font(FontKind.Serif, "ꦏ")
    };

    static FontMetrics Font(FontKind kind, string characters, bool eastAsian = false, int weight = 700) =>
        new()
        {
            UnitsPerEm = 1000,
            Ascender = 800,
            Descender = -200,
            LineGap = 0,
            Weight = weight,
            Kind = kind,
            EastAsian = eastAsian,
            AdvanceWidths = [500],
            GlyphForCodepoint = characters
                .EnumerateRunes()
                .Select((rune, index) => (rune.Value, Glyph: (ushort) (index + 1)))
                .ToDictionary(_ => _.Value, _ => _.Glyph)
        };

    // An emoji font: a keycap 1, a hand in one skin tone and a woman joined to a rocket are a glyph each.
    static FontMetrics Emoji()
    {
        ushort Glyph(int codepoint) =>
            (ushort) (Array.IndexOf(emoji, codepoint) + 1);

        return new()
        {
            UnitsPerEm = 1000,
            Ascender = 800,
            Descender = -200,
            LineGap = 0,
            AdvanceWidths = [1000],
            GlyphForCodepoint = emoji.ToDictionary(_ => _, Glyph),
            Compositions = new(
                new()
                {
                    [Glyph('1')] = [([Glyph(keycap)], 100)],
                    [Glyph(0x1F44D)] = [([Glyph(skinTone)], 101)],
                    [Glyph(0x1F469)] = [([Glyph(joiner), Glyph(0x1F680)], 102)]
                })
        };
    }

    static GlyphBorrower Borrower(params string[] missing) =>
        new(
            (family, _, _) => fonts.GetValueOrDefault(family),
            _ => fonts.ContainsKey(_) && !missing.Contains(_),
            codepoint => fonts.Where(_ => _.Value.Has(codepoint)).Select(_ => _.Key));

    // Each piece as font:text, the run's own font as "-"; null where the text is all the run's own.
    static string? Split(string text, RunProperties properties, params string[] missing) =>
        Borrower(missing).Split(text, properties, fonts[properties.FontFamily]) is { } pieces
            ? string.Join(' ', pieces.Select(_ => $"{_.Borrowed?.FontFamily ?? "-"}:{_.Text}"))
            : null;

    static readonly RunProperties calibri = new()
    {
        FontFamily = "Calibri"
    };

    [Test]
    public async Task Text_its_font_has_is_left_alone()
    {
        await Assert.That(Split("AéA", calibri)).IsNull();
        await Assert.That(Split("A\u00A0A\t", calibri)).IsNull();
    }

    [Test]
    public async Task A_character_the_font_lacks_goes_to_the_font_Word_borrows_it_from()
    {
        await Assert.That(Split("A✓A", calibri)).IsEqualTo("-:A Segoe UI Symbol:✓ -:A");
        await Assert.That(Split("A∑", calibri)).IsEqualTo("-:A Cambria Math:∑");
    }

    // Javanese has a font of its own on Windows. Where that is not here, another that has the letter is.
    [Test]
    public async Task A_character_none_of_Words_fonts_has_goes_to_any_that_has_it() =>
        await Assert.That(Split("ꦏ", calibri)).IsEqualTo("Rare:ꦏ");

    // A browser drawing the page has fonts of its own.
    [Test]
    public async Task A_character_no_font_has_stays_as_it_was()
    {
        await Assert.That(Split("ꦐ", calibri)).IsNull();
        await Assert.That(Split("ꦐ\uFE0F", calibri)).IsNull();
        await Assert.That(Split("\uE000", calibri)).IsNull();
    }

    [Test]
    // Text by default and in the run's own font.
    [Arguments("☎", null)]
    [Arguments("☎\uFE0F", "Segoe UI Emoji:☎")]
    [Arguments("☎\uFE0E", "-:☎")]
    // Text by default, and the run's font lacks it.
    [Arguments("⚠", "Segoe UI Symbol:⚠")]
    [Arguments("⚠\uFE0F", "Segoe UI Emoji:⚠")]
    // A picture by default.
    [Arguments("😀", "Segoe UI Emoji:😀")]
    [Arguments("😀\uFE0E", "Segoe UI Symbol:😀")]
    [Arguments("⌚", "Segoe UI Emoji:⌚")]
    // No emoji at all, though the emoji font draws them.
    [Arguments("☐", "Segoe UI Symbol:☐")]
    [Arguments("☐\uFE0F", "Segoe UI Symbol:☐")]
    [Arguments("✓\uFE0F", "Segoe UI Symbol:✓")]
    public async Task A_selector_chooses_between_the_picture_and_the_text(string text, string? expected) =>
        await Assert.That(Split(text, calibri)).IsEqualTo(expected);

    [Test]
    public async Task An_emoji_of_several_characters_is_one_glyph()
    {
        var metrics = fonts["Segoe UI Emoji"];
        foreach (var text in new[] {"1\u20E3", "👍🏽", "👩\u200D🚀"})
        {
            await Assert.That(Split(text, calibri)).IsEqualTo("Segoe UI Emoji:" + text);

            var (_, units, length) = metrics.GlyphAt(text, 0);
            await Assert.That(length).IsEqualTo(text.Length);
            await Assert.That(units).IsEqualTo(1000);
        }

        await Assert.That(Split("1\uFE0F\u20E3", calibri)).IsEqualTo("Segoe UI Emoji:1\u20E3");
    }

    // The two are drawn side by side, with nothing for the joiner between them.
    [Test]
    public async Task Emoji_the_font_does_not_join_lose_their_joiner() =>
        await Assert.That(Split("👍\u200D🚀", calibri)).IsEqualTo("Segoe UI Emoji:👍🚀");

    [Test]
    public async Task A_character_that_draws_nothing_is_not_drawn()
    {
        var properties = calibri with
        {
            FontFamily = "Marked"
        };
        var marked = Font(FontKind.Sans, "Aبپ\u200C\u200D\u200E");

        await Assert.That(Texts("A\u200DA")).IsEqualTo("AA");
        await Assert.That(Texts("A\u200EA")).IsEqualTo("AA");
        await Assert.That(Texts("\u200E")).IsEqualTo("");
        // It decides the form of the letters around it, for a painter that shapes them.
        await Assert.That(Texts("ب\u200Cپ")).IsNull();

        string? Texts(string text) =>
            Borrower().Split(text, properties, marked) is { } pieces
                ? string.Concat(pieces.Select(_ => _.Text))
                : null;
    }

    [Test]
    // The document names no font for the characters.
    [Arguments("Calibri", "", "中", "MS Mincho")]
    [Arguments("Times New Roman", "", "们", "Microsoft JhengHei")]
    [Arguments("Times New Roman", "", "안", "Malgun Gothic")]
    // It names a Latin one.
    [Arguments("Times New Roman", "Times New Roman", "中", "MS Mincho")]
    [Arguments("Times New Roman", "Times New Roman", "们", "SimSun")]
    [Arguments("Times New Roman", "Times New Roman", "안", "Batang")]
    [Arguments("Times New Roman", "Calibri", "们", "Microsoft JhengHei")]
    [Arguments("Calibri", "Calibri", "中", "MS Mincho")]
    [Arguments("Calibri", "Times New Roman", "中", "MS Gothic")]
    [Arguments("Calibri", "Times New Roman", "안", "Malgun Gothic")]
    // It names an East Asian one, which has the character or lacks it.
    [Arguments("Calibri", "MS Gothic", "中", "MS Gothic")]
    [Arguments("Calibri", "MS Gothic", "안", "Malgun Gothic")]
    [Arguments("Calibri", "SimSun", "中", "MS Mincho")]
    [Arguments("Calibri", "SimSun", "안", "Batang")]
    [Arguments("Calibri", "Malgun Gothic", "中", "MS Gothic")]
    // The run's own font has it, and is not the one named.
    [Arguments("Batang", "", "안", "Malgun Gothic")]
    // The font of a Japanese theme, which is missing from most machines.
    [Arguments("Calibri", "游明朝", "中", "Yu Gothic")]
    [Arguments("Calibri", "Yu Mincho", "中", "Yu Gothic")]
    // A sheet or a web page has no such setting.
    [Arguments("Calibri", null, "中", "MS Gothic")]
    [Arguments("Batang", null, "안", null)]
    public async Task East_Asian_text_goes_by_the_font_named_for_it(string family, string? eastAsian, string text, string? expected)
    {
        var properties = new RunProperties
        {
            FontFamily = family,
            EastAsiaFontFamily = eastAsian
        };

        // MS Mincho comes with every Windows for a sheet too, after the kind of the run's own font.
        var missing = eastAsian == null ? new[] {"MS Mincho"} : [];
        await Assert.That(Split(text, properties, missing)).IsEqualTo(expected == null ? null : $"{expected}:{text}");
    }

    // Word emboldens Cambria Math's one face. Asked for a bold one, a resolver gives Cambria's.
    [Test]
    public async Task Bold_mathematical_symbols_are_emboldened()
    {
        var bold = calibri with
        {
            Bold = true
        };
        var requests = new List<(string Family, bool Bold)>();
        var borrower = new GlyphBorrower(
            (family, isBold, _) =>
            {
                requests.Add((family, isBold));
                return fonts.GetValueOrDefault(family);
            },
            fonts.ContainsKey,
            _ => []);

        var symbol = borrower.Split("∑", bold, fonts["Calibri"])!.Single().Borrowed!;
        await Assert.That(symbol.Bold).IsFalse();
        await Assert.That(symbol.SyntheticBold).IsEqualTo(SyntheticBold.Simulated);
        await Assert.That(requests).DoesNotContain(("Cambria Math", true));

        var tick = borrower.Split("✓", bold, fonts["Calibri"])!.Single().Borrowed!;
        await Assert.That(tick.Bold).IsTrue();
        await Assert.That(requests).Contains(("Segoe UI Symbol", true));
    }

    // Everything else about the run is the borrowed piece's too, and the pieces of a run in one font share
    // their properties: the layout takes those with the same for one stretch of text.
    [Test]
    public async Task A_borrowed_piece_keeps_the_runs_formatting()
    {
        var properties = calibri with
        {
            Underline = true,
            FontSizePoints = 20
        };
        var pieces = Borrower().Split("✓A☐", properties, fonts["Calibri"])!;

        await Assert.That(pieces.Count).IsEqualTo(3);
        await Assert.That(pieces[0].Borrowed!.Underline).IsTrue();
        await Assert.That(pieces[0].Borrowed!.FontSizePoints).IsEqualTo(20);
        await Assert.That(pieces[0].Borrowed!.Borrower).IsSameReferenceAs(properties);
        await Assert.That(pieces[2].Borrowed).IsSameReferenceAs(pieces[0].Borrowed);
    }
}
