/// <summary>
/// The reading of a font's <c>GSUB</c> table (<see cref="GsubTable"/>), over tables written out here: each
/// kind of substitution, and tables that are damaged or that ask for work without end, whose fonts keep
/// their plain glyphs.
/// </summary>
public class GsubTableTests
{
    static readonly GlyphFeatures standard = new(LigatureMode.Standard, TypographicFeatures.None);

    // A coverage of every glyph, and one of a single glyph
    static readonly int[] everything = [2, 1, 0, 0xFFFF, 0];

    static int[] Only(int glyph) => [1, 1, glyph];

    // A table whose liga feature, of the Latin script, lists its lookups in order
    static GsubTable Table(params (int Type, int[] Subtable)[] lookups) =>
        new(Bytes(lookups));

    static byte[] Bytes((int Type, int[] Subtable)[] lookups)
    {
        const int header = 10;
        int[] scripts = [1, 'l' << 8 | 'a', 't' << 8 | 'n', 8, 4, 0, 0, 0xFFFF, 1, 0];
        int[] features = [1, 'l' << 8 | 'i', 'g' << 8 | 'a', 8, 0, lookups.Length, .. Enumerable.Range(0, lookups.Length)];
        var list = new List<int>
        {
            lookups.Length
        };
        var at = 2 + 2 * lookups.Length;
        foreach (var (_, subtable) in lookups)
        {
            list.Add(at);
            at += 8 + 2 * subtable.Length;
        }

        foreach (var (type, subtable) in lookups)
        {
            list.AddRange([type, 0, 1, 8, .. subtable]);
        }

        int[] words =
        [
            1, 0, header, header + 2 * scripts.Length, header + 2 * (scripts.Length + features.Length),
            .. scripts,
            .. features,
            .. list
        ];
        return words
            .SelectMany(_ => new[] {(byte) (_ >> 8), (byte) _})
            .ToArray();
    }

    static List<GlyphCluster> Text(params int[] glyphs) =>
        glyphs
            .Select((glyph, index) => new GlyphCluster((ushort) glyph, index, 1))
            .ToList();

    static string Show(IReadOnlyList<GlyphCluster>? glyphs) =>
        glyphs == null ? "plain" : string.Join(' ', glyphs.Select(_ => $"{_.Glyph}@{_.Start}+{_.Length}"));

    [Test]
    public async Task ASingleSubstitutionMovesOrNamesTheGlyph()
    {
        var moved = Table((1, [1, 6, 100, .. Only(5)]));
        await Assert.That(Show(moved.Substitute(Text(5, 6), standard))).IsEqualTo("105@0+1 6@1+1");

        var named = Table((1, [2, 8, 1, 77, .. Only(5)]));
        await Assert.That(Show(named.Substitute(Text(6, 5), standard))).IsEqualTo("6@0+1 77@1+1");
    }

    // The first of the font's own list that fits, and the letters it stands for with it
    [Test]
    public async Task ALigatureTakesTheLettersOfItsGlyphs()
    {
        var table = Table((4, [1, 8, 1, 14, .. Only(5), 2, 6, 14, 50, 3, 6, 7, 51, 2, 6]));
        await Assert.That(Show(table.Substitute(Text(5, 6, 7, 5, 6, 5), standard))).IsEqualTo("50@0+3 51@3+2 5@5+1");
    }

    [Test]
    public async Task AGlyphMadeSeveralKeepsItsLetterWithTheFirst()
    {
        var table = Table((2, [1, 8, 1, 14, .. Only(5), 2, 8, 9]));
        await Assert.That(Show(table.Substitute(Text(4, 5), standard))).IsEqualTo("4@0+1 8@1+1 9@1+0");
    }

    // The glyph after a 4 and before a 6, and no other
    [Test]
    public async Task AContextPicksTheGlyph()
    {
        (int, int[]) context = (6, [3, 1, 20, 1, 26, 1, 32, 1, 0, 1, .. Only(4), .. Only(5), .. Only(6)]);
        var table = new GsubTable(Bytes([context, (1, [1, 6, 100, .. Only(5)])]));

        // The second lookup is listed as well, and would take every 5: it is left out of the feature
        var bytes = Bytes([context, (1, [1, 6, 100, .. Only(5)])]);
        bytes[10 + 20 + 11] = 1;
        await Assert.That(Show(table.Substitute(Text(5, 6), standard))).IsEqualTo("105@0+1 6@1+1");
        await Assert.That(Show(new GsubTable(bytes).Substitute(Text(4, 5, 6, 5, 6), standard))).IsEqualTo("4@0+1 105@1+1 6@2+1 5@3+1 6@4+1");
    }

    [Test]
    public async Task NothingToSubstituteIsPlain()
    {
        var table = Table((1, [1, 6, 100, .. Only(5)]));
        await Assert.That(table.Substitute(Text(6, 7), standard)).IsNull();
        await Assert.That(table.Substitute(Text(5), default)).IsNull();
        await Assert.That(table.Substitute([], standard)).IsNull();
    }

    // A lookup of a hundred records, each asking for the lookup itself: 100^6 of them within the depth allowed
    [Test]
    [Timeout(20_000)]
    public async Task ALookupThatAsksForItselfIsGivenUp(Cancel cancel)
    {
        int[] records = [.. Enumerable.Repeat(0, 200)];
        var table = Table((6, [3, 0, 1, 12 + 2 * records.Length, 0, 100, .. records, .. everything]));
        await Assert.That(table.Substitute(Text([.. Enumerable.Range(1, 1000)]), standard)).IsNull();
        await Assert.That(table.Substitute(Text(5), standard)).IsNull();
    }

    // Forty lookups that each make three of every glyph would come to 3^40
    [Test]
    [Timeout(20_000)]
    public async Task TextThatKeepsGrowingStops(Cancel cancel)
    {
        (int, int[]) triple = (2, [1, 8, 1, 14, .. Only(5), 3, 5, 5, 5]);
        var table = Table([.. Enumerable.Repeat(triple, 40)]);
        var made = table.Substitute(Text(5, 5), standard);
        await Assert.That(made!.Count).IsLessThanOrEqualTo(4 * 2 + 64);
    }

    // Offsets past the end, wherever the table is cut
    [Test]
    public async Task ATableCutShortIsPlainOrWhole()
    {
        var whole = Bytes([(4, [1, 8, 1, 14, .. Only(5), 1, 4, 50, 2, 6])]);
        for (var length = 0; length < whole.Length; length++)
        {
            var made = new GsubTable(whole[..length]).Substitute(Text(5, 6), standard);
            await Assert.That(made).IsNull().Because($"{length} of {whole.Length} bytes");
        }

        await Assert.That(Show(new GsubTable(whole).Substitute(Text(5, 6), standard))).IsEqualTo("50@0+2");
    }

    // Two thousand features of the one name, each said to list every lookup there could be
    [Test]
    [Timeout(20_000)]
    public async Task FeaturesThatListTooMuchAreNotRead(Cancel cancel)
    {
        const int count = 2000;
        List<int> words = [1, 0, 10, 10 + 2 * (9 + count), 0, 1, 'l' << 8 | 'a', 't' << 8 | 'n', 8, 4, 0, 0, 0xFFFF, count];
        words.AddRange(Enumerable.Range(0, count));
        words.Add(count);
        for (var i = 0; i < count; i++)
        {
            words.AddRange(['l' << 8 | 'i', 'g' << 8 | 'a', 2 + 6 * count]);
        }

        words.AddRange([0, 0xFFFF, .. Enumerable.Range(0, 0xFFFF)]);
        words[4] = 2;
        var bytes = words
            .SelectMany(_ => new[] {(byte) (_ >> 8), (byte) _})
            .ToArray();
        await Assert.That(new GsubTable(bytes).Substitute(Text(5), standard)).IsNull();
    }

    // A word of a hundred thousand letters is shaped a stretch at a time
    [Test]
    [Timeout(20_000)]
    public async Task ALongTextIsShapedInStretches(Cancel cancel)
    {
        const int letters = 100_000;
        var metrics = LayoutTestFonts.Resolve("Calibri", false, false)!;
        var made = metrics.Substitute(string.Concat(Enumerable.Repeat("ti", letters / 2)), standard);
        await Assert.That(made!.Count).IsEqualTo(letters / 2);
        await Assert.That(made.Sum(_ => _.Length)).IsEqualTo(letters);
    }
}
