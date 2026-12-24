/// <summary>
/// The labels of lists that share an abstract list, whose <c>w:num</c> replaces a level of it whole
/// (<c>w:lvlOverride/w:lvl</c>) or only restarts it (<c>w:startOverride</c>), and of levels numbered in the
/// legal style (<c>w:isLgl</c>). Every expectation is Word 16's <c>ListFormat.ListString</c>, read over COM
/// off a document of the same markup (2026-12-24).
/// </summary>
public class ListLevelOverrideTests
{
    static readonly string three = Level(0, "%1.") + Level(1, "%1.%2.") + Level(2, "%1.%2.%3.");
    static readonly string apart = Level(0, "%1.") + Level(1, "%2)") + Level(2, "[%3]");
    const string legal = "<w:isLgl/>";

    // List 1 uses the abstract list as it is, and list 2 what it is given. The paragraphs are a list and a
    // level each: "2:1" is of list 2, at its second level.
    public static IEnumerable<Func<(string Case, string Levels, string Second, string Paragraphs, string Labels)>> Cases()
    {
        // A replaced level writes the count its way, and leaves the count to the abstract list
        yield return () => ("replaced after a count", three, Override(0, Level(0, "(%1)", start: 7)), "1:0 1:0 2:0 2:0 1:0", "1. 2. (3) (4) 5.");
        yield return () => ("replaced before a count", three, Override(0, Level(0, "(%1)", start: 7)), "2:0 2:0 1:0 2:0", "(1) (2) 3. (4)");
        yield return () => ("replaced and restarted", three, Override(0, Level(0, "(%1)", start: 7), 5), "1:0 1:0 2:0 2:0 1:0 2:0", "1. 2. (7) (8) 9. (10)");
        yield return () => ("replaced without a start, and restarted", three, Override(0, Level(0, "(%1)", start: null), 5), "1:0 2:0 2:0", "1. (5) (6)");
        yield return () => ("replaced in letters", three, Override(0, Level(0, "%1)", "lowerLetter")), "1:0 2:0 2:1 2:1 2:0 1:1", "1. b) b.1. b.2. c) 3.1.");
        yield return () => ("replaced under another", three, Override(1, Level(1, "%1-%2", "upperLetter", 3)), "1:0 1:1 2:1 2:0 2:1 2:2 1:1", "1. 1.1. 1-B 2. 2-C 2.C.1. 2.4.");
        yield return () => ("replaced by a bullet", three, Override(0, Level(0, "*", "bullet")), "1:0 2:0 1:0", "1. * 3.");
        yield return () => ("both replaced", three, Override(0, Level(0, "%1.", start: 7)) + Override(1, Level(1, "%1-%2", start: 3)), "2:0 2:1 2:0 2:1 1:0 1:1", "1. 1-3 2. 2-3 3. 3.1.");
        yield return () => ("a level the abstract list has not", Level(0, "%1."), Override(1, Level(1, "%1/%2", start: 4)), "1:0 2:0 2:1 2:1", "1. 2. 2/4 2/5");
        yield return () => ("replaced with no restart", three, Override(1, Level(1, "%1:%2", extra: "<w:lvlRestart w:val=\"0\"/>")), "2:0 2:1 2:1 2:0 2:1 1:0 2:1", "1. 1:1 1:2 2. 2:1 3. 3:1");

        // Which list restarts a level says where it starts
        yield return () => ("restarted by the other list", three, Override(1, Level(1, "%1-%2", start: 3)), "1:0 2:1 2:1 1:0 2:1 2:0 1:1", "1. 1-1 1-2 2. 2-1 3. 3.3.");
        yield return () => ("started below", three, Override(1, start: 5), "2:0 2:1 2:1 2:0 2:1 1:0 1:1 2:1 1:0 2:1", "1. 1.5. 1.6. 2. 2.5. 3. 3.1. 3.2. 4. 4.1.");
        yield return () => ("started at both levels", apart, Override(0, start: 4) + Override(1, start: 4), "1:0 1:1 2:0 2:1 2:1 2:0 2:1 1:1", "1. 1) 4. 4) 5) 5. 4) 5)");
        yield return () => ("started, and never restarted", Level(0, "%1.") + Level(1, "%1.%2.", extra: "<w:lvlRestart w:val=\"0\"/>"), Override(1, start: 5), "2:0 2:1 2:1 2:0 2:1", "1. 1.5. 1.6. 2. 2.7.");

        // A level counts those above it that nothing has used
        yield return () => ("begun at the second level", apart, "", "1:1 1:1 1:0 1:1 1:0", "1) 2) 2. 1) 3.");
        yield return () => ("begun at the third level", apart, "", "1:2 1:1 1:0", "[1] 2) 2.");
        yield return () => ("a level left out", Level(0, "%1.") + Level(1, "%1.%2", start: 6) + Level(2, "%1.%2.%3"), "", "1:0 1:2 1:2 1:1 1:2", "1. 1.6.1 1.6.2 1.7 1.7.1");
        yield return () => ("a start above", Level(0, "%1.", start: 4) + Level(1, "%1.%2"), "", "1:1 1:1 1:0 1:1", "4.1 4.2 5. 5.1");
        yield return () => ("a start above, replaced", three, Override(0, Level(0, "%1.", start: 7)), "2:1 2:0 2:1", "1.1. 8. 8.1.");
        yield return () => ("a start above, overridden", three, Override(0, start: 5), "2:1 2:0 2:1", "1.1. 5. 5.1.");

        // Bullets count, and have no number to show
        yield return () => ("under a bullet", Level(0, "*", "bullet") + Level(1, "%2)") + Level(2, "%1/%2/%3"), "", "1:0 1:1 1:1 1:2 1:0 1:1 1:2", "* 1) 2) /2/1 * 1) /1/1");
        yield return () => ("over a bullet", Level(0, "%1.") + Level(1, "*", "bullet"), "", "1:1 1:0 1:0", "* 2. 3.");

        yield return () => ("no start", Level(0, "%1.", start: null) + Level(1, "%1.%2.", start: null), "", "1:0 1:0 1:1 1:1", "0. 1. 1.0. 1.1.");
        yield return () => ("a label that names a level under it", Level(0, "%1.") + Level(1, "%3.%2)") + Level(2, "[%3]"), "", "1:0 1:1 1:2", "1. - [1]");

        yield return () => ("legal", Level(0, "%1.", "upperRoman") + Level(1, "%1.%2.", "upperLetter", extra: legal) + Level(2, "%1.%2.%3.", "lowerRoman", extra: legal), "", "1:0 1:1 1:1 1:2 1:2", "I. 1.1. 1.2. 1.2.1. 1.2.2.");
        yield return () => ("legal, but for a zero", Level(0, "%1.", "upperRoman") + Level(1, "%1.%2", "decimalZero", extra: legal) + Level(2, "(%3)%1.%2", "lowerLetter"), "", "1:0 1:1 1:2", "I. 1.01 (a)I.01");
        yield return () => ("legal at the top", Level(0, "%1.", "upperRoman", extra: legal) + Level(1, "%1.%2.", "ordinal", extra: legal), "", "1:0 1:0 1:1", "1. 2. 2.1.");
        yield return () => ("legal switched off", Level(0, "%1.", "upperRoman") + Level(1, "%1.%2.", extra: "<w:isLgl w:val=\"0\"/>"), "", "1:0 1:1", "I. I.1.");
        yield return () => ("legal without a number", Level(0, "%1.", "upperRoman") + Level(1, "%1.%2!", "none", extra: legal), "", "1:0 1:1", "I. 1.!");
        yield return () => ("legal, replaced", Level(0, "%1.", "upperRoman") + Level(1, "%1.%2.", extra: legal), Override(1, Level(1, "%1-%2")), "1:0 1:1 2:1", "I. 1.1. I-2");
        yield return () => ("legal, restarted", Level(0, "%1.", "upperRoman") + Level(1, "%1.%2.", extra: legal), Override(1, start: 4), "1:0 1:1 2:1", "I. 1.1. 1.4.");
    }

    [Test]
    [MethodDataSource(nameof(Cases))]
    public async Task The_label_is_the_one_Word_writes(string @case, string levels, string second, string paragraphs, string labels)
    {
        var body = string.Concat(paragraphs.Split(' ').Select(_ =>
            $"""<w:p><w:pPr><w:numPr><w:ilvl w:val="{_[2]}"/><w:numId w:val="{_[0]}"/></w:numPr></w:pPr><w:r><w:t>Item</w:t></w:r></w:p>"""));
        var written = Parse(levels, second, body).Select(_ => _.Properties.Numbering!.Text);

        await Assert.That(string.Join(" ", written.Select(_ => _ == "" ? "-" : _))).IsEqualTo(labels);
    }

    [Test]
    public async Task A_replaced_level_has_its_own_indents()
    {
        var levels = Level(0, "%1.", indent: 720);
        var second = Override(0, Level(0, "%1.", indent: 2160));
        const string body =
            """
            <w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr><w:r><w:t>First</w:t></w:r></w:p>
            <w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="2"/></w:numPr></w:pPr><w:r><w:t>Second</w:t></w:r></w:p>
            """;

        await Assert.That(Parse(levels, second, body).Select(_ => _.Properties.LeftIndentPoints)).IsEquivalentTo([36.0, 108.0]);
    }

    static IEnumerable<ParagraphElement> Parse(string levels, string second, string body)
    {
        var numbering =
            $"""
             <w:abstractNum w:abstractNumId="0"><w:multiLevelType w:val="multilevel"/>{levels}</w:abstractNum>
             <w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>
             <w:num w:numId="2"><w:abstractNumId w:val="0"/>{second}</w:num>
             """;
        return RawDocx.Parse(RawDocx.Build(body, numbering: numbering)).Elements.OfType<ParagraphElement>();
    }

    static string Level(int level, string text, string format = "decimal", int? start = 1, string extra = "", int indent = 0) =>
        $"""<w:lvl w:ilvl="{level}">{(start == null ? "" : $"""<w:start w:val="{start}"/>""")}<w:numFmt w:val="{format}"/>{extra}<w:lvlText w:val="{text}"/><w:pPr><w:ind w:left="{indent}" w:hanging="0"/></w:pPr></w:lvl>""";

    static string Override(int level, string replacement = "", int? start = null) =>
        $"""<w:lvlOverride w:ilvl="{level}">{(start == null ? "" : $"""<w:startOverride w:val="{start}"/>""")}{replacement}</w:lvlOverride>""";
}
