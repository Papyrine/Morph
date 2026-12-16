using TUnit.Assertions.Enums;

/// <summary>
/// An <c>w:abstractNum</c> that only carries <c>w:numStyleLink</c> has no levels of its own: the named
/// numbering style (<c>w:style w:type="numbering"</c>) points through its <c>w:numPr/w:numId</c> at the
/// abstractNum that holds them (marked with <c>w:styleLink</c>). Word and LibreOffice number such a list
/// with those levels. Seen in the wild on every list of a contract whose list styles were imported
/// ("Geïmporteerde stijl"): no label and no hanging indent was drawn. What the counter, basedOn,
/// styleLink and case tests expect is Word's, read over COM (<c>ListFormat.ListString</c>) from the same
/// markup on 2026-12-02; the chain, cycle and repeated-id tests pin Morph's own guards.
/// </summary>
public class NumberingStyleLinkTests
{
    const string wNs = "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"";

    const string levels =
        """
        <w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="upperLetter"/><w:lvlText w:val="%1."/><w:pPr><w:ind w:left="567" w:hanging="567"/></w:pPr></w:lvl>
        """;

    const string linkedLevels =
        $"""
         <w:abstractNum w:abstractNumId="0"><w:styleLink w:val="ImportedStyle"/>{levels}</w:abstractNum>
         """;

    const string numbering =
        linkedLevels +
        """
        <w:abstractNum w:abstractNumId="1"><w:numStyleLink w:val="ImportedStyle"/></w:abstractNum>
        <w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>
        <w:num w:numId="2"><w:abstractNumId w:val="1"/></w:num>
        """;

    static string NumberingStyle(string styleId, int? numId = null, string? basedOn = null)
    {
        var based = "";
        if (basedOn != null)
        {
            based = $"<w:basedOn w:val=\"{basedOn}\"/>";
        }

        var numPr = "";
        if (numId != null)
        {
            numPr = $"<w:pPr><w:numPr><w:numId w:val=\"{numId}\"/></w:numPr></w:pPr>";
        }

        return $"<w:style w:type=\"numbering\" w:customStyle=\"1\" w:styleId=\"{styleId}\"><w:name w:val=\"{styleId}\"/>{based}{numPr}</w:style>";
    }

    static readonly string importedStyle = NumberingStyle("ImportedStyle", 1);

    static List<ParagraphElement> Parse(string numberingXml, string? stylesXml = null, params int[] numIds)
    {
        if (numIds.Length == 0)
        {
            numIds = [2, 2];
        }

        var body = string.Concat(numIds.Select(_ => $"<w:p><w:pPr><w:numPr><w:ilvl w:val=\"0\"/><w:numId w:val=\"{_}\"/></w:numPr></w:pPr><w:r><w:t>Item</w:t></w:r></w:p>"));
        var stream = new MemoryStream();
        using (var document = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            var main = document.AddMainDocumentPart();
            main.Document = [with($"<w:document {wNs}><w:body>{body}</w:body></w:document>")];
            main.AddNewPart<StyleDefinitionsPart>().Styles = [with($"<w:styles {wNs}>{stylesXml ?? importedStyle}</w:styles>")];
            main.AddNewPart<NumberingDefinitionsPart>().Numbering = [with($"<w:numbering {wNs}>{numberingXml}</w:numbering>")];
        }

        stream.Position = 0;
        return new DocumentParser().Parse(stream).Elements.Paragraphs().ToList();
    }

    static IEnumerable<string> Labels(List<ParagraphElement> paragraphs) =>
        paragraphs.Select(_ => _.Properties.Numbering?.Text ?? "");

    [Test]
    public async Task A_list_linked_to_a_numbering_style_takes_the_linked_labels()
    {
        var paragraphs = Parse(numbering);

        await Assert.That(Labels(paragraphs)).IsEquivalentTo(["A.", "B."], CollectionOrdering.Matching);
    }

    [Test]
    public async Task A_list_linked_to_a_numbering_style_takes_the_linked_indent()
    {
        var paragraph = Parse(numbering)[0];

        await Assert.That(paragraph.Properties.LeftIndentPoints).IsEqualTo(28.35).Within(0.01);
        await Assert.That(paragraph.Properties.HangingIndentPoints).IsEqualTo(28.35).Within(0.01);
    }

    [Test]
    public async Task A_link_to_a_style_that_does_not_exist_stays_unnumbered()
    {
        var dangling =
            """
            <w:abstractNum w:abstractNumId="1"><w:numStyleLink w:val="MissingStyle"/></w:abstractNum>
            <w:num w:numId="2"><w:abstractNumId w:val="1"/></w:num>
            """;

        var paragraphs = Parse(dangling);

        await Assert.That(paragraphs.All(_ => _.Properties.Numbering == null)).IsTrue();
    }

    // Word: each link-only definition counts on its own, the style's own list too; two w:num on one
    // link-only definition count on together.
    [Test]
    public async Task Each_linked_definition_keeps_a_counter_of_its_own()
    {
        var shared =
            linkedLevels +
            """
            <w:abstractNum w:abstractNumId="1"><w:numStyleLink w:val="ImportedStyle"/></w:abstractNum>
            <w:abstractNum w:abstractNumId="2"><w:numStyleLink w:val="ImportedStyle"/></w:abstractNum>
            <w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>
            <w:num w:numId="2"><w:abstractNumId w:val="1"/></w:num>
            <w:num w:numId="3"><w:abstractNumId w:val="2"/></w:num>
            <w:num w:numId="4"><w:abstractNumId w:val="1"/></w:num>
            """;

        var paragraphs = Parse(shared, null, 2, 2, 3, 3, 4, 1, 1, 2);

        await Assert.That(Labels(paragraphs)).IsEquivalentTo(["A.", "B.", "A.", "B.", "C.", "A.", "B.", "D."], CollectionOrdering.Matching);
    }

    [Test]
    public async Task A_style_takes_its_numbering_from_the_style_it_is_based_on()
    {
        var styles = NumberingStyle("BaseStyle", 1) + NumberingStyle("DerivedStyle", basedOn: "BaseStyle");
        var linked =
            $"""
             <w:abstractNum w:abstractNumId="0"><w:styleLink w:val="BaseStyle"/>{levels}</w:abstractNum>
             <w:abstractNum w:abstractNumId="1"><w:numStyleLink w:val="DerivedStyle"/></w:abstractNum>
             <w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>
             <w:num w:numId="2"><w:abstractNumId w:val="1"/></w:num>
             """;

        var paragraphs = Parse(linked, styles);

        await Assert.That(Labels(paragraphs)).IsEquivalentTo(["A.", "B."], CollectionOrdering.Matching);
    }

    [Test]
    public async Task A_style_without_numbering_is_found_by_the_definition_that_names_it()
    {
        var paragraphs = Parse(numbering, NumberingStyle("ImportedStyle"));

        await Assert.That(Labels(paragraphs)).IsEquivalentTo(["A.", "B."], CollectionOrdering.Matching);
    }

    [Test]
    public async Task A_link_is_matched_to_the_style_id_with_its_case()
    {
        var linked =
            linkedLevels +
            """
            <w:abstractNum w:abstractNumId="1"><w:numStyleLink w:val="importedstyle"/></w:abstractNum>
            <w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>
            <w:num w:numId="2"><w:abstractNumId w:val="1"/></w:num>
            """;

        var paragraphs = Parse(linked);

        await Assert.That(paragraphs.All(_ => _.Properties.Numbering == null)).IsTrue();
    }

    [Test]
    public async Task A_chain_of_linked_definitions_is_followed_to_the_levels()
    {
        var styles = NumberingStyle("First", 3) + NumberingStyle("Second", 1);
        var chain =
            $"""
             <w:abstractNum w:abstractNumId="0"><w:styleLink w:val="Second"/>{levels}</w:abstractNum>
             <w:abstractNum w:abstractNumId="1"><w:numStyleLink w:val="First"/></w:abstractNum>
             <w:abstractNum w:abstractNumId="2"><w:numStyleLink w:val="Second"/></w:abstractNum>
             <w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>
             <w:num w:numId="2"><w:abstractNumId w:val="1"/></w:num>
             <w:num w:numId="3"><w:abstractNumId w:val="2"/></w:num>
             """;

        var paragraphs = Parse(chain, styles);

        await Assert.That(Labels(paragraphs)).IsEquivalentTo(["A.", "B."], CollectionOrdering.Matching);
    }

    [Test]
    public async Task A_cycle_of_links_stays_unnumbered()
    {
        var styles = NumberingStyle("First", 3) + NumberingStyle("Second", 2);
        var cycle =
            """
            <w:abstractNum w:abstractNumId="1"><w:numStyleLink w:val="First"/></w:abstractNum>
            <w:abstractNum w:abstractNumId="2"><w:numStyleLink w:val="Second"/></w:abstractNum>
            <w:num w:numId="2"><w:abstractNumId w:val="1"/></w:num>
            <w:num w:numId="3"><w:abstractNumId w:val="2"/></w:num>
            """;

        var paragraphs = Parse(cycle, styles);

        await Assert.That(paragraphs.All(_ => _.Properties.Numbering == null)).IsTrue();
    }

    // The levels are read last-wins for a repeated abstractNumId, so the link is resolved for that
    // same last definition.
    [Test]
    public async Task A_repeated_definition_id_resolves_the_definition_whose_levels_are_used()
    {
        var repeated =
            linkedLevels +
            $"""
             <w:abstractNum w:abstractNumId="3">{levels}</w:abstractNum>
             <w:abstractNum w:abstractNumId="3"><w:numStyleLink w:val="ImportedStyle"/></w:abstractNum>
             <w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>
             <w:num w:numId="2"><w:abstractNumId w:val="3"/></w:num>
             """;

        var paragraphs = Parse(repeated);

        await Assert.That(Labels(paragraphs)).IsEquivalentTo(["A.", "B."], CollectionOrdering.Matching);
    }
}
