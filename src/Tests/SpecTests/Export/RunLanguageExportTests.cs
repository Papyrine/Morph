/// <summary>
/// A run in another language than the document's (<c>w:lang</c>) says which in HTML, by the script
/// its text is in; the document's own language, which Word stamps on most runs, is not repeated.
/// </summary>
public class RunLanguageExportTests
{
    const string wordNamespace = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

    static Run Text(string text, LanguageTags? languages, bool rightToLeft = false) =>
        new()
        {
            Text = text,
            Properties = new()
            {
                Languages = languages,
                IsRightToLeft = rightToLeft
            }
        };

    static string Html(string? documentLanguage, params Run[] runs) =>
        HtmlExporter.Export(
            new()
            {
                PageSettings = new(),
                Elements = [Para(runs)],
                Metadata = new()
                {
                    Language = documentLanguage
                }
            },
            new() {EmitDocument = false});

    [Test]
    public async Task ARunInAnotherLanguage_SaysWhich() =>
        await Assert.That(Html("en-US", Text("Bonjour", new("fr-FR", null, null)))).Contains("""<span lang="fr-FR">Bonjour</span>""");

    [Test]
    public async Task TheDocumentsOwnLanguage_IsNotRepeated() =>
        await Assert.That(Html("en-US", Text("Hello", new("en-us", null, null)))).DoesNotContain("lang=");

    [Test]
    public async Task EastAsianText_TakesTheEastAsianTag() =>
        await Assert.That(Html("en-US", Text("日本語", new("en-US", "ja-JP", null)))).Contains("""lang="ja-JP">日本語""");

    [Test]
    public async Task ARightToLeftRun_TakesTheComplexScriptTag() =>
        await Assert.That(Html("en-US", Text("שלום", new("en-US", null, "he-IL"), rightToLeft: true))).Contains("""lang="he-IL" dir="rtl">""");

    [Test]
    public async Task NoDocumentLanguage_WritesNone() =>
        await Assert.That(Html(null, Text("Bonjour", new("fr-FR", null, null)))).DoesNotContain("lang=");

    [Test]
    public async Task RunsInTwoLanguages_StayApart()
    {
        var html = Html("en-US", Text("Hello ", new("en-US", null, null)), Text("monde", new("fr-FR", null, null)));

        await Assert.That(html).Contains("""<span lang="fr-FR">monde</span>""");
    }

    static ParsedDocument Parse(string runProperties)
    {
        using var stream = new MemoryStream();
        using (var package = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            var main = package.AddMainDocumentPart();
            var styles = main.AddNewPart<StyleDefinitionsPart>();
            using (var writer = new StreamWriter(styles.GetStream(FileMode.Create)))
            {
                writer.Write(
                    $"""
                     <w:styles xmlns:w="{wordNamespace}">
                     <w:docDefaults><w:rPrDefault><w:rPr><w:lang w:val="en-US" w:eastAsia="en-US" w:bidi="ar-SA"/></w:rPr></w:rPrDefault></w:docDefaults>
                     <w:style w:type="character" w:styleId="French"><w:name w:val="French"/><w:rPr><w:lang w:val="fr-FR"/></w:rPr></w:style>
                     </w:styles>
                     """);
            }

            using (var writer = new StreamWriter(main.GetStream(FileMode.Create)))
            {
                writer.Write(
                    $"""
                     <w:document xmlns:w="{wordNamespace}"><w:body>
                     <w:p><w:r><w:rPr>{runProperties}</w:rPr><w:t>Bonjour</w:t></w:r></w:p>
                     <w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>
                     </w:body></w:document>
                     """);
            }
        }

        stream.Position = 0;
        return new DocumentParser().Parse(stream);
    }

    static LanguageTags? Languages(ParsedDocument document) =>
        document.Elements.OfType<ParagraphElement>().First().Runs[0].Properties.Languages;

    [Test]
    public async Task TheParser_ReadsARunsOwnLanguage()
    {
        var document = Parse("""<w:lang w:val="de-DE"/>""");

        await Assert.That(Languages(document)?.Latin).IsEqualTo("de-DE");
        await Assert.That(HtmlExporter.Export(document, new() {EmitDocument = false})).Contains("""lang="de-DE" """);
    }

    [Test]
    public async Task TheParser_ReadsACharacterStylesLanguage() =>
        await Assert.That(Languages(Parse("""<w:rStyle w:val="French"/>"""))?.Latin).IsEqualTo("fr-FR");
}
