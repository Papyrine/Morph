/// <summary>
/// A hyperlink's target is the document's own text, so the text exporters link only to schemes
/// that cannot run script: the web's, mail, telephone and file. Any other keeps its text, loses
/// the link, and is reported.
/// </summary>
public class ExportLinkTests
{
    [Test]
    [Arguments("https://example.com/docs")]
    [Arguments("HTTP://example.com")]
    [Arguments("mailto:someone@example.com")]
    [Arguments("tel:+15550100")]
    [Arguments("file:///C:/Reports/q3.docx")]
    [Arguments("#_Toc123")]
    [Arguments("docs/readme.html")]
    [Arguments("../up.html?a=b:c")]
    [Arguments("//example.com/path")]
    public async Task ATargetThatCannotRunScript_IsALink(string url) =>
        await Assert.That(DocumentExportHelpers.IsSafeLink(url)).IsTrue();

    [Test]
    [Arguments("javascript:alert(1)")]
    [Arguments("JavaScript:alert(1)")]
    [Arguments("  javascript:alert(1)")]
    [Arguments("\u0001javascript:alert(1)")]
    [Arguments("java\tscript:alert(1)")]
    [Arguments("java\nscript:alert(1)")]
    [Arguments("vbscript:msgbox(1)")]
    [Arguments("data:text/html,<script>alert(1)</script>")]
    public async Task ATargetThatCouldRunScript_IsNot(string url) =>
        await Assert.That(DocumentExportHelpers.IsSafeLink(url)).IsFalse();

    static ParsedDocument LinkDocument(string url) =>
        Doc(Para(
            TextRun("see "),
            TextRun("the docs", url: url),
            TextRun(" now")));

    [Test]
    public async Task Html_KeepsTheTextOfAScriptLink_WithoutTheLink()
    {
        var warnings = new List<ExportWarning>();
        var html = HtmlExporter.Export(LinkDocument("javascript:alert(1)"), new()
        {
            EmitDocument = false,
            OnWarning = warnings.Add
        });

        await Assert.That(html).DoesNotContain("<a ");
        await Assert.That(html).DoesNotContain("javascript");
        await Assert.That(html).Contains("the docs");
        await Assert.That(warnings.Select(_ => _.Kind)).IsEquivalentTo([WarningKind.UnsafeLink]);
    }

    [Test]
    public async Task Html_KeepsAWebLink()
    {
        var html = HtmlExporter.Export(LinkDocument("https://example.com/docs"), new()
        {
            EmitDocument = false
        });

        await Assert.That(html).Contains("""<a href="https://example.com/docs" style="color: inherit; text-decoration: inherit">the docs</a>""");
    }

    [Test]
    public async Task Markdown_KeepsTheTextOfAScriptLink_WithoutTheLink()
    {
        var warnings = new List<ExportWarning>();
        var markdown = MarkdownExporter.Export(LinkDocument("javascript:alert(1)"), new()
        {
            OnWarning = warnings.Add
        });

        await Assert.That(markdown.Trim()).IsEqualTo("see the docs now");
        await Assert.That(warnings.Select(_ => _.Kind)).IsEquivalentTo([WarningKind.UnsafeLink]);
    }

    [Test]
    public async Task Markdown_KeepsAWebLink()
    {
        var markdown = MarkdownExporter.Export(LinkDocument("https://example.com/docs"));

        await Assert.That(markdown.Trim()).IsEqualTo("see [the docs](https://example.com/docs) now");
    }
}
