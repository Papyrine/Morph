/// <summary>
/// A note of several paragraphs keeps them apart in Markdown and in plain text, which write a note from
/// its text rather than from its parsed paragraphs. They were joined with nothing between, so "First note"
/// and "second para" came out as "First notesecond para".
/// </summary>
public class NoteParagraphExportTests
{
    const string cited =
        """
        <w:p>
          <w:r><w:t>Body</w:t></w:r>
          <w:r><w:footnoteReference w:id="2"/></w:r>
          <w:r><w:t xml:space="preserve"> text</w:t></w:r>
          <w:r><w:endnoteReference w:id="3"/></w:r>
        </w:p>
        """;

    static byte[] Package(string note) =>
        RawDocx.Build(
            cited,
            footnotes: $"""<w:footnote w:id="2">{note}</w:footnote>""",
            endnotes: $"""<w:endnote w:id="3">{note}</w:endnote>""");

    static string Markdown(string note)
    {
        using var stream = new MemoryStream(Package(note));
        return DocumentConverter.ConvertToMarkdown(stream);
    }

    static string PlainText(string note) =>
        TextExporter.Export(RawDocx.Parse(Package(note)), new());

    [Test]
    public async Task Markdown_WritesAParagraphToALine()
    {
        var markdown = Markdown("<w:p><w:r><w:t>First note</w:t></w:r></w:p><w:p><w:r><w:t>second *para*</w:t></w:r></w:p>");
        await Assert.That(markdown).Contains("[^1]: First note<br>second \\*para\\*\n");
        await Assert.That(markdown).Contains("[^2]: First note<br>second \\*para\\*\n");
    }

    [Test]
    public async Task PlainText_WritesAParagraphToALine() =>
        await Assert
            .That(PlainText("<w:p><w:r><w:t>First note</w:t></w:r></w:p><w:p><w:r><w:t>second para</w:t></w:r></w:p>"))
            .Contains("- First note\nsecond para\n- First note\nsecond para\n");

    /// <summary>A line break and a tab part words as a paragraph's end does.</summary>
    [Test]
    public async Task ABreakAndATab_PartTheWords() =>
        await Assert
            .That(Markdown("<w:p><w:r><w:t>one</w:t><w:br/><w:t>two</w:t><w:tab/><w:t>three</w:t></w:r></w:p>"))
            .Contains("[^1]: one<br>two three\n");

    /// <summary>
    /// A paragraph with nothing in it is left out, as the body's are, and so is the line a table's cell
    /// opens.
    /// </summary>
    [Test]
    public async Task AnEmptyParagraph_IsLeftOut() =>
        await Assert
            .That(Markdown(
                """
                <w:p><w:r><w:footnoteRef/></w:r></w:p>
                <w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>cell</w:t></w:r></w:p></w:tc></w:tr></w:tbl>
                <w:p/>
                <w:p><w:r><w:t>after</w:t></w:r></w:p>
                """))
            .Contains("[^1]: cell<br>after\n");
}
