using System.Xml;
using static EditDocuments;

// Elements nested deeper than any real document's are refused before anything recurses into them. Loading
// 1,000 tables in one another used up the thread's stack, which ends the process: nothing can catch it, so
// a refusal that no longer comes shows here as a test run that dies.
public class XmlNestingTests
{
    const string tableStart = """<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc>""";
    const string tableEnd = "<w:p/></w:tc></w:tr></w:tbl>";

    static string Tables(int count) =>
        Repeat(tableStart, count) + "<w:p><w:r><w:t>Deep</w:t></w:r></w:p>" + Repeat(tableEnd, count) + "<w:p/>";

    static string Repeat(string text, int count) =>
        string.Concat(Enumerable.Repeat(text, count));

    [Test]
    [Arguments(1000)]
    [Arguments(10000)]
    public async Task Nested_tables_are_refused(int count)
    {
        var body = RawDocx.Build("<w:p><w:r><w:t>Before</w:t></w:r></w:p>" + Tables(count));
        var note = RawDocx.Build("<w:p/>", footnotes: $"""<w:footnote w:id="2">{Tables(count)}</w:footnote>""");
        foreach (var docx in new[] { body, note })
        {
            await Assert.That(() => RawDocx.Parse(docx)).Throws<InvalidDataException>();
            await Assert.That(() => DocumentConverter.Parse(new MemoryStream(docx), null, captureSources: true)).Throws<InvalidDataException>();
            await Assert.That(() => DocumentReading.Read(docx)).Throws<InvalidDataException>();
            await Assert.That(() => DocumentEditor.Rewrite(docx, 0, [Reads(T(0, "After"))], Plain)).Throws<InvalidDataException>();

            // The viewer opens a file for editing first, and leaves what is wrong with it to the reading
            DocumentReading.Prepare(docx);
            await Assert.That(DocumentReading.Borrow(docx, _ => true, out var _)).IsFalse();
        }
    }

    [Test]
    [Arguments("""<w:sdt><w:sdtContent>""", """</w:sdtContent></w:sdt>""")]
    [Arguments("""<w:smartTag w:element="place">""", """</w:smartTag>""")]
    [Arguments("""<w:sectPr>""", """</w:sectPr>""")]
    [Arguments("""<unknown>""", """</unknown>""")]
    public async Task Any_other_nested_element_is_refused(string start, string end) =>
        await Assert.That(() => RawDocx.Parse(RawDocx.Build(Repeat(start, 2000) + Repeat(end, 2000) + "<w:p/>"))).Throws<InvalidDataException>();

    // Far more than any real document has, and as deep as is let through: it is read, laid out and drawn
    [Test]
    public async Task Tables_as_deep_as_the_limit_are_read()
    {
        // The document and its body stand above the first table, and a paragraph's text three below the last cell
        var docx = RawDocx.Build(Tables((XmlNesting.Limit - 5) / 3));
        var pdf = PdfDocumentConverter.ConvertToPdf(
            new MemoryStream(docx),
            new()
            {
                FontDirectory = ProjectFonts.Directory
            });

        await Assert.That(pdf).IsNotEmpty();
        await Assert.That(DocumentConverter.ConvertToMarkdown(new MemoryStream(docx))).Contains("Deep");
        await Assert.That(DocumentOutline.Read(DocumentEditor.Rewrite(docx, 0, [Reads(T(0, "Changed"))], Plain).Document).Paragraphs[0].Units[0].Text).IsEqualTo("Changed");
    }

    // What looks like an element's start or end in text, a comment, a value or an instruction is neither
    [Test]
    [Arguments("plain")]
    [Arguments("a > b /> c")]
    [Arguments("<!-- <a><b> --> <!----> <!-- /> </a> - > -->")]
    [Arguments("<![CDATA[<a><b>]]><![CDATA[]]><![CDATA[</a> ]] > /> ]]>")]
    [Arguments("<e a=\"/>\" b='/a>' c='\"'/><e a='&quot;'/><e a=\"'\" />")]
    [Arguments("<?go <a><b> ? > ?><?go />?>")]
    [Arguments("<e\n/><e></e\n><e >/</e>")]
    public async Task Only_elements_are_counted(string content)
    {
        for (var depth = XmlNesting.Limit - 2; depth <= XmlNesting.Limit + 1; depth++)
        {
            var xml = $"<?xml version=\"1.0\"?>{Repeat("<x>", depth)}{Repeat(content, 20)}{Repeat("</x>", depth)}";
            await Assert.That(IsRefused(Encoding.UTF8.GetBytes(xml))).IsEqualTo(Depth(xml) > XmlNesting.Limit);
        }
    }

    // A part is read a buffer at a time, and the end of one can fall anywhere in its markup
    [Test]
    public async Task Markup_across_two_buffers_is_followed()
    {
        const string markup = "<w:p><!-- </w:p> --><w:r a='/>'><w:t><![CDATA[</w:t>]]></w:t></w:r><?go </w:p>?><w:pPr/></w:p>";
        for (var padding = 0; padding < markup.Length + 8; padding++)
        {
            var before = new string(' ', (32 << 10) - "<w:styles>".Length - 700 - padding);
            await Assert.That(Open(before + Repeat(markup, 20))).IsNull();
            await Assert.That(Open(before + Repeat("<w:p>", 200) + Repeat(markup, 20) + Repeat("<w:p>", 60))).IsTypeOf<InvalidDataException>();
        }

        static Exception? Open(string styles)
        {
            try
            {
                using var document = WordPackage.Open(new MemoryStream(RawDocx.Build("<w:p/>", styles: styles)));
                return null;
            }
            catch (Exception exception)
            {
                return exception;
            }
        }
    }

    [Test]
    public async Task A_part_in_utf_16_is_read_as_xml()
    {
        await Assert.That(() => WordPackage.Open(new MemoryStream(Utf16(200)))).ThrowsNothing();
        await Assert.That(() => WordPackage.Open(new MemoryStream(Utf16(300)))).Throws<InvalidDataException>();

        static byte[] Utf16(int depth)
        {
            var buffer = new MemoryStream();
            buffer.Write(RawDocx.Build("<w:p/>", styles: "<w:style/>"));
            using (var zip = new ZipArchive(buffer, ZipArchiveMode.Update, leaveOpen: true))
            {
                zip.GetEntry("word/styles.xml")!.Delete();
                using var writer = new StreamWriter(zip.CreateEntry("word/styles.xml").Open(), Encoding.Unicode);

                // U+3C3C is two bytes of "<"
                writer.Write($"<w:styles xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\">{Repeat("<w:x>", depth)}{Repeat("㰼", 300)}{Repeat("</w:x>", depth)}</w:styles>");
            }

            return buffer.ToArray();
        }
    }

    static bool IsRefused(byte[] xml)
    {
        try
        {
            XmlNesting.Check(xml, "It");
            return false;
        }
        catch (InvalidDataException)
        {
            return true;
        }
    }

    static int Depth(string xml)
    {
        using var reader = XmlReader.Create(new StringReader(xml));
        var deepest = 0;
        while (reader.Read())
        {
            if (reader.NodeType == XmlNodeType.Element)
            {
                deepest = Math.Max(deepest, reader.Depth + 1);
            }
        }

        return deepest;
    }
}
