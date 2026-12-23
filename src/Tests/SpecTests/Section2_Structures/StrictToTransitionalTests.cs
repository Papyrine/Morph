/// <summary>
/// Covers <c>StrictToTransitional.Normalize</c>: ISO 29500 Strict packages are rewritten to
/// Transitional so the SDK's typed DOM binds, while Transitional packages pass through untouched
/// (same instance, no copy). Also exercises the ownership contract through <c>DocumentParser.Parse</c>.
/// </summary>
public class StrictToTransitionalTests
{
    const string strictWordNs = "http://purl.oclc.org/ooxml/wordprocessingml/main";
    const string strictRelType = "http://purl.oclc.org/ooxml/officeDocument/relationships/officeDocument";
    const string transitionalWordNs = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    const string transitionalRelType = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument";

    [Test]
    public async Task RewritesStrictNamespacesToTransitional()
    {
        using var input = new MemoryStream(BuildDocx(strictWordNs, strictRelType, "Strict hello"));

        await using var normalized = StrictToTransitional.Normalize(input);

        // A Strict document produces a fresh buffer, never the input stream.
        await Assert.That(ReferenceEquals(normalized, input)).IsFalse();
        await Assert.That(normalized.Position).IsEqualTo(0L);

        var bytes = ReadAll(normalized);

        // The generated classes bind only to Transitional namespaces, so the typed DOM materialising
        // at all proves the content namespaces were rewritten.
        using (var doc = WordprocessingDocument.Open(new MemoryStream(bytes), false))
        {
            await Assert.That(doc.MainDocumentPart!.Document!.Body!.InnerText).IsEqualTo("Strict hello");
        }

        // No Strict namespace survives in any part — content or relationship.
        foreach (var (_, text) in ReadXmlEntries(bytes))
        {
            await Assert.That(text.Contains("purl.oclc.org")).IsFalse();
        }
    }

    [Test]
    public async Task LeavesTransitionalDocumentUntouched()
    {
        using var input = new MemoryStream(BuildDocx(transitionalWordNs, transitionalRelType, "Transitional hello"));

        var normalized = StrictToTransitional.Normalize(input);

        // Transitional is the common case: the input is handed straight back — no buffer, no copy.
        await Assert.That(ReferenceEquals(normalized, input)).IsTrue();
        await Assert.That(input.Position).IsEqualTo(0L);

        using var doc = WordprocessingDocument.Open(normalized, false);
        await Assert.That(doc.MainDocumentPart!.Document!.Body!.InnerText).IsEqualTo("Transitional hello");
    }

    [Test]
    public async Task ParsesStrictDocumentEndToEnd()
    {
        // Drives the whole Parse path, including the finally-branch that disposes the rewritten buffer.
        using var input = new MemoryStream(BuildDocx(strictWordNs, strictRelType, "Strict body"));

        var document = new DocumentParser("Arial").Parse(input);

        await Assert.That(document.Elements).IsNotEmpty();
    }

    [Test]
    public async Task ParsesTransitionalDocumentEndToEnd()
    {
        // Transitional path: Parse returns the input verbatim and must not dispose the caller's stream.
        using var input = new MemoryStream(BuildDocx(transitionalWordNs, transitionalRelType, "Transitional body"));

        var document = new DocumentParser("Arial").Parse(input);

        await Assert.That(document.Elements).IsNotEmpty();
        await Assert.That(input.CanRead).IsTrue();
    }

    // The two relationship types whose last word Transitional spells with a hyphen. Left as Strict spells
    // them, the package has no app.xml or custom.xml as far as the SDK is concerned.
    [Test]
    public async Task The_document_properties_parts_are_found()
    {
        const string types = "http://purl.oclc.org/ooxml/officeDocument";
        using var input = new MemoryStream(
            BuildZip(
                ("[Content_Types].xml",
                    """
                    <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
                    <Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
                      <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
                      <Default Extension="xml" ContentType="application/xml"/>
                      <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
                      <Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>
                      <Override PartName="/docProps/custom.xml" ContentType="application/vnd.openxmlformats-officedocument.custom-properties+xml"/>
                    </Types>
                    """),
                ("_rels/.rels",
                    $"""
                     <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
                     <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                       <Relationship Id="rId1" Type="{types}/relationships/officeDocument" Target="word/document.xml"/>
                       <Relationship Id="rId2" Type="{types}/relationships/extendedProperties" Target="docProps/app.xml"/>
                       <Relationship Id="rId3" Type="{types}/relationships/customProperties" Target="docProps/custom.xml"/>
                     </Relationships>
                     """),
                ("word/document.xml", $"""<w:document xmlns:w="{strictWordNs}"><w:body><w:p/></w:body></w:document>"""),
                ("docProps/app.xml", $"""<Properties xmlns="{types}/extendedProperties"><Company>Papyrine</Company></Properties>"""),
                ("docProps/custom.xml", $$"""<Properties xmlns="{{types}}/customProperties" xmlns:vt="{{types}}/docPropsVTypes"><property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="2" name="Client"><vt:lpwstr>Morph</vt:lpwstr></property></Properties>""")));

        await using var normalized = StrictToTransitional.Normalize(input);
        using var document = WordprocessingDocument.Open(normalized, false);

        await Assert.That(document.ExtendedFilePropertiesPart?.Properties?.Company?.Text).IsEqualTo("Papyrine");
        await Assert.That(document.CustomFilePropertiesPart?.Properties?.InnerText).IsEqualTo("Morph");
    }

    // Word writes a Strict file's shapes in the drawing's own namespace, where a Transitional one has Word
    // 2010's, a text box's content in a third, and every percentage with its sign. Left so, the shapes were
    // unknown elements and the document lost them.
    [Test]
    public async Task Shapes_and_percentages_are_read()
    {
        const string group =
            """
            <w:p><w:r><w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="2" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">
            <wp:simplePos x="0" y="0"/>
            <mc:AlternateContent><mc:Choice Requires="wp14"><wp:positionH relativeFrom="page"><wp14:pctPosHOffset>50000</wp14:pctPosHOffset></wp:positionH></mc:Choice><mc:Fallback><wp:positionH relativeFrom="page"><wp:posOffset>100000</wp:posOffset></wp:positionH></mc:Fallback></mc:AlternateContent>
            <wp:positionV relativeFrom="page"><wp:posOffset>2000000</wp:posOffset></wp:positionV>
            <wp:extent cx="2000000" cy="1000000"/><wp:wrapNone/><wp:docPr id="1" name="50%"/><wp:cNvGraphicFramePr/>
            <a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup"><wpg:wgp><wpg:cNvGrpSpPr/>
            <wpg:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="2000000" cy="1000000"/><a:chOff x="0" y="0"/><a:chExt cx="2000000" cy="1000000"/></a:xfrm></wpg:grpSpPr>
            <wps:wsp><wps:cNvPr id="2" name="Box"/><wps:cNvSpPr/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1000000" cy="1000000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
            <a:solidFill><a:srgbClr val="4472C4"><a:lumMod val="50000"/></a:srgbClr></a:solidFill></wps:spPr>
            <wps:txbx><w:txbxContent><w:p><w:r><w:t>In the box</w:t></w:r></w:p></w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp>
            <wpg:grpSp><wpg:cNvPr id="3" name="Inner"/><wpg:cNvGrpSpPr/><wpg:grpSpPr><a:xfrm><a:off x="1000000" y="0"/><a:ext cx="1000000" cy="1000000"/><a:chOff x="0" y="0"/><a:chExt cx="1000000" cy="1000000"/></a:xfrm></wpg:grpSpPr>
            <wps:wsp><wps:cNvSpPr/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="500000" cy="500000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></wps:spPr><wps:bodyPr/></wps:wsp></wpg:grpSp>
            </wpg:wgp></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r></w:p>
            """;

        var transitional = RawDocx.Build(group);
        var strict = AsStrict(
            transitional,
            ("<wps:", "<wp:"), ("</wps:", "</wp:"),
            ("<wpg:", "<wp:"), ("</wpg:", "</wp:"),
            ("w:txbxContent>", "wne:txbxContent>"),
            ("50000<", "50%<"), ("\"50000\"", "\"50%\""));

        var pages = Pdf(transitional);

        await Assert.That(Pdf(strict)).IsEquivalentTo(pages);
        await Assert.That(Pdf(RawDocx.Build("<w:p/>")).SequenceEqual(pages)).IsFalse();
        await Assert.That(ReadXmlEntries(ReadAll(StrictToTransitional.Normalize(new MemoryStream(strict)))).Single(_ => _.name == "word/document.xml").text).Contains("name=\"50%\"");
    }

    // The names Word 16 gives a cell's text direction in a Strict file
    [Test]
    [Arguments("btLr", "lr")]
    [Arguments("tbRl", "rl")]
    [Arguments("lrTb", "tb")]
    public async Task A_cells_text_direction_is_read(string transitionalName, string strictName)
    {
        var transitional = RawDocx.Build(
            $"""<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:trPr><w:trHeight w:val="2000"/></w:trPr><w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/><w:textDirection w:val="{transitionalName}"/></w:tcPr><w:p><w:r><w:t>Turned</w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:p/>""");

        await Assert.That(Pdf(AsStrict(transitional, ($"\"{transitionalName}\"", $"\"{strictName}\"")))).IsEquivalentTo(Pdf(transitional));
    }

    static byte[] Pdf(byte[] docx)
    {
        using var stream = new MemoryStream(docx);
        return PdfDocumentConverter.ConvertToPdf(
            stream,
            new()
            {
                FontDirectory = ProjectFonts.Directory
            });
    }

    // A Transitional package in the Strict namespaces, with the given markup replaced in its document
    static byte[] AsStrict(byte[] docx, params (string Old, string New)[] replacements)
    {
        var buffer = new MemoryStream();
        buffer.Write(docx);
        using (var zip = new ZipArchive(buffer, ZipArchiveMode.Update, leaveOpen: true))
        {
            foreach (var entry in zip.Entries.Where(_ => _.Name.EndsWith(".rels") || _.Name == "document.xml"))
            {
                string content;
                using (var reader = new StreamReader(entry.Open()))
                {
                    content = reader.ReadToEnd();
                }

                content = content
                    .Replace("http://schemas.openxmlformats.org/wordprocessingml/2006/main", strictWordNs)
                    .Replace("http://schemas.openxmlformats.org/drawingml/2006/", "http://purl.oclc.org/ooxml/drawingml/")
                    .Replace("http://schemas.openxmlformats.org/officeDocument/2006/relationships", "http://purl.oclc.org/ooxml/officeDocument/relationships");
                foreach (var (old, replacement) in replacements)
                {
                    content = content.Replace(old, replacement);
                }

                using var stream = entry.Open();
                stream.SetLength(0);
                using var writer = new StreamWriter(stream);
                writer.Write(content);
            }
        }

        return buffer.ToArray();
    }

    // A minimal single-paragraph package. Content types and the packaging-relationship namespace are
    // shared between Strict and Transitional, so they carry no Strict marker and must round-trip
    // untouched; only the word namespace and the relationship type differ between the two flavours.
    static byte[] BuildDocx(string wordNs, string relType, string text) =>
        BuildZip(
            ("[Content_Types].xml",
                """
                <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
                <Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
                  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
                  <Default Extension="xml" ContentType="application/xml"/>
                  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
                </Types>
                """),
            ("_rels/.rels",
                $"""
                 <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
                 <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                   <Relationship Id="rId1" Type="{relType}" Target="word/document.xml"/>
                 </Relationships>
                 """),
            ("word/document.xml",
                $"""
                 <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
                 <w:document xmlns:w="{wordNs}">
                   <w:body>
                     <w:p><w:r><w:t>{text}</w:t></w:r></w:p>
                   </w:body>
                 </w:document>
                 """));

    static byte[] BuildZip(params (string name, string content)[] entries)
    {
        var buffer = new MemoryStream();
        using (var zip = new ZipArchive(buffer, ZipArchiveMode.Create, leaveOpen: true))
        {
            foreach (var (name, content) in entries)
            {
                using var stream = zip.CreateEntry(name).Open();
                using var writer = new StreamWriter(stream);
                writer.Write(content);
            }
        }

        return buffer.ToArray();
    }

    static IEnumerable<(string name, string text)> ReadXmlEntries(byte[] docx)
    {
        using var zip = new ZipArchive(new MemoryStream(docx), ZipArchiveMode.Read);
        foreach (var entry in zip.Entries)
        {
            if (entry.FullName.EndsWith(".xml", StringComparison.OrdinalIgnoreCase) ||
                entry.FullName.EndsWith(".rels", StringComparison.OrdinalIgnoreCase))
            {
                using var reader = new StreamReader(entry.Open());
                yield return (entry.FullName, reader.ReadToEnd());
            }
        }
    }

    static byte[] ReadAll(Stream stream)
    {
        stream.Position = 0;
        using var copy = new MemoryStream();
        stream.CopyTo(copy);
        return copy.ToArray();
    }
}
