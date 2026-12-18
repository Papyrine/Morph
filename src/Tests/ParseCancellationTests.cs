/// <summary>
/// A Word document's parse checks its cancellation before it starts, every 4096 paragraphs of its first
/// pass over the body's XML (BodyOutline), and then at each element of the body, each paragraph in it and
/// each row of a table, so a long document stops part way through being read rather than once it has been.
/// Each conversion that takes a cancellation hands it to the parse.
/// </summary>
public class ParseCancellationTests
{
    internal static Cancel Cancelled()
    {
        using var source = new CancelSource();
        source.Cancel();
        return source.Token;
    }

    [Test]
    public async Task A_cancelled_parse_reads_nothing()
    {
        using var stream = new WatchedStream(Package(TextParagraphs(10)));

        await Assert.That(() => new WordDocument(stream, null, Cancelled()))
            .Throws<OperationCanceledException>();
        await Assert.That(stream.Reads).IsEqualTo(0);
    }

    [Test]
    [Arguments("word-document")]
    [Arguments("html")]
    [Arguments("html-stream")]
    [Arguments("markdown")]
    [Arguments("markdown-stream")]
    [Arguments("pdf")]
    [Arguments("images")]
    [Arguments("image-files")]
    public async Task A_conversion_cancelled_as_its_package_is_read_stops_in_the_parse(string conversion)
    {
        // Cancelled once the parse has started, by its first read of the package: a conversion whose
        // parse did not have the cancellation would read the whole document and stop after it, in the
        // export or the layout.
        using var source = new CancelSource();
        using var stream = new WatchedStream(Package(TextParagraphs(10)))
        {
            AfterRead = source.Cancel
        };

        var exception = await Assert.That(() => ConvertWith(conversion, stream, source.Token))
            .Throws<OperationCanceledException>();
        await Assert.That(exception!.StackTrace).Contains(nameof(DocumentParser));
    }

    static void ConvertWith(string conversion, Stream docx, Cancel cancel)
    {
        switch (conversion)
        {
            case "word-document":
                _ = new WordDocument(docx, null, cancel);
                break;
            case "html":
                DocumentConverter.ConvertToHtml(docx, cancel: cancel);
                break;
            case "html-stream":
                DocumentConverter.ConvertToHtml(docx, Stream.Null, cancel: cancel);
                break;
            case "markdown":
                DocumentConverter.ConvertToMarkdown(docx, cancel: cancel);
                break;
            case "markdown-stream":
                DocumentConverter.ConvertToMarkdown(docx, Stream.Null, cancel: cancel);
                break;
            case "pdf":
                PdfDocumentConverter.ConvertToPdf(docx, null, cancel);
                break;
            case "images":
                new SkiaDocumentConverter().ConvertToImageData(docx, cancel: cancel);
                break;
            case "image-files":
                // Stopped in the parse, before any page is written or the directory made
                new SkiaDocumentConverter().ConvertToImages(docx, Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString()), cancel: cancel);
                break;
            default:
                throw new ArgumentException(conversion);
        }
    }

    // Parsed from a package held open for editing, as the editor's is, whose parts are read from the
    // stream as they are opened rather than all as the package opens: the parse reads the picture's
    // bytes as it reaches the picture, and that read cancels it.
    [Test]
    public async Task A_parse_cancelled_part_way_through_the_body_stops_at_the_next_element()
    {
        var (package, picture) = PackageWithPicture(pictureParagraph + TextParagraphs(1_000));

        await Assert.That(() => ParseBorrowed(package, picture))
            .Throws<OperationCanceledException>();
    }

    [Test]
    public async Task A_parse_cancelled_part_way_through_a_table_stops_at_the_next_row()
    {
        var rows = string.Concat(
            Enumerable.Range(0, 1_000)
                .Select(_ => $"<w:tr><w:tc><w:tcPr><w:tcW w:w=\"2000\" w:type=\"dxa\"/></w:tcPr>{(_ == 0 ? pictureParagraph : TextParagraphs(1))}</w:tc></w:tr>"));
        // The table is the body's last element, with no section properties after it, so the only
        // check left once the picture is read is the one before each row.
        var (package, picture) = PackageWithPicture($"<w:tbl><w:tblGrid><w:gridCol w:w=\"2000\"/></w:tblGrid>{rows}</w:tbl>");

        await Assert.That(() => ParseBorrowed(package, picture))
            .Throws<OperationCanceledException>();
    }

    static ParsedDocument ParseBorrowed(byte[] package, long picture)
    {
        using var source = new CancelSource();
        using var stream = new WatchedStream(package);
        stream.CancelOnReading(picture, source);
        using var document = WordprocessingDocument.Open(
            stream,
            true,
            new()
            {
                AutoSave = false
            });
        return DocumentConverter.Parse(document, null, cancel: source.Token);
    }

    // Loading the body's XML is the SDK's, which nothing stops part way, so a parse cancelled before it
    // starts leaves the body unloaded.
    [Test]
    public async Task A_cancelled_parse_does_not_load_the_body()
    {
        using var stream = new MemoryStream(Package(TextParagraphs(10)));
        using var document = WordprocessingDocument.Open(stream, false);

        await Assert.That(() => DocumentConverter.Parse(document, null, cancel: Cancelled()))
            .Throws<OperationCanceledException>();
        await Assert.That(document.MainDocumentPart!.IsRootElementLoaded).IsFalse();
    }

    [Test]
    public async Task The_body_scan_checks_at_each_paragraph()
    {
        using var stream = new MemoryStream(Package(TextParagraphs(3)));
        using var document = WordprocessingDocument.Open(stream, false);
        var body = document.MainDocumentPart!.Document!.Body!;

        await Assert.That(() => new BodyScan(Cancelled()).Read(body.FirstChild!))
            .Throws<OperationCanceledException>();
    }

    [Test]
    public async Task The_outline_checks_every_4096_paragraphs()
    {
        await Assert.That(() => ReadOutline(4095)).ThrowsNothing();
        await Assert.That(() => ReadOutline(4096))
            .Throws<OperationCanceledException>();

        static void ReadOutline(int paragraphs)
        {
            using var stream = new MemoryStream(Package(TextParagraphs(paragraphs)));
            using var document = WordprocessingDocument.Open(stream, false);
            using var loader = new PartLoader();
            BodyOutline.Read(document.MainDocumentPart!, loader, Cancelled());
        }
    }

    [Test]
    public async Task An_uncancelled_parse_reads_the_whole_document()
    {
        using var source = new CancelSource();
        using var stream = new MemoryStream(PackageWithPicture(pictureParagraph + TextParagraphs(3)).Package);

        var markdown = new WordDocument(stream, null, source.Token)
            .ExportToMarkdown(
                new()
                {
                    ImageHandler = _ => "picture.png"
                });

        await Assert.That(markdown).Contains("picture.png");
        await Assert.That(markdown).Contains("Paragraph 2:");
    }

    // Paragraphs of text no two alike, so the body's XML compresses no smaller than its text.
    static string TextParagraphs(int count)
    {
        var random = new Random(count);
        return string.Concat(
            Enumerable.Range(0, count)
                .Select(_ => $"<w:p><w:r><w:t>Paragraph {_}: {random.Next():x8} {random.Next():x8}.</w:t></w:r></w:p>"));
    }

    const string pictureParagraph =
        """
        <w:p><w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0">
        <wp:extent cx="91440" cy="91440"/><wp:docPr id="1" name="Picture 1"/>
        <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">
        <pic:pic>
        <pic:nvPicPr><pic:cNvPr id="1" name="picture.png"/><pic:cNvPicPr/></pic:nvPicPr>
        <pic:blipFill><a:blip r:embed="rIdPicture"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>
        <pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="91440" cy="91440"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>
        </pic:pic>
        </a:graphicData></a:graphic>
        </wp:inline></w:drawing></w:r></w:p>
        """;

    static byte[] Package(string body) =>
        Zip(Parts(body, picture: null));

    // A package whose body shows a picture: a one pixel PNG with 64 KB of noise after its end, which
    // a reader ignores. The noise is stored uncompressed, so it is found in the package as it is, and
    // where says when the parse reads the picture.
    static (byte[] Package, long Picture) PackageWithPicture(string body)
    {
        var noise = new byte[64 * 1024];
        new Random(1).NextBytes(noise);
        var picture = Convert.FromBase64String("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==")
            .Concat(noise)
            .ToArray();
        var package = Zip(Parts(body, picture));
        var at = package.AsSpan().IndexOf(noise.AsSpan(0, 64));
        if (at < 0)
        {
            throw new InvalidOperationException("The picture's noise is not in the package as it is.");
        }

        return (package, at);
    }

    static IEnumerable<(string Name, byte[] Content, CompressionLevel Compression)> Parts(string body, byte[]? picture)
    {
        const string relationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        yield return Xml(
            "[Content_Types].xml",
            """
            <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
            <Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
            <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
            <Default Extension="xml" ContentType="application/xml"/>
            <Default Extension="png" ContentType="image/png"/>
            <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
            </Types>
            """);
        yield return Xml(
            "_rels/.rels",
            $"""
             <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
             <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
             <Relationship Id="rIdDocument" Type="{relationships}/officeDocument" Target="word/document.xml"/>
             </Relationships>
             """);
        yield return Xml(
            "word/document.xml",
            $"""
             <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
             <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
                         xmlns:r="{relationships}"
                         xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
                         xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
                         xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">
             <w:body>{body}</w:body>
             </w:document>
             """);
        if (picture == null)
        {
            yield break;
        }

        yield return Xml(
            "word/_rels/document.xml.rels",
            $"""
             <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
             <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
             <Relationship Id="rIdPicture" Type="{relationships}/image" Target="media/picture.png"/>
             </Relationships>
             """);
        yield return ("word/media/picture.png", picture, CompressionLevel.NoCompression);
    }

    internal static (string Name, byte[] Content, CompressionLevel Compression) Xml(string name, string content) =>
        (name, Encoding.UTF8.GetBytes(content), CompressionLevel.Optimal);

    // A part stored as it is rather than compressed, so text in it is found in the package
    internal static (string Name, byte[] Content, CompressionLevel Compression) StoredXml(string name, string content) =>
        (name, Encoding.UTF8.GetBytes(content), CompressionLevel.NoCompression);

    // 64 KB of hex for an XML comment in a part stored as it is: where it is in the package says when
    // the part is read.
    internal static string Noise(int seed)
    {
        var bytes = new byte[32 * 1024];
        new Random(seed).NextBytes(bytes);
        return Convert.ToHexString(bytes);
    }

    internal static long Offset(byte[] package, string noise)
    {
        var at = package.AsSpan().IndexOf(Encoding.UTF8.GetBytes(noise[..64]));
        if (at < 0)
        {
            throw new InvalidOperationException("The noise is not in the package as it is.");
        }

        return at;
    }

    internal static byte[] Zip(IEnumerable<(string Name, byte[] Content, CompressionLevel Compression)> parts)
    {
        var buffer = new MemoryStream();
        using (var zip = new ZipArchive(buffer, ZipArchiveMode.Create, leaveOpen: true))
        {
            foreach (var (name, content, compression) in parts)
            {
                using var stream = zip.CreateEntry(name, compression).Open();
                stream.Write(content);
            }
        }

        return buffer.ToArray();
    }

    // A package's bytes, counting the reads made of them and what each took, with a callback after
    // each read. It can be written, and grow, as a package held open for editing writes itself back
    // when it closes.
    internal sealed class WatchedStream : MemoryStream
    {
        public WatchedStream(byte[] bytes)
        {
            Write(bytes);
            Position = 0;
        }

        public int Reads { get; private set; }

        public long BytesRead { get; private set; }

        public long LastReadStart { get; private set; }

        public long LastReadEnd { get; private set; }

        public Action? AfterRead { get; set; }

        // Cancels the source once a read takes in the byte at offset
        public void CancelOnReading(long offset, CancelSource source) =>
            AfterRead = () =>
            {
                if (LastReadStart <= offset &&
                    offset < LastReadEnd)
                {
                    source.Cancel();
                }
            };

        public override int Read(byte[] buffer, int offset, int count)
        {
            var start = Position;
            return Watch(start, base.Read(buffer, offset, count));
        }

        public override int Read(Span<byte> buffer)
        {
            var start = Position;
            return Watch(start, base.Read(buffer));
        }

        public override int ReadByte()
        {
            var start = Position;
            var value = base.ReadByte();
            Watch(start, value < 0 ? 0 : 1);
            return value;
        }

        int Watch(long start, int read)
        {
            Reads++;
            BytesRead += read;
            LastReadStart = start;
            LastReadEnd = start + read;
            AfterRead?.Invoke();
            return read;
        }
    }
}
