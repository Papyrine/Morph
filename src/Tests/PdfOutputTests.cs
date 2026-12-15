/// <summary>
/// The PDF overloads that write a file or a stream write it straight from Krilla's buffer rather than
/// through a byte array, and write the same bytes the byte array overloads return. A file is created
/// only once the PDF is complete, so a conversion that fails or is cancelled leaves none.
/// </summary>
public class PdfOutputTests
{
    static string fonts = (ProjectFiles.ProjectDirectory + ".." + "Fonts").FullPath;

    static string word = ProjectFiles.ProjectDirectory + "Inputs" + "word" + "business-plans" + "12" + "input.docx";
    static string excel = ProjectFiles.ProjectDirectory + "Inputs" + "excel" + "personal-budget" + "input.xlsx";
    static string email = ProjectFiles.ProjectDirectory + "SpecTests" + "Email" + "quarterly-review.eml";

    static string PowerPoint() =>
        Directory.GetFiles(ProjectFiles.ProjectDirectory + "Inputs" + "powerpoint", "input.pptx", SearchOption.AllDirectories).Order().First();

    static PdfExportOptions Options() =>
        new()
        {
            FontDirectory = fonts
        };

    // Writes to a file in a directory of its own, and returns what was written.
    static byte[] ToFile(Action<string> write)
    {
        var directory = Directory.CreateTempSubdirectory("morph-pdf-");

        try
        {
            var path = Path.Combine(directory.FullName, "output.pdf");
            write(path);
            return File.ReadAllBytes(path);
        }
        finally
        {
            directory.Delete(recursive: true);
        }
    }

    // Writes after a few bytes already in the stream, which have to stay ahead of the PDF.
    static async Task<byte[]> ToStream(Action<Stream> write)
    {
        using var stream = new MemoryStream();
        stream.Write("lead"u8);
        write(stream);
        var written = stream.ToArray();
        await Assert.That(Encoding.ASCII.GetString(written, 0, 4)).IsEqualTo("lead");
        return written[4..];
    }

    static async Task IsSame(byte[] actual, byte[] expected)
    {
        await Assert.That(Encoding.ASCII.GetString(expected, 0, 5)).IsEqualTo("%PDF-");
        await Assert.That(actual.Length).IsEqualTo(expected.Length);
        await Assert.That(actual.AsSpan().SequenceEqual(expected)).IsTrue();
    }

    [Test]
    public async Task A_word_conversion_writes_the_same_pdf_to_a_file_and_a_stream()
    {
        var expected = PdfDocumentConverter.ConvertToPdf(word, Options());

        await IsSame(ToFile(_ => PdfDocumentConverter.ConvertToPdf(word, _, Options())), expected);

        using var input = File.OpenRead(word);
        await IsSame(await ToStream(_ => PdfDocumentConverter.ConvertToPdf(input, _, Options())), expected);
    }

    [Test]
    public async Task A_word_document_writes_the_same_pdf_to_a_file_and_a_stream()
    {
        var document = new WordDocument(word);
        var expected = document.ExportToPdf(Options());

        await IsSame(ToFile(_ => document.ExportToPdf(_, Options())), expected);
        await IsSame(await ToStream(_ => document.ExportToPdf(_, Options())), expected);
    }

    [Test]
    public async Task An_excel_conversion_writes_the_same_pdf_to_a_file_and_a_stream()
    {
        var expected = PdfExcelConverter.ConvertToPdf(excel, Options());

        await IsSame(ToFile(_ => PdfExcelConverter.ConvertToPdf(excel, _, Options())), expected);

        using var input = File.OpenRead(excel);
        await IsSame(await ToStream(_ => PdfExcelConverter.ConvertToPdf(input, _, Options())), expected);
    }

    [Test]
    public async Task An_excel_document_writes_the_same_pdf_to_a_file_and_a_stream()
    {
        var document = new ExcelDocument(excel, fontDirectory: fonts);
        var expected = document.ExportToPdf(Options());

        await IsSame(ToFile(_ => document.ExportToPdf(_, Options())), expected);
        await IsSame(await ToStream(_ => document.ExportToPdf(_, Options())), expected);
    }

    [Test]
    public async Task A_powerpoint_conversion_writes_the_same_pdf_to_a_file_and_a_stream()
    {
        var deck = PowerPoint();
        var expected = PdfPowerPointConverter.ConvertToPdf(deck, Options());

        await IsSame(ToFile(_ => PdfPowerPointConverter.ConvertToPdf(deck, _, Options())), expected);

        using var input = File.OpenRead(deck);
        await IsSame(await ToStream(_ => PdfPowerPointConverter.ConvertToPdf(input, _, Options())), expected);
    }

    [Test]
    public async Task A_powerpoint_document_writes_the_same_pdf_to_a_file_and_a_stream()
    {
        var document = new PowerPointDocument(PowerPoint());
        var expected = document.ExportToPdf(Options());

        await IsSame(ToFile(_ => document.ExportToPdf(_, Options())), expected);
        await IsSame(await ToStream(_ => document.ExportToPdf(_, Options())), expected);
    }

    [Test]
    public async Task An_html_document_writes_the_same_pdf_to_a_file_and_a_stream()
    {
        var document = await HtmlDocument.LoadAsync("<h1>Hello</h1><p>World</p>");
        var expected = document.ExportToPdf(Options());

        await IsSame(ToFile(_ => document.ExportToPdf(_, Options())), expected);
        await IsSame(await ToStream(_ => document.ExportToPdf(_, Options())), expected);
    }

    [Test]
    public async Task An_email_conversion_writes_the_same_pdf_to_a_stream()
    {
        var expected = PdfEmailConverter.ConvertToPdf(email, Options());

        using var input = File.OpenRead(email);
        await IsSame(await ToStream(_ => PdfEmailConverter.ConvertToPdf(input, _, Options())), expected);
    }

    // Over a megabyte of PDF, so it reaches the stream in several writes, none larger than the piece
    // Krilla writes at once, where a PDF taken as a byte array first would come in one.
    [Test]
    public async Task A_large_pdf_reaches_the_stream_a_piece_at_a_time()
    {
        using var input = File.OpenRead(ProjectFiles.ProjectDirectory + "Inputs" + "word" + "brochures" + "06" + "input.docx");
        using var stream = new RecordingStream();

        PdfDocumentConverter.ConvertToPdf(input, stream, Options());

        await Assert.That(stream.Length).IsGreaterThan(1 << 20);
        await Assert.That(stream.Writes.Count).IsGreaterThan(1);
        await Assert.That(stream.Writes.Max()).IsLessThanOrEqualTo(1 << 20);
    }

    class RecordingStream : MemoryStream
    {
        public List<int> Writes { get; } = [];

        public override void Write(byte[] buffer, int offset, int count)
        {
            Writes.Add(count);
            base.Write(buffer, offset, count);
        }

        public override void Write(ReadOnlySpan<byte> buffer)
        {
            Writes.Add(buffer.Length);
            base.Write(buffer);
        }
    }

    [Test]
    public async Task A_conversion_cancelled_while_painting_leaves_no_file()
    {
        var directory = Directory.CreateTempSubdirectory("morph-pdf-");

        try
        {
            var path = Path.Combine(directory.FullName, "output.pdf");

            using (var source = new CancelSource())
            {
                await Assert.That(() => PdfDocumentConverter.ConvertToPdf(word, path, CancelWhilePainting(source), source.Token))
                    .Throws<OperationCanceledException>();
                await Assert.That(File.Exists(path)).IsFalse();
            }

            var document = new WordDocument(word);

            using (var source = new CancelSource())
            {
                await Assert.That(() => document.ExportToPdf(path, CancelWhilePainting(source), source.Token))
                    .Throws<OperationCanceledException>();
                await Assert.That(File.Exists(path)).IsFalse();
            }
        }
        finally
        {
            directory.Delete(recursive: true);
        }
    }

    // Cancels once the first page is drawn: past the layout, with the PDF under way.
    static PdfExportOptions CancelWhilePainting(CancelSource source) =>
        Options() with
        {
            OnProgress = _ =>
            {
                if (_.Stage == ExportStage.Paint)
                {
                    source.Cancel();
                }
            }
        };
}
