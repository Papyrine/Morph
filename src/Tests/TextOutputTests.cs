/// <summary>
/// The HTML and Markdown overloads that write a file or a stream hand the export on as it is written
/// rather than building it as a string, and write the same text the string overloads return, in
/// UTF-8 with no byte order mark. A file the export fails or is cancelled part way through is deleted.
/// </summary>
public class TextOutputTests
{
    static string word = ProjectFiles.ProjectDirectory + "Inputs" + "word" + "brochures" + "06" + "input.docx";
    static string excel = ProjectFiles.ProjectDirectory + "Inputs" + "excel" + "inventory-list-accessibility-guide" + "input.xlsx";
    static string powerPoint = ProjectFiles.ProjectDirectory + "Inputs" + "powerpoint" + "lines" + "input.pptx";
    static string html = "<h1>Title</h1><p>A paragraph with <b>bold</b> text.</p><ul><li>One</li><li>Two</li></ul>";

    // A document long enough that the export hands its text on many times: paragraphs that each
    // cite a footnote, a long list and a long table, then the notes, which pass TextOutput.SpillAt
    // themselves.
    static ParsedDocument Long()
    {
        List<DocumentElement> elements = [];
        List<Footnote> footnotes = [];
        for (var index = 1; index <= 600; index++)
        {
            var id = index.ToString(CultureInfo.InvariantCulture);
            elements.Add(Para(TextRun($"Paragraph {index}, long enough to fill a line or so of the page it is on."), FootnoteRef(id)));
            footnotes.Add(
                new()
                {
                    Id = id,
                    Text = $"Note {index}.",
                    Elements =
                    [
                        Para(TextRun($"Note {index}, its first paragraph.")),
                        Para(TextRun($"Note {index}, its second paragraph."))
                    ]
                });
        }

        for (var index = 1; index <= 6000; index++)
        {
            elements.Add(ListItem("•", 36, $"Item {index}"));
        }

        elements.Add(Para(TextRun("Between the list and the table.")));
        elements.Add(Table([Row(true, "Name", "Value"), .. Enumerable.Range(1, 6000).Select(_ => Row(false, $"Row {_}", $"{_ * 7}"))]));
        elements.Add(Para(TextRun("The end.")));
        return new()
        {
            PageSettings = new(),
            Elements = elements,
            Footnotes = footnotes
        };
    }

    // Writes to a file in a directory of its own, and returns what was written.
    static async Task<string> ToFile(Action<string> write)
    {
        var directory = Directory.CreateTempSubdirectory("morph-text-");

        try
        {
            var path = Path.Combine(directory.FullName, "output");
            write(path);
            return await Text(File.ReadAllBytes(path));
        }
        finally
        {
            directory.Delete(recursive: true);
        }
    }

    // Writes after a few bytes already in the stream, which have to stay ahead of the export.
    static async Task<string> ToStream(Action<Stream> write)
    {
        using var stream = new MemoryStream();
        stream.Write("lead"u8);
        write(stream);
        var written = stream.ToArray();
        await Assert.That(Encoding.ASCII.GetString(written, 0, 4)).IsEqualTo("lead");
        return await Text(written[4..]);
    }

    // What was written, as text: UTF-8, with no byte order mark.
    static async Task<string> Text(byte[] bytes)
    {
        await Assert.That(bytes.AsSpan().StartsWith((ReadOnlySpan<byte>) [0xEF, 0xBB, 0xBF])).IsFalse();
        return new UTF8Encoding(encoderShouldEmitUTF8Identifier: false, throwOnInvalidBytes: true).GetString(bytes);
    }

    static async Task IsSame(string actual, string expected)
    {
        await Assert.That(actual.Length).IsEqualTo(expected.Length);
        await Assert.That(string.Equals(actual, expected, StringComparison.Ordinal)).IsTrue();
    }

    // Each input is long enough that the export hands its text on more than once.
    static async Task<string> Spills(string expected)
    {
        await Assert.That(expected.Length).IsGreaterThan(TextOutput.SpillAt * 2);
        return expected;
    }

    [Test]
    public async Task A_long_markdown_export_writes_the_same_text_as_it_goes()
    {
        var document = Long();
        var expected = await Spills(MarkdownExporter.Export(document));

        using var output = new StringWriter();
        MarkdownExporter.Export(document, null, output, Cancel.None);

        await IsSame(output.ToString(), expected);
    }

    // The export hands its text on before the empty paragraph, which writes nothing, so the newlines
    // the document ends with are still there to trim when it ends.
    [Test]
    public async Task A_markdown_export_ends_on_one_newline_after_handing_its_text_on()
    {
        var document = Doc(Para(TextRun(new('x', TextOutput.SpillAt + 10))), Para());
        var expected = MarkdownExporter.Export(document);
        await Assert.That(expected.EndsWith("x\n", StringComparison.Ordinal)).IsTrue();

        using var output = new StringWriter();
        MarkdownExporter.Export(document, null, output, Cancel.None);

        await IsSame(output.ToString(), expected);
    }

    [Test]
    public async Task A_markdown_export_hands_its_text_on_before_it_ends()
    {
        var document = Long();
        await HandsOnBeforeItEnds(MarkdownExporter.Export(document), (output, cancel) => MarkdownExporter.Export(document, null, output, cancel));
    }

    // A document that is one long list, or one long table, is handed on between its items or rows.
    [Test]
    public async Task One_long_list_or_table_is_handed_on_before_it_ends()
    {
        var list = Doc([.. Enumerable.Range(1, 20000).Select(_ => ListItem("•", 36, $"Item {_}"))]);
        var table = Doc(Table([Row(true, "Name", "Value"), .. Enumerable.Range(1, 20000).Select(_ => Row(false, $"Row {_}", $"{_ * 7}"))]));
        foreach (var document in (ParsedDocument[]) [list, table])
        {
            await HandsOnBeforeItEnds(MarkdownExporter.Export(document), (output, cancel) => MarkdownExporter.Export(document, null, output, cancel));
            await HandsOnBeforeItEnds(HtmlExporter.Export(document), (output, cancel) => HtmlExporter.Export(document, null, output, cancel));
        }
    }

    // Cancels the export the first time it hands text on: by then it has handed on a part of the
    // document, as it is written, and not the whole of it.
    static async Task HandsOnBeforeItEnds(string whole, Action<TextWriter, Cancel> export)
    {
        using var source = new CancelSource();
        using var output = new CancelOnFirstWrite(source);
        await Assert.That(() => export(output, source.Token)).Throws<OperationCanceledException>();

        var written = output.ToString();
        await Assert.That(written.Length).IsGreaterThan(TextOutput.SpillAt / 2);
        await Assert.That(written.Length).IsLessThan(whole.Length / 2);
        await Assert.That(whole.StartsWith(written, StringComparison.Ordinal)).IsTrue();
    }

    [Test]
    public async Task A_word_conversion_writes_the_same_markdown_to_a_file_and_a_stream()
    {
        var expected = await Spills(DocumentConverter.ConvertToMarkdown(word));

        await IsSame(await ToFile(_ => DocumentConverter.ConvertToMarkdown(word, _)), expected);

        using var input = File.OpenRead(word);
        await IsSame(await ToStream(_ => DocumentConverter.ConvertToMarkdown(input, _)), expected);
    }

    [Test]
    public async Task A_word_document_writes_the_same_markdown_to_a_file_and_a_stream()
    {
        var document = new WordDocument(word);
        var expected = document.ExportToMarkdown();

        await IsSame(await ToFile(_ => document.ExportToMarkdown(_)), expected);
        await IsSame(await ToStream(_ => document.ExportToMarkdown(_)), expected);
    }

    [Test]
    public async Task An_excel_conversion_writes_the_same_markdown_to_a_file_and_a_stream()
    {
        var expected = await Spills(ExcelConverter.ConvertToMarkdown(excel));

        await IsSame(await ToFile(_ => ExcelConverter.ConvertToMarkdown(excel, _)), expected);

        using var input = File.OpenRead(excel);
        await IsSame(await ToStream(_ => ExcelConverter.ConvertToMarkdown(input, _)), expected);
    }

    [Test]
    public async Task An_excel_document_writes_the_same_markdown_to_a_file_and_a_stream()
    {
        var document = new ExcelDocument(excel);
        var expected = document.ExportToMarkdown();

        await IsSame(await ToFile(_ => document.ExportToMarkdown(_)), expected);
        await IsSame(await ToStream(_ => document.ExportToMarkdown(_)), expected);
    }

    [Test]
    public async Task A_powerpoint_conversion_writes_the_same_markdown_to_a_file_and_a_stream()
    {
        var expected = await Spills(PowerPointConverter.ConvertToMarkdown(powerPoint));

        await IsSame(await ToFile(_ => PowerPointConverter.ConvertToMarkdown(powerPoint, _)), expected);

        using var input = File.OpenRead(powerPoint);
        await IsSame(await ToStream(_ => PowerPointConverter.ConvertToMarkdown(input, _)), expected);
    }

    [Test]
    public async Task A_powerpoint_document_writes_the_same_markdown_to_a_file_and_a_stream()
    {
        var document = new PowerPointDocument(powerPoint);
        var expected = document.ExportToMarkdown();

        await IsSame(await ToFile(_ => document.ExportToMarkdown(_)), expected);
        await IsSame(await ToStream(_ => document.ExportToMarkdown(_)), expected);
    }

    [Test]
    public async Task An_html_document_writes_the_same_markdown_to_a_file_and_a_stream()
    {
        var document = await HtmlDocument.LoadAsync(html);
        var expected = document.ExportToMarkdown();

        await IsSame(await ToFile(_ => document.ExportToMarkdown(_)), expected);
        await IsSame(await ToStream(_ => document.ExportToMarkdown(_)), expected);
    }

    [Test]
    public async Task A_markdown_file_cancelled_part_way_is_deleted()
    {
        var directory = Directory.CreateTempSubdirectory("morph-text-");

        try
        {
            var converted = Path.Combine(directory.FullName, "converted.md");
            using (var source = new CancelSource())
            {
                await Assert.That(() => DocumentConverter.ConvertToMarkdown(word, converted, CancelAtFirstImage(source), source.Token)).Throws<OperationCanceledException>();
            }

            var exported = Path.Combine(directory.FullName, "exported.md");
            using (var source = new CancelSource())
            {
                await Assert.That(() => new WordDocument(word).ExportToMarkdown(exported, CancelAtFirstImage(source), source.Token)).Throws<OperationCanceledException>();
            }

            await Assert.That(File.Exists(converted)).IsFalse();
            await Assert.That(File.Exists(exported)).IsFalse();
        }
        finally
        {
            directory.Delete(recursive: true);
        }
    }

    // Cancels the export when it reaches its first picture, part way through the document.
    static MarkdownExportOptions CancelAtFirstImage(CancelSource source) =>
        new()
        {
            ImageHandler = _ =>
            {
                source.Cancel();
                return "picture.png";
            }
        };

    [Test]
    public async Task A_long_html_export_writes_the_same_text_as_it_goes()
    {
        var document = Long();
        var expected = await Spills(HtmlExporter.Export(document));

        using var output = new StringWriter();
        HtmlExporter.Export(document, null, output, Cancel.None);

        await IsSame(output.ToString(), expected);
    }

    [Test]
    public async Task A_long_html_fragment_writes_the_same_text_as_it_goes()
    {
        var document = Long();
        var options = new HtmlExportOptions
        {
            EmitDocument = false
        };
        var expected = await Spills(HtmlExporter.Export(document, options));

        using var output = new StringWriter();
        HtmlExporter.Export(document, options, output, Cancel.None);

        await IsSame(output.ToString(), expected);
    }

    // The notes alone pass TextOutput.SpillAt, and each one's back-link goes into its last paragraph
    // after the note is written.
    [Test]
    public async Task Footnotes_written_as_the_export_goes_keep_their_back_links()
    {
        var html = HtmlExporter.Export(Long());
        var notes = html[html.IndexOf("""<section class="footnotes">""", StringComparison.Ordinal)..];

        await Assert.That(notes.Length).IsGreaterThan(TextOutput.SpillAt);
        await Assert.That(notes).Contains("""Note 600, its second paragraph. <a href="#fnref-600">↩</a></p>""");
    }

    [Test]
    public async Task An_html_export_hands_its_text_on_before_it_ends()
    {
        var document = Long();
        await HandsOnBeforeItEnds(HtmlExporter.Export(document), (output, cancel) => HtmlExporter.Export(document, null, output, cancel));
    }

    // MaxOutputCharacters counts what the export has handed on as well as what it holds, so the
    // stream stops where the string does.
    [Test]
    public async Task A_markdown_export_stops_at_the_output_limit_as_it_goes()
    {
        var document = Long();
        List<ExportWarning> stringWarnings = [];
        List<ExportWarning> streamWarnings = [];
        var limit = TextOutput.SpillAt * 2;
        var expected = MarkdownExporter.Export(document, Limited(stringWarnings));
        await Assert.That(expected.Length).IsLessThan(MarkdownExporter.Export(document).Length);

        using var output = new StringWriter();
        MarkdownExporter.Export(document, Limited(streamWarnings), output, Cancel.None);

        await IsSame(output.ToString(), expected);
        await Assert.That(streamWarnings.Count(_ => _.Kind == WarningKind.LimitExceeded)).IsEqualTo(1);
        await Assert.That(stringWarnings.Count(_ => _.Kind == WarningKind.LimitExceeded)).IsEqualTo(1);

        MarkdownExportOptions Limited(List<ExportWarning> warnings) =>
            new()
            {
                MaxOutputCharacters = limit,
                OnWarning = warnings.Add
            };
    }

    [Test]
    public async Task An_html_export_stops_at_the_output_limit_as_it_goes()
    {
        var document = Long();
        List<ExportWarning> stringWarnings = [];
        List<ExportWarning> streamWarnings = [];
        var limit = TextOutput.SpillAt * 3;
        var expected = HtmlExporter.Export(document, Limited(stringWarnings));
        await Assert.That(expected.Length).IsLessThan(HtmlExporter.Export(document).Length);

        using var output = new StringWriter();
        HtmlExporter.Export(document, Limited(streamWarnings), output, Cancel.None);

        await IsSame(output.ToString(), expected);
        await Assert.That(streamWarnings.Count(_ => _.Kind == WarningKind.LimitExceeded)).IsEqualTo(1);
        await Assert.That(stringWarnings.Count(_ => _.Kind == WarningKind.LimitExceeded)).IsEqualTo(1);

        HtmlExportOptions Limited(List<ExportWarning> warnings) =>
            new()
            {
                MaxOutputCharacters = limit,
                OnWarning = warnings.Add
            };
    }

    [Test]
    public async Task A_word_conversion_writes_the_same_html_to_a_file_and_a_stream()
    {
        var expected = await Spills(DocumentConverter.ConvertToHtml(word));

        await IsSame(await ToFile(_ => DocumentConverter.ConvertToHtml(word, _)), expected);

        using var input = File.OpenRead(word);
        await IsSame(await ToStream(_ => DocumentConverter.ConvertToHtml(input, _)), expected);
    }

    [Test]
    public async Task A_word_document_writes_the_same_html_to_a_file_and_a_stream()
    {
        var document = new WordDocument(word);
        var expected = document.ExportToHtml();

        await IsSame(await ToFile(_ => document.ExportToHtml(_)), expected);
        await IsSame(await ToStream(_ => document.ExportToHtml(_)), expected);
    }

    [Test]
    public async Task An_excel_conversion_writes_the_same_html_to_a_file_and_a_stream()
    {
        var expected = await Spills(ExcelConverter.ConvertToHtml(excel));

        await IsSame(await ToFile(_ => ExcelConverter.ConvertToHtml(excel, _)), expected);

        using var input = File.OpenRead(excel);
        await IsSame(await ToStream(_ => ExcelConverter.ConvertToHtml(input, _)), expected);
    }

    [Test]
    public async Task An_excel_document_writes_the_same_html_to_a_file_and_a_stream()
    {
        var document = new ExcelDocument(excel);
        var expected = document.ExportToHtml();

        await IsSame(await ToFile(_ => document.ExportToHtml(_)), expected);
        await IsSame(await ToStream(_ => document.ExportToHtml(_)), expected);
    }

    [Test]
    public async Task A_powerpoint_conversion_writes_the_same_html_to_a_file_and_a_stream()
    {
        var expected = await Spills(PowerPointConverter.ConvertToHtml(powerPoint));

        await IsSame(await ToFile(_ => PowerPointConverter.ConvertToHtml(powerPoint, _)), expected);

        using var input = File.OpenRead(powerPoint);
        await IsSame(await ToStream(_ => PowerPointConverter.ConvertToHtml(input, _)), expected);
    }

    [Test]
    public async Task A_powerpoint_document_writes_the_same_html_to_a_file_and_a_stream()
    {
        var document = new PowerPointDocument(powerPoint);
        var expected = document.ExportToHtml();

        await IsSame(await ToFile(_ => document.ExportToHtml(_)), expected);
        await IsSame(await ToStream(_ => document.ExportToHtml(_)), expected);
    }

    [Test]
    public async Task An_html_document_writes_the_same_html_to_a_file_and_a_stream()
    {
        var document = await HtmlDocument.LoadAsync(html);
        var expected = document.ExportToHtml();

        await IsSame(await ToFile(_ => document.ExportToHtml(_)), expected);
        await IsSame(await ToStream(_ => document.ExportToHtml(_)), expected);
    }

    [Test]
    public async Task An_html_file_cancelled_part_way_is_deleted()
    {
        var directory = Directory.CreateTempSubdirectory("morph-text-");

        try
        {
            var converted = Path.Combine(directory.FullName, "converted.html");
            using (var source = new CancelSource())
            {
                await Assert.That(() => DocumentConverter.ConvertToHtml(word, converted, CancelAtFirstHtmlImage(source), source.Token)).Throws<OperationCanceledException>();
            }

            var exported = Path.Combine(directory.FullName, "exported.html");
            using (var source = new CancelSource())
            {
                await Assert.That(() => new WordDocument(word).ExportToHtml(exported, CancelAtFirstHtmlImage(source), source.Token)).Throws<OperationCanceledException>();
            }

            await Assert.That(File.Exists(converted)).IsFalse();
            await Assert.That(File.Exists(exported)).IsFalse();
        }
        finally
        {
            directory.Delete(recursive: true);
        }
    }

    static HtmlExportOptions CancelAtFirstHtmlImage(CancelSource source) =>
        new()
        {
            ImageHandler = _ =>
            {
                source.Cancel();
                return "picture.png";
            }
        };

    // Cancels the export the first time it is handed text, so what reached it shows how far the
    // export had got by then.
    sealed class CancelOnFirstWrite(CancelSource source) : StringWriter
    {
        public override void Write(ReadOnlySpan<char> buffer)
        {
            source.Cancel();
            base.Write(buffer);
        }
    }
}
