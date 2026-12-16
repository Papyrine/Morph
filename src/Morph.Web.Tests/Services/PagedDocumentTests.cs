// The viewer lays a document out once and paints pages one at a time, at whatever resolution the zoom asks
// for. Every page must come out exactly as the one-shot converter paints it, whichever order and
// resolutions the pages are asked for in.

public class PagedDocumentTests
{
    [Test]
    [MethodDataSource(typeof(Sample), nameof(Sample.Formats))]
    public async Task RenderPage_IsByteIdenticalToTheConverter(InputFormat source)
    {
        var expected = ConversionService.RenderPngPages(
            Sample.BytesFor(source),
            source,
            new()
            {
                Dpi = 96
            },
            Sample.FontDirectory);

        using var document = PagedDocument.Open(Sample.BytesFor(source), source, Sample.FontDirectory);

        await Assert.That(document.PageCount).IsEqualTo(expected.Count);
        for (var index = 0; index < document.PageCount; index++)
        {
            await Assert.That(document.RenderPage(index, 96).AsSpan().SequenceEqual(expected[index])).IsTrue();
        }
    }

    // A floating picture is found on its page by its image's array, and named by the place of its
    // drawing that the parser noted.
    [Test]
    public async Task Pictures_AreTheFloatingOnes_WithTheirPlaces()
    {
        var options = new EditOptions("Ann", DateTimeOffset.UnixEpoch, Track: false);
        var pixel = Convert.FromBase64String("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==");
        var pictured = DocumentEditor.InsertPicture(EditFixtures.Paragraphs, 0, 6, new(pixel, "image/png", 100, 50), options).Document;
        var floating = DocumentEditor.SetPictureWrap(pictured, 0, 6, PictureWrap.Square, options);

        using var document = PagedDocument.Open(floating, InputFormat.Docx, Sample.FontDirectory, traceSources: true);
        var pictures = document.Pictures(0, DocumentOutline.Read(floating));

        await Assert.That(pictures).Count().IsEqualTo(1);
        var picture = pictures[0];
        await Assert.That((picture.Paragraph, picture.Offset)).IsEqualTo((0, 6));
        await Assert.That((picture.Width, picture.Height)).IsEqualTo((100f, 50f));
        await Assert.That(picture.Behind).IsFalse();
    }

    // A picture behind the text says so, so that a click on the text over it opens the text.
    [Test]
    public async Task Pictures_SayWhichAreBehindTheText()
    {
        var options = new EditOptions("Ann", DateTimeOffset.UnixEpoch, Track: false);
        var pixel = Convert.FromBase64String("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==");
        var pictured = DocumentEditor.InsertPicture(EditFixtures.Paragraphs, 0, 6, new(pixel, "image/png", 100, 50), options).Document;
        var behind = DocumentEditor.SetPictureWrap(pictured, 0, 6, PictureWrap.BehindText, options);

        using var document = PagedDocument.Open(behind, InputFormat.Docx, Sample.FontDirectory, traceSources: true);
        var pictures = document.Pictures(0, DocumentOutline.Read(behind));

        await Assert.That(pictures).Count().IsEqualTo(1);
        await Assert.That(pictures[0].Behind).IsTrue();
    }

    // Where the document's pictures came from is read once, by whichever page asks first, and every
    // page is then given its own and no other's.
    [Test]
    public async Task Pictures_AreEachPagesOwn()
    {
        var options = new EditOptions("Ann", DateTimeOffset.UnixEpoch, Track: false);
        var pixel = Convert.FromBase64String("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==");
        var twoPages = EditFixtures.Build(
            EditFixtures.P("", EditFixtures.R("On the first page.")) +
            EditFixtures.P("", "<w:r><w:br w:type=\"page\"/></w:r>") +
            EditFixtures.P("", EditFixtures.R("On the second page.")));
        var pictured = DocumentEditor.InsertPicture(twoPages, 2, 3, new(pixel, "image/png", 100, 50), options).Document;
        var floating = DocumentEditor.SetPictureWrap(pictured, 2, 3, PictureWrap.Square, options);

        using var document = PagedDocument.Open(floating, InputFormat.Docx, Sample.FontDirectory, traceSources: true);
        var outline = DocumentOutline.Read(floating);

        await Assert.That(document.PageCount).IsEqualTo(2);
        await Assert.That(document.Pictures(0, outline)).IsEmpty();
        await Assert.That(document.Pictures(1, outline).Select(_ => (_.Paragraph, _.Offset))).IsEquivalentTo([(2, 3)]);
        await Assert.That(document.Pictures(0, outline)).IsEmpty();
    }

    // The painter truncates the page's pixel size, as every Morph raster does.
    [Test]
    [MethodDataSource(typeof(Sample), nameof(Sample.Formats))]
    public async Task RenderPage_IsThePageSizeAtTheDpi(InputFormat source)
    {
        using var document = PagedDocument.Open(Sample.BytesFor(source), source, Sample.FontDirectory);

        var png = document.RenderPage(0, 150);

        await Assert.That(Width(png)).IsEqualTo((int) (document.WidthPoints(0) * 150 / 72.0));
        await Assert.That(Height(png)).IsEqualTo((int) (document.HeightPoints(0) * 150 / 72.0));
    }

    // Zooming and the thumbnail sidebar interleave resolutions; a context reused across pages and
    // resolutions (with its pictures released between pages) must not change a single pixel.
    [Test]
    public async Task InterleavedResolutions_RenderIdentically()
    {
        using var reference = PagedDocument.Open(Sample.DocxBytes, InputFormat.Docx, Sample.FontDirectory);
        var fresh = new Dictionary<(int Page, int Dpi), byte[]>();
        foreach (var dpi in new[]
                 {
                     96,
                     150,
                     36
                 })
        {
            for (var page = 0; page < reference.PageCount; page++)
            {
                using var single = PagedDocument.Open(Sample.DocxBytes, InputFormat.Docx, Sample.FontDirectory);
                fresh[(page, dpi)] = single.RenderPage(page, dpi);
            }
        }

        using var document = PagedDocument.Open(Sample.DocxBytes, InputFormat.Docx, Sample.FontDirectory);
        foreach (var (page, dpi) in new[]
                 {
                     (1, 150),
                     (0, 36),
                     (0, 96),
                     (1, 36),
                     (0, 150),
                     (1, 96),
                     (0, 96)
                 })
        {
            await Assert.That(document.RenderPage(page, dpi).AsSpan().SequenceEqual(fresh[(page, dpi)])).IsTrue();
        }
    }

    [Test]
    public async Task ConcurrentRenders_AreSerialisedAndIdentical()
    {
        using var document = PagedDocument.Open(Sample.DocxBytes, InputFormat.Docx, Sample.FontDirectory);
        var expected = document.RenderPage(0, 72);

        var renders = await Task.WhenAll(Enumerable.Range(0, 4).Select(_ => Task.Run(() => document.RenderPage(0, 72))));

        foreach (var render in renders)
        {
            await Assert.That(render.AsSpan().SequenceEqual(expected)).IsTrue();
        }
    }

    [Test]
    public async Task TextLayer_IsCachedPerPage()
    {
        using var document = PagedDocument.Open(Sample.DocxBytes, InputFormat.Docx, Sample.FontDirectory);

        await Assert.That(document.TextLayer(0)).IsSameReferenceAs(document.TextLayer(0));
        await Assert.That(document.TextLayer(0).Text).Contains("MEETING");
    }

    [Test]
    public async Task RenderPage_AfterDispose_Throws()
    {
        var document = PagedDocument.Open(Sample.DocxBytes, InputFormat.Docx, Sample.FontDirectory);
        document.Dispose();

        await Assert.That(() => document.RenderPage(0, 96)).Throws<ObjectDisposedException>();
    }

    // Left at every place the work can be left, a document comes out as it does in one go: the same pages,
    // painted the same, with the same text over them.
    [Test]
    [MethodDataSource(typeof(Sample), nameof(Sample.Formats))]
    public async Task OpenedInTurns_IsTheSameDocument(InputFormat source)
    {
        var bytes = Sample.BytesFor(source);
        using var expected = PagedDocument.Open(bytes, source, Sample.FontDirectory, traceSources: true);
        var pauses = 0;
        var pacer = Counting(() => pauses++);

        using var document = await PagedDocument.OpenAsync(bytes, source, Sample.FontDirectory, true, pacer);
        await document.TraceAsync(pacer);

        await Assert.That(pauses).IsGreaterThan(1);
        await Assert.That(document.PageCount).IsEqualTo(expected.PageCount);
        for (var index = 0; index < document.PageCount; index++)
        {
            await Assert.That(document.TextLayer(index).Json).IsEqualTo(expected.TextLayer(index).Json);
            await Assert.That(document.RenderPage(index, 72).AsSpan().SequenceEqual(expected.RenderPage(index, 72))).IsTrue();
        }
    }

    // A table is measured before any of it is placed, and can be many pages long: it is left at each row
    // measured for the columns' widths (this one fits its columns to what is in them), for itself, for
    // the cells merged down from it, and placed, so that it is never one piece of work.
    [Test]
    public async Task ALongTable_IsLeftAtEveryRow()
    {
        var pauses = 0;

        using var document = await PagedDocument.OpenAsync(EditFixtures.Build(LongTable), InputFormat.Docx, Sample.FontDirectory, false, Counting(() => pauses++));

        await Assert.That(document.PageCount).IsGreaterThan(2);
        await Assert.That(pauses).IsGreaterThanOrEqualTo(4 * longTableRows);
    }

    // A heading or a caption keeps with the table under it, and to place it the layout has to know how
    // much of the table that is: the table is measured for the heading. That is left at every row too,
    // rather than being one piece of the heading's own work.
    [Test]
    public async Task ALongTableUnderAHeading_IsLeftAtEveryRow()
    {
        var heading = EditFixtures.P("<w:keepNext/>", EditFixtures.R("Table 1"));
        var pauses = 0;

        using var document = await PagedDocument.OpenAsync(EditFixtures.Build(heading + LongTable), InputFormat.Docx, Sample.FontDirectory, false, Counting(() => pauses++));

        await Assert.That(document.PageCount).IsGreaterThan(2);
        await Assert.That(pauses).IsGreaterThanOrEqualTo(4 * longTableRows);
    }

    // However the table's measuring was come to, the pages are the same.
    [Test]
    public async Task ALongTableUnderAHeading_IsLaidOutAsInOneGo()
    {
        var docx = EditFixtures.Build(EditFixtures.P("<w:keepNext/>", EditFixtures.R("Table 1")) + LongTable);
        using var expected = PagedDocument.Open(docx, InputFormat.Docx, Sample.FontDirectory);

        using var document = await PagedDocument.OpenAsync(docx, InputFormat.Docx, Sample.FontDirectory, false, Counting(() =>
        {
        }));

        await Assert.That(document.PageCount).IsEqualTo(expected.PageCount);
        for (var index = 0; index < document.PageCount; index++)
        {
            await Assert.That(document.TextLayer(index).Json).IsEqualTo(expected.TextLayer(index).Json);
        }
    }

    const int longTableRows = 150;

    static string LongTable
    {
        get
        {
            var row = "<w:tr><w:tc><w:p><w:r><w:t>One</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>Two</w:t></w:r></w:p></w:tc></w:tr>";
            return $"<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w=\"3000\"/><w:gridCol w:w=\"3000\"/></w:tblGrid>{string.Concat(Enumerable.Repeat(row, longTableRows))}</w:tbl>{EditFixtures.P("")}";
        }
    }

    [Test]
    public async Task OnPage_HearsEachPageAsItIsLaidOut()
    {
        var heard = new List<int>();
        var paragraphs = string.Concat(Enumerable.Range(0, 200).Select(_ => EditFixtures.P("", EditFixtures.R($"Paragraph {_}."))));

        using var document = await PagedDocument.OpenAsync(EditFixtures.Build(paragraphs), InputFormat.Docx, Sample.FontDirectory, false, Pacer.None, heard.Add);

        await Assert.That(document.PageCount).IsGreaterThan(2);
        await Assert.That(heard.SequenceEqual(Enumerable.Range(1, document.PageCount))).IsTrue();
    }

    // A file opened over another's opening has that one end at its next pause.
    [Test]
    public async Task APauseThatThrows_EndsTheOpening()
    {
        var pauses = 0;
        var pacer = Counting(() =>
        {
            if (++pauses == 3)
            {
                throw new OperationCanceledException();
            }
        });

        await Assert.That(async () => await PagedDocument.OpenAsync(Sample.DocxBytes, InputFormat.Docx, Sample.FontDirectory, true, pacer))
            .Throws<OperationCanceledException>();
        await Assert.That(pauses).IsEqualTo(3);
    }

    // The parse has no pause for the pacer to end it at; the cancel ends it, before the first pause.
    [Test]
    [MethodDataSource(typeof(Sample), nameof(Sample.Formats))]
    public async Task ACancelledOpening_EndsInTheParse(InputFormat source)
    {
        using var cancelled = new CancelSource();
        await cancelled.CancelAsync();
        var bytes = Sample.BytesFor(source);
        var pauses = 0;

        await Assert.That(async () => await PagedDocument.OpenAsync(bytes, source, Sample.FontDirectory, true, Counting(() => pauses++), cancel: cancelled.Token))
            .Throws<OperationCanceledException>();
        await Assert.That(pauses).IsEqualTo(0);
        await Assert.That(() => PagedDocument.Open(bytes, source, Sample.FontDirectory, cancel: cancelled.Token))
            .Throws<OperationCanceledException>();
    }

    // A cancel heard while the layout is under way ends the opening at the layout's next step.
    [Test]
    public async Task ACancelDuringTheLayout_EndsTheOpeningAtItsNextStep()
    {
        using var cancelled = new CancelSource();
        var pauses = 0;
        var pacer = Counting(() =>
        {
            if (++pauses == 3)
            {
                cancelled.Cancel();
            }
        });

        await Assert.That(async () => await PagedDocument.OpenAsync(Sample.DocxBytes, InputFormat.Docx, Sample.FontDirectory, true, pacer, cancel: cancelled.Token))
            .Throws<OperationCanceledException>();
        await Assert.That(pauses).IsEqualTo(3);
    }

    // Every turn is over at once, and each pause is told of; some give the thread up, as the browser's do.
    static Pacer Counting(Action paused)
    {
        var count = 0;
        return new(
            TimeSpan.Zero,
            async () =>
            {
                paused();
                if (++count % 7 == 0)
                {
                    await Task.Yield();
                }
            });
    }

    // PNG IHDR: width then height, big-endian, at byte offsets 16 and 20.
    static int Width(byte[] png) =>
        (png[16] << 24) | (png[17] << 16) | (png[18] << 8) | png[19];

    static int Height(byte[] png) =>
        (png[20] << 24) | (png[21] << 16) | (png[22] << 8) | png[23];
}
