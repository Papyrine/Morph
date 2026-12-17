using Morph.PDFium;

/// <summary>
/// Word's text watermark (Design › Watermark, "CONCEPT"): a legacy VML WordArt in the header, a
/// <c>v:shape</c> of type <c>_x0000_t136</c> with a <c>v:textpath</c>, centred on the margin box, turned
/// 315° and filled half transparent silver. Morph drew no VML WordArt, so the watermark was lost; it is
/// read as a <see cref="FloatingWordArtElement"/> of the header, drawn behind the text of every page and
/// left out of the text exports.
/// </summary>
public class VmlWatermarkTests
{
    const string namespaces =
        """xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" """;

    // As Word writes it: the shapetype carries on/fitshape, the shape only the string and the font.
    const string watermark =
        """
        <w:p><w:r><w:pict>
        <v:shapetype id="_x0000_t136" coordsize="21600,21600" o:spt="136" adj="10800" path="m@7,l@8,m@5,21600l@6,21600e">
        <v:path textpathok="t" o:connecttype="custom"/><v:textpath on="t" fitshape="t"/></v:shapetype>
        <v:shape id="PowerPlusWaterMarkObject1" o:spid="_x0000_s1025" type="#_x0000_t136"
          style="position:absolute;margin-left:0;margin-top:0;width:447.65pt;height:191.85pt;rotation:315;z-index:-251653120;mso-position-horizontal:center;mso-position-horizontal-relative:margin;mso-position-vertical:center;mso-position-vertical-relative:margin"
          o:allowincell="f" fillcolor="silver" stroked="f">
        <v:fill opacity=".5"/><v:textpath style="font-family:&quot;Calibri&quot;;font-size:1pt" string="CONCEPT"/>
        </v:shape></w:pict></w:r></w:p>
        """;

    static ParsedDocument Build(string pict = watermark)
    {
        using var stream = new MemoryStream();
        using (var package = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            var main = package.AddMainDocumentPart();
            var header = main.AddNewPart<HeaderPart>();
            var headerId = main.GetIdOfPart(header);
            Write(header, $"<w:hdr {namespaces}>{pict}</w:hdr>");
            Write(
                main,
                $"""
                 <w:document {namespaces}><w:body><w:p><w:r><w:t>Body text.</w:t></w:r></w:p>
                 <w:sectPr><w:headerReference w:type="default" r:id="{headerId}"/><w:pgSz w:w="12240" w:h="15840"/>
                 <w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>
                 </w:body></w:document>
                 """);
        }

        stream.Position = 0;
        return new DocumentParser().Parse(stream);
    }

    static void Write(OpenXmlPart part, string xml)
    {
        using var writer = new StreamWriter(part.GetStream(FileMode.Create));
        writer.Write(xml);
    }

    [Test]
    public async Task Watermark_is_read_as_a_rotated_translucent_WordArt_of_the_header()
    {
        var document = Build();

        var wordArt = document.Header!.Elements.OfType<FloatingWordArtElement>().SingleOrDefault();
        await Assert.That(wordArt).IsNotNull();
        await Assert.That(wordArt!.Text).IsEqualTo("CONCEPT");
        await Assert.That(wordArt.IsWatermark).IsTrue();
        await Assert.That(wordArt.FontFamily).IsEqualTo("Calibri");
        await Assert.That(wordArt.RotationDegrees).IsEqualTo(315);
        // Silver at half opacity, as AARRGGBB: the opacity fades the fill alone.
        await Assert.That(wordArt.FillColorHex).IsEqualTo("80C0C0C0");
        await Assert.That(wordArt.OutlineColorHex).IsNull();
        await Assert.That(wordArt.Transform).IsEqualTo(WordArtTransform.Plain);
        await Assert.That(wordArt.BehindText).IsTrue();
        await Assert.That(wordArt.WidthPoints).IsEqualTo(447.65).Within(0.01);
        await Assert.That(wordArt.HeightPoints).IsEqualTo(191.85).Within(0.01);

        // Still reported as the document's watermark, too.
        await Assert.That(document.Watermarks.Select(_ => _.Text ?? "")).IsEquivalentTo(["CONCEPT"]);
    }

    [Test]
    public async Task Watermark_is_drawn_turned_and_centred_on_the_margin_box()
    {
        var laidOut = Layout(Build());

        var group = laidOut.Pages[0].Items.OfType<PlacedRotatedGroup>().SingleOrDefault();
        await Assert.That(group).IsNotNull();
        await Assert.That(group!.RotationDegrees).IsEqualTo(315);

        // Letter, 72pt margins: a 468 x 648 margin box, the 447.65 x 191.85 shape centred in it.
        await Assert.That(group.X).IsEqualTo(72 + (468 - 447.65f) / 2).Within(0.5f);
        await Assert.That(group.Y).IsEqualTo(72 + (648 - 191.85f) / 2).Within(0.5f);

        var wordArt = group.Items.OfType<PlacedWordArt>().Single();
        await Assert.That(wordArt.Width).IsEqualTo(447.65f).Within(0.01f);
    }

    // A VML WordArt with no fitshape keeps its own size, set as text in its box: its fill's opacity still
    // reaches the text's colour.
    [Test]
    public async Task Unstretched_WordArt_keeps_its_fill_opacity()
    {
        var laidOut = Layout(Build(watermark.Replace("fitshape=\"t\"", "fitshape=\"f\"").Replace("font-size:1pt", "font-size:36pt")));

        var group = laidOut.Pages[0].Items.OfType<PlacedRotatedGroup>().Single();
        var line = group.Items.OfType<PlacedLine>().Single();
        await Assert.That(line.Runs.Select(_ => _.Properties.ColorHex ?? "").Distinct()).IsEquivalentTo(["80C0C0C0"]);
    }

    // filled="f": an outlined word with nothing inside, not the WordArt's default black fill.
    [Test]
    public async Task Unfilled_WordArt_has_a_transparent_fill()
    {
        var wordArt = Build(watermark.Replace("stroked=\"f\"", "filled=\"f\" strokecolor=\"red\"")).Header!.Elements.OfType<FloatingWordArtElement>().Single();

        await Assert.That(wordArt.FillColorHex.TryParseArgb(out var alpha, out _, out _, out _)).IsTrue();
        await Assert.That(alpha).IsEqualTo((byte) 0);
        await Assert.That(wordArt.OutlineColorHex).IsEqualTo("FF0000");
    }

    [Test]
    [Arguments("font:bold 36pt &quot;Times New Roman&quot;", "Times New Roman", true, false, 36)]
    [Arguments("font:italic 24pt/30pt Times New Roman, serif", "Times New Roman", false, true, 24)]
    [Arguments("font:48pt Arial", "Arial", false, false, 48)]
    public async Task Font_shorthand_is_read(string style, string family, bool bold, bool italic, double size)
    {
        var pict = watermark
            .Replace("fitshape=\"t\"", "fitshape=\"f\"")
            .Replace("style=\"font-family:&quot;Calibri&quot;;font-size:1pt\"", $"style=\"{style}\"");
        var wordArt = Build(pict).Header!.Elements.OfType<FloatingWordArtElement>().Single();

        await Assert.That(wordArt.FontFamily).IsEqualTo(family);
        await Assert.That(wordArt.Bold).IsEqualTo(bold);
        await Assert.That(wordArt.Italic).IsEqualTo(italic);
        await Assert.That(wordArt.FontSizePoints).IsEqualTo(size).Within(1e-9);
    }

    static LaidOutDocument Layout(ParsedDocument document) =>
        new Fragmenter(LayoutTestFonts.Measurer, document.Compatibility)
            .Layout(
                document.Elements, document.PageSettings, document.Header, document.Footer,
                document.FirstPageHeader, document.FirstPageFooter, document.EvenPageHeader, document.EvenPageFooter,
                DocumentNotes.From(document));

    const int dpi = 48;

    // The page as a backend draws it.
    static Image<Rgba32> Render(string backend, ParsedDocument document)
    {
        if (backend == "pdf")
        {
            using var pdf = PdfiumDocument.Load(PdfRenderer.Render(document, new() {FontDirectory = ProjectFonts.Directory}));
            return Image.Load<Rgba32>(pdf.RenderPage(0, dpi));
        }

        var options = new ImageExportOptions
        {
            Dpi = dpi,
            FontDirectory = ProjectFonts.Directory
        };
        byte[]? page = null;

        void Keep(Action<Stream> write)
        {
            using var stream = new MemoryStream();
            write(stream);
            page ??= stream.ToArray();
        }

        if (backend == "skia")
        {
            SkiaDocumentConverter.RenderPagesCounted(document, options, Keep);
        }
        else
        {
            ImageSharpDocumentConverter.RenderPagesCounted(document, options, Keep);
        }

        return Image.Load<Rgba32>(page!);
    }

    // The pixels of the half transparent silver over white (#C0C0C0 at 0.5 is #E0E0E0): light, neutral
    // grey, neither the white page nor the black body text.
    static int Watermarked(Image<Rgba32> page, double left, double top, double right, double bottom)
    {
        var count = 0;
        for (var y = (int) (top * dpi / 72); y < (int) (bottom * dpi / 72); y++)
        {
            for (var x = (int) (left * dpi / 72); x < (int) (right * dpi / 72); x++)
            {
                var pixel = page[x, y];
                if (pixel.R is > 200 and < 240 &&
                    Math.Abs(pixel.R - pixel.G) < 8 &&
                    Math.Abs(pixel.R - pixel.B) < 8)
                {
                    count++;
                }
            }
        }

        return count;
    }

    [Test]
    [Arguments("skia")]
    [Arguments("imagesharp")]
    [Arguments("pdf")]
    public async Task Watermark_is_drawn_light_across_the_middle_of_the_page(string backend)
    {
        using var page = Render(backend, Build());

        // The middle of a Letter page, where the turned word crosses; the band above the margin box, and
        // its corners, stay white.
        await Assert.That(Watermarked(page, 206, 296, 406, 496)).IsGreaterThan(200);
        await Assert.That(Watermarked(page, 0, 0, 612, 60)).IsEqualTo(0);
        await Assert.That(Watermarked(page, 72, 650, 200, 720)).IsEqualTo(0);
    }

    [Test]
    public async Task Watermark_is_drawn_as_vector_paths_in_a_pdf_with_no_raster_backend()
    {
        // With neither Morph.Skia nor Morph.ImageSharp to rasterize the WordArt.
        var laidOut = Layout(Build());
        var wordArt = laidOut.Pages[0].Items.OfType<PlacedRotatedGroup>().Single().Items.OfType<PlacedWordArt>().Single();
        var warnings = new List<ExportWarning>();
        using var context = PdfPainter.NewContext(laidOut, null, 1, null, ProjectFonts.Directory);
        bool drawn;
        using (var pdfPage = context.Document.StartPage(612, 792))
        {
            drawn = PdfWordArtDrawing.Draw(context, pdfPage.Surface, wordArt, warnings.Add);
        }

        await Assert.That(drawn).IsTrue();
        await Assert.That(warnings).IsEmpty();

        using var pdf = PdfiumDocument.Load(context.Document.Finish());
        using var page = Image.Load<Rgba32>(pdf.RenderPage(0, dpi));

        // Unturned here: the word fills its 447.65 x 191.85 box, centred on the margin box.
        const double left = 72 + (468 - 447.65) / 2;
        const double top = 72 + (648 - 191.85) / 2;
        await Assert.That(Watermarked(page, left, top, left + 447.65, top + 191.85)).IsGreaterThan(2000);
        await Assert.That(Watermarked(page, 0, 0, 612, top - 2)).IsEqualTo(0);
    }

    [Test]
    public async Task Watermark_is_turned_and_faded_in_the_svg()
    {
        var parsed = Build();
        var options = new ImageExportOptions
        {
            Dpi = 96,
            FontDirectory = ProjectFonts.Directory
        };
        var laidOut = ImageSharpDocumentConverter.Layout(parsed, options);
        using var context = ImageSharpDocumentConverter.CreateContext(parsed, options);
        var page = SvgPainter.PaintPage(laidOut.Pages[0], context, "Morph Text");

        // The WordArt's picture in a group turned about the box's centre; its half transparent fill is in
        // the picture's own pixels. The picture is drawn out of the page's stretch (PageStretch).
        var match = Regex.Match(page.Markup, "<g transform=\"rotate\\(315 [^\"]*\\)\"><g transform=\"scale\\([^\"]*\\)\"><image ");
        await Assert.That(match.Success).IsTrue();
        await Assert.That(page.Images.Count).IsEqualTo(1);
    }

    [Test]
    public async Task Watermark_is_turned_and_faded_in_the_html()
    {
        var warnings = new List<ExportWarning>();
        var html = HtmlExporter.Export(Build(), new() {OnWarning = warnings.Add});

        // The word bent onto its box as an SVG path, the box turned, its fill half transparent.
        var svg = Regex.Match(html, "<svg[^>]*aria-label=\"CONCEPT\".*?</svg>", RegexOptions.Singleline);
        await Assert.That(svg.Success).IsTrue();
        await Assert.That(svg.Value).Contains("transform: rotate(315deg)");
        await Assert.That(svg.Value).Contains("fill=\"rgba(192, 192, 192, 0.502)\"");
        await Assert.That(svg.Value).Contains("z-index: -1");

        // Written, so not reported as left out.
        await Assert.That(warnings.Select(_ => _.Message)).DoesNotContain("The document's watermark is not exported.");
    }

    [Test]
    public async Task Watermark_is_not_text_of_the_document()
    {
        var document = Build();

        var text = TextExporter.Export(document, new());
        await Assert.That(text).Contains("Body text.");
        await Assert.That(text).DoesNotContain("CONCEPT");

        var markdown = MarkdownExporter.Export(document, new());
        await Assert.That(markdown).DoesNotContain("CONCEPT");
    }
}
