# <img src='/src/icon.png' height='30px'> Morph

[![NuGet Status](https://img.shields.io/nuget/v/Morph.svg?label=Morph)](https://www.nuget.org/packages/Morph/)
[![NuGet Status](https://img.shields.io/nuget/v/Morph.Skia.svg?label=Morph.Skia)](https://www.nuget.org/packages/Morph.Skia/)
[![NuGet Status](https://img.shields.io/nuget/v/Morph.ImageSharp.svg?label=Morph.ImageSharp)](https://www.nuget.org/packages/Morph.ImageSharp/)
[![NuGet Status](https://img.shields.io/nuget/v/Morph.Pdf.svg?label=Morph.Pdf)](https://www.nuget.org/packages/Morph.Pdf/)
[![NuGet Status](https://img.shields.io/nuget/v/Morph.Blazor.svg?label=Morph.Blazor)](https://www.nuget.org/packages/Morph.Blazor/)
[![NuGet Status](https://img.shields.io/nuget/v/Morph.Blazor.Pdf.svg?label=Morph.Blazor.Pdf)](https://www.nuget.org/packages/Morph.Blazor.Pdf/)

A .NET library that converts docx/pptx/xlsx documents or html content into **png images, pdf, semantic html, or markdown**.

Either input can produce any of the four outputs, and a document is parsed once no matter how many formats it is exported to.

**[Try it live in the browser](https://morph.papyrine.org/)** — a Blazor WebAssembly app that does the conversions client-side, built on `Morph.ImageSharp` and `Morph.Pdf`. The converter it uses is packaged as [`Morph.Blazor`](https://nuget.org/packages/Morph.Blazor/), so any Blazor app can drop the same widget in: see [its readme](/src/Morph.Blazor/README.md).


## Open Source Maintenance Fee

This project participates in the [Open Source Maintenance Fee](https://opensourcemaintenancefee.org). The source code is freely available under the terms of the [license](license.txt). To support sustainable maintenance, use of the project's official binary releases in revenue-generating activities and all government agencies requires adherence to the [Open Source Maintenance Fee EULA](OsmfEula.txt). The fee is paid by [sponsoring Papyrine](https://github.com/sponsors/Papyrine).

This project uses [SponsorCheck](https://github.com/SimonCropp/SponsorCheck) to surface a build-time reminder in consuming projects that are not yet sponsoring.


## Requirements

- .NET 10.0 or later
- Cross-platform support: Windows, macOS, Linux


## NuGet packages

Which package is needed depends on the *output* format, not the input — DOCX and HTML are both handled by every package:

| Output | Package | Notes |
|--------|---------|-------|
| HTML | [`Morph`](https://nuget.org/packages/Morph/) | No rendering backend required |
| Markdown | [`Morph`](https://nuget.org/packages/Morph/) | No rendering backend required |
| PDF | [`Morph.Pdf`](https://nuget.org/packages/Morph.Pdf/) | Vector text via PdfSharp |
| PDF from email | [`Morph.Email`](https://nuget.org/packages/Morph.Email/) | `.eml` and Outlook `.msg`, laid out as a Word document; see [Email to PDF](#email-to-pdf) |
| PNG | [`Morph.Skia`](https://nuget.org/packages/Morph.Skia/) or [`Morph.ImageSharp`](https://nuget.org/packages/Morph.ImageSharp/) | Pick a [rendering backend](#rendering-backends) |

`Morph.Skia`, `Morph.ImageSharp` and `Morph.Pdf` all depend on `Morph`, so any of them also brings the HTML and Markdown exporters.

There is one package that isn't about an output format: [`Morph.Blazor`](https://nuget.org/packages/Morph.Blazor/) ships a drop-in Blazor WebAssembly *component* — upload, page preview, format picker and download — that runs the whole conversion in the browser. It brings `Morph.ImageSharp` with it, along with the fonts a browser render needs. [`Morph.Blazor.Pdf`](https://nuget.org/packages/Morph.Blazor.Pdf/) adds PDF to it, through `Morph.Pdf`: a package of its own because it is native, so only the apps that write PDFs need a native build (see [its readme](/src/Morph.Blazor.Pdf/README.md)).

[`Morph.Wopi`](https://nuget.org/packages/Morph.Wopi/) makes Morph's editor a [WOPI](https://learn.microsoft.com/en-us/microsoft-365/cloud-storage-partner-program/online/) client, so a WOPI host opens, edits and saves its files in it: see [its readme](/src/Morph.Wopi/README.md), and [the sample](/src/Morph.Wopi.Sample/README.md), a host built on [OfficeHost](https://www.nuget.org/packages/OfficeHost/).


## Features


### Text Formatting

- Font families and sizes
- Bold, italic, underline, strikethrough
- Text colors and highlighting
- All caps, small caps
- Superscript, subscript
- Character spacing


### Paragraph Formatting

- Text alignment (left, right, center, justified)
- Indentation (first-line, hanging, left, right)
- Spacing (before, after, line spacing)
- Contextual spacing
- Paragraph borders


### Document Structure

- Multiple sections with different margins/orientation
- Page breaks (manual and automatic)
- Section breaks (continuous, next page, odd/even)
- Headers and footers
- Page numbering
- Line numbering


### Tables

- Complex table structures with merged cells
- Cell borders and shading
- Table styles
- Nested tables
- Column widths


### Lists

- Bullet lists
- Numbered lists
- Multi-level lists with various numbering styles
- Custom list formatting


### Graphics

- Embedded images (JPEG, PNG)
- Shapes (rectangles, circles, etc.)
- Drawing objects
- SVG content
- Ink/handwriting annotations


### Advanced Features

- Theme support (colors, fonts)
- Compatibility modes (Word 2007 and later)
- [Font resolution](docs/fonts.md) — name-table-driven, deterministic across platforms
- Hyphenation
- Embedded files via AltChunk: Word documents, RTF, HTML, MHT and text


### Export fidelity (HTML / Markdown / PDF)

The HTML, Markdown and PDF exporters run off the same parsed model as the PNG renderers above — the DOCX parser for a `.docx` source, the HTML parser for an HTML source — so the same content carries across, each within the limits of its format:

- **HTML** — semantic tags (`<strong>`, `<em>`, `<u>`, `<h1>`–`<h6>`, `<table>`, `<ul>`/`<ol>`) over one embedded stylesheet, with inline overrides only where a run or paragraph deviates from the document defaults. Theme colours (including `themeShade` / `themeTint`), per-run fonts (with generic fallbacks) and sizes, the page background, paragraph spacing / indentation / alignment / borders, and table cell widths / shading / borders / vertical alignment are preserved; background shapes, gradients and accent panels are emitted as inline SVG behind the text.
- **Markdown** — CommonMark with GFM pipe tables; adjacent runs are coalesced so emphasis stays well-formed and headings stay clean.
- **PDF** — vector text via PdfSharp, paginated to match the source page layout.

Export galleries — a visual index of every scenario's exporter output (PDF pages beside the Word reference render):

- [HTML](src/Tests/Inputs/word/compare-all-html.md)
- [Markdown](src/Tests/Inputs/word/compare-all-markdown.md)
- [PDF](src/Tests/Inputs/word/compare-all-pdf.md) — pages rendered by [Verify.PDFium](https://github.com/VerifyTests/Verify.PDFium)


## Rendering Backends

Morph supports two rendering backends:

| Backend | Package (DOCX + HTML) | Pros |
|---------|----------------------|------|
| **SkiaSharp** | `Morph.Skia` | Mature, includes SVG support |
| **ImageSharp** | `Morph.ImageSharp` | Fully managed (no native dependencies) |

[Rendering comparison gallery](src/Tests/Inputs/word/compare-all-images.md) — every scenario rendered by both backends side by side against the Microsoft Word reference image, with per-page error metrics.


## Usage


### DOCX to PNG

The examples below use the SkiaSharp backend. To use ImageSharp instead, replace `SkiaDocumentConverter` with `ImageSharpDocumentConverter`.


### Basic Usage - Save to Files

<!-- snippet: BasicUsage -->
<a id='snippet-BasicUsage'></a>
```cs
var converter = new SkiaDocumentConverter();

var result = converter.ConvertToImages(
    "document.docx",
    "output-folder");

Console.WriteLine($"Generated {result.PageCount} pages");
foreach (var path in result.ImagePaths)
{
    Console.WriteLine($"Created: {path}");
}
```
<sup><a href='/src/Tests/ReadmeSamples.cs#L21-L35' title='Snippet source file'>snippet source</a> | <a href='#snippet-BasicUsage' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->


### Memory

Image export paints each page as soon as the layout has finished it, writes it out, and lets it go, so `ConvertToImages` never holds a long document laid out whole. With `MaxDegreeOfParallelism` above 1, pages are painted in batches of eight for each thread. `ConvertToImageData` returns every image, so it holds them all.

PDF export draws each page as soon as the layout has finished it, too, and lets it go. Krilla keeps each page's compressed content until it writes the PDF, so the export holds the PDF itself, but never the document laid out whole: a document of 138,000 pages becomes a 1 GB PDF within 8.3 GB, where laid out whole its first 40,000 pages alone took 10.8 GB.

A page in a long table is finished, and let go, once the table's next row has started, rather than when the table ends. So an Excel sheet is let go of a page at a time: a sheet of 100,000 rows lays out in about 20 MB beyond what its parse holds, where held to its end it took 300 MB.

A document is laid out whole before its first page is painted when its pages read something only the whole layout knows: a field in the body that reads a page number, or a section that numbers its pages by chapter. The same goes when a page grows to fit its content, as an Excel sheet drawn to one image does, and when a section's page is too large for `MaxPagePixels` at the `Dpi` asked for.

A header or footer that reads the page count (`NUMPAGES` or `SECTIONPAGES`) needs the whole layout too, but not held whole. A document of more than 500 pages is laid out once to count its pages, letting each go as it is counted, and again to paint each page as it is finished: twice the layout, within the memory of a few pages. A document of 9,500 pages whose footer reads "Page X of Y" lays out in about 70 MB beyond what the document holds, where held whole it took 450 MB. One of 500 pages or fewer is laid out once, whole.

A Word document is read whole before it is laid out. Runs, paragraphs and table cells formatted alike share one record of their formatting, and a run of text carries no room for what only a picture, a symbol or a field needs, so a long document's parse holds little more than its text and structure. Nor does a run or paragraph with no formatting of its own make a record only to be handed the shared one: large.docx's parse allocates 20.5 GB in all where it allocated 24.9 GB, with a sixth fewer collections, and takes 29 seconds where it took 30. The Open XML SDK's tree of the document's body is never held whole: the parse reads the body's XML 64 KB at a time and lets go of what it has read, so a document whose XML runs to a gigabyte parses within a 3 GB heap, little more than the parsed document itself, where it needed more than 8.


### In-Memory Conversion

<!-- snippet: InMemoryConversion -->
<a id='snippet-InMemoryConversion'></a>
```cs
var converter = new SkiaDocumentConverter();

var imageData = converter.ConvertToImageData("document.docx");

foreach (var pngBytes in imageData)
{
    // Use the PNG byte array as needed
}
```
<sup><a href='/src/Tests/ReadmeSamples.cs#L40-L51' title='Snippet source file'>snippet source</a> | <a href='#snippet-InMemoryConversion' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->


### Stream-Based Conversion

<!-- snippet: StreamBasedConversion -->
<a id='snippet-StreamBasedConversion'></a>
```cs
var converter = new SkiaDocumentConverter();

using var stream = File.OpenRead("document.docx");

// From stream to files
var result = converter.ConvertToImages(stream, "output-folder");

// Or from stream to memory
var imageData = converter.ConvertToImageData(stream);
```
<sup><a href='/src/Tests/ReadmeSamples.cs#L56-L68' title='Snippet source file'>snippet source</a> | <a href='#snippet-StreamBasedConversion' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->


### With Custom Options

<!-- snippet: CustomOptions -->
<a id='snippet-CustomOptions'></a>
```cs
var converter = new SkiaDocumentConverter();

var options = new ImageExportOptions
{
    Dpi = 300,
    FontWidthScale = 1.08,

    // Emit the content box instead of the whole sheet. The page is laid out and painted
    // exactly as it would have been; only the rectangle written out is smaller.
    Crop = PageCrop.ContentBox
};

var result = converter.ConvertToImages(
    "document.docx",
    "output-folder",
    options);
```
<sup><a href='/src/Tests/ReadmeSamples.cs#L73-L92' title='Snippet source file'>snippet source</a> | <a href='#snippet-CustomOptions' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->


### DOCX to HTML / Markdown / PDF

Morph also serializes a DOCX directly to semantic HTML, Markdown, or a vector-text PDF — no backend choice needed for HTML / Markdown. Per-format options classes (`HtmlExportOptions`, `MarkdownExportOptions`, `PdfExportOptions`) carry the knobs relevant to each output.

The HTML output renders background shapes, gradients and accent panels from the source as inline SVG behind the text, so coloured backgrounds and decorative artwork survive the conversion.


#### Basic — HTML

<!-- snippet: ConvertToHtml -->
<a id='snippet-ConvertToHtml'></a>
```cs
var html = DocumentConverter.ConvertToHtml("document.docx");
File.WriteAllText("document.html", html);
```
<sup><a href='/src/Tests/ReadmeSamples.cs#L115-L120' title='Snippet source file'>snippet source</a> | <a href='#snippet-ConvertToHtml' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->


#### Basic — Markdown

<!-- snippet: ConvertToMarkdown -->
<a id='snippet-ConvertToMarkdown'></a>
```cs
var markdown = DocumentConverter.ConvertToMarkdown("document.docx");
File.WriteAllText("document.md", markdown);
```
<sup><a href='/src/Tests/ReadmeSamples.cs#L125-L130' title='Snippet source file'>snippet source</a> | <a href='#snippet-ConvertToMarkdown' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

`ConvertToHtml`, `ConvertToMarkdown`, `ExportToHtml` and `ExportToMarkdown` also write to a file or a stream, in UTF-8 with no byte order mark. Those overloads write the text as the export goes rather than building it as a string, so it is never held whole and is not limited to .NET's largest string, about a billion characters. Both still stop at their `MaxOutputCharacters`, 256 million characters by default; set it to `null` to write a larger document whole. A file the conversion fails or is cancelled part way through is deleted; a stream keeps what was written before it stopped.


#### Basic — PDF

<!-- snippet: ConvertToPdf -->
<a id='snippet-ConvertToPdf'></a>
```cs
var outputPath = "document.pdf";
PdfDocumentConverter.ConvertToPdf("document.docx", outputPath);
```
<sup><a href='/src/Tests/ReadmeSamples.cs#L135-L140' title='Snippet source file'>snippet source</a> | <a href='#snippet-ConvertToPdf' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

The overloads that write a file or a stream write the PDF straight from Krilla's buffer. The overloads that return a byte array copy it first, so for a large document, write to a file or a stream. A file is created only once the PDF is complete, so a conversion that fails or is cancelled leaves none.


#### Parse once, export many

For multi-format export, `WordDocument` parses the source a single time and supports calling as many `ExportToXxx` methods as needed. The PDF extension method comes from `Morph.Pdf`; HTML and Markdown are built in.

<!-- snippet: ParseOnceExportMany -->
<a id='snippet-ParseOnceExportMany'></a>
```cs
// Parse once with WordDocument, then export to as many formats as you like — the source
// .docx is only opened and parsed a single time.
var document = new WordDocument("document.docx");

document.ExportToHtml("document.html");
document.ExportToMarkdown("document.md");
// extension method from Morph.Pdf
document.ExportToPdf("document.pdf");
```
<sup><a href='/src/Tests/ReadmeSamples.cs#L145-L156' title='Snippet source file'>snippet source</a> | <a href='#snippet-ParseOnceExportMany' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->


#### Custom image handling

By default Morph inlines images as base64 data URIs. Pass an `ImageHandler` to write images to disk, upload them to a CDN, or reference them however suits the calling pipeline.

<!-- snippet: HtmlExportWithImageHandler -->
<a id='snippet-HtmlExportWithImageHandler'></a>
```cs
// Write images to a media folder and reference them relatively, instead of base64-inlining.
Directory.CreateDirectory("media");
var html = DocumentConverter.ConvertToHtml(
    "document.docx",
    new()
    {
        ImageHandler = image =>
        {
            var extension = image.ContentType switch
            {
                "image/svg+xml" => "svg",
                "image/jpeg" => "jpg",
                _ => "png"
            };
            var path = $"media/image-{image.Index}.{extension}";
            File.WriteAllBytes(path, image.Data);
            return path;
        }
    });
```
<sup><a href='/src/Tests/ReadmeSamples.cs#L161-L183' title='Snippet source file'>snippet source</a> | <a href='#snippet-HtmlExportWithImageHandler' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->


#### Warning callback

Some source features can't always be represented in the chosen output (ink strokes in HTML, foreground vector shapes in PDF, etc.). Pass an `OnWarning` callback to discover what was dropped.

<!-- snippet: WarningCallback -->
<a id='snippet-WarningCallback'></a>
```cs
// Discover features in the source that couldn't be fully represented in the output —
// unsupported elements (ink strokes, vector shapes), missing fonts, etc.
var warnings = new List<ExportWarning>();
var html = DocumentConverter.ConvertToHtml(
    "document.docx",
    new()
    {
        OnWarning = warnings.Add
    });

foreach (var warning in warnings)
{
    Console.WriteLine($"[{warning.Kind}] {warning.Message}");
}
```
<sup><a href='/src/Tests/ReadmeSamples.cs#L188-L205' title='Snippet source file'>snippet source</a> | <a href='#snippet-WarningCallback' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->


#### HTML and Markdown resource limits

The HTML export bounds what an untrusted document can make it write. `HtmlExportOptions.MaxImageBytes` (32 MiB) leaves out a larger image, `MaxTableNesting` (32) a table nested deeper, and `MaxOutputCharacters` (256 million) everything after the output passes that length. Each raises a `WarningKind.LimitExceeded` warning; set a limit to `null` to lift it. `MaxOutputCharacters` counts the whole output, also when it is written to a file or a stream as it goes.

`MarkdownExportOptions.MaxOutputCharacters` does the same for Markdown, with the same default. Past it, the export leaves out the blocks, list items and table rows that follow, and an image whose embedded data would take it past the limit.


#### HTML export choices

By default the HTML export reads as Word prints the document. These `HtmlExportOptions` trade some of that likeness for structure a browser, a screen reader or another tool can use:

- `TrackedChanges`: `Printed` (default, Word's coloured markup), `Markup` (`<ins>` and `<del>`), `Accepted` or `Rejected`.
- `WriteMathMl` (on by default): equations as MathML; turn it off for their linear text, with only fractions stacked.
- `WriteFormControls`: checkboxes, drop-downs, combo boxes, dates and legacy text fields as disabled form elements rather than the text Word prints for them.
- `SectionHeadersAndFooters`: each section's own header and footer, where they change, rather than one pair for the whole document.
- `WriteHeadersAndFooters` (on by default): turn it off to write the body without any header or footer.
- `Pages`: only what the layout puts on a `PageRange` of pages, the pages the PDF and image exports draw. The export reflows, so a paragraph on one of them is written whole and a table is cut between its rows. The layout stops at the range's last page, so the first pages of a long document come without laying out the rest, unless a field in the body reads a page number.
- `RegenerateTableOfContents`: the table of contents written afresh from the headings, as links without page numbers. Either way it is a `<nav>`.
- `PageFields`: what a page number field writes: `OnePage` (default, "Page 1 of 1"), `Cached` (Word's stored number) or `Omitted`.
- `WriteDocumentProperties` (on by default) and `WriteCustomProperties`: the document's properties as `<meta>` tags in the head. Custom properties are off by default, as they often carry what a workflow left behind, email addresses included.

Each converter and `ExportToHtml` / `ExportToMarkdown` also takes a `CancellationToken`. The parse checks it too, so a long document stops part way through being read: a Word document's at each paragraph and table row, a workbook's before each sheet and at each of its rows, and a deck's before each slide. `new WordDocument(path, defaultFont, cancel)`, `new ExcelDocument(path, defaultFont, fontDirectory, fontFallback, cancel)` and `new PowerPointDocument(path, defaultFont, cancel)` take one for the parse alone. What the parse cannot stop part way is the Open XML SDK's load of a part's XML, which for a Word body of millions of paragraphs, or a sheet of millions of cells, takes seconds of its own.


#### PDF page range

Render only specific pages — useful for previews / thumbnails. The layout stops at the range's last page, so the first pages of a long document come without laying out the rest. It lays out every page when a field in the body reads a page number. It counts every page when a header or footer reads the page count (`NUMPAGES` or `SECTIONPAGES`), which only the whole document knows, and a document of more than 500 pages is then laid out again only as far as the range's last page. Image export's `Pages` does the same.

<!-- snippet: PdfPageRange -->
<a id='snippet-PdfPageRange'></a>
```cs
// Render only the first three pages of the document.
var firstThreePages = PdfDocumentConverter.ConvertToPdf(
    "document.docx",
    new()
    {
        Pages = new(Start: 1, End: 3)
    });

File.WriteAllBytes("document-preview.pdf", firstThreePages);
```
<sup><a href='/src/Tests/ReadmeSamples.cs#L210-L222' title='Snippet source file'>snippet source</a> | <a href='#snippet-PdfPageRange' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

#### Progress

A long document can take a while to convert. Pass `OnProgress` to show "Page x of y" as it goes. It is on both `PdfExportOptions` and `ImageExportOptions`, so it works for every PDF and PNG export: Word, Excel, PowerPoint and HTML, on either raster backend, and for a parsed document's `ExportToPdf`. It is called once per page as the layout finishes it (`Stage` is `Layout` and `Total` is null, because the page count is not known yet), and once per page as it is drawn (`Stage` is `Paint`, with `Page` running 1 to the number of pages drawn). Parsing the source happens before the first call and is not reported.

Each page is drawn as soon as the layout has finished it, so the two stages take turns, and a `Paint` report's `Total` is null until the layout has reached the last page drawn. A document laid out whole first (see [Memory](#memory)) has every `Layout` report come first, and every `Paint` report carry the `Total`.

The callback runs synchronously, between pages, so the conversion waits for it. Keep it cheap. A host writing progress somewhere slow, such as a database, should throttle it itself. With `MaxDegreeOfParallelism` above 1, image export calls it from the painting threads, but never two at once, and `Page` still counts up from 1.

<!-- snippet: PdfProgress -->
<a id='snippet-PdfProgress'></a>
```cs
var pdf = PdfDocumentConverter.ConvertToPdf(
    "document.docx",
    new()
    {
        // Runs on the converting thread between pages: keep it cheap.
        OnProgress = _ =>
        {
            if (_.Stage == ExportStage.Layout)
            {
                Console.WriteLine($"Laid out {_.Page} pages");
            }
            else if (_.Total is { } total)
            {
                Console.WriteLine($"Drawn page {_.Page} of {total}");
            }
            else
            {
                Console.WriteLine($"Drawn page {_.Page}");
            }
        }
    });
```
<sup><a href='/src/Tests/ReadmeSamples.cs#L227-L251' title='Snippet source file'>snippet source</a> | <a href='#snippet-PdfProgress' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->


### HTML to PNG

To use ImageSharp instead, replace `SkiaHtmlConverter` with `ImageSharpHtmlConverter`. HTML parsing is asynchronous (AngleSharp), so these APIs return a `Task`.


#### Basic Usage - Save to Files

<!-- snippet: HtmlToImages -->
<a id='snippet-HtmlToImages'></a>
```cs
var converter = new SkiaHtmlConverter();

var result = await converter.ConvertToImages(
    "<h1>Hello</h1><p>World</p>",
    "output-folder");

Console.WriteLine($"Generated {result.PageCount} pages");
foreach (var path in result.ImagePaths)
{
    Console.WriteLine($"Created: {path}");
}
```
<sup><a href='/src/Tests/ReadmeSamples.cs#L256-L270' title='Snippet source file'>snippet source</a> | <a href='#snippet-HtmlToImages' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->


#### In-Memory Conversion

<!-- snippet: HtmlToImageData -->
<a id='snippet-HtmlToImageData'></a>
```cs
var converter = new SkiaHtmlConverter();

var imageData = await converter.ConvertToImageData("<h1>Hello</h1><p>World</p>");

foreach (var pngBytes in imageData)
{
    // Use the PNG byte array as needed
}
```
<sup><a href='/src/Tests/ReadmeSamples.cs#L275-L286' title='Snippet source file'>snippet source</a> | <a href='#snippet-HtmlToImageData' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->


### HTML to HTML / Markdown / PDF

The same exporters are available for an HTML source: `HtmlConverter.ConvertToHtml` normalizes the input into the same semantic HTML the DOCX path emits, `HtmlConverter.ConvertToMarkdown` converts it to Markdown, and `PdfHtmlConverter.ConvertToPdf` (from `Morph.Pdf`) paginates it into a vector-text PDF.


#### Basic — Markdown

<!-- snippet: HtmlToMarkdown -->
<a id='snippet-HtmlToMarkdown'></a>
```cs
var markdown = await HtmlConverter.ConvertToMarkdown("<h1>Hello</h1><p>World</p>");
await File.WriteAllTextAsync("page.md", markdown);
```
<sup><a href='/src/Tests/ReadmeSamples.cs#L291-L296' title='Snippet source file'>snippet source</a> | <a href='#snippet-HtmlToMarkdown' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->


#### Basic — PDF

<!-- snippet: HtmlToPdf -->
<a id='snippet-HtmlToPdf'></a>
```cs
var pdf = await PdfHtmlConverter.ConvertToPdf("<h1>Hello</h1><p>World</p>");
await File.WriteAllBytesAsync("page.pdf", pdf);
```
<sup><a href='/src/Tests/ReadmeSamples.cs#L301-L306' title='Snippet source file'>snippet source</a> | <a href='#snippet-HtmlToPdf' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->


#### Parse once, export many

`HtmlDocument` is the HTML-source counterpart to `WordDocument` — construct it with `LoadAsync`, then export as many times as needed off the single parse.

<!-- snippet: HtmlParseOnceExportMany -->
<a id='snippet-HtmlParseOnceExportMany'></a>
```cs
// Parse once with HtmlDocument, then export to as many formats as you like — the
// source HTML is only parsed a single time.
var document = await HtmlDocument.LoadAsync("<h1>Hello</h1><p>World</p>");

await File.WriteAllTextAsync("page.html", document.ExportToHtml());
await File.WriteAllTextAsync("page.md", document.ExportToMarkdown());
// extension method from Morph.Pdf
document.ExportToPdf("page.pdf");
```
<sup><a href='/src/Tests/ReadmeSamples.cs#L311-L322' title='Snippet source file'>snippet source</a> | <a href='#snippet-HtmlParseOnceExportMany' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->


### Email to PDF

[`Morph.Email`](https://nuget.org/packages/Morph.Email/) reads an email, `.eml` or Outlook `.msg`, as a document: a header block with the sender, the date, the recipients, the subject and the names of the attachments, then the body, its `cid:` images inlined and remote resources dropped. The body is laid out as a Word document, which keeps the inline styles and images an email body relies on, and `PdfEmailConverter` renders it the way `PdfDocumentConverter` renders a `.docx`:

```cs
var pdf = PdfEmailConverter.ConvertToPdf("message.msg");
```

The date in the header is written in `PdfExportOptions.Culture`, in the time of whoever sent it (in UTC from a `.msg`, which keeps no offset, and from an `.eml` that names no zone); one that is missing or cannot be read is left out. `EmailConverter.ConvertToHtml` and `EmailConverter.ConvertToDocx` give the document itself, to show or to open in the editor.

The reader is [MsgReader](https://www.nuget.org/packages/MsgReader/) and the HTML import is [OfficeOpenXml.Html](https://www.nuget.org/packages/OfficeOpenXml.Html/), which is why this is a package of its own rather than part of `Morph.Pdf`: `Morph.Blazor.Pdf` ships `Morph.Pdf` to the browser, and these stay on the server.


### Bookmark page numbers

A cross-reference — a PAGEREF field, or an entry in a table of contents — needs to know which page its target landed on. That is a product of pagination, which is why Word leaves those fields to compute when the document opens, and why a generated document typically ships placeholders and a prompt.

`GetBookmarkPages` paginates the document and reports where each bookmark ended up, so a generator can write the numbers into the file it produces instead:

<!-- snippet: GetBookmarkPages -->
<a id='snippet-GetBookmarkPages'></a>
```cs
// Which page each bookmark falls on — the number a PAGEREF field or a table-of-contents
// entry needs, and which only pagination can answer.
var pages = DocumentConverter.GetBookmarkPages("report.docx");

foreach (var (bookmark, page) in pages)
{
    Console.WriteLine($"{bookmark} is on page {page}");
}
```
<sup><a href='/src/Tests/ReadmeSamples.cs#L410-L421' title='Snippet source file'>snippet source</a> | <a href='#snippet-GetBookmarkPages' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

It costs a layout pass and nothing more — the answer is read off the layout engine's placed items, so no page is drawn and no rendering backend is involved. Each page is let go as soon as the layout has finished it, and the layout stops once every bookmark has its page. Bookmarks that cannot be placed, such as one sitting between paragraphs at body level (`ParagraphIndex == null`), are absent from the result rather than reported at a guessed page.

[Parchment](https://github.com/Papyrine/Parchment) consumes this through its `Parchment.Morph` package to resolve a generated document's table of contents as it is built.


### Page text

The text of a document can be divided by page only once it is paginated, since a docx does not record where its pages end.

`GetPageTexts` paginates the document and reports the text that landed on each page:

<!-- snippet: GetPageTexts -->
<a id='snippet-GetPageTexts'></a>
```cs
// The text of each page, in page order — one entry for every page, so the count is the
// number of pages.
var pages = DocumentConverter.GetPageTexts("report.docx");

for (var index = 0; index < pages.Count; index++)
{
    Console.WriteLine($"Page {index + 1}:");
    Console.WriteLine(pages[index]);
}
```
<sup><a href='/src/Tests/ReadmeSamples.cs#L426-L438' title='Snippet source file'>snippet source</a> | <a href='#snippet-GetPageTexts' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

There is one entry for every page, in page order, so the count is the number of pages and a page with no text has an empty entry.

The text is that of the body, in document order: a line for each paragraph, and a line for each row of a table with a tab between its cells. A paragraph or a row that runs over the end of a page is divided where the page ends. Headers, footers and notes are left out. It is the text as laid out, so a list paragraph starts with its marker.

Like `GetBookmarkPages` it costs a layout pass and nothing more, and it is the same pagination every rendered output goes through, so the text of a page is the text drawn on it. Each page is let go once its text is read, so a long document is never held laid out whole: the text of a document of 138,000 pages comes within 13 GB, where laid out whole its first 40,000 pages alone took 11.7 GB.


## In the browser

[`Morph.Blazor`](https://nuget.org/packages/Morph.Blazor/) is a Razor class library holding the converter that powers [morph.papyrine.org](https://morph.papyrine.org/): a drop-in Blazor WebAssembly component that reads Word `.docx`, Excel `.xlsx` and PowerPoint `.pptx` and writes PNG, HTML, Markdown or plain text (and PDF, with [`Morph.Blazor.Pdf`](/src/Morph.Blazor.Pdf/README.md)) — entirely client-side. No file ever leaves the device, and the host app needs no server-side conversion endpoint. `src/Morph.Web` is now only a shell — header, theme toggle and footer — around this component.

```
dotnet add package Morph.Blazor
```

Three setup steps, all in the host app. Register the services:

```cs
builder.Services.AddMorph();
```

Make sure a base-addressed `HttpClient` is registered — the Blazor WebAssembly template already does this; the components use it to fetch the bundled fonts and samples out of the package's static web assets. Then link the stylesheet in `index.html`, **before** the host's own so the host can override it:

```html
<link rel="stylesheet" href="_content/Morph.Blazor/morph.css" />
```

No `<script>` tag is needed — the JavaScript ships as an ES module the components import themselves. Then:

```razor
<MorphConverter />
```

That is the whole widget: an upload panel (or one of three bundled samples), a live page-image preview, an output-format picker with per-format options, and a download button. On a viewport wider than 1200px it also shows the selected format's real output beside the preview — Markdown and plain text inline, HTML (and PDF, where it is added) in an iframe. Parameters (`Formats`, `InitialTarget`, `PreviewDpi`, `MaxFileSize`, `ShowSamples`, `ShowResultPane`, …) are listed in [the package readme](/src/Morph.Blazor/README.md#morphconverter-parameters).

The preview's text is selectable: every page image carries a transparent text layer — the technique PDF.js uses — so text can be selected, copied and found in the browser. The package also ships a viewer, which shows a file the way a browser shows a PDF rather than converting it — pages rendered on demand and sharpened when zoomed, a thumbnail sidebar, page navigation, zoom presets and fit modes, rotation, find, presentation mode, printing and download. For a Word document it also edits: its text is typed into where it stands on the page, formatted and aligned, with the changes tracked if the document asks for that; its comments and tracked changes are listed, changes accepted and rejected, comments added to selected text, answered, resolved and deleted; and the download is the document as edited. morph.papyrine.org hosts it at [/view](https://morph.papyrine.org/view):

```razor
<MorphViewer Source="bytes" FileName="report.docx" />
```

The component declares no colours of its own: every rule reads a `--morph-*` custom property with a literal fallback, so it looks right unconfigured and a host that sets those properties always wins. `MorphConverter` is also only the batteries-included option — `ConversionService` (`byte[]` in, `byte[]` out), `FontStore`, `MorphInterop` and the individual panels are all public, for a custom UI over the same pipeline.

Two constraints are worth knowing up front. The package renders through **ImageSharp**, which is pure-managed, so the host app needs no native build; `Morph.Skia` is deliberately avoided because SkiaSharp needs a native `browser-wasm` build its NuGet packages don't ship, and PDF, which Krilla writes natively, is in a package of its own, `Morph.Blazor.Pdf`, for an app that can take a native build. And a browser has no fonts of its own, so four **Aptos** faces ship as static web assets and are materialised into the WASM in-memory filesystem, with every unresolved family mapped onto Aptos — any file renders, with its own fonts substituted. Layout and structure are preserved; exact glyph shapes are not.

See [the package readme](/src/Morph.Blazor/README.md) for the full parameter and theming tables, the viewer's controls and keyboard shortcuts, the font preload hint, and how trimmed publishes are handled.


## Shrinking a DOCX

A DOCX authored in Word carries parts that hold no rendering information. `DocumentCleaner` removes them. Applied to this repository's own 328-document test corpus it recovered 9.5 MB, 14% of the corpus on disk.

The biggest single contributor is the Explorer preview picture Word writes when "Save Thumbnails" is on: 46 documents carried one, totalling 7.1 MB, and in the worst case a 3.85 MB card template was 91% preview picture, leaving 350 KB once stripped.

| `DocumentParts` | Package location | What it is |
|--------|------|-------------|
| `Thumbnail` | `docProps/thumbnail.*` | The preview picture Explorer shows. Usually the largest part in a template. |
| `Glossary` | `word/glossary/` | Building blocks and Quick Parts, used only by Word's insert UI. |
| `CustomXml` | `customXml/` | Custom XML data islands and their properties. |
| `RevisionAuthors` | `word/people.xml` | Display names for tracked-change author IDs. |

None of these are reachable from `word/document.xml` content but by a bound content control (below), so removing them cannot change what Morph's exporters produce of a document without one. Parts that survive are copied across verbatim — only the package relationships and `[Content_Types].xml` are rewritten, and only to drop entries that would otherwise dangle.

<!-- snippet: ShrinkDocx -->
<a id='snippet-ShrinkDocx'></a>
```cs
// Strips every part that carries no rendering information. Returns what was
// actually removed, or DocumentParts.None if there was nothing to strip — in
// which case the file is left byte-for-byte untouched.
var removed = DocumentCleaner.Remove("document.docx");

Console.WriteLine($"Removed: {removed}");
```
<sup><a href='/src/Tests/ReadmeSamples.cs#L327-L336' title='Snippet source file'>snippet source</a> | <a href='#snippet-ShrinkDocx' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

`DocumentParts` is a `[Flags]` enum, so a subset can be selected, and `Find` reports what a package holds without touching it:

<!-- snippet: ShrinkDocxSelectively -->
<a id='snippet-ShrinkDocxSelectively'></a>
```cs
// Drop only the Explorer preview picture, keeping building blocks and custom XML.
DocumentCleaner.Remove("document.docx", DocumentParts.Thumbnail);

// Or report what a package is carrying without modifying it.
var present = DocumentCleaner.Find("document.docx");
if (present.HasFlag(DocumentParts.Thumbnail))
{
    Console.WriteLine("This document has a preview picture");
}

// Stream overloads write the cleaned package to a destination of your choosing.
using var source = File.OpenRead("document.docx");
using var target = File.Create("document-clean.docx");
DocumentCleaner.Remove(source, target, DocumentParts.Thumbnail | DocumentParts.Glossary);
```
<sup><a href='/src/Tests/ReadmeSamples.cs#L341-L358' title='Snippet source file'>snippet source</a> | <a href='#snippet-ShrinkDocxSelectively' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

One caveat on `CustomXml` and `Glossary`: a content control can carry a `w:dataBinding` into a data island. Morph, as Word, shows what the island says, and what is cached inline in `word/document.xml` once the island is gone. Where the two have drifted apart, removing the island changes what both show. A control whose bound value is blank shows its placeholder, which is in the glossary unless the document already shows it.


### Recompressing images

`DocumentCleaner` never touches `word/media`, which is where the bytes usually are: across this repository's test corpus images account for 29.9 MB of 57.3 MB, or 48% on disk. `ImageCompressor` rewrites them.

Each image is resampled down to the resolution it is actually drawn at, then re-encoded, which also discards EXIF, XMP and ICC metadata. Nothing is guessed: the size comes from the drawing that places the image, so a picture cropped to half its width is credited with the pixels the crop implies, one used in several places is sized for the largest, and one inside a scaled group is sized after the group's transform. An image no drawing states a size for is re-encoded but never resampled — there is nothing to say how many pixels it needs.

**A part is only ever replaced by a smaller one.** Re-encoding that comes out larger is discarded and the original kept, so no image can end up both worse and bigger.

<!-- snippet: CompressImages -->
<a id='snippet-CompressImages'></a>
```cs
// Resamples every picture down to the resolution it is actually drawn at, and
// re-encodes it. A picture is only ever replaced by a smaller one, and the file
// is left byte-for-byte untouched when nothing got smaller.
var result = ImageCompressor.Compress("document.docx");

Console.WriteLine($"Saved {result.Saved} bytes across {result.Images.Count} images");
```
<sup><a href='/src/Tests/ReadmeSamples.cs#L363-L372' title='Snippet source file'>snippet source</a> | <a href='#snippet-CompressImages' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

Formats that cannot survive a raster round trip are copied across untouched: SVG, EMF and WMF metafiles, JPEG XR (`.wdp`), GIF, TIFF and BMP. Nothing keys off the file extension either — image parts are found through `[Content_Types].xml` and sized through DrawingML, so `.xlsx` and `.pptx` are handled by the same walk.

<!-- snippet: CompressImagesSelectively -->
<a id='snippet-CompressImagesSelectively'></a>
```cs
// Report what a package is carrying without touching it. RenderedDpi is the one
// to look at: an image far above the target is holding pixels nothing can show.
foreach (var image in ImageCompressor.Inspect("document.docx"))
{
    Console.WriteLine($"{image.PartName} {image.Width}x{image.Height} at {image.RenderedDpi:F0} DPI");
}

// Word's Compress Pictures defaults to 220 DPI for print, which is a safer target
// if the document is going to be printed rather than read on screen.
ImageCompressor.Compress(
    "document.docx",
    new()
    {
        TargetDpi = 220,
        JpegQuality = 85,

        // Opt in to writing opaque PNGs out as JPEG. Lossy, and it renames the package
        // part, but for photographic content it is much the largest saving available.
        ConvertOpaquePngToJpeg = true
    });

// Stream overloads write the compressed package to any destination.
using var source = File.OpenRead("document.docx");
using var target = File.Create("document-small.docx");
ImageCompressor.Compress(source, target);
```
<sup><a href='/src/Tests/ReadmeSamples.cs#L377-L405' title='Snippet source file'>snippet source</a> | <a href='#snippet-CompressImagesSelectively' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

The encoding is done by an `ImageCodec`, because the core `Morph` package has no imaging dependency. Referencing `Morph.ImageSharp` or `Morph.Skia` is enough for one to be found — ImageSharp is preferred, since SkiaSharp's PNG encoder exposes no compression level. Set `ImageCompressionOptions.Codec` to supply a different one.

**On what to expect.** Word downsamples pictures as it inserts them, so a document Word wrote has usually already had this done to it: over the whole corpus the defaults recover 5.9% of image bytes and 2.9% of the files, resampling 134 images of 464 and finding no gain at all in 322. The case worth reaching for this over is the other one — a document where *Do not compress images in file* was set, or that came from some other producer, where a 4000 pixel photograph is shown two inches wide. That is 2000 DPI against a 150 DPI target, and the picture loses 99% of its pixels without losing anything visible.


## Configuration Options

| Option | Type | Default | Description |
|--------|------|---------|-------------|
| `Dpi` | int | 150 | Image resolution in dots per inch |
| `Pages` | PageRange? | null | Emit only this 1-based inclusive page range |
| `Crop` | PageCrop | `FullPage` | How much of the paper page each image covers |
| `SheetPagination` | SheetPagination | `PrintLayout` | How an Excel workbook is divided into images |

`Crop` takes `FullPage` (the whole sheet), `ContentBox` (the margins dropped, and the header and
footer with them) or `ContentBoxWithHeaderFooter` (the side margins dropped, the bands kept). It
crops rather than re-lays-out, so pagination and line breaking never move and `Dpi` still governs
the scale — what falls outside the rectangle is not emitted, including any page-anchored art that
bleeds past the content box.

`SheetPagination` is read by the Excel converters. `PrintLayout` draws a workbook as it prints:
each sheet on its own paper size and orientation, scaled as its page setup asks, a long sheet
running onto further pages. `OnePagePerSheet` draws each visible sheet whole, as one image:

<!-- snippet: SheetImages -->
<a id='snippet-SheetImages'></a>
```cs
var converter = new SkiaExcelConverter();

var options = new ImageExportOptions
{
    // One image for each visible sheet, as large as what the sheet holds, rather than
    // the pages the workbook would print as.
    SheetPagination = SheetPagination.OnePagePerSheet
};

var sheets = converter.ConvertToImageData("workbook.xlsx", options);
```
<sup><a href='/src/Tests/ReadmeSamples.cs#L97-L110' title='Snippet source file'>snippet source</a> | <a href='#snippet-SheetImages' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

Nothing a sheet says about printing applies then: not its paper, orientation or margins, not its
print area, print titles or page breaks, and not its scale or fit-to-page. The grid is drawn at its
own size from the first used cell to the last, with whatever is drawn on the sheet, and the image
is as large as that comes to at `Dpi`. The Nth image is always the Nth visible sheet, so a visible
sheet with nothing on it is still an image, of one empty cell, as is a tab that is not a grid, such
as a chart sheet. `Pages` chooses among the sheets. A sheet that comes to more pixels than an image
can hold is an `InvalidOperationException` rather than a sheet broken in two.

A formula cell prints the value Excel last saved with it, not a value worked out afresh, so a
workbook renders as Excel last showed it. Excel always saves those values. A file written by a
library that saves formulas without their results (openpyxl, for one) prints such cells empty:
open and save it in Excel first, or have the library write the values too. The one exception is
conditional formatting: Morph works its rules out itself, from the values saved, to decide which
cells they apply to. A rule that depends on the day (`TODAY()`, or "a date occurring") is left out.

Font-related options (`FontDirectory`, `FontFallback`, `DefaultFont`, `FontWidthScale`, `DeterministicRendering`) are documented in [docs/fonts.md](docs/fonts.md).


## Icon

[Impossible Star](https://thenounproject.com/icon/impossible-star-3612694/) designed by [Rflor](https://thenounproject.com/creator/rflor/) from [The Noun Project](https://thenounproject.com).
