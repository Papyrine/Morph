# Morph.Web

A Blazor WebAssembly single-page app that converts a Word `.docx`, Excel `.xlsx` or PowerPoint `.pptx`
file to **PNG**, **PDF**, **HTML**, **Markdown** or **plain text** — entirely in the browser. No file ever
leaves the device. Modelled on the [GeoConvert](https://github.com/Papyrine/GeoConvert) web app (layout,
theming, testing and deployment).

## What lives here, and what doesn't

The converter itself is **not** in this project. It is the `MorphConverter` component from
[`Morph.Blazor`](../Morph.Blazor/readme.md), the reusable package other apps consume — upload panel,
page preview, format picker, options, result pane and download, plus the conversion services, fonts,
samples, stylesheet and JavaScript behind them, all shipped as static web assets. PDF is
[`Morph.Blazor.Pdf`](../Morph.Blazor.Pdf/readme.md), which `Program.cs` adds with `AddMorphPdf()`.

This project is the **shell** around it: the header with its Convert | View | Edit links, the light/dark theme
toggle ([`ThemePreferenceService`](Services/ThemePreferenceService.cs)), the footer's version /
payload-size / RAM readouts, the routing, and the app-level stylesheet in `wwwroot/css/app.css`. The start
in `wwwroot/index.html` is [BlazorBoot](https://github.com/SimonCropp/BlazorBoot)'s: it retries a framework
download that fails, shows on the loading screen which build is loading and how much of it is in, and says
there why the app could not start; `app.css` colours that screen through its `--blazor-boot-*` properties.
Each page is three lines — the home page hosts the converter:

```razor
@page "/"
<PageTitle>Morph — Office Converter</PageTitle>
<MorphConverter />
```

`/view` the package's `MorphViewer`, which shows a file the way a browser shows a PDF — pages rendered
on demand with selectable text, a thumbnail sidebar, zoom, find, presentation mode and printing, and,
for a Word document, a review pane for its comments and tracked changes:

```razor
@page "/view"
<PageTitle>Morph — Office Viewer</PageTitle>
<MorphViewer ShowSamples="true" />
```

and `/edit` the package's `MorphEditor`, a word processor in the image of Word: a File menu (new, open,
save, export, print), a ribbon (styles, lists, indent, alignment, spacing; page breaks, tables, pictures,
links; a table's rows and columns; track changes and comments; find and replace; word count), the text
typed where it stands on the page, and a status bar:

```razor
@page "/edit"
<PageTitle>Morph — Word Editor</PageTitle>
<MorphEditor ShowSamples="true" />
```

Every icon, the header's theme toggle included, is Lucide's through IconifyBundle. The app references
`IconifyBundle.Lucide` itself as well as through the package: a pack's generator compiles in only the
icons a project names, and it runs in each project that references the pack.

The two stylesheets divide the same way: `_content/Morph.Blazor/morph.css` draws the converter,
`css/app.css` draws the shell and maps this app's palette onto the package's `--morph-*` custom
properties — which is what carries the dark theme through to the component.

## Live behaviour

Upload a file (or click one of the three **Sample** buttons), see each page rendered as a live preview,
pick an output format, and download. Every input converts to every output, so the source only selects
which of Morph's converter families the bytes route through — see
[`ConversionService`](../Morph.Blazor/Services/ConversionService.cs), which switches on the
[`InputFormat`](../Morph.Blazor/Services/InputFormat.cs) detected from the file extension (the browser's
reported MIME type is unreliable for Office files). A workbook paginates into printed pages and a deck
renders one page per slide, so the upload panel's count reads "3 pages" or "12 slides" off
[`InputFormatInfo.PageNoun`](../Morph.Blazor/Services/InputFormatInfo.cs).

On a wide viewport (≥1200px) every non-PNG format also renders its actual output in a pane beside the page
preview — PDF and HTML in an iframe (blob URL), Markdown and plain text inline — converted on selection
and cached per format for the life of the document (a download of the same format reuses the cached
bytes). The Markdown view swaps each embedded base64 image payload for a short size note
([`MarkdownPreview`](../Morph.Blazor/Services/MarkdownPreview.cs)); the downloaded `.md` keeps the full
data URIs.

## Backend choice — ImageSharp, not Skia

`Morph.Blazor` references **`Morph.ImageSharp`**, and `Morph.Blazor.Pdf` references **`Morph.Pdf`**. They use
one converter trio per input:

- `ImageSharpDocumentConverter` / `ImageSharpExcelConverter` / `ImageSharpPowerPointConverter` render to
  PNG. ImageSharp is pure-managed, so it runs in WebAssembly with no native assets. The Skia equivalents
  are deliberately avoided — SkiaSharp needs a native `browser-wasm` build the NuGet packages don't ship.
- `PdfDocumentConverter` / `PdfExcelConverter` / `PdfPowerPointConverter` render to PDF with Krilla, whose
  native library is linked into this app's own `.wasm`. That is why PDF is apart from `Morph.Blazor`: an app
  that references only `Morph.Blazor` links nothing native.
- `DocumentConverter` / `ExcelConverter` / `PowerPointConverter`'s static `ConvertToMarkdown` /
  `ConvertToHtml` (in core `Morph`) produce the text outputs (HTML ships as a self-contained document —
  styles inline, images embedded as data URIs); plain text is written from the parsed document by
  core's internal `TextExporter`, through `ConversionService.ToText`.

## Fonts

Rendering needs real font files, and a browser has none of its own. The four **Aptos** faces (400/700,
upright/italic) ship with `Morph.Blazor` as static web assets, are fetched once, and are written into the
WASM in-memory filesystem; that directory is handed to **every** converter via
`ExportOptions.FontDirectory`, with every unresolved family mapped to Aptos. So any file renders —
its own fonts (Calibri, Times New Roman, "Aptos Light", …) **substituted with Aptos**; layout and
structure are preserved, exact glyph shapes are not. Shipping the real Microsoft fonts to a public site
isn't an option. See [`FontStore`](../Morph.Blazor/Services/FontStore.cs) and
[`ConversionService`](../Morph.Blazor/Services/ConversionService.cs).

Why a directory rather than the fonts embedded in `Morph.dll`: the renderers, given no
directory, walk an OS-font fallback chain that throws in the browser (and on a clean CI runner) the
moment a document names a weight the embedded set doesn't include. A pinned directory sidesteps that.
The text exports (HTML, Markdown, plain text) rasterise nothing but are handed the directory too: Excel's
column-width unit is the widest digit of the workbook's body font, so a sheet's `td` widths come out of
whichever face resolves — left to the OS the same workbook exports different columns on every machine.

`index.html` preloads the four faces from `_content/Morph.Blazor/fonts/` so the download starts during
the WASM boot rather than after it.

## Single-threaded runtime

`WasmEnableThreads` is deliberately **not** set. The multithreaded runtime needs `SharedArrayBuffer` —
i.e. a cross-origin-isolated page — and a service-worker shim can't reliably guarantee that isolation
across every serving context; when it isn't isolated the threaded runtime aborts at startup
(`mono_wasm_register_ui_thread` stack-bounds assertion). The single-threaded runtime boots reliably
anywhere with no isolation and no service worker. (The app does relink natively, for the Krilla PDF archive
that `Morph.Blazor.Pdf` brings, so it needs the `wasm-tools` workload.)

The trade-off: a conversion runs on the UI thread, so the page is briefly unresponsive while it works.
Each conversion is still wrapped in `Task.Run`, which yields once so the "Rendering…" state paints before
the compute begins — the spinner shows, then a short freeze, then the result. For 1–3 page documents
that's a blink.

Trimming is **on** (`PublishTrimmed=true`) for everything: the BCL, the Components framework, Morph's own
assemblies and the conversion libraries (OfficeOpenXml, AngleSharp, ImageSharp), which all
declare themselves trimmable. They were once rooted whole; dropping the roots took 926 KB (Brotli) off the
download with every browser test still passing. What a publish of the package needs (for AOT) lives in
`Morph.Blazor/build/Morph.Blazor.targets` and ships inside that package, so every consuming app gets it;
this app imports the file by path, because a `ProjectReference` doesn't pick up a referenced project's
MSBuild assets the way a `PackageReference` does.

## Deployed AOT-compiled

The site at morph.papyrine.org is compiled ahead of time: `.github/workflows/deploy-blazor.yml` publishes
with `-p:RunAOTCompilation=true` on pushes to main and manual runs. Nothing in this project turns AOT on,
so local builds, `Morph.Web.Tests`' own publish and pull requests stay interpreted; the deploy's
`test-aot` job runs the browser tests against the AOT app before it goes out.

What it buys and costs, measured 2026-10-23 with pages drawn as SVG:

| | interpreted | AOT |
| --- | ---: | ---: |
| an edit handed in, 18-page business plan, until idle | 2.5 s | 0.53 s |
| the same document opened, to its first page | 4.1 s | 1.6 s |
| download, gzip (what GitHub Pages serves) | 10.5 MB | 33.5 MB |
| first visit at 50 Mbps / at 10 Mbps | 2.5 s / 9.7 s | 7.9 s / 30.4 s |
| a visit with everything cached | 0.6 s | 1.3 s |
| publish | ~1 min | 15–25 min |

The table was measured with all of the app compiled. Since 2026-10-25 it is not (see below), so the AOT
download is smaller than shown. Of the AOT timings, only the edit has been measured since: it matches.

AOT compiles the app's code into `dotnet.native.wasm`, so any change to it gives that file a new fingerprint
and a returning visitor downloads it again after each deploy. Compiled whole, the file was 113 MB (28 MB
gzip), and WebKit's page process peaked at about 1 GB booting it, so on an iPhone the app never started.
`Morph.Blazor/build/Morph.Blazor.targets` now leaves the conversion libraries interpreted, except
SixLabors.Fonts, and until the move to OfficeOpenXml (2026-12-26) DocumentFormat.OpenXml.Framework, which is no
longer an assembly of its own. That gave 41 MB (12.6 MB gzip), booting at about 530 MB; it is 51.5 MB (15.9 MB
gzip) now, and was 52.2 MB right before the move. The timings below are from before it. Interpreted code is slower where it is hot. Interpreting ImageSharp
made everything it draws 2.7x slower than the interpreted build, so the sample handed in an edit in
440 ms rather than 265. That was its SVG illustration, rasterised through ImageSharp on every edit; pages
drawn as SVG now write such a picture as paths the browser draws, and the sample hands in in 96 ms
(2026-12-05). The business plan's edits match the all-compiled build. The two workarounds AOT needs, each for
a Mono compiler bug, live in the same targets: SixLabors.Fonts' calling-convention attributes trimmed, and
`MONO_INTERPRETER_OPTIONS=-precise`. Like the interpreted list, they reach any other app that AOT-compiles the
package. Turning AOT off is deleting the property from the publish line.

An AOT publish run locally leaves its assemblies, IL stripped, in `obj/Release`, and the next interpreted
publish (`dotnet build src/Morph.Web.Tests -c Release`) reuses them: the app it serves then never starts.
Delete `src/Morph.Web/obj/Release` between the two.

## In Morph.slnx, but excluded from the container build

`Morph.Web` and `Morph.Web.Tests` are in `src/Morph.slnx`, but — like `RenderHelper` — marked
`<Build Solution="Release|*" Project="false" />`, so they're skipped in **Release** solution builds. The
canonical rendering suite builds inside a pinned `linux/amd64` Docker image with no `wasm-tools` workload
(its full-solution build is `dotnet build src -c Release`), where a Blazor WASM project can't build. The
exclusion keeps that container flow untouched. The web projects still build locally in Debug and are built
by path (`dotnet build src/Morph.Web.Tests`) in `.github/workflows/deploy-blazor.yml`.

`Morph.Blazor` and `Morph.Blazor.Pdf` are **not** excluded: they are plain class libraries rather than Blazor
WASM apps, so they need no `wasm-tools` workload and build — and pack — everywhere, including that container
and the NuGet publish workflow. (The app that references `Morph.Blazor.Pdf` is what links its native library.)

## Run locally

The single-threaded runtime needs no cross-origin isolation, so **any** static host serves it — no COOP/
COEP headers, no service worker. Publish and serve the output:

```bash
dotnet publish src/Morph.Web -c Release -o publish
# then serve publish/wwwroot with any static file server
```

For development, `dotnet run --project src/Morph.Web` (or an IDE's Run) serves the app through the
`Microsoft.AspNetCore.Components.WebAssembly.DevServer` package the project references. Without that
package the SDK falls back to `WasmAppHost`, which answers every request, `/` included, with a 404. The
snapshot tests below spin up a host and drive the app, so they're the easiest way to see it exercised
end-to-end.

## Test

Tests live in `src/Morph.Web.Tests` (TUnit + bUnit + Verify + Playwright), mirroring GeoConvert. They run
on **Windows only**, here and in CI: they are browser tests, and the screenshot snapshots are recorded on
Windows.

```bash
# Build (also publishes the Blazor app the Playwright tests serve) and run.
dotnet build src/Morph.Web.Tests --configuration Release
dotnet src/Morph.Web.Tests/bin/Release/net11.0/Morph.Web.Tests.dll
```

Most of what they cover now lives in `Morph.Blazor` rather than here; they stay in this project because
they also drive the published app end to end.

- **bUnit** component/markup snapshots (deterministic; committed `.verified.html`/`.txt`), including the
  package's own `MorphConverter`, `ExportOptionsPanel`, `FormatSelector`, `ConversionProgress` and
  `ErrorPanel`.
- **Service** tests over `ConversionService`, parameterised across all three inputs
  (each of DOCX/XLSX/PPTX → each format) against the bundled samples in
  [`Sample`](../Morph.Web.Tests/Sample.cs).
- **Playwright** end-to-end snapshots that boot the real WASM runtime (single-threaded, per the section
  above), upload a document, render a preview, and download PDF (exercising the in-memory font path).
  `SampleRendersPreview` runs for all three inputs, because each routes through a different Morph parser
  and the published build is trimmed — a parser that lost a reflected-on type fails only there. Page
  screenshots compare via SSIM, so sub-pixel platform drift is tolerated.
- **Playwright** viewer and text-layer tests (`SnapshotTests.Viewer.cs`): a copied preview page equals
  the builder's text; each format opens in `/view`; zoom re-renders at a higher DPI; navigation,
  rotation and thumbnails; find across a line break; download returns the original bytes; print lays out
  every page and cleans up (the dialog stubbed); and every line of the layer sits on its drawn position at
  100% and 200%.
- **Playwright** review tests (`SnapshotTests.Review.cs`): a comment's range is highlighted on the page;
  accepting every change redraws the page and downloads the edited file, and undo brings the changes
  back; text selected on a page becomes a comment on exactly that text; a click on revised text chooses
  its card. These are the only tests the viewer script's review code runs under.
- **Playwright** editing tests (`SnapshotTests.Edit.cs`), in `/edit`: a click opens the paragraph it is
  in with the caret where the click was; what is typed changes the page and the saved file; Enter splits
  a paragraph and Backspace at its start joins it back; the ribbon formats what is selected in the editor
  and what is selected on the pages; a style, a list, a page break and a table from the ribbon land where
  the caret was and typing goes on there; find and replace; a new document is blank and takes typing;
  typing under Track changes is a change in the review pane; an arrow key at a paragraph's edge goes on
  to the next. These are the only tests `morph-edit.js` runs under.

To reset a snapshot after an intentional change, review then rename the `*.received.*` to `*.verified.*`.

## Deploy

`.github/workflows/deploy-blazor.yml` runs the tests in a Windows job, publishes in a Linux one (with the
source `<base href="/">`, since the custom domain `morph.papyrine.org` serves the site at its root), and,
once both have passed, pushes to GitHub Pages on every push to `main`.

GitHub Pages has no rewrite rules, so the workflow copies `index.html` to `edit.html` and `view.html`, which
Pages serves for `/edit` and `/view`, and to `404.html`, which it serves with a 404 for any other address. A
page added to the app needs its route added to that step: without it the page still opens, from `404.html`,
but with a 404 status.
