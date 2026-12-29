# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## Project Overview

Morph is a .NET library that converts Microsoft Word DOCX documents or HTML content into PNG images, PDF, semantic HTML, or Markdown. Either input can produce any of the four outputs. **All public types live in the single `Morph` namespace** — including the backend and PDF assemblies.

- **DOCX in** — `DocumentConverter` is the abstract base and carries the static `ConvertToHtml` / `ConvertToMarkdown` exporters. Its concrete subclasses `SkiaDocumentConverter` / `ImageSharpDocumentConverter` add `ConvertToImages` / `ConvertToImageData`. `PdfDocumentConverter.ConvertToPdf` (in `Morph.Pdf`) produces PDF.
- **HTML in** — `HtmlConverter` mirrors that shape: static `ConvertToHtml` / `ConvertToMarkdown`, with `SkiaHtmlConverter` / `ImageSharpHtmlConverter` for images and `PdfHtmlConverter.ConvertToPdf` for PDF. HTML parsing is async (AngleSharp), so these return `Task`.
- **Parse once, export many** — `WordDocument` / `HtmlDocument` parse the source a single time and expose `ExportToHtml` / `ExportToMarkdown`, plus `ExportToPdf` as an extension method from `Morph.Pdf`. Prefer these when emitting more than one format.
- **Options** — one record per format, all deriving from the abstract `ExportOptions` (which holds the shared font knobs): `ImageExportOptions`, `HtmlExportOptions`, `MarkdownExportOptions`, `PdfExportOptions`.

## Build & Test Commands

Tests must produce bit-identical output across machines because the suite compares rendered PNGs to checked-in Verify baselines. To guarantee that, all tests run inside a pinned `linux/amd64` Docker image defined by `Dockerfile.test`. **This is the canonical way to run tests — invoking `dotnet test` on the host will produce subpixel drift on a different OS/CPU and fail the Verify comparison.**

```bash
# Run the full scenario + spec suite in the container
./scripts/test.sh

# Run a specific test class (TUnit treenode filter, passed through to dotnet)
./scripts/test.sh dotnet run --project src/Tests --configuration Release \
    -- --treenode-filter "/*/*/SkiaScenarioTests/*"

# Run the static-setting tests (separate single-threaded project)
./scripts/test.sh dotnet run --project src/StaticSettingTests --configuration Release

# Open an interactive shell inside the container
./scripts/test.sh bash

# Build only (no tests)
./scripts/test.sh dotnet build src --configuration Release
```

The wrapper builds `morph-test:latest` on first run, reuses it afterward, mounts the working tree at `/src`, and caches NuGet packages in `./.nuget-cache/` (gitignored). It rebuilds the image by itself when `Dockerfile.test` or the Playwright version changes — it stamps a hash of both on the image as a label and compares — so `MORPH_REBUILD=1` is only needed to force one anyway. `MORPH_IMAGE_READY=1` skips that check entirely, for a caller that built the image itself (CI does).

**Bump `global.json` and `Dockerfile.test`'s `FROM` together.** The image's only SDK is the one its `FROM` pins, so a `global.json` version it does not have stops every `dotnet` in the container with "A compatible .NET SDK was not found" — main went red that way on 11.0.101, the third time. The wrapper refuses to run, before building anything and even under `MORPH_IMAGE_READY`, while the `FROM` tag and `global.json`'s version are not the same string. To bump the image, `docker buildx imagetools inspect mcr.microsoft.com/dotnet/sdk:<version>` gives the digest to pin.

**If the Docker daemon is not running, stop and ask the user to start it.** Do not start Docker Desktop yourself, and do not work around it by running the scenario suite on the host — the baselines will not match.

### Why the run copies the tree first (`MORPH_DIRECT`)

On a Windows host running the **WSL 2 backend**, Docker Desktop exposes the working tree over 9p/drvfs, which is far slower than the container's own disk — measured here, reading 300 baseline PNGs took 1.54s from the mount versus 0.018s locally, and a *no-op* MSBuild up-to-date check cost ~21s. So `scripts/test.sh` copies the tree to container-local disk, runs there, and syncs changed files back (`scripts/container-run.sh`). That alone took the full suite from **4m34s to 2m15s** when it landed.

Every mount number in this section is a WSL 2 number. The **Docker VMM** backend mounts over virtiofs instead and is far faster — but *still* not fast enough to make the copy pointless. See *Windows: Docker VMM vs the WSL 2 backend* below.

That copy now **persists between runs** in a Docker named volume, so neither half of the per-run fixed cost is paid twice:

| per run | before | now |
| --- | --- | --- |
| get the tree in (~1.8GB, 8,164 files) | 27s — full `tar` every run | **3.5s** — `rsync`, only what changed |
| build | 14s — `bin`/`obj` thrown away with the container | **3.4s** — incremental |

The volume is keyed on the host path, so clones and worktrees keep their own. **`MORPH_CLEAN=1` discards it** — that is the answer to any suspicion of stale state, and costs one cold run (~22s sync, still no worse than the old `tar`).

This matters most on the narrow filtered runs that dominate iteration, where the fixed cost *was* the wall clock: a 40-test run is now **15.5s** end to end, against the ~45s the same shape measured before. (On Docker VMM the same run is **8.4s**, because the rsync that dominates its fixed cost nearly vanishes.)

`MORPH_DIRECT=1` works in the mounted tree instead, with no persistent copy. Use it on a **Linux host**, where the mount is native and the copy is pure overhead, or when a run must see the live tree. `./scripts/test.sh bash` selects it automatically, since an interactive shell wants the live tree and its `.git`.

One caveat when switching modes: the two keep separate `bin`/`obj`, so the first run after a switch rebuilds. In the mounted tree that rebuild lands on 9p and is slow — the ~93s above included one.

The sync-back is an mtime sweep rather than a fixed list of paths, because the suite writes more than the obvious artifacts — notably `compare.md` / `compare-all-images.md`, which are **tracked** files regenerated by `ScenarioMarkdownGenerator` during the run. Host `*.received.*` files are cleared and replaced from the container's set, so a snapshot that starts passing does not leave a stale `.received.*` behind to corrupt `regenerate-baselines.sh`'s promotion count.

### Windows: Docker VMM vs the WSL 2 backend

Docker Desktop 4.86+ offers **Docker VMM** on Windows as an alternative to WSL 2
(Settings > General > Virtual Machine Manager). It is worth having: the mount goes from
9p/drvfs to **virtiofs**, and the narrow runs that dominate iteration get **1.77x**
faster. Measured 2026-08-18 on Docker Desktop 4.87.0, a 12-core / 32GB host, with both
VMs at 12 cores and within 1.4% on RAM (15,829 vs 16,051 MiB) so the backend was the
only variable.

| | WSL 2 | Docker VMM | |
| --- | --- | --- | --- |
| narrow run (40 tests) | 14.9s | **8.4s** | 1.77x |
| full suite (3,679 tests) | 184.8s | **175.2s** | 1.05x |
| full suite, `MORPH_DIRECT=1` | 407.0s | **239.3s** | 1.70x |
| container start | 0.52s | 0.38s | 1.36x |

The bind mount itself, which is the only surface that actually changed:

| | WSL 2 (`v9fs`) | Docker VMM (`virtiofs`) | |
| --- | --- | --- | --- |
| walk 8,131 files | 1.477s | 0.012s | 123x |
| stat 300 files | 0.400s | 0.003s | 133x |
| read 300 PNGs (75MB) | 0.780s | 0.037s | 21x |
| write 500 files | 1.818s | 0.167s | 11x |
| `rsync` sync-in | 5.124s | 0.079s | 65x |

**The copy is still worth it.** This is the load-bearing result, because a 65x faster
mount reads like a reason to delete `container-run.sh`. It is not: `MORPH_DIRECT=1` is
still **37% slower** than the copy path under Docker VMM (239s vs 175s). VMM narrows the
gap from 2.2x to 1.37x without closing it, so the copy stays the default on Windows under
either backend.

**Most of the mount speedup is caching, not raw throughput.** On a genuinely cold walk
virtiofs is only ~1.8x faster (0.806s vs ~1.45s). The 100x+ figures are warm, and they
are warm because virtiofs lets the guest kernel hold the dentry cache while 9p does not —
WSL 2's three repeats were flat (1.452 / 1.477 / 1.573) where VMM's collapsed
(0.521 / 0.011 / 0.012). Since every run walks the same tree, warm is the case that
matters, but do not quote the warm ratio as throughput.

The full suite barely moves (1.05x) because it is CPU-bound rasterisation against
container-local ext4, which the backend does not touch. Only the fixed cost changes,
which is why the narrow run — nearly all fixed cost — improves 1.77x.

**Setup, and three ways it bites:**

1. **File sharing is manual.** Docker VMM shares no host path unless it is listed in
   Settings > Resources > File sharing; add the repo directory there. Without it a bind
   mount **hangs indefinitely rather than erroring** (killed at 2 minutes here). The
   documented *"file is not shared from the host"* error only appears for some paths, so
   a hanging `docker run` is the symptom to recognise.
2. **Memory is manual.** WSL 2 sizes itself from `.wslconfig` — absent, it took ~15.8GB
   here. Docker VMM uses Settings > Resources > Memory, which **defaults to 2GB**, below
   Docker's own 4GB minimum for VMM. The memory slider does not exist while WSL 2 is
   selected, so the order is: switch backend first, then set memory, then restart again.
3. **Switching means a fresh VM disk.** Images and named volumes do not migrate:
   ~141s to rebuild `morph-test:latest`, plus a 2.1GB NuGet restore into a new cache
   volume on the first build. Budget ~5 minutes, once.

Docker VMM is still **Beta**. `useLibkrun` is the settings field that tells you which
backend is live (`wslEngineEnabled` still reads `true` under VMM and means nothing); the
kernel is the independent tell — `...-microsoft-standard-WSL2` vs `...-linuxkit`.

To re-measure after a Docker Desktop upgrade, or to evaluate any other backend change,
use `scripts/vmm-bench/` — see its README. It records the controls (container-local ext4
and pure CPU) that prove two runs were comparable, which is what makes a result like
"1.05x on the full suite" trustworthy rather than noise.

### Apple Silicon: enable Rosetta

On Apple Silicon (`arm64`), Docker Desktop must be configured to use Rosetta for `linux/amd64` emulation, **not** QEMU. QEMU's user-mode emulation crashes .NET 10's MSBuild with an `AccessViolationException` in its string-intern cache (SIGABRT mid-build). Rosetta is stable and ~native speed.

1. Docker Desktop → Settings → General → enable **Use Rosetta for x86/amd64 emulation on Apple Silicon**.
2. Restart Docker Desktop.
3. Confirm by running `./scripts/test.sh dotnet build src --configuration Release` — it should complete in ~30s. If it aborts with `qemu: uncaught target signal 6`, Rosetta is not active.

### Regenerating baselines after a rendering change

When a deliberate change to the converter is expected to shift output, regenerate `*.verified.*` files **inside the container** using:

```bash
./scripts/regenerate-baselines.sh
```

The script deletes existing `results_*.verified.*` snapshots, runs the suite once (expected to fail and produce `*.received.*` files), promotes the received files to verified, then re-runs to confirm stability.

### Running outside the container

Non-scenario unit/spec tests do not depend on rendering output and can be run directly with `dotnet test src/Tests --treenode-filter ...` for fast iteration on a machine that has the .NET 10 SDK installed. But any test that touches `SkiaScenarioTests` or `ImageSharpScenarioTests` **must** use the container — the Verify comparison will fail on any machine whose rasterization diverges from the linux/amd64 baseline (which is everywhere except inside this image).

### Known papercut: file mode flips

Docker Desktop's bind-mount layer on macOS occasionally flips file modes from 644 to 755 on files near the container's writes (e.g. `.editorconfig`, `src/Shared.sln.DotSettings`). Content is unchanged. Restore with `git checkout -- <file>` after a test run if it happens.

### TUnit filter syntax (`--treenode-filter`)

TUnit uses `--treenode-filter`, not `--filter`. The filter path format is:
```
/{assembly}/{namespace}/{class}/{method}
```

Parameter values are **NOT** part of the filter path — they only appear in the display name, which is not filterable. Wildcards (`*`) work in any segment but `**` is only allowed as the final segment.

```bash
# Run only the scenario test classes (skip the ~540 spec/unit tests)
./scripts/test.sh dotnet run --project src/Tests --configuration Debug \
    -- --treenode-filter "/*/*/*ScenarioTests/*"

# Run only the Skia scenario tests
./scripts/test.sh dotnet run --project src/Tests --configuration Debug \
    -- --treenode-filter "/*/*/SkiaScenarioTests/*"
```

**To target a single parameterized scenario (e.g. `cover-letters/02` alone)** — since the filter can't match parameter values, temporarily narrow `GetScenarioDirectories()` in `SkiaScenarioTests.cs` / `ImageSharpScenarioTests.cs`:
```csharp
.Where(_ => _.EndsWith(@"cover-letters\02\input.docx"))
```
Then combine with `--treenode-filter "/*/*/*ScenarioTests/*"` to skip the spec tests. Revert the `Where` when done.

Brackets (`[...]`) in treenode filters are for property-bag filters (e.g. `[Category=Foo]`), not parameter matching — don't confuse them with LINQ-style filtering.


**Prerequisites:** Docker Desktop (with Rosetta enabled on Apple Silicon — see above). The container ships its own .NET SDK matching `global.json`; no host install is required for the canonical workflow. For host-side `dotnet test` shortcuts, the host needs .NET SDK 10.0.300+ locally; see `global.json` for the exact pin. Tests load fonts from the bundled `src/Fonts/` directory via `ExportOptions.FontDirectory`, so no OS-level font install is needed.

### After a push

You should not need to wait for the GH Pages deploy (`deploy-blazor.yml`): the Build workflow (`build.yml`) is the
one to wait for.

## Architecture

The conversion pipeline is **Parse → Layout → Paint**, split across multiple assemblies. Every rendered
output — DOCX or HTML in, PNG or PDF out — runs the one shared layout engine described below; the older
per-backend Parse → Render path is deleted. The text exporters (HTML/Markdown) deliberately reflow instead
and never paginate.

**Core** (`src/Morph/`): the model (`ParsedDocument` and the `DocumentElement` hierarchy, one type per file under `src/Morph/Parsing/`), shared rendering base (`RenderContextBase`, `FontCacheLoader`, `FontHelpers`, `TableLayout`), the `ExportOptions` records, `ConversionResult`, the text exporters (HTML/Markdown), **and both parsers**:
- **DOCX** (`src/Morph/OpenXml/`): `DocumentParser` reads OOXML via OfficeOpenXml and builds a `ParsedDocument`. It is a partial class split by subject — `DocumentParser.cs` holds the state, the entry points and the document-level settings, and `.Styles`, `.Sections`, `.Paragraphs`, `.Tables`, `.Runs`, `.Drawings`, `.Shapes` and `.Embedded` (a Word or RTF file in a `w:altChunk`) the rest — and the pure helpers beside it are static classes of their own: `TableStyleParser` (a table style's basedOn chain and conditional flags), `BorderParser`, `BlipReader` (opacity, duotone, crop, tile, clip — shared with the PowerPoint shape parser), `NumberingParser`, `FieldParser`, `MathParser`, `AccumulatedTransform` (nested-group transforms), plus `ShapeParser`, `InkParser`, `ThemeParser` (which also resolves scheme colours) and HTML (AltChunk). `Embedding/` reads the files of a `w:altChunk`, with `src/Morph/Mime/` for an MHT one and `src/Morph/Rtf/` for an RTF one, which it makes a Word file of (`WordDraft`).
- **HTML** (`src/Morph/Html/`): `HtmlParser` converts HTML to `DocumentElement` trees via AngleSharp. `HtmlConverter` is the abstract base for HTML→raster converters.

Because both parsers live in core, `Morph` depends on both `OfficeOpenXml` and `AngleSharp`, and every downstream assembly transitively drags both.

**The layout engine** (`src/Morph/Layout/`): one backend-independent pagination —
`CanonicalParagraphMeasurer` measures from the font's own OpenType metrics, `Fragmenter` paginates into a
retained `LaidOutDocument` of absolutely-positioned `PlacedItem`s, and each backend's thin `<Backend>Painter`
draws that tree without measuring or breaking anything. **This is the ONLY path to a rendered page —
PNG, PDF and every backend.** The production renderers that preceded it (`SkiaPageRenderer`,
`ImageSharpPageRenderer`, both `TextRenderer`s, `PdfTextEngine`, `PdfPageRenderer` and the
`PageRendererBase` under them) were deleted in 2026-08 once the engine covered the whole corpus and the
PDF flip landed at aggregate +0.0017 against Word. All three backends therefore paginate identically —
the three-way page-count divergence the engine was built to end is over. There is no fallback path and no
engine kill switch. See `docs/layout-engine.md` — the architecture reference for this subsystem, plus the
landing history of how it got there.

**Rendering backends** — each is a thin drawing layer over the engine: the `<Backend>Painter` draws the
`LaidOutDocument`, the `<Backend>RenderContext` owns the drawing primitives and font/image caches, and the
`<Backend>WordArtDrawer`/`<Backend>WordArtRasterizer` pair draws WordArt (the rasterizer feeds PDF
embedding). The public entry-point converters live here too (DOCX→PNG and HTML→PNG in the same assembly):
- **SkiaSharp** (`src/Morph.Skia/`): SkiaSharp + Svg.Skia. Entry points `SkiaDocumentConverter` (DOCX→PNG) and `SkiaHtmlConverter` (HTML→PNG).
- **ImageSharp** (`src/Morph.ImageSharp/`): SixLabors.ImageSharp / ImageSharp.Drawing / Fonts. Entry points `ImageSharpDocumentConverter` and `ImageSharpHtmlConverter`.

**PDF** (`src/Morph.Pdf/`): `PdfRenderer` plus the DOCX→PDF and HTML→PDF converters, via PdfSharp.
`PdfRenderer` paginates with the shared `Fragmenter` and draws with `PdfPainter`, exactly like the raster
backends; the byte-reproducibility post-processing (`MakeDeterministic` / `TrimPages` / `Normalize`) lives
there too.

**Email** (`src/Morph.Email/`): `EmailConverter` reads `.eml` / Outlook `.msg` (MsgReader) into an
HTML document — a header block with the sender, date, recipients, subject and attachment names, then the
body with its `cid:` images inlined — and imports that as a `.docx` (OfficeOpenXml.Html); `PdfEmailConverter`
renders it through `PdfDocumentConverter`. A package of its own so the readers stay out of `Morph.Blazor.Pdf`'s
browser payload. `PdfEmailConverterTests`: the HTML snapshots and the PDF's text run on any machine, the PDF
snapshots only in the container.

**Blazor** (`src/Morph.Blazor/`): the reusable browser front end, packaged for NuGet as `Morph.Blazor`.
`MorphConverter` is the whole widget (upload → page preview → format picker → download);
`ConversionService` wraps Morph's converters over `byte[]` in / `byte[]` out, and `FontStore` materialises
the bundled Aptos faces into the WASM in-memory filesystem because a browser has no OS fonts. Its
`wwwroot/` ships the stylesheet, an ES module of JavaScript, those fonts and three sample files as static
web assets, served to a host app under `_content/Morph.Blazor/`. It is a plain Razor class library, so —
unlike `Morph.Web` — it builds and packs everywhere, including the linux/amd64 test container. Public
types stay in the single `Morph` namespace like every other assembly, which is why the option-panel
component is `ExportOptionsPanel`: `ExportOptions` is already Morph's own record. See
`src/Morph.Blazor/readme.md`.

**PDF in the browser is `Morph.Blazor.Pdf`** (`src/Morph.Blazor.Pdf/`), and `Morph.Blazor` must reference
neither `Morph.Pdf` nor anything else native. Krilla's `buildTransitive` targets add its browser-wasm
archive to the link of every WebAssembly app that reaches the package, however indirectly, so through
`Morph.Blazor` an app that only edits would be relinked with it, at +4.7 MB, and need the `wasm-tools`
workload. (With the workload installed the SDK relinks any trimmed Release publish, and one with
`InvariantGlobalization` or no time zones always, as the sample's client is: a `wasm-ld` in the log is not
Krilla. Krilla is `Krilla.*.wasm` in `_framework`.) The package is one call, `AddMorphPdf()`, which hands
`ConversionService` a `PdfWriter` (`ConversionService.WritePdfWith`); until then `WritableFormats`, and so
the converter's picker and the editor's File menu, has no PDF, and `ToPdf` throws, naming the package. That
is static, as `ConversionService` is: whether an app writes PDFs is what is linked into it. `Morph.Web` and
the tests (`ModuleInitializer`) add it; `Morph.Wopi.Sample.Client` is the app that does not.
`PdfOutputTests` (StaticSettingTests) and `WopiSampleTests.AnEditorWithoutPdf_LoadsNoneOfIt` pin both halves.

`MorphViewer` is the package's second widget: a browser-PDF-viewer-style view of a `.docx`/`.xlsx`/`.pptx`
(thumbnails, zoom and fit modes, rotation, find, presentation mode, print, download). It rests on
`PagedDocument`, which parses and runs the `Fragmenter` once and writes any page as SVG through
`SvgPainter` (Morph.ImageSharp; the browser draws it, `MorphViewer.VectorPages`, the default) or paints it
at any DPI through `ImageSharpPainter`. `SvgPainter` reads the same tree in the same order as
`ImageSharpPainter`, with each glyph at the x the layout gives it (`PlacedRun.GlyphX`, where Word's pen
draws it) or else the x SixLabors.Fonts lays it at, so a drawing change made to one
painter belongs in the other too. That holds for a picture stored as SVG as well: `SvgPainter.Drawing`
writes the paths of its `SvgDrawing` that `ImageSharpVectorDrawing` fills, rather than embedding a
bitmap, since rasterising one in .NET was most of an edit (the sample's: 240 ms to 96 ms on AOT). It also rests on `TextLayerBuilder`, which reads each page's runs off the laid-out tree into the
selectable text layer (`wwwroot/morph-text.js`) that the converter's preview carries too. Both use Morph
internals: `Morph` and `Morph.ImageSharp` grant `Morph.Blazor` `InternalsVisibleTo`, so a change to the
layout tree (`PlacedItem` kinds, `PlacedRun`) can break the Blazor build — and
`TextLayerBuilderTests.EveryPlacedItemKind_IsAccountedFor` fails on a new item kind, so the layer never
silently drops its text. The viewer's page geometry, zoom and render queue live in `wwwroot/morph-viewer.js`;
.NET renders the pages the script asks for.

The viewer also **reviews** a Word document: a pane lists its comments and tracked changes, and edits them
(accept/reject, add/reply/reword/resolve/delete). Three pieces, and the split between them is deliberate:

- **`src/Morph/OpenXml/Review/`** (core, internal) works on the markup and knows nothing of pages.
  `DocumentReview` reads comments and gathers revision elements into changes, and `FormatWords` says
  what a formatting change did in Word's own words (probed over COM, `FormatWordsTests`); `ReviewEditor` takes a
  file's bytes and returns the edited file's. Its tests are spec tests (`src/Tests/SpecTests/Review/`)
  and run on the host.
- **`Run.Source`** is the join between markup and model: under `captureSources` (which only
  `PagedDocument` asks for) the parser stamps each run with the ordinal of its `w:r` and the position in
  it. `SourceRuns` defines those coordinates and is used by BOTH the parser and `ReviewEditor.Split`, so
  what counts as a position cannot drift between them.
- **`SourceIndex` / `ReviewMap`** (`Morph.Blazor`) tie runs to pages. The layout engine carries no
  source link and must not grow one for the viewer's sake — it measures for every converter. Instead
  `SourceIndex` follows each paragraph's placed lines back through its runs, which works because placed
  text is the paragraph's text less the whitespace a wrap or a justified line dropped. It follows every
  line of the corpus; a paragraph it cannot follow is left unmapped, never guessed at.

`MorphEditor` is the package's third widget: a word processor in the image of Word — a File menu and a
ribbon of tabs over the pages, a status bar under them. It **inherits** `MorphViewer` (`@inherits`) and
draws the viewer's own fragments (`FindBar`, `Body`, `PageNavigation`, …, defined in `MorphViewer.razor`)
under its ribbon; the members its markup binds to are `internal` for that. **Text editing exists only in
the editor**: the viewer's `Editing` is false and MorphEditor's true, and the viewer has no edit toggle or
editing bar. Every icon in the package and the app is Lucide's through IconifyBundle; the pack's
generator runs per project and sees `.razor` markup, compiling in only the icons named. `Morph.Blazor`
references IconifyBundle **build-time only** (`PrivateAssets="all" IncludeAssets="build;buildtransitive"`),
so the generator embeds `Icon` and the used Lucide icons into Morph.Blazor.dll as internal types and the
package depends on no IconifyBundle assembly. Its markup therefore draws icons with
`@IconMarkup.Decorative(Lucide.X)` (Razor binds no internal component, so there is no `<Iconify>` there),
and no IconifyBundle type may appear in its public API (`InputFormatInfo.Icon` is internal). The app
(`Morph.Web`) references the packages normally and uses `<Iconify Value="Lucide.X" />`.

The editor **edits** a Word document's text, on the same footing and with the same split:

- **`src/Morph/OpenXml/Editing/`** (core, internal) works on the markup. `DocumentOutline` reads every
  paragraph of the body, then of the headers, footers and notes (`SourceRuns.Stories`, the order
  `RevisionElements.Roots` keeps, the body FIRST so its ordinals never move) as units — text that can be edited, and the things between it that are
  left as they are (a field, a picture, a note's reference, text a tracked change deleted) — and
  `DocumentEditor` takes a file's bytes and returns the edited file's. A paragraph is rewritten from
  what it NOW READS AS, not from the keys pressed: `TextDiff` works out what differs, per character and
  per run, and only that is changed — so what the editor never showed (bookmarks, comment anchors, a
  run's own spelling of its properties) stays, and a paragraph handed in unchanged changes nothing.
  With `EditOptions.Track` the same differences are written as `w:ins` / `w:del` / `w:rPrChange` /
  `w:pPrChange`. The one place the keys DO count is tracked typing: the open paragraph strikes what
  is deleted in place (morph-edit.js `left`, `joinStruck`) and hands in which text it struck and which
  was typed (`NewItem.Struck` / `Typed`), and `DocumentEditor.Told` reads the steps straight off that,
  so a change lands where the reader made it (WordProbe R-R-1) rather than where `TextDiff` would put
  it; when what the box says is not the old text, the comparison takes over. **An edit of many paragraphs
  reads the document once**: `Find` and `Units` each walk it up to the one paragraph, so an edit that asks
  either in a loop costs the square of the document's length. It makes a `StoryIndex` and asks that
  instead, and `EditScaleTests` compares what an edit of 250 paragraphs allocates with one of 1,000. Its
  tests are spec tests (`src/Tests/SpecTests/Editing/`); `EditCorpusTests` runs it over every document of
  the corpus.
- **`ParagraphElement.Source`** is `Run.Source`'s counterpart for paragraphs: under `captureSources`
  the parser stamps each paragraph with the ordinal of its `w:p`, which is what finds a paragraph with
  no text in it.
- **`EditMap` / `EditSession`** (`Morph.Blazor`) tie paragraphs to pages. `EditMap` reads each
  paragraph's box off the laid-out tree — the engine keeps where a line starts and how wide its text
  is, not the measure it was set in, so the box is worked out from the lines and from the cell or the
  margins they stand in. `EditSession` is one paragraph open: the JSON the script shows, and the
  reading of what it hands back.
- **`wwwroot/morph-edit.js`** is the editor itself: a box laid over the paragraph, set in the face and
  to the width the page drew it, holding a MODEL of the paragraph that every input is applied to
  (`beforeinput` is taken from the browser before it touches the DOM; only an input method's
  composition is read back out of the DOM afterwards). Nothing crosses to .NET while the reader
  types. The box stays up, no longer editable, until the page has been drawn again, so the text never
  flickers back to what it was.

A line break (`w:br`) is a position in `SourceRuns`' coordinates, like a tab: it is typed and deleted
like any character. A page or column break is not.

The ribbon's commands are `DocumentEditor` edits too, in partial files beside the typing ones:
`DocumentEditor.Paragraphs.cs` (style, list, indent, spacing — each a `w:pPrChange` when tracked),
`DocumentEditor.Inserts.cs` (page break, table, picture, link, replace), `DocumentEditor.Tables.cs`
(rows, columns, the table) and `DocumentEditor.TableFormat.cs` (borders, shading, merge and split,
column widths and AutoFit — the cells a selection spans are the rectangle between its two ends, as in
Word, and none of it is tracked); Paragraph and run ordinals run across those parts, and the parser stamps sources across them too
when `captureSources` is on, which is all it takes for a header's, footer's or footnote's lines on a
page to open like the body's (`EditMap` keys blocks by ordinal; a header repeated on every page is a
block that starts the paragraph afresh, which `EditSession`'s skip has to know). An edit that makes a
relationship — a picture's image, a link's address — makes it on the part the paragraph is in
(`Editing.PartOf`). `DocumentEditor.Stories.cs` makes a section's header or footer and puts in
footnotes and endnotes, as Word writes them; `DocumentEditor.Bookmarks.cs` adds, moves and deletes
bookmarks (Word's dialog's name rule, `IsBookmarkName`), and `DocumentOutline.Bookmarks` says where each
starts. `DocumentEditor.ParagraphFormat.cs` is Word's Paragraph dialog (`ParagraphFormat`: indents,
spacing, line rule, pagination switches written only where they differ from the style), and `RunFormat`
carries the Font dialog's underline styles and effects; the dialogs themselves are
`MorphEditor.Dialogs.cs`. Word's formatting marks are drawn by morph-text.js (`setMarks`) as
aria-hidden elements over each page's text layer, so selection and copy never see them; the ruler is
drawn by morph-viewer.js (`setRuler`) from `MorphEditor.RulerModel`, and hands dragged indents back to
`OnRulerIndent`.
`DocumentEditor.Sections.cs` sets a section's margins, orientation and paper and breaks sections (a
section is the paragraphs up to the one whose `pPr` holds its `sectPr`; how a section starts is said
in its OWN `sectPr`, so a continuous break marks the section after it);
`DocumentEditor.Pictures.cs` sizes an inline picture (its
`wp:extent` and its own `a:ext`, as Word writes both), which morph-edit.js's frame and handles ask for; the Font group's look (font, size, colour, highlight, vertical alignment)
is `RunFormat` through the same `Format` as bold, and `ClearFormatting` takes a run's direct look off
but leaves its character style. `DocumentEditor.Atoms.cs` deletes what is not text — a picture, a
break, a field from its beginning to its end, a note's reference with its note — when a rewritten
paragraph leaves it out or a deletion spans it; tracked, its runs are struck (`w:delText`,
`w:delInstrText`) so rejecting puts it back. `DocumentEditor.Moves.cs` moves one past another of its kind (a
picture dragged over a field): those that keep their order still divide `Rewrite`'s stretches, and each
other goes in as a mark the text diff places, then takes the mark's place — struck and inserted when
tracked, a note's reference never moved under tracking. `DocumentEditor.Drop.cs` is drag and drop outside the
open paragraph (`OnEditDrop`, from morph-viewer.js `onTextDrop`): text moved or copied between paragraphs
with Word's word snapping and smart cut and paste (WordProbe M-80 to M-85), a tracked whole paragraph
written as `w:moveFrom`/`w:moveTo`, and Ctrl+drag of a floating picture (`DuplicatePicture`); the open
paragraph's own drags keep the same rules in morph-edit.js (`moveDragged`). A picture in the line is dragged
by the box's own pointer drag (`pictureDrag`), since its press holds the selection and the browser's drag
never starts. What is dragged in from outside is the viewer's (`dragKind` in morph-viewer.js): text or
HTML goes in as a paste (`OnEditDropText`, `DocumentEditor.Paste`), a picture's file as Insert › Picture
(`OnEditDropPicture`), and any other file still opens. Cells selected across a table and dropped on a cell
are pasted as cells (`DocumentEditor.DropCells.cs`, WordProbe T-33). A paragraph's mark dragged with it
does not divide the paragraph it is dropped in only because Word's "Adjust paragraph spacing on paste" is
on by default: a probe run with it off records the opposite (M-81 in `src/word-behavior.md`), so check
`environment.json`'s options when a paragraph rule looks wrong. Undo and Redo name their step as Word's
buttons do: a step's `HistoryStep.Label` comes from the command's `EditorCommand.UndoName` (set as
`editLabel` while it runs), the edit's own (a drop's Move or Copy), or a hand-in's name from the script
(`Typing "abc"`), and only names a probe recorded (WordProbe U-01, U-02) are given. `DocumentEditor.Fields.cs` puts in PAGE, NUMPAGES and
DATE fields and Word's Automatic Table 1 table of contents — whose page numbers only the layout knows,
so the editor lays the edited file out and writes them in (`SetContentsPages`) within the same edit; Update
Table lists what each table's own instruction asks for (`ContentsInstruction`: headings, styles, outline
levels, a table of figures' captions, a bookmark's part), and leaves a table alone whose instruction has a
switch not done there rather than fill it with something else;
`DocumentEditor.Lists.cs` is the Bullets and Numbering libraries (`ListTemplates.Bullets`/`Numbers`,
each differing from the default list in its first level only) and Restart at 1 / Continue numbering;
`DocumentEditor.ParagraphBorders.cs` paragraph borders and shading; `DocumentEditor.FormatPainter.cs`
Format Painter; `DocumentEditor.Pictures.cs` also wraps a picture (`SetPictureWrap`, inline ↔
`wp:anchor`). A floating picture is selected on the page without the layout growing a source link:
the parser stamps `FloatingImageElement.Source` under `captureSources`, and `PagedDocument.Pictures`
finds each placed picture by its image's byte array — the very array the parser read — so an array two
pictures share is not offered. Word's own markup for each was **probed over COM** and is recorded beside the
code: `BuiltInStyles` holds Word's definitions of the styles it builds in, added to a document the first
time one is used, and `ListTemplates` Word's nine-level bullet and number lists. Their tests are
`ParagraphFormatTests`, `InsertTests`, `TableEditTests`, `CharacterFormatTests` and `AtomDeletionTests` under
`src/Tests/SpecTests/Editing/`. A command
acts where the reader is: `editTarget()` in morph-viewer.js hands in the paragraph being typed and says
where its caret was, in paragraph ordinals (`EditSession` gives the script each paragraph's `p`), and
`MorphViewer.Editor.cs` turns that into an `EditTarget`, falling back to the text selected on the pages.
A new document is `wwwroot/blank.docx`: Word's own blank document with its author, rsids and document
ids taken out.

The ribbon's buttons, the verbs its menus offer, Word's keys and the buttons the script handles itself
(`data-edit-command`) are **one table of commands**, `MorphEditor.Commands` (`MorphEditor.Commands.cs`):
each an `EditorCommand` — the name the script hands `OnEditCommand` / `OnEditKey`, its label, icon and
key, and its `Enabled`, `Visible` and `Checked` rules — asked of one `EditorState`, worked out at the
start of each render and again when a command runs, so a key is refused where its button is greyed out.
The markup draws each button from its entry (`Tool`, `MenuItem`) and holds no rule of its own; a menu's
choices (the margins, the colours, the wrap styles) are not commands. A new control is a new entry, which
has to join the table's `all` list as well (`EditorCommandTests.TheTable_HoldsEveryCommand` fails
otherwise), and its rule then shows in `EditorCommandTests`' snapshots. A command that cannot be used is
greyed out, never taken away — only the contextual Table tab comes and goes. Only what is cheap to know
goes in the state: what needs the file read (the caret's page setup, a picture's wrap) is asked by the
menu that shows it, while it is open. The script still binds the keys (`wordKey`) and still keeps bold's
and the alignments' pressed state as the caret moves — crossing to .NET for those would cost a render on
the one WebAssembly thread per caret move — and it tells .NET only when a picture comes to be selected
alone in the open paragraph, or stops being (`OnEditPicture`).

**Menus are data**: a `MenuLine` is a command (its rule greys the line out), a choice, a heading, a
separator, or a submenu of lines, and one fragment (`Menu`) draws every menu that is a list — the
ribbon's dropdowns (`MorphEditor.Menus.cs` makes each where what it offers is known) and Word's
right-click menu. The dropdowns that are pictures — the palettes, the table grid, the list libraries, the
fonts and styles drawn as themselves — keep markup of their own. A right-click (`onContextMenu` in
morph-viewer.js) selects what is under it first — a floating picture, the open paragraph's own place,
text already selected left as it is, or the paragraph there opened as a click opens it — then calls
`OnContextMenu`, and `ContextLines` offers only what belongs to that place, as Word's does (the
ribbon greys out instead, so it never moves); `placeMenu` then keeps the menu inside the editor.
The ribbon gives up room as it narrows the way Word's does, measured rather than at CSS breakpoints:
each group carries `data-priority` (and `data-squeeze` where it can first get smaller) and a `Fold`
button, and `foldRibbon` in morph-viewer.js measures every group whole, squeezed and folded within one
frame, then squeezes and folds in that one fixed order — lowest priority first — skipping a step that
would save nothing, so a narrower ribbon never has more of anything than a wider one. The folding is the
script's alone (`data-fold`, and `data-open` for a folded group opened), on elements .NET draws in both
forms; a ResizeObserver and a MutationObserver on the ribbon refold it a frame after it changes. A
command line the script handles carries `data-edit-command`, so its press is the script's as the
ribbon's button is. Escape with a menu or a dialog open is caught at the document, before the open
paragraph's own Escape (which hands it in and leaves it, keeping what was typed), and handed to
`OnMenuEscape`; a dialog cancelled puts the reader back where they were (`ReturnToDocumentAsync`).

Word's keys that change what a paragraph IS rather than what it says — Tab/Shift+Tab in a list, Enter
in an empty list paragraph, Backspace at a list paragraph's start, Enter at a heading's end,
Ctrl+Alt+1-3, Ctrl+K — are read by `onParagraphKey` in morph-edit.js and handed to .NET by name
(`MorphViewer.OnEditKey`), which runs the command of that name as a ribbon press does; the session JSON says whether
the paragraph is in a list (`list`) and whether its style names another to follow it (`follow`), from
`EditParagraph.ListLevel` / `NextStyle`. What they do was **probed by sending keys to Word** (a visible
Word window, with keys sent only while it is in the foreground — COM's `TypeParagraph` /
`TypeBackspace` do not run Word's list rules); `ListKeyTests` records it. Two of the rules turned on
more than the paragraph itself, and were settled only by varying that too: Tab in a list's FIRST
paragraph moves the whole list (every level of its own definition, 360 twips; untracked even under
tracking) rather than the paragraph a level (`TabInList`), and Backspace at an indented paragraph's
start steps its indent by what the paragraph BEFORE it is — to that paragraph's first-line position
when the text lines up under its text, otherwise the paragraph's own indent and List Paragraph off at
once, otherwise its style's indent overridden with 0 (`Unindent`).

HTML pasted into the editor goes to .NET rather than into the script's model: `PastedHtml` (core) reads
it — browsers', Google Docs' and Word's own, the last writing list items as `mso-list` paragraphs —
for what Merge Formatting keeps (paragraphs, headings, lists and levels, alignment, links, emphasis;
never fonts, sizes or colours), and `DocumentEditor.Paste` writes it through `Rewrite` (so the split
and tracking are typing's) before shaping the paragraphs the paste made whole and linking. Plain text
stays in the script. The pages' text layer copies plain text only (morph-text.js), so text copied off
the pages never arrives as positioned spans.

Unsaved work is kept by `MorphViewer.Drafts.cs` (the editor's alone, by `Editing`) and
`wwwroot/morph-draft.js`: a `beforeunload` prompt while there are edits not saved, and a draft of the
file in IndexedDB after each edit, which the start page offers back. A slot per tab (its key in
`sessionStorage`, so a reload finds it): the start page offers the tab's own or else the newest another
left, recovering one makes it the tab's, and saving or discarding drops it. A page being left is sure of
nothing it does after its `beforeunload` has been handled, so a draft still waiting is written whole within
it, on a database opened with the first draft (`DraftKeeper.connect`).

An edit always goes file → parse → layout → `reload` in the script, never a patch to the model, so the
pages cannot disagree with what Download saves. The viewer's edits (under `DocumentReading.Capture`)
keep the package of the file each returns open, and both the next edit to that file and the parse of
it (`DocumentReading.Borrow`, from `PagedDocument.Open`) read that tree rather than the file's XML —
which is the file, since it is what was just saved; on the WebAssembly runtime reading the business
plan's body was ~580ms, twice per hand-in. Opening a Word document (and an undo) does the same from
the other end: the viewer opens the file for editing first (`DocumentReading.Prepare`), so the parse,
the reading of its review and outline (`DocumentReading.Read`) and the first edit share that one
tree, and a read-only viewer lets it go once read. **The parser must therefore leave the tree as it found
it**: its four writes (`DropRedefinedStyles`, `FoldRelativeSizes`, `SmartTags.Unwrap`, `ContentBindings`) are journalled and undone when it
parses a borrowed package (`DocumentParser.Parse(WordprocessingDocument)`), and it reads part
streams read-only, since a read-write stream of a package open for writing is deflated again on
every save. A new write to the tree in the parser has to join the journal: `LivePackageTests` parses
every corpus document both ways, after an edit and from a prepared package, and compares the next
edit's parts, and fails otherwise. **A change to `CanonicalParagraphMeasurer.Flatten` — what
text a run lays out as — has to be mirrored in `SourceIndex.Cursor.Drawn`**; `SourceIndexTests.Corpus_IsFollowedThroughout`
fails if the two part ways.

**Opening a file takes turns with the browser** (`Pacer`): the runtime has one thread, `Task.Run` only queues
work on it, and a long document held the tab for over ten seconds. `Fragmenter.Steps` is the flow as an
iterator — a step after each element, each table row measured (for the columns' widths, where the table fits
them to its content: `TableLayout.ColumnWidthSteps`; then for its height) and each placed — and `Layout` runs
it to the end, so there is one flow whoever calls it. A table that a heading or a caption keeps with is
measured for the heading's sake, inside `KeepAfter`, which is no place to stop: `KeptTableSteps` takes that
measuring as steps first, and anything else that measures a table whole for an element before it has to do
the same. `PagedDocument.OpenAsync`, `SourceIndex.BuildAsync`,
`EditMap.BuildAsync` and the viewer's own loops call `Pacer.StepAsync` between steps, which waits only once
the turn is over; with `Pacer.None` nothing ever waits, and the synchronous callers take the result at once.
**The pause is a message, not a timer** (`ViewerHandle.PauseAsync`, `pause` in morph-viewer.js): the runtime
makes a browser timer of `Task.Delay` and of a queued continuation alike, and a timer set from a timer's
callback waits 4ms or more, which every pause then costs. `RenderLoopAsync` pauses the same way between
two pages. **A page's text layer is built when it is wanted**, not with the rest of the opening: the script
asks `OnTextLayer` for it in one synchronous call (which only the WebAssembly runtime allows), `TextSearch` and
`ReviewMap` when they are first used.
Three things follow. **A method that returns steps does nothing unless they are taken**: calling
`PlaceTableRowByRowSteps` and dropping what it returns places no table. Other work can now run on the thread
between two steps, so **nothing a step relies on may be ambient** — the flow's state is in its instance, and
the thread-static scopes of an edit (`DocumentReading.Capture`, `ParagraphIds.Stamping`) never span a pause.
And a pause can find that the reader has opened something else or left, which ends the work there
(`MorphViewer.PauseOpeningAsync`). Reading the file — loading its XML and parsing it — and an edit's own
re-layout are still each one piece of work.

**An edit's layout remembers what was measured** (`MeasureMemory`, `MeasuredAlike`, in `src/Morph/Layout/`):
the editor still parses and lays the whole document out after every edit, but nearly all of a layout is
breaking paragraphs into lines, and the paragraphs an edit left alone break as they did. The viewer keeps
one measurer for as long as a Word document is open for editing; before each layout the body's paragraphs
of the parse before are paired with this parse's, from the front and from the back for as long as they are
alike, and the measurer hands each one's lines on to its pair and forgets the rest
(`CanonicalParagraphMeasurer.Carry`). The body's tables are paired the same way, and a table alike throughout
keeps its columns' widths and rows' heights (`CanonicalParagraphMeasurer.TableGeometries`, the cache a
layout's flows share). **`MeasuredAlike` errs one way only**: a paragraph it cannot be sure of (a run with
a picture, shapes, a chart), or a table with a cell holding anything else or anything floating, is measured
again. Every property of `ParagraphElement`, `Run`, `TableElement`, `TableRow` and `TableCell` is named
there as compared or left out, and `MeasureMemoryTests.EveryProperty_IsComparedOrLeftOut` fails on one
that is not: **a new property a measurer reads has to be compared there**, or two paragraphs or tables
that differ in it would be set in each other's lines. `Benchmarks -- dump` makes an edit to every corpus
document and compares the remembered layout with a cold one, to the last digit.

**WOPI** (`src/Morph.Wopi/`, `Morph.Blazor`'s `MorphWopi`): the editor as a WOPI client, in two halves
because the editor runs in the browser. `Morph.Wopi` is an ASP.NET Core library (`AddMorphWopi` /
`MapMorphWopi`): the discovery a host reads (`/hosting/discovery`: docx view and edit, xlsx and pptx view,
and the proof key as modulus, exponent and a CSP blob written out by hand, since only Windows exports
one), the action URLs (`/morph/wopi/view|edit`), which answer the host's token POST with the
WebAssembly app's own page (`MorphWopiOptions.Page`, read from the web root) with the launch written in
as JSON, and the proxy (`/morph/wopi/proxy/{operation}`) the editor calls the host through: a browser can
neither call another origin nor hold the proof key, so the proxy builds the WOPI request, signs it
([MS-WOPI] 2.2.1) and hands back the status, the lock headers and the body. Both refuse a WOPISrc off
`TrustedHosts`, which are also the only `frame-ancestors`. `MorphWopi` reads the launch, checks the file,
and joins the file's coauthoring session (below); against a Morph.Wopi without sessions it locks the file,
refreshes the lock, saves through the editor's `OnSave` and unlocks with a beacon on `pagehide`. Those
operations are an `IWopiConnection`: `WopiSession`, the proxy's, unless the page passes one of its own as
`MorphWopi.Connection` (with `Action`), which reads no launch and joins no session. Its `LeaveAsync`
(`WopiLeave`) is the `pagehide` request, a beacon, or a keepalive fetch when it carries headers or a raw
`Body` (a SOAP request, as SharePoint's MS-FSSHTTP `ExitCoauthoring` framed as MTOM: posted exactly as given,
its `Content-Type` in `Headers`, and refused alongside `Fields`), asked again at each refresh and dropped
when a refresh finds the lock lost. `LeaveRequestTests` drives morph.js's `unlockOnLeave` in Chromium and
checks what reaches the host on `pagehide`, byte for byte. The refresh runs on the injected
`TimeProvider` (`AddMorph` adds the system's). `src/Morph.Wopi.Sample` is an OfficeHost host and the editor in one application on two ports;
`WopiHostTests` run both halves against OfficeHost in a test server with proofs required,
`WopiConnectionTests` pin `MorphWopi` against a fake connection in bUnit, and `WopiSampleTests` drive the
published sample with Playwright.

**Coauthoring** (`src/Morph/OpenXml/Coauthoring/`, `src/Morph.Wopi/Coauthoring/`, `Morph.Blazor`'s
`Coauthor` and `MorphViewer.Coauthoring.cs`): several people editing one Word document at once, the editor's
edits unchanged. Three layers:
- **Core** (internal, spec-tested on the host, `src/Tests/SpecTests/Coauthoring/`): `ParagraphIds` gives
  every `w:p` and `w:tr` a unique `w14:paraId` (under `ParagraphIds.Stamping`, `DocumentReading.Edit` stamps
  the parts an edit loaded; a session stamps every part when it starts; Enter's split keeps the id on the
  tail, as `Split` keeps the element). `DocumentPatch` is the entries that changed between two packages.
  `DocumentMerge` is the three-way merge of an edit with what came since: part by part, and a part both
  changed by `KeyedMerge` (children keyed by paraId, note and comment ids, styleId, relationship Id;
  tables, cells and content controls matched by the paraIds they hold; paragraphs atomic; an inserted block
  placed before what follows it in mine). An edit is taken whole or refused whole. `IdRemap` renumbers the
  ids both sides made afresh (relationships, part names, lists, notes, comments with their paraIds and
  durable ids, bookmarks, drawings) in mine only. A tracked change's `w:id` is left: Word opens a file in
  which two share one without repairing it, and renumbers them on save (probed over COM, Word 16,
  2026-11-07). `MergeCorpusTests` merges two edits over every corpus document.
- **Server** (`Morph.Wopi`, which references core): `CoauthorSession`, one per WOPISrc in memory
  (`CoauthorSessions`), holds the document, its versions, the one WOPI lock and the paragraph each page has
  open, merges commits, refuses an edit to a paragraph someone else has open (and a lock asked for with a
  version older than that paragraph's last change: `stale`), and autosaves through `WopiRequests`, the
  signed sender the proxy uses too. The file can change without the session (another client saved it
  before the session could take the lock or after its lock lapsed, or the host's storage was written to),
  so a lock the session takes or takes again is trusted only once CheckFileInfo's `Version` matches the
  version it last read or saved (`CatchUpAsync`): a change is taken in as a new version, merged with the
  edits not yet saved by `DocumentMerge`, and nothing is saved over a change it cannot merge. Each save
  carries `X-COOL-WOPI-Timestamp`, the host's `LastModifiedTime` of the file the session has, and a 409
  `COOLStatusCode` 1010 leads to the same catch-up. What a session logs that came from outside
  (a name, the file's URL, a paragraph's id, a reason) goes through `LogText`. `CoauthorEndpoints` maps
  `/morph/wopi/session/*`; the state goes out as Server-Sent Events. `CoauthorHostTests` and
  `CoauthorTests` run it against OfficeHost in a test server.
- **Editor**: `Coauthor` (`Services/Coauthor.cs`) commits every file the editor shows as a patch against
  the version it descends from (`based`), holds a merged answer until the editor is ready, and fetches
  others' versions; `CoauthorClient` is the HTTP and the events. `MorphViewer.Coauthoring.cs` is the
  editor's side (`ICoauthorEditor`): a version adopted through `ShowAsync` with no undo step, never in the
  middle of typing (the open paragraph is handed in once idle for 2 s, `editIdle` in morph-viewer.js, and
  opened again at the caret by its id), the paragraph asked of the session in `BeginAsync`, the others'
  bars (`setPresence`), and undo across others' edits (`HistoryStep.Shown`, then `DocumentMerge`).
  `WopiSampleTests.TwoEditors_EditTogether` drives two pages of the published sample.

**Workbooks** (`src/Morph/Spreadsheet/Formulas/`, `src/Morph/Spreadsheet/Editing/`, `Morph.Blazor`'s
`SheetEditor` and `MorphViewer.Sheets.cs`): an Excel workbook edited in `MorphEditor` as Excel edits one, in
a grid rather than on pages. Three layers, as for Word documents:
- **The formula engine** (core, internal): `FormulaLexer` → `FormulaParser` (Excel's precedence: negation
  before `^`, `^` to the left) → `FormulaNode`s, worked out by `FormulaEvaluator` over a `FormulaWorkbook`
  (cells, tables, defined names, read from the package with each value Excel cached kept beside it).
  `Recalculate` orders the formulas by the references they make WITHOUT recursion — a running balance is a
  chain thousands long and the WebAssembly stack is small — and works anything OFFSET or INDIRECT makes on
  demand, bounded. Structured references (`Table[[#This Row],[Price]]`) resolve against `FormulaTable`s;
  defined names are worked as array formulas, as Excel works them (wedding-invitation-tracker's
  `SUM(IF(...))`). The functions are `FormulaFunctions.*.cs`, all of Excel's but GROUPBY, PIVOTBY, FORECAST.ETS and
  the three like it, GETPIVOTDATA, FILTERXML and PHONETIC (and those that ask a server, as WEBSERVICE does); one the
  engine lacks makes the cell keep its cached value and the workbook ask Excel to recalculate on load (`NeedsExcel`,
  `fullCalcOnLoad`), and so does one that sets `Evaluator.Unsupported` for what it cannot know, as CELL does of how
  a cell looks. `FormulaCorpusTests` works out every corpus workbook and compares every formula with
  Excel's cached value — **a new function or rule must keep it green** — `FormulaEngineTests` pins the
  rules one by one, and `FormulaResultTests` (a file for each rule) the values Excel gave when asked over COM.
  A whole power is multiplied out as Excel does it, and any other is e to the logarithm times the power
  (`FormulaPower`): `Math.Pow` parts from both in the last bit.
  **What a function does with a range or a list where it takes one value** goes by the argument
  (`ArgumentKind`, given beside each function) and by where in the formula it stands (`ArrayWork`):
  `SUMPRODUCT((MONTH(A2:A9)=1)*1)` works out a month for every cell, `SUMPRODUCT(MAX(LEN(A2:A9)))` is
  `#VALUE!`, and an array formula works everything so. A new function has to say what each argument is.
  `ExcelAnswersTests` holds some 3,000 formulas to what Excel gave when asked over COM, each as it is written, as
  an array formula and as Excel 365 keeps one typed (`cm`), but for a couple of dozen listed there as known to differ.
  `FunctionAnswersTests` does the same function by function, some 22,000 formulas in a file for each group
  (`FunctionAnswers/`), all worked out on the cells of `Cells.txt`; what is left to Excel is listed there too.
  **A new function** is registered with `Placed`, which takes the kinds of its arguments from its line in
  `ExcelFunctions.txt`, and `SeveralOf` where it is of numbers alone. **An argument left empty after its comma is not
  one left out**: it is a 0, a FALSE or an empty text, so that `VLOOKUP(A2,D:E,2,)` looks for the very same.
  `FunctionArguments.IsMissing` is true of both, and a fallback given to `Number` or `Boolean` is for both; where they
  differ, ask `Count`. In a function of the old Analysis ToolPak one it has to have is `#N/A` when empty (`Filled`).
  Texts are put in order by `TextOrder`, which is Excel's order whatever machine it runs on. A regular expression is
  read as PCRE2 and written as one of .NET's (`PerlPattern`), and one that .NET cannot do, or that takes over a second,
  is left to Excel.
  **A formula that fills other cells than its own** (spilling, `FormulaWorkbook.Spilling.cs`) is one the file has
  as a dynamic array: `t="array"` with a `cm` that `WorkbookMetadata` reads. How many it fills is known once it is
  worked out, and others read them, so `Recalculate` works the workbook out in rounds, eight at the most, until each
  formula has the cells it needs. One that something is in the way of (`Room`: anything in a cell, a merge, a table,
  another's block, the sheet's edge) comes to `#SPILL!`. Of a block to the sheet's edge (`=A:A*1`) only the rows with
  something in them are made, and Excel is asked to fill the rest. What a function the engine lacks had filled stays
  (`FormulaCell.Kept`).
  **A formula filled down must not read its range through in every row**: every value-changing edit works the
  whole workbook out, on one WebAssembly thread, and 8,000 running totals took seconds and 4.8 GB. So a
  sheet keeps its cells by column (`FormulaColumn`; `FormulaSheet.In` goes through a range with nothing
  listed), and `RangeMemory` keeps what was learnt of the ranges read: a running tally from each start
  (`RangeRun`, `RangeTally`; its numbers in order of size for RANK, LARGE and MEDIAN), where each value of
  a column stands (`ColumnIndex`, for lookups and criteria), what a set of criteria has come to
  (`ConditionalRun`), and a column as plain numbers (`ColumnNumbers`, for `ProductNumbers`, which works a
  SUMPRODUCT out in arrays of `double` and gives up to the value-by-value way on anything else).
  Three rules keep it right: a range is asked of the memory only once `FormulaWorkbook.Settle` says every
  formula in it is worked out, and read cell by cell otherwise; a cell worked out later is added to what is
  known (`FormulaColumn.WorkedOut`); and everything is forgotten when a recalculation starts or an array
  formula of more than one cell writes its block. The answers have to be those of reading the range through,
  to the last bit, so numbers are still added in row order. And what is remembered is kept under all it was
  made from: of two ranges that end past the sheet's last row the cells are the same, and the blank ones a
  COUNTIF counts are not. `RangeMemoryTests` compares random workbooks (`RandomWorkbook`) with
  the same worked out with `FormulaWorkbook.Remembers` off, and checks that four times the rows allocate
  about four times as much: a function that reads ranges belongs in both.
  Its tests run side by side, and a static `Regex` that every formula goes through made them fail: a thread
  that finds one in use allocates working memory of its own. So `FormulaLexer` reads with `FormulaScanner`.
  **A formula that asks for more or less than what is in its own row** (`SUMIF(A:A,">"&A2,B:B)`, and a
  SUMPRODUCT that multiplies by `(A2:A9>A2)`, which `OrderedProduct` reads) is answered from the rows put in
  that column's order once: `OrderedConditions` over `OrderedRows`, or over `OrderedPairs` where two columns
  are asked so, or one is and the range runs to the formula's own row (`A$2:A9`, taken as far down as the
  column is worked out, with a limit on the row). The sum still has to be the one adding down the sheet
  gives, so the numbers are not added in that order: `RowOrderSum` keeps what a stretch of rows does to a
  running sum between two powers of two (`SumStep`), and one sum is taken from another only where no
  addition is ever rounded (`OrderedRows.IsWhole`). `OrderedProduct` must not have a formula worked out, as
  `Settle` does, and asks `IsSettled` and `SettledTo` instead: where formulas read one another in a circle,
  which comes first shows in what they come to. These shapes cost time and not memory, so
  `FormulaSheet.RowsRead` counts the rows gone through and `RangeMemoryTests` holds that to the rows too.
  Where no one order answers, for MINIFS and MAXIFS, decimals, or three such amounts, the rows are taken
  sixty-four at a time, a bit for each (`OrderedSets`, `RankMarks`); decimals are then added one by one where
  the bits are, unless one of two amounts is the row itself (`RunSums`).
  **Other formulas filled down** go through no rows either. A range that starts in another row in each
  (`SUM(A2:A$9)`, a long window) is put together from stretches that are read once (`Stretches`, and
  `SizedNumbers` for MEDIAN, LARGE, RANK and MODE). The rows with the formula's own value, or all but those,
  come from the index and `MatchedRows`, whether asked for with `=`, `EXACT` or `ISNUMBER(SEARCH(A2,B2:B9))`
  (`ComparisonKind`), or in a range several columns wide (`WideIndex`), and a pattern with wildcards is held
  against the texts that have its rarest few characters (`TextPieces`). How many rows meet the criteria of
  each row down to the formula's own, `SUM(1/COUNTIF(A$2:A9,A$2:A9))`, is carried on from the last formula's
  (`RowCounts`, and `DistinctRows` for UNIQUE). A number of its own row that a SUMPRODUCT multiplies by,
  `(A2:A9>A2)*C2:C9*D2`, is left until the rows are added up, where neither is ever rounded
  (`WholeNumbers`). A table whose columns are picked by what stands above them is narrowed to those
  (`HeadedColumns`). An array formula that picks rows (`{=MAX(IF(A2:A9=A2,C2:C9))}`,
  `{=MATCH(1,(A2:A9=A2)*(B2:B9=B2),0)}`) makes no arrays (`PickedValues`, `ComparedPlaces`,
  `RememberedArray`).
  What a function or an operator makes of columns alone (`MONTH(A2:A9)`, `LEFT(A2:A9,3)`, `A2:A9&B2:B9`) is
  worked out once for every row there is, when formulas have asked for it in as many rows as go twice through
  the sheet, and kept in a column of a sheet beside the workbook's own (`CellByCell`,
  `FormulaEvaluator.Derived`, `FormulaWorkbook.Beside`): the index, the conditions and the orders then read it as
  they read cells. So a function whose arguments are all `ArgumentKind.Each` has to go by their values and by
  nothing else.
  Some still go through their rows in every formula: what is made of a range and the formula's own value
  together (`ABS(A2:A9-A2)<5`, `MIN(ABS(A2:A9-A2))`), a sum over counts (`1/COUNTIF`, `FREQUENCY`), and a
  comparison of several columns beside one column. `NumberArrays` does them several rows at a time, in
  columns of `double` that `ProductNumbers` works out and gives back (`ProductOperand`; a cell that comes to
  `#DIV/0!` or `#N/A` stands as NaN beside which of the two it is). A function that takes one number or two
  and gives a number (`ABS`, `ROUND`, `MOD`) is worked so once its registration says what it makes of them
  (`FormulaFunction.OfNumber`, `OfNumbers`). `RandomWorkbookKind.Together` makes random workbooks of these.
- **The workbook editor** (core, internal): `WorkbookEditor` takes bytes and returns bytes — `SetCells`
  (what was typed, read by `CellEntry` as Excel reads typing, implied formats included), `Clear`, `Copy`
  (formulas moved by `FormulaShifter`), `Format` (`StyleBook` makes or reuses the xf, font, fill, border),
  `SetColumnWidth`, `SetRowHeight`, `Blank`. Every edit that changes a value recalculates and writes the
  values in, and drops `calcChain.xml` (a stale one makes Excel repair the file). Text typed into a table's
  header renames its column and the structured references to it (`WorkbookEditor.Tables`) — Excel repairs a
  file whose header cell and `tableColumn` disagree. Shared formulas are written out per cell before their
  first cell is overwritten. Cells are found through one `CellIndex` for the edit, and shared formulas
  through one `SharedFormulas`: finding each by walking the sheet made a long column cost the square of its
  length (`LongColumnEditTests`). Text the file cannot hold as it is — a control character, half a surrogate
  pair, an underscore that would read as an escape — goes through `ExcelEscapes.Encode` wherever it is
  written, and `Decode` wherever it is read (`EscapedTextEditTests`). `FormulaText` adds `_xlfn.` to the
  functions newer than 2007 (without it Excel shows `#NAME?`) and takes it off for display. It also stores a
  table's row typed with `@` (`[@Price]`) as `[[#This Row],[Price]]` and shows it with `@` again, because
  **Excel reads no `@` in a file**: one holding `[@Price]` opens with `#REF!` there, and one holding
  `[@[Price]]` does not open at all (probed over COM). The two spell names differently: typed, `@` in a
  column's name takes a `'` as `[ ] # '` do, and stored, it does not. `WorkbookGrid` reads the file for the
  grid: display text
  (`NumberFormat`), formula-bar text, the look (the cell's style over its table's, a conditional format over
  both, as `SheetGridBuilder` composes them), Excel's pixel geometry. `WorkbookEditorTests` includes an
  `OpenXmlValidator` check over every corpus workbook edited.
- **A formula typed** is kept as Excel 365 keeps one, which turns on what it says and not on what it comes to:
  `FormulaNarrowing` finds whether it has a place where one value is taken of what could be several, by what each
  function takes in each of its places (`ExcelFunctions.txt`, all of Excel's, asked over COM), and if so it is an array
  formula with a `cm`, and an ordinary one otherwise. The same rules say where an ordinary formula is shown with an
  `@`. `TypedFormulaTests` holds both to what Excel did with some 3,500 formulas. A function newly known to Excel needs
  a line in `ExcelFunctions.txt`, whether or not the engine has it.
- **The number format a typed formula gives its cell** goes by what is written too (`FormulaFormat`, whose comment has
  the rules): `=TODAY()` is a date, `=B2` and `=SUM(B2:B9)` are as `B2` is, `=B2-C2` of two dates is a number and
  `=B2*2` has no format. `StyleBook.GivesWay` says which of a cell's own formats what is typed takes the place of,
  whether a formula or a value: General, and a built-in percentage, exponent, fraction, date or time under one of
  another kind. A cell's format is taken by its id and not by its code (`CellFormatChange.NumberFormatOf`), as
  `m/d/yyyy` is one thing built in and another made for the workbook. `FormulaFormatTests` holds both to Excel, with
  some 11,800 formulas and 3,500 cells typed over (`FormulaFormats/`). A function newly known that has a format of its
  own, as `PMT` does, goes in `Own`. An amount typed is formatted by the first of these it is written with: an exponent,
  a percent sign, a dollar sign, a comma (`CellEntry.AmountFormat`; `TypedAmountTests`, some 2,700 amounts). Money gets
  Excel's own formats 6 and 8 by their numbers, which Excel then shows as the reader's region writes money.
- **Dates and times written as text** are read by `DateText`, for typing and for formulas alike, which says the format
  each shape gives as well: `1/2` is a day of this year (`d-mmm`), and a month of a year (`mmm-yy`) where the month has no
  such day, as in `1/32`. So whatever reads text as a number needs the year, and takes a `DateReading`
  (`FormulaWorkbook.DateReading`). `1/2` typed is a half where the cell's format has a digit in it
  (`NumberFormat.HasDigits`), and `1 1/2` a fraction anywhere (`FormulaCoercion.ParseAmount`). `TypedDateTests` holds
  them to Excel, with some 4,200 typed in cells of no format and 1,000 in cells of twenty formats.
- **A sign typed starts a formula** as `=` does, unless what is typed is a number: `-A1` is `=-A1`, and `-1/2` is `=-1/2`
  and no day (`CellEntry.Read`). One that cannot be read is refused, but text where it was pasted (`CellEdit.IsPasted`),
  so that a list with a dash before each line goes in. `TypedSignTests` holds it to Excel, with some 2,400 entries.
  **Over COM Excel makes a text of each of them**, so what a sign does has to be asked at the keyboard: `WM_CHAR` and
  Enter posted to the `EXCEL7` window of an Excel never shown type as keys do, and take no focus. Set no option of
  `Application` in such a script (`EnableAutoComplete`, `MoveAfterReturn`): Excel saves it as the user's own when it quits.
- **A `%` goes in as a number is typed in a cell that shows percentages** (`typePercent` in `morph-sheet.js`), so that
  `5` is 5% there: after a digit that starts the typing, or one right after a sign. The box's `data-percent` says that
  the cell shows them, by `NumberFormat.IsPercentage`, which also says where 0.25 is edited as `25%`. Typed fast, a
  number is begun while the cell before it is still the active one, so the script hands in whether it put a `%` in, and
  `SheetEditor.Percented` puts that right for the cell the number is for. Nothing is put in what is pasted.
  `SnapshotTests.SheetPercents.cs` holds the script to Excel, key by key, and `TypedPercentTests` what the cell then shows.
- **The cells a formula fills hold nothing** (`WorkbookEditor.Spilling.cs`), and every rule of Excel's for them comes
  of that. So an edit that changes values empties them first (`SpilledCells.Take`), is made as it would be on a sheet
  without them, and has them put back where the formula then is, before the workbook is worked out: an edit needs to
  know nothing of them. `SpillTests` replays 84 edits made in Excel (`Spilling.txt`, a small script for each).
- **`#SPILL!` and `#CALC!` are never written out in a cell**: Excel does not open a file that has one. The cell has
  `#VALUE!` and a `vm`, which leads through `metadata.xml` to a rich value that says which it is
  (`WorkbookMetadata`), and a cell that comes to anything else has to lose its `vm`, or Excel goes on showing the
  error. `FormulaErrors.At` reads neither in a formula and `CellEntry` keeps both as text, as Excel does. The SDK puts
  a child added with `AddChild` in the place of one of its type, and reads what is in an extension as elements of no
  type: both have to be allowed for in `metadata.xml`.
- **Rows and columns inserted and deleted** (`WorkbookEditor.Shift.cs`: `InsertRows`, `DeleteRows`,
  `InsertColumns`, `DeleteColumns`): `SheetShift` is what a change does to a reference — moved, grown,
  shrunk or `#REF!` — and the editor applies it to everything that names the sheet's cells: formulas on
  every sheet, defined names, charts' `c:f`, tables, merges, validations, conditional formats (and their
  Excel 2010 `xm:` forms), links, comments, drawings' anchors, page breaks, column spans. Every rule was
  **probed over COM** and is written where it is applied — a new row looks like the row above, a range
  over a table's data rows grows with rows inserted at its first data row, a calculated column's formula is
  its first data row's, a new table column is named after the one on its left, and a table is not resized
  while another table shares the rows changed. Conditional formats and validations are moved **cell by
  cell** (`RuleMovement`), because a rule holds one formula, written for the first cell of all its
  ranges and read in every other as if copied there: each cell's own formula is moved, and the cells
  whose formulas no longer copy from one another are divided into rules of their own, as Excel divides
  them (`RuleMovementTests`). A what-if data table (`DataTable`) is moved with its inputs by a shift and by
  a cut alike, and refuses one that would divide it (`DataTableEditTests`). `SheetShiftTests` replays the
  probes and inserts then deletes again in every corpus workbook, expecting every formula and value back. To
  check a change against Excel itself, have Excel make the same insert or delete over COM and compare the two
  files cell by cell: over the corpus that matched on every operation but the display of a name read back as
  `#REF!`.
- **Cells cut and pasted** (`WorkbookEditor.Cut.cs`, which `Copy` calls for a cut): `CellMove` is the other
  `CellMovement` beside `SheetShift`, and holds what a cut does to a reference — it follows cells that were
  all cut, to another sheet too, and stretches after an end that was; cells pasted over are `#REF!`. Its
  rules were probed over COM and held against every range of eight rows under 41 cuts (`CutTests`). A
  rule goes with its cells and is moved cell by cell as above, which is one step further than Excel goes: for
  a rule relative both ways (`A1=3`) it looks only at the first cell, and leaves the others reading cells
  that are gone. A table cut whole moves with its cells, and merges, links, comments and sparklines stay.
- **Sheets added, renamed, deleted and moved** (`WorkbookEditor.Sheets.cs`; `SheetNames` holds Excel's
  rules, probed over COM): a new sheet is Sheet1, Sheet2 and on, the first no sheet has; a rename rewrites
  every formula, name and chart that names the sheet, quoting the new name where a formula could misread it
  (`'2024'`, `'A1'`, `'C'`, `'TRUE'`), and leaves link targets alone as Excel does; a delete makes each
  reference to the sheet `#REF!` whole (`Data!A1*2` → `#REF!*2`) and takes the names scoped to it. A range
  of sheets (`Jan:Mar!A1`, one token whose `Sheet` is `Jan:Mar`) has a renamed end renamed, and an end
  deleted, or moved past the other, becomes the sheet that was next to it (`SheetRangeTests`); the engine
  does not work one out, so its cell keeps Excel's value. What names a sheet by its place —
  `localSheetId`, the active and first tabs — is renumbered by every one.
  The grid's tabs (`SheetEditor.Tabs.cs`) add with + or Shift+F11, rename on a double-click, and have a
  right-click menu. `SheetTabTests` replays the probes and undoes each step over every corpus workbook.
- **The grid** (`Morph.Blazor`): `SheetEditor` owns the model, the selection (an active cell and a far
  corner), undo and every edit; `wwwroot/morph-sheet.js` owns the keys, the typing (a textarea over the
  active cell holds the focus, invisible until typed into), the mouse, formula pointing, resizing and the
  clipboard, and reports the scroll so only the cells in view are drawn (`SheetEditor.Draw.cs`). Each edit
  goes file → `WorkbookEditor` → `WorkbookGrid.Read`, never a patch, and reaches the editor through
  `MorphViewer.SheetEditedAsync` (file, draft, `OnDocumentChanged`); the pages stay in the editor hidden
  and are laid out again only for printing. `MorphEditor` shows the grid for an `.xlsx` (`IsSheet`); the
  viewer shows pages as before. `SheetEditorTests` pins the .NET half.

**Web app** (`src/Morph.Web/`): the Blazor WASM app at morph.papyrine.org. Since the converter was
extracted into `Morph.Blazor` this project is only the shell — header with Convert | View | Edit links,
theme toggle, footer — around `<MorphConverter />` at `/`, `<MorphViewer />` at `/view` and
`<MorphEditor />` at `/edit`. **The deploy is AOT-compiled and nothing else is**: only the publish line
in `.github/workflows/deploy-blazor.yml` passes `RunAOTCompilation` (main only), so local builds, the
tests' own publish and pull requests stay interpreted — never set it in a csproj, or every test build
becomes a 15-minute AOT publish. **After a local AOT publish, delete `src/Morph.Web/obj/Release` before the
next interpreted one**: the interpreted publish reuses the AOT build's assemblies, whose IL AOT stripped, and
the tests then serve an app that never starts. The two workarounds AOT needs are in `Morph.Blazor/build/Morph.Blazor.targets`,
and the deploy's `test-aot` job runs the browser tests against the AOT app
(`Morph.Web.Tests -p:SkipBlazorPublish=true` serves whatever is in `bin/Release/blazor-publish`). See
`src/Morph.Web/readme.md`.

For a complete feature-by-feature mapping to code locations, see `docs/word-features.md` — render
locations that name the deleted production raster code describe history; the engine painters are the only
path for every output format, PDF included.

## Code Style

- C# preview features enabled (`LangVersion: preview`), nullable enabled, implicit usings
- `TreatWarningsAsErrors: true` with `EnforceCodeStyleInBuild: true`
- Use `var` everywhere, expression-bodied members, file-scoped namespaces
- No accessibility modifiers on internal members (`dotnet_style_require_accessibility_modifiers = never`)
- Private fields/constants use camelCase (no underscore prefix)
- Braces required for all control structures
- Always use underscores (`_`) for unused lambda parameters (e.g., `_ => _.Method()`)
- See `.editorconfig` for full rules

## Testing

- **Framework:** TUnit (not xUnit/NUnit) with `[Test]` and `[MethodDataSource]` attributes
- **Scenario tests** (`SkiaScenarioTests.cs` / `ImageSharpScenarioTests.cs`, DEBUG-only): parameterized over the 335 directories in `src/Tests/Inputs/word/`, each containing `input.docx` and `expected_*.png` reference images. The corpus is split by input format under `Inputs/` — `word/`, `excel/`, `powerpoint/` — because the themed category names collide across formats; `ScenarioInputs` is the single discovery seam. Uses Verify plus an in-repo comparer (`Compare/PageComparison.cs`, over Verify's public `PngDecoder` and `Ssim`) for pixel-level comparison — ImageMagick was removed because Magick.NET 14.15 silently changed `ErrorMetric.Absolute` semantics and its SSIM added ~10 minutes per run. Both backends are tested independently. The test harness's `ModuleInitializer` sets `DefaultFontSettings.DeterministicRendering = true` so Skia glyph rasterization is identical across machines (greyscale AA, integer x positions, no hinting) — without this the verified PNGs drift between local and CI due to platform subpixel differences. When updating baselines, keep this setting enabled.
- **Spec tests** (`src/Tests/SpecTests/`): unit tests for specific OOXML specification features
- **Export scenario tests** (`src/Tests/SpecTests/Export/ExportScenarioTests.cs`): snapshot the HTML/Markdown/PDF exporters per scenario. PDF snapshots route through Verify.PDFium (`VerifyPDFium.Initialize()` in `ModuleInitializer`), expanding each into `pdf_result.verified.txt` (page count/sizes/document properties), `pdf_result.verified.pdf`, and per-page `pdf_result#page_*.verified.png` rendered by PDFium — the page images feed `compare-all-pdf.md`.
- **RenderHelper** (`src/RenderHelper/`): .NET Framework 4.8.1 project that generates reference images using Microsoft Word, Excel and PowerPoint via COM interop (Windows-only, not part of normal test runs). One test per format: `GenerateExpectedImage` (Word), `GenerateExpectedExcelImage`, `GenerateExpectedPowerPointImage`. Claude may run it for a **single scenario** (e.g. to seed `expected_0001.png` for a newly added input). Do not run the whole-suite `GenerateExpectedImages` test. The project uses NUnit/VSTest, but `global.json` pins `Microsoft.Testing.Platform` so `dotnet test` fails — invoke `vstest.console.exe` directly against the built DLL. Example: `"C:\Program Files (x86)\Microsoft Visual Studio\18\BuildTools\Common7\IDE\CommonExtensions\Microsoft\TestWindow\vstest.console.exe" src/RenderHelper/bin/Debug/net481/RenderHelper.dll /TestCaseFilter:"FullyQualifiedName~<scenarioName>"` (build first with `dotnet build src/RenderHelper/RenderHelper.csproj`).
- **Browser tests** (`src/Morph.Web.Tests/`): bUnit, and Playwright against the published app. Playwright's `WaitForFunctionAsync` does not wait on an `async` function: the promise it gives counts as a yes. Ask with `EvaluateAsync`, over and over, where the answer has to be awaited (`SnapshotTests.DraftAsync`).
- **Parallelism** (`src/Tests/CoreCountLimit.cs`): `[assembly: ParallelLimiter<CoreCountLimit>]` caps concurrent tests at the core count. TUnit's auto-detected default is 4x that, which oversubscribes a suite whose heavy tests are rasterisation and out-of-process Chromium — measured on 12 cores the default was consistently the slowest setting, by between 9% and 23% depending on machine conditions, while anything from 1x to 2x cores was flat. Note that absolute suite times drift enough between runs (3m05s to 3m47s for one configuration in a single session) that **only back-to-back runs are comparable**. Override for an experiment with `--maximum-parallel-tests <n>`; keep the measured table in that file current if you change it.
- **Static-setting tests** (`src/StaticSettingTests/`): isolated project that mutates process-wide settings: those on `DefaultFontSettings` (e.g. the render-locked default font), and `AddMorphPdf`. Runs single-threaded via `[assembly: ParallelLimiter<SingleThreaded>]` and a `[BeforeEvery(HookType.Test)]` hook in `ResetHook.cs` resets the static state between tests. Must stay in its own assembly so the `renderOccurred` latch does not leak from scenario tests. Run with `dotnet run --project src/StaticSettingTests`.

### Excel references need an A4 printer

**Excel cannot paginate without a printer driver, and it takes the paper size from the PRINTER, not
from the workbook.** Word and PowerPoint have neither problem, so this bites only when regenerating
`Inputs/excel/**/expected_*.png`.

Two failure modes, the second far worse than the first:

1. With no printer installed (or the Print Spooler stopped), `ExportAsFixedFormat` throws
   *"No printers are installed"*.
2. With a printer whose paper is Letter, Excel **silently exports Letter pages** — ignoring both
   `PageSetup.PaperSize = xlPaperA4` set over COM (which reads back as A4 afterwards) and an
   explicit `paperSize="9"` in the sheet XML. The references look perfectly correct and simply never
   match the parser's A4 pages, which suppresses SSIM and skews the error metric rather than failing.

The harness pins A4 (`DefaultPageSize.UseLetterSize = false` in the Tests `ModuleInitializer`), so the
printer has to agree:

```powershell
Set-PrintConfiguration -PrinterName 'Microsoft Print to PDF' -PaperSize A4
```

`Microsoft Print to PDF` is the right driver — built into Windows and free of hard margins. Enabling
it needs elevation:

```powershell
Enable-WindowsOptionalFeature -Online -FeatureName Printing-PrintToPDFServices-Features -All
```

After generating, confirm the pages really are A4 rather than trusting the run to have passed — at
150 DPI an A4 page is 1240x1754 and at 96 DPI it is 794x1123, against Letter's 1056x1632 and 816x1056.

**Excel's printed rows also depend on the SCREEN's DPI.** Excel lays rows out in its screen's
pixels and prints them through the ratio of the body font's standard heights on printer and screen
(`src/Morph/Spreadsheet/ExcelRowHeights.cs`). The references, and the standard heights in
`ExcelRowHeights.txt` (`scripts/excel-row-heights`), are of a 120-dpi screen (125% scaling): on a
96-dpi one the same workbook's rows print several percent differently, and a reference regenerated
there would not match. Check the DPI before regenerating Excel references.

## Ad hoc Word probes

**When a rendering rule is in doubt, do not infer it from a corpus scenario — build a fixture that isolates it and ask Word.** Production scenarios vary in a dozen ways at once, so a measurement taken off one silently attributes an effect to the wrong cause. Two rules were settled backwards this way before probes corrected them: an HTML table's grid was read as collapsed off a single reference when Word actually draws detached per-cell boxes, and body text that looked like it should follow the host document's font turned out to be Times New Roman everywhere except inside tables and lists.

The loop:

0. **AMPLIFY THE VARIABLE.** Declare the thing under test far larger than any real document would
   — a 6pt border, a 48pt font, a 2cm cell margin — and, where it takes a magnitude, measure it at
   **two or more** values. This is the highest-value rule in this section and the one most often
   skipped, because a realistic value looks like the honest thing to test. At 150 DPI a 0.75pt
   border is 1-2px, and antialiasing is then indistinguishable from a second line, a lighter
   shade, or a gap: the measurement cannot separate the hypotheses, so whichever one you brought
   with you survives. Four border rules were settled wrong this way in a single session —
   `w:sz` read as the stack total (right at `sz=6` only because a floor coincidentally produced
   the same answer), the per-line rule then over-generalised to table cells, a highlight modelled
   on `outset` that Word does not draw at all, and the three-D bevels modelled as two separated
   lines when Word draws one contiguous block. Every one of them was visible immediately at 6pt,
   and every one had passed a plausible-looking measurement at 0.75pt. **A single width can tell
   you a model fits; only a second width can tell you it is the right model.**

1. **Build the fixture by cloning a known-good package** rather than authoring OOXML by hand — read an existing `input.docx` with `zipfile`, swap only the part under test (e.g. `word/afchunk.htm`), write it back out. The probe then differs from a passing scenario in exactly one thing.
2. **Vary one axis per fixture, and put the variants in ONE document** where they don't interact — four tables differing only in `cellpadding` and `border` answer four questions in a single Word render, and stacking them vertically leaves horizontal geometry independent.
3. **Drop it at `src/Tests/Inputs/word/_probe_<name>/input.docx`** and render it with the RenderHelper filter above (`GenerateExpectedImage` is parameterized over every `Inputs/word/**/input.docx`, so a new directory is discovered automatically).
4. **Measure the PNG, don't eyeball it.** Detect rules by counting near-white-failing pixels down a column or across a row; sample glyph starts by scanning for ink past the rule. Eyeballing produced the wrong collapsed/detached call.
   - **For glyph positions, read the XPS instead of the PNG.** `MORPH_KEEP_XPS=1` makes RenderHelper leave `word_output.xps` beside the PNGs, and its `<Glyphs>` elements carry the per-glyph advances Word drew with (`Indices`, in 1/100 em of `FontRenderingEmSize`) and baseline origins — a lossless readout where ink measurement carries ±1px noise. Two decoding traps: `UnicodeString` is XML-entity-encoded (`&quot;` is ONE glyph), and some paragraphs arrive as consecutive single-glyph runs with no `Indices` (recover advances from `OriginX` deltas). `scripts/read-word-xps.py` is a working parser, and it also lists the fonts Word embedded, which is how a substituted face is caught.
   - **Those advances are how Word DRAWS a line, not what it lays the line out on.** Word draws on an em rounded to whole pixels on its 120-dpi grid (8pt Calibri is declared `7.8`) with whole-pixel glyph advances, and squeezes the spaces of a line that drew too wide. It breaks lines and sizes autofit columns on the font's plain linear advances. The engine measured on per-glyph tables of the drawn advances from 2026-08-30 until 2026-10-02, when a probe showed they are not what Word breaks on (`docs/layout-engine.md`, "The crux"). **To learn a layout rule, vary the measure and watch the decision move** — step a right indent a pixel at a time and see where the last word wraps, or grow a cell's text and read the column — rather than adding up what the XPS drew.
5. **Render the same probe through Morph on the host** for the comparison — a scratch console app referencing `Morph.Skia` with `ImageExportOptions { Dpi = 150, FontDirectory = "src/Fonts" }`. Layout is a faithful proxy on the host; only anti-aliasing differs, so positions and wraps can be trusted without Docker.
6. **Move the probe directories out of `src/Tests/Inputs/word/` before running the suite or committing** — while they are there they are corpus members and will fail for want of baselines.

Probe findings are durable knowledge: record the measured numbers in the relevant doc, because they are what makes the next attempt cheap.

**Ask the parser, not the XML, what a scenario contains.** Grepping `document.xml` for the feature
under test is unreliable — it misses anything inherited from a style, a `docDefaults`, or a part
you did not think to scan, and it silently reports absence. `labels/08` scanned as `single`-only
twice while carrying 40 `3pt double` borders through a table style. Its
`html_result.verified.html` (or `md_result.verified.md`) is a dump of what the parser actually
built, and answered in one grep.

### Amplified diagnostic fixtures

The same amplification applies to the **purpose-built** corpus fixtures, and permanently: a
scenario whose whole job is to exercise one feature should declare that feature at a size the
reference image can settle an argument about. `border_style_variants` was rebuilt this way
(`sz=24`/`sz=18` for its style enumerations) after its original `sz=6` proved unable to show what
correct looked like.

The distinction is what the fixture is FOR:

- **Diagnostic fixtures** — hand-authored, typically a 3-part package with no theme or media
  (`table_borders`, `table_text_direction`, `wide_table`, `paragraph_borders`, `complex_tables`).
  Amplify freely. Several still test at `w:sz="4"` (0.5pt) or 2.5pt cell margins and would settle
  nothing in a dispute; fatten them the next time one of them is the fixture in an investigation.
  The `color_transform_*` set is the pattern to copy: one scenario per rule, each declaring its
  variable at magnitudes that separate the candidate models by 30-60 per channel, each recording
  Word's measured values in its own `notes.md`.
- **Real-world templates** — the letters, résumés, brochures and newsletters that make up most of
  the corpus. **Never amplify these.** Their value is that they are what users actually feed in;
  editing them for legibility destroys the fidelity reference.

## Feature Documentation

`docs/word-features.md` is the comprehensive feature matrix listing every DOCX feature with implementation status, code locations, and specification links. `docs/floating-art-pipeline.md` documents the cross-cutting floating/anchored-art architecture (parse-path authority rules, nested transforms, z-order, clipping) plus a decision log of attempted-and-reverted approaches — update it when changing that pipeline. `docs/fidelity-audit.md` records how renders are compared against Word and how a rendering change is judged. `docs/html-import.md` covers the HTML input path shared by AltChunk and the HTML converters — the block-CSS model, the Word-derived constants (paragraph pitch, image px→pt), and the attempted-and-reverted CSS box work.

`src/todo.md` is the live fidelity backlog: **open findings only**. When a finding lands, delete it and move anything durable into the docs above (or `src/page_counts.md` for page-count experiments) — the file must never accumulate records of shipped work.

**When adding, modifying, or removing a DOCX feature, update the feature matrix:**
1. Update the feature status (`DONE` / `PARTIAL` / `TODO`)
2. Update parse/model/render locations and audience notes
3. Update the summary statistics at the bottom — the category table, the `**Total**` row and the mermaid pie all have to move together
4. Add new test directory name to the Test row

Step 3 is enforced: `FeatureMatrixSummaryTests` recounts the tally from the `` #### Feature `STATUS` `` headings and fails with the exact deltas if any of the three disagree. It has caught a hand-edit slip and a clean-but-wrong merge, so do not hand-patch one of the three and assume the rest follow.

## Package Management

Central Package Management (CPM) is enabled. All package versions are defined in `src/Directory.Packages.props` — project files reference packages without version numbers.

## Solution

The solution file is `src/Morph.slnx`. All source is under `src/`.
