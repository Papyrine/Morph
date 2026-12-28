# The layout engine — one pagination, three painters

**Status: complete.** Every Morph document — DOCX or HTML, rendered to PNG, PDF or an image stream — is
paginated once by the engine described here and drawn by a thin per-backend painter. There is no fallback
path, no coverage predicate and no kill switch: the three independent pagination loops this document was
written to replace (`SkiaPageRenderer`, `ImageSharpPageRenderer`, `PdfTextEngine`, and the
`PageRendererBase` and `SectionBreakHandler` under them — about 14,000 lines) were deleted on 2026-08-06.
The divergence that motivated the work is over: all three backends render **325 of the 325** corpus
documents at Word's page count, the same answer on every backend.

**What this document is for.** It began as a proposal and became the implementation log, so it holds three
kinds of material — and is worth reading for two of them:

- **The design** ("The problem this solves" through "The crux") — why pagination is separated from
  painting, what the layout tree is, and the canonical metric model the whole engine rests on. This is the
  architecture reference the engine's source files point at; read it before changing the subsystem.
- **The landing history** (the migration checklist and the two "in detail" cutover sections) — the order
  slices landed in, what each was measured at, and which ideas were tried and refuted. Read it for *why*
  something is the way it is. Point-in-time measurements keep their original figures, and where later work
  superseded a claim an *italic update note* records that rather than rewriting it away.
- **Live status** — none remains here. Open fidelity findings live in `src/todo.md`, page-count
  experiments in `src/page_counts.md`, per-feature behaviour and its Word-probe evidence in
  `docs/word-features.md`, and the anchored-art pipeline in `docs/floating-art-pipeline.md`.

## The problem this solves

Morph paginates **three times**, independently:

| engine | paragraph split | section breaks | metrics |
|---|---|---|---|
| `Morph.Skia` (`SkiaPageRenderer` + `TextRenderer`) | **no** — whole-paragraph only (`SkiaPageRenderer` ~line 486: "can't break a paragraph in the middle") | via `SectionBreakHandler` | SkiaSharp font metrics |
| `Morph.ImageSharp` (`ImageSharpPageRenderer` + `TextRenderer`) | **no** (duplicate of Skia) | via `SectionBreakHandler` | SixLabors.Fonts metrics |
| `Morph.Pdf` (`PdfPageRenderer` + `PdfTextEngine`) | **yes** — line-level, across pages *and* columns (`PdfTextEngine.Draw` + `RequestNewPage` + `CountLinesThatFit`/`PlanWidowBreak`) | inline, bypasses `SectionBreakHandler` | PdfSharp `GetHeight()` |

Each engine measures content and decides page breaks in its own render loop, with its own font
metrics. They diverge, and that divergence is the root cause of the remaining fidelity gaps:

- **Backend page counts straddle Word.** `resumes/13` is raster-4 / PDF-6 / Word-5 — one document,
  three answers, because three engines fragment independently. These "knife-edges" (`src/page_counts.md`)
  are not bugs to patch; they are the *structural symptom* of triple pagination.
- **Every rule is written up to three times.** All 21 height-model experiments in `src/page_counts.md`
  had to land per-backend and be kept in sync. Widow/orphan is *real* in PDF and *approximated* in
  raster because raster's loop cannot fragment a paragraph.
- **Columns are stuck.** Raster cannot flow a paragraph from column 1 into column 2 (it moves the
  whole paragraph); PDF can. That asymmetry is why the columns work (image_wrap_square) was built and
  reverted (experiment 11).

Patching raster to split like PDF yields three *agreeing* engines instead of three *diverging* ones —
but they must be kept agreeing forever, and the knife-edges remain the tax of that arrangement.

*This section is the original motivation, stated as it stood before any of the work below landed. Every
count in the table is now historical: none of those six classes exists. All three backends paginate through
the single engine below, so their page counts agree by construction rather than by maintenance, each rule is
written once, and columns flow. The three symptoms this section named are closed in the corpus —
`resumes/13` renders Word's 5 pages on every backend, the height-model experiments live in the Fragmenter as
one rule set, and `image_wrap_square` matches Word. What follows is the design that got there and the running
log of how.*

## The proposal: one layout pass, three painters

*Everything from here to the migration checklist is the design as first drafted, in the present tense of the
time. Where it describes what Morph does "today", read that as the state before the cutover: the code it
names is deleted, and the architecture it proposes is what the tree now holds.*

Compute the paginated layout **once**, backend-independently, into a retained **layout tree**; make
every backend a dumb painter that walks the tree and draws placed boxes at their computed positions.
This is the standard document-engine architecture (Word's `SwFrame` tree, LibreOffice, browsers).
Morph is already half-way there: `RenderContextBase` carries `CurrentColumn`, a column-shifted
`ContentLeft`, and `PushContentContainer` (a proto-region for float bands) — but the placement is
recomputed inline during each paint instead of being computed once and retained.

```
ParsedDocument ──▶ DocumentLayoutEngine ──▶ LaidOutDocument ──▶ { SkiaPainter, ImageSharpPainter, PdfPainter }
  (parse, today)      (NEW: the one              (retained tree,        (thin: draw placed boxes,
                       pagination)                absolute positions)     no measurement, no breaks)
```

### The layout tree (output — backend-agnostic, absolute positions in points)

```csharp
sealed record LaidOutDocument(IReadOnlyList<LaidOutPage> Pages);

sealed record LaidOutPage(
    int Number,
    PageSettings Settings,                  // geometry in force for this page (section-aware)
    IReadOnlyList<PlacedItem> Background,    // page fill, behind-text floats — painted first
    IReadOnlyList<PlacedItem> Body,          // flow content, in paint order
    IReadOnlyList<PlacedItem> Foreground);   // in-front floats, headers/footers

// Everything below is positioned absolutely from the page top-left. No backend touches metrics.
abstract record PlacedItem(float X, float Y);

sealed record PlacedLine(                    // one wrapped line of a paragraph
    float X, float Y, float Baseline,
    IReadOnlyList<PlacedGlyphRun> Runs) : PlacedItem(X, Y);

sealed record PlacedGlyphRun(                // shaping + advances already resolved
    float X, float Width, ResolvedFont Font, string Text,
    IReadOnlyList<float> Advances,           // canonical per-glyph advances (the metric model)
    RunDecoration Decoration) : PlacedItem(X, 0);  // color, underline, strike, highlight, tracking

sealed record PlacedImage(float X, float Y, float Width, float Height, ImagePayload Source, PictureEffects Effects) : PlacedItem(X, Y);
sealed record PlacedShape(float X, float Y, ShapeGeometry Geometry, Transform Transform) : PlacedItem(X, Y);  // vector / WordArt, pre-transformed
sealed record PlacedRule(float X, float Y, float Width, BorderEdge Edge) : PlacedItem(X, Y);      // HR, paragraph/cell border segment
sealed record PlacedFill(float X, float Y, float Width, float Height, string ColorHex) : PlacedItem(X, Y);  // shading, page bg
```

Key property: a `PlacedGlyphRun` carries **fixed advances**. The painter positions glyphs at those
advances; the rasterizer's own metrics affect only anti-aliasing/hinting, never positions or wrap
points. This is `DefaultFontSettings.DeterministicRendering` extended from glyph rasterization all
the way up to line breaking.

*As landed, only the wrap-point half of this holds. `PlacedRun` carries a run's start X and its width, not
per-glyph advances, so each painter's own font library still positions the glyphs within a run — line
breaking and run origins are backend-independent, intra-run glyph placement is not. Closing that is
"Remaining work" item 4.*

### The layout pass (the one pagination engine)

```csharp
sealed class DocumentLayoutEngine
{
    public LaidOutDocument Layout(ParsedDocument document, LayoutOptions options)
    {
        var measurer  = new CanonicalTextMeasurer(options.Fonts);  // THE single metric source
        var fragmenter = new Fragmenter(measurer);
        // For each section: build the page's region chain (columns / continuous band),
        // fill the flow through it, spilling to the next region/page on overflow, and
        // emit PlacedItems. Floats register exclusions; tables recurse as sub-layouts.
        ...
    }
}
```

### Regions unify columns, cells, text boxes and float bands

The single most clarifying move: a page's columns, a continuous section's mid-page column band, a
**table cell**, a **text box**, a **float-exclusion band**, and a **header/footer band** are all the
*same thing* — a constrained box that holds flow with a fill order. Today these are four separate
mechanisms (`CurrentColumn` shifting, `TableHeightCalculator`, text-box rendering, and
`PushContentContainer`/`ResolveFlowBand`). Unify them:

```csharp
sealed class Region                          // a constrained box that holds flow
{
    public float Left, Top, Width, Bottom;   // points, page-absolute
    public IReadOnlyList<Exclusion> Exclusions;   // floats carving this region (wrapSquare/Tight)
    public Region? Next;                     // fill order: spill target when this region is full
}
```

Columns stop being special: a 2-column section is a region whose `Next` is the second column whose
`Next` is the first column of the following page. `image_wrap_square` then works because the
continuous section builds a 2-column region chain anchored at the break Y and the fragmenter
fills it.

*Not landed as sketched — this is the one design idea above that did not survive implementation, and it is
worth knowing that the engine works without it. There is no `Region` type: the Fragmenter tracks a column
index and an at-region-top flag directly, table cells lay out through a separate `LayoutCellContent`
sub-layout, header/footer bands through `LayoutBand`, and float exclusions through obstacles that each line
is broken round (`WrapObstacles`, `ParagraphRows`). So the four mechanisms this section
proposed to unify are still four, and every payoff it predicted arrived anyway: all four corpus column
documents match Word including the continuous mid-page switch anchored at the break Y, and
`image_wrap_square` matches Word once the exclusions landed. Unifying them remains a plausible refactor
rather than a described reality — and one with no known defect waiting on it.*

### Lines beside a float

A paragraph is normally broken once, at the column's measure, and its lines are placed. Beside a float each
line has its own measure, which depends on where the line comes to stand, so breaking and placing have to take
turns:

- A paragraph says what its floats keep text off (`ParagraphElement.Wraps`, a `WrapArea` for each drawing
  that wraps, whatever it is drawn as). `Fragmenter.AddWraps` adds them as the paragraph is placed, before its
  first line. A paragraph that moves to the next column or page before its first line takes them back
  (`WrapObstacles.ForgetFrom`) and adds them there, where its floats are drawn too.
- `WrapObstacles` holds the floats of a page, or of a header or footer, as boxes with their clearances, and
  answers which stretches a line's box leaves free (`Stretches`) and where to try again for a line with no room
  (`Below`): the nearest foot, or a line further down beside the outline of a tight wrap, which `WrapOutline` reads.
- `ParagraphRows` is a paragraph as rows, asked one at a time by the code that places it. While no obstacle is
  met it hands out the cached lines, so a page without floats costs nothing more and `MeasureMemory` and
  `Carry` work as before. From the first row that meets one it breaks lines itself.
- `CanonicalParagraphMeasurer.NextLine` breaks one line from a given place in the text (`LinePlace`) into a given
  room (`LineRoom`: the measure, and beside a float where the stretch starts and ends in the column). It is
  `BuildWrap` run over a window of the paragraph's pieces that widens when a line needs more, so a long
  paragraph beside a float is not flattened afresh for every line, and the rules of breaking are in one place.
  `LineWalkTests` walk paragraphs line by line and expect the lines `BuildWrap` makes in one go.

A row may be several lines on one baseline (`RowStretch`), one in each stretch. A row that turns out taller than
it was asked for is set again for its height.

### The fragmenter (the heart — the thing raster lacks)

```csharp
sealed class Fragmenter
{
    // Places a flow of block elements into a region chain, spilling on overflow, applying
    // widow/orphan/keep-next/keep-lines/table-row-split as PLACEMENT rules — computed once.
    public void Place(IReadOnlyList<DocumentElement> flow, Region start, PlacementSink sink);
}
```

Its rules are exactly the 21 measured experiments from `src/page_counts.md`, moved here and applied
once instead of 3×: the hhea line-pitch model, `max(after, before)` spacing collapse, space-before
dropped at page tops, empty-mark heights, end-of-cell collapse, the docDefaults cascades, widow/orphan,
keep abandonment, the exact-fit rule. **The investment in those experiments is preserved — they become
the fragmenter's rule set.**

### Painters (thin — no measurement, no pagination)

```csharp
interface ILayoutPainter
{
    void BeginPage(LaidOutPage page);
    void DrawGlyphRun(PlacedGlyphRun run);   // draw glyphs at run.X + advances, at run baseline
    void DrawImage(PlacedImage image);
    void DrawShape(PlacedShape shape);
    void DrawRule(PlacedRule rule); void DrawFill(PlacedFill fill);
    void EndPage();
}
```

`SkiaPainter` / `ImageSharpPainter` / `PdfPainter` each become a `foreach placed item: draw it`.
`EnsureSpaceFor`, `AdvanceToNextColumnOrPage`, `MoveToNextColumn`, `RenderParagraph`'s widow logic,
`SectionBreakHandler`, `TableHeightCalculator` — all delete from the backends and move into the layout
pass. The HTML/Markdown exporters stay on their own path (they deliberately reflow and are not
paginated), though they could consume the tree's logical structure later.

## The crux: one canonical metric model

Divergence comes from metrics, so the layout pass must own **both**:

- **Line metrics** — the XPS-validated `pitch = (ascent + descent + line gap) × multiplier`, no
  1.20×size floor and no ×1.035 leading boost. Already measured (`src/page_counts.md`, "Height model").
- **Glyph advances / line breaking** — the measured advance model: integer-pixel advances at 120 dpi,
  `ppem = round(size × 120/72)`, `letter ≈ round(linearEm × ppem)`, per-font space elasticity. Already
  measured (`src/page_counts.md`, "Advance model") and already implemented once in PdfSharp — here it
  becomes *the* shared basis, not a per-backend detail.

This is the entire risk surface, even with unlimited effort: the model must reproduce **Word's actual
wrap points and line heights** (Word lays out with GDI/DirectWrite) across every bundled font. The
ledger has measured this to ±1px and validated the height model against XPS, so it is achievable — but
it is *the* work. Get it right and every backend inherits Word-fidelity for free; get it wrong and
every backend inherits the *same* error (still strictly better — one error to calibrate against one
target, versus three that cancel differently and mask the model).

*Update, as measured: the space elasticity landed as pen-position rounding (step 1) rather than an explicit
factor, and the per-font factor itself was later ruled out empirically (the Phase A note under the PDF
cutover). The integer-ppem half of this section is **wrong**, and knowing why matters more than the sentence
it replaces: a repeated-glyph probe shows Word rounds the pen POSITION to a whole device pixel but never
quantizes the em, so the advance model above is right about the rounding and wrong about where it applies.
Rounding the em too — onto a fixed 120-dpi grid at that — was what produced the `Ppem` grain, since fixed.
See "Remaining work" item 1 and `src/page_counts.md`.*

*Second update (2026-08-18): both prior paragraphs were half right, and reading Word's XPS per-glyph
advances directly (todo #43's Calibri investigation) settled the whole question. Word DOES quantize the
em — its XPS declares 7.8pt (13px at 120 dpi) for 8pt text — and takes per-glyph GDI natural widths on
that grid: most Calibri glyphs at text sizes snap to whole pixels (n at 12pt is 11px uniform, +4.7% over
linear), while un-snapped glyphs run linear at the rounded em plus a half-twip. The snap is per glyph AND
per authored size — 10.5pt and 11pt both render on an 18px em with different n advances — so no closed
ppem formula reproduces it, and neither DirectWrite's GDI-compatible mode (rounds cells Word keeps
fractional) nor GDI's integer APIs (integer everywhere) match Word cell-for-cell. The landed resolution
keeps the unrounded-em linear track for fonts without measured data (the repeated-glyph probe's
conclusion stands there: for those fonts the linear mean is the best single track, and rounding the em
regressed) and carries Word's actual advances per (face, half-point size, codepoint) in
`src/Fonts/*.wordadvances` sidecars, measured from Word's XPS by `scripts/generate-word-advances.py` and
consumed by `CanonicalTextMeasurer.LinearPixels` via `FontMetrics.WordAdvances`. GPOS pair kerning
followed on 2026-08-19 — Word's measured quantization (1/16 px kern snap, whole-pixel pair rounding) and
probed gating, applied at measure time (`FontMetrics.KernPairs`, `PairKerning`). Sidecars for the five
bundled Calibri faces are generated but still ship PARKED (`.wordadvances.pending`): with kerning landed
the remaining blocker is the table/autofit interplay under changed advances, not the advances themselves.
Ledger: `src/todo.md` #43.*

*Third update (2026-10-02): the second update read the right numbers and drew the wrong conclusion from
them. The sidecars went live on 2026-08-30 and were deleted five weeks later, because the XPS shows where
Word DRAWS glyphs and Word does not break lines there. Asked directly instead of read off the page:*

- ***Line breaks.** One sentence per paragraph, the right indent stepped a pixel at a time. The narrowest
  measure the sentence still fits on is `ceil(linear width)` — design units at the size as authored, plus
  GPOS kerning scaled the same way — on 76 of 76 thresholds: Calibri, Arial, Aptos and Times New Roman;
  10, 11 and 12pt; compatibility modes 12 and 15; kerning on and off; left-aligned, and justified in
  mode 12. The sidecars measured the same sentences from 1.6% under to 4.2% over (Calibri 12pt: 785px for
  a sentence whose linear width is 757).*
- ***Autofit.** 990 single-cell tables: the column is the linear width plus the cell's chrome, within 1px
  on 902 and within 1.7px on all (`docs/word-features.md`, Table Auto-fit).*
- ***What the XPS records instead.** Whole-pixel glyph advances at the em rounded to a whole pixel. Inside
  a run the pen may fall 5.5px behind its linear position before a glyph is widened by a pixel (2026-12-28;
  first read as about 5, off one glyph repeated 5 to 160 times, 300 runs: 296 within 1px of that model, 235
  of a per-glyph one). The whole of the pen's way, tabs and pictures included, is `docs/word-features.md`,
  Kerning, "how Word's pen goes along a line". A run
  that kerns draws each pair's kern rounded to a whole pixel on top (2026-11-08, `_probe_kerndraw_c12`).
  A space brings the pen up to `floor(linear + 0.4)` when that is ahead of it — only once it trails the
  linear position by more than 0.6px — and never pulls it back when it is ahead. And a line that drew wider than its measure has its spaces narrowed until it fits — which is what
  the "space-compression wedge" of 2026-08-30 had modelled as a breaking rule. Word was not squeezing a
  line to avoid a wrap; it was squeezing the drawing of a line that already fitted on its linear width.*
- ***Why the sidecars looked right.** A sidecar cell was the mean advance of a 20-glyph run, and 5px of
  lag spread over 20 glyphs is a quarter pixel: `max(whole-pixel advance, linear − ¼px)` reproduces 99.6%
  of the kerning-free Calibri table at 6-24pt. The tables were a faithful record of 20-glyph runs and
  described no other run length.*

*So every face measures on the linear track (`CanonicalTextMeasurer.LinearPixels`), which is where the
first update had left it, and the sidecars, their generator, the Word-track measurer and the wedge are
gone. Corpus effect over the 597 Word pages: no page count moved; Skia 61 pages closer to Word and 31
further (summed AE −0.061), PDF −0.051, ImageSharp −0.019; and in the 30 scenarios whose line breaks
changed, 417 of the 485 long lines that Word sets today are reproduced verbatim, against 276 before. The
lines that still part from Word's point the same way: four measured in the corpus break a word early
because their kerning never reaches the measurer, and in each the linear kerned width is the one that
fits. What is still open is `src/todo.md` #43: that kerning gap, how glyphs are placed inside a line, mode
15's squeeze of justified lines, and the two places the engine's own rounding still parts from Word's
(the kerned-pair rule and the pen rounding in the fit test).*

*Kerning followed the same day, in two halves. `w:kern` comes down the style ladder like any other run
property — document default, table style, paragraph style with its `basedOn` chain, character style, the
run's own `w:rPr`, 52 probed cases — where the parser had read only docDefaults and the run. And the
measurer adds the GPOS pair adjustments linearly, the pairs that straddle a space included, in place of
the drawn pair rule, which once kerning reached all text over-fitted Aptos lines by up to 4px. Those four
lines now break where Word's do, no page count moved, and over the 597 Word pages Skia is −0.043 AE (31
pages closer, 22 further). Skia and PDF kern their ink since the next day (`docs/word-features.md`, Kerning). That leaves in
`src/todo.md` #43 glyph placement — Word's whole-pixel drawn advances — mode 15's squeeze of justified
lines, and the pen rounding in the fit test. The cascade and the two kerning probes are written up in `docs/word-features.md`, Kerning.*

*Fourth update (2026-10-11): the last two of those are closed, and a third case of "what Word draws is
not what Word breaks on" turned up beside them. Each was asked the same way, a paragraph per whole pixel
of measure and the break read off the XPS:*

- ***The fit test.** A word stays while the line's UNROUNDED linear width is within the measure
  (`CanonicalParagraphMeasurer.LinearPoints`); the pen is still rounded once per line, for placement only.
  A box sized from a line reads the same unrounded width (`WrapLine.LinearWidth`), which is what had
  coupled the test to autofit. The float slack on the comparison came down from 0.012pt to 0.002pt with
  it: at 0.012 eight probed lines fitted a measure Word wraps them at, 0.017px short of it.*
- ***Mode 15's justified squeeze.** A justified line takes one more word, its spaces narrowed, when the
  squeeze is at most a quarter of each space and, per space, at most half the stretch the line would need
  without the word (`docs/word-features.md`, Justified Alignment). 1,606 probed paragraphs across modes 12
  and 15; the engine reproduces all but one, which holds a ligature (`src/todo.md` #43).*
- ***A bordered run.** Word draws a `w:bdr` run at its pixel-floored inset and charges the line the whole
  declared stack and space on each side (`docs/word-features.md`, Run Border): the pen and the fit test
  part company, so a wrap piece carries a fit-only charge (`Piece.FitPixels`) beside the pixels it moves
  the pen. 2,920 probed paragraphs, all reproduced.*

*Corpus effect of the three together with the day's spacing and pagination fixes, over the Skia pages
the container re-rendered: 51 closer to their references against 13 further, no Word page count moved,
and the furthest page out is +0.36 mean grey levels (header_row_repeat/01 p2, whose rows now sit where
Word's do). What is left in `src/todo.md` #43 is glyph placement inside a line and the ligature advance.*

## Migration checklist (sequence matters even unbounded)

Build alongside the existing renderers; do not delete anything until all three backends consume the tree.

**A note on names.** The type and method sketches in the proposal above are the design as first drafted; the
implementation refined several, and the checklist and cutover logs below use the landed names. `PlacedGlyphRun`
became `PlacedRun` (per-glyph advances deferred — see step 2); `LaidOutPage`'s sketched
`Background`/`Body`/`Foreground` triple collapsed into a single paint-ordered `Items` list, with
behind-versus-in-front resolved as the Fragmenter assembles it (`AddBodyFloat`'s `behind` flag) rather than by
the painter picking a list; the sketched `PlacedRule`/`PlacedFill` became
`PlacedBorder`/`PlacedShading`, with `PlacedCell`/`PlacedTableRow` added for tables; the `DocumentLayoutEngine`
section walk folded into the `Fragmenter`, whose entry point is `Fragmenter.Layout`
returning a `LaidOutDocument` (not the sketched `Place(flow, region, sink)`); the `Region` chain did not land
as a type at all — the Fragmenter tracks the column chain directly (see the update note under "Regions
unify …"); and each backend's painter draws
through the render context's own primitives rather than a common `ILayoutPainter` interface.

- [x] **1. `CanonicalTextMeasurer`** — landed (`src/Morph/Fonts/FontMetrics.cs`,
      `FontMetricsReader.cs`, `src/Morph/Layout/CanonicalTextMeasurer.cs`, `CanonicalMetricsTests`).
      A backend-independent reader pulls `head`/`hhea`/`hmtx`/`cmap` from the font file; the measurer
      computes line heights (Auto/Exactly/AtLeast), the pixel-quantized advance width, and greedy
      wrap. Line pitch is pinned to the XPS numbers (Aptos 12pt = 14.65pt, Calibri 10.8pt = 13.18pt)
      and advances to an independent parse. **Wrap validated** (`CanonicalWrapAgreementTests`): the
      canonical wrap agrees with the raster backend's own font engine on **~99.3%** of a corpus
      paragraph sample. The advance model uses **pen-position rounding** — the whole-line total tracks
      the linear ideal to within half a device pixel, so per-glyph error can't accumulate and
      over-wrap; this is the "inter-word spaces are elastic upward" behaviour, spread across the run.
      The lone residual is one Calibri 10pt paragraph a sub-pixel from its boundary. (Over the whole
      corpus as it stands on 2026-10-02 the rate is 97.1%, 404 of 416 paragraphs — the gate now walks
      every input rather than a sample, and twelve near-fit lines land either side of the measure.) The
      **`IParagraphMeasurer` surface adapter** landed too (`CanonicalParagraphMeasurer`,
      `CanonicalParagraphMeasurerTests`): multi-run greedy wrap (a mid-word format change never splits
      the word), per-line height = the tallest run's hhea box under the spacing rule, and Word's
      before/after spacing — font resolution injected as a delegate so a caller wires a
      `FontResolver<FontMetrics>`. *All of this bullet's tail has since resolved: step 6 landed the
      adapter as the default raster path's measurer; tabs landed (position-dependent advances resolved in
      the measurer's `BuildLineItems` — the tabs slice under step 5) and first-line/hanging indents
      landed in the adapter's wrap plus the Fragmenter's `FirstLineIndentOffset`; and the once-planned
      per-font upward space factor was investigated and ruled out empirically (the Phase A note).*
- [x] **2. Layout-tree types** — landed (`PlacedItem` base carrying the bounding box, with
      `LaidOutDocument`, `LaidOutPage`, `PlacedLine`, `PlacedTableRow`, `PlacedCell`, `PlacedImage`,
      `MeasuredLine`). `PlacedLine` carries its baseline and the `PlacedRun`s to paint (text, width and
      `RunProperties` for font/colour/decoration) — one per contiguous source run on the line, so a
      mixed-format line ("plain **bold** plain") is several runs at their own X and a uniform line is one,
      and a painter draws without re-measuring — plus its inline `PlacedImage`s (bottom on the baseline).
      `PlacedTableRow` carries its `PlacedCell`s (box, shading, borders, and the cell's laid-out content).
      Each run's X is the canonical pen position at its start, its width the pen distance to the next
      boundary; per-glyph advances (exact intra-run boundaries) and the rule/shape and floating placed-item
      kinds attach as later slices.
- [x] **3. `Fragmenter` — block-flow + table + column slices landed** (`Fragmenter`,
      `CanonicalFragmenterTests`, `FragmenterPageCountTests`). Multi-column flow with **line-level
      page/column breaks** (a paragraph too tall for the space left splits at a line boundary and
      continues in the next column or page — the thing the raster backends cannot do) and **row-level
      table breaks** (a table taller than a column flows row by row, re-emitting `w:tblHeader` rows and
      absorbing a trailing run of empty rows), reusing the shared `TableLayout`/`TableHeightCalculator`
      with the canonical measurer so the two paginate a table identically. Content fills column 0 to the
      bottom, then column 1, and the last column overflowing starts a page; `w:br` column breaks advance
      the column. Plus the measured rules: max-collapse paragraph spacing, space-before dropped at a broken
      region (column or page) top, empty-paragraph mark line, explicit-break blank pages (experiment 18),
      an exact bottom-of-region fit for paragraph flow, and the backend's rounding tolerances mirrored for
      table fit. **Validated: 96/96 = 100% on the corpus's pure-block documents, 150/153 = 98.0% once plain
      text tables are added, 154/157 = 98.1% with multi-column flow, 156/157 = 99.4% once the
      w:contextualSpacing collapse lands, 182/183 = 99.5% once inline images join the set (the measurer
      sizes each line to its tallest inline image, so they paginate), 238/239 = 99.6% once non-wrapping
      body floats join too (they take no flow space, so pagination is unchanged), 260/261 = 99.6% once
      flow-neutral section breaks join (NextPage as a page break, Continuous as a no-op, same geometry), and
      274/276 = 99.3% once per-section geometry lands (a NextPage or even/odd break switching page size,
      margins or column count, plus even/odd parity filler pages) — all four corpus column documents match**
      — one backend-independent pass reproducing Word's pagination. Two misses remain: resumes/13 (a sub-line
      knife-edge Word's own backends straddle, 6 vs 5) and business-plans/15 (18 vs 19, a one-page knife-edge
      across a nineteen-page multi-geometry document). Columns are equal-width within a section.
      Remaining slices: per-section geometry (a section break switching column count or page size,
      including the continuous mid-page kind — the newsletter masthead → body case); widow/orphan and
      keep-next/keep-lines; float exclusions (reuse `ResolveFlowBand`); images and nested tables inside a
      cell; floating tables; header/footer band height. *All but one of these landed — per-section geometry,
      widow/orphan + keep-lines, cell images and nested tables, floating tables, float wrap exclusions and
      the header/footer bands are in the cutover logs below, and both misses named above closed too
      (`business-plans/15` by row splitting, `resumes/13` by the measurer fixes). Keep-next landed
      2026-09-30 as a placement rule — paragraphs, chains of them and table rows, from Word probes (see
      `docs/word-features.md`, Keep With Next); until then the engine ignored it outright. Inline images
      inside a nested table are unmeasured.*
- [~] **4. `DocumentLayoutEngine`** — the section walk, per-page region chains and header/footer bands all
      landed, folded into the `Fragmenter` rather than a separate class (per-section geometry, even/odd parity
      pages, the Continuous mid-page column switch and header/footer band layout are in the raster-cutover log
      below). The held piece LANDED 2026-08-05 (64f676828): `ParseSectionBreak` reads the *following*
      section's `w:type` (ECMA-376 §17.6.22) through the same lookahead the page settings use. It closed
      resumes/10's stranded per-page circles (the engine never broke at its section boundaries — section 1
      authors `continuous` for its own start, sections 2-3 author none → nextPage), moved
      image_wrap_square sub-grey-level with its page count unchanged, and left production's PDF snapshots
      byte-stable across the corpus.
- [x] **5. `PdfPainter` — LANDED as the DEFAULT PDF path (the flip, 2026-08-06)** (`PdfPainter`,
      `PdfPainterTests`). A pure draw pass over a `Fragmenter`-produced `LaidOutDocument` — no measurement,
      no pagination — reusing `PdfRenderContext` for font and brush resolution. The flip passed the parity
      gate at the eighth measurement: aggregate **+0.0017** over `PdfTextEngine` against Word (trajectory
      −0.0054 → … → +0.0017 across eight measurements), three of the four remaining per-doc breaches
      mechanically cleared, and the one stand (business/05) full-resolution-verified as a constant 3pt
      header-reservation step. `MORPH_PDF_ENGINE=off` was the kill switch for a day; `PdfTextEngine` +
      `PdfPageRenderer` survived only as that switch and the uncovered-document fallback until step 8.3
      deleted all three.
      All 1173 pdf_result baselines regenerated to engine output; raster baselines byte-untouched;
      `resumes/13` now renders Word's 5 pages on every backend. The feature log (the ~30 slices it
      renders, in landing order) is "The PDF painter — what landed" below.
- [x] **6. `SkiaPainter` + `ImageSharpPainter`** — the payoff step, LANDED as the DEFAULT raster path for
      covered documents (98.8% of the corpus). Both are thin painters of the same tree; the raster knife-edges
      collapse (raster now paginates identically across backends — one answer, not a straddle). The gate is
      `MORPH_SKIA_ENGINE` / `MORPH_IMAGESHARP_ENGINE != "off"` (the env var became a kill switch, not an opt-in);
      an uncovered document fell through to the production `<Backend>PageRenderer` — until the raster deletion
      removed both the fallback and the switches (step 7's raster half). The flip landed at
      covered-doc parity (aggregate −0.0001), decoupled from step 5 — PDF stays on `PdfTextEngine`, so a covered
      document's PNG and PDF page counts can still diverge until the PDF flip. All covered raster baselines
      regenerated. The whole-paragraph pagination and duplicated `TextRenderer` layout code still exist as the
      fallback; deleting them is step 7. See "The raster cutover (step 6), in detail".
- [x] **7. Delete — COMPLETE (2026-08-06).** Every production renderer, its pagination, and the
      two-path scaffolding are gone; the engine is the only way a Morph document reaches a page. The
      chain ran in six slices, each built, suite-green at 3068/3068 and committed on its own:
      - **8.1** moved the ~500-line warp block per raster backend out of the page renderers into their
        `<Backend>WordArtRasterizer`, gated on producing byte-identical baselines.
      - **8.2** deleted `SkiaPageRenderer`, `ImageSharpPageRenderer` and both `TextRenderer`s (~8300
        lines) with the raster kill switches, moving the keep-list statics to
        `SkiaShapeDrawing`/`ImageSharpShapeDrawing`.
      - **8.3** deleted `PdfTextEngine` + `PdfPageRenderer` (2983 lines) and `CountPagesIfRequired`'s
        duplicate layout pass, moving six shared statics to `PdfShapeDrawing`. The five tests that
        instantiated the text engine were rewritten onto the canonical measurer and the `Fragmenter`
        rather than dropped — the indent-wrap, leading-tab and contextual-spacing rules they guard now
        live once, so they moved to `SpecTests/Layout` as `CanonicalIndentWrapTests` /
        `CanonicalContextualSpacingTests`.
      - **8.4** deleted `PageRendererBase` (1828) and `SectionBreakHandler` (122), which had no
        subclasses left, and with them `FloatingPosition` + `FloatingBounds` — reachable only through
        the base renderer's float placement.
      - **8.5** slimmed `RenderContextBase` from 447 lines to 91. A member-by-member sweep found 22
        unused: the flow cursor and page/column advance, header/footer reservation, the float-wrap
        exclusions, the contextual-spacing carry, page numbering and all five line-numbering methods.
        The context is now the drawing context its name always implied.
      - **8.6** retired `EngineCoverage`, the four engine-path test classes and the `RenderViaEngine`
        indirection. `TableHeightCalculator` was NOT folded — the `Fragmenter` is its main caller, so
        it is shared code, not residue.

### How the work ended

The checklist is **complete**: every step from the parser seam to the deletion landed, the PDF flip went in
on 2026-08-06 at aggregate +0.0017 over the renderer it replaced, and the page-count knife-edges that
outlived it closed afterwards — the corpus stands at 325/325 on every backend.

**Nothing in this section is open work.** Items 1 and 2 are the historical record of how the PDF gate was
fought down from −0.0054 to +0.0017 and how the last coverage hold-out fell; items 3 to 5 are the
backlogs as they stood at the deletion, several since closed. What is genuinely still open lives in
`src/todo.md`, and the two durable lessons from the measurement campaign are worth carrying into any
future gate:

- **A metric that is silently absent reads as agreement.** `PageDiffs` returns null when a scenario's page
  count differs from Word's, so a snapshot diff reports "nothing changed" for exactly the documents most
  likely to be broken. Confirm a metric exists before believing it.
- **SSIM can fall while positions improve.** It mis-verdicted four changes in one session, twice in the
  direction that would have discarded a correct fix. Adjudicate a threshold breach by landmark position at
  full resolution, not by the aggregate number — and never treat "position is better" as licence to ship a
  wash. `docs/fidelity-audit.md` carries the method.

The business/05 "3pt header-reservation step" that stood last against the gate is closed (2026-08-06), and
its recorded cause was wrong — a useful reminder that an attribution surviving several measurement rounds is
not thereby verified. The header is `null` on that page (`w:titlePg` with only a default header), so
`HeaderReservedTop` never ran; the 3pt was `TableHeightCalculator` growing three `w:hRule="exact"`
letterhead rows by their four collapsed border edges, which ECMA-376 §17.4.81 forbids — an exact height
is verbatim. Exact rows are now exempt, and every backend moved closer to Word.

1. **The PDF flip** (step 5 D) — *history.* Painter and predicate were done; the flip was held on the font/image tail
   (measured −0.0054 before the empty-mark phantom-run fix, described in the step-5 painter log below). That
   reading — the tail read as Aptos display-font wrap width amplified by PDFium's harsher AA (the
   post-raster-flip update below) — was half wrong: a visual PDF check (rasterise engine-PDF and production-PDF at
   150 DPI, diff per-paragraph Y) traced the *worst* per-document losses to the phantom-run spacer bug, not
   AA, and fixing it recovered resumes/11 and /18 by +0.07…+0.09. What remains is a genuine mix. The
   wrap-*width* losers (business/05 10.5pt, resumes/15 10pt) are the **`Ppem` grain** — **root-caused
   2026-08-02, and it is a bug in this engine rather than the ceiling it was first taken for.** Measuring a
   repeated glyph through Word (60 `n` on a line, so the gap between ink starts *is* the advance, over
   Calibri/Aptos/Arial at 8–16pt) shows Word does not quantize the em at all: advances land on whole device
   pixels, but their mean tracks the plain fractional advance, and W(10.5)/W(11) measures 0.952 against
   fractional's 0.955. `Ppem(size) = round(size × 120/72)` rounds the em onto a fixed 120-dpi grid regardless
   of the output resolution, collapsing 10.5pt and 11pt onto one em though their nominal widths differ by
   4.5%. The damage is not the size of the error but its **discontinuity**: measured against Word the RMS is
   1.61% versus fractional's 1.07% — nearly a wash — while the swing between *adjacent* point sizes is 3.97%
   versus 0.90%. A smooth bias shifts every size alike and cancels in relative layout; a 4% jitter between
   neighbouring sizes wraps a 10pt document early and an 11pt one correctly, which is exactly the observed
   symptom. The earlier reading — that Word sits between the two models, so no model reaches it — came from a
   noisier probe and does not reproduce.

   **The fix landed** (`Ppem` → `EmPixels`, the em unrounded, the pen position still quantized once per line
   as Word does), and it bought less than the diagnosis implied: aggregate **+0.0006** against Word over the
   corpus, 36 snapshots improved / 218 flat / 18 regressed, and **page-count agreement unchanged** at 321/324
   — removing the grain moved no page break at all. It did **not** bring the PDF flip into range: +0.0006 does
   not close −0.0050, so the font/image rasterization tail is now the whole of that gap rather than half of
   it. See "The PDF cutover (step 5)" and `src/page_counts.md` for the numbers.

   **Re-measured 2026-08-02, after the coverage and wiring work, and the flip is still held.** The gate was
   run properly this time: the engine gate was toggled *in source* (the container wrapper does not forward
   env vars, so an env-var toggle silently measures production against itself and reads as perfect parity),
   the suite re-rendered every covered document, and each scenario's `pdf_result.received.json` was diffed
   against its committed `.verified.json` — both carry per-page SSIM against Word from the same in-container
   plumbing. Over **286 documents: 46 improved, 207 flat, 33 regressed, aggregate −0.0050** against a −0.002
   bar, worst `cards/05` −0.107, `brochures/04` −0.087, `cover-letters/12` −0.074. That is the 2026-07
   figure (−0.0054) essentially unmoved, which is the useful part: closing three coverage hold-outs and the
   painter's font wiring did **not** shift the PDF gap, so the gap is neither coverage nor wiring. It is the
   font/image rasterization tail plus the `Ppem` grain above (since fixed, for +0.0006 — so the tail is now
   the whole of this gap) — the losers are art- and font-heavy templates,
   while the engine *wins* on tables (`header_row_repeat/01` +0.076, `business-plans/12` +0.051, `menus/08`
   +0.045, `table_multipage` +0.031).

   One result worth keeping separate from the verdict: **zero of the 286 changed page count.** The engine
   paginates PDF exactly as `PdfTextEngine` does, everywhere. The pagination half of the cutover is done and
   measured; only rasterization fidelity holds the flip.

   **Re-measured 2026-08-04, with both measurer fixes in — held again, but the gap is now well
   characterised.** After the `Ppem` grain and the `usWinAscent` baseline landed (the two defects that turned
   out to be stacked on the raster hold-out), the same source-toggled measurement over 308 scored documents:
   **51 improved / 231 mid / 26 breaching, aggregate −0.0029** against the −0.002 bar, zero page-count
   changes. So the fixes recovered roughly **40% of the −0.0050 gap**, and what remains finally has the shape
   the "tail" label always claimed: the breach list is led by the compound-image and full-page-gradient
   documents (`cards/05` −0.107, `cover-letters/12` −0.090, `brochures/04` −0.085) with the residual spread
   across art-heavy templates, while the engine's wins are the table set (`header_row_repeat/01` +0.087,
   `resumes/03` +0.070, `business-plans/12` +0.051). The verdict machinery this time also proved the
   silent-absence guard: eight scenarios' metrics are suppressed by standing page-count mismatches vs Word
   and seven more changed pixels without metric rows — all listed by the gate as unverified rather than
   passing silently. Closing the remaining −0.0009-to-bar needs either the image/gradient rasterization work
   or the shared line-pitch tail, not another measurer sweep. **The pitch tail has since been root-caused
   and FIXED (2026-08-04): the parser's invented default line-spacing multipliers (1.04 on the style path,
   1.08 on the style-less-paragraph path) where Word treats an absent `w:line` as exactly single — probed
   with long wrapping paragraphs at ±0.35px resolution, full ledger in `src/page_counts.md`. Corpus-wide
   the correction measured +0.0079 aggregate SSIM with page counts moving only TOWARD Word.**

   **Re-measured with the pitch fix in (2026-08-04, third measurement): aggregate −0.0022 — 0.0002 short
   of the −0.002 bar, held again.** 307 scored, 56 improved / 226 mid / 25 breaching. Two readings matter
   for the next attempt. First, the engine's PDF page counts now beat production's: `resumes/13` renders
   Word's 5 pages where production PDF renders 6 (the gate scorer flags it as a count change — it is a
   regained agreement, production's side had no metrics to compare). Second, the pitch fix RAISED the bar:
   it landed in the regenerated production baselines too, so production PDF improved under the engine
   (e.g. `cover-letters/03` production +0.055, which now shows as an engine breach at −0.065). The breach
   list is otherwise still led by the compound-image/full-page-gradient tail (`cards/05` −0.107,
   `cover-letters/12` −0.090, `brochures/04` −0.072). The remaining 0.0002 needs the image/gradient
   rasterization work — the one lever left with the measurer now probe-exact on pitch, baseline and em.

   **Fourth measurement (2026-08-05, after the cards/05 pair of fixes): the AGGREGATE clears the bar for
   the first time — −0.0012 against −0.002** (trajectory −0.0054 → −0.0050 → −0.0029 → −0.0022 →
   −0.0012), 58 improved / 228 mid / 20 per-doc breaches. The locked per-doc clause still holds the flip:
   the scripted landmark adjudication (per-page ink-band positions vs Word, engine vs production) CLEARS
   five of the twelve worst — `cover-letters/12` (engine 11.9px mean error vs production 15.1),
   `brochures/04` (37.5 vs 55.0), `brochures/01` (tie), `business-plans/03` (19.0 vs 24.4),
   `cover-letters/10` (tie) — and CONFIRMS seven as real engine deficits: `business-plans/05` (59.5px vs
   13.0), `agendas-minutes/05` (32.3 vs 5.0), `business/05` (29.3 vs 0.8), `business-plans/08` (page 2:
   24.8 vs 7.3), `labels/12` (13.2 vs 0.4), `business-plans/10` (pages 2-3), `resumes/10` (all pages,
   ~2×). Those seven (plus the eight breaches below rank 12, unadjudicated) are the flip's remaining work:
   per-document position defects of the same species as the cards/05 pair, each with a page number and a
   magnitude attached.

   **Fifth measurement (2026-08-05, after the anchor-resolution, cell-alignment and section-start fixes):
   aggregate −0.0001 — exact parity** (trajectory −0.0054 → −0.0050 → −0.0029 → −0.0022 → −0.0012 →
   −0.0001), 60 improved / 233 mid / 12 breaching. The landmark adjudication CLEARS seven of the twelve
   (`cover-letters/12` 11.9px vs production's 15.1, `brochures/04` 37.5 vs 55.0, `brochures/01`,
   `business-plans/03` 19.0 vs 24.4, `cover-letters/10`, `newsletters/14`, `labels/14` — ties or engine
   wins that SSIM mis-scores) and five stand: `business-plans/08` p2 (17.7 vs 7.3 — the undug second
   component of its page-top offset), `resumes/10` (6.2/11.0/6.5 vs 3.6/4.3/4.3), `newsletters/05`
   (mixed — the engine WINS p2 21.2 vs 34.9 but loses p1/p3/p4), `brochures/03` p1 (14.0 vs 1.5), and
   `business/05` (29.3 vs 0.8 by the coarse band metric — previously shown to be a segmentation
   artifact; at full resolution the engine tracks production within a constant 6px). The engine also
   still renders `resumes/13` at Word's page count where production does not. The five stands are the
   whole distance to the flip.

   **Sixth measurement (2026-08-05, after the business-plans/08 carried-after fix and the measurer
   DefaultFont fallback): aggregate +0.0002 — the engine beats production on aggregate for the first
   time** (trajectory −0.0054 → −0.0050 → −0.0029 → −0.0022 → −0.0012 → −0.0001 → +0.0002), 60 improved
   / 235 mid / 10 breaching. The landmark adjudication CLEARS seven of the ten (`cover-letters/12`
   11.9px vs production's 15.1, `brochures/04` 37.5/70.9 vs 55.0/82.1, `brochures/01`,
   `business-plans/03` 19.0 vs 24.4, `cover-letters/10`, `newsletters/14`, `labels/14`). Three stand:
   `resumes/10` (6.2/11.0/6.5 vs 3.6/4.3/4.3), `newsletters/05` (mixed — engine wins p2 21.2 vs 34.9,
   loses p1/p3/p4), and `business/05` (29.3 vs 0.8 on the coarse metric; known segmentation artifact —
   full resolution shows a constant 6px / 3pt header-reservation step). Trap-4 diligence over the
   metric-suppressed docs: page counts engine = production everywhere (the wordart "13 vs 15" was
   received-PNGs-only-for-changed-pages, not a count change); pixel sweep adds one unscored deficit,
   `cover-letters/09` (engine 26.0px vs production 17.5 on its single page), and one unscored win
   (`complex_tables` p1 62.1 vs 70.6). The per-doc clause therefore still holds the flip on
   resumes/10 + newsletters/05 (+ business/05 if its artifact reading is not accepted); the aggregate
   clause passes with headroom.

   **Seventh measurement (2026-08-06, after the cell-contextual/empty-after/float-deferral slice, the
   measurer DefaultFont fallback, and the ParseSectionBreak w:type fix): aggregate +0.0004 — the third
   consecutive improvement** (trajectory −0.0054 → −0.0050 → −0.0029 → −0.0022 → −0.0012 → −0.0001 →
   +0.0002 → +0.0004), 59 improved / 236 mid / 8 breaching. The landmark adjudication clears SIX of the
   eight (`cover-letters/12` 11.9 vs 15.1, `brochures/04` 55.0-tie/70.9-win, `business-plans/03` 18.0
   vs 24.4, `brochures/01` tie, `brochures/03` exact tie 1.5/1.5 + 0.0/0.0 — its −0.0425 SSIM entry is
   a pure mis-verdict, `cover-letters/10` 54.6 vs 53.7 tie). `resumes/10`, `newsletters/14` and
   `labels/14` left the breach list entirely. TWO stand: `newsletters/05` (mixed — engine wins p2 21.2
   vs 34.9, loses p1/p3/p4 at 26.8–36.8 vs 17.2–18.1) and `business/05` (29.3 vs 0.8 on the coarse
   metric; the full-resolution reading remains a constant 3pt header-reservation step). The trap-4
   sweep: `cover-letters/09` RESOLVED (engine-vs-production 15.0 → 4.8, and by landmarks the engine
   beats production 2.5 vs 15.6 against Word); page counts engine = production everywhere;
   `resumes/13` stays the scorer inversion (engine matches Word's 5, production renders 6). The
   per-doc clause is held by one genuinely mixed document and one metric artifact.

   **Eighth measurement (2026-08-06, after the inline-image measurement fix): aggregate +0.0017 — a
   four-fold jump, passing the −0.002 bar with 3.7× headroom on the positive side** (trajectory
   −0.0054 → −0.0050 → −0.0029 → −0.0022 → −0.0012 → −0.0001 → +0.0002 → +0.0004 → +0.0017). Only
   FOUR breaches remain (was 25 at the third measurement); the landmark adjudication clears three
   (`cover-letters/12` 11.9 vs 15.1, `brochures/01` tie, `brochures/03` exact tie). `newsletters/05`
   left the breach list entirely (the image-height fix), as did `resumes/10` (now −0.0141, below the
   bar). **The gate stands on `business/05` alone**, and its full-resolution verification at this HEAD
   shows the engine tracking production at a CONSTANT +2.9pt on every band — the characterized 3pt
   header-reservation step (engine `HeaderReservedTop` sums only paragraphs; production measures the
   painted header including tables) — while both paths share an identical +233px drift vs Word at the
   page bottom that is not engine-specific. The −0.0503 SSIM entry is the coarse metric inflating that
   constant offset. Page counts: engine = production everywhere; `resumes/13` remains the inversion
   where the engine matches Word's count and production does not. Every other clause of the gate
   passes.

   **The `resumes/01` / `compatibility_mode_14` breach pair (−0.045 each) is root-caused (2026-08-04), and
   the engine is the *correct* side of it.** The two are byte-identical templates: a résumé table whose
   section rules are 2.25pt cell borders on 72/144-twip `atLeast` spacer rows holding one empty 11pt
   paragraph. Instrumenting the shared `TableHeightCalculator` under both measurers showed all eight row
   heights identical except the two spacer rows: engine 16.21pt, production `PdfTextEngine` 13.96pt — the
   2.25pt interior-edge growth the engine opts into and production does not. Two Word probes settled which
   is right: interior horizontal edges grow the row by the **full** border width (measured at 0.5 / 2.25 /
   4.5 / 6pt insideH and with per-cell authored borders — all full width, content inset below the drawn
   edge), and an empty spacer row is one mark line plus the full edge. (The first spacer probe read the
   mark line as carrying a ~1.04 inherited multiplier; the later higher-precision wrapping-paragraph probe
   corrected that — absent `w:line` is exactly single, and the 1.04 was Morph's own invented default
   reflected back by the comparison render.) Production still *scored* closer to Word on this page because
   its −2.25pt-per-spacer shortfall partially cancelled the multiplier drift both paths shared — a
   compensating-error pair the engine's correct rows unmasked. With the single-spacing fix landed the
   engine tracks Word within 0–4px over resumes/01's whole page, and the pair flipped from the two worst
   PDF-gate breaches (−0.045 each) to two of its biggest wins (+0.06 to +0.11).
2. **Coverage is total — 325/325, asserted by `EngineCoverageTests` — and the ascent defect that held the
   last document out is fixed.** `image_wrap_square` was a Calibri document whose whole body sat 10px high
   because `CanonicalParagraphMeasurer.AscentPoints` put the baseline at hhea `Ascender` where Word (GDI)
   uses `usWinAscent` — a font-specific gap (0.071 em for Aptos, 0.202 em for Calibri) that Aptos's corpus
   dominance kept invisible. `FontMetrics.BaselineAscentUnits` now reads `usWinAscent` (168 documents
   improved, +0.00287 aggregate) and `image_wrap_square` is admitted (+0.0392 in-container). The line
   *pitch* stays on the hhea box, XPS-validated. Two follow-on findings are pinned by
   `BaselineAscentContractTests`: the `USE_TYPO_METRICS` flag is deliberately ignored (honouring it matched
   the production backends exactly but moved the corpus −0.0017 away from Word — Word is GDI, GDI ignores
   the flag), and SkiaSharp's reported ascent is platform-dependent (usWinAscent on Windows, hhea ascender
   under FreeType on linux — the metrics the container baselines were drawn with), so "match production" is
   not a single target across platforms and the rule anchors to Word instead. *Superseded 2026-09-04:* the
   `usWinAscent` reading was itself a coincidence of the faces it was measured on. A 23-face probe at three
   sizes settled the rule as **line box minus descent** — the leading stacks above the text, the descent
   (`usWinDescent`, or `−sTypoDescender` when the flag is set) below it — and the flag is honoured on the
   descent side exactly as it already was on the box side. `docs/word-features.md`, Line Spacing, has the
   measurements; `BaselineAscentContractTests` pins the rule and the Word pixel table.
3. **Step 7 — delete** the old pagination — *complete; the checklist's step 7 entry above records the six
   slices as they ran.* The paragraph below is how the raster half read when it landed first, with the PDF
   half still pending.

   **The raster half is DONE (2026-08-04): `SkiaPageRenderer`, `ImageSharpPageRenderer` and both
   `TextRenderer`s are deleted** (~8300 lines), along with the `MORPH_SKIA_ENGINE` /
   `MORPH_IMAGESHARP_ENGINE` kill switches — the converters route unconditionally through
   `RenderViaEngine` for DOCX and HTML alike. The slice was unblocked in order by: coverage going total
   (item 2), HTML→PNG joining the engine seam (byte-identical), the WordArt rasterizers moving onto their
   own `<Backend>WordArtDrawer` (gated by a full delete-and-regenerate of all 4490 snapshots reproducing
   byte-identically), and the footnote decision — a shared `NotesAppendix` builder fed the engine flow
   at each `RenderViaEngine`, restoring the appendix the engine had silently dropped since coverage went
   total (superseded 2026-09-05: the engine now pins footnotes to the page bottom and flows endnotes after
   the body itself — `Fragmenter.CommitFootnotes` / `PlaceEndnotes`, `docs/word-features.md` Footnotes — and
   the builder is deleted). The keep-list statics the painters shared with the deleted classes moved to
   `SkiaShapeDrawing` / `ImageSharpShapeDrawing`; render-behaviour spec tests were rewritten onto the
   engine seam (their behavioural assertions held, exposing and fixing one real gap in the process:
   behind-text FOOTER floating art was resolved for the header band only — `ResolveBandImages` now serves
   both bands). What remains at the root:
   - `PdfPageRenderer` + `PdfTextEngine` (and `PageRendererBase` under them) stay while the flip is held
     (item 1).
   - `EngineCoverage` is down to one consumer — the `MORPH_PDF_ENGINE` gate — and retires with it after
     the flip.

   Deleting `TableHeightCalculator` is a different kind of task: it is not dead code, the `Fragmenter` is its
   main caller, so it is a fold rather than a delete.
4. **Painter-fidelity backlog** — as it stood at the deletion; score-improving, never gating a document:
   per-glyph advances, image recolour/duotone, shape image fills, super/subscript raise, `w:position`,
   small-caps, run borders/effects, RTL, and foreground header/footer images (detailed under the two cutover
   sections; band tables landed). Several have closed since — check `src/todo.md` and
   `docs/word-features.md` before treating any entry here as open.
5. **Emission-backlog items not covered above** — line numbers, bar tabs, per-fragment paragraph borders
   across a break, and per-section NUMPAGES restart (the unlanded remainder of items 4, 5 and 8 of the
   "Emission backlog" below; form fields landed). None gates a document.

## The PDF cutover (step 5), in detail

**Landing history — written while the cutover was in progress, and left in that tense.** The seam it maps,
the wiring gap it names and the gated strategy it argues for are all spent: the flip landed and the code it
gated is deleted. Read it for why a slice was built the way it was, and for the measurement discipline the
gate ran under — not for what the tree looks like now.

### The PDF painter — what landed, in order

The step-5 `PdfPainter` feature log, in landing order (pulled out of the migration checklist so it scans). A
pure draw pass: it takes a `Fragmenter`-produced `LaidOutDocument` and emits a PDF with the tree's pages, page
sizes and line/run positions — no measurement, no pagination. It reuses `PdfRenderContext` for font and brush
resolution, so a `PlacedLine`'s runs draw with `XGraphics.DrawString` at the tree's baseline. **Proven
end-to-end**: a synthetic multi-paragraph flow measured by the canonical measurer, fragmented, painted, and
rasterised by PDFium renders the text correctly at the canonical positions — the tree drives real PDF output.

- **Per-run fidelity landed**: a mixed-format line paints each run in its own font and colour (bold, italic,
  red, italic-blue all confirmed in a render), and a mid-word format change never splits the word at a wrap.
- **Table cell sub-layout landed**: the fragmenter places each cell's paragraphs into the tree (column geometry,
  padding, vertical-merge heights, `w:jc` table alignment, mirroring `RenderTableRow`) and the painter draws
  each cell's shading, content and borders — a shaded bold header, a full border grid and wrapped multi-line
  cells all confirmed in a render.
- **List markers landed**: a list paragraph's first line carries its marker as a run in the hanging-indent
  gutter (bullet in the embedded "Morph Bullets" font or number in the paragraph font, `numbering.Text` and
  colour mirroring `PdfTextEngine`), positioned a hanging indent left of the text — bullets and numbers with
  correct hanging-indent continuation confirmed in a render.
- **Run decorations landed**: each run paints its highlight (behind the glyphs, over the line box), underline
  (below the baseline) and strikethrough (through the x-height), coloured and sized from `RunProperties` with
  the geometry from `PdfTextEngine` — underline, strike, yellow/green highlight, combinations, and a wrapped
  underlined run underlined on both lines all confirmed in a render.
- **Inline images landed**: the wrap treats an image as an unbreakable box (its width counts toward the line,
  its height grows the line), the fragmenter places it with its bottom on the baseline, and the painter decodes
  the bytes (an SVG's raster fallback) and draws them — an inline icon flowing mid-sentence and a figure growing
  its own line both confirmed in a render. Since 2026-10-12 an SVG picture also carries its drawing
  (`PlacedImage.Vector`, made by `SvgReader`), and every painter draws that instead of the fallback — see
  *SVG Images* in `docs/word-features.md`.
- **Alignment (centre/right/justify), page background, intra-paragraph line breaks and all-caps landed**: the
  fragmenter shifts each line by its alignment offset within the available width; justify distributes the
  leftover width evenly across a naturally wrapped line's inter-word gaps (the last line and break-ended lines
  stay natural); the painter fills the page's `w:background`; a soft line break (parsed as `"\n"`) forces a line
  break instead of a missing-glyph box; a `w:caps` run is upper-cased; a table cell's first paragraph keeps its
  space-before (which `TableHeightCalculator` already sizes the cell with, so the content must be positioned
  with it or float to the top); a cell's content shifts down for centre/bottom vertical alignment within the
  space its row leaves; a **header's behind-text floating images** are resolved to page positions and painted
  behind every page's body — the full-page decorative frames of letter templates live here (letters/02 0.62 →
  0.78, letters/03 0.73 → 0.79); and **behind-text cell-float shapes** land — a cell's `Floats` are resolved to
  cell-relative boxes and painted before its content, so a label template's coloured background panel (a preset
  rect) and freeform blobs (unit-square subpaths scaled into the box via the reused
  `PdfPageRenderer.BuildShapePath`) fill each cell behind the white recipient text (labels/14 blank → 0.86;
  solid fills only — gradient/image fills stay deferred). *Gradient fills have since landed for every placed
  shape, cell floats included. Image fills remain deferred for cell floats specifically — a **body**
  image-fill shape is routed to a `PlacedImage` and does draw. In-front (`behindDoc="0"`) cell-float shapes, which
  were dropped, landed 2026-10-01: `ResolveCellFloatShapes(behindText: false)` resolves them the same way and
  appends them after the cell's content, so they paint over its text (brochures/06's balloon line art, the
  corpus's only in-front cell shapes; a split cell carries them on its first fragment only).*
- **Empty-paragraph after-spacing and a last-line bottom-margin tolerance landed**: an empty paragraph carries
  its after-spacing into the collapse with the next paragraph like any other (measured against Word —
  two_columns' title/blank/body gap is line + after + line + after, not one dropped after), and a line is placed
  while its *baseline* clears the bottom margin, letting the last line's descent and trailing gap encroach as
  Word does (self-limiting: the next line's baseline then falls below the margin and breaks). Together they fix
  two_columns' column-break point (it broke after paragraph 11 instead of 10; 0.63 → 0.74) while holding the
  page-count match at 98.1% (154/157) — the tolerance exactly offsets the extra empty-paragraph height on the
  borderline documents.
- **Character spacing (w:spacing tracking) landed**: the measurer adds the per-character points to every token's
  advance so a letter-spaced run widens the wrap and alignment maths, and the painter spreads the glyphs to
  match (reusing `PdfTextEngine`'s per-glyph logic). A tracked all-caps subtitle (cover-letters/16's
  `ACCOUNTANT`) now renders at Word's width; the SSIM is unchanged because that page is white-on-dark, where
  host-vs-container text AA dominates the score — a case where the *visible* render is the honest check, not the
  number.
- **Paragraph shading (w:shd) landed**: a paragraph with a background colour emits a `PlacedShading` band per
  line spanning its column box (indent to right margin), painted behind the text — so a centred title's band
  still spans the full column, not only the glyphs' width. resumes/15's `Janna Gardner` header band renders
  (0.75 → 0.80); run-level highlight (on the run, text-width) is separate and already painted.
- **Paragraph borders (w:pBdr) landed**: a paragraph with any visible edge emits one `PlacedBorder` box around
  its column box, expanded by each edge's space, which the painter strokes edge by edge (the same geometry as a
  table cell) — a box, a block-quote left bar, a right rule and a heading's bottom rule all render
  (cover-letters/02's rule under `DEAR ROWAN MURPHY`). Paint-only, so no page-count effect. It does not move the
  aggregate SSIM: a border is a thin line, so where the paragraph sits even a few points off Word's position
  (cover-letters/02's header block is compressed by a display/script-font metric gap upstream) the stroke lands
  beside Word's rather than over it. Deferred: the between-border collapse of consecutive same-bordered
  paragraphs (currently each box tiles, which reads correctly), and reserving a large border space in the layout
  (a 16pt box overlaps its neighbours — the reservation conflicts with the collapse case, so the two land
  together).
- **Header and footer text landed**: header and footer paragraphs lay out per page as self-contained bands (the
  reusable `LayoutBand` — wrap, alignment and shading, no page breaks). The header band sits at the header
  distance in front of the background image; the footer band is anchored so its bottom is the footer distance
  above the page edge, with each `PAGE` field resolved to that page's number (`Page 1`, `Page 2`, …). Page 1
  honours the `w:titlePg` "different first page": with a title page it takes the first-page header/footer, which
  is often null — so Word (and now the engine) shows no footer on a title page (agendas-minutes/01's `PAGE 1`
  correctly disappears). A shared `SelectVariant` also gives an even-numbered page its even header/footer when
  the document opts into `w:evenAndOddHeaders`, else the default. `NUMPAGES` resolves too: the bands are
  assembled in a post-pass once the flow ends and the total page count is known, so a `Page N of M` footer reads
  correctly (`page_numbers`' `Page 1 of 2`). Paint-only, so the body and page count are untouched;
  `Inputs/word/header`'s centred `Document Header` renders at Word's position. The behind-text header background
  image follows the same variant as the text, so a title page's frame comes from its first-page header. A
  header/footer *table* lays out in the band too, reusing the nested-table layout — business/01's `CANEIRO
  GROUP` footer grid renders at the page bottom. *Foreground* header images (a title-page illustration that is
  not a behind-text watermark) and 3-way footer tab alignment are the remaining band pieces.
- **Tabs landed**: a tab run advances the pen to its resolved stop during line building, reusing the production
  `TabStopResolver` (left / centre / right / decimal, with a stop past the column clamped to the column edge and
  right/centre/decimal measuring the text up to the next tab). `Inputs/word/tab_stops`' right-aligned TOC numbers,
  left-aligned columns, default 0.5" stops and left/centre/right line all land at Word's positions, and
  `decimal_tabs/01` aligns on the decimal point (0.99). The advance is position-dependent, so it is resolved in
  `BuildLineItems` rather than baked into a fixed piece width.
- **Tab leaders landed**: a leadered stop leaves a filler run (empty text, a non-`None` `Leader`) across the
  gap, and the painter fills it — a baseline rule for underscore, or the leader glyph tiled at ~2× its advance
  for dots/hyphens (Word spaces the dots roughly a glyph apart, not a dense line; since 2026-11-03 they stand
  on Word's own grid of the page, `LeaderTiling`, `docs/word-features.md` Tab Stops). A TOC's dot leaders and a
  `Signature` underline both render. The dots are a thin horizontal feature, so the *visible* render is the
  honest check: SSIM barely moves because a row a point off Word's leaves the dots on a different pixel row, but
  the leaders read correctly.
- **Empty-paragraph mark font landed**: a blank paragraph has no runs, so its spacer line's height comes from
  the paragraph mark's own run properties (`w:rPr` on `w:pPr`) — Word sizes the blank line by the mark, not a
  bare default. Sizing it from a fresh `RunProperties` (default font, 11pt) shrank spacer lines, and in a
  multi-column flow that under-tall gap let a column hold an extra item: three_columns' title column packed 15
  items where Word fits 14. Using the mark font fixed the column break (0.84 → 0.89) and lifted the corpus mean
  (0.9464 → 0.9474) as every empty-spacer document tightened toward Word.
- **Empty-mark sizing hardened against a phantom run**: the mark-font rule above keyed on "a blank paragraph
  has no runs", but a spacer can carry a *zero-length* run — a deleted-text artefact whose font differs from
  the mark (resumes/11's contact-block and section spacers park an empty 11pt run over an 8pt mark). The
  measurer sized the line by that phantom run, over-tall by half a line, where Word (and `PdfTextEngine`'s
  `EmptyLineHeight`) size it by the mark. `MarkProperties` now lets the mark's own `w:rPr` win over any
  leading run, falling back to the run only when the mark carries none. The diagnosis came from the visual
  PDF check, not the SSIM number: rasterising the engine PDF and the production PDF at 150 DPI and diffing
  their per-paragraph Y showed the engine's looseness was **not** PDFium AA but four discrete +2.6…+5.6pt
  steps, each at an empty spacer whose phantom run out-sized the mark. With the mark winning, the engine's
  paragraph positions match the production PDF to 0.1pt down the whole page; engine-PDF-vs-Word rose +0.072
  on resumes/11 (from a loss to a slight win over production PDF) and +0.090 on resumes/18, whose section
  rules sit in the same spacers. The fix is in the shared measurer, so the default raster path tightens by
  the same amount — the raster-vs-Word looseness was real, only hidden by raster-vs-production-raster parity
  (both diverged from Word the same way; the PDF comparison exposed it). Regenerating baselines moved six
  documents across both raster backends (brochures/03, business-plans/05, letters/05, resumes/11, /14, /18)
  — the ones authored with a differently-sized phantom run over the mark. Two showed a *lower* SSIM
  (resumes/14 −0.011, brochures/03 −0.025), but that is the sub-pixel-row artifact, not a layout regression:
  measured against Word by position, resumes/14's four section rules moved from 44px off to 15px off (3×
  closer), and brochures/03's headings and footer band stayed pixel-identical to Word — so on these
  spacer-height moves the honest check is the landmark position, not the SSIM number.
- **Widow/orphan control landed**: the line loop became a fit-count loop — it takes as many of a paragraph's
  remaining lines as clear the region, and when a break falls it never strands a single line (Word's default
  `WidowControl`): one line alone at the bottom (orphan) moves the pair to the next region, one line alone at
  the top (widow) carries a second line with it. three_columns' two-line `Item 30` now stays whole in the third
  column instead of splitting across two (0.89 → 0.90), and two_columns' break tightened (0.74 → 0.78); the
  page-count match held at 98.1%, since Word paginates with the same rule. **Keep-lines (w:keepLines)** rides on
  the same fit-count loop: a paragraph so marked moves to the next region intact rather than splitting when it
  will not all fit.
- **Nested tables landed**: a table inside a cell lays out inline at the cell cursor with no page breaks
  (`BuildRow` was generalised to take an explicit row Y, so the same row builder serves body and nested tables).
  `Inputs/word/complex_tables`' quarterly grid — a two-column Apr/May sub-table inside its Q2 cell — renders at
  Word's position, colours and values. A cell holding a nested table stays top-aligned, since the
  vertical-alignment shift only moves text lines; nested-table pages are excluded from the harness, so this is a
  render-verified capability rather than a metric move.
- **Body floating images and shapes landed**: a top-level floating image or image-filled shape resolves to a
  page position — page-anchored offsets from the sheet edge, margin-anchored from the content box,
  paragraph-anchored from the flow cursor — and paints behind or in front of the body by its `BehindText` flag,
  in the post-pass that assembles the header/footer bands (so the page count is known). SVG artwork painted its
  raster fallback when this landed, and since 2026-10-12 paints its `PlacedImage.Vector` wherever the SVG
  reader takes the document; an image-fill shape becomes a plain
  image, since the shape painter draws only solid and outline fills. agendas-minutes/01's people-at-a-table
  illustration lands at Word's position and size, and a single full-bleed background photo fills its page. The
  float is anchored to the page the flow has reached, so a document with one full-page background per page
  across a page break stacks both on the first page (brochures/01) — tying a body float to its anchor
  paragraph's resolved page is a later slice (*since landed — the multi-page float-anchor fidelity slice
  under the raster cutover*), as is float wrap (text flowing around a square/tight float, still open).
  Body-float pages are excluded from the harness, so this is render-verified.
- **Contextual spacing (w:contextualSpacing) landed**: two same-style contextual paragraphs collapse the gap
  between them (the first's space-after and the second's space-before), matching Word's tight memo To/From/CC
  blocks and list runs — mirroring `PageRendererBase`'s rule (both contextual, equal `StyleId`; a table breaks
  the run). The Fragmenter previously added the full inter-paragraph spacing, so a memo's three heading lines
  sat ~48pt too low and pushed the body table onto a second page. Applying the collapse tightened business/05
  and resumes/07 to Word's single page, lifting the page-count match from 98.1% to **99.4% (156/157)** with no
  document regressing — the most direct progress yet toward the engine's reason for existing, one pagination
  answer instead of three.
- **Inline images entered the validated set**: the measurer already sized a line to its tallest inline image and
  the painter already drew `PlacedLine.Images`, so admitting inline-image documents to the page-count and
  fidelity harnesses (they had been excluded out of caution) added 26 documents at **99.5% page-count match
  (182/183)** with no new miss — business-plans/03's Contoso logo and left-margin arrow land at Word's
  positions. The residual SSIM on those Aptos-heavy pages is the display-font width gap (a title wrapping to two
  lines in Word, one in the engine), not the image.
- **Non-wrapping body floats joined the page-count set, with trailing-blank-page absorption**: a non-wrapping
  float (every floating shape, and a floating image with no square/tight wrap) takes no flow space, so admitting
  it leaves pagination untouched — the page-count harness widened by 55 documents to **238/239 = 99.6%**. Two of
  the newcomers first missed by a page because a document-final empty paragraph, pushed off a full page, landed
  alone on a new one; `FinishPage` now drops a page carrying only blank spacer lines (a table row, an image, a
  shape, or a line with real text keeps it), matching Word, which does not render a page for a trailing empty
  paragraph. The floats are admitted to the page-count harness only — their rendering is verified separately,
  and the multi-page background limitation would otherwise depress an image-AA-heavy fidelity page for a known
  reason.
- **Flow-neutral section breaks joined the page-count set**: the Fragmenter already treats a NextPage section
  break as a page break and a Continuous one as a no-op, so a document whose sections keep the same geometry (no
  new column count, page size, or margins) paginates like Word — a corpus census found section breaks in 44
  documents, most single-column NextPage template dividers. Admitting the same-geometry ones added 22 documents
  to the harness at **260/261 = 99.6%** with no new miss, across newsletters, menus, cards, weddings and
  multi-page business plans.
- **Per-section geometry landed (NextPage and even/odd)**: the section geometry — page size, margins and column
  count — is no longer fixed for the whole document. A NextPage or even/odd section break finishes the current
  page and adopts the new section's `PageSettings`, so each page carries its own geometry: the derived content
  box and column metrics recompute, and every emitted page records the settings it was laid out at (its
  background, header and footer bands resolve against those). An even/odd break inserts a blank filler page when
  the next page's parity is wrong, as Word does. business-plans/12 now paginates with pages flipping between
  portrait and landscape and per-section margins; admitting the geometry-changing and even/odd documents added
  15 to the harness at **274/276 = 99.3%**.
- **The Continuous mid-page column switch landed too** — the newsletter masthead → multi-column body, where the
  column count changes without a page break. It flows the new columns from the break point: a `columnTop` cursor
  records where the columns begin (the break Y, below a full-width masthead, rather than the page top), so
  `AdvanceColumnOrPage` tops each later column out there and an overflow to the next page resets it to the page
  top. A corpus census found zero documents exercise it (the three multi-column documents are multi-column from
  their first section), so it is validated on a synthetic fixture instead: two unit tests assert both columns
  begin at the break and the overflow page resets to its top, and a rendered three-column newsletter confirms
  the shape.
- **Column balancing landed**: a multi-column section that ends the document is newspaper-flowed — column 0
  fills to the bottom, then column 1 — while a section a *section break* terminates has its last page's columns
  balanced to equal heights. (Corrected 2026-09-30: only a CONTINUOUS break balances — `_probe_balance` left
  next-page, even-page and odd-page endings newspaper-flowed; see Multi-column Layout in `word-features.md`.) Which of the two Word applies was settled by rendering documents through Word
  itself: three_columns (a final section) lays its thirty items out 14 / 15 / 1 across the columns, the last
  column holding a single item, and the engine reproduces that split exactly (two_columns likewise). For the
  balanced case the corpus has no example, so a synthetic fixture — a three-column section closed by a
  continuous break — was authored and rendered through Word: Word balances its six items two / two / two, and
  the engine now reproduces that, the single-column footer flowing full-width below. `BalanceCurrentColumns`
  redistributes the last page's column lines in reading order, filling each column to the average height (total
  / columns), triggered at the section break (a section that ends the document never reaches it, so it stays
  newspaper-flowed). Uneven-height balancing is approximate — the greedy fill targets the average rather than
  searching for the minimal tallest column — and a region carrying a table, shading or a border box is left
  newspaper-flowed (those move as coupled groups); both are later refinements with no corpus demand.
- **Measured end-to-end** (`PdfPainterFidelityTests`): parse → fragment → paint → rasterise a real corpus DOCX
  and SSIM the pages against Word's own render (`expected_*.png`). Across 180 block/table/column documents the
  painter scores **mean 0.941, median 0.975 SSIM** — plain text and tables are near pixel-identical
  (0.997–1.000). Two lessons from rendering the low scorers next to Word (which the harness makes cheap): the
  fixes come from *seeing* the gap, not guessing it — the two worst were dark-themed cover letters rendering as
  blank pages for want of the page background (0.246/0.322 → 0.712/0.789), which no amount of alignment work
  would have touched; and the score is a **lower bound** — it runs on the host, so a text-dense page carries
  sub-pixel glyph/line-metric drift and host-vs-container rasterisation AA that depress its SSIM (e.g.
  long_paragraph 0.78) even where the wrap and alignment match Word exactly.

### Still to land before the PDF flip

Still to land before it can replace the production `PdfRenderer` — much of this list has since landed via the
shared raster cutover (nested tables, unwarped WordArt, floating tables and label grids all emit now; see
"Update — post-raster-flip" at the end of "Phases" below), leaving the font/image tail, float wrap and warp
WordArt as the real blockers:

- Shapes/WordArt and float wrap (behind-text *cell* floats, and now body floating images, image-fill and
  gradient-fill shapes, render — a gradient shape reuses the production linear-gradient brush and paints as Word
  does, the vertical bars of labels/04 and the banners of cover-letters/06 among them; text flowing around a
  square/tight float does not, while tying a multi-page background to its anchor paragraph's page *has* since
  landed via the shared Fragmenter's float-anchor fix), image
  recolour/duotone effects (letters/02's frame is drawn but blue where Word recolours it brown — needs a pixel
  path Morph.Pdf lacks)
- *Landed:* A floating or inline image now applies its DrawingML rotation, flip, source-rectangle crop, and
  ellipse/freeform clip about the box centre (reusing the production geometry — letters/13's rotated letterhead
  banners and brochures/03's round photos match Word, and the dedicated image_rotation/01 and image_cropping/01
  rise to 0.989 and 0.991 SSIM)
- A rotated *inline* image still tops out a touch higher than Word, which reserves the rotated bounding box's
  height in the line
- Foreground (front-text) header/footer *images* — any variant (default, first-page and even-page
  header/footer *text*, behind-text header images per variant, and band *tables* — business/01's footer
  grid — all render; foreground images and 3-way tab alignment do not)
- *Landed:* A partial `w:tcMar` cell-margin override now inherits its absent sides from the table's `w:tblCellMar` per
  side instead of collapsing them to zero (`TableStyleParser.ParseCellMargin`), which is what actually spaces
  business-plans/04's vAlign=bottom section headings from their bodies — Word's XPS puts that heading row at
  31.8pt where the dropped 14.4pt top margin had left 16pt, and the shared parser fix lifted 11 corpus scenarios
  toward Word across all three backends
- Per-glyph advances (exact intra-run boundaries — the painter currently anchors each run at its canonical start
  and lets the font library fill the run).

Then repoint `Morph.Pdf` at `LaidOutDocument`, delete
`PdfTextEngine`'s pagination, and run the harness in the container (matching Word's rasteriser) to separate real
gaps from AA, then validate the full container suite (PDF page-count scoreboard unchanged or better, AE/SSIM
neutral).

**Apply the section-break-type parser fallback at this cutover, not before.** `DocumentParser` reads a
break's `w:type` from the ending section's sectPr; Word also honours it on the following section's, and one
corpus document (image_wrap_square) authors a continuous column switch that way, so the parser mis-types it
NextPage. Reading the ending section first and falling back to the following section fixes the type, and the
layout engine then renders it as Word does (columns mid-page, two pages). But the shared parser also feeds
today's production path, which cannot flow continuous mid-page columns and would overlap that document's columns
onto the text above — so the change regresses production until the painters own pagination, and is deliberately
held for this step.

### The seam

Every PDF entry point — `PdfDocumentConverter.ConvertToPdf`, `PdfHtmlConverter.ConvertToPdf`, and the
`WordDocument`/`HtmlDocument` `ExportToPdf` extensions — funnels into one method:
`PdfRenderer.Render(ParsedDocument, PdfExportOptions?)` (`src/Morph.Pdf/PdfRenderer.cs:8`). It opens with the
engine gate (lines 12–18: `MORPH_PDF_ENGINE` + `EngineCoverage.Covers` → `RenderViaEngine`, the opt-in
replacement already in place); the production path below is two halves. Lines 20–38 paginate and draw
(`CountPagesIfRequired`, then `new PdfRenderContext(...)`, `new PdfPageRenderer(...)`,
`renderer.RenderDocument(document)`). Lines 40–50 post-process the bytes for reproducibility
(`MakeDeterministic`, optional `TrimPages`, `Save`, `Normalize`). **Only the paginate-and-draw half is
replaced.**

The replacement already exists and is exercised by `PdfPainterFidelityTests`:

    var pdf = PdfPainter.Paint(
        Fragmenter.Layout(
            document.Elements, document.PageSettings,
            document.Header, document.Footer,
            document.FirstPageHeader, document.FirstPageFooter,
            document.EvenPageHeader, document.EvenPageFooter),
        options.FontDirectory);

`PdfPainter.Paint` builds its own `PdfDocument`, so `MakeDeterministic` / `TrimPages` / `Save` / `Normalize`
run over it unchanged — the byte-reproducibility that makes the snapshots stable is untouched. The throwaway
NUMPAGES pre-count (`CountPagesIfRequired`) becomes unnecessary on the engine path: `LaidOutDocument.Pages.Count`
IS the total, so the page-number post-pass already has it. Swapping the seam retires **both** `PdfTextEngine`
(paragraph-internal line breaks) **and** the `PdfPageRenderer` driver (`RenderDocument`/`RenderElement` +
the page lifecycle). `PageRendererBase` stays — since the step-6 flip the Skia/ImageSharp backends use it
only for uncovered documents and the kill switch, until step 7 deletes it.

### The one wiring gap

`Fragmenter` needs a `CanonicalParagraphMeasurer` whose `resolveFont(family, bold, italic) -> FontMetrics?`
delegate honours the conversion's `PdfExportOptions` (`FontDirectory`, `FontFallback`, `FontWidthScale`).
The tests build it from `LayoutTestFonts.Resolve` (a `FontFileCache` over `src/Fonts` + `FontMetricsReader`);
production has `PdfFontResolver` as the analogue, whose per-conversion `FontFallback` delegate is wired
outside the process-global resolver (`PdfRenderContext.ResolveFamily`, with `PdfFontResolver.CanResolve`
letting it fire at the shared resolver's point in the chain). The measurer's metrics drive the wrap and the
painter's font resolution drives the draw, so both MUST resolve a given run to the same face or the paint
drifts off the measured line. Closing this gap — one delegate, threaded from options into both the measurer
and `PdfPainter`'s `PdfRenderContext` — is the whole of what makes the seam physically work. *Closed by
Phase A below: `LayoutFonts` threads the conversion's `FontDirectory`/`FontFallback` (and later
`FontWidthScale`) into the measurer, and `RenderViaEngine` reuses `PdfRenderContext` for the paint.*

### Strategy: a capability-gated hybrid, not a single flip

A corpus census (325 docs; regexes approximate) puts a drawing on ~49%, a text-box/shape on ~38%, a floating
anchor on ~36%, and WordArt warp on ~28%. `PdfPainter` is already structurally complete over the `PlacedItem`
set (all six kinds paint), so those docs are not blocked by the painter — they are blocked by the `Fragmenter`
not yet EMITTING the art, or by a handful of painter-side fidelity items. When this was written the engine
covered 180 of 325 docs at 0.942 mean SSIM (production 0.880 over all 325); the raster cutover has since
widened the *shared* predicate far past that — see the post-flip update after the phases.

Because the unhandled 145 are concentrated in the hardest features and each tends to fail on a single emission
gap, feature-completing everything before any flip would ship no benefit for a long time. The lower-risk path
is a **capability predicate** — a generalisation of `PdfPainterFidelityTests.IsBlockTableOrColumnFlow` — that
decides, per document, whether the engine covers it. `PdfRenderer.Render` routes covered documents through the
engine and falls back to `PdfTextEngine` for the rest. Each emission slice that lands tightens the predicate,
moving documents from the fallback onto the engine. `PdfTextEngine` is deleted only once the predicate admits
everything the corpus contains (the fallback goes cold).

### Phases

- **A — Wiring spike. LANDED.** `LayoutFonts` builds a `FontResolver<FontMetrics>` from the conversion's
  `FontDirectory`/`FontFallback` (bundled seed + directory + fallback + DefaultFont; an OS metrics fallback
  is a later slice) and wraps it as the `CanonicalParagraphMeasurer`'s `resolveFont`. `PdfRenderer.RenderViaEngine`
  runs `Fragmenter.Layout` → `PdfPainter.Paint` and reuses the shared `MakeDeterministic`/`TrimPages`/`Normalize`
  post-processing; the `MORPH_PDF_ENGINE` env var routes `Render` to it, and the method is internal so a test
  drives it without the process-global toggle. Verified: the engine path through the public `ConvertToPdf`
  reproduces `PdfPainterFidelityTests`' SSIM verbatim (multiple_pages 0.776, even_odd_headers/01 0.998,
  dot_points 0.998), so `LayoutFonts` resolves the same faces as the tests' `LayoutTestFonts`; the default
  path stays byte-identical. **`FontWidthScale` now wired:** `CanonicalParagraphMeasurer` takes the scale and
  multiplies the glyph advance (in `CanonicalTextMeasurer.LinearPixels`, before pen-position quantization),
  matching production's `advance × FontWidthScale`; the three `RenderViaEngine` sites pass `options.FontWidthScale`.
  It is a no-op at the 1.0 default the whole corpus and the tests run at (so no baseline moved), closing a latent
  divergence for any conversion that sets the knob — the engine, now the default raster path, ignored it while
  production honoured it. It is NOT the lever for the −0.0054 PDF Aptos-wrapping gap (that sits at scale 1.0).
  Test: `CanonicalFontWidthScaleTests`.
  - **Per-font width factor investigated and ruled out (empirically).** The `CanonicalTextMeasurer` comment
    names a per-font upward factor (Aptos 1.0125×, Times New Roman 1.0213×, `src/page_counts.md` experiment 6).
    Implementing the measured spaces-only model (Word stretches inter-word spaces by the factor, glyphs nominal)
    was a **wash** — zero SSIM change across 19 Aptos-heavy docs — because the ≈1% on the few spaces per line is
    too small to tip a wrap, exactly the "PdfSharp implementation was a wash" `page_counts.md` records. Applying
    it whole-advance (glyphs + spaces) instead **regressed** — long_paragraph −0.0158, cover-letters/16 −0.0064,
    −0.0012 aggregate — because the engine's Aptos wraps are already at Word-parity (the raster flip's −0.0001),
    so any widening over-wraps *away* from Word. And the wraps are one shared `LaidOutDocument` for raster and
    PDF, so **the −0.0054 PDF gap is not the wraps** (raster proves them correct) — it is the PDF rendering path
    (PdfSharp glyphs + PDFium's harsher AA vs Skia), which no measurer change reaches. The per-font factor stays
    unmodelled by choice, not omission. *The conclusion stands — a flat factor is not the lever — but this
    bullet's causal reading is superseded: the phantom-run measurer fix later recovered the worst per-document
    PDF losses (+0.072/+0.090, so a measurer change did reach the gap), "raster parity" only proved
    engine ≈ production-raster (both shared the same divergence from Word), and the Ppem-grain probe showed the
    wrap-width losers ARE the measurer over-widthing 10/10.5pt text. See "Remaining work" item 1.*
- **B — Capability predicate + fallback. LANDED (predicate); flip DEFERRED.** `EngineCoverage.Covers`
  (`src/Morph/Layout`) routes only covered documents to the engine, the rest to `PdfTextEngine`; still behind
  `MORPH_PDF_ENGINE`, default path unchanged. A host measurement (engine vs production, both via `ConvertToPdf`,
  SSIM vs Word over the 180 page-count-matched covered docs) found the engine at **0.9420 vs production 0.9472
  — −0.0052**, production winning 45 to 15. The split is sharp: the engine WINS on tables (header_row_repeat
  +0.076, table_multipage +0.031, table_indent +0.028) and LOSES on paragraph decorations and header/footer
  (header_footer −0.074, cover-letters/02 `w:pBdr` −0.073, resumes/15 `w:shd` −0.060). So flipping the default
  now would regress fidelity — the flip is gated on covered-doc parity, not on emission alone.
- **C — Two tracks, run together.** (1) Covered-doc FIDELITY: close the decoration gaps the measurement named
  (header/footer band + per-variant, `w:pBdr` position/collapse, `w:shd`, per-glyph advances) so the engine's
  covered mean crosses production's. (2) Coverage EMISSION: land `Fragmenter` art so the predicate admits more
  (ordered below). Each slice regenerates the affected `pdf_result*` baselines and is reviewed against Word.
- **D — Flip and delete.** Once the engine's covered mean holds or beats production and the predicate admits
  ~everything, make the engine the default, regenerate all `pdf_result*` baselines, confirm `compare-all-pdf.md`
  holds or beats 0.880 mean and the PDF page-count scoreboard holds or improves, then delete `PdfTextEngine` +
  the `PdfPageRenderer` driver.

**Update — post-raster-flip.** Phases A–D were written before step 6. Because the `Fragmenter` and
`EngineCoverage.Covers` are SHARED with the raster path, every raster emission slice (non-wrapping floats,
section breaks, inline shape groups, nested-table cells, content controls, floating text boxes, floating
tables, unwarped WordArt) widened the PDF gate too, and `PdfPainter` paints each — so the shared predicate now
admits **321 / 325** documents, not 180. Phase C's coverage-EMISSION track is therefore essentially done: the
four hold-outs are the two warp-WordArt test documents, image_wrap_square (float wrap) and agendas-minutes/14
(a positioned frame). A post-flip re-measurement (engine vs `PdfTextEngine`, both via `ConvertToPdf`, SSIM vs
Word over 318 page-count-matched covered docs) put the engine at **−0.0054**, production winning 136 to 54 — a
far wider set than Phase B's 180, same verdict. And Phase C's covered-FIDELITY track has largely landed: the
header/footer band, `w:pBdr` and `w:shd` that Phase B named as the sharpest losses now render in `PdfPainter`
(the step-5 painter log above). What remains is the intractable font/image tail — Aptos display-font wrap width
amplified by PDFium's harsher AA, compound-image and full-page-gradient rasterization — the same tail the raster
characterization identified. **The flip is held on that tail, not on coverage**, its accepted cost the
PNG-vs-PDF page-count divergence the raster-only flip introduced, carried until the font tail is tractable.
*Half-corrected since: the worst per-document losses in that −0.0054 were the phantom-run spacer bug (fixed —
the empty-mark hardening in the painter log), and the wrap-width residual is the Ppem-grain measurer ceiling,
not PDFium AA; the compound-image and gradient rasterization tail is the genuinely AA part. See "Remaining
work" item 1.*

### Emission backlog (Fragmenter — unblocks whole documents, ordered by corpus reach)

Most of this has landed via the shared raster cutover (below); the list is kept for the sequence and the
few genuinely-remaining items — **float wrap exclusions** (square/tight, `image_wrap_square`) and **warp
WordArt** (the 16 presets, only the two envelope test documents need them) are the last emission gaps, plus
`agendas-minutes/14`'s positioned frame.

1. WordArt / inline shape groups (~28% carry a warp; the test filter keys off `run.InlineShapeGroup`).
2. Floating shapes/images with text-wrap exclusions (square/tight) and multi-page float anchor-page
   resolution (a body float bound to the page the flow had reached, not its anchor's page — *the
   anchor-page half has since landed in the float-anchor fidelity slice; the wrap exclusions remain*).
3. Floating tables.
4. Form fields and content controls.
5. Footnote/endnote appendix at document end (*landed 2026-08-04: a shared `NotesAppendix` builder
   appended the notes to the element flow at each `RenderViaEngine`; the three production
   `RenderNotesAppendix` copies collapsed onto it. Replaced 2026-09-05 by real page-bottom footnote
   areas and document-end endnotes inside the `Fragmenter` — `docs/word-features.md`, Footnotes*).
6. Foreground (front-text) header/footer images — any variant — and 3-way footer tab alignment (*band
   tables have since landed — business/01's footer grid. Reclassified: foreground header/footer images gate
   no document's coverage, so they belong to painter fidelity, "Remaining work" item 4; 3-way footer tab
   alignment stays emission work.*).
7. Label grids.
8. Line numbers, bar tabs, per-fragment paragraph borders across a break, per-section NUMPAGES restart.

### Painter-fidelity backlog (does not block a document from rendering)

Per-glyph advances (exact intra-run boundaries); image recolour/duotone (needs a pixel path `Morph.Pdf`
lacks); super/subscript vertical offset (the font shrinks but is not raised — a self-contained fix);
`w:position` baseline shift; small-caps; run borders and text effects; RTL. These depress SSIM where present
but do not gate the predicate — a covered document still renders without them.

### Validation gates (every slice)

`PdfPainterFidelityTests` (SSIM vs Word, the standing gate); regenerate the touched `pdf_result*.verified.*`
and diff `compare-all-pdf.md` for direction against Word; the PDF page-count scoreboard; the full container
suite green. The HTML→PDF path rides the same seam (`PdfHtmlConverter` builds a `ParsedDocument` and calls the
same `PdfRenderer.Render`), so it is covered by the same predicate and gates.

### Risks

Measure/paint font divergence (the wiring gap above) is the primary one — a mismatch paints text off its
measured line. Determinism must survive the swap (verified by the unchanged `pdf_result.verified.pdf`
snapshots). The engine's OpenType metrics differ subtly from PdfSharp's, so covered docs re-wrap and
re-paginate on cutover — that is the intended new truth, but every covered baseline regenerates and must be
reviewed against Word, not against the old production bytes.

## The raster cutover (step 6), in detail

**Landing history, in the tense it was written.** The gates, kill switches and coverage predicate it
describes are gone; the emission slices below are the record of how the engine grew to cover the corpus,
one document class at a time, and each carries the measurement that justified it.

The raster analogue of step 5, and structurally easier: the raster painters share the render context's own
drawing primitives (font creation, text layout, colour parsing, image processing), so an engine-drawn page and
a production-drawn page of the same covered document differ only where pagination differs — not in how a glyph
or a fill is rasterized. That is why the raster gap is far smaller than PDF's −0.005.

### The seams

Two entry points, one per backend, both funnelling through the same `RenderPages` override:
`SkiaDocumentConverter.RenderPages(ParsedDocument, ImageExportOptions, Action<Action<Stream>>) : int` and the
identically-shaped `ImageSharpDocumentConverter.RenderPages`. Each emits one PNG per page through a
`pageCallback` and returns the page count. As with PDF, only the paginate-and-draw half is replaced:
`RenderViaEngine` runs `Fragmenter.Layout` → `<Backend>Painter.Paint`, unconditionally — the gate history ran
opt-in (`!= null`) → default-with-kill-switch (`!= "off"`) → gone, when the raster deletion removed the
production fallback the switch selected. `RenderViaEngine` is internal so `EngineSkiaPathTests` /
`EngineImageSharpPathTests` (and the rewritten render-behaviour spec tests) drive it directly.

### The unit gotcha

The `LaidOutDocument` tree is in POINTS. PdfSharp is point-native and `PdfPainter` draws directly, but Skia and
ImageSharp draw in PIXELS, so every coordinate scales by `context.PointsToPixels` (`points * dpi/72`). Text
anchoring differs between them: Skia's `DrawText` is baseline-anchored (draw at `line.Baseline`), while
ImageSharp's `RichTextOptions.Origin` is top-anchored, so a run's origin drops by the font ascent
(`Origin.Y = P(baseline) − ascent*Scale`). Both draw whole strings through the context's text path — the same
`canvas.DrawText` production uses — so covered-document text matches production advance-for-advance; only the
per-glyph `w:spacing` tracked path re-derives advances (`DrawTracked`, matching production's own tracked path).

### What landed

- **`SkiaPainter`** — full `PlacedItem` switch (line/tableRow/image/shape/shading/border), per-glyph tracked
  text, tab leaders, inline images (transforms deferred), and `PaintShape` (solid fill + outline over
  `SkiaPageRenderer.BuildPolygonPath` freeform subpaths or a preset rect/ellipse; the gradient fill deferred
  here landed later, in the non-wrapping-float slice below).
- **`ImageSharpPainter`** — the same coverage over ImageSharp's deferred `DrawingCanvas`; images route through
  `GetProcessedImage` (crop/rotation/flip baked for free), and `PaintShape` reuses the production
  `ImageSharpPageRenderer.BuildPath` / `BuildPresetPath` / `BuildRotation` / `NonzeroFill` geometry.

### Validation

`labels/14` — a label sheet whose behind-text floating shapes tile a table grid — is the shape probe.
Before `PaintShape`, the engine dropped every shape (**−0.28** vs production, both backends). After, the
engine-vs-production diff shows **no shape ink at all** — the shapes match production exactly — and SSIM is
0.956, the residual being a per-cell line-pitch drift in the multi-line recipient-address cells (the sender
cells' 3 lines barely doubles, the recipient cells' 5 lines accumulates it; the shared measurer's default-
paragraph pitch differs from production's by a fraction of a pixel per line, small enough that page-count
parity holds at 99.3%). `EngineSkiaPathTests` / `EngineImageSharpPathTests` gain `labels/14` as the
shape-path guard.

### Characterization: the raster engine is at production parity

Both raster seams were measured the way PDF Phase B was — render every covered document twice (production
`<Backend>PageRenderer` vs the engine), SSIM each page against Word's `expected_*.png`, page-count-matched:

| Backend | covered docs | engine mean | production mean | delta | engine wins / loses / ties |
|---------|-------------:|------------:|---------------:|------:|---------------------------:|
| Skia | 182 | — | — | **−0.0023** | — |
| ImageSharp | 182 | 0.9395 | 0.9403 | **−0.0008** | 35 / 30 / 117 |

This is the decisive contrast with PDF (**−0.0052** at Phase B, held because it clearly regressed): the raster
engine is at parity. Both raster paths share their render context's drawing primitives (font creation, text layout,
colour, image processing), so an engine-drawn covered page and a production-drawn one differ only where
pagination differs — and pagination already agrees (181/182 covered docs match production's page count, the
lone exception the standing resumes/13 knife-edge). The wins and losses roughly cancel and 117 of 182 are
ties. The split is the familiar one: the engine WINS on tables (header_row_repeat +0.093, table_multipage
+0.035, table_indent +0.027) and LOSES on the intractable tail — per-glyph advances / line-pitch (labels/14,
labels/16), unavailable commercial fonts (business-plans/03 Aptos), compound-image and full-page-gradient
rasterization AA (cover-letters/12 −0.058, cards/05), and `w:shd`/`w:pBdr` decoration sub-pixel offsets
(resumes/15). Spot-checking the three biggest losers confirmed each renders correctly against Word — the gap
is AA/pitch noise amplified by dense text or a full-bleed background, not a missing feature. The same
intractable AA/font set the PDF measurement identified.

The consequence for the flip: unlike PDF, flipping the raster default is **not** a fidelity regression on
covered documents — it is a pagination-unification move at parity. The remaining lever is coverage EMISSION
(WordArt/inline shape groups, float wrap, floating tables, nested-cell content) to route MORE of the corpus
through the one engine, since the covered set already paginates identically across all three backends.

### Emission slice: non-wrapping top-level floats (coverage 183 → 236)

The first emission slice widens `EngineCoverage.Covers` to admit top-level `FloatingShapeElement` (behind or
in front of text — shapes carry no wrap) and `FloatingImageElement` with `WrapType.None`. Nothing new is
emitted: the `Fragmenter` already lays body floats out by anchor into each page's float items and every
painter already draws `PlacedShape`/`PlacedImage`, so the predicate was the only gate. Two small pieces
closed the seam first: the raster `PaintShape` gained the **linear-gradient fill** it had deferred (built the
same way as each production `PageRenderer`, so gradient-filled float shapes render), and image-fill shapes
need nothing because the `Fragmenter` routes those to `PlacedImage`. Wrapping images (Square/Tight/Through/
TopAndBottom) stay excluded — they need flow exclusions the engine does not emit.

Coverage jumped **183 → 236 documents** (89 still excluded, now dominated by section breaks and non-paragraph
cell content). Measured the newly-covered set the same way: the **53 float documents come in at −0.0026 vs
production** (23 wins / 21 losses / 9 ties), at parity — lower in absolute SSIM (0.842 vs 0.845) only because
art-heavy pages are harder, not because the engine diverges. The whole covered set is **−0.0012 over 235
docs**. The losers are the multi-**page** float documents: newsletters/12 (−0.23), brochures/05 (−0.07),
business-plans/06, brochures/02. Their failure is one known bug — a body float is tagged with the page the
flow has *reached* when the anchor element is encountered, not the page its anchor paragraph finally lands on,
so page-2 floats stack onto page 1 (newsletters/12's page-2 photo overlays page-1's header). Single-page float
documents render correctly. **Multi-page float anchor-page resolution is now the gate for those documents and
the next float slice** — it must be fixed before any raster flip that includes them. (pct_pos_offset, a
single-page doc, loses 0.043 for a different, smaller reason: percent-position float placement differs
slightly from production.) **Both were fixed in the fidelity slice below** — multi-page anchoring lifts
brochures/01 −0.375 → −0.021 and newsletters/12 to +0.018, and percent-position placement reaches exact parity.

### Emission slice: section breaks (coverage 236 → 273)

The second emission slice admits `SectionBreakElement`. Again nothing new is emitted at the `Fragmenter`: it
already paginates every break kind — NextPage/Even/Odd advance and re-lay at the new geometry (inserting an
even/odd parity filler page), Continuous switches columns at the break point — and records the `PageSettings`
each page was laid at. The one missing piece was on the paint side: `SkiaPainter`/`ImageSharpPainter` sized
every page bitmap from the context's initial page size, so a mid-document portrait→landscape switch would have
been clipped. A `RenderContextBase.PagePixels(PageSettings)` helper (the same double-precision points→pixels
the context uses, so no off-by-one) now sizes each page from its own recorded settings. On the uniform-geometry
covered set this changes nothing; it lights up the moment a section switches page size.

Coverage jumped **236 → 273 documents** (84% of the corpus; 52 still excluded — WordArt, wrapping floats,
non-paragraph cell content, floating tables/text-boxes). Validation: the newly-covered section documents match
production's page count everywhere except the standing business-plans/15 knife-edge (18 vs 19), and per-page
geometry renders exactly — business-plans/13's engine pages 13–16 and 19–20 come out landscape (1650×1275) and
the rest portrait, matching production page-for-page, with the landscape START-UP COSTS table, header, footer
and page number all in place. Measured the same way, the section set is at parity with production (**−0.0017**
over 36 documents, 13 wins / 16 losses / 7 ties; the whole 271-doc covered set is **−0.0012**). The worst
section losers (resumes/10 −0.069, wedding/04 −0.039) are the same intractable tail, not a section defect.
The remaining excluded buckets (WordArt/inline shape groups, wrapping floats, floating tables/text-boxes,
non-paragraph cell content) are the next emission slices; the multi-page float anchor-page bug still gates the
multi-page float documents among the now-covered set.

### Emission slice: inline shape groups (coverage 273 → 300)

The third and largest emission slice admits **inline shape groups** — grouped drawings embedded in a run
(arrow glyphs, icon bubbles on coloured circles, circle-cropped photos), distinct from the WordArt text-warp
element (a separate block/floating element still excluded). Unlike floats and section breaks, this one *does*
emit new geometry: the group had no representation in the laid-out tree. It measures exactly like an inline
image, though (all three production backends share the measure branch — width/height from the run's inline
extent, bottom on the baseline), so it rides the existing inline-image carrier: `LaidOutImage`/`PlacedImage`
gain an optional `ShapeGroup` and `Data` becomes nullable (a group carries no bytes), and the measurer's
`Flatten`, `MapImages`, and every line height/ascent/shift/content path are reused unchanged.

Each painter's `PaintImage` branches to a `PaintInlineGroup` that is a verbatim port of the production
`TextRenderer.RenderInlineShapeGroup` / `PdfTextEngine.DrawShapeGroup` — the group's child shapes scaled from
its child coordinate space into the inline box, painted back to front (lines, preset rect/ellipse, custom
subpaths, solid fills, strokes, drop shadows, picture members, per-shape flips, and a whole-group rotation).
The ports reuse the production `ParseColor`/`BuildGroupShapePath`/`DrawGeometry`/`RenderGroupPicture`/`StrokePen`
helpers (promoted to internal; the picture helpers made static with the context threaded in), so the engine
paints a group pixel-identically to production. `EngineCoverage` then drops the `HasInlineArt` rejection.

Coverage jumped **273 → 300 documents** (92% of the corpus; 25 still excluded — WordArt warp, wrapping floats,
floating tables/text-boxes, nested-table and other non-paragraph cell content). Validation: on
inline_shape_arrows (the canonical connector-arrow set) the engine-vs-production diff is **1.6% (anti-aliasing
only)** on both Skia and ImageSharp — the four coloured arrows and the thinner-stroke variant render exactly.

Across the corpus the inline-group set measures **−0.0180 vs production** (26 docs, 9 wins / 17 losses); the
whole 297-doc covered set is **−0.0027**. Unlike the float and section sets, this one does not sit at parity —
but the drag is *not* the inline-group paint. The worst losers are design-heavy templates whose **coloured
background panel the engine drops**: cover-letters/10 (−0.163) loses its charcoal header band and resumes/09
(−0.064) its red sidebar (white where Word fills), while their inline groups render correctly (cover-letters/10's
yellow logo, resumes/09's "JM" mark and sidebar text are all in place). cover-letters/10 has no top-level
floating elements at all, so these panels are floats anchored in a paragraph or cell — which the engine's
top-level-and-cell float handling does not place. (menus/07's full-page charcoal shape, by contrast, IS a
top-level float and renders correctly — engine and production both sample charcoal.) So this is a pre-existing
non-top-level-float defect these documents merely *exposed* on entering the covered set, and it is the next
slice. Setting it aside, the inline groups themselves match production (inline_shape_arrows 1.6% AA on both
backends).

### Fidelity slice: header shapes and float-shape opacity

The inline-group set's worst loser, cover-letters/10 (−0.163), was diagnosed to two small defects rather than
the header-shape *placement* the first attempt guessed at. First, `Fragmenter.ResolveHeaderImages` emitted only
header *images*, so the document's two behind-text header *shapes* — a charcoal banner and a companion accent
panel — dropped entirely; it now emits header `FloatingShapeElement`s too (mirroring the body-float shape
cases). Second, and the real subtlety: the accent panel is a full-page rectangle at **10% opacity**
(`a:alpha`), which Word renders as a near-white tint (252,251,248) — not a solid panel. The raster and PDF
`PaintShape` were ignoring `FillAlpha`/`LineAlpha` (a general float-shape bug, not header-specific), so the
engine painted it as an opaque tan slab over the body. Applying the alpha (the production `PageRenderer`
already did) makes the panel read as the same near-white tint. Together: the charcoal band renders and the
accent panel matches Word's body colour exactly. **cover-letters/10 lifts 0.703 → 0.882 (+0.18)**; the whole
covered set moves from −0.0027 to **−0.0011** over 297 documents (85 wins / 80 losses, up from 80/84). The
alpha fix is a correctness win for any float shape with a translucent fill, not just this document.

### Emission slice: nested-table cells (coverage 300 → 304)

`EngineCoverage.IsSimpleTable` rejected any cell holding a non-paragraph element, including a nested table —
even though the `Fragmenter` has laid nested tables out inline at the cell cursor since an earlier slice. It
now admits a cell containing a nested table when that table is *itself* simple (a recursive check). Coverage
rises **300 → 304**; the four newly-covered documents measure complex_tables +0.001, business/03 −0.002 and
resumes/06 +0.006 — at parity, the nested-table layout is sound — while brochures/01 drops −0.375. That drop
is not the nested table (its inner grid renders): it is the standing multi-page float-anchor bug — brochures/01
is a two-page document whose page-2 background float stacks onto page 1 — which the nested-table exclusion had
been hiding. brochures/01 joins newsletters/12 in the set that the multi-page float-anchor fix will lift.

### Emission slice: content controls (coverage 304 → 306)

A `ContentControlElement` (a checkbox, dropdown, date picker or plain-text placeholder) is a wrapper whose
`CellParagraph` property synthesizes a paragraph from its resolved value — the parser already writes every
control type's visible text into runs (a checkbox becomes its glyph, a dropdown its selection, a date its
formatted string). So the whole feature is: treat a control as that paragraph. `EngineCoverage` admits a
block-level control and a control-in-cell; the `Fragmenter`'s element loop and cell-content loop render its
`CellParagraph`. Coverage rises **304 → 306**: content_control_inline (five mixed control types) measures
**+0.0023** vs production (engine wins — the glyph, selection and date all render), and labels/07's eight
plain-text placeholders 0.912. Word lays inline content controls out on one line with their label where both
the engine and the production renderer stack them — a pre-existing production limitation the engine matches,
not an engine defect.

### Emission slice: floating text boxes (coverage 306 → 310)

A `FloatingTextBoxElement` is a floating box (background, outline, freeform geometry) with a mini-flow of
paragraphs inside. Production draws the box then lays the content out at the box's top-left, full box width,
with no internal inset. The engine emits both without new painter code: `Fragmenter.PlaceTextBox` adds the box
chrome as a `PlacedShape` (a synthetic `FloatingShapeElement` carrying the box's fill/outline/geometry) and the
content by reusing `LayoutCellContent` — wrapping the box's content in a synthetic cell — so paragraph spacing,
alignment, inline images and even a nested table inside a text box lay out for free. Both are tagged with the
page the flow has reached and paint behind or in front per `BehindText` (*a page/margin-anchored text box now
defers with the other absolute floats — see the multi-page float-anchor fix below*). `EngineCoverage` admits a non-wrapping
text box (wrapping ones need flow exclusions). Coverage rises **306 → 310**; all four documents measure at
parity or better — brochures/03 +0.021 (a two-page document), cards/13 +0.0001, labels/10 −0.0006, labels/11
+0.0051 (three wins, one tie). A rotated text box currently rotates its box but not its content lines; none of
the corpus text boxes rotate.

### Emission slice: floating tables (coverage 310 → 314)

A floating table (`w:tblpPr`) positions by its own offsets from a page/margin/text anchor. `PlaceFloatingTable`
resolves the position (mirroring the production `ResolveFloatingTableY`/`ComputeTableX`), then reuses
`LayoutNestedTable` to lay the grid out at that position with no page breaks, emitting the rows as body floats
in front of the text. `EngineCoverage` splits its table check into an `IsSimpleTable` (non-floating) and a
shared `HasSimpleCells`, and admits a floating table whose cells are simple. Coverage rises **310 → 314**.
Three of the four documents are at parity — labels/04 −0.004, labels/09 −0.010, letters/01 +0.001 — where the
floating table *is* the content with nothing to overlap. agendas-minutes/11 drops −0.073: its text-anchored
float table sits over the body because a float takes no flow space, so the body flows into the same rows. That
overlap is fixed in the fidelity slice below (a text-anchored floating table flows inline, matching
production); a wrapping *image* like image_wrap_square is a separate case that still needs flow exclusions.
It is admitted with the overlap documented, as the multi-page-anchor floats were.

### Emission slice: unwarped WordArt (coverage 316 → 321, 98.8%)

WordArt looks like the hardest remaining bucket — text-on-path, per-glyph envelope warps, 16 presets — but the
warp math turns out to matter only to the two synthetic test documents. Every WordArt in a real corpus template
(business/06's LOGO frame, brochures/08's ring, menus/03's cell labels, wedding/08's ellipse badge, cards/02) is
`textNoShape` — no warp. And unwarped WordArt is just Word's inline text box: box chrome plus the text shrunk to
fit and centred. So the engine emits it with no new painter code — a `PlacedShape` for the box (fill, outline,
freeform or ellipse geometry) and the text through `LayoutWordArtText`, which lays a centre-aligned synthetic
paragraph at the fitted font size out via `LayoutCellContent`. Three contexts: a block WordArt takes flow space
at the aligned cursor, a floating one is absolutely positioned text with no box, and a cell one lays out at the
cell cursor. `EngineCoverage` admits an unwarped WordArt (a warped one still disqualifies). Coverage rises
**316 → 321 (98.8%)**, and all five documents *beat* production — business/06 +0.012, brochures/08 +0.004,
menus/03 +0.007, wedding/08 +0.004, cards/02 +0.029 — because the engine's box-and-centred-text matches Word's
*layout* more closely than the production path does. (The glyph colour and size resolved from the first run's
direct properties alone at this point, so a box driven entirely by its paragraph style — menus/03's
`EVENT INTRO`/`EVENT DATE` — still rendered black at the WordArt default size, a shared parse gap this slice
shared with production; the full run/style cascade landed later, see "inherited fills and text-box styles"
below.) Deferred: the glyph outline (fill only for now) and the 16 warp presets, which only the
wordart / wordart-envelope test documents need.

Coverage now stands at **321 / 325** — verified by counting `EngineCoverage.Covers` over every corpus document
with a Word reference render (`Inputs/word/**/input.docx` beside an `expected_*.png`). The four hold-outs are the two
warp test documents (`wordart`, `wordart-envelope`), `image_wrap_square` (float wrap), and `agendas-minutes/14`
(a positioned frame). The per-slice tallies above are point-in-time counts taken as each slice landed, so they
drift by a document or two between slices as the shared predicate shifted (the +2 between the floating-tables
and unwarped-WordArt slices is one such step) and do not chain exactly to this total — 321 / 325 is the
authoritative figure.

*Since raised to **324 / 325**, and the count is now a test rather than a hand tally
(`EngineCoverageTests.The_corpus_coverage_count_holds`, which also names the hold-out, so a predicate change
that narrows coverage fails instead of drifting). Three of the four hold-outs closed in their own slices —
positioned frames, warped WordArt, and float-wrap exclusions, each logged below. `image_wrap_square` is the
one left, and for a different reason than it was listed here: its wrap is emitted and honouring it helps,
but the `Ppem` grain costs more on that 11pt-dense document than the wrap gains, so the production fallback
is still the better renderer for it. See "Remaining work" item 2.*

### Fidelity slice: multi-page float anchoring and inline floating tables

The worst covered documents shared three deferred root causes, all now fixed in the Fragmenter (no
parser change needed) ahead of the flip.

**Multi-page float anchor-page.** A body float was tagged with the page the flow cursor happened to be on
when its *element* was reached (`bodies.Count`). But a full-page background for page 2 is declared before
page-1's content finishes flowing, so both of a document's backgrounds landed on page 1 — brochures/01
stacked its page-2 blob over the page-1 text and lost its page-2 background entirely (−0.375); newsletters/12
did the same (−0.23). The fix defers an *absolutely*-positioned float (page/margin anchor — an absolute Y
independent of the cursor) into a `pendingFloats` queue and resolves it to the page where the next *visible*
line or row commits, skipping an empty spacer paragraph at a page boundary so a knife-edge does not
misassign it. A flow-anchored float keeps the emit-time cursor page, where its Y offset is measured.
brochures/01 lifts **−0.375 → −0.021**, and newsletters/12 **−0.23 → +0.018** (it now beats production).

**Inline text-anchored floating tables.** `PlaceFloatingTable` overlaid every floating table as a body float
taking no flow space, so agendas-minutes/11's text-anchored Date/Time block sat *over* the headings that
flowed into the same rows (−0.073). Production renders a text-anchored floating table inline (PageRendererBase
leaves the cursor at its bottom); the engine now mirrors that — a `Text`-anchored floating table lays out at
the cursor, consuming the preceding paragraph's after-spacing (a 30pt placeholder gap here) and advancing the
cursor past its bottom so the body clears it. Page/margin-anchored floating tables stay absolute overlays and
now defer like the other absolute floats. agendas-minutes/11 lifts **−0.073 → −0.028**: the overlap is gone
and the block is positioned correctly, leaving only minor table-height variance.

**Percentage-positioned floats.** `FloatX`/`FloatY` read only the point offset, so a `wp14:pctPosHOffset` /
`pctPosVOffset` float (its point offset zero) collapsed onto the anchor origin — pct_pos_offset's centre
shape rendered in the top-left corner (−0.043, the flip's single *visible* loser; every other loss is
sub-pixel AA). The fix resolves a percentage offset as that fraction of the anchor's reference dimension —
the page for a page anchor, else the content box — mirroring the production `FloatingPosition`. pct_pos_offset
lifts **−0.043 → 0.000** (exact parity); the point-offset path is byte-identical, so every other float is
untouched.

With all three levers pulled, the covered set is at production parity across both raster backends
(aggregate **−0.0023 → −0.0001**, 98 wins / 85 losses over 318 page-count-matched documents) and every
visibly-regressing outlier is eliminated — the remaining losses are the intractable AA/font tail.

### The raster flip landed (step 6)

With coverage at 98.8% and the three fidelity fixes closing the last visible outliers, the raster default is
now the engine for covered documents. Both `SkiaDocumentConverter.RenderPages` and
`ImageSharpDocumentConverter.RenderPages` gate on `MORPH_<BACKEND>_ENGINE != "off"` (was `!= null`): a covered
document paginates through `Fragmenter.Layout` and paints through `<Backend>Painter.Paint` by default, and the
env var is now a kill switch (`=off` forces the production `<Backend>PageRenderer`) rather than an opt-in. An
uncovered document still falls through to production unchanged.

Every covered-document Skia + ImageSharp scenario baseline was regenerated to the engine render via
`regenerate-baselines.sh` — 1,780 baselines (the two backends' page PNGs, result JSON, and per-scenario
`compare.md`) in the 1,783-file flip commit (`aab47e002`, the balance being the two gate flips and this doc);
the export (HTML / Markdown / PDF) and spec snapshots are byte-unchanged, since the PDF path
still runs `PdfTextEngine`. The container suite is green on the regenerated baselines. This unifies raster
pagination on the one backend-independent engine at production parity — the wins land where the engine
paginates a document more like Word (business-plans/12's page count corrects 17 → 18), and the losses are the
AA/font tail that no pagination change touches.

The remaining divergence is deliberate: PDF stays on `PdfTextEngine`, so a covered document's PNG and PDF page
counts can differ until the PDF cutover (step 5) follows — the accepted cost of a raster-only flip, and the
next lever alongside the last emission gaps (warp WordArt, float wrap).

**Follow-on fix — image-only line height.** A PDF re-measurement (engine still −0.0054 below `PdfTextEngine`,
dominated by the font/image tail, so PDF stays held) surfaced one systematic loser that turned out to live in
the *Fragmenter*, so it also dinged the shipped raster flip: a paragraph whose only run is an inline drawing —
a resume template's section rule, a thin full-width line in an otherwise-empty `Line`-style paragraph —
collapsed its line to the 0.5pt image height instead of the paragraph's font line height, dropping the rule
onto the next line where the body text obscured its left half (it read as a partial-width rule). The empty-
mark branch of `CanonicalParagraphMeasurer` already restored the *ascent* from the mark font; it now restores
the *height* too (the mark font's line pitch), matching production's `max(font, image)`. Eleven documents'
baselines regenerated; resumes/18's rules render full-width below each heading again and its PDF SSIM vs Word
rose **−0.12 → +0.010**.

**Follow-on fix — Skia outline-only shapes flooded.** Checking the flipped covered set surfaced menus/09's
stacked menu card rendering solid green in Skia (ImageSharp correct): its top shape is a green outline-only
rectangle (`a:ln`, no fill) over a grey card body. `SkiaRenderContext`'s reusable rule paint set `IsAntialias`
but no `Style`, so SkiaSharp defaulted it to `Fill`; `SkiaPainter.PaintShape` strokes a shape's outline
through that paint via `DrawPath`/`DrawRect`, and with `Fill` those flooded the shape with the line colour
rather than stroking a thin frame. Setting `Style = SKPaintStyle.Stroke` fixes it — Skia only, since
ImageSharp's `PaintShape` already stroked and `DrawLine` (underline/border edges) ignores `Style`. menus/09
renders as a grey card with a thin green border, and every Skia fill+line or line-only shape that had been
flooding now strokes correctly (33 baselines regenerated).

**Follow-on fix — inherited fills and text-box styles.** Two shared-parser gaps surfaced the same way, each a
property Word inherits from an enclosing context that the shape/text-box parse had dropped — so both hurt
production as much as the engine, and closing them lifts all three backends. First, brochures/06's accent
stripes and hot-air-balloon line-art are inline `wpg:wgp` groups whose child rects carry `a:grpFill` (defer the
fill to the group's own `a:solidFill`); the inline-group parser read only each shape's direct fill, so every
grpFill child resolved to no colour and drew as nothing. Resolving `a:grpFill` against the ancestor group — the
shared `WordShapeFill.Group` the floating-shape path already used — restores them: brochures/06's page-1 SSIM rises
**+0.030** on Skia, and the stripes and balloon render across raster, PDF and the HTML export alike. Second,
menus/03's "EVENT INTRO"/"EVENT DATE" labels are unwarped WordArt boxes with no run `rPr`; `ParseWordArt` read
their glyph colour and size from the first run's direct properties alone, so the labels drew 36pt black where
their Heading1→Normal style resolves 10pt white. Resolving the full run/style/docDefault cascade
(`ParseRunProperties`) for an unwarped box paints them white at Word's size. The `wps:style/a:fontRef` colour —
a lower DrawingML fallback below the style chain, and the actual source of wedding/08's white `&` badge — is a
distinct case left deferred, since a fontRef fallback must sit below an explicit run/style colour or it would
flip the very menus/03-style boxes it was added to fix.

### Closing the hold-outs (coverage 321 → 324)

Three slices, one per remaining hold-out, all landed 2026-08-02. Each was gated the same way: run the suite
*before* regenerating and require the failure set to be exactly the target document, so a change that quietly
moved something else showed up as an extra failing scenario rather than as a laundered baseline.

- **Positioned frames** (`agendas-minutes/14`). A `w:framePr` block is Word's legacy floating text box, lifted
  out of the flow by `FrameGrouper`. The Fragmenter took over the production render's arithmetic with its two
  constants, a right inset of 0.122 of the frame and a height of 36pt below which a page-anchored frame floated
  above the bottom margin. Both turned out to be fitted to that one document, whose framed paragraphs are in a
  table's cell and in Word stand in no frame at all. They went on 2026-12-25, when each of Word's own rules was
  probed (`FrameArea`; docs/word-features.md, "Text Frames").
- **Warped WordArt** (`wordart`, `wordart-envelope`). A warp is one opaque figure rather than text lines, so
  it gets its own `PlacedWordArt` item, and each painter draws it by rasterizing through its own backend's
  `IWordArtRasterizer` — the route `PdfPageRenderer.TryEmbedWordArt` already took. No warp geometry was
  reimplemented. The worry that compositing a raster would blur against production's native canvas drawing
  proved unfounded: rasterizing at the page's own DPI keeps the bitmap pixel-aligned, and `wordart`'s 15 pages
  measure −0.0003. Each raster painter calls its *own* rasterizer, never the reflective factory, which prefers
  Morph.Skia and would draw Skia glyphs onto an ImageSharp page.
- **Float wrap** (`image_wrap_square`) — mechanism only. `RegisterFloatExclusion` / `ResolveFlowBand` were
  ported faithfully, so text now flows beside a wrapping float (one band for a whole paragraph; since
  2026-12-25 a line at a time, "Lines beside a float" above). But the document stayed a hold-out: gating
  exclusion registration behind a temporary switch separated the two effects and showed page 1 sits at −0.08
  *either way*, so the wrap was never what held it back — see "Remaining work" item 2. The wrap is a real win
  where it applies (+0.013 on that document), and three unit tests keep it honest rather than unreachable.

The WordArt hold-out also flushed out a general pagination bug worth more than the hold-out itself:
**space-before was being dropped on the document's first page.** The Fragmenter treated every region top as a
place to swallow it, but Word treats the drop as a *break* rule — `ShouldSuppressPageTopSpacingBefore`'s
`pagesStarted <= 1` guard says the same thing. Ten documents moved toward Word, several strongly
(`business-plans/07` +0.090, `menus/04` +0.061, `menus/02` and `business-plans/06` +0.043). Chasing a hold-out
was worth it partly for what it exposed on the way.

One document went the other way, `agendas-minutes/15` at −0.023, and it was accepted at the time on the
argument that the old engine had only scored better by accident. That argument was a hypothesis then; it has
since been **measured, and it holds**. Both renderers lay this document's body lines out about 0.6pt too tall
— production +0.640pt per line, the engine +0.587pt, so the engine is marginally the *better* of the two —
which accumulates to roughly +15px down the page. The old engine also began the page ~20pt high, because it
was dropping exactly the space-before this fix restores, and those two errors ran in opposite directions and
partly cancelled. Correcting the top removed the cancellation and left the pre-existing pitch drift on its
own. Word, production and the engine now all start band 0 within 1px of each other; what remains is that
shared line-pitch tail plus a single ~3px gap the engine loses higher up. Nothing here is a regression the
space-before fix introduced.

## Streamed image pages

`Flow` keeps each finished page's body until the flow ends, because the bands are assembled only once
the page count is known (`AssemblePages`). An image export does not need that wait when nothing on its
pages reads the count, and holding every page cost large.docx (138,275 pages) 24–25 GB, against about
11 GB for its parse. `Fragmenter.Pages` hands each page on instead, as soon as nothing can change it.

- **When a page is final.** Every change the flow makes is to the page in progress, except a sheet's
  drawings (`PlaceSheetUnderFloatsSteps`), which reach back only to the pages of their own sheet. So at
  the end of each top-level element, every page finished by then is final. So is every page a table
  has finished once its next row has started: a row is placed, split or moved on the page in progress,
  and a break before it finishes the page above (`BreakTable`, which cuts a sheet's merges at its foot
  first). A sheet's drawings are hung on each page at the step after the break that finished it, before
  that page goes. `Flow.OnPageReady` is told each final page there (`ReleaseFinishedPages`): after each
  element and at each step of a table. The flow then empties its body and drops its body floats,
  moving `floatRunStart` back by the floats it dropped ahead of it. Pages still in progress when the flow
  ends come in its document, as before. A sheet of 100,000 rows (3,226 pages) held 300 MB laid out
  until the sheet's end, the measured rows of its cells among it; let go a page at a time, the layout
  adds about 20 MB to what the parsed workbook holds.
- **Numbering.** A page handed on is numbered as `PageNumbers` would number it, counting on from the page
  before (`DisplayedNumber`, which `PageNumbers` shares). Its fields are read without the total or the
  section's pages. `Fragmenter.PagesStream` allows this only when nothing reads those: no page field in
  the body (which lays the document out twice), no header or footer reading `NUMPAGES` or `SECTIONPAGES`,
  and no section numbering by chapter (a page before the first chapter heading reads that heading's
  number). Otherwise `Pages` lays the document out whole and yields its pages at the end, except where
  only a header or footer reads the page count (below). A caller that reads the bodies alone, as the
  page texts and bookmark pages do (`bands: false`), waits only for a page field in the body.
- **Counting first.** A header or footer reading `NUMPAGES` or `SECTIONPAGES`, with no body page field
  and no chapter numbering (`Fragmenter.PagesCounted`), has `Pages` run two flows (`CountedPages`). The
  first counts the pages: past `HeldPages` (500) finished pages it lets each go at the points the
  streamed flow hands pages on (`Flow.CountPast`), the measurer forgetting with them, and it does not
  stop at `lastPage`. The second is a streamed flow given the first's `PageNumbers` (`Flow.Numbering`),
  so the pages it hands on read the total and their sections' pages. A band is measured with its fields'
  text as parsed (`BandHeight`), never with what they come to read, so both flows come to the pages the
  whole layout does. A document that ends within `HeldPages` pages was held by the first flow, and comes
  from it whole: one layout, as before. `onLaidOut` is told the count once the first flow ends, and only
  the first reports its pages to `onPage`. On 100,000 paragraphs (9,506 pages) with a "Page X of Y"
  footer, the two flows took 225 s and peaked 70 MB over the document; held whole, the one flow took
  116 s and peaked 450 MB over it.
- **The measurer.** Its wrap cache would otherwise hold every paragraph of the document by the end.
  `Pages` has it `Forget` once each batch of pages has gone. A wrap is a function of the paragraph and
  the width alone, so a paragraph measured again comes out the same. A table measures every row before
  it places one (`TableGeometrySteps`), so the cells of the rows after a page goes are measured again
  as they are placed: on the sheet of 100,000 rows that is 0.3 s on a layout of 5.4 s.
- **Painting.** `StreamedPages` paints the pages as they come. It applies comments per page
  (`CommentMarkup.ForPages`) and the options' range, at the `Dpi` asked for, in contexts made for the
  document's first section. That is what painting the whole layout does whenever no section grows to its
  content (`FitHeightToContent`) and no section's page is too large for `MaxPagePixels` at that `Dpi`
  (`EffectiveDpi`). `StreamedPages.Applies` checks both, and the converters fall back to `RenderLaidOut`
  otherwise. In parallel, `ParallelPages.PaintStream` takes eight pages per worker, paints them, hands
  them over in order, then takes the next batch. Its render contexts are pooled across batches.

`StreamedPagesTests` holds the pages to `Layout`'s for every Word and Excel scenario, for section
restarts and fillers, and for a long table, sheet and sheet under drawings, whose pages come as their
rows finish them. The scenarios run with `HeldPages` at 3, so those whose bands read the page count are
counted first, as are four sections whose footers read the page, the count and the section's pages. It
checks that a page is let go once handed on, or once counted, and that the measurer forgets. It also checks
that the images are byte for byte those of `RenderLaidOut`, on both backends, serial and parallel, with a
range and with comments.

## Progress reporting

`Fragmenter.Layout` takes an optional `onPage`, told the count of finished pages each time `Flow` keeps a
page body (`bodies.Add`). The total is not known until the flow ends, so layout reports carry none. When a
body PAGE/NUMPAGES/SECTIONPAGES field forces the second pass, the second pass stays quiet until it passes
the first pass's count, so the number never runs backwards. Where `Pages` counts the pages first
(`CountedPages`), its second flow reports none: the layout's reports reach the count, and the pages then
come to be painted. `ProgressReports` turns it into
`OnProgress` reports on `PdfExportOptions` and `ImageExportOptions` alike (`ExportStage.Layout`, page, no
total). Its `Painting` then reports each page drawn as page x of the pages the export draws
(`ExportStage.Paint`), which is the range-clipped count when `Pages` is set. `PdfPainter.Paint` and both raster
backends' `RenderPagesCounted` call it after each page. When painting runs in parallel (`ParallelPages`),
the workers call it as each page finishes. Its lock serializes the count and the call, so the host still
sees 1..N one call at a time. An image export paints pages as the layout finishes them (above), so its Paint
reports come between the Layout reports. They carry no total until the layout has reached the range's last
page or ended (`Painting.Total`). `ExportProgressTests` pins the sequence for Word, Excel and PowerPoint, to
PDF and to both raster backends. It also covers a page range, parallel painting in batches and the
two-pass case.

## Testing strategy (a large secondary win)

The current suite infers layout from rasterized PNGs (the entire struggle behind `src/page_counts.md`).
With a retained tree the **layout tree can be snapshotted as text** — page count, region rectangles, line
Y-positions, break points — and diff it *directly* against Word's XPS box geometry, decoupled from
rasterization. That turns "why is this page 2px off" into a structural diff. Keep the existing
Verify-PNG scenario tests as the painter-fidelity gate; add layout-tree snapshots as the pagination gate.

*Partly realized.* The page-count half is a standing gate: `FragmenterPageCountTests` diffs the tree's
`Pages.Count` against Word at 99%+ agreement, and `CanonicalFragmenterTests` / `CanonicalWrapAgreementTests`
assert specific placements and wraps. The full-geometry structural diff the paragraph above envisions — every
region rectangle and line Y-position snapshotted as text and diffed against Word's XPS box tree — is the part
that remains unbuilt; today the painter-fidelity `Verify`-PNG suite is still the backstop for placement.

## What is preserved vs deleted

- **Preserved, as predicted:** the parser and `ParsedDocument` model (unchanged input); the 21 measured
  rules (now the Fragmenter's rule set); the float pipeline knowledge (`docs/floating-art-pipeline.md`, now
  the exclusion bands); the shape/WordArt geometry; the Verify-PNG suite (now the painter gate).
- **Deleted, as predicted:** three copies of pagination; the whole-paragraph widow approximation; the
  raster/PDF metric divergence; and the knife-edge category — `resumes/13`, the archetype that gave one
  document three page counts, renders Word's 5 on every backend.
- **Kept against the prediction:** `TableHeightCalculator` is still a separate measure pass the Fragmenter
  calls before placing rows. Folding it in was listed as cleanup and then deliberately not done — the
  Fragmenter is its main caller, so it is shared code rather than residue, and the fold would buy nothing
  but churn.

## Open questions

- **Incremental relayout** — the tree is immutable and recomputed wholesale, for an editor too: every edit
  parses and lays the whole document out again. What the editor keeps from one layout to the next is the
  measuring, which is nearly all of a layout's time (a 750-page document of text lays out in 676ms, of
  which placing is 16ms): `MeasureMemory` holds one measurer while a document is open and hands what it
  measured of each paragraph an edit left alone on to that paragraph in the next parse (`MeasuredAlike`
  says which those are). Parse and layout of an edit to that document fell from 707ms to 62ms. The flow
  itself still walks every element; restarting it at the edit and taking the old pages where the flow's
  state rejoins them is unbuilt, and at 16ms of placing has not been wanted.
- **The structural layout-tree snapshot** described under "Testing strategy" — still unbuilt. Pagination is
  gated by page counts and targeted placement assertions; full-geometry diffing against Word's XPS box tree
  would replace the rasterized backstop, and is the one piece of the original testing argument left on the
  table.

*The `image_wrap_square` residual that stood here is closed: the last-line fit rule under `w:lineRule`, the
continuous-section mark line and the float exclusions between them brought it to Word's page count. The
mode ≤14 `UseFormerTextWrapping` flag it was suspected of needing never came into it.*
