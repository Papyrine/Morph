# Morph Feature Matrix

Comprehensive inventory of Microsoft Word DOCX features — what Morph supports today, what is partial, and what remains to be implemented. This document serves as both reference documentation and a living roadmap.


## How to Read This Document


### Status Markers

Each feature is tagged with one of:

| Marker | Meaning |
|--------|---------|
| `DONE` | Fully parsed, modeled, and rendered in both Skia and ImageSharp backends |
| `PARTIAL` | Parsed or modeled but with known limitations (details in notes) |
| `TODO` | Not yet implemented |


### Audience Key

Notes are tagged for three audiences:

- **Contributors** — Where the code lives, edge cases, architectural context
- **Consumers** — What to expect, behavioral limitations, workarounds
- **AI** — Which files to modify, what patterns to follow, relevant OOXML spec sections


### Keeping This File Current

When adding, modifying, or removing a DOCX feature:

1. Update the feature status (`DONE` / `PARTIAL` / `TODO`)
2. Update parse/model/render locations and audience notes
3. Update the summary statistics at the bottom
4. Add new test directory name to the Test row

---


## Rendering Pipeline

```mermaid
graph LR
    A[DOCX File] --> B[DocumentParser]
    B --> TP[ThemeParser]
    B --> SP[ShapeParser]
    B --> IP[InkParser]
    TP --> C[ParsedDocument]
    SP --> C
    IP --> C
    B --> C
    C --> D{Rendering Backend}
    D -->|SkiaSharp| E[Skia PageRenderer + TextRenderer]
    D -->|ImageSharp| F[ImageSharp PageRenderer + TextRenderer]
    E --> G[PNG Images]
    F --> G
```

Key assemblies:

| Assembly | Role |
|----------|------|
| `Morph` | Core model + both parsers + exporters: `DocumentElements.cs`, `RenderContextBase`, `TableLayout`, `FontHelpers`; DOCX parser `OpenXml/Parsing/DocumentParser.cs` (+ sub-parsers); HTML parser `Html/HtmlParser.cs` (see [html-import.md](html-import.md)) |
| `Morph.Skia` | SkiaSharp rendering (`PageRenderer.cs`, `TextRenderer.cs`, `RenderContext.cs`) + entry points `SkiaDocumentConverter` (DOCX→PNG), `SkiaHtmlConverter` (HTML→PNG) |
| `Morph.ImageSharp` | ImageSharp rendering (`PageRenderer.cs`, `TextRenderer.cs`, `RenderContext.cs`) + entry points `ImageSharpDocumentConverter`, `ImageSharpHtmlConverter` |
| `Morph.Pdf` | PDF rendering + DOCX→PDF / HTML→PDF converters |

---


## Feature Hierarchy

```mermaid
mindmap
  root((Morph Features))
    Text Formatting
      Font Properties
      Character Formatting
      Text Effects
    Paragraph Formatting
      Alignment
      Spacing
      Indentation
      Pagination Control
    Lists & Numbering
      Bullets
      Numbered
      Multilevel
    Tables
      Structure
      Cell Properties
      Layout & Sizing
    Page Layout
      Size & Orientation
      Margins & Columns
      Breaks & Sections
      Headers & Footers
    Graphics & Media
      Images
      Shapes
      WordArt & Ink
    Form Controls
      Content Controls
      Legacy Fields
    Themes & Styles
    Typography
    Annotations & References
    Advanced Content
```

---


## 1. Text Formatting (Run Properties)

OOXML parent element: `w:rPr` (run properties).
Model: `RunProperties` record in `DocumentElements.cs`.
Parse: `DocumentParser.ParseRunProperties()`.
Render: `TextRenderer` in both backends.


### 1.1 Font Properties


#### Font Family `DONE`

The typeface used to render text. Resolved from document, theme fonts, or system fallback. A character the typeface lacks is borrowed from the font Word borrows it from.

- **OOXML**: `w:rFonts` — `w:ascii`, `w:hAnsi`, `w:cs`, `w:eastAsia`, `w:hint`
- **Spec**: [Run Fonts](http://officeopenxml.com/WPtextFonts.php)
- **Model**: `RunProperties.FontFamily`, `RunProperties.EastAsiaFontFamily` (on a run that holds East Asian characters)
- **Parse**: `DocumentParser.ApplyEastAsiaFont` — the font named for East Asian text, from the run, its character and paragraph styles, the docDefaults, or the theme's font for `w:themeFontLang/@w:eastAsia` (`ThemeParser`). `DocumentParser.ApplyEastAsiaHint` — a run whose `w:rFonts/@w:hint` is `eastAsia` and whose text is made only of script-ambiguous characters (U+2010–U+2FFF symbols, the CJK blocks, a few Latin-1 punctuation marks; ECMA-376 §17.3.2.26) takes its East Asian face, found the same way
- **Render**: Font resolved via `FontHelpers` + `RenderContext.GetTypeface()`; `MS Mincho` falls back to the bundled `MS Gothic`. `GlyphBorrower` splits a run's text where a character is another font's (`CanonicalParagraphMeasurer.Flatten`), and each piece is a `PlacedRun` in that font
- **Test**: `font_families/`, `EastAsiaFontHintTests`, `GlyphBorrowerTests`, `GlyphLendersTests`, `BorrowedGlyphLayoutTests`

> **Contributors — characters a font lacks (2026-12-24).** Until then each printed as its font's empty box: ✓, ☐, 中 and 😀 in Calibri among them. [fonts.md](fonts.md#characters-a-font-lacks) says which font Word borrows from; four things about it are easily got wrong:
>
> - **An East Asian character goes to the font named for it even where the run's own font has it.** With none named anywhere, Word goes to its sans-serif list whatever the run's font is. With other fonts named in the docDefaults and not this one, it is Times New Roman. The theme's `a:ea` has no part in it: the theme's font for the script of `w:themeFontLang/@w:eastAsia` is taken, and without that attribute the theme names none.
> - **`w:lang` and the compatibility mode change nothing.**
> - **Of a letter with a mark on it, what the font lacks decides**: é with a mark Calibri has not is borrowed whole, from the font for the mark.
> - **The line is the borrowed font's box** (`CanonicalParagraphMeasurer.LineMetrics`), at Cambria's size for Cambria Math.
>
> One known difference: a line that mixes three fonts can be half a point off Word's, which adds the tallest ascent to the deepest descent.

> **Contributors — the East Asian hint (2026-09-05).** wedding/10 draws 136 ☐ (U+2610) checkboxes: 134 name MS Gothic outright, the two "Candid photos" rows carry only `w:hint="eastAsia"` with `w:eastAsia="MS Gothic"` and rendered light grey from the body face's fallback until the hint was honoured. wedding/04's checkbox cells carry the bare hint and take the docDefaults `w:eastAsia="MS Mincho"` — their glyph had been glued to the text from the fallback face's advance. The switch is per run and only for a run that is entirely hint-range characters, since the model carries one face per run.

See [docs/fonts.md](fonts.md) for the full font resolution model, search path, fallback behaviour, and configuration options.

> **AI**: Font resolution lives in `OpenTypeReader.cs`, `FontFileCache.cs`, and `FontHelpers.cs` in `Morph/Rendering/`. Per-backend bindings live in `SkiaRenderContext.cs` / `ImageSharpRenderContext.cs`. When adding a new built-in alias, update `FontHelpers.FontFallbacks`.


#### Font Size `DONE`

Text size in half-points (OOXML) converted to points for rendering.

- **OOXML**: `w:sz` (half-points)
- **Spec**: [Run Font Size](http://officeopenxml.com/WPtextFonts.php)
- **Model**: `RunProperties.FontSizePoints`
- **Test**: `font_sizes/`

> **Consumers**: Word's built-in default for a document with no docDefaults is Calibri 12pt (Word-probed; see `DocumentParser.builtInDefaultFontFamily`); a document that declares docDefaults but omits `w:sz` gets the spec default 10pt. Half-point values from OOXML are automatically converted. Word lays text out on the font's plain linear advances at the size as authored — line breaks and autofit columns alike, Word-probed 2026-10-02 (`docs/layout-engine.md`, "The crux"; Table Auto-fit below) — and `CanonicalTextMeasurer.LinearPixels` measures that for every face. What Word DRAWS is a different thing: whole-pixel glyph advances at the em rounded onto its 120-dpi grid (8pt Calibri is drawn at 7.8pt), which is what its XPS output records, what the per-glyph `.wordadvances` sidecars memoized between 2026-08-30 and 2026-10-02, and what `CanonicalParagraphMeasurer.DrawAtWordPixels` draws (Kerning, below). Compatibility modes 12, 14 and 15 draw alike but for text a mode 15 run sets by the font's OpenType tables, and break alike, except that mode 15 squeezes justified lines. 162 of the 334 corpus packages are mode 14 or older, every settings-less one among them; the settings part has to be found through its relationship, since resumes/16 keeps its mode 15 declaration in `settings2.xml`.


#### Symbol Characters `DONE`

A character inserted from a symbol font (Insert > Symbol), and how generated documents often write checkboxes: Wingdings `F0FE` ☑ and `F06F` ☐.

- **OOXML**: `w:sym` — `w:font`, `w:char` (hex; a symbol font's glyphs sit at `F020`–`F0FF`, and a bare low byte names the same glyph)
- **Spec**: ECMA-376 Part 1, `sym` (Symbol Character)
- **Model**: a `Run` of its own with `Run.Symbol` (`RunSymbol`: font and code), `Properties.FontFamily` the symbol font, and `Text` the character's Unicode equivalent where `SymbolFonts.ToUnicode` knows one (Wingdings' checkboxes, checks, bullets and arrows; Symbol's Greek and mathematical characters), else the code itself
- **Parse**: `DocumentParser.ParseRun` / `ParseSymbol`; `w:font` is matched to a face case-insensitively ("WingDings" is Wingdings), and a `w:sym` without one takes the run's font
- **Render**: `CanonicalParagraphMeasurer.SymbolRun`, in `Flatten`, decides what each lays out as and the painters draw that, so it is measured and wrapped like text in every backend: the symbol font when the face it resolves to has the code under its symbol `cmap` (`FontMetricsReader` reads the Windows Symbol (3,0) subtable a font with no Unicode one carries); for a symbol font without it, the Unicode equivalent in the embedded Morph Bullets face (☐ ☑ ☒ ✓ and the list bullets), else in the default font — drawn as that face's missing-glyph box rather than dropped when it lacks it too. Neither names the missing symbol font, which the raster painters would throw for under a `FontDirectory`. A `w:sym` in a text font (Arial `F041`) is the character its low byte names, in that font. The HTML and Markdown exports write the Unicode equivalent.
- **Test**: `SymbolCharTests` (the checkboxes beside text with Wingdings available and with a font directory that lacks it, through Skia, ImageSharp and PDF)

> **Consumers**: until 2026-10-29 a `w:sym` was read past and drew nothing, so a document's ticked and unticked boxes vanished. Wingdings and Symbol are not bundled with Morph: with `FontDirectory` set, put `wingding.ttf` in it for Word's own glyphs, or rely on the fallback. Only Wingdings and Symbol are mapped to Unicode; a missing Wingdings 2, Wingdings 3 or Webdings character draws as the missing-glyph box.


### 1.2 Character Formatting


#### Bold `DONE`

Bold weight applied to text runs.

- **OOXML**: `w:b`, `w:bCs`
- **Spec**: [Bold](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.bold)
- **Model**: `RunProperties.Bold`
- **Test**: `bold_text/`, `SyntheticBoldTests`, `BoldSimulationTests`, `FontFaceResolutionTests`

> **Contributors**: Bold-or-italic flags from the OOXML run combine with any weight word in the font family name (e.g. `Segoe UI Semibold`) to produce a target weight scored against each face's `OS/2` `usWeightClass`. See [fonts.md](fonts.md) for the resolution model.
>
> **Bold simulation (Word-probed and landed 2026-10-12; this is the rule, and the synthesis notes under it are the history of reaching it).** A bold run in a family that has no bold face is drawn by Word in the family's own regular face with the strokes thickened: its XPS output names the regular font file and flags the glyphs `StyleSimulations="BoldSimulation"`. Measured on `_probe_synbold_a` / `_b` (15 bold-less families at 40pt, stem widths read off the 150 DPI page against the same text regular) and `_probe_synwrap` (wrap thresholds):
>
> | what | measured |
> |---|---|
> | stroke growth | 2.5 to 3.1% of the em, mean 2.7%, and never under one device pixel |
> | drawn advance | +0.6pt per glyph (one pixel of Word's 120 dpi grid) at every size, compatibility modes 12 and 15 alike |
> | line breaking | on the REGULAR advances: a bold and a regular paragraph of the same text wrap at the same right indent |
> | faces simulated | OS/2 weight 300 and 400; a 600 face (Segoe UI Semibold) and a 900 face (Arial Black) are drawn as they are |
> | variable fonts | Bahnschrift is drawn as its real bold instance at the regular advances, strokes +5.0 to 5.3% of the em |
>
> `BoldSimulation` holds the numbers. `CanonicalParagraphMeasurer.Flatten` flags each run it applies to (`RunProperties.SyntheticBold`: `Simulated` or `VariableInstance`), measures and breaks on the regular advances, and `WidenEmboldened` then spreads the drawn 0.6pt per glyph over a line that has the room for it, never past the measure and never on a justified or tabbed line. The painters read the flag and nothing else: Skia strokes and fills (`SKPaintStyle.StrokeAndFill`, and its own `Embolden` is switched off for a flagged run), ImageSharp draws the glyphs with a pen of the same width over the fill, and the PDF fills and strokes the glyph run through Krilla with the same `BoldSimulation` stroke width, stepping the glyphs by the regular face's advances. Corpus effect against Word's pages: Skia 66 of 78 changed pages closer, ImageSharp 63 of 74, PDF 83 of 100.
>
> **All three painters now resolve the same face.** Two disagreements were found on the way. The candidate names offered to the resolver used to lead with a weight-stripped family for a bold run ("Segoe UI" for bold "Segoe UI Semibold"), so the PDF resolver, which takes the first name it knows, drew a different family from the raster backends: `FontHelpers.GetCandidateNames` now offers the named family first and the stripped one second, whatever the run's weight. And the PDF resolver could not open a face inside a `.ttc` collection, so a family shipped only as a collection fell to the default font; the PDF backend now resolves through the shared `FontResolver` and Krilla loads a collection member by its index, so collection members resolve as they do everywhere else. ImageSharp picks its style from the face the shared resolver chose (`ImageSharpRenderContext.ResolveFace` / `StyleOf`) instead of asking the family for a Bold it may not have.
>
> **Four of Word's references were stale** against this rule: `cover-letters/07`, `cover-letters/10`, `resumes/02` and `resumes/12` set Bahnschrift bold, and their committed pages showed it regular. Re-rendered through the installed Word they show the bold instance, and were replaced.
>
> **Character-style toggle semantics (ECMA-376 §17.7.3, landed 2026-08-20).** `w:b`, `w:i`, `w:strike`, `w:caps` and `w:smallCaps` declared ON in a CHARACTER style FLIP the paragraph-chain state rather than asserting it; an explicit `w:val="0"` leaves it as it is (see Style Inheritance & Cascading). resumes/18 is the evidence: its "NotBold" character style is a bare `<w:b/>` applied to date runs inside bold Heading2 rows, and Word renders those dates regular — bold XOR bold. The XOR only diverges from plain assignment when the paragraph chain already carries the property, so a character style toggling over a plain chain behaves as it always did. One landing cleared the whole family: resumes/18's dates, cover-letters/11's "Astrom", resumes/08's "CONNORS", agendas-minutes/02's Date/Time/Facilitator values and resumes/07's SKILLS values, every one previously rendered bold where Word shows regular (`DocumentParser.ParseRunProperties`, run-style arm).
>
> **Which face to select and whether to draw it bold are separate questions.** `FontHelpers.ResolveTargetWeight` answers the first and lets a weight word in the NAME outrank the bold flag on purpose — a bold run in "Segoe UI Semilight" must still resolve the Semilight face rather than jumping to 700 and landing on a different member of the family. The consequence is that the target weight can equal the resolved face's weight even for a bold run, so the synthetic-embolden check cannot be driven by that gap alone: Skia emboldens whenever a bold run resolved a face lighter than 700. Without it, "Franklin Gothic Book" (a weight word in the name, and no bold face bundled) rendered bold runs at normal weight — `resumes/07`'s "Company, location" and its SKILLS labels, which inherit `Normal`'s `w:b`.
>
> Judged by crops rather than by the metric, per `fidelity-audit.md`: the change moves 18 scenarios, all slightly WORSE numerically (+0.0320 AE total, SSIM −0.0151) because synthetic emboldening keeps the regular face's advances while Word uses a real bold face with wider ones, so correctly-bold glyphs drift a little along the line. Three-up crops on `resumes/07`, `labels/06` and `menus/06` each show text Word renders bold that previously rendered regular and now matches Word's weight — the new-ink offset penalty, at ~0.0018 AE per scenario, inside the band the audit treats as noise.
>
> **Known cost, pre-dating this work: synthetic bold overshoots on script and display faces.** Measured on `labels/15`'s 32pt "Cochocib Script Latin Pro", glyphs alone: Word 509 ink, Skia 660 (**+29.7%**). That comes from the long-standing `target − faceWeight ≥ 200` clause, not from the bold-run clause added here — the family name carries no weight suffix, so the target has always been 700 against a 400 face. Mechanical dilation is not a designed bold: a real bold script is redrawn rather than fattened and sits far closer to its regular weight. The crops used to justify the change were all sans-serif text, where the approximation holds; it does not hold for script faces, and no stroke width fixes that.
>
> **Backend gap (history; closed 2026-10-12 by the simulation above):** only Skia synthesised bold. ImageSharp falls back Bold → Regular with no equivalent, so these runs still render at normal weight there. Three stroke-the-fill versions were built and **all reverted 2026-07-22**, differing only in when to fire. Stroke width was calibrated against Skia's ink ratio (bold/regular 1.507 vs 1.465 on 24pt Franklin Gothic Book), so width was never the problem:
>
> | condition | scenarios | net AE | over-applies to |
> |---|---|---|---|
> | `!font.IsBold` | 41 | +0.1127 | already-heavy faces under a Regular style |
> | resolved OS/2 weight < 700 | 38 | +0.1127 | runs drawn with a real bold sibling |
> | both | 33 | +0.0933 | still ~2× Skia |
>
> Skia's own version moves 18 scenarios for +0.0320. Crops showed real over-application rather than the new-ink offset penalty that made Skia's worth keeping — `labels/15`'s script went from too thin to far heavier than Word, `resumes/02`'s display type gained weight Word lacks.
>
> **Weight-aware resolution was not the blocker**, contrary to what this note previously said: ImageSharp already resolves through the *same* `FontResolver` as Skia, and the picked face's OS/2 weight is available on `FontFace.Weight` inside `LoadFace`. Plumbing it through changed the corpus number by nothing. The structural difference is `LoadFace`'s sibling pre-loading — every candidate face joins the shared collection so `PickAvailableStyle` can find the italic variant, so the family often has a real Bold style even when the score-pick was Regular. Skia cannot hit this; an `SKTypeface` is the single picked file. `labels/15`'s delta was +0.0138 under all three conditions, bit-identical. That is not mysterious: the scenario has exactly one qualifying run — 32pt "Cochocib Script Latin Pro", bold, resolved face weight 400, no bold face bundled — and it satisfies all three, so identical output is expected. Skia has emboldened that same run all along (the family name carries no weight suffix, so the target is 700 against a 400 face and the pre-existing "gap ≥ 200" clause fires), which is why landing the Franklin Gothic Book fix changed `labels/15`'s Skia baseline by zero pixels; only `" Book"`-style names were ever missed. **So the ImageSharp over-application there is stroke WEIGHT, not the predicate** — its script rendered thin without synthesis (1836 ink against Word's 2044) and too heavy with it, because the width was calibrated at 24pt while that run is 32pt and Skia's embolden tapers with size (roughly size/24 at 9pt easing to size/32 at 36pt) where the flat divisor does not. A fourth attempt applied Skia's exact taper (1/24 at 9px easing to 1/32 at 36px of the device-space size) and came in at **+0.0952** — marginally worse, because the taper only differs below ~16pt and so only adds weight to small text. Measuring the script glyphs alone (an earlier crop box had spanned the address lines beside them) shows why width was never the lever: Word 509 ink, Skia 660 (+29.7%), ImageSharp unsynthesised 234 (−54.0%), ImageSharp stroked 747 (+46.8%). **Skia is already 30% over Word there.** Detecting "a designed bold exists that we do not bundle" was then investigated and is a dead end from the font file — PANOSE is the obvious signal, but Cochocib Script reports `bFamilyType` 2 (Latin Text), identical to Franklin Gothic Book, with the rest left at generic defaults; nothing in OS/2 says whether a sibling weight exists elsewhere.
>
> **The real finding is that the calibration reference was wrong.** A Word probe of one word in Franklin Gothic Book (no bold face bundled) across sizes, measured against the same document through Skia:
>
> | pt | Word bold adds | Skia synthesis adds |
> |---|---|---|
> | 8 | +48.7% | +54.1% |
> | 12 | +30.7% | +41.2% |
> | 16 | +24.4% | +56.3% |
> | 24 | +19.0% | +46.3% |
> | 32 | +34.5% | +46.3% |
> | 48 | +27.9% | +48.7% |
>
> Word's bold adds **~26%** ink on average; Skia's synthesis adds **~46%** — roughly 1.8× heavy from 16pt up, agreeing only at 8–12pt. Every ImageSharp attempt was calibrated against *Skia's* ratio, so all of them inherited that error. That multi-font calibration was then done — 10 bold-less families spanning text sans, text serif, geometric, display, script and handwriting, at six sizes, ink measured as threshold-free coverage. The overshoot is **size-independent** (Skia/Word ratio 1.58–2.05 with no trend, mean ~1.9), so no taper is warranted and the earlier non-monotonic per-size numbers were noise. The variation is **per-typeface**: Tw Cen MT 1.00, Playfair 1.26, Bahnschrift 1.30, Impact 1.37, Kristen 1.50, Franklin Gothic Book 1.62, Trade Gothic 1.83, Baskerville Old 1.89, Vladimir Script 2.25, Cochocib Script 2.53.
>
> A fifth attempt used the resulting flat `size/59` stroke (Skia is effectively `size/32`) and measured **+0.0698** over 33 scenarios — the best of the five, and per-scenario (+0.0021) essentially Skia's accepted +0.0018. Ink matched Word well: `labels/15`'s script went from −22.5% to **+5.3%**, `resumes/07`'s text from −33.6% to −17.0%. **It was still reverted**, because at that width `resumes/07`'s "Company, location" *does not read as bold* — Word's is unmistakable, the stroked version only marginally heavier than regular. **Matching Word's ink is not the same as matching Word's bold:** a designed bold redraws the letterforms with wider stems and altered proportions, so at ink parity the text still looks unbolded. The trade has no winning side — `size/32` makes text look bold but overshoots scripts, `size/59` matches script ink but fails the case the feature exists for. That ends outline dilation as an approach; anything further needs real weight (bundle the missing bold faces, or instance a variable font's `wght` axis).

> **The HTML export's synthesized bold is the browser's (2026-10-27).** A family with no bold face (Calibri Light) is emboldened by Chromium when the export asks for bold, as by Word. Measured on business/03's 48pt "Report Title" (Title style, `w:b`): a vertical stem is 8% of the em in Word's reference, 9% in the Skia render and 9.4% in the export's screenshot. So the export draws Word's simulated bold slightly heavier, not a different weight, and there is nothing in the export to change short of stroking text itself.

#### Italic `DONE`

Italic style applied to text runs.

- **OOXML**: `w:i`, `w:iCs`
- **Spec**: [Italic](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.italic)
- **Model**: `RunProperties.Italic`
- **Test**: `italic_text/`

> **Synthetic oblique**: an italic run whose family has no italic face (bundled Century Gothic,
> Tenorite, Baskerville Old Face) is sheared right about the baseline instead of rendering
> upright, in every backend. The shear is Word-measured, not conventional: `_probe_synitalic`
> (96pt and 48pt Century Gothic italic, stem edges regressed on both sides, upright control at
> exactly 0.0000) put Word's synthesized slant at **0.1355–0.1371** — size-independent — where
> Skia's stock fake italic is 0.25 and PdfSharp's `mustSimulateItalic` is sin 20° (0.342,
> PDFium-measured), which is why the PDF backend shears its own text matrix
> (`PdfPainter.DrawTracked`) rather than using PdfSharp's simulation. The constant lives in
> `FontHelpers.SyntheticItalicSkew`. A real italic face is never sheared — Word's own Calibri
> italic measures 0.2001 and Morph reproduces it exactly through the face itself.


#### Underline `DONE`

Underline decoration on text, in every `w:u/@w:val` style. `w:u/@w:color` paints the rule in its
own colour (absent or `auto` means the run's text colour) — every backend, plus
`text-decoration-color` / `text-decoration-style: double` in the HTML export. Word resolves
`w:val` and `w:color` apart, each from the nearest of run, character style and paragraph style chain
that declares it (probed over COM, 2026-12-02): a `w:u` with only a colour draws no line of its own but
recolours one a style draws, and `w:val="none"` takes an inherited line off.

- **OOXML**: `w:u` with `w:val` (single, words, double, thick, dotted, dash, dashLong, dotDash, dotDotDash, their heavy forms, wave, wavyHeavy, wavyDouble) and `w:color`
- **Spec**: [Underline](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.underline)
- **Model**: `RunProperties.Underline`, `RunProperties.UnderlineStyle`, `RunProperties.UnderlineColorHex`
- **Render**: `TextDecorations.Collect`, stroked by each painter's `PaintDecorations`
- **Test**: `underline_text/`, `underline_styles/`, `wordart/` (page 9: red single + blue double), `TextDecorationTests`, `UnderlineWithoutValTests`

> **Every style, Word-probed (2026-10-21, `underline_styles` at 48pt and again at 24pt, read from
> the XPS).** Each style is placed against the single underline's band — offset `p` below the
> baseline, thickness `t` — and every law held at both sizes:
>
> | style | Word draws |
> | --- | --- |
> | single, words, light dashes | band `[p, p+t]`; words leaves the spaces bare |
> | double | two `t/2` rules filling `[p/2, p+t]` |
> | thick, every heavy style | band `[p/2, p+t/2]` |
> | wave / wavyHeavy | 2.4pt period, top at `p/2`, 0.06 em crest to trough, stroked 0.24pt / 0.96pt |
> | wavyDouble | two waves at half that, the second 0.54 of a wave lower |
>
> Dashes are **fixed lengths in points**, identical at 24pt and 48pt, patterned from the run's
> start: dotted 1.44/1.44, dash 3.96/1.92, dashLong 7.92/3.96, dotDash 3.0/.96/.96/.96,
> dotDotDash 2.16 then .72 five times; a heavy style keeps its light style's pattern. Morph's
> single underline keeps its own placement (`size * 0.12`, `size / 16` thick), and the other
> styles are placed against it as Word places them against the font's. Before this, every style
> but double drew a single solid rule, and double drew its second rule a full gap below the first.
> A style also now survives a paragraph or character style: the cascade carried only whether there
> was an underline, so a styled dotted underline drew solid.


#### Strikethrough `DONE`

Line through the middle of text, where its font has its strikeout stroke.

- **OOXML**: `w:strike`, `w:dstrike` (double strikethrough)
- **Spec**: [Strikethrough](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.strikethrough)
- **Model**: `RunProperties.Strikethrough`, `RunProperties.DoubleStrikethrough`
- **Layout**: `CanonicalParagraphMeasurer.Strike` (`PlacedRun.Strike`)
- **Render**: `TextDecorations.Collect`
- **Test**: `strikethrough_text/`, `underline_styles/` (page 2), `TextDecorationTests`, `StrikethroughTests`

> **Where the rule is (2026-12-24, 57 lines read off Word 16's XPS).** Its top is the font's `yStrikeoutPosition`
> over the run's baseline and its thickness `yStrikeoutSize`, each to the whole pixel of the 120-dpi grid, of the
> size the text is drawn at (a superscript's smaller one): 10 and 2px for 24pt Arial, 20 and 5 for 48pt Calibri, 29
> and 4 for 48pt Aptos. The line changes nothing: larger text on it, a spacing rule, emphasis marks or a
> phonetic guide leave the rule where it was. It was drawn at 30% of the line's ascent before, and so rose with
> the line. Over small capitals it stays at the place for the run's whole size, as an underline does, and it runs
> on level through characters the run borrows from another font. In a slide or a sheet, not measured, it is still at
> 30% of the ascent.

> **Double strikethrough (Word-probed 2026-10-21, `underline_styles`).** Word draws two rules of the
> strike's own thickness, each one thickness above and below where the single strike's centre is:
> at 48pt Arial the single band is -12.48 / 2.40 and the double's are -14.88 and -10.08; at 24pt
> -6.24 / 1.20 against -7.44 and -5.04. `w:dstrike` is read through the style cascade, where it does not
> toggle as `w:strike` does: the nearest level that declares it decides. Before this it drew as a single strike.


#### All Caps `DONE`

Displays text in uppercase regardless of source case.

- **OOXML**: `w:caps`
- **Spec**: [Caps](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.caps)
- **Model**: `RunProperties.AllCaps`
- **Test**: `all_caps/`

> **Contributors**: Applied during text rendering via `ToUpperInvariant()` transform.


#### Small Caps `DONE`

Displays lowercase letters as smaller uppercase letters while keeping original uppercase letters at full size.

- **OOXML**: `w:smallCaps`
- **Spec**: [SmallCaps](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.smallcaps)
- **Model**: `RunProperties.SmallCaps`
- **Parse**: `w:smallCaps` parsed alongside `w:caps` in both style and inline run-property paths
- **Render**: `SmallCapsExpander` (`Morph/Rendering/SmallCapsExpander.cs`) splits SmallCaps runs at lowercase/non-lowercase boundaries; lowercase segments are uppercased and set at 80% of the run's size rounded to the nearest half point, everything else passes through unchanged. `CanonicalParagraphMeasurer.Flatten` expands a paragraph's runs before measuring, so widths, breaks and every output draw the small capitals; `SourceIndex.Cursor.Drawn` mirrors it. (A small-caps run's text layer copy-pastes as all-caps — inherent to drawing small caps without an OpenType `smcp` feature.)
- **Test**: `small_caps/`, `SmallCapsExpanderTests`, `TextDrawingTests`

> **Contributors — the engine drew no small caps until 2026-11-28.** The expander was called by the per-backend renderers deleted in August 2026 and by nothing after them, so small_caps drew its heading and body in plain mixed case (an engine-flip orphan). The size was then probed off Word's XPS (`_probe_smallcaps`, Calibri): the small capitals' em is 57.65 under 72pt, 38.425 under 48 and 9.6 under 12 — 80% — and 9, 8.4, 7.8 and 7.2 under 11, 10.5, 9.5 and 8.5pt, which is 80% rounded to the nearest half point (9, 8.5, 7.5, 7) drawn on Word's whole 120-dpi pixels; 80% exactly would draw 8.4 and 6.6 for the first and last.

> **AI**: Word's actual scale factor varies (~75–80% depending on font); 80% picked as the visually closest pass-through for the existing test suite. Tab and inline-image runs are intentionally untouched even when SmallCaps is set.


#### Text Color `DONE`

Foreground color of text, either direct RGB or resolved from theme color with transforms.

- **OOXML**: `w:color` with `w:val` (hex RGB) or `w:themeColor` + transforms
- **Spec**: [Color](http://officeopenxml.com/WPtextFormatting.php)
- **Model**: `RunProperties.ColorHex`
- **Test**: `colored_text/`

> **Contributors**: Theme colors resolved in `DocumentParser.ResolveRunColor`, which reads the `w:themeShade` / `w:themeTint` bytes alongside the `w:themeColor` name and hands both to `ThemeColors.ResolveColor`. The transform model itself lives in `ColorTransforms.ApplyTo` — see §8.1.
>
> **The colour cascade** (base → top): docDefaults `w:rPrDefault/w:color` (including a white default — dark-board templates like `menus/07` set `FFFFFF background1` and Word paints fall-through runs white) → style chain (`basedOn` inheritance) → direct `w:rPr`. `w:color w:val="auto"` at any level RESETS the cascade to the automatic colour rather than inheriting (card templates pair a white docDefaults with an auto `Normal`, keeping body text black); inside the style chain that reset travels as `DocumentParser.automaticColorSentinel`, converted at run resolution so it never escapes into the model. The automatic colour is contrast-aware: `ComputeAutomaticRunColor` yields white when the page `w:background` is dark (BT.601 brightness < 128, `brochures/03`'s navy), otherwise null (renderers default to black).


#### Text Background / Highlight `DONE`

Background shading behind text runs.

- **OOXML**: `w:highlight`, `w:shd`
- **Spec**: [Highlight](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.highlight)
- **Model**: `RunProperties.BackgroundColorHex`

> **Contributors**: Rendered as a filled rectangle spanning ascent + descent height behind the text fragment, in all three backends — `TextRenderer` draws it per fragment in Skia and ImageSharp, `PdfTextEngine.DrawItem` per line item in PDF. The PDF backend drew only the PARAGRAPH-level band for a long time and dropped every run highlight; the run-level fill is a separate call and has to sit before the glyphs. Word's box is a little tighter than the full ascent-to-descent span (~10% less ink on `wordart` p10), so the colours match exactly while the bars run slightly tall.


#### Character Spacing `DONE`

Additional spacing between characters (positive or negative), measured in points.

- **OOXML**: `w:spacing` within `w:rPr` (in twentieths of a point)
- **Spec**: [Spacing](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.spacingmark)
- **Model**: `RunProperties.CharacterSpacingPoints`
- **Test**: Spec test: `CharacterSpacingTests`

> **Contributors — drawn as whole pixels (`_probe_track`, 2026-11-28).** Word draws a glyph's tracking as its own amount rounded to whole pixels of its 120-dpi grid, half away from zero, read off its XPS at Century Gothic 10pt: 0.1 and 0.2pt add nothing, 0.3pt (half a pixel) adds 1px to every glyph, as do 0.4, 0.5 and 0.7pt, 1pt adds 2px and 2pt 3px, and -0.3pt takes 1px away. A line that draws wider than its measure then gives the excess back out of its spaces, as any line Word draws wide does. `CanonicalParagraphMeasurer.DrawAtWordPixels` adds it so to the pen; added unrounded, agendas-minutes/07's 0.3pt body text stopped up to 56px short of the margin Word's lines reach (`TextDrawingTests`). The probe's document declares no compatibility mode (12), as agendas-minutes/07 does; the same document declaring mode 15 draws every glyph's tracking alike (`_probe_track15`). Over the corpus 84 pages moved closer to Word and 9 further, the furthest brochures/02's tracked heading (-0.006 SSIM), which now draws a little narrower than Word's. A run stretched by `w:w` keeps it unrounded.

> **Contributors**: Applied per-character in both measurement AND drawing: fragments are allocated natural + spacing×length, and tracked fragments draw per-glyph (`TextRenderer.DrawFragmentText` in Skia/ImageSharp, `PdfTextEngine.DrawTrackedString`) so each character advances by its own width plus the tracking — drawn extent equals allocated width. Drawing tracked text untracked is how spacing surplus used to pile into word gaps (doubled gaps) and negative tracking swallowed spaces entirely ("Sheetal Parmar" → "SheetalParmar"). The untracked path is a single DrawText/DrawString call, byte-identical to before. Spaces are tracked too — Word widens/narrows every character's advance, spaces included (the PDF layout adds spacing to its pending-space accumulator for that reason).


#### Superscript `DONE`

Raises text above the baseline, typically at a smaller font size.

- **OOXML**: `w:vertAlign` with `w:val="superscript"`
- **Spec**: [VerticalTextAlignment](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.verticaltextalignment)
- **Model**: `RunProperties.VerticalAlignment = VerticalAlignment.Superscript`
- **Test**: `subscript_superscript/`

> **Contributors — XPS-read (2026-09-05, `_probe_subsup` / `_probe_subsup2`: Calibri 12–96pt, Times New Roman, Arial, Verdana, Georgia, Segoe UI, Cambria).** Word draws a superscript at 65% of the run size (12 → 7.8, 96 → 62.4; Cambria alone at 60%), never the 58% LibreOffice convention the backends used, and raises it a third of the run size: Times, Arial and Verdana read exactly 0.35 × size, Calibri 0.333 from 24pt up, Segoe UI 0.369, Cambria 0.381 — a per-face term no OS/2 metric fits (Georgia alone sits on its OS/2 `ySuperscriptYOffset`). `VerticalRunPosition` carries the rule; the measurer measures the run at the reduced size and puts the shift on `PlacedRun.BaselineShift`, which every painter subtracts from the line baseline. Before this the runs measured full-size, drew at 58%, and sat ON the baseline.


#### Subscript `DONE`

Lowers text below the baseline, typically at a smaller font size.

- **OOXML**: `w:vertAlign` with `w:val="subscript"`
- **Spec**: [VerticalTextAlignment](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.verticaltextalignment)
- **Model**: `RunProperties.VerticalAlignment = VerticalAlignment.Subscript`
- **Test**: `subscript_superscript/`

> **Contributors**: the same 65% size, lowered by 35% of the full-size descent — the reduced glyph's descent bottom stays on the full one (1 − 0.65): Calibri 0.094 × size against its 0.269 descent, Times 0.075 against 0.216, Segoe UI 0.088 against 0.251, each within a pixel of the XPS (`VerticalRunPosition.BaselineShiftPoints`).


#### Character Scale `DONE`

Characters stretched or condensed horizontally, as a percent of their width.

- **OOXML**: `w:w` within `w:rPr` (1-600)
- **Spec**: [CharacterScale](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.characterscale)
- **Model**: `RunProperties.CharacterScalePercent`
- **Layout**: the measurer's width scale per run (`CanonicalParagraphMeasurer.WidthScale`); every painter draws each glyph under the scale Word draws it at (`DrawnScale`), where Word's pen stands (`PlacedRun.GlyphX`)
- **Test**: `character_scale/`, `CharacterScaleTests`, `DrawnLineTests`

> **Word-probed (2026-10-21, `character_scale`, XPS).** Word draws a scaled run under a pure
> horizontal scale matrix about its origin (`0.5,0,0,1` at 50%, `3,0,0,1` at 300%): outlines and
> advances scale together, heights and line heights do not, and lines break where the scaled widths
> say. 66% draws at 0.659, the em rounded onto Word's pixel grid; the layout takes the declared
> percent. Read through the style cascade like `w:spacing`. Not read before.
>
> **What the scale comes to, and what stands in it (Word 16, XPS-read 2026-12-28, 14,877 letters in
> stretched lines, modes 12 and 15).** The scale is a whole number of pixels over the
> face's average width: `max(1, floor(average * percent / 100)) / average`, where `average` is the
> face's `xAvgCharWidth` at the drawn em, rounded to a pixel. A glyph is its hinted width times that,
> rounded up from 30/64 of a pixel; its kern and its tracking are added unstretched. For breaking
> lines, a glyph is `floor(advance * percent / 100)` in the font's units. The pen that draws the line
> is that of unstretched text (Kerning, below), and stretched text is where its last rule shows: a
> letter that the one after it would leave more than 5.5px behind is a pixel wider. All but 47 of the
> letters stand on Word's pixel; about one space in fifteen is a pixel off. Until then a stretched run
> spread its glyphs evenly over its width, at the size as written.


#### Kerning `DONE`

Adjusts spacing between specific character pairs for visual balance. Applied at LAYOUT
(2026-08-19): the engine measures kerned advances, so wrap points, segment positions and
pagination match Word's kerned text.

- **OOXML**: `w:kern` (minimum font size threshold for kerning, in half-points)
- **Model**: `RunProperties.KerningMinFontSizePoints`; pair values via `FontMetrics.KernPairs` (`PairKerning`): the PairPos lookups of the script's `kern` feature in GPOS (formats 1/2, extension lookups, first glyph's xAdvance), and the old `kern` table where the script has no such feature. `RunProperties.HasTypographicFeatures` marks a run the `kern` table does not kern (below)
- **Parse**: `w:kern` cascades like any other run property and is resolved the same way: the document default (`DocumentParser.ResolveDocDefaultKerningMinPoints`), then the table style, then the paragraph style with its `basedOn` chain, then the character style, then the run's own `w:rPr` (`ExtractStyleRunProperties`, `ParseRunProperties`, `DeclaredRunProperties.KerningMinFontSizePoints`). A rung that declares it wins outright, `w:val="0"` included, and the size test is against the resolved threshold. Word-probed twice. The `_probe_kern_*` fixtures settled the bottom rung: a document with NO docDefaults kerns by default (built-in Normal), docDefaults WITHOUT `w:kern` disable it, a docDefaults `w:kern` sets the threshold. `_probe_kerncascade` (2026-10-02) settled the rest: 52 cases over three packages in compatibility modes 12 and 15, each a run of `ToToToToToToToToToTo` read off the XPS against directly formatted references (a kerned T advances 19px at 28pt Calibri, an unkerned one 23), every one as the ladder predicts — among them a style with a 40pt threshold kerning its 48pt text and not its 24pt text, a table style that declares nothing but `w:rPr` (recorded for its run properties since the same day), and a package with no docDefaults kerning on every rung, a style with no `basedOn` included. Until then only docDefaults and the run's own `w:rPr` were read, and a run with no `w:rPr` in a paragraph whose style is defined got no threshold at all, so most body text measured unkerned. Of the 335 Word fixtures 26 kern from docDefaults, 6 from their Normal style alone, 68 only on other styles, and 5 carry a Normal that overrides docDefaults: three switch kerning off, two raise the threshold to 12pt.
- **Render**: `CanonicalTextMeasurer.LinearPixels` adds the pair adjustments in design units and scales them with the advances — linear, which is how Word's LAYOUT takes them (probed 2026-10-02: a kerned sentence wraps at `ceil` of exactly that width, and ten `To` set solid make autofit columns of 185.2, 169.2 and 154.2px at 12, 11 and 10pt Calibri, against 185.2, 169.7 and 154.3). A pair that straddles a space counts like any other: twenty `A` a space apart in 12pt Arial, whose `A`+space and space+`A` pairs are −113 units each, make a 331.4px column against 372.4px unkerned (`_probe_spacekern`; Times New Roman and Avenir Next LT Pro agree on the repeated-letter texts), so `CanonicalParagraphMeasurer.Flatten` carries the kern between the words and spaces it measures separately (`CanonicalTextMeasurer.PixelsBetween`). How Word DRAWS a kerned pair is a different rule and is not modelled: the kern snaps to 1/16 px on the 120-dpi grid and the pair's first glyph then rounds to a whole pixel (measured across six Calibri pairs at three sizes; 24pt `Ta` draws T at 17.000px from an unkerned 20.042). That rule stood in the measurer from 2026-08-19 until 2026-10-02 and put the 11 and 10pt columns above at 166.7 and 157.9, and an Aptos line of 22 kerned pairs 4.3px narrow. Painter ink is kerned on every backend, and only where the run's resolved threshold says so: ImageSharp's shaper kerns what it draws (`TextShaping.ResolveKerningMode` asks `KerningEnabled`; until 2026-10-03 it kerned every run, a threshold of zero included, and honouring the threshold moved 210 of ImageSharp's 597 Word pages closer against 20 further, −0.37 summed AE), and Skia and PDF, whose text calls take no pair adjustment, draw a kerned run as stretches split where a pair adjusts, each at the backend's own advances plus the kern the layout gave its first glyph (`CanonicalTextMeasurer.KernShiftsPoints` / `KernSegmentEnd`, at the face and size the run was measured with, a superscript's reduced size included) — so the run's ink ends where its measured width says and the next run on the line starts clear of it (wedding/03's 30pt title, whose "!" had started 6px inside the first run's ink). Landed 2026-10-03 at a flat aggregate (Skia −0.013 / PDF +0.007 summed AE over 597 pages, no page count moved): the pages that moved away are body text, where Word's whole-pixel drawn advances run wider than linear (`src/todo.md` #43) and kerned ink makes the line narrower still.
- **Test**: `KerningCascadeTests` (the probe's three packages, case for case), `CanonicalMetricsTests.Kerning_adds_the_pair_adjustments_linearly`, `CanonicalParagraphMeasurerTests.Kerning_reaches_across_a_space`, `PairKerningTests` (which pairs, face by face), `TypographicFeatureKerningTests`

> **AI**: The kern lookup is glyph-pair based and deliberately shaping-free — no contextual lookups. In `CanonicalParagraphMeasurer`, `KerningEnabled` is the per-run gate and `Kerning` the pairs a run takes in a font.
>
> **Contributors — which pairs Word takes (2026-12-24, `PairKerning`).** Measured over COM in Word 16, ten or so pairs of 24pt with `w:kern` off and on, against sums over the fonts' own tables; every one is within the 0.6pt pixel Word draws on.
>
> - The text's script picks the GPOS lookups: that script's, else the default one's. Aptos keeps a lookup for each of Latin, Greek and Cyrillic, and ten `У.` move by −27.6pt, ten `Ρ.` by −34.2pt. Calibri's −160 for `",` is among its Hebrew pairs, and Word moves Latin text by nothing for it.
> - In a lookup the first subtable that has the pair answers, zero included: Bahnschrift's exact pairs give 0 for `PY`, `KW` and `SJ`, whose classes after them give 60, 40 and −40, and Word moves them by nothing. The lookups add up: Segoe Script's `0,` is −246 and −123.
> - A script with no `kern` feature in GPOS is kerned by the `kern` table: Garamond (ten `AV` −48.6pt), Rockwell (−27.6), Gill Sans MT, Franklin Gothic Book and Medium, Arial Narrow and Tahoma, whose GPOS kerns Arabic alone. One with the feature is not: Segoe UI's table has 27 units for `At`, and Word moves it by none.
> - A `kern` subtable longer than 32,767 bytes is passed over: Segoe UI Italic's (5,739 pairs) moves nothing, and Segoe UI Semibold Italic's (5,209, 31,268 bytes) does.
> - In compatibility mode 15 a run that asks for any typographic feature takes GPOS alone: `w14:ligatures` other than `none`, `w14:numForm`, `w14:numSpacing`, `w14:stylisticSets` or `w14:cntxtAlts`, each resolved down the style ladder by itself (document defaults, table, paragraph and character style, run). Eight `AV` of Garamond are 259.8pt wide with any of them and 221.4pt with none, in modes 12 and 14 always 221.4pt, and Calibri, whose GPOS kerns, 204.0pt throughout. New templates declare `w14:ligatures` in their document defaults, so brochures/02, labels/09 and letters/06, set in Franklin Gothic, Tahoma and the like, are not kerned. Tracked text has no ligatures, and asking for them alone in it asks for nothing: with `w:spacing` of 1pt the same eight `AV` are 237.6pt wide with `standard` or `all`, 16pt of tracking on the kerned 221.4, and 276.0pt with old-style figures. brochures/02's title is tracked by −0.5pt, and is kerned.
>
> Two corpus documents moved, both toward Word: business-plans/12's first page (Microsoft YaHei; AE 0.4902 → 0.4892, SSIM 0.9264 → 0.9299) and resumes/10's titles (Gill Sans MT; SSIM +0.0002 on each of three pages).

> **Contributors — a line is DRAWN at Word's whole pixels (2026-10-31, todo #43).** Word breaks a line on the linear advances above, but draws each glyph a whole pixel of its 120-dpi grid wide, at the em rounded to a whole pixel: `round(units x ppem x 64 / upm)` in 26.6, rounded up from 30/64px where the face is not hinted (below), a glyph of the bold simulation a pixel more. A run that kerns draws each pair's kern too (below). Its pen falls behind the linear position inside a word, is brought up at a space once it trails by more than 0.6px, and is never pulled back, and a line that would overrun its measure has its spaces narrowed. `CanonicalParagraphMeasurer.DrawAtWordPixels` runs that pen over each laid-out line and draws every run as wide as it takes, its glyphs spread evenly across that width (`CharacterSpacingPoints`, which only the painters read), never past the room the line has left; line breaks are untouched. Justified and squeezed lines are drawn as laid out (as were, until 2026-12-28, lines with a tab, a leader or an inline picture), as is a run whose face stands in for one that is not here (`FontResolver.Covers`), since the stand-in's pixels are not the missing face's. multiple_pages' full lines end at x=1123 where Word's end at 1124 (1092 before), paragraph_spacing's within 2px; across the corpus 758 scenario/backend pairs moved toward Word and 215 away, SSIM up 10.19 in sum, with no page count changed. The bold simulation's own widening (`WidenEmboldened`) folded into it. The glyph RENDER size followed on 2026-11-08 (below).
>
> **Contributors — a kerning run is DRAWN with its kerns, and a space catches the pen up past 0.6px (2026-11-08).** Read off Word's XPS: `_probe_kerndraw_c12` / `_c15` (short left-aligned lines of kerned pairs in Aptos and Calibri at 10, 11, 12, 24 and 48pt, in packages with no styles part, which Word's built-in Normal kerns) and four corpus templates that do not kern (letters/13, resumes/06, newsletters/04, business/03). In compatibility modes 12 and 14 a run that kerns draws each glyph at its whole pixel plus the kern with the glyph after it, rounded to a whole pixel at the unrounded em — every one of 1360 Aptos and 1364 Calibri advances, where the whole pixel alone gets 73-90%; Aptos's `re` at 12pt (−0.27px) draws 7px, so the kern is not snapped to 1/16px first. In mode 15 the kern joins the advance before its rounding where the font's OpenType tables set the run (below), and is a whole pixel of its own where a `kern` table does. A run that does not kern draws the plain pixel (99-100% of the templates' glyphs). At a space the pen goes to `floor(linear + 0.4)` when that is ahead of it, the linear position being the one the line was laid out on: 537 of 544 spaces in the probe and 90-100% in the templates, where catching up to the exact linear position left the pen 0.23-0.28px off on average. `DrawAtWordPixels` had caught up to the unkerned position at every space and left the kern out of the pixels, so a 12pt Aptos style-less document drew its words 1-2px right of Word's: 64% of word starts stood within 1px of Word's across the 147 style-less fixtures, 82% now, and those 215 pages scored SSIM 0.9726 → 0.9746 (corpus 0.9450 → 0.9457, 47 pages closer and 19 further, no page count changed).
>
> **Contributors — a hinted face is drawn at its hinted widths (2026-11-29 in mode 15, 2026-12-28 in every mode, `NaturalWidths`, `NaturalWidthTests`).** Word draws each glyph at the width GDI gives for `CLEARTYPE_NATURAL_QUALITY` (DirectWrite's GDI-natural measuring), not at its linear advance rounded to the pixel. For Aptos, Garamond, Gill Sans MT or Tw Cen MT the two agree, which is why the Aptos and Calibri probes above could never separate them; a face whose hinting moves its advances differs on a share of its glyphs at 8 to 16pt: Century Gothic 5.4%, Times New Roman 5.3%, Arial 4.0%, Georgia 1.2%, Calibri 0.8%. At 17ppem Century Gothic's i draws 4px and its l 3, though both are 410 units (3.40px), and its v 10 where 9.42 rounds to 9. Read off Word's own XPS exported over COM and GDI's widths asked over ctypes: of the glyphs where the two differ, Word drew the hinted width 91 of 91 times in agendas-minutes/08 and 92 of 109 in resumes/13, the rounded advance 0 and 17 times; GDI's compatible widths (quality 5, the font's `hdmx`) lose in every mode. Modes 12 and 14 draw the same widths: of the glyphs whose hinted width is not the rounded one, in the 78 bundled faces that have any at 8 to 14pt, Word drew the hinted width for 2,923 of 2,924 in each of modes 12, 14 and 15 (2026-12-28); a first reading, off nine glyphs of agendas-minutes/05, had given mode 12 the rounding rule. A face whose `gasp` table does not ask for grid fitting is not hinted: it draws its linear advance, rounded up from 30/64 of a pixel (692 of 692 glyphs of 15 faces). `scripts/word-natural-widths/build.py` asks DirectWrite for every bundled face, from its own file (keyed by `head.checkSumAdjustment`), at 6 to 100ppem, Latin text only, where the face's `gasp` asks for grid fitting, and writes the pixels to add to the rounded advance (`Fonts/NaturalWidths.txt.gz`); `DrawAtWordPixels` adds them. Lines that ended 6 to 13px short of Word's with their left edges on Word's now end on them: cover-letters/16 +0.050, newsletters/09 +0.034 to +0.038 on its four pages, resumes/08 +0.035, agendas-minutes/08 +0.026 (87 pages closer, 13 further, none by more than 0.007). **Not every run is drawn so (2026-12-24, `CanonicalParagraphMeasurer.IsDrawnAtHintedWidths`).** One that Word sets by the font's OpenType tables, because it asks for a typographic feature (whatever comes of it) or because GPOS kerns it, is drawn at the plain advance rounded to the pixel, straight from the font's units rather than by way of 64ths: Century Gothic's 10pt i is 4px and 3 where the run asks, Verdana's 9pt g 10px and 9 where it kerns, and its h (9.492px) 10 and 9. A run kerned by a `kern` table keeps the hinted widths (Rockwell, Franklin Gothic Book, Tahoma), as does every run of the bold simulation (Franklin Gothic Demi's 12pt s is 10px, 9 where it asks, and 11 when bold, asking or not). In modes 12 and 14 the widths are the same in every case. **A fresh export needs the Print Spooler stopped.** With the spooler running and a printer such as Microsoft Print to PDF available, Word draws on the printer's 600-dpi grid: business-plans/05's Baskerville Old Face at an em of 12.96pt for 13pt, and agendas-minutes/01's Century Gothic at 9.96pt, both at whole 600-dpi pixels. With it stopped, Word draws both on the 120-dpi grid, and reproduces their references pixel for pixel (checked 2026-12-17). Word's drawing had not changed since the references were made; the spooler had. The corpus and Morph's models assume the 120-dpi grid, so stop the spooler before taking a drawing rule from a fresh export (Excel, by contrast, needs it running).

> **Contributors — every glyph is DRAWN where Word's pen stands (2026-11-08, `PlacedRun.GlyphX`, `DrawnPenTests`).** `DrawAtWordPixels` had drawn each run as wide as Word's pen takes it but spread that width evenly over the run's glyphs, and the pen does not run evenly: on multiple_pages' first line Word's stands 0.7px behind the linear position at the first space and 9px ahead at the end, so the words in the middle of a one-run line stood 2-3px off. It now records where the pen stands at each character (points from the run's start, kerning, tracking and the bold simulation in it), carried through `LaidOutRun` to `PlacedRun.GlyphX`, and all four painters draw each cluster there (Skia, ImageSharp and SVG at that x, PDF as glyph advances that land on it), and decorations measure a word's extent off it (`PlacedRun.PrefixWidth`). `DrawnPenTests` holds every one of the 84 glyphs of multiple_pages' first line to the pixel Word's XPS draws it at. A line that would overrun its measure gives the excess back (the pen's rules, below). Rendered on the host, multiple_pages' word starts within 1px of Word's went 84% → 99% and the `_probe_kerndraw_*` lines' 94% → 97-98%. Corpus: Skia SSIM 0.9457 → 0.9506, ImageSharp 0.9457 → 0.9526, 223 pages closer and 12 further, the style-less fixtures 0.9746 → 0.9773, no page count changed; the most improved were business-plans/12 (page 8 error 0.126 → 0.108) and long_paragraph, the most worsened list_marker_suffix by 0.0017.
>
> **Contributors — glyphs are DRAWN at Word's em, rounded to a whole pixel (2026-11-08, `CanonicalTextMeasurer.DrawnEmPoints`, `PlacedRun.GlyphFont`).** Word's XPS declares each run's em at a whole number of pixels of its 120-dpi grid: 10pt at 10.2, 11pt at 10.8, 13pt at 13.2, 14pt at 13.8, 16pt at 16.2, 20pt at 19.8, 22pt at 22.2, 4pt at 4.2, 9 and 12pt as written (the `_probe_kerndraw_*` fixtures and four corpus templates); from 22pt up it adds a further 0.025pt (24pt at 24.025, 60pt at 60.05). Read again on 2026-12-28 at every half point, the em is `ppem x 0.6 + 0.025 x ((ppem + 29) / 55)` points, the division a whole number: 16pt at 16.225, 20pt at 19.825, 48pt at 48.025; that is what is drawn since. A run drawn at Word's pen (`GlyphX`) now makes its font at that size in all four painters; where each glyph stands, the decorations and the bold simulation's stroke keep the size as written, and the line is laid out on it. The size had been tried on 2026-11-01 and reverted (310 pages worse, 200 better, SSIM −1.22 in all), because the painters then advanced glyphs by their own widths and a smaller glyph moved every glyph after it; drawn at `GlyphX` it moves none. Corpus effect: a wash — Skia SSIM 0.9506 → 0.9505 and ImageSharp 0.9526 → 0.9525, the error metric unchanged, 16 pages closer and 28 further, none by more than 0.0022 (labels/15 the most improved, labels/11 the most worsened). The difference is at most half a pixel of em at 120 dpi, under half a pixel of cap height at 150, which the comparison does not resolve, and smaller glyphs lay down less ink on references that already carry about 18% more than Morph (`docs/fidelity-audit.md`). It is kept because these are the sizes Word draws at.
>
> **Contributors — how Word's pen goes along a line (2026-12-28, `CanonicalParagraphMeasurer.Pen.cs`, `DrawnLineTests`).** Read off Word 16's XPS in Arial, Calibri, Times New Roman, Verdana, Century Gothic and others, at 8 to 48pt, in compatibility modes 12, 14 and 15, which agree. `DrawnLines.txt` holds the pixel of every glyph of 55 such paragraphs in modes 12 and 15, and the tests hold Morph to them. These rules take the place of what the entries above say of the pen at a space and at the end of a line.
>
> - Each glyph is its whole pixels wide, and a letter is widened where it would end more than 5.5px short of where the line was laid out to have it, and by one pixel more where the letter after it would. Below 5.45 and above 5.55 the fit is worse.
> - A space ends no further left than the pixel nearest its linear place (times 2559/2560).
> - A line drawn wider than its room gives the excess back from its end: a space goes back to the nearest pixel by at most two fifths of its width, a letter only to 3px past it, a space right after a letter that gave only to 2px past it, and what is still over comes out of the last letters but one, a pixel each.
> - Text before a right, centre or decimal tab, and a stretch of nothing but Latin faces of one width, is held closer: every glyph ends within 1.5px of its linear place, and the last on the nearest pixel.
> - Text after a tab to a left or default stop starts on the pixel nearest the stop. A right stop ends its text there by the width it is DRAWN at, a centre stop has half that before it, rounded down, and a decimal one what is drawn before the point; none starts its text left of the pen. Text before a left stop is narrowed to end at it.
> - A picture in the line stands where it was laid out, on no whole pixel, and moves the pen by its width less what is over a pixel.
> - Text in a table cell starts on the pixel nearest its place.
>
> With it the summed difference from Word's 574 pages fell by 6% on Skia and 7% on ImageSharp: of 334 pages changed on Skia 298 came nearer and 20 went further off, newsletters/09's, business-plans/12's and menus/06's the most improved, and no page count changed.
>
> **Ligatures are measured too (2026-10-30).** Word's layout takes a standard ligature's own advance, and only in compatibility mode 15. Which runs have them is under Ligatures below. `_probe_liga` stepped a measure 1pt at a time under twenty 24pt Calibri `f`s and " xx": in mode 15 the " xx" first fits at 165pt with `standard` or with nothing declared on the run (its document defaults, as was found on 2026-12-24, asked for them) and at 169pt with `none` or `contextual` alone, ten `ff` ligatures (1195 units against two 625-unit `f`s) making the difference; in modes 12 and 14 every value fits at 169pt and draws the letters. The parser resolves this into `RunProperties.Ligatures` (None below mode 15, where nothing asks for them, and for every non-Word input), and `CanonicalTextMeasurer.LinearPixels` substitutes before it adds advances and kerns. Morph's wraps match Word's in all eight blocks of the probe. Until 2026-12-24 the ligature was measured alone: Skia and PDF drew its letters. Every painter draws its glyph since (OpenType Numeric / Stylistic Variants, below).


> **Word squeezes what it draws, not what it breaks (2026-10-02).** A line's last word wraps where the line's LINEAR width passes the measure (`docs/layout-engine.md`, "The crux"). Word then draws the line with whole-pixel glyph advances. Where those sum to less than the linear width a space brings the pen back up to its linear position; where they sum to more — 12pt Calibri draws 784px for a kerned sentence whose linear width is 754.4 — the line would overrun, and Word narrows its inter-word spaces until the drawing fits. XPS-read on one 12pt Calibri sentence with its right indent stepped a pixel at a time: at 755px, the narrowest measure it fits, its eighteen spaces draw at 3 and 4px (`433334434334433433`); at 793px they are all 5px. From 2026-08-30 that was read as a breaking rule — "Word compresses spaces rather than wrap" — and implemented as a wedge in the measurer, on top of the per-glyph sidecar widths; on linear widths those lines simply fit, and the wedge went with the sidecars on 2026-10-02 (resumes/16, whose second page it had been added to remove, keeps its one page without it). The drawing itself is `DrawAtWordPixels`' (above). The one case where Word BREAKS tighter than linear is justified text in compatibility mode 15, which is under Justified Alignment below.
>
> **The fit test is on the unrounded width (2026-10-11).** A word stays on its line while the line's linear width, not rounded onto the pixel grid, is within the measure (`CanonicalParagraphMeasurer.LinearPoints`). The 2026-10-02 probe's thresholds all sit at `ceil(width)`, and the sixteen mode 12 thresholds of `_probe_just12` repeat it. Until then the test rounded the pen to the nearest pixel and kept a line that ran up to half a pixel over. An autofit column reads the same unrounded width (`WrapLine.LinearWidth`), so text still fits the column sized from it. business-plans/03's title and wedding/04's first checklist item wrap as Word wraps them for it.

#### Ligatures `DONE`

Combines specific character sequences (fi, fl, ff, etc.) into single glyphs.

- **OOXML**: `w14:ligatures` (Word 2010+ extension)
- **Model**: `LigatureMode` flags (`Standard`, `Contextual`, `Historical`, `Discretional`); `RunProperties.Ligatures` (default `None`)
- **Parse**: `DeclaredTypography` reads `w14:ligatures` on each rung of the style ladder and maps its value to the flags; `DocumentParser.LigaturesOf` lays the rungs over the document defaults
- **Render**: one glyph, the font's own, in every painter: how is under OpenType Numeric / Stylistic Variants below, with the figures and sets that are drawn the same way.
- **Test**: `LigatureLadderTests`, `GlyphFeatureTests`

> **Contributors — ligatures come down the style ladder, and a run nothing asks them for has none (2026-12-24, Word 16).** Twenty 24pt Calibri `f`s in 26 runs, each under document defaults that do not name `w14:ligatures`, that say `standardContextual` and that say `none`, in modes 15 and 14, kerned and not: 139.8pt as ten ligatures and 146.4 as letters (138.0 and 142.2 kerned). The document defaults, the table, paragraph and character styles and the run each decide it over the one before, `none` included. Only a value holding `standard`, or `all`, sets them: `contextual`, `historical` and `discretional` alone take back what a style asked for. With nothing said anywhere there are none, as in a package with no styles part, and in mode 14 there are none whatever is said. Until then a run's own `w:rPr` was read and nothing else, and one that said nothing was taken to have them, since the 2026-10-30 probe had been made from a package whose document defaults ask for them, as newer templates' do. Of the corpus's 131 documents in mode 15, 104 say nothing in their defaults and had ligatures measured in every run with a `w:rPr`; the 27 that ask for them there were missing them in every run without one.
>
> **Contributors — which feature each kind is (2026-12-24, Word 16, glyph ids off its XPS).** Standard is the font's `liga`, contextual `clig`, discretional `dlig` and historical `hlig` alone: Palatino Linotype's `st` and `ct` join and its s stays round, though its `hist` has the long one. The kinds add up, and `all` is the four of them.
>
> - Tracked text has no ligature of any kind: `w:spacing` of 0.05pt or of −0.05pt takes them away as 1pt does. Text stretched by `w:w` keeps them.
> - A run set in a face that is not there takes the ligatures of the face Word sets it in.
> - Letters of one look join across the end of a run; letters of another colour, or one bold, do not.


#### Hidden Text `DONE`

Runs marked as hidden. Hidden runs are dropped at parse time so they don't enter measurement or rendering. `w:webHidden` is intentionally ignored because Morph renders for print/image where the runs should remain visible. `w:specVanish` does not hide a run either: ECMA-376 reserves it for the paragraph mark of a style separator, and Word and LibreOffice show text runs that carry it. The style separator itself (a paragraph mark with `w:vanish` and `w:specVanish`, which Word joins to the next paragraph on one line) is not implemented: the two paragraphs lay out separately. Nor is a hidden paragraph mark on its own: a paragraph whose words and mark are all hidden, which Word leaves out, keeps an empty line.

- **OOXML**: `w:vanish`, `w:specVanish`, `w:webHidden`
- **Spec**: [Vanish](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.vanish)
- **Model**: `RunProperties.Hidden`
- **Parse**: `DocumentParser.ParseRunProperties` reads `w:vanish` on the run, in its character, paragraph and table styles and in the document defaults, combined as every toggle is (Style Inheritance & Cascading); `ParseRun` short-circuits and emits no `Run` records when `Hidden` is true. `w:specVanish` and `w:webHidden` are parsed-and-discarded.
- **Test**: `RunEffectsTests.Vanish_DropsRun_FromParsedParagraph`, `SpecVanish_WithoutVanish_KeepsRun`, `SpecVanish_WithVanish_DropsRun`, `StyleLevelTests`


#### Emboss `DONE`

3D emboss text effect (raised appearance). Approximated by painting a light-grey companion glyph one device pixel down-and-right of the main glyph, so the text reads as raised on a white background.

- **OOXML**: `w:emboss`
- **Spec**: [Emboss](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.emboss)
- **Model**: `RunProperties.Emboss`
- **Render**: companion glyph painted before the main fill in both `Morph.Skia/Rendering/TextRenderer.cs` and `Morph.ImageSharp/Rendering/TextRenderer.cs`


#### Imprint (Engrave) `DONE`

Engraved text effect (inverse of emboss — recessed appearance). Approximated by painting a medium-grey companion glyph one pixel up-and-left of the main glyph.

- **OOXML**: `w:imprint`
- **Spec**: [Imprint](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.imprint)
- **Model**: `RunProperties.Imprint`



> **Emboss and imprint are three copies of each glyph (2026-10-28, `TextRelief`).** Word draws a grey (#999999) copy where the text would stand, the text in its own colour one step of 1.2pt off on both axes, and a black copy two steps off — up and left for emboss, down and right for imprint. `_probe_emboss` (Arial at 12, 36 and 72pt) read the steps at 1.2pt at every size off the XPS. The fragmenter expands such a run into the three placed runs (`Fragmenter.MapRuns`), so every painter draws them; the copies are `PlacedRun.InkOnly`, which the text layer, the source index and the edit map skip. The HTML export still writes the text flat.

#### Outline Text `DONE`

Stroke-only text (hollow glyphs, no fill). Distinct from `w14:textOutline`, which adds a stroke *around* filled text — `w:outline` replaces the fill with a stroke.

- **OOXML**: `w:outline`
- **Spec**: [Outline](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.outline)
- **Model**: `RunProperties.OutlineOnly`
- **Render**: `TextEffectGeometry.DrawnOutline` gives every painter the line to stroke the glyph outlines with, in the text's colour, and says to leave the fill out; the HTML export writes `-webkit-text-stroke` with a transparent fill
- **Test**: `TextEffectPainterTests`, `HtmlRunPropertyExportTests`

> **Word-probed (2026-12-27, Arial at 12 to 96pt, off the XPS).** The line is 0.6pt thick at every size, one pixel of Word's 120-dpi grid. A run that has a `w14:textOutline` or a gradient too is drawn filled, with that outline over it. No painter drew hollow text between the engine flip and 2026-12-27; it came out solid.


#### Animated Text Effect `DONE`

Word's animated run effects (`blinkBackground`, `sparkle`, `lights`, `marchingAnts`, etc.). Animation has no static-image equivalent, so the run renders as plain text.

- **OOXML**: `w:effect` with `w:val`
- **Spec**: [TextEffect](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.texteffect)
- **Render**: parsed-and-discarded — text underneath renders normally


#### Run Border `DONE`

Border drawn around an individual run (per-run rectangle, not paragraph-level). It reserves space in the LINE: the declared stack plus `w:space` above and below the font's line box, so a bordered line is taller and its baseline lower than a plain one.

- **OOXML**: `w:bdr` within `w:rPr`
- **Spec**: [Border](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.border)
- **Model**: `RunProperties.Border` (a `BorderEdge`, its `w:space` on `BorderEdge.SpacePoints`)
- **Layout**: `CanonicalParagraphMeasurer.RunBorderPad` grows the line by twice the tallest run's `BorderStroke.RunBorderReserve` (declared stack + space) and drops the baseline by it, in both the height-only and the placement paths
- **Render**: each painter strokes the box `BorderStroke.RunBorderBox` returns — inner faces the floored `w:space` outside the font's line box, the stack growing outward — through `CellBorders.Uniform` and the shared `BorderStroke` recipe, so a run border gets the same styles and dashes as any other edge without per-backend stroke code
- **Test**: `RunEffectsTests.RunBorder_ParsesColorAndWidth`, `RunBorderGlyphInsetTests`, `border_style_variants/`

> **Glyph inset (2026-09-05).** The measurer reserves `BorderStroke.RunBorderGlyphInset` — the drawn stack plus the floored `w:space`, 1.2pt for 0.75pt/1pt, 6.6pt for 3pt/4pt — on BOTH sides of a bordered run (an inset piece before its first glyph and after its last), so the first glyph moves right by it, the following run moves on by twice it, and the box the painters stroke outward from the glyphs lands with its outer faces on the reserve, as `_probe_runbdr` measured (73.28 against the paragraph's 72.08). `_probe_runbdr2` confirmed the drawn stacks at three widths for `double` (w/w/w floored: 1.2/1.2/1.2 at 1.5pt, 1.8/1.8/1.8 at 2.25pt, 4.2/4.2/4.2 at 4.5pt) and `triple`.
>
> **The leading-space rule (2026-09-05, `_probe_runbdr4`).** `_probe_runbdr3` put the vertical reserve on a whole-line run, a whole-line run plus its mark, two bordered runs filling the line, a bordered first run and a bordered last run alike (a 10pt line grows to 15.6 with a 2.25pt/1pt single), while `_probe_runbdr2`'s mid-line boxes grew nothing and drew their rules INSIDE the font's line box. The sweep that separated them varied one thing at a time — size 0.75 to 4.5pt, space 0 to 8pt, first / mid / last — and the only variable that mattered was the run's first character: `" boxed "` draws inside (top band on the line top, bottom band ending on the line bottom, the 10pt line staying 12.6) at every size and position, `"boxed"` reserves (16.2 at 2.25pt/1pt, 18.0 at 4.5pt/1pt, 22.8 at 2.25pt/8pt). `BorderStroke.RunBorderReserves` keys on that leading space: the measurer charges no pad for such a run and the painters stroke its box inward from the line box (`RunBorderBox` with `reserves: false`); the glyph inset applies either way. `border_style_variants` section 3 is all leading-space runs.

> **Reserve and box (2026-09-05, `_probe_runbdr`, XPS-read: Calibri 12 single-spaced paragraphs whose runs carry `single` 0.75pt/1pt, 3pt/4pt, 6pt/0 and `double` 1.5pt/2pt borders).** Word grows every line's pitch by 2 × (declared stack + `w:space`): 14.65 → 18.3, 28.5, 26.7 and 27.6 (2 × (4.5 + 2) for the double). The vertical rules span exactly the font's line box (117.7–132.1 for a 14.65pt Calibri 12 line), and the horizontal rules' outer faces sit the DRAWN stack plus the floored space outside it — 1.2pt (0.6 + 0.6) for 0.75pt/1pt, 6.6pt (3 + 3.6) for 3pt/4pt, 6.0 for 6pt/0 — leaving the unfloored remainder as a 1.2pt gap between consecutive lines' boxes. The first glyph is pushed right by the same drawn-plus-floored amount (73.28 against the paragraph's 72.08 for 0.75pt/1pt, 78.67 for 3pt/4pt), with the left rule's outer face at the paragraph edge. The engine reserves and draws the box as measured; it does NOT yet shift the glyphs, so its box grows outward from the run instead — a residual of the same few points, recorded in `src/todo.md`. Landing it put `border_style_variants` page 1 within 3px of Word on average (section 2's rules at 681/733/756/808px against Word's 680/730/755/807) from the ~75px it had drifted, −0.029 AE / +0.055 SSIM per backend on that fixture and neutral elsewhere. That offset was the whole story: its section-1 runs carry `w:bdr` alongside the paragraph borders, and the styles-less built-in Normal that had been suspected (`_probe_nostyles`: Aptos 12, ×278/240, 8pt after — the parser's built-in exactly, though the face is Aptos where the parser's flip to Calibri stands on corpus measurement) was not the cause.

> **The reserve below is 1.3 times the reserve above (2026-10-31, `_probe_bdrlaw`, `_probe_bdrmix`, `_probe_bdrrun`, XPS-read).** The symmetric reading above was wrong: a plain line steps onto a bordered one by exactly the reserve, but off it by 0.3 × (width + space) more than the reserve. A `single` at 1, 3, 6 and 12pt with 0, 4 and 10pt space fits that within 0.19pt rms (the grid's noise), width and space weighing alike; so do the 3-D and inset/outset styles, Calibri 24 as well as 10, and two bordered lines in a row, within a paragraph or across two (+2.2pt at a 7pt reserve, +6.9 at 22pt). The box stays on the font box and the extra is blank under it (`BorderStroke.RunBorderBelowScale`, `LineGrowth`). Read as symmetric, every line after a bordered one sat high — border_style_variants' section 2 by 3.4pt, which had looked like a rule about the ridge box beside the inset box; each of the four probes now matches Word's line steps within 0.26pt rms, against 1-7pt off before.

> **A space-led box that wraps is drawn as reserving but laid out as not (`_probe_bdrwrap`, 2026-10-31).** When a bordered run whose text begins with a space wraps so a line starts with its letters (the space hung on the line above), Word lays that line out reserving nothing, as the run's first character says, yet draws it as a reserving line: its baseline the reserve lower (22.2pt for a 7.5pt `single` with 10pt space) and the paragraph's later lines lower by the whole growth (51pt, 2.3 times it), while the paragraph after stays where plain lines put it, over the box. `LaidOutLine.DrawPad` carries the reserve and the fragmenter's `DrawnLine` shifts what is drawn, never the flow. border_style_variants' wrapped fourth box sat 6.5pt high of Word's.
>
> **What a bordered run costs its line (2026-10-11, `_probe_runbdr5`, `RunBorderLineChargeTests`).** The glyph inset above is where Word DRAWS the run; the line is charged more. A line of six plain words and one or two bordered runs, set once per whole pixel of measure in ten borders (`single` at 0.5, 0.75, 2.25 and 6pt with 0 to 8pt of space; `double`, `triple`, `thinThickThinMediumGap`, `thickThinLargeGap` and `thinThickSmallGap` at 2.25pt), wraps its last bordered run 2 × (declared stack + `w:space`) past the text's own linear width on all forty configurations: 3.25pt a side for the 2.25pt single with 1pt of space, where the pen moves 2.4; 12.25pt for the triple, where it moves 9.6. That is `BorderStroke.RunBorderReserve`, the same quantity the border reserves above and below. The XPS of the same lines confirms the pen moves only the drawn inset, each band and the space floored to whole pixels. So an inset piece carries the difference as a fit-only charge (`Piece.FitPixels`): the wrap tests the line with it, and the painters draw as before. Two further rules fell out of the 2,920 probed paragraphs, all of which the engine reproduces:
>
> - A run whose text begins with a space (`" boxed "`) leaves that space hanging on the line above when its word wraps, and Word charges the line above for both sides of the piece of the box the space stands in. Of two such runs on a line the FIRST stays up only from the measure that also holds the second run's reserve (2.25pt triple: from 412px, where the run alone needs 371).
> - Whether a bordered run grows its line is decided by the RUN's first character, not by the first character of the piece on a given line. The wrapped part of `" boxed "` starts its line with a letter and still adds no height (`PlacedRun.BorderInside`).
>
> A bordered line gets no leave to hang past the bottom margin for its reserve (`_probe_bdrbottom`: a 42.65pt bordered line moves to the next page the moment 42.65pt are not left, a 24.65pt one likewise). border_style_variants' row of four bordered names is the corpus case: drawn, the fourth ends 16pt short of the measure; charged, the line is 3.2pt over, and Word wraps it. Still open: Word draws the wrapped box outside the font box without reserving for it, where the engine draws it inside the line; and `w:val="none"` with `w:space` insets its glyphs by the floored space, which the engine does not.
>
> **History**: `RunProperties.Border` was parsed with no reader anywhere between the layout-engine migration and 2026-08-13 — the rectangle the deleted production renderers drew was lost in the move, the same way `IsAnchorOnlyMark` was (`src/todo.md` #26). `border_style_variants` section 3 caught it: Word boxes each of its 27 runs, every backend drew plain text.


#### East Asian Emphasis Mark `DONE`

A dot, comma or ring over each character, or a dot under it, for emphasis (Chinese/Japanese typography; Font > Emphasis mark).

- **OOXML**: `w:em` (`none`, `dot`, `comma`, `circle`, `underDot`)
- **Spec**: [Emphasis Mark](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.emphasis)
- **Model**: `RunProperties.EmphasisMark`
- **Parse**: `DeclaredRunProperties.EmphasisMarkOf`, down the style ladder: the nearest rung that names one decides, `none` included
- **Layout**: `CanonicalParagraphMeasurer.EmphasisGrown` makes the line's room for them; `Fragmenter.MapRuns` adds each run's marks as a run of their own (`EmphasisMarks.Draw`, `PlacedRun.InkOnly`), which the text layer, the source index and the edit map skip
- **Render**: every painter, by glyph id (`PlacedRun.Glyphs`) from the embedded `Morph Bullets` face; the page's SVG has them as outlines. The HTML export writes `text-emphasis`, whose shapes and room are the browser's; Markdown has no way to say it
- **Test**: `EmphasisMarkTests`, `SourceIndexTests`

> **What Word draws (2026-12-24, seven probes read off Word 16's XPS, the same in compatibility modes 12, 14 and 15).**
>
> - **The mark** is a glyph of one font for each kind, whatever font the text is in: the full stop and the comma of MS Mincho, the ring of Batang, and for a dot under the full stop of SimSun. None can be shipped, so `tools/add-emphasis-glyphs.py` draws shapes of its own at their place and size into `Bullets.ttf`, which no character leads to.
> - **Size**: the text's, a small capital's smaller one included, and 0.6 of the declared size over a superscript or subscript.
> - **Place**: a dot or comma on a line one em above the run's baseline, a ring on one 0.29em above and a dot under on one 0.3875em below, moved with raised or lowered text. Across, centred on the character's advance (its tracking included) to the whole pixel before, the glyph being a third of an em wide, 0.3125em for the ring and 0.4em for the dot under (fourteen faces at 8 to 48pt), both as wide as `w:w` stretches them.
> - **On what**: every character that shows, one mark for a letter with its accents, a ligature or an emoji. None on a space of any width, a tab, or the five signs Word shows formatting marks by (`¤ ¬ ° ¶ ·`): the only ones without of 574 characters asked for.
> - **Look**: the run's colour, transparency, gradient, shadow, outline, emboss and `w:w`, but not bold, italic, underlined or struck. A highlight fills the line's whole box, marks included.
> - **The line** takes a quarter of its natural height more above its text for marks over it, and as much below for marks under. 24pt Arial goes from 46 to 57px of the 120-dpi grid, and to 69 with both. What the spacing rule gives is kept where the text and its marks fit in it (1.5 lines stay 69px, at least 45pt stays 75) and has the marks added where they do not (at least 30pt, 50px, becomes 62); on the document grid the same against the grid lines the text takes, and an exact line stays as it is. `EmphasisGrown` has the rest, and the numbers. Marked spaces deepen the line without having marks, and so does a marked paragraph mark on its last line, an empty paragraph's too.
>
> Known differences: a gradient's box takes in the marks as well as the text in Word, and so runs from 2em over the baseline, where Morph's marks go on with the text's own box; a list's label is drawn without marks (not probed).


#### Ruby (Phonetic Guide) `DONE`

A phonetic guide (furigana, pinyin) set in small type above its base text (Home > Phonetic Guide).

- **OOXML**: `w:ruby` inside a `w:r`: `w:rubyPr`, the guide's runs in `w:rt`, the base's in `w:rubyBase`
- **Spec**: ECMA-376 Part 1, §17.3.3.25 `ruby` (Phonetic Guide)
- **Model**: one `Run` holding the base runs' text in the first base run's formatting, with `Run.Ruby` its guide (`RubyGuide`: text, look, `RubyAlignment`, raise). A ruby with no guide to show, or whose base holds a tab, symbol or note reference, leaves its base runs as they are.
- **Parse**: `DocumentParser.ParseRun` (`case Ruby`), each base `w:r` read through `ParseRun` itself; `ParseRubyGuide` reads `w:rubyPr` and the guide's look, and `RubyBase` gives the base what is the holding run's to say
- **Layout**: `CanonicalParagraphMeasurer.LayRuby` lays the two out as one box of the line, `RubyPitch` makes the line's room and `BreaksAtRuby` says where the line may break beside it. The base is the line's text; `Fragmenter.MapGuide` adds the guide as runs of its own (`LaidOutRun.Guide`, `PlacedRun.InkOnly`), which the text layer, the source index and the edit map skip
- **Render**: every painter, glyph by glyph (`PlacedRun.GlyphX`). The HTML export writes `<ruby>` with the guide in `<rt>`, in its size, colour, face and case, and the alignment as `ruby-align`, or `ruby-position: inter-character` for a vertical one. CSS has no word for `right`, nor for the raise. The Markdown export writes the plain `<ruby>` and `<rt>`, as it does for underline.
- **Test**: `RubyGuideTests`, `RubyExportTests`, `SourceIndexTests`

> **What Word draws (2026-12-24, about 200 cases read off Word 16's XPS, the same in compatibility modes 14 and 15).**
>
> - **Size**: the guide is as large as `w:hps` says, whatever its own `w:sz`; with no `w:hps` its own size, and a point for nought. `w:hpsBaseText` changes nothing.
> - **Raise**: the guide's baseline is `w:hpsRaise` over the base's, cut to the whole pixel of the 120-dpi grid (22pt is 36px, 11pt 18, 50pt 83). With none it is 23pt, whatever the sizes.
> - **Width**: the wider of the two, each at its own linear width to the whole pixel. The text beside is pushed apart; a guide never hangs over it.
> - **Alignment** (`w:rubyAlign`, `center` when absent) places the narrower in the wider, guide or base alike. With slack *s* over *n* characters, spaces counted: `center` s/2 before, `left` none, `right` all of it, `distributeLetter` s/(n - 1) between them (a single one is centred), `distributeSpace` s/n between them and half of that at either end. Each of 140 positions measured is within a pixel of this.
> - **`rightVertical`** stands the guide to the right of the base, a character under another one em apart, its middle level with the middle of the base's font box, whatever the raise. It takes 1.035 of its font's line across, and the base's letters stand a tenth of an em closer.
> - **The line** counts the guide as text raised that much: 24pt Arial goes from 46 to 64px under a 12pt guide raised 22pt. The spacing rule, an at-least height and the document grid go by that deeper line; an exact line stays as it is. Under `rightVertical` it is at least as tall as the guide is long.
> - **Breaking**: a line breaks at either side of the two, though Latin letters stand there, but never between them and a mark that closes after or opens before; never inside, and a justified line does not stretch them.
> - **Look**: a guide keeps its font, colour, caps, small caps, superscript and `w:w`, and loses bold, italic, underline, strike, position, tracking and emphasis marks. The base is set as its own runs say, but for its underline, which is not drawn. The run holding the two gives neither its size nor its look; its underline and strike run the width of the box, its highlight and border take in the guide, its position raises both without deepening the line, and its emphasis marks are not drawn though the line makes room for them.
>
> Known differences: Latin letters and tone marks in a vertical guide are turned on their side in Word, and stand upright here, so such a line comes out deeper; a base or a guide of several runs has the look of the first; a guide's own highlight is not drawn; and a base with a border of its own (rather than the holding run's) takes in the guide, where Word's cuts through it.

> **Consumers**: until 2026-12-14 a `w:ruby` was read past, so its base text vanished from every output along with the guide.


#### Baseline Shift (Position) `DONE`

Raises or lowers a run relative to the baseline without resizing. Distinct from superscript/subscript, which also resizes the glyph. Stacks additively with `w:vertAlign` for combined shifts.

- **OOXML**: `w:position` (half-points; positive = up, negative = down)
- **Spec**: [Position](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.position)
- **Model**: `RunProperties.BaselineShiftPoints` (in points — half-points are converted at parse time)
- **Layout** (2026-12-17): `CanonicalParagraphMeasurer.Flatten` adds it to the run's `BaselineShift` beside `w:vertAlign`'s, which every painter subtracts from the baseline. The line takes on how far a raised run's top reaches above the rest and a lowered run's foot below (`PositionGrowth`, carried on the wrapped line) AFTER its spacing rule, unscaled — and an exact line not at all. Until then the engine drew no run's `w:position`: only the deleted production renderers had. Since 2026-12-24 a picture, shape group or chart in the line moves with its run (`LaidOutImage.Raised`), and a line whose every word is moved, as a style's `w:position` moves them, keeps no room where they stood.
- **Probe** (`_probe_position`, `_position2`, and `_position3` with nothing moved, made over COM and XPS-read, 2026-12-17, 12pt Calibri): a word raised 6, 12 or 24pt is drawn that far up and puts its line's baseline exactly that much further under the line above; lowered, the next line moves that much down. The same at 1.5 and double spacing and at least 18 and 40pt — not the multiple times the shift, and not swallowed by an at-least minimum the raised line still fits in (growing the box the rule scales put the line under a raised double one 1.9pt too far down). An exact 18pt line stays 18pt with the word 24pt off. Morph's lines move by the shift to the hundredth on every case.
- **Probe** (2026-12-24, PDF-read, 11pt Calibri and a 40pt picture in 32 combinations): Word's line is the union of its runs' shifted boxes, never past its baseline. A picture raised 24pt stands 24pt over the text's baseline and pushes its line down by as much; lowered 24pt it hangs that far under and pushes the next line. Raised 24pt whole, a line of text takes 34.3pt (24 + its ascent, no descent), and lowered 24pt 27 (24 + its descent, no ascent). Morph is within 0.25pt on all of them. A raised picture is cut off at the top of an exact line, as any is (Inline Images).
- **Test**: `RunEffectsTests.Position_ParsesHalfPoints_AsPoints`, `Position_NegativeValue_LowersBaseline`, `PositionLayoutTests`; corpus `menus/06` (the style's, SSIM +0.0067 on its first page), `wedding/04`


### 1.3 Text Effects


#### Text Shadow `DONE`

Shadow effect behind text (not to be confused with WordArt shadow).

- **OOXML**: `w14:shadow` with color, blur radius, distance, angle
- **Model**: `RunProperties.Shadow` (`TextShadow` record with colour, blur, distance, direction, alpha). The legacy `Effects` flag is now derived from this field.
- **Parse**: `DocumentParser.ParseTextShadow` extracts `w14:blurRad` / `w14:dist` / `w14:dir` (EMU/60000ths-degree) and the child `srgbClr` or `schemeClr` (resolved against the theme with its `lumMod`/`lumOff`/`satMod`/`satOff`, `ResolveW14Scheme`) + `alpha`. Once the element declares anything at all, the omitted parts default to 4pt distance, 4pt blur, 45°, and with no colour 50% black; a colour declared without `w14:alpha` is opaque, as any OOXML colour is (menus/07's Title shadow is solid mint). The distance is not where the shadow is drawn, but goes by the size of the text (below). `w14:alpha` is how clear the colour is (Word 16, 2026-12-24: a shadow at 0 is solid and one at 100000 is not drawn), and was read as how opaque until then. The effect comes down the style chain like any run property (`ExtractStyleRunProperties`), a run's own declaration replacing its style's: the SDK leaves `w14` effects under a STYLE's `rPr` as unknown elements, so `W14Effect` builds the typed element again from the markup. Until 2026-10-31 a style's effect never reached a run, and the scheme colour resolved to nothing.
- **Render**: an offset copy of the run's glyphs in the shadow's colour, under the fill (`TextEffectGeometry.ShadowOffset`), in every painter: Skia blurs it by half its radius (`SKMaskFilter`); ImageSharp, the SVG painter and PDF draw it crisp, as clear as it says (PDF drew it solid until 2026-12-24); the HTML export writes a `text-shadow`. The painters did not draw it at all between the engine flip and 2026-10-31 (an engine-flip orphan): menus/07, menus/09, inline_group_crop and inline_group_rotation drew their "Menu" titles plain white where Word draws a mint shadow and a dark outline, and gained 0.006 SSIM each when it landed.

> **Contributors — how far off a shadow stands goes by the text's size (2026-12-27, Arial at 8 to 144pt, distances of 3 to 24pt, off the XPS).** The distance a shadow declares is what it has at 72pt, and at any other size it goes by the size to the power of two thirds: 0.23 of the distance at 8pt, 0.30 at 12, 0.52 at 28, 0.84 at 56, 1.21 at 96 and 1.59 at 144, whatever the distance and the direction. `TextEffectGeometry.ShadowOffset` takes the size, and so do the room the shadow takes in its line and the HTML export's `text-shadow`. Morph drew it at the whole distance, more than three times too far under body text; menus/07, menus/09 and both inline_group scenarios came 0.7 of a level closer to Word (`TextEffectPainterTests`, `TextShadowLineTests`).
>
> **Contributors — a shadow takes room in its line (2026-11-28, `_probe_m07s`).** Word deepens a line by its shadow's vertical offset: under the text for a shadow cast down, over it for one cast up (`CanonicalParagraphMeasurer.ShadowReach` / `ShadowRise`, added to the run's pitch and, cast up, its ascent). Read off Word's pages for menus/07's 66pt Rockwell Bold title over a 6pt cell rule, its style varied one effect at a time: without the shadow the rule stood 5px (150 DPI) higher, at the line alone (`_probe_bigline`: a 66pt Rockwell Bold row is its 77.5pt GDI cell, as Morph made it); the outline moved nothing; a 12pt shadow cast straight down set the rule 24px lower, cast straight up 24px lower with the glyphs 24px lower in the line, and cast at 44 degrees 16px lower, against 16.4px by the rule above. Morph lands within 2px of every variant. An empty paragraph's mark takes its shadow's room too (`ParagraphProperties.ParagraphMarkShadow`, resolved as the mark's size and face are): menus/09's "Menu" row is set by the empty Title paragraphs beside it, and without their shadow every line under it stood 2.1pt high. `TextShadowLineTests`.
>
> **Contributors — a BARE w14 effect is inert.** `<w14:shadow/>`, `<w14:textOutline/>`, `<w14:glow/>` and `<w14:reflection/>` declared with no attributes and no children carry no effect, and Word renders the run plain — `feature_capture/01` declares all four that way and Word's reference draws "All features" as unadorned small caps. Treating presence alone as "on" made each parser invent Word's UI defaults, which drew an offset shadow copy of the heading in ImageSharp and a glow in Skia. `DocumentParser.IsInertEffect` gates all four, and the defaults above apply only past that gate. The boundary is pinned from both sides: `RunPropertyCaptureTests.DocumentParser_BareW14TextEffects_AreInert` and `RunEffectsTests.W14Shadow_WithAnyProperty_KeepsDefaultsForTheRest`.

> **AI**: `sx`/`sy` scale and `kx`/`ky` skew transforms from the OOXML are intentionally not modelled — minor visual contribution and complicates the render path.


#### Text Outline `DONE`

Outline/stroke around text characters.

- **OOXML**: `w14:textOutline` with color, width, line style, line join
- **Model**: `RunProperties.Outline` (`TextOutline` record with colour, width and join).
- **Parse**: `DocumentParser.ParseTextOutline` reads `w14:w` (EMU → points) and the colour of its `w14:solidFill` (`srgbClr`, or a `schemeClr` resolved against the theme), falling back to the run's fill colour, with a 0.75pt default width, and its join (`w14:round`, `w14:bevel`, `w14:miter`), a bevel where it names none, as Word draws it (2026-12-28; a shape's line is round there). An outline strokes only with a fill: `w14:noFill`, or no fill at all, is no outline (agendas-minutes/08's Title and agendas-minutes/16's runs declare `noFill` outlines). It comes down the style chain as the shadow does.
- **Render**: after the fill, every painter strokes the glyph outlines with the outline's colour and width, centred on them and joined as it says; the HTML export writes `-webkit-text-stroke` with `paint-order: stroke fill`, which has no way to say a join. Not drawn between the engine flip and 2026-10-31 (see Text Shadow).

> **AI**: `cap`/`cmpd`/`algn`/`prstDash` line-style attributes are deliberately not modelled — Word almost always uses the round-cap solid-stroke default.


#### Text Glow `DONE`

Soft glow effect around text.

- **OOXML**: `w14:glow` with color, radius
- **Model**: `RunProperties.Glow` (`TextGlow` record with colour, radius, alpha).
- **Parse**: `DocumentParser.ParseTextGlow` reads `w14:rad` and the child `srgbClr` + `alpha`, how clear the glow is. Bare element defaults to 4pt yellow at 60% alpha.
- **Render**: Skia draws the glyph twice with `SKImageFilter.CreateBlur` before the main fill (two passes deepen the halo). ImageSharp approximates by stroking the glyph at increasing radii with low alpha — softer but visually similar.

> **AI**: Parsed (scheme colours included, since 2026-10-31) and carried down the style chain, but no painter draws a glow: like the shadow and outline before 2026-10-31, it is an engine-flip orphan.


#### Text Reflection `DONE`

Mirrored reflection below text.

- **OOXML**: `w14:reflection` with transparency, size, blur, distance
- **Model**: `RunProperties.HasReflection` (presence-only — full reflection parameter set is not modelled).
- **Render**: Skia draws a vertically-mirrored copy below the baseline and applies a top→bottom alpha gradient via `SKBlendMode.SrcIn`. ImageSharp draws a faded duplicate below the original (no flip) — its drawing pipeline doesn't expose per-draw transforms cleanly.

> **AI**: Presence-aware rendering with sensible defaults matching Word's "Tight Reflection, touching" preset. The OOXML reflection parameters (`stA`, `stPos`, `endA`, `endPos`, `dist`, `dir`, `fadeDir`, `sx`, `sy`, `blurRad`) are not parsed; documents using a custom reflection preset will diverge from Word.


#### Gradient Text Fill `DONE`

A gradient, a translucent colour or no fill at all for a run's glyphs. Word has no pattern fill for text.

- **OOXML**: `w14:textFill` containing `w14:solidFill`, `w14:gradFill` or `w14:noFill`
- **Model**: `RunProperties.Gradient` (`GradientFill`, its two-colour stops laid by `GradientBlend.AsDrawn`), with the gradient's average in `ColorHex` for what has one colour (a tab's leader, Markdown). A solid fill is a `ColorHex`, `AARRGGBB` where it is translucent, and `w14:noFill` the wholly clear `00000000`.
- **Parse**: `DocumentParser.TextFill.cs`. The fill is a property of its own that comes down the style ladder (`DeclaredRunProperties.TextFill`) and outranks `w:color` wherever either is declared.
- **Layout**: `FillBox`, laid by `Fragmenter.MapRuns`: the box a run's gradient runs over
- **Render**: every painter, `PlacedRun.Gradient` placed by `GradientPlacement.Of`; the rules under and through the text by `GradientPlacement.OfRule`
- **HTML**: `background-image` with `background-clip: text` (`TextFillCss`). CSS has no gradient out to a box's sides, so `path="rect"` and `path="shape"` are written as an ellipse through them.
- **Test**: `TextFillTests`; agendas-minutes/08's title has a solid fill over its style's lighter `w:color`

> **Contributors — what Word 16 does (2026-12-24, read off the brushes in its XPS, the same in compatibility modes 12, 14 and 15).**
> - The gradient runs over the text of one formatting on one line, as wide as its pen went: eight H's in 72pt Arial over 417.6pt. Tabs, their leaders, character spacing, small capitals and the space at a wrap are in the box; bold text beside it, text in another font and the next line start afresh. Two runs of the same look share one box.
> - The box is as tall as the font's own line (82.8pt for 72pt Arial, 41.4pt for 36pt), about the run's own baseline. A `w:position` raise counts in it a second time: 36pt Arial raised 6pt runs from 39.7pt over its raised baseline to 1.7pt under, where level text has 33.6 and 7.8.
> - `w:w` stretches the box with the letters, and not the gradient: a circle over letters at 200% is round.
> - Lines run as they do over a shape's box, `w14:scaled` included. A circle is about the middle of its `w14:fillToRect`, reaches the corner of the box furthest from there, and has its first colour at Left / (Left + Right) of the way across: over 278.4 by 55.2pt with (10, 10, 40, 60)% its radius is 185.6pt. `rect` and `shape` are alike, from that same point out to the box's sides, however large `w14:fillToRect` is. Shapes differ in all three (`GradientPlacement`).
> - `w14:alpha` is how CLEAR a colour is, the reverse of DrawingML's `a:alpha`: red at 60000 is `#66FF0000`.
> - `w14:noFill` draws neither the glyphs nor their underline or strike, and keeps their room.
> - An underline or strike has the gradient over its own length, unless `w:u/@w:color` gives it a colour.

> **AI**: Left as they are: a tab's leader and a tracked insertion's underline (Word's is the reviewer's colour) are drawn in the gradient's average and the gradient, and the shadow Word draws of an outline whose text has no fill is not drawn. An empty `w14:textFill` is taken for none, where Word draws the text blue.


#### OpenType Numeric / Stylistic Variants `DONE`

OpenType feature toggles for numeral form, numeral spacing, stylistic sets, and contextual alternates.

- **OOXML**: `w14:numForm` (`default`/`lining`/`oldStyle`), `w14:numSpacing` (`default`/`proportional`/`tabular`), `w14:stylisticSets`, `w14:cntxtAlts`
- **Model**: `RunProperties.Typography` (`TypographicFeatures`, a bit for each of the twenty sets); `GlyphFeatures.Of` is a run's features, its ligatures among them, and `GlyphFeatures.Tags` the font features they are
- **Parse**: `DeclaredTypography` reads each rung of the style ladder, `DocumentParser.TypographyOf` lays them over the document defaults, in compatibility mode 15 alone
- **Layout**: `GsubTable` applies the font's `GSUB` lookups for those features (single, multiple, alternate, ligature and format 3 contextual ones, with extensions), and the line is measured and broken on the glyphs they make (`FontMetrics.Substitute`, `CanonicalTextMeasurer.LinearPixels`). A placed run keeps its text and carries the glyphs beside it (`PlacedRun.Glyphs`)
- **Render**: each painter draws those glyphs where the line put them (`PlacedRun.DrawnGlyphs`): Skia, ImageSharp and PDF by glyph id, a PDF's with the characters each stands for, so its text is still found and copied; SVG as text whose `font-feature-settings` asks for the same features, a ligature's letters under one `x`. The HTML export writes `font-feature-settings` for what a browser does not do unasked, which is everything but `liga`, `clig` and `calt`
- **Test**: `GlyphFeatureTests`, `GsubTableTests`; corpus: `menus/03`, `menus/08` (set 7), `wedding/01` (set 5)

> **Contributors — what each asks for (2026-12-24, Word 16, glyph ids and advances off its XPS).** Compatibility modes 12 and 14 substitute nothing; the rest is mode 15's.
>
> - `numForm` is `onum` or `lnum` and `numSpacing` `pnum` or `tnum`, and `default` is neither. Calibri's plain figures are its tabular lining ones, 30 pixels each at 36pt; proportional ones are 34, 21, 29, 29, 31, 29, 32, 28, 32 and 32.
> - `stylisticSets` is `ss01` to `ss20` where one set is on. With two or more on Word draws none of them: Consolas with sets 4 and 5, or 6, 7 and 8, is plain. The same set twice is one, a number past 20 or a 0 is none, and `w14:val="0"` is off.
> - `cntxtAlts` is `calt`, off unless asked for, the ligatures a font makes with it included: Playfair Display's `->` is an arrow with it, tracked or not.
> - Each property comes down the ladder by itself, and a run's `stylisticSets` takes the place of its style's rather than adding to it.
> - The line is broken on the glyphs drawn. Under twenty old-style proportional figures of 24pt Calibri and " xx" the last word comes to fit between 264.0 and 265.2pt, where the glyphs add up to 264.5 and the characters' own to 269.5; the same holds of a set, of ligatures and of alternates. Kerning is by the glyphs drawn as well.
> - Lines are shaped once they are broken, so `->` cut by the end of a line is a hyphen and a sign again, and a word too long for its line is cut inside a ligature.
> - A run that asks for any of them, or for ligatures, is drawn at whole pixels of the font's own advances, without what the hinting adds: Century Gothic's 10pt i draws 3 pixels wide in one and 4 in a plain run, whether or not a glyph changes.

> **AI**: Two runs of one look are shaped as one, but a ligature the end of a run cuts is measured as letters, which is a pixel out at most. A language's own features (Turkish has some), contextual lookups of formats 1 and 2 and the flags of a lookup are not read; no feature Word offers needs them in the bundled fonts or in those of Windows and Office. A browser sets `liga`, `clig` and `calt` unasked, so text exported to HTML has ligatures where Word has none.
>
> **AI**: SixLabors.Fonts makes standard ligatures of any text it is given whole, kerned or not, so ImageSharp and SVG draw a run that has none by its glyphs too, where the run is not at Word's pen (`ImageSharpPainter.DrawnGlyphs`). In SVG a character with an `x` of its own is never joined to the next by a browser, and an outline in place of the text comes out lighter than the text beside it (Edge 143), so an outline is written only for a glyph the letters around it chose, which a browser would not pick for the letter by itself.

---


## 2. Paragraph Formatting

OOXML parent element: `w:pPr` (paragraph properties).
Model: `ParagraphProperties` record in `DocumentElements.cs`.
Parse: `DocumentParser.ParseParagraphProperties()`.
Render: `TextRenderer.MeasureAndRenderParagraph()` in both backends.


### 2.1 Alignment


#### Left Alignment `DONE`

Default text alignment — flush left, ragged right.

- **OOXML**: `w:jc` with `w:val="left"` (or absent)
- **Spec**: [Justification](http://officeopenxml.com/WPalignment.php)
- **Model**: `ParagraphProperties.Alignment = TextAlignment.Left`
- **Test**: `align_mixed/`


#### Center Alignment `DONE`

Text centered within the available width.

- **OOXML**: `w:jc` with `w:val="center"`
- **Model**: `ParagraphProperties.Alignment = TextAlignment.Center`
- **Test**: `align_mixed/`


#### Right Alignment `DONE`

Text flush right, ragged left.

- **OOXML**: `w:jc` with `w:val="right"`
- **Model**: `ParagraphProperties.Alignment = TextAlignment.Right`
- **Test**: `align_mixed/`


#### Justified Alignment `DONE`

Text spread to fill the full width, with extra space distributed between words.

- **OOXML**: `w:jc` with `w:val="both"`
- **Model**: `ParagraphProperties.Alignment = TextAlignment.Justify`
- **Test**: `align_mixed/`

> **Contributors**: Last line of a justified paragraph is left-aligned (not stretched). Extra space is distributed between word gaps only.
>
> **Compatibility mode 15 squeezes a justified line to take one more word (2026-10-11, `CanonicalParagraphMeasurer.BuildWrap`, `JustifiedSqueezeTests`).** Word-probed with `_probe_just15`, `_probe_just15b` and `_probe_just12`: sentences of one repeated word in Calibri, Times New Roman and Arial at 10 to 48pt, each set once per whole pixel of measure, 1,606 paragraphs in all. A word that does not fit is taken anyway, with the line's spaces narrowed to make room, when two limits hold:
>
> - the squeeze is at most a QUARTER of each space: accepted at 0.250 of the space, refused at 0.251 (Times New Roman's 5.000px space gives exactly 1.250px);
> - the squeeze per space is at most HALF the stretch per space the line would need without that word. Fifteen thresholds over lines of 5 to 33 words bracket the factor between 0.497 and 0.503. It is a per-space comparison and not one of totals, which the same cases contradict (0.634 accepted, 0.587 refused).
>
> A line left with no space once the word is taken off has nothing to stretch, so only the quarter applies. The paragraph's last line is squeezed by the same test although it is not justified. Left-aligned text is never squeezed, and in modes 14 and older a justified line breaks exactly where a left-aligned one does (16 of 16 thresholds at `ceil(linear width)`). The squeezed line ends at the measure: each space gives back an equal share of the overrun. The engine reproduces 1,605 of the 1,606 probed lines; the one it misses holds an `ff` ligature, whose advance Word's layout takes and the measurer does not (`src/todo.md` #43). letters/04 and newsletters/03 are the corpus cases.


#### Font Alignment `DONE`

Where a line's smaller runs sit against its largest.

- **OOXML**: `w:textAlignment` within `w:pPr` (`auto`, `baseline`, `top`, `center`, `bottom`)
- **Spec**: [TextAlignment](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.textalignment)
- **Model**: `ParagraphProperties.FontAlignment`
- **Layout**: `CanonicalParagraphMeasurer.AlignToLargest`, as a baseline shift per run
- **Test**: `font_alignment/`, `FontAlignmentTests`

> **Word-probed (2026-10-21, `font_alignment`, XPS, two faces at two size pairs).** A run moves by
> a fixed fraction of how much smaller it is than the line's largest: up 0.895 for `top`, up 0.34
> for `center`, down 0.105 for `bottom`; `auto` and `baseline` leave it on the baseline. The
> fractions hold within 0.015 across Arial and Times New Roman, whose ascents differ widely, so Word
> places the runs on their em boxes and not by the faces' metrics. The line keeps its height. Not
> read before.


### 2.2 Spacing


#### Spacing Before / After `DONE`

Vertical space above and below a paragraph, in points.

> **"Auto" spacing is 14pt, and nothing where the paragraph has no neighbour to be set off from (2026-10-11).** `w:spacing/@w:beforeAutospacing` and `@w:afterAutospacing` (what the HTML importer writes, what Normal (Web) carries, and what several template Title styles declare) replace the amount declared beside them. `DocumentParser.ResolveAutoSpacing` resolves the pair at parse, the flags cascading through `w:basedOn` like any other paragraph property (`ParagraphProperties.SpacingBeforeAuto` / `SpacingAfterAuto`). Word-probed on `_probe_autospace_a` to `_d` (one-line paragraphs of exact 20pt lines, baselines off the XPS, compatibility modes 12 and 15 identical): auto before with 5pt declared opens 14.2pt and with 40pt declared 13.6; auto after 14.2; an auto after against an auto before leaves 14.2, the two collapsing like any others. Three list items with auto on both sides stand 20.4 and 19.8 apart, 13.6 above the first and 14.2 under the last, so between two consecutive items of one list it is nothing. A cell's only paragraph sits on the baseline of the plain paragraph in the cell beside it and adds nothing under itself, and of three paragraphs in a cell the first takes no auto before, the last no auto after and the middle one 14.2 either side; an empty paragraph behaves the same. `w:compat/w:doNotUseHTMLParagraphAutoSpacing` (`CompatibilitySettings.UsesFixedAutoSpacing`) switches all of it off: the declared amounts stand, at a cell's edges and in lists too. Under that setting two spacings that meet are added, not collapsed (5 and 5 leave 10), auto or declared (below). Unmodelled: a 30pt paragraph on single line spacing took 19.5pt before and left 5.6 after. `newsletters/02`'s masthead Title, first in its cell, had been given its declared 5pt and the page stood 5pt low.

- **OOXML**: `w:spacing` — `w:before`, `w:after` (in twentieths of a point), `w:beforeLines`, `w:afterLines` (in hundredths of a line)
- **Spec**: [Paragraph Spacing](http://officeopenxml.com/WPspacing.php)
- **Model**: `ParagraphProperties.SpacingBeforePoints`, `SpacingAfterPoints`
- **Parse**: `DocumentParser.LineUnitsToPoints` at every spacing site (docDefaults, styles, declared table-style spacing, direct)
- **Test**: `paragraph_spacing/`, `spacing_line_units/`, `document_grid_lines/`, `DocumentGridTests`

> **Spacing in lines (Word-probed 2026-10-21, `spacing_line_units` / `document_grid_lines`).** A line
> is the document grid's pitch (Document Grid, below), or 12pt off a grid: `beforeLines="100"` adds
> 12pt with no grid and 36pt on a 36pt one. A positive value outranks the twips value beside it, and
> `0` is ignored rather than zeroing the spacing — agendas-minutes/17's style declares
> `afterLines="0"` beside `after="40"` and keeps its 2pt. Not read before.

> **Contributors**: Adjacent paragraph spacing uses margin collapsing: `max(after, before)`, not sum. A body paragraph at the top of an automatically broken page gets no spacing-before (compatibilityMode 15 also after explicit page breaks; section breaks and the first page keep it) — one-shot `SuppressPageTopSpacingBefore` computed by the page renderers, consumed in `TextRenderer` / `PdfTextEngine`. The document default after-spacing (`DocumentParser.ExtractDefaultParagraphProperties`) is Word's 8pt built-in (with the 278/240 line multiplier) when nothing in the package has replaced the built-in Normal: no `styles.xml`, no `docDefaults`, or — refined 2026-08-19 — `docDefaults` present but with NO `w:pPrDefault` element at all and no default paragraph style defined (`even_odd_headers/02`'s footer line and `decimal_tabs/01`'s rows each sit exactly the built-in spacing below a zero-spacing render; the row pitch is 46.5px against the 25.5px bare line at 150 DPI). An EMPTY `<w:pPrDefault/>` is an explicit "no paragraph defaults" and reads as zero — `wordart` declares one and Word's reference is tight — as does a package that defines a default paragraph style (`resumes/13`, `cover-letters/03`, `letters/09`, `wedding/05`). The same extraction reads `pPrDefault/w:jc` into the base of the alignment cascade (card/label/menu templates centre every paragraph there; a style or paragraph `w:jc` — including an explicit "left" — still overrides).

> **Contributors**: A paragraph whose only content is anchored drawing (the "background placeholder" pattern) still has a paragraph mark, and Word allocates a line for it — and keeps its spacing-before, which the `IsAnchorOnlyMark` branch collapsed until 2026-10-27: agendas-minutes/14's first paragraph (3pt before, art only) set its whole page 2.9pt high of Word's XPS. `ParseParagraph` therefore treats anchored art as producing no flow content and emits the empty paragraph anyway — testing `result.Count == 0` alone made that line appear or vanish depending on whether the shape parser happened to understand the drawing. The one exception is a placeholder carrying explicit spacing-after, where Word emits the trailing spacing but no line: that becomes an `IsAnchorOnlyMark` paragraph (see `agendas-minutes/11`) — inert in the engine today (todo #26), so it lays out as an ordinary empty paragraph.
>
> The predicate is `onlyFloatingArt`, and it must name **both** float types. It read `_ is FloatingShapeElement` alone until 2026-08-12, so a paragraph that lifted out a floating PICTURE matched no branch at all and lost its mark outright — `business-plans/13`'s cover anchors one image and one shape from a single paragraph, and losing that line carried its title and subtitle ~24pt up the page (restoring it puts the subtitle within 1px of Word: ink at 1407–1434 against Word's 1408–1434, where it had been 51px high). Widening it moved **35 scenarios by −0.559 / −0.467 / −0.556 on Skia / ImageSharp / PDF, 30 better and 4 worse, no page-count change**. The four are all templates whose anchor paragraph carries a tiny-font style (`GraphicAnchor`/`Graphicsanchor`/`ObjectAnchor` at `w:sz` 4–10 half-points), and on the two largest the render is measurably CLOSER to Word than the metric suggests — `agendas-minutes/02`'s title ink goes from 11px above Word's to 4px below, `brochures/07`'s from 9px above to 4px below — so they read as the new-ink offset penalty over a residual, not a lost rule.

> **Exporters**: The raster/PDF backends allocate a line for every empty paragraph (above), so blank-line block spacing renders for free. Word's letter/résumé templates lean on this heavily — they separate date/address/greeting/body/closing with EMPTY paragraphs rather than paragraph after-spacing — so the HTML export must reproduce it explicitly: `HtmlExporter.WriteParagraph` emits an empty body paragraph as a one-line `<p>&nbsp;</p>` spacer (carrying its own before/after margins), and `AppendCellContent` emits a `<br />` for an empty cell paragraph, so `text / <empty> / text` keeps its gap. A `<br />` is a line only once something follows it, so a cell that ENDS on an empty paragraph, or holds nothing else, closes on a one-line block at the mark's size and the paragraph's line spacing (2026-10-30): wedding/02's cards are rows of empty cells under 70.9pt top margins and stood 343.5pt where Word's are 378 (363 since), and résumés spacing entries with a closing empty paragraph (resumes/10, resumes/13) ran their entries together. Not where the row decides the height: a row of exact height, which Word clips (labels/09's tickets grew past their art), a sheet's grid, whose empty cells are the parser's, and the collapsed end-of-cell mark after a nested table (`IsCollapsedCellMark`). A dxa-width table whose cells are percentages writes its own width (2026-10-30), since they are percentages of it: wedding/05's second sheet of cards came out a third of the page wide. A page-relative picture or shape that its page does not open with is placed against the page's own block (`HtmlWriter.pagePlaced`) rather than its anchor paragraph, while what comes before it is paragraphs that roughly fit one page (2026-10-30): business/02's beige panel, hung off the paragraph under the MEMO title, started under the COMPANY NAME heading it backs. Past a table or a page of text the anchor may stand on Word's NEXT page, which the export cannot know without paginating: placed against the block, brochures/01's and newsletters/12's second-page art piled onto the first, so those stay at their anchors. Dropping them — the naive "skip empty blocks" — ran the letters together (a dozen cover-letters / letters findings). A NON-blank cell paragraph that declares before/after `w:spacing` leaves the inline join and renders as a real `<p>` with explicit margins (2026-08-19), so a letter template separating its cell-held body with paragraph spacing keeps the gaps; zero-spacing cell paragraphs stay on the compact `<br />` model. Body-level paragraphs keep their spacing on the `<p>` margin as normal. An INDENTED cell paragraph takes the block form too (2026-10-27) and carries its indents as the body path does (`AppendIndentStyle`): joined inline its indent was lost, and business/05's address, set in a Footer style indented 216pt and centred in what is left, centred on the whole cell. A heading's Auto line multiple is written against its face's own line (`HtmlWriter.HeadingLineEms`, from the face's metrics through the layout's resolver), as Word's scales it, since a CSS line-height number scales the em: business-plans/07's 70pt title at 0.75 is a 64pt line in Word and was 52.5pt in the export, its second line's caps on the first's baseline. A table any of whose cells spans grid columns carries its grid as a `<colgroup>` (2026-10-28): left to infer it from cells of different spans the browser got newsletters/12's quote row at 45% of the table where Word's is 60%, and the dash column anchored at the quote's edge landed on the text beside it. A metafile picture (EMF/WMF), which no browser draws, is embedded as the SVG of what `MetafileReader` reads from it (`MetafileSvg`), at the size of the whole picture so a crop box cuts it as it cuts any image: letters/10's signature showed only its alt text. A heading lifts its uniform run size onto the `<hN>`, so its strut is its own text. A body paragraph does not, so paragraphs still write the bare multiple and run tighter than Word's. An EMPTY paragraph's line holds nothing but its strut, so a body spacer and a cell's closing empty line take the mark's size and its face's own line the way a heading does (2026-10-31, `FaceLineEms`): labels/04's three spacers under a 9pt Century Gothic docDefaults stood at the stylesheet's 11pt em and set its labels 6pt low, and at the mark's em alone 8pt high; in the face's line they set them 3pt high. A row's `w:trHeight` is written with the row's margins outside it (2026-10-31): an atLeast height floors the cells' CONTENT box and an exact one is the declared height and the bottom margin, where a `<tr>`'s height is the whole row, and wedding/06's last card row, 64.8pt under margins of 2.85 and 76.55, stood 92pt where Word's is 146.8 (its cards 325pt against 379 and 333; 376.5 and 332 since, wedding/09's 373 against 375-380). A drawing hung off a paragraph so far below it that it starts past the foot of its page is left out (`HtmlWriter.MarkOffPaper`, 2026-10-31), as Word's page leaves it off the paper: judged on a floor of the flow (a line per paragraph, each table row its declared height or its margins round its tallest cell's floor) and only while that floor fits one page, so the anchor is known to be on it. wedding/08's fold rule, 341pt under its last paragraph, had held its page open past the paper. Past a page of floor the anchor's page is unknown, and a drawing hung further below its paragraph than the bottom margin is then looked up in the layout itself (`HtmlWriter.LaidOutTop`: the document laid out once, a shape found by its element and a picture by its image's bytes) and left out when it stands past the paper there: wedding/02's, 700pt under a paragraph that follows two pages of cards with no break between them, ran the export to 2217pt for 1552 of text. A cell paragraph of one face and one size, joined inline into its cell, is set on that face's line too (`HtmlWriter.CellLineStyle`, 2026-10-31): its size lifted onto a block and its Auto multiple of the face's line, as Word sets it. Inline it took the cell's line on the em, and wedding/02's "For their Bridal Shower!", 1.5 lines of Avenir Next, stood 11.9pt where the layout's is 20, each card 370pt against Word's 378 (378.2 since). Lifting paragraphs too and putting the body face's line on the `<body>` was tried on 2026-10-28 and reverted: cell content joined inline then inherited the body's taller line, and business/02's memo rows ran looser than Word's, its panel starting two rows lower than before.

> **Exporters — weights, spaces, cell margins and paragraph groups (2026-10-30).** A family that names its weight ("Avenir Next LT Pro Light", "The Serif Hand Black") is written with the family it is a weight of as its fallback and with that weight as its `font-weight`, the `<body>` included, as the resolver picks the face (`FontHelpers.ResolveTargetWeight`); a bold run in such a family is written one weight step up rather than bold, since Word thickens the named face where CSS bold would take the family's real Bold (`HtmlWriter.InlineStyle`). Without it newsletters/10's bold Light headings drew heavy bold, and menus/05's headings in The Serif Hand Black, which is not bundled, fell back to a generic sans and lost the display face's caps. A run of spaces keeps every space (`KeepSpaceRuns`: each space followed by another is no-break), where HTML collapsed newsletters/06's "S Y C A M O R E  N O T E S" to one word. A table's DECLARED `w:tblCellMar` that sets a side under Word's 5.4pt is written as padding, where only one exceeding the stylesheet's 4pt/7pt was (`NarrowsWordSides`, gated on `TableProperties.DefaultCellPaddingDeclared` so an undeclared margin keeps the stylesheet): labels/09's 26.25pt ticket stub stood in a 27pt cell padded 7pt each side and its numbers were clipped, and table_default_style's flush cells were inset. A paragraph that continues a `w:pBdr` group carries its after-spacing as bottom padding, inside the box and above the `w:between` rule as Word draws it, so the members' side rules meet (paragraph_borders). Emboss and imprint are `text-shadow`s at `TextRelief`'s offsets.


> **Contributors — under `w:doNotUseHTMLParagraphAutoSpacing` the two spacings ADD (2026-11-29).** Probed in Word 16 (`_probe_htmls` / `_probe_htmlsoff`: pairs of exact 20pt lines in compatibility mode 11, baselines read off the XPS): with the flag, after 30pt then before 20pt leaves 50pt and after 10pt then before 30pt leaves 40pt; without it, 30pt and 30pt. A contextual pair of one style still drops both halves. The paragraph carries it as `ParagraphProperties.AddsSpacingBefore`, which `ParagraphGap.Before` reads, so cells and every other gap follow. ole_chart_preview (mode 11, written by LibreOffice) opened Heading 1 11.25pt short of Word's under its empty Body Text paragraph, and lost a line to page 2: removing the flag from a copy (`_probe_ocp_flag` / `_probe_ocp_noflag`) moves Word's heading up 10.8pt. The probes of 2026-11-28 that read no difference (`_probe_htmlon` and the rest) had no `word/_rels/document.xml.rels`, so Word never read their settings part: link the part when a probe varies a setting.

#### Line Spacing `DONE`

Vertical distance between lines within a paragraph. Three modes: Auto (multiplier), Exactly (fixed), AtLeast (minimum).

- **OOXML**: `w:spacing` — `w:line`, `w:lineRule` (auto/exact/atLeast)
- **Spec**: [Line Spacing](http://officeopenxml.com/WPspacing.php)
- **Model**: `ParagraphProperties.LineSpacingMultiplier`, `LineSpacingPoints`, `LineSpacingRule`
- **Test**: `line_spacing/`, `line_spacing_at_least/`, `line_spacing_exactly/`, `EastAsianLineBoxTests`, `BlankLineHeightTests`

> **Spaces and tabs set no line's height (2026-11-25, `CanonicalParagraphMeasurer.SetsNoHeight`, `BlankLineHeightTests`).** Word sizes a line on what it shows. XPS-read on `_probe_blanks` (12pt Times New Roman lines carrying 48pt blanks, each between two 12pt marker lines, in compatibility modes 12 and 15 with identical results): every one of these lines stood 13.8pt, as a 12pt line alone — 48pt spaces between two words, one 48pt space between runs, a leading space, spaces trailing at a wrap or at the paragraph's end, a 48pt tab mid-line or trailing, with or without a dot leader. A paragraph of nothing but 48pt spaces, or a 48pt tab, takes its 12pt mark's line. A no-break space is NOT a blank: three of them at 48pt grew the line to 55.2pt, as an empty paragraph with a 48pt mark does. This is LibreOffice's `IGNORE_TABS_AND_BLANKS_FOR_LINE_CALCULATION`, which its DOCX import switches on. `Wrap` leaves spaces and tabs out of a line's pitch, and `BuildLineItems` marks a segment `Blank` when only spaces (or a leader) went into it, so it sets no ascent; the flag is kept while the segment is built because a no-break space is measured and drawn as a space and its text cannot tell them apart. Morph had grown every one of the mid-line and tab cases to the 48pt line (55.2pt). Corpus effect: one scenario moved, agendas-minutes/14, whose framed Location / Date / Time lines had stood 19.34pt tall on the pitch of their space pieces and now stand 16.59pt (Word's lines are 37px apart on the reference, Morph's went 46.5 → 40.8px); its page scored a little lower (Skia SSIM 0.9427 → 0.9412) because the block's own anchoring, which is unmodelled, now leaves its first line further from Word's (`src/todo.md`). This rule and the footer and column-break rules beside it moved no page count.

> **An East Asian face is set in a box 1.3 times its own (2026-10-11, `_probe_eaheight`, on two base documents; `EastAsianLineBoxTests`).** Whatever the text — the probe's is Latin — a face whose `OS/2.ulCodePageRange1` names an East Asian code page (bits 17 to 21: JIS, simplified Chinese, Korean Wansung, traditional Chinese, Korean Johab; `FontMetrics.EastAsian`) takes a line box of 1.3 × its own, the extra shared evenly above and below the text. Three explicit lines at the top of a page per face, at 24 and 48pt:
>
> | Face | Its own box (em) | Word's single pitch (em) |
> | --- | --- | --- |
> | Arial (control) | 1.1499 | 1.1513 |
> | Microsoft YaHei | 1.3198 | 1.7133 |
> | Microsoft YaHei UI | 1.2700 | 1.6510 |
> | MS Gothic, Batang, SimSun | 1.0000 | 1.3004 |
> | Microsoft GothicNeo | 1.1968 | 1.5573 |
> | Malgun Gothic, Microsoft JhengHei | 1.3301 | 1.7263 |
> | Meiryo, Yu Gothic | — | 1.6760 |
>
> The face's own leading is not in the box: Yu Gothic's tables ask for half an em on a cell of 1.2871, and its 1.6760 is, within the probe's rounding, 1.3 of the cell alone (`The_faces_own_leading_is_not_in_it`; set at 2.08 until 2026-12-24). The first baseline sits half the extra lower than the face's own would (YaHei 24pt at 51px on the 120-dpi grid: its 43, and 8 of the 15.8 extra; 48pt at 100px), a 1.5 multiple stacks on the 1.3 box and leaves that baseline alone (2.5771 em), an at-least rule follows the auto pitch, and an exact rule is exact. A template whose theme names Microsoft YaHei for its Latin headings gets all of it: business-plans/12 sets every section heading in it, and each sat 4.7pt high with the rule under it 10pt high (eleven pages from 12–22 mean grey levels to 2–5).

> **Contributors**: Auto mode multiplies the font's full hhea line box (ascent + descent + line gap) with no extra floor or leading correction, verified against Word XPS baselines. Document grid line pitch enforced when >= 20 page break markers detected. An empty paragraph's line takes the paragraph mark's style-resolved formatting (`ParagraphProperties.ParagraphMarkRunProperties`, from `w:pPr/w:rPr`), matching Word. Inside a table cell, header or footer the resolved mark is omitted (its line-height rules are entangled with exact-row clipping and the end-of-cell mark collapse), and the mark's size and face come from `ParagraphMarkFontSizePoints`/`ParagraphMarkFontFamily` instead — resolved through the style chain even for a bare `<w:p/>` with no pPr at all (2026-09-06, `BareParagraphMarkTests`): letters/13 separates its cell-held letter paragraphs with such spacers under a Posterama 11 docDefaults, Word's XPS steps 29.42pt across each (two 14.7pt lines), and measuring them at the record's default face lost 1.2pt per spacer until the body sat a line up the page by its signature. See `TextRenderer` line spacing logic.
>
> **Where Word's built-in paragraph defaults stand, and under what (2026-10-11, `_probe_styleline_a` to `_e`, `BuiltInParagraphDefaultsTests`).** Five packages differing only in their styles part's defaults, each paragraph's pitch and after-spacing read off the XPS baselines (12pt Calibri: 17.1pt a line under the built-in 278/240 multiple, 14.7pt single). The built-in defaults — line 278/240 and 8pt after — are in force when the package has no `w:docDefaults`, or has them with no `w:pPrDefault` element, and they then stand under EVERY style exactly as a declared `w:pPrDefault` would: a style based on an undefined Normal, one with no `w:basedOn`, one declaring only `w:spacing/@w:after` (which replaces the 8pt and leaves the multiple) and one declaring nothing. Whether the package defines the default paragraph style makes no difference. An EMPTY `w:pPrDefault` is single-spaced with nothing after. Two things were wrong until then: a style fell back to a flat 1.0 where no docDefaults declared a line (complex_spacing's `CustomStyle1` paragraphs sat at single spacing, 4px a line tight), and a rule that a defined Normal suppresses the built-in, read off four fixtures that all carry an empty `w:pPrDefault`, which is what makes them tight.
>
> **The line pitch itself is NOT grid-quantised; each baseline snaps to the 120-dpi grid as the fractional pitch accumulates.** Word-measured 2026-08-30 (`_probe_pitch2`, 45-line Calibri blocks across twelve sizes and three multipliers, baselines read from XPS `Glyphs` origins): every block's 44-gap mean pitch equals the NOMINAL fractional pitch (12pt at line 278: mean 16.976pt against nominal 16.968; 13pt single: 26.47px mean, refuting the rounded-em model's 26.85), while consecutive deltas alternate between the two adjacent whole-pixel values (16.8pt/17.4pt at 12pt-278) — the signature of accumulate-then-round-nearest, with a small ~0.025pt/line creep in the XPS numbers. Morph's unsnapped fractional advance therefore matches Word's cumulative position to under half a grid pixel at every line, and no per-line pitch rounding should ever be introduced — the modal delta (16.8pt) is an artifact of the alternation, not the pitch.
>
> **An auto multiple divides its box asymmetrically, and only in one direction** (`CanonicalTextMeasurer.LineAscentPoints`, pinned by `CanonicalMetricsTests.Line_ascent_scales_only_when_the_multiple_compresses`). Word-probed with `_probe_linemultiple` — 48pt Aptos paragraphs at multiples 0.6/0.7/0.8/0.9/1.0/1.158/1.25/1.5, bracketed by reference lines with every spacing zeroed so the boxes stack exactly, and baselines read from the XPS `Glyphs` origins rather than from ink:
>
> | multiple | 0.6 | 0.7 | 0.8 | 0.9 | 1.0 | 1.158 | 1.25 | 1.5 |
> | --- | --- | --- | --- | --- | --- | --- | --- | --- |
> | height | 34.87 | 40.23 | 46.86 | 52.26 | 58.29 | 67.86 | 72.68 | 87.69 |
> | ascent | 26.51 | 30.70 | 36.13 | 40.33 | 44.53 | 45.10 | 44.50 | 45.10 |
> | descent | 8.36 | 9.53 | 10.73 | 11.93 | 13.76 | 22.76 | 28.18 | 42.59 |
>
> The height is the natural pitch times the multiple throughout (h/natural 0.598 … 1.504). The ascent is NOT: **expanding leaves it at the natural value and puts every extra point below the baseline**, while **compressing scales it with the box** (a/natural 0.595 / 0.689 / 0.811 / 0.906 against the multiple). Keeping the natural ascent in both directions — which is what this did until 2026-08-12 — leaves compressed text `ascent × (1 − multiple)` too low inside its own box: 9.2pt on `business-plans/13`'s 0.8× cover title, whose ink measured exactly 19px low before and lands within 1px of Word after (Skia 1251–1328 and PDF 1252–1328 against Word's 1252–1329). Worth **Skia −0.195 / PDF −0.192 over 38 scenarios**, no page-count change; ImageSharp read +0.023 at the time for a painter reason, not a layout one — its painter top-anchored text and subtracted SixLabors' own ascender, which is not where SixLabors puts the baseline either; since 2026-09-04 it draws with `TextBaseline.Alphabetic` at the engine's baseline like the Skia and PDF painters.
>
> One residue the same probe measured but did not fix: **Word's first line on a page is 0.6pt shorter than the rest**, which the probe sees as a one-off at the top of the page. (Its other residue — a natural ascent ~0.08 em large — is the baseline rule below; the 44.53 in the ascent column is that probe's reference-line subtraction, and reads 45.0 against the page margin.)
>
> **Where the baseline sits inside the box: the line box minus the descent, with the line gap ABOVE the text** (`FontMetrics.BaselineAscentUnits`, pinned by `BaselineAscentContractTests`). Word-measured 2026-09-04 with `_probe_baseline` / `_probe_baseline2`: 23 faces at 24, 48 and 96pt, one face and size per page with every spacing zeroed, the first baseline read from the XPS `Glyphs` origin against the top margin. The descent is the same metric family the box is built from — `usWinDescent`, or `−sTypoDescender` when USE_TYPO_METRICS is set — so the baseline honours the flag exactly as the pitch does. Before this the baseline was `usWinAscent` for every font, a rule that had coincided with Word only on faces with no leading. Pixels on Word's 120-dpi grid, first baseline below the margin, Word against the two candidate models:
>
> | face | flag | 24pt Word / box−desc / usWinAscent | 48pt | 96pt |
> | --- | --- | --- | --- | --- |
> | Aptos | typo | 38 / 38 / 40 | 75 / 75 / 81 | 150 / 150 / 162 |
> | Calibri | win | 38 / 38 / 38 | 77 / 77 / 76 | 152 / 152 / 152 |
> | Arial | win, 67-unit hhea gap | 38 / 38 / 36 | 75 / 75 / 72 | 150 / 150 / 145 |
> | Times New Roman | win, 87-unit gap | 37 / 37 / 36 | 75 / 75 / 71 | 149 / 149 / 143 |
> | Bahnschrift | typo, 410-unit typo gap | 40 / 40 / 40 | 80 / 80 / 80 | 159 / 159 / 159 |
> | Gabriola | typo, 0.7 em typo gap | 55 / 55 / 48 | 111 / 111 / 95 | 221 / 221 / 191 |
> | Baskerville Old Face | win, no gap | 36 / 36 / 35 | 70 / 70 / 71 | 142 / 142 / 141 |
>
> Every one of the 68 face/size rows lands on `round(box px) − round(descent px)` except three that Word places one pixel higher (Verdana 96pt, Book Antiqua 48pt, Century Schoolbook 96pt — a .53–.59 descent fraction rounded down where Aptos's .54 rounds up; no single threshold on either term fits all 68, and VDMX is not it either: Trebuchet's VDMX yMax is 79 at 80 ppem where Word sits at 75). `round(ascent + gap)` misses ten rows, Calibri 48pt among them (77 against its 76.17). Bahnschrift is the trap that kept `usWinAscent` alive: its typo ascender plus typo gap equals its usWinAscent, so a flagged variable font agreed with the wrong rule. The engine quantises the descent to the grid and keeps the box fractional (`FontMetrics.BaselineAscentPoints`), since the box's snap is the per-line accumulation described above. Compressed multiples still scale this ascent: Word's 0.9× Aptos 48pt baseline is 67.2px against 75 × 0.9 = 67.5, not (0.9 × 97.66 → 88) − 23 = 65. Landing it, with the ImageSharp painter moved onto the engine's baseline in the same change, read **Skia −0.214 / PDF −0.209 / ImageSharp −1.710** summed over 661 pages (161 / 171 / 333 scenarios closer to Word against 146 / 149 / 59 further, the largest single regression +0.012), page counts unchanged on all three.
>
> **The mark's SIZE and FACE both inherit even when its `w:rPr` is partial.** A mark that names a font but no `w:sz` still takes its size from the paragraph style chain, exactly as a run would; only when the chain is silent too does the document default apply. Inside a table cell this is the entire line height, because the cell path omits `ParagraphMarkRunProperties` (see "Hide Cell Mark") and an empty cell has no leading run for `MarkProperties` to fall back on — so the mark size is all `CanonicalParagraphMeasurer` has left. Reading only the direct `w:sz` child left those marks at the `RunProperties` record's 11pt default: `business-plans/15`'s cost table has value cells carrying `<w:rPr><w:rFonts w:ascii="Univers"/></w:rPr>` and no size, so every row was sized off an 11pt mark rather than the 9pt `Normal` resolves, making single-line rows 5px too tall at 150dpi and accumulating ~46pt across 21 rows — enough to tip content onto the next page.
>
> Word-probed by bisection over the real table (each variant the same package with one thing changed): removing `w:cnfStyle`, switching `w:tblLayout` to autofit, and neutralising the inherited `w:line`/`w:spacing` all left the gap intact, and sweeping `w:after` over 0/60/120 twips moved Word and Morph on the same slope — so neither conditional formatting, nor the layout mode, nor the spacing was responsible. Localising the surplus put it entirely BELOW the text (Word 6–11px, Morph 12–16px) with the space above and the ink itself matching, and extrapolating the sweep to zero spacing left a 7px line-box difference — 28px against 21px, i.e. 11pt where 9pt was due. Adding an explicit `w:sz` to those marks made Morph's rows match Word's exactly (35px against 35px), which pinned it. Fixing it moved the corpus AE sum by **−1.19**, `business-plans/15` alone by −1.07.
>
> The FACE resolves the same way and for the same reason: an auto line box comes straight from the font's metrics, so a chain-SIZED mark measured against the record's default face still gets the pitch wrong. `ParagraphMarkFontFamily` takes an explicit `w:rFonts/@w:ascii` (theme references resolved through `ResolveRunFontFamily`) and otherwise the chain's face. The common shape needing it is an `rFonts` that names only `w:eastAsiaTheme`/`w:cstheme` — `business-plans/13` has 189 of those and 316 more marks declaring `w:sz` with no `rFonts` at all, so in both groups the ascii face has to come from the chain. Worth **−0.24** across 37 scenarios, `newsletters/06` alone −0.12; the largest counter-move is `newsletters/05` at +0.0085 spread over 12 page-metrics, which crops show as sub-pixel.
>
> Note this did NOT resolve `business-plans/13`'s own +0.069 from the size fix, which was the reason to look at the face — that scenario's metrics are untouched by it, so its residual has some other cause and is still open. The PDF backend applies the same three rules in `PdfTextEngine` (per finished line, on blank explicit-break lines, and on empty-paragraph mark lines), mirroring the raster `CalculateLineHeight`.
>
> **A mark gets what it leaves undeclared from the same ladder as a run with no `w:rPr` (2026-09-30).** `ParseParagraphProperties` resolves the mark's size and face through `ParseRunProperties(null, …)`: the document defaults, then inside a styled table the table style's rung, then the paragraph style chain. A style id the styles part does not define, or a package with no styles part at all, falls to the document defaults, just as a run's does. Reading the paragraph style chain alone missed the table style's rung and both fallbacks, so the mark measured at the `RunProperties` record's default face and 11pt. COMPASS's stocktake summary hits both at once: its cells name a `TBLText` style the package never defines, and the table style carries the 9pt. Every row with an empty cell came out 1.13pt taller than Word's, whose 9pt Segoe UI Semilight mark is an 11.97pt line against the engine's 13.43pt (read off Word's own layout of the report over COM). In the corpus it moved three documents whose empty cell paragraphs had nothing on the paragraph chain to resolve against. `table_layout_tall_row` and `table_two_column_layout` have no styles part: their spacer cell paragraphs, an empty `<w:t/>` run the parser drops, had measured at Aptos 11 among text set at the style-less default, Calibri 12. Both came closer to Word: page error Skia 0.0263 → 0.0222 and PDF 0.0287 → 0.0242 on the first document's page 2, and Skia 0.0256 → 0.0200 and PDF 0.0264 → 0.0208 on the second's only page. `complex_tables` defines no Normal style, so its empty cells now take the Arial 12 of its docDefaults; its page 1 is neutral (Skia 0.3668 → 0.3669, SSIM 0.6807 → 0.6817), since that page already holds different content from Word's. `TableStyleInheritanceTests` pins the table-style and undefined-style cases.
>
> **A mark's own character style is a rung of that ladder (2026-12-16).** A mark whose `w:rPr` names a `w:rStyle` takes that style's size and face. The style ranks above the paragraph style chain and below the mark's own `w:sz` and `w:rFonts`, as it would for a run (`ParseParagraphProperties`). `newsletters/04`'s page-3 byline cell ends with an empty paragraph whose mark names the 12pt "Brown Author Name" style and nothing else. Word stands it as a 12pt line. Its XPS put that line's baseline 15.6pt below the byline's, at 12pt Euphemia's 13.2pt ascent below the line's top, and the next line 15.03pt further on. Morph had measured the mark at the chain's 11pt, so every line after it stood 1.7pt high, the page's grey table and its rows included; they are now within 0.45pt (page 3's SSIM 0.81 to 0.87 on Skia). `wedding/04`'s checklist pads its rows with empty cells whose marks name a 12pt character style, and its first page went from 0.917 to 0.944. Only cells, headers and footers needed it. Everywhere else the mark is resolved whole through `ParseRunProperties`, which already applies the style.
>
> **Inline images are not scaled by the Auto multiplier.** The multiplier applies to the text line box only; an inline image contributes its height unscaled and the line takes `max(imageHeight, textHeight × multiplier)` — see `AutoLineHeight` in each raster `TextRenderer`. Verified against Word by sweeping `brochures/06`'s docDefault `w:line` from 1.15 to 1.50: its two image-bearing table rows grew 1.3% and 3.4%, where scaling the image would predict 30%; fitting the sweep gives `row = 211.6px image + 22.6px text line × multiplier` with residuals under 1px. `PdfTextEngine` has always modelled this (an image item keeps its raw height while text runs get `rawHeight × multiplier`). Note the rule has to hold in BOTH the render path (`CalculateLineHeight`) and the table-cell measurement path (`LayoutParagraphForMeasurement` → `TableLayout.CalculateCompactLineHeight`); the latter takes the caller's already-computed Auto height precisely so the two cannot drift apart again.
> **The spacing rule also decides what a line must get inside the bottom margin.** `auto` has to fit its NATURAL box — the font's single-spaced pitch — and only the leading an expanding multiple adds under the baseline may hang past the margin (`LaidOutLine.Overhang`); a compressing multiple fits its whole, smaller box. `exact` and `atLeast` both reserve the whole line box. Word-probed 2026-09-30 by sweeping the band across a page's second line (`_probe_fit*`: Aptos, Times New Roman, Tahoma and Calibri at 11/22/24/48pt, multiples 0.5 to 2.0, separate paragraphs and `w:br` lines, compatibility modes 14, 15 and none — identical in all three): every threshold lands within 0.4pt of min(box, natural box), and the engine agrees with all 1,435 cases. At 2.0 a 48pt Aptos line needs 58.6pt of its 117.2pt box; at 0.5 a 24pt one needs its whole 14.6pt.
>
> The rule this replaced — the BASELINE clearing the margin — was fitted to three renders read against a content bottom assumed to be 720pt. One was misread: `image_wrap_square`'s sixth column line (box ending at 724.36) sits on a page that opens in a section with a 0.5in bottom margin, and a continuous break does not bring in the next section's margins until the following page (Section Break: Continuous) — its real bottom is 756pt. `business-plans/09` lost the leniency's luck: its page 2 runs ~20pt low of Word (upstream drift, `src/todo.md`), so an empty paragraph Word keeps there now moves to page 3.
>
> **`atLeast` follows `exact`, not `auto`, and does so categorically** — probed three ways after the natural assumption proved wrong. Word keeps 41 lines at a declared 15.5pt where the lenient reading takes 42, and 30 at 21pt against 31. The case that fixes the shape of the rule is a declared 10pt that LOSES to Calibri's natural 13.4277pt pitch: Word keeps 44 against 45, so it is strict even where the box is the font's own and identical to what single `auto` produces. The leniency therefore belongs to the `auto` rule itself rather than to how the box was derived, which makes the test `rule != Auto` rather than any comparison of the declared value against the natural pitch. `Fragmenter.PlaceParagraph` implements the split; `CanonicalFragmenterTests` pins every branch, since no corpus document breaks a paragraph inside the narrow window where the readings disagree.
>
> **Where the baseline sits inside an `exact` or `atLeast` box** (settled 2026-08-19 by the fixtures themselves, which sweep 12/18/24/36pt against Word's references): an EXACT box hard-sets the baseline at **80% of the declared height**, whatever the font's natural ascent — the rule LibreOffice implements for Word compatibility (`itrform2.cxx`) — and an AT-LEAST box that grows past the natural pitch anchors its ink at the BOTTOM, the whole excess landing above the text. `CanonicalTextMeasurer.LineAscentPoints` carries both. Keeping the natural ascent left `line_spacing_exactly`'s band gaps at 42/54/67px against Word's 51/65/87 (the 0.8 rule predicts 51.7/64.2/86.7) and `line_spacing_at_least`'s at 47/55/66 against Word's 55/66/92 (bottom-anchoring predicts 54.1/66.7/91.7); with both rules the two fixtures match Word's band starts within 1px at every magnitude.
>
> **Consumers**: Single (1.0), 1.5, and Double (2.0) spacing all supported. Exactly mode fixes line height; AtLeast sets a minimum.


#### Document Grid `DONE`

A section's line grid: lines of text take whole grid pitches, as East Asian documents set them.

- **OOXML**: `w:sectPr/w:docGrid` (`@w:type` `lines` / `linesAndChars` / `snapToChars`, `@w:linePitch`), `w:pPr/w:snapToGrid`, `w:compat/w:adjustLineHeightInTable`
- **Spec**: [DocGrid](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.docgrid)
- **Model**: `ParagraphProperties.SnapToGrid`, `ParagraphProperties.GridLinePitchPoints` (the pitch the paragraph's lines snap to, 0 when they do not)
- **Parse**: `DocumentParser.GridLinePitchPoints`, `SnapsToGrid`
- **Layout**: `CanonicalTextMeasurer.GridLine`, applied by `CanonicalParagraphMeasurer.OnGrid` to both `LayoutLines` and `LayoutLineContents`
- **Test**: `document_grid_lines/`, `document_grid_table/`, `DocumentGridTests`

> **Word-probed (2026-10-21, `document_grid_lines` at a 36pt pitch and again at 25pt and as
> `linesAndChars`, `document_grid_table`, baselines from the XPS).** An auto line's natural height
> rounds up to whole pitches, and the text is centred in the box by its
> natural height: at 36pt, 12pt and 30pt Arial take one pitch, 40pt two and 72pt three; at 25pt,
> 30pt and 40pt take two and 72pt four; 1.5 lines take 54pt at 36 and 37.5pt at 25. Every baseline
> lands within 0.15pt of the natural ascent plus half the slack. An exact line lays out
> as off the grid, as does a `snapToGrid="0"` paragraph; spacing in twips is not rounded. The grid
> sets heights only — lines stack from where the block before them ended, not from grid lines
> fixed on the page. `linesAndChars` lays lines out exactly as `lines` (character pitch is not
> modelled). A header's paragraphs never snap, and a table cell's only under
> `adjustLineHeightInTable`; the parser keeps footers and notes off the grid too.
>
> Styles are resolved once for the document, so the grid every paragraph snaps to, and the line
> its line units count in, is the body's own `w:sectPr`'s — exact for a document with one grid,
> which no corpus document contradicts (none has a typed grid at all). An untyped
> `<w:docGrid w:linePitch="360"/>` is Word's stored default and lays nothing out.


> **Contributors — a multiple adds nothing to text that takes as many grid lines already (2026-12-27, Arial at 12, 24, 36 and 48pt on grids of 15.6, 18 and 36pt, at multiples of 0.5 to 4).** A line is the grid lines its text takes, or its multiple of ONE grid line where that is more: 24pt on a 15.6pt grid is two of its lines, 31.2pt, at every multiple up to 2, then 39 at 2.5 and 46.8 at 3, and 48pt is four at them all. Nor is a line ever shorter than the grid lines its text takes: 12pt at 0.8 is one. Morph took the multiple of them all, 46.8pt for 24pt text at 1.5. An at-least line is no shorter than they are either: 24pt at least 30pt is 31.2pt on the 15.6pt grid (`CanonicalTextMeasurer.GridLine`, `CanonicalParagraphMeasurer.OnGrid`, `DocumentGridTests`).
>
> **Contributors — an at-least line on the grid (`_probe_gridleast`, 2026-11-28).** On a 36pt line grid Word keeps an at-least line's text where a single grid line would set it, that line at the foot of the box and the rest of the box above: a 50pt at-least line of 12pt Arial has its baseline 37.1pt down (the grid line's 23.0 under the box's other 14pt) and a 70pt one of 24pt 61.4, where off the grid both stand at their boxes' feet (47.3) as Word's at-least lines always do. The box itself is the at-least height in both (document_grid_lines' notes). `CanonicalParagraphMeasurer.OnGrid` places it so; document_grid_lines' "I0 least1000" stood 23px low.

#### Contextual Spacing `DONE`

Suppresses spacing between paragraphs of the same style.

- **OOXML**: `w:contextualSpacing`
- **Spec**: [ContextualSpacing](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.contextualspacing)
- **Model**: `ParagraphProperties.ContextualSpacing`
- **Render**: `Fragmenter` (flow arm and cell arm), `TableHeightCalculator.MeasureCellHeight`
- **Test**: `CanonicalContextualSpacingTests`, `TableRowHeightRulesTests`, `ContextualSpacingAtTablesTests`

> **Across a table's boundaries the next paragraph is still the next paragraph in the document (2026-10-11, `_probe_cellctx`).** One-row tables of 10pt Arial with 24pt after, the row's rules read against the baselines either side of them:
>
> | Case | Word |
> | --- | --- |
> | An only cell ends on a contextual default-style paragraph | bottom rule 2.3pt under the baseline: the after is dropped, whatever follows the table |
> | The same without the flag | 26.3pt under: kept |
> | The same in a style that is NOT the default | 26.4pt under: kept |
> | A first cell ends on it, the second cell opens in the same style | 2.3pt: dropped |
> | … the second cell opens in another style | 26.5pt: kept |
> | A contextual paragraph ahead of a table whose first cell opens in its style | top rule 2.6pt under its baseline: dropped, for an ordinary table and a floating one alike |
>
> So a paragraph that ends a cell weighs its after against the first paragraph of the next cell, and the row's last cell against the mark that ends the row, which counts as a paragraph of the default style (`ParagraphGap.DropsCellEndAfter`, applied in `TableHeightCalculator.MeasureCellHeight` and the cell placement); and a paragraph ahead of a table weighs it against the table's first cell's first paragraph (`ParagraphGap.BeforeTable`) — for a floating table too, whatever the style of the paragraph it is anchored to, which comes after it. letters/01 is the corpus case on both counts: its header table floats under a contextual paragraph of its first cell's style and ends on one, and stood 8pt low with everything under it 16pt low. Not probed: the space-BEFORE of a cell's first paragraph against the previous cell's last.

> **Contributors**: Each paragraph that opts in drops its OWN half of the gap against a neighbour of the same style: its space-after against the paragraph that follows, its space-before against the one that precedes. The rule lives once in `ParagraphGap` and is applied by the flow, the cell placement, the keep-with-next measure and `TableHeightCalculator.MeasureCellHeight` alike.
>
> **The rule, as Word answered it (2026-10-11, `_probe_ctx` and `_probe_ctx2`).** Nineteen pairs and chains of single-line paragraphs at 10 to 50pt of spacing, baselines read off the XPS, four of them again inside table cells. Word lays a paragraph's after down when the paragraph ends and gives the next one only the EXCESS of its before over that after, which is why the two read as `max(after, before)`. `w:contextualSpacing` removes a paragraph's own half and nothing else, and the excess is still taken over the first paragraph's DECLARED after, dropped or not:
>
> | first: after | second: before | neither opts in | both | first only | second only |
> | --- | --- | --- | --- | --- | --- |
> | 30 | 20 | 30 | 0 | 0 | 30 |
> | 10 | 40 | 40 | 0 | 30 | 10 |
>
> Two paragraphs of different styles keep `max` whatever they opt into; an unstyled paragraph and one naming the default style are the same style (`ParagraphProperties.ResolvedStyleId`); the flag is inherited from a style. A rule that BOTH paragraphs must opt in stood until then, which gives the same answer only when they do: complex_spacing's Combination 7 sat 34pt low and its follower 42pt lower still, and letters/02 and letters/03 half a line low, until it went.
>
> **Exporters**: the HTML export applies the same per-paragraph rule as the engine (`HtmlExporter.WithContextualSpacing`, on `ParagraphGap.StyleKey`): a contextual paragraph drops its `margin-bottom` against a following paragraph of its style — letters/10's recipient block declares 18pt-after on every line and renders tight in Word — and its `margin-top` against a preceding one. Only the after half was dropped until 2026-10-12, so a style that separates its lines with a large space-BEFORE kept it between them: business-plans/10's two cover lines carry 342pt before each, and the second fell off the cover art onto the white page beneath it, white on white. The browser's margin collapse supplies Word's `max(after, before)` for what is left, and where the first paragraph dropped its after the second one's before is cut down by the DECLARED after, as Word takes it (`HtmlContextualSpacingExportTests`). Cell paragraphs written inline with `<br />` carry no margins and are untouched by this.
>
> **Two rules the cell path learned the hard way (2026-08-08).**
>
> 1. **Measure and placement must apply the collapse alike.** `TableHeightCalculator.MeasureCellHeight`
>    sizes the row and `Fragmenter`'s cell arm positions the content inside it; for a while only the
>    latter collapsed, so a contextual block was drawn tight in a row sized as if every suppressed gap
>    were paid, and the surplus sat as dead space below the content. `letters/04`'s address block —
>    four 18pt-after `RecipientAddress` paragraphs in the last row of the header table — carried 54pt
>    of it, measured band-to-band (Word's address-to-salutation gap 53.28pt against the engine's
>    107.04pt), and pushed the salutation, the signature and the footer contact strip down the page by
>    exactly that much; the strip landed inside the navy footer band. With the rules aligned every
>    landmark on that page sits within 2px of Word's.
> 2. **Non-paragraph content separates the paragraphs either side of it.** The suppression is against
>    the immediately preceding/following PARAGRAPH, so a drawing between two same-style contextual
>    paragraphs keeps them apart. Both paths once filtered non-paragraph elements out and left the
>    survivors looking adjacent: `wedding/08`'s cell is Title, an inline oval (a `WordArtElement`),
>    Title, and collapsing across the oval pulled "GROOM'S FULL NAME" and everything below it 8pt up
>    the page.
>
> The corpus adjudication for the pair: 23 pages better, 6 worse, mean SSIM 0.8359 → 0.8474, no
> page-count changes. Of the six, `resumes/19`'s three ImageSharp pages move ±0.0009 while Skia and
> PDF improve on the same pages (rasterisation noise), and `letters/01` is the fidelity audit's
> documented new-ink offset penalty — its whole-page metric is dominated by the large-area colour
> error on its decorative bands, while direct measurement of the text rows shows the layout moving
> much closer to Word (best-alignment offset 137px → 53px, residual 30570 → 26735; its recipient
> block goes from 120px below Word's to 37px).


### 2.3 Indentation


#### First Line Indent `DONE`

Indents the first line of a paragraph from the left margin.

- **OOXML**: `w:ind` with `w:firstLine` (in twentieths of a point)
- **Spec**: [Indentation](http://officeopenxml.com/WPindentation.php)
- **Model**: `ParagraphProperties.FirstLineIndentPoints`
- **Test**: `first_line_indent/`, `NumberingIndentTests`

> **Contributors — a style's own first line over its list's hanging indent (2026-11-28).** The same holds a level up: a style that names its list and states `w:firstLine` replaces the level's hanging indent with it (`StyleIndentBeforeList`'s FirstLine). resumes/14's List Bullet (left=288 firstLine=0, level left=2520 hanging=360) sets its bullets at 288 and their text at the next default stop, where keeping the level's hanging stood both 38px left of Word's. A right-aligned numeral that then ends at the LeftIndent, with no hanging indent to set a stop there, keeps its text at the LeftIndent all the same: agendas-minutes/14's List Number (left=288 firstLine=0, its level's "I." right-aligned) sets "CALL TO ORDER" at 288, right after the numeral (`CanonicalParagraphMeasurer.MarkerPlacement`), where a left-aligned marker's text goes on to the next default stop.

> **Contributors — `w:firstLine` and `w:hanging` are one value (2026-11-28).** Where the first line stands against the rest is one setting, as Word's Paragraph dialog has one Special box for both, so a `w:ind` that states either replaces the other it inherits, from a base style, the paragraph's style or its list level, and `w:hanging` wins where one element states both (§17.3.1.12; no corpus `w:ind` states both). `ole_chart_preview`'s Heading 1 states `left=0 firstLine=360` over its list level's `left=792 hanging=432`: Word sets the first line 0.25in in and the second at the margin, where keeping the level's hanging as well left the first line 72 twips out in the margin (`DocumentParser.FirstLineOf`, used by the style ladder and the paragraph's own `w:ind`, and a paragraph's `w:firstLine` counting as its hanging over the list level's).


#### Hanging Indent `DONE`

All lines except the first are indented. Used for list items and bibliography entries.

- **OOXML**: `w:ind` with `w:hanging`
- **Model**: `ParagraphProperties.HangingIndentPoints`
- **Test**: `hanging_indent/`, `NumberingIndentTests`

> **Contributors — numbering off sheds the numbering's indent (2026-09-06).** A style declaring `w:numPr` beside a `w:ind` carries LIST indentation, and a style (or a paragraph) that switches that numbering off with `w:numPr/w:numId="0"` drops the indent with it, falling back to the nearest unnumbered ancestor's. business-plans/08's Title is `basedOn` its numbered Heading 1 (`w:ind w:left="720" w:hanging="720"`, `w:numId="9"`) and sets `numId=0`; Word's XPS puts both title lines — "Business" and, after a `w:br`, "proposal" — at x=60.05, the cell's own edge, where the inherited hanging indent had put the second line 36pt in. `DocumentParser.ExtractStyleParagraphProperties` tracks which styles' indents are numbering-bound (`styleIndentBound`: declared beside active numbering, or inherited from such a style unchanged) and each style's unbound fallback (`styleUnboundIndents`); the orphaned-numPr rule that already skipped a style's OWN indent now also resets the inherited one, and `ParseParagraphProperties` applies the same reset for a direct `numId=0`. A paragraph's own `w:ind` still overrides.


#### Left / Right Indent `DONE`

Indents the entire paragraph from the left and/or right margin.

- **OOXML**: `w:ind` with `w:left`, `w:right`
- **Model**: `ParagraphProperties.LeftIndentPoints`, `RightIndentPoints`
- **Test**: `left_indent/`

> **Contributors — a style that switches numbering off keeps its own indent (Word-probed 2026-10-12, `_probe_numoff`).** A style whose `w:numPr` names `numId` 0, or no `numId` at all, drops the indent its BASE declared beside live numbering and then applies its own `w:ind` like any other style. Read off the XPS against a base style numbered at `left=1440 hanging=720`: based on it with `numId=0` and no `w:ind`, both lines of a wrapped paragraph stand at the margin; with `left=2160` the text starts at 108pt with no hanging; with `left=2160 hanging=720` the first line starts at 72pt and the second at 108pt; and a style based on nothing numbered, with `numId=0` or with only a `w:ilvl`, and `left=1440` starts at 72pt. The own indent used to be thrown away with the numbering, which set resumes/07's "College info" lines (based on List Bullet, `numId=0`, `left=360`) at the margin (`DocumentParser`, style paragraph properties; `NumberingOffStyleIndentTests`).


### 2.4 Pagination Control


#### Page Break Before `DONE`

Forces the paragraph to start on a new page.

- **OOXML**: `w:pageBreakBefore`
- **Model**: `ParagraphProperties.PageBreakBefore`
- **Test**: `page_breaks/`

> **Contributors**: The property inherits from styles like every other pagination property — a
> parser comment long claimed Word only honours it inline, and Word refuted that directly
> (probes `_probe_bp10_nointro`/`_nokeep`, 2026-08-07): a Heading1 paragraph whose only
> `pageBreakBefore` is the style's breaks the page, with or without the style's `keepNext`.
> The inline element is an on/off toggle over the style value — bare presence turns the break
> on, `w:val="0"` suppresses an inherited one (`_probe_bp10_pbboff`). `business-plans/10`'s
> "Campaign Sign-off" page rides on the style-level break; before the fix the engine
> reproduced that page boundary only through an accident of whole-table pagination, and the
> fit-routing change exposed the miss.
>
> **A page it starts is kept (2026-09-30).** The page a page-break-before paragraph opens is a
> deliberate one, like an explicit break's, so `FinishPage`'s blank-page drop no longer takes it:
> two empty page-break-before paragraphs in a row give Word a page holding only the first. Read
> off Word's own layout of COMPASS's stocktake report, whose last commitment and appendix are
> separated by exactly that pair — Word's appendix opened a page later than the engine's, putting
> every TOC entry after it one low.
>
> **Its space-before at the head of that page depends on the compatibility mode (2026-10-11).**
> Word-probed with `_probe_pgbrk` and `_probe_pgbrk_m11` / `_m12` / `_m14` / `_m15`, the first
> baseline of each page read off the XPS: in modes 14 and older the paragraph keeps the EXCESS of
> its space-before over the previous paragraph's space-after — 36pt before lands it 16.2pt down the
> page after a 20pt after, 36pt down after none, and nowhere after 50pt — and in mode 15 it keeps
> nothing. A page opened by a next-page section break keeps the excess in every mode, and one
> opened by a `w:br` page break keeps nothing in either, whether the break has a paragraph to
> itself or ends the previous paragraph's run. A paragraph that opts in to contextual spacing
> against a same-style paragraph on the page before keeps nothing in any mode
> (`CompatibilitySettings.KeepsSpacingBeforeAfterPageBreakBefore`, `Fragmenter.PlaceParagraph`,
> `CanonicalContextualSpacingTests`). complex_spacing's Combination 6 is the corpus case.


#### Keep With Next `DONE`

Prevents a page break between this paragraph and the next.

- **OOXML**: `w:keepNext`
- **Model**: `ParagraphProperties.KeepNext`

> **Contributors**: A placement rule in the `Fragmenter` (`KeepsWithNext`, `KeepAfter`, and the keep checks in `PlaceParagraph` / `PlaceTableRowByRow`), pinned by the keep tests in `CanonicalFragmenterTests`. The deleted raster and PDF renderers approximated it pairwise; the engine did not honour it at all until 2026-09-30. Modelled on Word's own pagination, probed over COM (a probe document built in Word, each paragraph's and row's page read back, 2026-09-30):
> - a kept paragraph that can split carries only its widow tail over with what follows — six lines went 4/2, four went 2/2, one line crossing without widow control — and one that cannot (three lines under widow control, or keep-lines) moves whole;
> - a chain of kept paragraphs moves as one, empty paragraphs included;
> - a table row keeps exactly when the **first paragraph of its first cell** does; the flag in the second or third cell, or on the first cell's second paragraph, is ignored. A kept last row goes over with what follows and the table splits before it; a table whose every row keeps moves whole;
> - nothing is kept across a page break or a page-break-before;
> - the only abandonment is a region top: a chain there is never pushed. A chain taller than a page is still pushed off a part-filled one and then breaks where it must — the old renderers' "no push when the pair cannot fit a fresh column" guard is **refuted** (sixty kept one-line paragraphs left five lines of page 1 empty).
>
> Word walks a break back to the nearest legal point before it; the engine places forward, checking at each legal point that what must follow unbroken fits. `KeepAfter` is how far past an element that run reaches — into the next element's orphan head, or through it when it cannot split and keeps with next itself — and a keep never pushes an element whole across a boundary its predecessor keeps.


#### Keep Lines Together `DONE`

Prevents a page break within this paragraph — all lines stay on the same page.

- **OOXML**: `w:keepLines`
- **Model**: `ParagraphProperties.KeepLines`


#### Widow / Orphan Control `DONE`

Prevents single lines from appearing alone at the top (widow) or bottom (orphan) of a page.

- **OOXML**: `w:widowControl`
- **Model**: `ParagraphProperties.WidowControl`
- **Render**: the raster backends look ahead at per-line heights via `LayoutParagraphForMeasurement` when a paragraph won't fit on the current page; a split that would leave exactly 1 line on either side (orphan or widow) pushes the whole paragraph instead. The PDF backend (`PdfTextEngine.Draw`) plans real line-level splits: fewer than two lines fitting at the page bottom moves the whole paragraph, a split that would carry a single line forward breaks one line earlier, and the rule is abandoned at the top of a page/column.

> **AI**: The raster pipeline cannot split mid-paragraph, so its only enforceable move is pushing the whole paragraph — a 5-line paragraph needing a 3+2 break still splits arbitrarily there. The PDF backend enforces the full Word rule (two lines minimum on each side of a split, matching `w:widowControl`'s widows=2/orphans=2 semantics), re-planning after every mid-paragraph break so paragraphs spanning several pages stay valid.


### 2.5 Paragraph Decoration


#### Paragraph Background / Shading `DONE`

Background color behind the full paragraph area.

- **OOXML**: `w:shd` within `w:pPr`
- **Model**: `ParagraphProperties.BackgroundColorHex`
- **Render (cell)**: `Fragmenter.LayoutCellFragment` — a bordered run of shaded paragraphs fills its whole border box (`FlushCellBorderRun` inserts the `PlacedShading` ahead of the run's lines, so the fill sits behind them); an unbordered shaded paragraph shades each line's band across the cell's text width
- **Export**: `HtmlExporter.AppendParagraphStyle` emits it as the `<p>`'s `background-color` (since 2026-08-19 — resumes/15's lavender name band, and the HTML-input block backgrounds in `html_inline_styles`/`html_css_colors`); the cell-block paragraph path emits it too
- **Test**: `block_quote/`, `newsletters/14` (style-cascaded shading inside a layout-table cell), `brochures/06` (shaded, bordered quote pair in a cell), `resumes/15` (PDF), `CellParagraphShadingTests`, `HtmlExporterTests.ShadedCellParagraphKeepsItsFill`

> **Contributors**: The shading cascades from the paragraph style like any pPr property (newsletters/14's DECEMBER banner is Subtitle-style shading; brochures/06's olive quote box is QuoteAlt/QuoteSource). The cell path drew no paragraph shading from the engine flip until 2026-10-01, so both of those rendered as a bare border with their white text invisible on the white page — an engine-flip orphan of the deleted renderers' `RenderParagraphInBounds`. Paragraph borders inside a cell ARE drawn (`FlushCellBorderRun`); the shading follows the same run grouping, so a `w:between`-free pair that shares borders shares one fill.


#### Horizontal Rule `DONE`

A horizontal line spanning the content width.

- **OOXML**: `w:pBdr` (paragraph border bottom only) or `<hr>` in AltChunk HTML
- **Model**: `HorizontalRuleElement`
- **Layout**: a 0.75pt `A0A0A0` line at the middle of a 6pt slot across the column (`Fragmenter`'s body dispatch). In a table cell the same slot across the cell's text, under the space after the paragraph before it as a nested table stands, and `TableHeightCalculator` sizes the row with it (2026-12-17; until then a cell's rule was dropped). The HTML parser makes a `<td>`'s blocks paragraphs, so a cell's rule comes only from a model built directly, which the exporters also write.
- **Test**: `CellFloatLayoutTests.AHorizontalRule_StandsInItsSlot`


#### Suppress Line Numbers `DONE`

Excludes this paragraph from line numbering.

- **OOXML**: `w:suppressLineNumbers`
- **Model**: `ParagraphProperties.SuppressLineNumbers`
- **Test**: `line_numbers_suppressed/`


#### Suppress Auto Hyphens `DONE`

Prevents automatic hyphenation for this paragraph.

- **OOXML**: `w:suppressAutoHyphens`
- **Model**: `ParagraphProperties.SuppressAutoHyphens`
- **Test**: `hyphenation_suppressed/`


#### Paragraph Borders `DONE`

Borders around a paragraph (top, bottom, left, right, between).

- **OOXML**: `w:pBdr` — `w:top`, `w:bottom`, `w:left`, `w:right`, `w:between`
- **Parse**: `DocumentParser.ParseParagraphProperties()` and `ParseStyleParagraphProperties()` in `Morph/OpenXml/Parsing/DocumentParser.cs`; per-edge `w:space` via `ParseBorderSpace()`
- **Model**: `ParagraphProperties.Borders` (reuses `CellBorders` for Top/Right/Bottom/Left), plus per-edge `BorderTopSpacePoints` / `BorderBottomSpacePoints` / `BorderLeftSpacePoints` / `BorderRightSpacePoints`, and `BorderBetween` / `BorderBetweenSpacePoints`
- **Render**: `Fragmenter` accumulates a border *run* (`borderRunProperties` and friends) and `FlushBorderRun` emits one `PlacedBorder` per run plus a zero-height top-only `PlacedBorder` for each internal `w:between` rule; every backend's painter strokes what the run produced, measuring and grouping nothing itself.
- **Test**: `paragraph_borders/`, `border_style_variants/`, `ParagraphBoxFlowTests`

> **What an edge that draws nothing reserves, and a bevel's flank (2026-10-28).** A `w:val="none"` edge still holds its `w:space` open beside the text and `nil` holds nothing (`BorderEdge.HoldsSpace`): `_probe_nilspace` moved the next line 6.0pt at `w:space="6"` and 19.8-20.4pt at 20, at `w:sz` 4 and 24 alike, and `nil` moved nothing at 4 or 20 on one side or all four. A `threeDEmboss`/`threeDEngrave` flank reserves 0.75pt under a 3pt core and 1.5pt from 3pt up (`BorderStroke.ParagraphLayout`): `_probe_3dbox` read both bevels 1.1-1.9pt taller than `single` from `w:sz` 4 to 22 and 3.0-3.1pt from 24 to 48. Together they took border_style_variants' section 1 from 9.6pt low of Word to within 2.4pt.

> **A box no bottom rule closes runs its sides through the after-spacing (2026-11-28).** Read off Word's page 3 of `border_style_variants` (red 1pt rules, Word's default 8pt after): the "left only", "right only" and "left + right" paragraphs draw their side rules from the box's top down to where the next paragraph starts, 8pt past the last line, while "top + left + bottom" stops its left rule at its bottom rule and leaves the after-spacing under it (`FlushBorderRun`: the `PlacedBorder` is drawn `lastAfter` taller when its bottom edge draws nothing, never past the region's foot). The shading keeps the lines' box. Morph's side rules had stopped at the last line, 16px short of Word's.

> **Three more flow rules (2026-10-11, `ParagraphBoxFlowTests`, read off Word's pages for `border_style_variants` and `_probe_shadow`).**
>
> - **A box carried to a region top keeps its top reserve.** When the first line of a box-opening paragraph moves to the next page or column, the top rule starts at the region's top and the text sits the rule's width and `w:space` below it; only the spacing-before is dropped. The engine reset the cursor to the region top and lost the reserve, so the rule hung into the margin and the page ran 11pt high (Word's rule on that fixture's second page is at 72.8pt, the margin).
> - **`w:shadow` and `w:frame` are part of what makes two boxes the same box.** Three paragraphs alike but for those two attributes on their edges are three boxes in Word, not one around the three (`BorderEdge.Shadow` / `Frame` join the record that `SharesBorderGroupWith` compares). The shadow itself is a black band as thick as the edge beside it, hugging the outer face of the right and bottom rules and starting the opposite rule's width in, the two meeting in the corner: under a 12pt rule 24px of black where the rule is 26, from the left rule's inner face to the right band's outer one; under a 3pt double the whole 9pt stack; black whatever the rule's colour; and none for a box flagged on its top edge alone. `FlushBorderRun` emits it as two `PlacedShading` bands, so no painter draws it specially. Nothing is drawn for `w:frame`.
>
>   **A shadow takes room in the flow (2026-12-16).** `_probe_shadowslope` set ten boxes a page against unshadowed ones, with 1.5pt and 6pt grey single rules. A box flagged on all four edges stood 3.003 and 12.011pt taller: each flagged top or bottom edge reserves its width again. A box flagged on the top edge alone, or the bottom alone, stood 1.503 and 6.005 taller. The top edge's share opens above the rule, though no band is drawn there; the bottom's is the band. The left and right flags and `w:frame` move nothing, and at 6pt the rules sit exactly where an unshadowed box puts them (`BorderStroke.ParagraphEdgeReserve`, charged by `Fragmenter.EdgeReserve` and `TableHeightCalculator`). Both bands are the rule's DRAWN width, flush on its drawn outer face. A 1.5pt rule draws 1.2pt and so does its band (`_probe_shadowbox`); the declared width had left a 0.3pt gap and drawn the band 0.3pt too thick. Word's corners vary when only some edges are flagged (a black square above the top-right corner for top and left; the corner of the bottom rule black for the bottom alone). Word's own Borders dialog flags all four, so those cases are not modelled. `border_style_variants`' three section-9 boxes had stood 6px closer together than Word's.
> - **A `w:between` rule takes room of its own.** Between two members of a box it adds its `w:space`, the rule, and the space again to whatever spacing the two paragraphs keep, and lies under that spacing: the fixture's group of three (10pt Calibri, 8pt after, a 1pt rule with 4pt space) has its lines 31.2pt apart where the line and its after make 22.1, each rule 11.6pt under the line above. `ParagraphProperties.BorderBetweenReservePoints` charges it in the page flow, the cell flow and `MeasureCellHeight` alike. That one rule was 9pt a member on `border_style_variants` page 4 and `paragraph_borders`.
- **Spec**: [Paragraph Borders](http://officeopenxml.com/WPborders.php)

> **Contributors**: All four box edges plus `w:between` are rendered. Consecutive paragraphs form a **border group** that Word draws ONE box around — the grouping rule lives in `ParagraphProperties.SharesBorderGroupWith` and is Word-probed seven ways in a single render (A–G below, A4, red `sz=12` borders, 150dpi):
>
> | Fixture | Varied against its neighbours | Word draws |
> | --- | --- | --- |
> | A | nothing — three identical paragraphs | **one** box, no rule between members |
> | B | border colour | three abutting boxes |
> | C | left indent (227 → 511 twips) | three boxes, the middle one inset |
> | D | `w:space` (6 → 20pt) | three boxes |
> | E | `spacing after` 12pt between two members | **one** box — the 12pt gap sits INSIDE it |
> | F | `w:between` present | **one** box plus an internal rule per boundary |
> | G | middle paragraph drops its bottom edge | three boxes |
>
> So the test is equality of the whole border set, all four spaces, and both indents; `w:between` has no say in whether a run groups, only in how its internal boundaries are ruled. Group A measured 179→300px for three lines + 6pt top space + 6pt bottom space + 2×1.5pt border, so the group box is the per-paragraph geometry stretched from the first line's top minus the top space to the last line's bottom plus the bottom space. In F, with a 6pt between-space, the rule fell 11px (5.3pt) below the previous member's line bottom.
>
> **Left edge and the hanging indent.** The box's left edge is `(leftIndent − hangingIndent) − leftSpace`, so a list marker sits inside the box instead of astride its left rule. A second Word probe (H1–H7, same page setup, box-left measured in device pixels at 150dpi):
>
> | Fixture | `w:ind` | Word's box left | Word's box right |
> | --- | --- | --- | --- |
> | H1 | left 511 | 146 | 1123 |
> | H2 | left 511, hanging 284, **numbered** | 116 | 1123 |
> | H3 | left 511, hanging 284, **unnumbered** | 116 | 1123 |
> | H4 | left 511, firstLine 284 | 146 | 1123 |
> | H5 | left 511, hanging 511 | 93 | 1123 |
> | H6 | as H2, two grouped members | 116 | 1123 |
> | H7 | two members differing only in hanging | 116 then 146 — **two boxes** | 1123 |
>
> H2/H5 move left by exactly the hanging (30px for 284tw, 53px for 511tw). H3 matching H2 makes the rule **indent-driven, not marker-driven** — the gutter counts whether or not a marker occupies it. H4 shows a first-line indent (which moves text right) never shifts the edge. The right edge never moves, so the width takes the hanging back. H7 is why `HangingIndentPoints` joins the grouping key.
>
> **Flow reservation.** A run's top and bottom edges take flow space — their own width plus the `w:space` gap — so the box pushes the surrounding text apart rather than drawing back over it. Charged once per run, not per member. A third Word probe (R0–R7, each a PREV/MID/NEXT trio where MID varies, every bordered fixture paired with an unbordered twin so the reserve reads as a difference):
>
> | `w:space` | predicted (space + 1.5pt rule) | measured above | measured below |
> | --- | --- | --- | --- |
> | 0pt | 3.1px | 3 | 3 |
> | 6pt | 15.6px | 14 | 15–16 |
> | 20pt | 44.8px | 45 | 45 |
>
> It **adds to** the paragraph's own spacing rather than collapsing with it, on both sides. R3 (12pt before plus a 6pt space) put the line 70px down against control R6's 54px; R4 (12pt after plus a 6pt space) put the following line 71px down against control R7's 55px. A `max()` rule would have left each pair identical. Against this probe Morph now matches Word within ±3px on all eight fixtures, where before the reserve landed it was 14px+ out.
>
> **Stroke direction (2026-08-29).** Word strokes a paragraph border OUTWARD from the border box — the rule's inner face sits ON the box and the width grows away from the text — where the engine centred it. Probed at three widths in one render (`_probe_pbdr`: left-only borders at `w:sz` 24/48/96 = 3/6/12pt, `w:space=0`, 150 DPI), Word's inner edge is invariant at x=147 while its outer edge moves 141 → 135 → 123; a centred stack would have moved both, which is what makes this a MODEL result rather than a constant fitted to one width. Morph drew 147-152 / 144-155 / 138-161 against Word's 141-147 / 135-147 / 123-146, and now draws 144-149 / 137-149 / 125-149. `BorderStroke.OutwardShift` shifts the whole stack by half the INNERMOST band's thickness, which puts that face on the box without disturbing the gaps the multi-line families were measured with. Two scopes are exempt. A CELL edge has its own placement (`BorderStroke.CellEdgeLines`: the horizontals hang down from the grid line, the verticals are centred on it — see Cell Borders). A PAGE frame (`w:pgBorders`) arrives already centred — `PageBorders.EdgeRect` adds half the stroke on purpose, Word-measured on page_borders/01 — and grows INWARD from the paper edge, where "outward from the box" has no meaning; shifting it regressed that scenario by +0.0096 AE / -0.033 SSIM before `Scope.Page` was added, which is how the exemption was found. The fix also reconciles paint with reserve: `Fragmenter` already charges the full `BorderStroke.Extent` from the box, which a centred stack only half used.
>
> **The box overhangs the nominal on the sides, by a constant (2026-09-04).** With the shift in place Morph's inner edge had been invariant at 149px against Word's 147 — Word's border box sits outside the nominal (text extent − `w:space`), and a `w:space` sweep at 6pt width (`_probe_pbdrspace`, PNG-read) had put the left offset at a flat ~0.95pt. Two XPS-read probes settled it as a MODEL rather than a fitted number (`_probe_pbdrwidth`: 1/3/6/12pt widths at `w:space` 8; `_probe_pbdrside`: `w:space` 0/8/20, a 720tw left indent, a 720tw right indent, and a second section with 36pt/108pt margins), reading each rule's inner face straight from the border `Path` rectangles:
>
> | side | nominal − Word inner face | readings |
> | --- | --- | --- |
> | left | **1.0pt** outside | 0.95 / 0.95 / 0.95 / 0.90 / 0.95 / 0.98 (1.12 at `w:space` 0) |
> | right | **1.5pt** outside | 1.53 / 1.53 / 1.55 / 1.53 / 1.50 / 1.50 (1.73 at `w:space` 0) |
> | top | nominal | inner face 7.82pt above the line top at `w:space` 8, every width |
> | bottom | nominal | inner face 8.0pt below the line bottom, every width |
>
> Invariant across four stroke widths, three spaces, both indents and a different margin, so `Fragmenter.BorderBoxLeftOutset` / `BorderBoxRightOutset` widen the box by 1pt and 1.5pt on the paint side only — the vertical faces are nominal, so the flow reserves are untouched. The 1pt border in that probe is the one width Word does not draw at its declared size: 0.6pt (one 120-dpi pixel), where 3/6/12pt draw at 3.02/6.0/12.03. The HTML export's `padding` still carries the bare `w:space`. Landing it moved 20 pages per backend by a hair (Skia −0.0010 / PDF −0.0008 / ImageSharp −0.0022 summed AE; `paragraph_borders` and `html_css_margin_padding` closer on all three), and put `border_style_variants`' outer faces exactly on Word's (left 143px, right 1095–1098px at 150 DPI); the residual there is the double style's inter-band gap (Word 3px, Morph 1px), a multi-line-family question, not the box.

> **Cell paragraphs (2026-08-20).** The cell arm of `Fragmenter.LayoutCellFragment` tracks the same border run under the same group law and strokes one `PlacedBorder` per run, with `w:between` ruling internal boundaries; `TableHeightCalculator.MeasureCellHeight` charges the identical top/bottom reserves so measure equals placement. cover-letters/10's date cell pinned it — three style-bordered Heading2 address lines draw ONE rule, between the date and "Adatum Corp.", at Word's position — and brochures/08's Heading1/Heading1Alt rules and business-plans/12's TABLE OF CONTENTS rule landed with it (aggregate −0.139 AE over 54 pages, no page-count changes). Style-inherited `w:pBdr` also reaches a paragraph with no inline `w:pPr` at all: the parser's style-defaults return path carries the border fields.
>
> **HTML export group law (2026-08-20).** The export applies the group law per member: the top edge belongs to the group's first member — a later member shows the `w:between` rule there, or nothing — and the bottom edge to its last, with the `w:space` padding following the edges (`HtmlExporter.AppendParagraphBorderStyle`, fed neighbour context by the body walk and the cell-content walk). Members remain separate CSS boxes, so a four-sided group keeps hairline gaps in its side rules at member boundaries. A bordered cell paragraph renders as a real `<p>` block so its rules survive the inline cell join (resumes/08's separator rules).
>
> **The bottom reserve fits with the closing line (2026-09-30).** A paragraph that closes its border box — it draws a bottom edge and the next flow element does not continue its group — has to fit its last line's whole box plus the bottom `w:space` and rule above the bottom margin, whatever the line's spacing rule. Word-probed by sliding a one-line Arial 10 paragraph down a Letter page (a spacer paragraph of exact height above it, binary-searched for its last kept position; content bottom 720pt), identical in compatibility modes 12 and 15:
>
> | Fixture | last kept paragraph top | line bottom + space + rule |
> | --- | --- | --- |
> | no border (control) | 708.52 | 720.02 |
> | bottom border, `w:space` 0 | 708.02 | 720.02 |
> | bottom border, `w:space` 12 | 696.02 | 720.02 |
> | bottom border, `w:space` 24 | 684.02 | 720.02 |
> | 1pt font, `w:space` 12 (COMPASS's Break rule) | 706.37 | 720.02 |
>
> On a three-line paragraph the reserve moved the LAST line rather than the paragraph, so it is a line-fit rule: `Fragmenter.ClosingBorderReserve` measures it ahead of placement and `PlaceParagraph` adds it to the closing line's reservation, leaving the widow/orphan rules to settle the split. COMPASS's stocktake report is what showed it: its thin rule under each commitment fitted by its text alone, where Word carried it onto a page of its own and put every later page one past the engine's. A run that breaks across a column or page still drops to no box rather than closing and reopening the way Word does.
>
> **Landing note (aggregate vs measurement).** The reservation raised the corpus AE sum by +0.50 across four scenarios while being demonstrably closer to Word — `business-plans/12`'s rule-to-next-line gap went from 6.3px out to 2.1px, and `paragraph_borders` / `cover-letters/02` improved outright. The positive sum came from `business-plans/15` p11 and `business-plans/12`, whose pages were misaligned by a separate defect: the paragraph mark's size not inheriting through the style chain, which made that scenario's table rows 5px too tall each and tipped content across page boundaries. **That has since been fixed** (see "Line Spacing"), taking the corpus AE sum down by 1.19 and bringing `business-plans/15` p11 back into line with Word. The reservation's own +0.50 is subsumed in that; what remains of the original decomposition was wrong — it inferred a too-large per-row overhead and a too-small line pitch from a single assumed 2-line row, where a controlled probe over cell margins, paragraph spacing and line count independently showed the row-height model itself matching Word within ±1.5px all along.


#### Text Frames `PARTIAL`

Word's floating text from before DrawingML, declared on the paragraphs it holds. A frame with a drop cap is a frame of another kind (see Drop Caps). Every rule here was probed on 2026-12-25 (Word 16, Arial 10 on Letter with 1in margins, each document varying one attribute, read over COM and off Word's XPS), and each has a row in `TextFrameLayoutTests`. Until then only a block at a page's foot was lifted out of the body, and in a header or footer no frame at all: the page number Word's own Format, Page Numbers puts in a footer was a line above the footer's text, and made the footer a line taller.

- **What is a frame.** The paragraph's `w:framePr` goes over its style's and that one over its base's, attribute by attribute, and the paragraph is framed when what comes of it says more than the defaults: a width, a height, a horizontal anchor of the margin or the page, a vertical one of the text, a wrap other than `auto`, or an offset or an alignment. `w:vAnchor="page"`, distances, a height rule, `w:lines` and `w:anchorLock` make none alone, and Word's editor writes a frame of nothing but defaults on a paragraph taken out of its style's. An offset wins over an alignment on one element. Paragraphs one after another with the same frame stand in one, empty ones with their lines; any difference, or a paragraph between them, makes two. In a table's cell, a note and a text box there are no frames (agendas-minutes/14, whose framed Location, Date and Time stand in a cell).
- **Its size.** As wide as `w:w`, else as its one line with the paragraph's indents, else as the column. As tall as its text, no shorter than `w:h`, and exactly that under `w:hRule="exact"`: the text runs on past its foot, and the last paragraph's shading and border end there.
- **Its place.** `FrameArea` holds the rules: against the column, the margins or the page, at an offset or aligned within them, inside and outside by the page's number. The page's left and right are the margins' outer sides, not the paper's edges. Against the text it hangs under the paragraph before it. All of it stays on the paper. One anchored to the text that does not fit goes to the next page with the text after it; one anchored to the margins or the page stays on the page reached, full or not. The space before a document's first paragraph goes when a frame is ahead of it.
- **The text beside it.** Kept off by `w:hSpace`, `w:vSpace` and the borders, on both sides, where there is more than 18pt from compatibility mode 15 on and more than 72pt before (360 twips: under the frame, 361: beside it; 1440 and 1450 in mode 14). `none` lays the text over it and `notBeside` under it. A header's or footer's frame adds nothing to its height, and the body's text goes round it where it reaches into the body.

In HTML a frame that leaves room beside it is a CSS float at the side it stands at. What is not done: Word sets a table that follows a frame beside it where it fits (its first cell at 173pt beside a frame ending at 172) and Morph sets it under the frame's paragraph, at its own place. No page of the corpus draws a frame: wedding/10's is in an even footer of a document without `w:evenAndOddHeaders`.

- **OOXML**: `w:framePr` with `w:w`, `w:h`, `w:hRule`, `w:x`, `w:y`, `w:xAlign`, `w:yAlign`, `w:hAnchor`, `w:vAnchor`, `w:wrap`, `w:hSpace`, `w:vSpace` (and `w:dropCap`, `w:lines`)
- **Spec**: [FrameProperties](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.frameproperties)
- **Model**: `ParagraphProperties.Frame` (`ParagraphFrame`), `PositionedFrameElement`
- **Parse**: `DocumentParser.ParseParagraphFrame`, for a paragraph and for a style; `FrameGrouper` puts the framed paragraphs of the body, a header and a footer in their frames
- **Render**: `Fragmenter.PlaceFrame` in the body and `LayoutBand` in a header or footer, placed by `FrameArea`; `WrapObstacles` keeps the text off; `HtmlExporter.FrameOpenTag`
- **Test**: `TextFrameLayoutTests`, `FrameGrouperTests`, `HtmlTextFrameExportTests`; `agendas-minutes/14` (framed paragraphs in a cell, left in it)


#### Mirror Indents `DONE`

Marks a paragraph's indents as inside/outside for mirror printing. Word-measured 2026-08-30 (`_probe_mirror2`, hanging and firstLine swept on both page parities, right edges bracketed by short-word wraps; `complex_spacing`'s Combination 7 confirms every number on a real document): an EVEN page keeps the declared indents; an ODD page mirrors the box — with F = firstLine − hanging, every line's right inset becomes `left + F`, the continuation left becomes `right − min(F, 0)`, and the first-line delta F itself is unchanged (in field terms `left' = right + hanging`, `right' = left + firstLine − hanging`; F = 0 degenerates to a plain left/right swap). The 2026-08-19 probe had concluded the indents were dropped entirely — it read only line STARTS, every one of which the mirror transform also produces, and the right-edge measurements refute the drop. The `Fragmenter` applies the transform at placement (`MirrorForPage`), deciding parity greedily from the page the paragraph starts on; the text exporters reflow with the declared indents.

- **OOXML**: `w:mirrorIndents` within `w:pPr`
- **Spec**: [MirrorIndents](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.mirrorindents)
- **Model**: `ParagraphProperties.MirrorIndents`
- **Render**: `Fragmenter.MirrorForPage`
- **Parse**: `DocumentParser.ParseParagraphProperties` reads the element's presence and inherits from styles
- **Test**: `MirrorIndentsTests`, `MirrorIndentsLayoutTests`, `complex_spacing/`


#### East Asian Line-Break Rules `DONE`

Where a line of Japanese, Chinese or Korean text breaks, the marks that may not start or end a line, and the gap between such text and Latin text beside it.

- **OOXML**: `w:wordWrap`, `w:kinsoku`, `w:overflowPunct`, `w:autoSpaceDE`, `w:autoSpaceDN`, `w:adjustRightInd`
- **Spec**: [WordWrap](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.wordwrap)
- **Model**: `ParagraphProperties.EastAsianLayout`, what a paragraph switches off of it; `RunProperties.Languages`, whose East Asian language picks the list of marks
- **Parse**: `DocumentParser.EastAsianLayoutOf`, from the document's defaults, the style chain and the paragraph
- **Layout**: `EastAsianText` holds the rules, applied by `CanonicalParagraphMeasurer.BreakBesideIdeographs` and `Spread`
- **Export**: none — a browser breaks such text by rules of its own
- **Test**: `EastAsianLineBreakTests`

> **Word-probed (2026-12-27, MS Mincho and Arial at 10 to 40pt, in columns a letter or part of one wider at a time, off the XPS).**
>
> - A line breaks on either side of an ideograph, a kana or a full-width form, whatever stands beside it. Hangul breaks as Latin does, at spaces, and so does everything in a run whose East Asian language is Korean.
> - A run in Japanese or Chinese keeps closing marks from the start of a line and opening ones from its end, by a list for each of Japanese, Simplified and Traditional Chinese. A run in another language, or in none, keeps no mark from either: "字、" is parted before its comma. `w:kinsoku` off does the same in any language.
> - `w:wordWrap` off lets a line break inside a Latin word and between any two letters of Hangul.
> - A quarter of an em stands between an East Asian letter and a Latin letter (`w:autoSpaceDE`) or a digit (`w:autoSpaceDN`), and none beside a mark. It goes with a break there, as a space does.
> - A justified line is spread after each ideograph as well as at its spaces. A space first takes up to an eighth of an em, and then every space and every ideograph but the last takes the same.
>
> An ideographic space hangs past the end of a line as a space does. Before 2026-12-27 a line of such text broke only at a space, so a run of it ran off the page.

> **Contributors**: the viewer's text layer (`TextLayerBuilder.StandTogether`) puts no space between two letters that a justified line has spread or a wrap has parted, unless the paragraph has one there, so a copy reads as the paragraph does.

> **AI**: `w:overflowPunct`, `w:adjustRightInd` and `w:topLinePunct` are not read, nor the marks a document adds or takes out itself (`w:noLineBreaksBefore`, `w:noLineBreaksAfter`).


#### Underline Trailing Spaces `DONE`

Whether trailing spaces inside an underlined run extend the underline to cover them. Document-level setting in `settings.xml`.

- **OOXML**: `w:ulTrailSpace` in document settings
- **Spec**: [UnderlineTrailingSpaces](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.underlinetrailingspaces)
- **Render**: no-op — Morph already underlines the full run width including trailing whitespace, which matches the default-on behaviour of the setting


#### Page Number Format / Start `DONE`

Override the page numbering format (decimal, lowerRoman, etc.) and starting value within a section, used by `PAGE` / `SECTIONPAGES` field codes.

- **OOXML**: `w:pgNumType` within `w:sectPr` — `@w:fmt`, `@w:start`, `@w:chapStyle`, `@w:chapSep`
- **Spec**: [PageNumberType](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.pagenumbertype)
- **Render**: `PAGE` fields evaluate per page with the section's `w:pgNumType` applied (`Fragmenter.PageNumbers`, restored to the engine 2026-09-06 — the deleted production render context had carried the restart, and the engine had numbered every page physically since the flip): `@w:start` restarts the displayed number on the section's first page (`PageSettings.PageNumberStart`; the first section applies from page 1, covering the cover-page start=0 pattern — business-plans/15's page 2 reads 1); the restart is that of the section the page starts in, even where a continuous break on that page changes the column count (`_probe_contcols`, under Headers & Footers). A CONTINUOUS section's own `@w:start` leaves the page it begins on alone — that page reads its starting section's number, in a body field of the new section too — and numbers the page after from it (`Fragmenter.pageRestartAfter`; `_probe_contrestart`, 2026-12-09, XPS-read: restarts of 20 and 40 begun on pages 1 and 3, in one column and into three, read 1 | 21 | 22 | 41, where Morph had ignored them). A section without one runs on from the previous page, and `@w:fmt` supplies the number format when the field carries no `\*` switch of its own (lowerRoman/upperRoman/lowerLetter/upperLetter map onto the field-switch vocabulary, `PageNumberFormatting`). `NUMPAGES` is the physical page total (a parity filler counts) and `SECTIONPAGES` the page's own section's count (fillers excluded) — `section_numbering_even_odd` reads v, vi, vii | filler | 1, 2, 3 | 4, 5 with 9 and 3 / 3 / 2. `@w:chapStyle` leads each page number with the chapter it is in, joined by `@w:chapSep` (2026-11-01, `PageSettings.ChapterStyle` / `ChapterSeparator`).
- **Test**: `section_numbering/`, `section_numbering_even_odd/`, `SectionBandTests` (`A_restart_holds_on_a_page_a_continuous_break_gives_new_columns`, with and without `w:evenAndOddHeaders`, and `A_continuous_section_restart_numbers_the_page_after_the_one_it_begins_on`), `Page_numbers_carry_their_chapter_by_the_section_separator`, `A_page_field_in_the_body_reads_the_page_it_lands_on`

> **Chapter numbers (`_probe_chapter`, 2026-11-01).** business-plans/08's package with its Heading 1 list ("%1.") and PAGE fields before and after chapter headings, one section per separator, read off Word's XPS. The chapter is the heading's own counter in its level's format, without the level text round it: "1-1", never "1.-1", and still decimal beside upper-roman page numbers ("7-VIII"). `hyphen`, `period`, `colon`, `emDash` and `enDash` give "-", ".", ":", "—" and "–". Which chapter a field reads depends on where it stands. In the body it is the last chapter heading before the field, so a page's two fields differ either side of a new chapter ("1-2" then "2-2" on page 2). In a footer it is the last on or before the end of the page, so a page with no heading of its own reads the previous one ("2-3"). Before any heading, both read the first chapter ("1-1" on page 1, above heading 1). A chapter heading is a paragraph in the style `Heading N` with a number (`NumberingInfo.LevelNumber`).

> **A page field in the body reads the page it lands on (2026-11-01).** Only headers and footers had been evaluated: a `PAGE`, `NUMPAGES` or `SECTIONPAGES` field in the body kept the number Word last saved, so all eleven of `_probe_chapter`'s body fields read "9" and `field_codes_simple/01`'s "Page 1 of 1" read "Page 1 of 3". Only the layout knows where a field lands, so a body holding one is laid out twice (`Fragmenter.Layout`, `Flow.BodyPageFieldTexts`): once to learn each field's page from the page its paragraph starts on, and again with the fields read.

---


## 3. Lists & Numbering

OOXML source: `numbering.xml` defines abstract numbering schemes (`w:abstractNum`) with per-level definitions (`w:lvl`). Paragraphs reference numbering via `w:numPr` in `w:pPr`.
Model: `NumberingInfo` record in `DocumentElements.cs`.
Parse: `DocumentParser` extracts numbering definitions and resolves per-paragraph.
Render: `TextRenderer.RenderBullet()` / `RenderBulletInBounds()`.


### 3.1 Bullet Lists


#### Bullet Lists `DONE`

Unordered lists with bullet characters. Supports Symbol and Wingdings font mapping.

- **OOXML**: `w:numPr` referencing a bullet-type `w:abstractNum`
- **Spec**: [Numbering](http://officeopenxml.com/WPnumberingAbstractNum.php)
- **Model**: `ParagraphProperties.Numbering` → `NumberingInfo` with `.Text` (bullet char)
- **Render**: `TextRenderer.RenderBullet()`
- **Test**: `bullet_list/`

> **Contributors — a list comes down `w:basedOn`, and a base's indent does not outrank it (2026-10-31).** A paragraph style that declares no `w:numPr` takes its base style's list (`ExtractStyleNumbering`); a `w:numId w:val="0"` stops the chain. The style's own `w:ind` outranks the list level's only when it is declared at or above the style that names the list (`StyleIndentBeforeList`), as agendas-minutes/17's Bullets tightens its level's 1800 to 360; an indent from a base below that style is outranked by the level, which stands between the two. resumes/19's Skills Bullets is based on Bullets Skills, which names the list (level 288 left, 288 hanging), based on Body Contact Info (14 twips left): its items drew without bullets, and once they had them, the base's 14 hung the bullets off the cell. Word sets them at the level's 288.

> **Contributors**: Unicode mapping for Symbol/Wingdings bullet characters handled during parsing (`MapBulletPuaToUnicode`). Marker font selection is the shared `FontHelpers.UseBulletFont`, identical across the three render backends: Symbol/Wingdings-declared bullets AND the geometric glyphs the bundled text faces lack (■ U+25A0, ◆ U+25C6, ▸ U+25B8, ► U+25BA) render in the embedded `Bullets.ttf` subset (the two triangles were drawn into it; Word glyph-falls-back to Segoe UI Symbol for these), while every other marker keeps the paragraph font — Word's own behaviour when the glyph exists there. The PDF backend registers the embedded subset in `PdfFontResolver` under the reserved `::MorphBullets` face key, since it ships as an assembly resource rather than a `FontDirectory` file. What a marker is drawn in is List Number Look, below.


#### Custom Bullet Fonts `DONE`

Bullet characters rendered with a specific font family override.

- **Model**: `NumberingInfo.FontFamily`, `NumberingInfo.Look` (see List Number Look)
- **Layout**: `CanonicalParagraphMeasurer.DrawnMarkerProperties`, which puts a marker whose font is not available in its paragraph's (see [fonts.md](fonts.md))
- **Test**: `bullet_list/`, `ListLabelLineTests`, `MissingMarkerFontTests`

> **The label stands on the first line in its own face and size, and the line rises to it (2026-10-11, `_probe_bullet`, `_probe_bulletcal`, `ListLabelLineTests`).** One-line list paragraphs of 24pt Arial and of 24pt Calibri with no spacing, the pitch read between their baselines:
>
> | Label | Arial text (27.6pt its own) | Calibri text (29.3pt) |
> | --- | --- | --- |
> | Symbol bullet, the text's size | 29.2pt | 30.4pt |
> | Symbol bullet declared 48pt | 53.2pt | — |
> | "1." declared 48pt, the text's face | 50.2pt | 52.2pt |
> | Symbol bullet declared 8pt; a Courier New "o"; a Wingdings bullet; a label with no face of its own | 27.6pt | 29.3pt |
> | "-" in Microsoft YaHei | 35.2pt | — |
>
> Each is the label's ASCENT over the text's descent — the label's own descent counts for nothing (it alone would take the 48pt Symbol line to 58.8pt) — and a continuation line of the same paragraph keeps the text's pitch. `CanonicalParagraphMeasurer.LabelAscentPoints` gives the ascent (Symbol's and Wingdings', which are not bundled, as the faces' `usWinAscent` over 2048: 2059 and 1841) and `RaiseForLabel` raises the first line's pitch by what it exceeds the text's ascent by, taken unsnapped, which is what puts every pitch above inside the range Word's pixel-snapped baselines allow. The marker is drawn at the level's size when it declares one. Sixty corpus pages moved, fifty-six closer: every Arial- or Calibri-set document with Symbol bullets had been short by 0.4–0.9pt a bullet.


### 3.2 Numbered Lists


#### Numbered Lists `DONE`

Ordered lists with sequential counter tracking across paragraphs.

- **OOXML**: `w:numPr` referencing a numbered `w:abstractNum`
- **Model**: `NumberingInfo.Text` (formatted number text with tracked counters)
- **Parse**: `DocumentParser.GetNumberingInfo()` with `numberingCounters` dictionary
- **Test**: `numbered_list/`, `numbered_list_tracking/`

> **Contributors**: Counter tracked per `(abstractNumId, ilvl)` pair in `DocumentParser.numberingCounters`: every `w:num` on one abstract list counts on together (List Restart / Continue). Every paragraph in the list counts, a bulleted one too, restarts the levels under its own, and counts a level above it that nothing has used yet, so a list that begins with a "1)" of its second level goes on with a "2." of its first. A level with no `w:start` starts at 0. `FormatNumber()` handles decimal, upperRoman, lowerRoman, upperLetter, lowerLetter formats. Multi-level placeholders (`%1.%2.`) supported.
> **Consumers**: Numbered lists display with correct sequential numbers. Counters continue across interruptions within the same list, and restart for new lists.


#### List Number Look `DONE`

What a list's number or bullet is drawn in: the look of its paragraph's mark, with what its level states over it.

- **OOXML**: `w:lvl/w:rPr`, `w:pPr/w:rPr`
- **Model**: `NumberingInfo.Look`, null for a list that comes from HTML or a slide, which takes its first run's
- **Parse**: `DocumentParser.MarkerLook`
- **Layout**: `CanonicalParagraphMeasurer.MarkerProperties`, `Fragmenter.MarkerRuns`
- **Export**: the `<li>`'s own style (`HtmlExporter.WriteListItem`)
- **Test**: `ListNumberLookTests`

> **Word-probed (2026-12-27, a list item for each property on the level, the mark, the paragraph's style and the run, in modes 12 and 15, off the XPS).**
>
> - The text beside a number has no part in it. The mark's font, size, colour, weight, slant, strikes, capitals, highlight, vertical alignment, position, spacing, scale, outline and character style are the number's, and so are its paragraph style's.
> - The mark's underline, shading and small capitals are not. The level's own underline and shading are.
> - The level stands over the mark: a `w:b w:val="0"` takes a bold mark's weight off, and an `auto` colour a red one's. Its `w:rStyle` does nothing, nor does a `w:rFonts` that names no `w:ascii`.
> - A number is never kerned, whatever asks for it ("AVAVA1." in four fonts).
> - A hidden mark's number is shown, and a hidden level's is not, with nothing in its room.
> - A highlight or a shading runs on over the tab after the number, to the text, and so does the line that marks an inserted or deleted one.
>
> Morph drew a marker as the paragraph's first run, with the level's size and colour alone, so a level's bold never reached its number. The numbers of agendas-minutes/04, 05 and 15 and business-plans/12's bullets came closer to Word.


#### Numbering Formats `DONE`

Different number representations: decimal, roman (upper/lower), letter (upper/lower).

- **OOXML**: `w:numFmt` — `decimal`, `upperRoman`, `lowerRoman`, `upperLetter`, `lowerLetter`
- **Spec**: [Number Format](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.numberingformat)
- **Parse**: `NumberingParser.FormatNumber()`, `Numerals`
- **Test**: `ListNumberFormatTests`, `NumeralsTests`

> **Contributors**: `NumberFormatValues` stored on `NumberingLevelDefinition.NumberFormat`. `FormatNumber()` writes letters and Roman numerals through `Numerals`, which page numbers and a slide's automatic numbers go through too.
>
> **Letters repeat, and Roman numerals do not stop (probed 2026-12-24, Word 16 and PowerPoint 16).** After z come aa, bb and cc, not ab: the letter is the number's place in the alphabet, written once more each time the alphabet has run out. 52 is zz, 53 aaa, and 780 thirty z's; 781 is a again, 807 aa, 1,000 nine l's and 32,767 g. A Roman numeral has an m for every thousand however many there are: 3,999 is mmmcmxcix, 4,000 mmmm, and 32,767 thirty-two m's and dcclxvii. Word's list numbers (`ListString`) and PowerPoint's automatic ones gave the same at every value asked. A Word field (`= 781 \* alphabetic`) gives thirty z's at 780 and an error above it, which a page number here does not. Lists counted aa, ab, ac and went over to figures at 4,000. CSS does both still, so the HTML export writes a marker of its own for any other letters than a to z and aa, and for a numeral past 3,999 (`HtmlExporter.CounterDraws`).
>
> The raster and PDF backends draw `NumberingInfo.Text` (the already-formatted marker) verbatim, so the format is correct there for free. The **HTML/Markdown exporters** use semantic `<ol>` and let the renderer generate the marker, which defaults to decimal — so the level's format is carried through independently as `NumberingInfo.Format` (a Morph `ListNumberFormat`, mapped from `NumberFormatValues` in the parser). `HtmlExporter.WriteList` emits it as `list-style-type: upper-roman / lower-roman / upper-alpha / lower-alpha` (decimal is the default and stays clean; the `.`-vs-`)` marker suffix is not expressible via `list-style-type`). Because Word keeps ONE running counter while the exporter re-opens a fresh `<ol>` at every intervening body paragraph (`agendas-minutes/06`'s "I. Call to order / <para> / II. Roll call …", `business-plans/15`'s TOC), each item carries its number whatever it is written as (`NumberingInfo.Number`), and `<ol start>` is that of the first, so the resumed list continues instead of restarting at I/1. Without this, every roman/letter list rendered `1.` and each interrupted fragment restarted.
>
> **Lists with nothing between them stay apart (2026-12-24).** The exporters put every numbered paragraph that followed another into one list, so a second list, which Word starts at 1, was numbered on from the first and counted in its style (a list of a, b and c after one of 1 and 2 read 3, 4, 5), and one with ▪ after one with • had •. An item now begins a list of its own where its number is not higher than the one before it, or where it is marked another way (`HtmlExporter.IsSameList`); a number passed over inside a list is the item's `value`. The list before another has no margin under it, as Word leaves only the paragraphs' own spacing there. Markdown numbers a list from its first item alone and begins another only where the mark after the number changes, so the lists take turns with `1.` and `1)` (CommonMark 5.3). A number with nothing after it that is not in figures (`I`, `Twenty-one`, `③`) was taken for a bullet, and every item had the first one's; it is a number by `NumberingInfo.LevelNumber` now. (`HtmlListMarkerExportTests`, `MarkdownExporterTests`.)
>
> **HTML export — the marker's formatting rides on the `<li>` (2026-10-12).** A browser draws a list marker in the item's own font, size and colour, so `HtmlExporter.WriteListItem` puts the marker's formatting on the `<li>` and the runs inside carry only what differs from it (`TextContext`). The formatting is the layout engine's (`CanonicalParagraphMeasurer.MarkerProperties`, List Number Look); a glyph bullet is drawn from the bullet face, so it takes neither the mark's weight and slant nor its family. A nested list sits inside its parent's `<li>`, so a child states its formatting against the parent's. With the formatting left on the runs alone the marker took the body's 11pt black whatever the item's text was: business-plans/08 and business-plans/12 numbered 20pt and 22pt section headings with a body-sized "3.", and resumes/10's accent bullets and business-plans/12's SWOT bullets drew black (`HtmlListMarkerExportTests`).


#### List Restart / Continue `DONE`

Restarting numbering or continuing from a previous list.

- **OOXML**: `w:numId` change, `w:startOverride` and `w:lvl` in `w:lvlOverride`
- **Parse**: `NumberingParser.ExtractNumberingDefinitions()` reads what a `w:num` overrides; `DocumentParser.Count()` counts
- **Test**: `numbered_list_tracking/`, `numbered_list_restart/`, `ListLevelOverrideTests`

> **Word-probed over COM (2026-12-24, 42 lists, labels read with `ListFormat.ListString`).** The count is the abstract list's, whichever `w:num` a paragraph names. A `w:startOverride` restarts it once, at the first paragraph of its list. A whole `w:lvl` in a `w:lvlOverride` takes the level's place in that list (its text, format, indents, `w:isLgl`), but not in how it is counted: "(%1)" starting at 7, after a "1." and "2." of the other list, is "(3)", and where nothing was counted before it is "(1)", the abstract level's start. Its own `w:start` counts beside a `w:startOverride` (which then says only to restart: 7, not the override's 5), and where a paragraph of that list restarts the level from above; its `w:lvlRestart` never does. Until then the whole `w:lvl` was read past.
> **Consumers**: Lists restart correctly when Word creates separate numbering instances. Custom start values (e.g., starting at 10) are supported.


#### List Styles (`w:numStyleLink`) `DONE`

A list that names a numbering style instead of declaring levels: its `w:abstractNum` holds only
`w:numStyleLink`, and the levels are on the abstractNum the style points at.

- **OOXML**: `w:abstractNum/w:numStyleLink`, `w:style w:type="numbering"` with `w:pPr/w:numPr/w:numId`, `w:abstractNum/w:styleLink`
- **Parse**: `NumberingParser.NumStyleLinkTargets()`, applied in `ExtractNumberingDefinitions()`
- **Test**: `NumberingStyleLinkTests`

> **Word-probed over COM (2026-12-02, list labels read with `ListFormat.ListString`).** The style is
> found by its id compared ordinally (a link differing only in case leaves the list unnumbered); its
> `w:numPr` may come down `w:basedOn`; a style with no `w:numPr` is followed to the abstractNum whose
> `w:styleLink` names it; a chain of link-only definitions is followed to the one with levels. The
> levels are borrowed but the **counter is not**: two link-only abstractNums on one style each count
> from A, as does the style's own list, while two `w:num` on one link-only abstractNum count on
> together — so the counter stays keyed by the abstractNum the `w:num` names. Seen on a contract
> whose imported list styles ("Geïmporteerde stijl") drew no labels and no hanging indent.


### 3.3 Multilevel Lists


#### Nested / Multilevel Lists `DONE`

Lists with multiple indent levels, each with its own bullet or numbering style.

- **OOXML**: `w:ilvl` (indent level) within `w:numPr`, up to 9 levels in `w:abstractNum`
- **Model**: `NumberingInfo.IndentPoints`, `NumberingInfo.HangingIndentPoints`
- **Test**: `nested_list/`, `deep_nested_list/`

> **Contributors**: Level-specific formatting (indent, hanging indent, bullet character, font) resolved during parsing from the abstractNum definition. Deep nesting (6+ levels) tested.
>
> **Legal numbering (`w:isLgl`, probed over COM 2026-12-24, `ListLevelOverrideTests`).** A level that has it writes every number of its label in decimal: "1.1." under a "I.", whatever the formats of the levels it names or its own. A `decimalZero` stays "01", and a level with no number (`none`, a bullet) still shows none. In any label a bullet's level shows nothing, and a label that names a level under its own is empty.
>
> **Marker alignment and the overflow tab (probed 2026-08-21, `_probe_numtab`, 24pt with four
> numbering variants).** Two laws, both measured within 1px of Word after landing:
>
> - **`w:lvlJc="right"` right-aligns the marker**: its RIGHT edge sits at the number position
>   (`left − hanging`), the numeral growing leftward into the margin so the periods of
>   I./VIII./XVIII. line up (probe right edges landed within 3px of the position at two
>   geometries). Modelled as `NumberingInfo.MarkerRightAligned`, consumed by
>   `Fragmenter.MarkerRun`. Before this, `agendas-minutes/14`'s roman headings drew the numeral
>   LEFT-aligned at the position, overrunning the text ("III.APPROVAL OF MINUTES").
> - **A left-aligned marker that overruns the text indent pushes the FIRST line's text to the
>   next tab stop** — the text indent itself when the marker ends before it (the ordinary case),
>   else the next DEFAULT-interval stop measured from the margin. The probe's "888." ending
>   96.5pt from the margin put its text at exactly 108pt (the next 36pt multiple), matching
>   `business-plans/12`'s section headings ("1." at 22pt over an 18pt hanging → text at 36pt,
>   where the run-together "1.EXECUTIVE SUMMARY" had been). Implemented as
>   `CanonicalParagraphMeasurer.MarkerTextShift`, applied identically to the first line's wrap
>   width and to `Fragmenter.LineRuns`' placement so measure and paint agree; continuation lines
>   stay at the LeftIndent.


#### List Marker Suffix `DONE`

What follows a list marker — a tab, a space, or nothing — and so where the first line's text
starts.

- **OOXML**: `w:lvl/w:suff` (`tab` when absent)
- **Spec**: [Level Suffix](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.levelsuffix)
- **Model**: `NumberingInfo.Suffix` (`ListMarkerSuffix`)
- **Layout**: `CanonicalParagraphMeasurer.MarkerPlacement` — the marker's position and the first line's text shift, used by the wrap and by `Fragmenter.LineRuns` alike
- **Test**: `list_marker_suffix/`, `ListMarkerSuffixTests`

> **Word-probed (2026-10-21, `list_marker_suffix`, 28pt Arial over three indents).** The marker
> starts at the first line's own indent, left + firstLine − hanging (a right-aligned marker ends
> there). A **tab** runs to the hanging indent's stop when the marker ends before it, else to the
> next default stop (the overflow law above); with **no hanging indent** there is no stop at the
> left indent, so "1." at 36pt puts its text at 72pt. A **space** sets the text one space, in the
> marker's font, after the marker; **nothing** sets it against the marker, whatever the indents.
> Custom tab stops are not consulted. Before this, `w:suff` was not read, and with no hanging
> indent the marker was drawn ending 3pt short of the left indent with the text at the left
> indent.

---


## 4. Tables

OOXML elements: `w:tbl`, `w:tblPr`, `w:tblGrid`, `w:tr`, `w:trPr`, `w:tc`, `w:tcPr`.
Model: `TableElement`, `TableRow`, `TableCell`, `TableProperties`, `TableCellProperties` in `DocumentElements.cs`.
Layout: `TableLayout.cs` (shared measurement/calculation).
Render: `PageRenderer.RenderTable*()` methods in both backends.


### 4.1 Structure


#### Basic Table Structure `DONE`

Tables with rows and cells containing paragraphs and other content.

- **OOXML**: `w:tbl` > `w:tr` > `w:tc` > `w:p`
- **Spec**: [Table Structure](http://officeopenxml.com/WPtable.php)
- **Model**: `TableElement` → `TableRow` list → `TableCell` list
- **Parse**: `DocumentParser.ParseTable()`
- **Test**: `simple_table/`

> **Contributors — cell-level content controls.** Word wraps a templated cell in `<w:sdt>` (an `SdtCell` whose `SdtContentCell` holds the real `<w:tc>`), so reading only a row's DIRECT `w:tc` children drops those cells and everything in them — menus/03's "EVENT TITLE", resumes/19's Skills list and wedding/11's venue block all live in one and never reached the model. The direct count also UNDER-shoots the grid (newsletters/09 has a row of 4 direct cells against an 11-column `w:tblGrid`), so the surviving cells stretched to the wrong widths. `DocumentParser.RowCells` unwraps `SdtCell` in document order (custom XML markup too, and a table's rows are unwrapped the same way, as each row of a repeating section stands in a control) and both the grid-count fallback and the row loop go through it; the unwrapped count then matches the declared grid exactly in every affected scenario. The newly-surfaced content lands a little off Word's exact positions on the two dense newspaper layouts (newsletters/09, brochures/05), which the SSIM metric reads as a regression, but crops confirm the render is more complete — the old baselines were missing whole article columns. Judged on fidelity per `docs/fidelity-audit.md`.


#### Nested Tables `DONE`

Tables within table cells.

- **Model**: Cell content can contain `TableElement` children; the empty end-of-cell mark directly after one is flagged `ParagraphElement.IsCollapsedCellMark` by `DocumentParser`
- **Layout**: `TableHeightCalculator.MeasureCellHeight` sizes a nested table from its own column widths and row heights — the geometry `Fragmenter.LayoutNestedTable` places it with — and skips the collapsed mark; `Fragmenter.LayoutCellFragment` places that mark as a zero-height line. `Fragmenter.NestedTableLeft` centres it in the cell or sets it right by its `w:jc`, else as far in as its `w:tblInd`
- **Test**: `complex_tables/`, `resumes/06`, `labels/09` (centred), `CellHeightLawTests`, `HtmlNestedTableTests`

> **Contributors — measured, and the trailing mark collapses (2026-10-01).** XPS-read on
> `_probe_cellheights`, a cell holding a 30pt exact nested table and then its end-of-cell mark:
>
> | Mark after the nested table | Outer row |
> |---|---|
> | plain empty `<w:p/>` | 30.6pt |
> | empty, 48pt mark, 30pt before, 40pt after | 30.6pt |
> | empty 48pt mark, then a text paragraph | the mark keeps its whole line and spacing (text 140pt below the table) |
>
> So the mark collapses — none of its line, size or spacing counts — only when it is the cell's
> LAST paragraph. A centred cell centres the nested table in the row (a 30.6pt table in a 60pt row
> sits 14.7pt down; see Cell Vertical Alignment). resumes/06's skill bars are the corpus case: each
> is a one-row table followed by an empty mark, Word draws the row 21.6-23.4pt, and the engine's
> former flat 50pt charge per nested table plus a full line for the mark ran each bar row 74pt,
> putting the document on four pages to Word's three. With the measure, every one of its education
> rows ends within 0.3pt of Word's XPS. `IsCollapsedCellMark` had been parsed since the deleted
> production renderers and read by nothing in the engine — another engine-flip orphan.
>
> **Contributors — a limit on nesting (`XmlNesting`, 2026-12-24).** A part whose elements stand more than 256 deep, about 84 tables in one another, is refused with an `InvalidDataException` as the package opens, before the SDK loads its tree, for reading and for editing. Word opens 3,200 tables in one another; 1,000 used up the stack here and ended the process, which nothing can catch. The deepest document of the corpus stands 24 deep. Markup nested to the limit needs 400 KB of stack (`XmlNestingTests`).


#### Table Indent `DONE`

Horizontal offset of the table from the left margin. May be NEGATIVE, which outdents the table past the
margin — and past the paper edge, which is how a template draws a full-bleed rule or colour bar.

- **OOXML**: `w:tblInd`
- **Model**: `TableProperties.IndentPoints`
- **Parse**: `TableStyleParser.ResolveTableIndent` turns the declared indent (the table's own `w:tblInd`, else the style chain's — `ResolveStyleIndent`) into the border offset the layout uses, by compatibility mode
- **Layout**: `Fragmenter.ComputeTableX` in the body (centred/right tables collapse the indent into the
  slack instead); `Fragmenter.LayoutBand` in a header or footer band
- **Test**: `table_indent/` (body, positive indents); `header_full_bleed_banner/` (band, negative indent); `TableIndentCompatibilityTests`, `TablePlacementTests`, `PercentageTableWidthTests`

> **Where the border sits, by compatibility mode (2026-09-05, XPS-read on `_probe_compat12`/`14`/`15`, `_probe_compats12`/`15`, `_probe_compatt12`/`15` — 24 tables sweeping the indent, table-level and per-cell margins and style-declared values at 1in magnitudes).** Mode 15 puts the left BORDER at margin + `w:tblInd`; cell margins only move the text. Modes 12 and 14 put the TEXT of the first cell at margin + `w:tblInd` and hang the border left of it by the first cell's own resolved left margin — a per-cell `w:tcMar` of 0 or 1in moved the border by exactly that, the second row's margin did not. The indent counts as declared when any rung states it, and Word's built-in Normal Table states 0: every corpus table under Table Grid in a mode-12 document therefore hangs 108 twips (5.4pt) left of the margin with its text on the margin, which is where `table_grid_styling_padding`'s reference draws it (x137 against a 149px margin) and where 201 corpus documents with no `compatibilityMode` (mode 12) now draw theirs. An undeclared indent hangs the border the same way under a table style that states no indent (a Normal Table without `w:tblInd`, `_probe_padnormalnoind`), and a table with no table style at all keeps its border ON the margin in every mode, whatever its padding: the bare 0.5pt put the first cell's text at 72.5 and a declared 10.8pt `w:tblCellMar` at 82.8, where mode 15 puts them (`_probe_pad12`, 2026-12-16). `TableProperties.IndentPoints` is that border offset.
>
> **And how its rules move it (2026-12-24, XPS-read on `_probe_cells` 1 to 6: borders of none, 0.5, 3 and 6pt, every alignment, cell margins of 0, 50, 108, 200 and 400 twips, floating, nested).** In mode 15 it is the OUTER edge of the first rule that stands at margin + `w:tblInd`, so the first grid line is half the rule further in: under 3pt rules the text starts 2.5 pixels right of where it stands under none, and a right-aligned table's last grid line is half its rule short of the margin. The FIRST row's rule counts and no other row's: a 6pt left border on the second row's cell alone moved nothing, and one on the first row's moved every row. Modes 12 and 14 place the first cell's text, which stands in from the grid line by the cell's left margin or by half the rule, whichever is wider; a right-aligned table there runs past the right margin by that same LEFT inset, whatever the last cell's right margin. A table in a cell puts the outer edge of its rule where the cell's text starts, in both modes, and Word draws that first rule a pixel further in than the rest. `TableStyleParser.ResolveTableShifts` works these out into `TableProperties.Shifts`. A table whose cells stand apart (`w:tblCellSpacing`) was not probed and is left where it was.
>
> **And how wide the box may be (2026-09-05, `_probe_pct12` / `_probe_pct15`: 100%, 50%, dxa and auto tables under 108-twip, 720-twip and per-cell 1in margins).** In modes 12 and 14 the column bounds the TEXT extent, so a `w:tblW` percentage is taken of the column plus the first cell's left margin and the last cell's right margin and the border box hangs outside the column by them: 100% reads 479.25 (468 + 5.4 + 5.4) under the default margins, 540.5 under 36pt ones, 545.4 with a 1in first-cell margin against the default last; 50% is half of that outdented box (270.3); an over-wide autofit table squeezes to the same box, while a grid that fits the column keeps it (`compatibility_mode_14`'s 539.5pt grid on a 540pt column); a dxa width is the border box on either mode. A percentage takes both margins even where the border sits on the margin: a table with no table style is 469 at 100% under its 0.5pt sides and 489.6 under declared 10.8pt ones, its box running both past the column's right edge (`_probe_pad12`, 2026-12-16). An autofit table with no width takes the left margin only where the border hangs, so with no table style it grows past the column by the right margin alone (`table_autofit_no_widths` reads 474 on 468 in Word, `_probe_padgrid` 468.5 under the bare padding). In mode 15 the column bounds the border box, out to its rules' outer faces (468 at 100% whatever the margins under no rules or thin ones, 465 between the grid lines under 3pt ones, and 25% is a quarter of that 465; `_probe_cells5`, 2026-12-24). `TableProperties.WidthOverhangPoints` carries the margins for modes 12/14 and `TableLayout.CalculateColumnWidths` takes its percentage targets and squeeze limit from the outdented box, which is the 23px `table_grid_styling_padding` was short at its right edge (Word 1136, Morph 1113).

> **Contributors — the full-bleed band idiom.** A banner header is usually a one-column table far wider
> than the text column, pulled left by a negative `w:tblInd`: `header_full_bleed_banner` is 12792 twips
> indented −1593 against a 720-twip margin, so it starts 79.65pt off the left edge and ends level with the
> right edge of an A4 sheet. Laying a band table out at the band's own left edge instead — which is what
> happens if `w:tblInd` is only honoured on the body path — insets the bar by the margin on one side and
> runs it off the paper on the other. The width itself needs no special case: the table is `tblLayout`
> fixed, and `TableLayout.CalculateColumnWidths` only squeezes an over-wide table back to the column when
> it is autofit.


### 4.2 Cell Properties


#### Cell Borders `DONE`

Per-cell border control for all four edges with color, width, and visibility. Falls back to table-level defaults via smart resolution.

- **OOXML**: `w:tcBorders` — `w:top`, `w:bottom`, `w:left`, `w:right`
- **Spec**: [Table Cell Borders](http://officeopenxml.com/WPtableCellBorders.php)
- **Model**: `CellBorders`, `BorderEdge` in `DocumentElements.cs`
- **Layout**: `TableLayout.ResolveCellBorders()` — merges cell/table/inside borders
- **Test**: `table_borders/`, `border_style_variants/`, `TableCellBorderInheritanceTests`

> **A `w:tcBorders` speaks only for the sides it names (2026-09-05).** `CellBorders.Declared` records which of the four a cell (or a table style's conditional `w:tcBorders`) actually wrote; the others keep the table-level cascade at layout, and conditional regions layer over one another side by side (`CellBorders.Over`). Word-read on business-plans/10, whose header cells declare only a 1.5pt `w:bottom` and whose first body row only a `w:top`: Word keeps the full grid around them. Reading the record as a whole box dropped the three unwritten sides AND, because an unwritten side then read as an explicit `nil`, suppressed the shared inside rules of the neighbouring cells too — the tables lost their outer box and every vertical rule on those two rows. Only a side a neighbour DECLARES invisible suppresses the rule they share.

> **Contributors**: Resolution order: cell-level borders override table defaults. Outer cells use `DefaultBorders`, inner cells use `InsideHorizontalBorder`/`InsideVerticalBorder`. See `TableLayout.ResolveCellBorders()`.
> **Consumers**: Border STYLE is shared with every other border (paragraph, cell, run) through `BorderStroke`, which turns a style plus `w:sz` into the parallel lines a painter strokes and an optional dash pattern, so the three backends cannot drift on what "double" or "dotDash" means. `HtmlExporter` maps the same enum to CSS keywords.
>
> **Geometry**: bands stack OUTWARD from the border box, innermost at offset 0, and each painter expands the band's SPAN by the same offset so the four edges close into concentric rectangles. Both halves matter: stacking inward put a wide border through its own text (a `triple` box rendered its label as "riple"), and drawing every band across the original box extent left the corners open, so the verticals came out as stubs beside full-width horizontals. A CELL edge is not stacked outward from a box at all — its geometry is below, under *Cell scope on the grid*.
>
> **The per-line rule holds in BOTH scopes** — read off Word's own renders rather than the spec, because the spec's "width of the border" is ambiguous for a stacked style:
> - A PARAGRAPH border's `w:sz` is the width of EACH LINE for the symmetric families: Word draws a 3pt `double` as two 3pt lines with a 3pt gap, a 9.1pt stack (measured at y=386/399 on `border_style_variants` p3), and `_probe_bordersp` confirms the flow reserve to match — mark-to-mark 134px against a `single`'s 109px at the same `sz=24`.
> - A CELL border follows the SAME rule: line = `w:sz`, gap = `w:sz`, centre-to-centre exactly `2 × w:sz`. `_probe_celldouble` measured it at four magnitudes (150 DPI: 13px lines with a 12px gap at `sz=48`, 6/6 at `sz=24`, 3/2 at `sz=12`, 1/2 at `sz=6`), and `_probe_celltriple` confirmed `triple` the same way at `sz=12/24/48` (three `sz`-wide lines with `sz`-wide gaps). An earlier reading off `table_default_style` at `sz=12` ("the declared width as a TOTAL") was settled at a size where the two hypotheses are 2px apart and antialiasing decides the answer — exactly the amplification failure mode this file warns about; at `sz=48` the readings are 12px apart and unambiguous. The scopes differ in PLACEMENT, below.
>
> **The PARAGRAPH families are settled on Word's own grid (2026-09-04, XPS-read).** `_probe_bands` declared fifteen styles as left-only borders at `w:sz` 12/24/48/96 and `_probe_bands2` added four-sided boxes and odd widths; the border rectangles in Word's XPS give every band's edges losslessly. Every band is a whole number of 120-dpi pixels (0.6pt), and the declared width is FLOORED to that grid with a one-pixel minimum — `sz=9` (1.875px) draws 1px, `sz=13` (2.71px) 2px, `sz=28` (5.83px) 5px, so a 1pt rule is 0.6pt and a 1.5pt rule 1.2pt. With W that floored width in pixels (`BorderStroke.ParagraphBands`, pinned by `BorderStrokeTests`):
>
> | family | bands, in page order (top→bottom or left→right) | measured at 6pt |
> | --- | --- | --- |
> | `double` / `triple` | W, gap W, W (…) | 6.0 / 6.0 / 6.0 |
> | `thinThickSmallGap` | thick W, gap 1px, thin 1px | 6.0 / 0.6 / 0.6 |
> | `thinThickMediumGap` | thick W, gap W/2, thin W/2 | 6.02 / 3.0 / 3.0 |
> | `thinThickLargeGap` | thick 2px, gap **W**, thin 1px | 1.2 / 6.0 / 0.6 |
> | `thickThin*` | the same, reversed | |
> | `thinThickThin*` | thin, gap, thick W, gap, thin — the same units | |
> | `threeDEngrave` | flank at 0.33, W at 0.41, flank at 1.0 of the colour, touching — a flank reserves 1.5pt and draws ⌊W/2⌋ pixels, one to two (0.6 / 0.6 / 0.6 at `border_style_variants`' 0.75pt) | 1.2 / 6.0 / 1.2 |
> | `threeDEmboss` | the same shades reversed | |
> | `inset` / `outset` | one band of W, unshaded | 6.0 |
>
> **The flow reserves the declared stack in points; only the paint floors.** `_probe_reserve` (a bordered paragraph between two plain ones, Calibri 12, per-edge reserve read from the XPS baselines) put every reserve at the unfloored point stack: a 1pt single reserves 0.97pt while drawing 0.6, a 3.5pt single 3.37 while drawing 3.0, `double` at 1.5pt 4.56 (three 1.5s) while drawing 3.6, `triple` at 1.5pt 7.56, `thinThickSmallGap` at 3pt 4.58 (3 + 0.75 + 0.75) while drawing 4.2, `thinThickLargeGap` at 3pt 5.17 (0.75 + 3 + 1.5) while drawing 4.8, and the 6pt groove 9.08 (1.5 + 6 + 1.5) while drawing 8.4. So the "one pixel" and "two pixel" units above are really 0.75pt and 1.5pt — `sz=6` and `sz=12` — that floor to one and two grid pixels when drawn. The first landing attempt reserved the drawn stack and drifted `html_css_borders`' thirteen boxes 9px up the page; `BorderStroke.ParagraphLayout` is the point stack, `Extent` sums it, and `ParagraphBands` floors it for the painters.
>
> Two things the earlier PNG-read model had wrong. The thin/thick family never "divided" the declared width: its thin line is a fixed 0.75pt, its large gap IS the declared width, and its medium units are half of it — which is why `thinThickLargeGap` at 3pt reserved ~5pt (0.75 + 3 + 1.5 = 5.25). And the asymmetric families are laid out in PAGE direction, not inside-out: a four-sided `thinThickSmallGap` box draws its thick line at the smaller coordinate on every edge — outer on the top and left, INNER on the right and bottom — and the bevels shade the same way (2A2A2A / 353535 / 7F7F7F from an 808080 declaration, top-to-bottom and left-to-right, for the groove; reversed for the ridge). The painters therefore pass which edge they are stroking, and the right and bottom edges take the mirrored stack. The bevel block is W plus two flanks — 8.4pt at 6pt, not the 1.5×W = 9pt the single-width PNG reading gave.
>
> **Landing note.** 18 pages per backend moved; every scenario but one is neutral or closer (`html_css_borders` −0.0044 AE / +0.017 SSIM on all three, its thirteen rule thicknesses now 1–4px against Word's 1–4 where the old model drew 2–5). `border_style_variants` reads +0.031 AE / −0.09 SSIM per backend and was vetted rather than believed: its band thickness patterns now match Word's row for row ((6,1) and (2,6) pairs where the old model drew (2,4)), and its rule positions against Word improved on pages 2 and 3 (mean displacement 31.8 → 24.3px and 19.1 → 15.7px) — but its whole page sits ~75px above Word for a reason that predates this change (its `todo.md` entry), so thicker correct ink at that displacement scores worse than thinner wrong ink. Skia +0.024 / PDF +0.027 / ImageSharp +0.026 summed, all of it that fixture.
>
> **Cell scope on the grid (2026-09-05, XPS-read).** `_probe_cellw` (a `single` at `w:sz` 6/8/9/12/13/24/28/48/96 on 2x2 tables, Calibri 12, zero cell margins), `_probe_cellfam` (the fifteen families at 3pt and 6pt) and `_probe_cellmix` (cell margins, one-sided and conflicting edges) put cell borders on the same 120-dpi grid as paragraph borders: `BorderStroke.CellStack` is `ParagraphLayout` floored, band for band — a 1pt rule draws 0.6, a 1.5pt 1.2, a 3pt `double` 3/3/3, a 3pt `thinThickSmallGap` 3/1px/1px, a 6pt groove 2px/6/2px shaded 2A/35/7F from 808080 — with placement rules of their own (`BorderStroke.CellEdgeLines`, pinned by `BorderStrokeTests` and `CanonicalFragmenterTests`):
>
> - **A horizontal edge hangs DOWN from its grid line, and the row reserves the whole declared stack under it.** The table's top rule starts on the line the previous paragraph ended on and the first row's text sits a full stack lower — 6pt under a 6pt rule, 9pt under a 3pt `double`, 4.5 under a 3pt `thinThickSmallGap`, the reserve unfloored (a 1pt rule reserves 1pt and draws 0.6, a 0.5pt one reserves 0.5 and draws 0.6). Each interior rule hangs into the row below, whose content starts under it; the last row's bottom rule starts a stack above the row's bottom face. A 2-row table is three stacks taller than its content. `TableHeightCalculator.HorizontalBorderWidth` charges the stacks (the charge was the bare `w:sz` before, 3pt for that 9pt `double`), `PlacedCell.BottomEdgeInset` tells the painter where the last row's stack starts, and `Fragmenter.BuildRow` spends the reserve ABOVE the content — before this landing the engine charged the row but left the space under the text, so every bordered row's text sat a rule too high and the bottom rule straddled the table's foot a half-width low.
> - **A shared line is charged whichever row declares it, at the wider.** A 6pt bottom on the first row alone, or a 6pt top on the second alone, both open 6pt between the rows; 3pt against 12pt opens 12 and draws 12. The old charge read only the lower row's resolved top, so a header row's per-cell bottom rule cost the row under it nothing.
> - **A vertical edge is centred on its grid line, and the content sits at max(margin, half the stack).** Word biases the drawn stack by up to half a pixel (an outer 5px rule is 3px outside and 2px inside; an interior one 2/3), below what 150 DPI resolves, so the painters centre it. Against Word's 5.4pt default margin a 6pt rule (half 3) leaves the text at 5.4, a 12pt at 6 and a 24pt at 12 — the max, never the sum (`TableLayout.HalfBorder`, now half the declared stack: 4.8 for a 3pt `double`). Vertically it is the sum only WITHIN one cell: a 6pt top margin under a 6pt rule puts the text 12pt down. Across a row, Word sets the content at the LARGEST of each cell's own top margin plus its own top edge, and of the row above's bottom edge (`_probe_edgemar`, 2026-10-01, 6/12pt edges against 4/10pt margins: one cell's 4pt margin and another's 6pt top edge put both cells' text 6pt down, 10 against 6 put it 10pt down, 12 against either margin 12pt, and a merge's hidden bottom edge over its continuation's margin reads the same). `TableHeightCalculator.TopEdgeReserve` charges the part above the row's top margin. resumes/05 is the corpus case: its sidebar cells carry 3.6pt margins beside the right-hand cells' 1.5pt rules, and charging the sum ran every section 2.7-4.5pt taller than Word's. A merged cell's box runs across the edges between its rows, so their reserves count towards holding its content rather than going on top of it.
> - **The asymmetric families keep page order on every edge** — the thick line at the smaller coordinate on all four sides, the bevels shading top-to-bottom and left-to-right — so unlike the paragraph painters nothing is mirrored for the right and bottom.
>
> The page scope (`BorderStroke.PageBands`) keeps the earlier PNG-probed model; bringing page frames onto the grid is a separate adjudication.
>
> **Landing note (2026-09-05, with the vertical-merge rule above).** Skia −0.547 / PDF −0.505 / ImageSharp −0.503 summed AE over 662 pages (≈147 pages closer, ≈62 further, per backend), +1.95 to +1.96 summed SSIM, no page-count changes. The largest movers are the bordered-table fixtures and templates: newsletters/09 −0.07 (the merge rule), border_style_variants −0.036, table_indent −0.032, table_multipage −0.027, labels/08 −0.028 with its SSIM 0.71 → 0.91 (the 3pt `double` grid now reserves its 9pt stacks and hangs each rule under its line), business-plans/12 −0.022. The pages that read worse are thin-rule tables where the grid-floored 0.6pt rule is heavier ink than the 0.5pt it replaces (business-plans/13 and /15 at +0.01 to +0.026 on alternating pages that move a few pixels, newsletters/01 and /04 at +0.01) — the new-ink penalty, vetted on crops, the rows themselves within a pixel or two of where they were. table_default_style_outer_borders' bottom rule, 8px high before, now sits on Word's.
>
> **Bevels**: `threeDEngrave`/`threeDEmboss` are not a line/gap layout at all — Word draws ONE contiguous block in three shades (the table above), in opposite order for the two. `inset`/`outset` carry no shading whatever: at `sz=48` both are solid at the declared grey. First measured with `_probe_bevel` at 6pt, and the size mattered — at the 0.75pt the fixture originally used, every one of these collapses to 1-2px where antialiasing is indistinguishable from a light line, and reading `outset` at that size suggested a highlight that does not exist.
>
> **Tiled styles: `wave`, `doubleWave`, `dashDotStroked` (2026-12-16, XPS-read).** Word does not stroke these. It fills the edge with bitmap tiles of 0.75pt pixels, whatever `w:sz` declares: 6 x 3pt for `wave`, 4.8 x 4.8pt for `doubleWave` and 4.8 x 3pt for `dashDotStroked` (`_probe_bdrwave`: top and bottom edges at sz 6 and 48, space 0 and 4, and boxes). Each reserves a FIXED band. `_probe_bdrslope` sets twelve top-bordered paragraphs on a page, so the last baseline carries twelve charges. It read 3.002pt for `wave` at sz 6 and 48, 5.254 for `doubleWave` at both, and 3.002 for `dashDotStroked` at sz 6, 24 and 48, against 0.752 and 6.007 for a `single` at sz 6 and 48. `_probe_bdrcell` (one-column tables, all four sides) grows each row by the same amounts. The tile hugs the box line in a paragraph, and hangs from the grid line in a cell, like a `single` of that width. A cell's text moves in by 2.4 / 4.8 / 2.4pt against 5.4 for a 6pt `single`. `doubleWave`'s 4.8pt tile leaves the rest of its 5.25 clear.
>
> `BorderStroke.ParagraphLayout` gives each style one band at that reserve, 3 / 5.25 / 3pt. The grid floor draws `doubleWave`'s at the tile's 4.8. The band code places it like any other (`OutwardShift`, `CellEdgeLines`), and the painters draw the zigzags along the band in place of a solid line. A wave's verticals run only between its horizontals, as Word's corner tiles do. Morph had charged `wave` 3.86pt from its drawn geometry and `dashDotStroked` sz/8, and centred the zigzags on the box line. `border_style_variants`' wave boxes stood 2-3px low of Word's, and every box after them drifted further. `dashDotStroked` is drawn as a straight dash pattern at the tile's 4.8pt period and 75% ink (`DashPattern`). Word's dash and hatch are slanted at 45°, which is not modelled.
>
> **Dashed styles (2026-12-16, XPS-read).** `_probe_dashes` set `dotted`, `dashed`, `dashSmallGap`, `dotDash` and `dotDotDash` as paragraph boxes at sz 8 and 48. Word strokes all but `dashSmallGap` with a `StrokeDashArray`, which counts in the stroke's own thickness, and a 1pt border is stroked 0.6pt thick, so the pattern is in multiples of the DRAWN width: `dotted` 1 1, `dashed` 3 1, `dotDash` 3 1 1 1, `dotDotDash` 3 1 1 1 1 1, the same at both sizes. Each corner is a separate solid square, a width on a side. Each edge is stroked between the inner corners, with the pattern starting at the left or top one, unshifted, and cut off where it ends at the other. `dashSmallGap` is image tiles instead: 5 widths long, a dash of 4 and a gap of 1, laid from the inner corner. On the horizontals the tile is a dash of 2, the gap and a dash of 2 (`##.##` at 1pt, 18/10/22 pixels at 6pt). The verticals' phase differed (`###.#` at 1pt) and is not modelled. `BorderStroke.DashPattern` takes the band's drawn thickness and `BorderStroke.DashSpans` places the corners and the pattern; the horizontals draw the corners and the verticals run between them. Morph had drawn `dashed` 3 2 and `dashSmallGap` 3 1 in multiples of the declared width, starting at the outer corner. In `border_style_variants` a 3pt dashed box had 13px gaps against Word's 6, and its dotted box sat half a period off Word's. A cell's dashed edges take the drawn width too. `border_style_variants` p5 bears that out: its `sz=18` dashed cells draw 1.8pt thick, and Word's period there is 15px at 150 DPI, four drawn widths, where the declared 2.25pt would make it 18.75. A cell's phase follows the paragraph rule (`_probe_celldash`, 2x2 tables of five dashed styles at sz 48 and 24): Word strokes each edge between the inner faces of the bands across it, the pattern starting at the left or top one, and draws the corners and the junctions as separate solid pieces. A horizontal runs between the verticals' inner faces, and a vertical between the top band's bottom face and the bottom band's top face, solid across the band below where an interior row's line hangs. `BorderStroke.CellEdgeLines` cuts a dashed edge into those pieces (`EdgeLine.Solid`, `EdgeLine.Pattern`). The three Excel sheets with `dotted` cell borders moved by under 0.005 SSIM, as aliasing: Excel draws a dotted style of its own, which neither width matches.

> **Column boundaries on whole pixels (2026-12-17, XPS-read).** Word puts a table's vertical rules on whole pixels of its 120-dpi grid. `_probe_colsweep` set two-column tables whose first column grows a twip (a twelfth of a pixel) at a time across two pixels, under 0.5pt and 3pt rules and again with the margin a quarter pixel further in; `_probe_colsweep2` did the same at 0.75, 1, 1.5 and 2.25pt. Word puts what the table was placed against, the margin for most, on a whole pixel first (the quarter-pixel margin moved no rule), then each boundary, by its distance from there, half up. A rule n pixels wide (the grid-floored width: 1px at 0.5 to 1pt, 2 at 1.5, 3 at 2.25, 5 at 3pt) runs from ceil(n/2) pixels before the boundary, so an odd one stands half a pixel left of it, the table's outer edges included. The horizontals already hung down from their line at the floored width. `BorderStroke.CellEdgeLines` does this on a Word page (`gridOrigin`), and Morph's rules on the probe now land on Word's pixels at every step. The old reading of a 0.25-0.33 pixel threshold (`_probe_colsnap`) was the left edge's own rounding. Across the corpus 146 Word pages moved, 58 nearer Word and 13 further on each backend, SSIM +0.19 in all; the worst loss was table_autofit_no_widths at 0.002.
>
> **What the rules, the text and the shading are each measured from (2026-12-24, XPS-read on `_probe_cells` 1 to 6 in modes 12 and 15, with `w:tblInd`, the page margin and the column widths stepped a twip at a time).** Three things are put on whole pixels, each by itself, which is why no rule for one had fitted the others. The RULES go by their distance from what the table is placed against: the margin for a table at its indent (so the indent's own fraction moves each rule at a different step, and the table's edge is not rounded first), a floating table's offset, the outer edge of the first rule for a centred or right-aligned table in mode 15 and for one in an older mode the margin, or the first cell's text where it floats (`PlacedTableRow.GridOrigin`). The TEXT of every line stands on the nearest whole pixel of its exact place on the page. The SHADING of a cell runs between its rules' inner faces, at their declared widths, each end on its own nearest pixel (`BorderStroke.CellShadingSpan`), so a pixel of paper shows between a fill and a rule at some widths: the white hairlines beside about half the column rules of business-plans/12's black rows. Over 24 pages of 14 probe documents the text, the rules and the fills land on Word's pixels but for exact halves in cells with 5.4pt margins, where about one start in thirty is a pixel off.

> **Conflicting cell edges (2026-12-16, XPS-read).** Where two cells declare different visible borders on the line they share, Word draws ONE of them, and not by ECMA-376's weight (width times style number, 17.4.66) for every style. `_probe_cellwin`, `_probe_cellrank` and `_probe_cellrank2` set 2x2 fixed tables whose rows (or columns) declare all four sides in two styles, widths or colours. A solid style beats a dashed one whatever the widths: a 1pt `single` and a 1pt `triple` both beat a 6pt `dotted`, and a 1pt `single` beats a 6pt `dashed`. Among the dashed styles the style decides and the width is ignored: `dotted` < `dashed` < `dotDotDash` < `dotDash`, with `dashSmallGap` above `dashed` and `dotted`. So a 1pt `dashed` beats a 6pt `dotted`, a 3pt `dotDash` beats a 6pt `dashed`, and a 6pt `dotDash` beats a 1pt `dotDotDash`. Two edges of one dashed style give the upper or left one, whether it is the thin one or the thick one. Between solid styles the spec's weight holds: a 1.5pt `double` (36) beats a 3pt `single` (24), a 0.75pt `double` beats a 1.5pt `single`, and a 0.75pt `wave` (108) beats a 3pt `single`. At equal weight the darker colour wins, above or below. `BorderStroke.Winner` is the rule, and `TableLayout.DrawnCellBorders` gives both cells the winner. Only the drawing changes. The rows keep the room the loser reserved and the text keeps its inset: in `border_style_variants` the 2.25pt `triple` row's bottom loses to the `wave` row's top, and Word's wave row stands as tall as the triple's stack makes it. A first cut that settled the edges in `ResolveCellBorders`, which sizes the rows, took the wave row up a third and cost p5 0.013 SSIM. Morph had drawn both edges one over the other, so `dashed` over `dotDash` read as 27px runs. With both fixes p5 gained 0.0095 SSIM on every backend. Excel sheets with dotted or dashed grids lost at most 0.002 (probate-inventory), and resumes/03 0.0005. An edge drawn on one side only, a merge's horizontal edges, and detached cells are left as they were. `dashSmallGap` against a solid style, and a cell's `dashSmallGap` phase, are not probed.


#### Cell Shading / Background `DONE`

Background fill color for individual cells.

> **A cell shaded with no colour is cleared of its table style's shading (2026-10-11).** `w:shd w:val="clear" w:fill="auto"` on a cell is what Word writes for Shading > No Color: direct formatting, which outranks the style's banding and header fill. Read off Word's page of `business-plans/15`, whose balance sheet is two tables side by side as one with a spacer column cleared this way between them; the parser had taken `auto` as nothing declared and let the style's fills through.

- **OOXML**: `w:shd` within `w:tcPr`, or from the table style's `w:tblStylePr` conditional formatting
- **Model**: `TableCellProperties.BackgroundColorHex`
- **Parse**: `DocumentParser`'s cell loop; `IsDarkForAutomaticText` decides the automatic text colour over the resolved fill
- **Test**: `table_colors/`

> **Contributors**: Background rendered as filled rectangle before border drawing — background first, borders on top.
>
> **Automatic text over a dark fill.** A run whose colour is "automatic" (`w:color w:val="auto"`, or nothing declared anywhere in the cascade) is drawn WHITE on a dark cell, which is what makes a navy header row legible. Resolved against the cell's *effective* fill, so a `w:tblStylePr`-derived shading counts the same as a direct `w:shd`; an explicit `w:color`, or one cascaded from the table style, always wins and is never flipped.
>
> Word-probed over a greyscale ramp plus saturated fills, all with `w:val="auto"` text:
>
> | fill | BT.601 luma | Word draws | fill | BT.601 luma | Word draws |
> | --- | --- | --- | --- | --- | --- |
> | `000000` | 0 | white | `FF0000` | 76 | black |
> | `0000FF` | 29 | white | `FF00FF` | 105 | black |
> | `092B57` | 38 | white | `00FF00` | 150 | black |
> | `C00000` | 57 | white | `FFFF00` | 226 | black |
>
> `00FF00` (luma 150 → black) and `FF00FF` (105 → white) together fix the FORMULA as ITU-R BT.601 luma: a simple channel mean gets both backwards, and HSL lightness / max-channel are ruled out because `0000FF` and `FF0000` share both yet take opposite colours. A WCAG contrast crossover would sit near luma 122 and is refuted by the whole ramp.
>
> The THRESHOLD is bracketed to (58, 59.9] — greys `3A3A3A` (58.0) white against `3C3C3C` (60.0) black, and greens `006000` (56.4) white against `006600` (59.9) black. Grey and green agreeing confirms it keys off the luma value, not any single channel. Implemented as `< 59`; against the 22-row probe Morph now matches Word on every row.
>
> **The same rule covers PARAGRAPH and RUN shading.** Word applies it at every level a fill can come from, and the probe carries a `w:shd` on a `w:pPr` and on a `w:rPr` alongside the cell rows — both take white over `092B57`, and Morph now matches. The seams differ because the fills become available at different points: run shading resolves inside `ParseRunProperties`, where the run's own fill is in hand and a null colour is exactly what "automatic" leaves behind; paragraph shading resolves in one pass at the END of `ParseParagraph`, over every paragraph that method built, since the runs are flushed into `ParagraphElement`s at a dozen points and each would otherwise need its own call. `w:highlight` rides the run path too, since it lands in the same `BackgroundColorHex`.
>
> **Still not covered**: the page-background path (`ComputeAutomaticRunColor`) uses a threshold of 128 where the shading rule measured 59. No probe has distinguished them — every corpus page background that exercises it is dark enough to come out white under either number — so the difference is untested rather than deliberate.


#### Cell Padding `DONE`

Space between cell border and cell content (inside the cell).

- **OOXML**: `w:tcMar` (per-cell) or `w:tblCellMar` (table default; also inherited from the referenced table style and its `w:basedOn` chain)
- **Spec**: [Cell Margins](http://officeopenxml.com/WPtableCellMargins.php)
- **Model**: `TableCellProperties.Padding` (per-cell), `TableProperties.DefaultCellPadding`
- **Parse**: `TableStyleParser.ResolveStyleCellPadding` walks the style's `w:basedOn` chain taking each side from the NEAREST ancestor that states it; `MergeTableCellMargin` then merges the table's own `w:tblPr/w:tblCellMar` over that result per side (the pair is cached as `effectiveCellPadding`) and again for a row's `w:tblPrEx/w:tblCellMar`; `ParseCellMargin` does the same for a `w:tcMar`. A table with no table style starts from `TableStyleParser.UnstyledCellPadding`, 0.5pt left and right
- **Export**: `HtmlExporter.CellStyle` emits the declared margins as CSS `padding` — always for a per-cell `w:tcMar` (the author's explicit ask), and for the table-wide default only when an edge exceeds the stylesheet's generic 4pt/7pt `td` look, so an ordinary Word default (0 vertical, 5.4pt horizontal) keeps the shared rule
- **Test**: `table_cell_padding/`, `table_cell_padding_varied/`, `table_default_cell_margin/`, `table_grid_styling_padding/`, `table_layout_tall_row/`, `TableCellMarginParseTests`, `StyleDefinitionRulesTests`, `UnstyledTablePaddingTests`

> **A table with no table style has 0.5pt sides (2026-12-16, read over COM and off Word's XPS on `_probe_pad12`, `_probe_pad15`, `_probe_padstyles`, `_probe_padnormal`, `_probe_padgrid`).** A table with neither a `w:tblStyle` of its own nor a default table style in the styles part, which is every table of a package with no styles part, has 0.5pt of padding left and right and none above and below, where Normal Table's built-in definition has 5.4pt. Word reports it in compatibility modes 12 and 15, with a styles part that holds no table style as without one, with and without a grid, cell widths or a table width, and on every such table of the corpus it was asked about (simple_table, table_borders, table_indent, table_cell_spacing/01, table_cell_margin_per_cell). A `w:tblCellMar` of top and bottom only keeps the 0.5pt sides; one that states the sides replaces them. A default table style of the document's own that states no sides gives 0 (table_default_style, table_default_style_inside_h), and a Normal Table that states none gives 5.4 (`_probe_padnormal`), which no corpus document has and the parser does not model. The parser had given these tables no padding at all, so `table_layout_tall_row`'s letter cell was 404.3pt wide against Word's 401.8 and fitted "veniam," on a line Word wraps before it; it is 401.86 now, beside empty cells of 1.30 and a last column of 64.54 against Word's 1.3 and 64.6. Landed with the border and overhang rules under Table Indent and the empty cell's 0.3pt under Table Auto-fit, it moved 15 style-less fixtures and every changed page came closer to Word, none further (Skia SSIM): table_layout_tall_row's letter page 0.9497 → 0.9792, table_cell_padding_varied 0.9684 → 0.9854, header_row_repeat/01 +0.009 to +0.015 a page, simple_table 0.9871 → 0.9940, table_vmerge_explicit_heights 0.9843 → 0.9908. `DefaultCellPaddingDeclared` stays false for the bare padding, so the HTML export's padding rule does not change; its tables move only with the indent.

> **A table style's own cell margins (2026-10-11, `_probe_styletcmar`).** A table style can give every cell margins through its whole-table `w:tcPr/w:tcMar`, which is not its `w:tblCellMar` and does not rank with it. The probe fattened a Table Grid style to 15pt above and below and 30pt on the left and set one-row tables of 10pt text under it: a table with nothing of its own took all three (27.6pt from the line above to the cell's baseline, the text 30pt in from the edge); a table declaring its OWN `w:tblCellMar` of 30pt, 30pt and 5pt still took the style's 15, 15 and 30; and a cell with its own zero `w:tcMar` stood flush left in a row still sized by its neighbour. So the order is the cell's `w:tcMar`, then the style's `w:tcPr/w:tcMar`, then the table's `w:tblCellMar`, then the style chain's — each merging per side into the next (`TableStyleParser.ResolveStyleCellMargin`, applied over `effectiveCellPadding`). agendas-minutes/19's contact table is the corpus case: its style declares 3.6pt above and below, every row came out 7.2pt short of Word's, and the narrower text measure broke three cells' lines at other words.

> **Contributors**: `w:tblCellMar` merges PER SIDE at EVERY level of the cascade — style
> `w:basedOn` chain → the table's own `w:tblPr` → a row's `w:tblPrEx` → a cell's `w:tcMar`. It is
> NOT a box that the nearest definition replaces wholesale. Absent ≠ zero at any level: only a side
> actually written in the XML overrides the level below it, and each level merges against the
> RESOLVED result of the ones above it (not against the style directly).
>
> Both merge points were measured against Word with isolating probes — copies of one table
> differing only in `w:tblCellMar`, rendered at 150 DPI with the glyph inset measured from the cell
> edge rather than eyeballed.
>
> Table level, over a style chain supplying left/right = 108 dxa:
>
> | Table's own `w:tblCellMar` | Word's effective left padding |
> |---|---|
> | *(absent)* | 12px ≈ 108 dxa — from the style chain |
> | `top`/`bottom` only | 11px ≈ 108 dxa — **style's left/right survives** |
> | `left`/`right` = `0` explicitly | 0px — the stated zero wins |
> | `left`/`right` = `720` | 720 dxa — override wins (columns crush to one char per line) |
>
> Row level, over a table default of 360 dxa with a style chain of 108 — three-way discriminating,
> since a wholesale replace could plausibly have fallen back to either the style (108) or zero:
>
> | Row's `w:tblPrEx/w:tblCellMar` | Word's effective left padding |
> |---|---|
> | *(absent)* | 38–40px ≈ 360 dxa — the table default |
> | `top`/`bottom` only | 38–40px ≈ 360 dxa — **identical to no `w:tblPrEx`**, and the row is visibly taller, so the element WAS honoured |
> | `left`/`right` = `0` explicitly | 0px |
> | `left`/`right` = `720` | 76–78px ≈ 720 dxa |
>
> Getting this wrong is very visible: resolving the first `w:tblCellMar` found as the whole box
> zeroed the horizontal padding, rendering cell text flush against the column rules and widening
> the text measure so lines that Word wraps fit on one line (`wedding/04`).
>
> The corpus cannot guard the row level — `newsletters/09` is the only scenario whose `w:tblPrEx`
> carries a `w:tblCellMar`, and its enclosing table resolves to an all-zero default, so merging and
> replacing coincide there. `TableCellMarginParseTests` builds an in-memory document with a
> non-zero table default for that reason.
>
> **Top and bottom are the ROW's (2026-10-01).** Once resolved, a cell's top and bottom padding
> are the largest any cell in its row declares (`TableLayout.GetEffectivePadding` given the row,
> `TableLayout.RowVerticalPadding`); left and right stay the cell's own. XPS-read on
> `_probe_cellheights`, four cells in one row, one with a 40pt top, one with a 30pt bottom, one
> top-aligned and one bottom-aligned with no margins of their own: the row is 40 + 13.8 + 30pt and
> all four lines share one baseline 40pt below the row top. Repeated at 20pt / 50pt: 20 + 13.8 +
> 50pt, one baseline. Per cell, the row would have been the taller cell alone (53.8pt) and the
> margin-less cells' text at the row top. The row's margins also bound the vertical-alignment band.


#### Cell Margins `DONE`

Additional margin space outside cell content area.

- **Model**: `TableCellProperties.Margin`, `TableProperties.DefaultCellMargin`
- **Test**: `table_cell_margin_per_cell/`


#### Cell Vertical Alignment `DONE`

Vertical positioning of content within a cell: top, center, or bottom.

- **OOXML**: `w:vAlign` — `top`, `center`, `bottom`
- **Model**: `TableCellProperties.VerticalAlignment`

> **Contributors**: Special handling for vertically merged cells — alignment calculated across the full merged span. A cell holding a nested table aligns it with the rest of its content (`Fragmenter.ShiftDown` moves the nested rows); before 2026-10-01 such a cell was always top-aligned (see Nested Tables). The alignment moves EVERYTHING the cell's flow placed, the frame of an inline text box included: until 2026-10-12 only lines and nested rows moved, and brochures/08's "Contoso Logo" stood 39pt below its frame in a bottom-aligned cell (`ShiftDown` is `ShiftItem`; `CellContentPlacementTests`).

> **The last paragraph's space-after is content, even an empty paragraph's (2026-12-16, `CellTrailingAfterTests`).** `_probe_cellafter` (a 200pt row of 120pt cells, Arial 12 single lines, Word 16's XPS): bottom-aligned, text over an empty paragraph with 48pt after stood 61.85pt above text alone, a 13.8pt line and the 48pt, exactly as text over a paragraph of text with 48pt after did; text with 48pt after of its own stood 48.03pt up; centred, each half as far. Morph had left a trailing EMPTY paragraph's after out of the content it aligns, a rule carried over from the old renderer in 2026-08 and never probed, which set business-plans/12's table of contents (bottom-aligned, ending on an empty TOC 1 paragraph with 5pt after) 4.4pt low.


### 4.3 Layout & Sizing


#### Column Widths `DONE`

Column width determination from explicit cell widths or table grid definitions.

- **OOXML**: `w:tblGrid` > `w:gridCol`, `w:tcW` (`dxa` and `pct`)
- **Layout**: `TableLayout.CalculateColumnWidths()`
- **Test**: `wide_table/`, `table_autofit_no_widths/`, `table_two_column_layout/`, `TableColumnFitTests`

> **Contributors**: Sources, in order: explicit cell widths (`w:tcW w:type="dxa"`), percent-preferred cell widths (`w:tcW w:type="pct"`, in fiftieths of a percent, resolved against the table's available width via `TableCellProperties.WidthFraction`), grid column widths (`w:tblGrid`), or equal distribution as the last-resort fallback; an autofit table with a column its cells leave unsaid is fitted to its content instead, whatever its grid says (Table Auto-fit). Width scaling applied when content exceeds available page width, so percent proportions survive the normalisation. A `w:tblW w:type="pct"` table additionally SCALES its columns to the pct target — fraction × container (`TableProperties.PreferredWidthFraction`), regardless of `tblLayout`: Word grows a FIXED-layout pct table's columns past their declared `w:tcW` sum (cards/15's card table says tcW 10800 under tblW 5000pct on an 11520 grid and lays out at 11520; the shortfall squeezed its placeholder to 6 lines vs Word's 5). The fraction is honoured, not assumed 100% — labels/15's sheet is 4880 pct whose widths already sum to exactly 97.6% of the container, and blanket-100% scaling shifted all eight of its columns (+0.04 before the fraction landed).


#### Horizontal Merge (GridSpan) `DONE`

Cells spanning multiple columns.

- **OOXML**: `w:gridSpan` within `w:tcPr`
- **Model**: `TableCellProperties.GridSpan`


#### Skipped Grid Columns (gridBefore / gridAfter) `DONE`

Grid columns a row leaves empty before its first cell or after its last.

- **OOXML**: `w:trPr/w:gridBefore`, `w:trPr/w:gridAfter` (`w:wBefore` / `w:wAfter` are not read)
- **Spec**: [GridBefore](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.gridbefore)
- **Model**: `TableRow.GridBefore`, `TableRow.GridAfter`
- **Layout**: every walk of a row's cells starts its grid cursor at `GridBefore` (`TableLayout`, `TableHeightCalculator`, `Fragmenter.BuildRow` / row splitting, which also offsets the first cell by `LeadingGridWidth`); the column count includes both skips
- **Export**: HTML writes one empty cell spanning the skipped leading columns; Markdown pads them with empty cells
- **Test**: `table_grid_before_after/`, `TableGridSkipTests`

> **Word-probed (2026-10-21, `table_grid_before_after`, fixed and autofit, 3pt borders).** A row's
> first cell starts at grid column `gridBefore`, every cell keeps its grid width, and the skipped
> columns draw nothing — no border, no shading — so a short row leaves the edges of its neighbours
> open. Fixed and autofit layouts agree, and `wBefore` / `wAfter` change nothing when the grid gives
> the widths. Before this, neither element was read and every row's cells were packed from grid
> column 0, so a stepped table collapsed into a ragged left-aligned one.


#### Vertical Merge `DONE`

Cells spanning multiple rows.

- **OOXML**: `w:vMerge` — `restart` (start of merge) or `continue` (continuation)
- **Model**: `TableCellProperties.VerticalMerge` (Restart/Continue enum)
- **Layout**: `TableLayout.CalculateVerticalMergeHeights()`; edges per spanned row from `TableLayout.MergeSegmentBorders()`; across a page break, `OpenMerge` and `Fragmenter.BuildMergePart()`
- **Test**: `table_vmerge_basic/`, `table_vmerge_explicit_heights/`, `MergedCellBorderTests`, `TableRowHeightRulesTests`, `MergePageBreakTests`, `SheetMergePaginationTests`

> **Contributors**: Per-column Y-position tracking ensures merged cells render across the correct row span.
>
> **A merge's edges come from different cells (2026-10-01, `_probe_vborders` / `_probe_vborders2`).** Seven three-row merges in a borderless table, each declaring 6pt edges in its own colours on one or more of its cells, settle it:
>
> | Edge | Drawn from | Never drawn |
> | --- | --- | --- |
> | top | the head | a continuation's own top |
> | bottom | the LAST continuation | the head's own bottom, a middle cell's bottom |
> | left / right | each row's own cell, beside that row only | — |
>
> A head declaring a left edge draws it beside its first row alone, and a head and last cell declaring different bottoms draw only the last one's. A page break starts the table over: a merge Word split after its middle row drew that row's declared bottom at the page foot (below). The mid-span edges Word hides still take their room: a middle cell's 6pt top or bottom adds 6pt between its row and the neighbouring one, as a drawn edge would, under the same max-with-margins rule as any edge (Cell Borders). `TableLayout.MergeSegmentBorders` returns the edges per row. `Fragmenter.BuildRow` keeps one box when the sides agree down the span, so its corners join as any cell's do, and otherwise draws a content-less box per row. resumes/06's rule under "Bachelor of Arts" is a last continuation's `w:bottom` that its head does not repeat. Morph had drawn the head's edges round the whole merge, so that rule was missing. Pinned by `MergedCellBorderTests`.
>
> **A merge's overflow lands in the LAST spanned row (2026-09-05, XPS-read).** When the merged cell's content is taller than the rows it spans, Word leaves every row but the last at its own height and grows the last by the whole difference. `_probe_vmerge` merged a 14-line cell (205pt) down three one-line rows: Word's rows read 15 / 15 / 174.7, and with `atLeast` floors of 30 and 45 on the first two, 30 / 45 / 129.1 — the floors hold, the remainder still goes last. `TableHeightCalculator`'s merge pass spread the difference evenly before, which put newsletters/09's rows 4-6 each 30pt below Word's (308.8 / 66.2 / 127.7 against 279.2 / 36 / 96.6) and, once the cell-border reserves landed on the same page, tipped its page-1 footer rows onto a fifth page. With the rule, that page's rows match Word's clips row for row and the scenario reads −0.07 AE / +0.25 SSIM per backend.
>
> **A merge's bottom margin is its last row's (2026-11-28, `_probe_vmergemar`, XPS-read).** Eight lines merged down two one-line rows, a 40pt bottom margin on the plain cell beside one row: on the LAST row the table ran 39.7pt past the merged content, on the HEAD row the head row grew to 54.1pt by it and the table ended at the content. The merge takes its top margin from its head row and its bottom from the row it ends in, each as that row shares it (`TableLayout.MergePadding`, used by `TableHeightCalculator`'s merge pass and the merged cell's content box). newsletters/04's page-2 sidebar, a merge down four rows, ends 14.4pt below its caption, the bottom margin of the text cells beside its last row; read from the head row, it ended at the caption and stood the rest of the page 28px high.
>
> **A merge across a page break (2026-12-23, `_probe_merge1` to `_probe_merge5`, 114 fixtures, each in modes 12 and 15, read off Word's PDFs).** Every fixture shares one page, 200pt of text with lines of exactly 20pt, and Morph was held to Word's line for line. The modes agree unless said:
>
> - **The rows break as any others** (Multi-page Tables rule 4), and the merged cell has a part on each page: its text fills the part, whole lines only, and runs on at the top of the next, under any repeated header. Each part has the cell's margins again.
> - **What is left over grows the last row**, and by what the pages really held: nine lines beside six 30pt rows fill them exactly on one page, but broken after three rows leave 10pt of the first page empty, and the last row is 40pt. If that row no longer fits it is split as any row is, its own cells first and the merged text for as many pages as it takes; with `w:cantSplit` it moves whole, and in mode 15 is split even so where no page holds it (mode 12 lets it run off the paper; Morph uses the mode 15 rule in both). An exact last row never grows, and cuts the text (Morph cuts it only where a page break parts the merge; on one page the text still runs over what follows).
> - **Vertical alignment holds for the first part only**, within that part's own height even where the text runs on. The parts after it are set from the top. Rotated text stays whole in the first part.
> - **Each part is drawn as a cell of the rows it stands on**: its top edge is the first one's own top, a continuation's included, its bottom edge the last one's own bottom, and its shading the merged cell's. A continuation's shading is never drawn.
> - **A nested table** in the merged cell goes over between its rows.
> - **A merge keeps nothing with next by itself.** Only the first paragraph of a row's first cell does, the empty paragraph of a continuation included, so a heading above a merged table needs room for one row.
> - **From mode 15 the repeated header takes in the rows its merges run down into**, and is not repeated at all where that leaves the next row no room. Mode 12 repeats the flagged rows alone, and not while their merged text is still coming over.
>
> `Fragmenter.PlaceTableRowByRowSteps` lists a merge as an `OpenMerge` when its first row is placed and draws it only when the page breaks (`CutMerges`) or its last row is down (`CloseMerges`), since nothing before that says how much of it the page holds; `RegrowRows` sizes the rows to come again after each break. Before this a merge's rows stacked under one another whatever the page held, and the ones past the paper's edge were lost: 25 rows beside a 23-line merged cell, three of those pages in Word, ran 500pt down one. No corpus document moved. Sheets are apart (`ResumeMerges`): Excel prints a merge's text once.


#### Row Heights `DONE`

Explicit row height control: exact (fixed) or atLeast (minimum).

- **OOXML**: `w:trHeight` with `w:hRule` (exact/atLeast) and `w:val`
- **Model**: `TableRow.HeightPoints`, `TableRow.ExactHeight`
- **Test**: `table_explicit_heights/`, `table_layout_tall_row/`, `ExactRowTests`, `CellHeightLawTests`

> **Contributors — the declared height is not the row's box; the margins are added to it (2026-10-01).**
> `TableLayout.DeclaredRowHeight` resolves it, and the calculator, the whole-table floor test
> (`Fragmenter.DeclaredRowFloors`) and the region-top floor all read it. XPS-read on
> `_probe_cellheights` / `_probe_exact12` / `_probe_exact15`, a 60pt row holding one 12pt line, the
> mode 12 and mode 15 renders identical to the hundredth:
>
> | Top / bottom margin | atLeast 60 | exact 60 |
> |---|---|---|
> | 40 / 20 | 120.7 | 79.9 |
> | 20 / 10 | 90.1 | 70.3 |
> | 10 / 40 | | 99.7 |
> | 40 / 0 | | 60.0 |
> | 0 / 40 | | 99.7 |
> | 0 / 0 | | 60.1 |
>
> An **atLeast floor is the content box**, both of the row's margins outside it; an **exact height
> holds the top margin and adds the bottom one**. The text of the exact row still sits a full top
> margin down. resumes/06's 158.4pt summary row under an 18pt top margin is the corpus reading: Word
> draws it 176.5pt and the engine had 158.9. The margins are the row's (see Cell Padding).

> **Contributors — an exact row is a verbatim box, in both directions (2026-09-06).** Word's reference for `table_layout_tall_row` (an 80pt exact company row, then a 530pt exact letter row, after two body lines) settles two rules the engine had inverted. Pagination: the table misses the remainder, and Word keeps the 80pt row on page 1 and opens page 2 with the 530pt row — it flows row by row and moves the exact row that does not fit, whole; it does not lift the rows before it. The engine's "exact-row pre-advance" had moved the whole table (the recipient block landed four lines low on page 2), so `Fragmenter.PlaceTable` now routes an exact-row table that misses the HARD remainder into `PlaceTableRowByRow`, where an unfitting exact row already moved whole (the split exception). Clipping: the company cell's three paragraphs need ~112pt and Word shows two lines of them, the third hidden below the 80pt box — an exact row clips its cells' overflow, so `BuildRow` sets `PlacedCell.ClipContent` for every cell of an exact row (it had been Excel's pinned-row rule alone; the atLeast row keeps growing to its content). Page 1 is now band-for-band Word.

> **Contributors — every cell is cut at its sides (2026-10-21).** Sideways, Word clips a cell's content at the cell's edges in every row, not only an exact one: `PlacedCell.ClipVertically` is the exact-row rule above, and `ClipHorizontally` is now on for every Word and HTML cell. labels/15's swash "from" sets an "f" whose loop reaches 10.8pt left of its pen (the glyph's `xMin` is −338 units at 32pt), and Word cuts it on a vertical line at about 24.6pt, the cell's left edge (20.15pt margin plus 4.5pt `w:tblInd`), its descender tip and crossbar ending on the same line. The glyph itself is not the difference: Word's embedded subset and `src/Fonts`' face carry the identical outline (three contours, the same bounding box). Probed with the same sheet's twenty rows switched from `exact` to `atLeast` (the table then moves to page 2), and the cut is the same. Morph had drawn the loop over the previous label's "21098". labels/15 (Skia SSIM 0.746 → 0.757), newsletters/03 and brochures/06 move toward Word, and no scenario moves away by more than noise.

> **Contributors**: Multi-pass calculation in `TableHeightCalculator.CalculateRowHeights`: content heights first, then explicit `w:trHeight`, then vMerge distribution, then a border-collapse pass. Two Word-matching rules in the content pass: (1) the *last* paragraph's space-after **stacks** on the bottom cell margin (table_default_style: 3pt margins, 8pt after, one 12pt line → Word's 31pt row; an earlier `max(after, bottomMargin)` overlap rule predicted 28pt); (2) the border-collapse pass grows every row by the horizontal edge above it and the last row by its bottom edge too — the full DECLARED stack of the wider of the two rows sharing the line (see Cell Borders, *Cell scope on the grid*). The same overlap rule is mirrored in the fragmenter's vertical-alignment measurement so centred/bottom content stays consistent.


#### Multi-page Tables `DONE`

Tables that span multiple pages with automatic page breaks between rows, splitting a row at a
line boundary when it does not fit.

> **A row whose floor is taller than a page takes a fresh page and is cut there (2026-11-01).** XPS-read on `_probe_rowsplit` (6pt rules, 648pt region): a row of three lines floored at 1000pt, and again at 1200pt, moves whole to a fresh page and is drawn 648.1pt rule to rule, its closing rule at the page foot; the rest of the floor is dropped and the next row starts overleaf. Under a repeated header row it is the same 648.1pt, overrunning the bottom margin by the header's 31pt. Neither LibreOffice lead held: Word does not charge the floor across fragments, and it does not split the row by its floor at all. `Fragmenter.PlaceSplitRow` had placed it at its content's height on the first page. The same probe settled the split edges: a fragment closes with a rule of its own and reopens with another, as the earlier probe found, but the fragment that ENDS the row shares its closing rule with the next row, one 6pt rule where the engine had stacked two.

> **A cell holding only an empty paragraph keeps its mark's height (2026-11-01).** LibreOffice collapses such a cell to a twip under its `COLLAPSE_EMPTY_CELL_PARA` flag; Word does not. On `_probe_emptycell` (6pt rules, empty marks at 48pt and 24pt) rows of empty 48pt marks stood their full line tall mid-table, as a table's last row before a section break, as the last row of the document and beside a cell with text, and Morph's rules fell within a pixel of Word's in every one, so nothing was changed.

> **A row with a declared height splits only where that height fits (2026-10-11).** Word-probed on `_probe_floorsplit_*` (twelve one-line paragraphs, 240pt, in a one-cell row behind filler that leaves a known remainder): with 68pt left the row splits three lines and nine under no `w:trHeight` and under a 40pt one, and moves whole under a 100pt one, alone in its table or second in it, as twelve paragraphs or as one; with 128pt left the 100pt row splits six and six. `Fragmenter.PlaceSplitRow` rejects the split on that test and the caller moves the row. `business-plans/15` opens its seventh page on such a row, which had split and left the page a paragraph's last line.

> **The top of a continued cell keeps only what the space-before adds to the space-after ahead of it (2026-10-11).** Word-probed on `_probe_cellcont_*` (a cell of one-line paragraphs split across pages, the first baseline overleaf against 89.5pt for a cell with no spacing): 30pt before with nothing after opens at 118.9, with 20pt after at 99.7, with 30pt after at 89.5, and 20pt before with 30pt after at 89.5, in compatibility modes 12, 14 and 15 alike, and a 30pt-before paragraph cut by the break carries on at 89.5. That is `ParagraphGap`'s rule carried across the break: the after is laid down where the earlier paragraph ends and the excess is all the later one is owed. `Fragmenter.LayoutCellFragment` had charged the whole space-before in both cases.

> **A row carried whole to the next page is an ordinary row there (2026-10-11).** Read off Word's XPS on copies of `table_multipage` and `header_row_repeat/01`: the first row of a continuation page is pitched exactly as every other row, 28.2pt behind 3pt rules and 25.8pt behind 0.5pt ones. `Fragmenter.PlaceSplitRow` had placed such a row as a FRAGMENT of a split row whenever the sliver advance carried it over, and a fragment closes itself with a bottom rule an unsplit row does not pay (the rule under it is the next row's top edge), so the row stood one rule too tall — 3pt on `table_multipage` — and everything under it on the page that much low. It is placed through `BuildRow` now (`CarriedRowHeightTests`). Both fixtures break their pages where Word does and sit within a pixel of it on every row.

> **A whole table's declared floors are strict (2026-09-05).** `Fragmenter.PlaceTable` sums the rows' `w:trHeight` values and moves the table whole when that sum misses the remainder — content keeps the 2% rounding slack, a floor does not — which is what every controlled floor fixture showed (`_probe_floorfit_single/_last/_mid/_enddoc`: Word moves a floored row whose floor misses the space whatever its content does). Placed after the row-by-row routing, so a long floored table still flows from where it stands. It changed no corpus baseline once the over-wide table rule above had put business-plans/15's cover right; before that the same rule cost that document a page.
>
> **A split cell paragraph must fit WITH its after-spacing (2026-09-05, XPS-read on `_probe_cellheight` / `_probe_cellheight2`).** The same 89 one-line paragraphs fill 28 lines of a flow page and 27 of a single-cell table under Normal spacing (line 276, 8pt after): the cell's 28th line would have ended 0.8pt inside the content bottom, but its 8pt after-spacing would not, and Word moved it overleaf — where the flow lets that spacing hang past the page bottom. With zero after-spacing both hold 48 lines, so a cell has no usable-height deficit of its own; `Fragmenter.LayoutCellFragment`'s split probe now reserves a paragraph's after-spacing behind its last line (`CellSplitAfterSpacingTests`). This closes the "42 against 41 lines" residue that had been carried under todo #25.

- **Render**: `Fragmenter.PlaceTableRowByRow` / `PlaceSplitRow` / `BuildRowFragment`
- **Test**: `table_multipage/`, `table_page_break/`, `business-plans/15`, `CanonicalFragmenterTests`

> **Contributors**: Two routes into row-by-row placement: a table over 110% of a column's
> content height, and — Word's own trigger, probed and landed 2026-08-07 after two reverted
> attempts — a table that merely does not fit the space left. Whether a table fits is
> `Fragmenter.TableFitsHere`: **strictly** for a Word table, and with the old whole-table slack
> (2% at a region top, an effective 4% below one) only for a spreadsheet's grid
> (`TableProperties.IsSheetGrid`), whose fit-to-page scale fills the page and whose pagination
> is Excel's, which the engine only approximates.
>
> **Word fits a row strictly (2026-09-30).** Probed by sliding a borderless table down a Letter
> page (a spacer paragraph of exact height above it, binary-searched for the last position that
> keeps the probed row on page 1; content bottom 720pt), identical in compatibility modes 12 and 15:
>
> | Fixture | row bottom at the last kept position |
> | --- | --- |
> | one row, one line, no padding | 720.02 |
> | one row, one line, 20pt bottom padding | 720.02 (line bottom 700.02) |
> | one row, one line, 20pt after-spacing | 720.02 (line bottom 700.02) |
> | last of three rows, 20pt bottom padding | 720.02 |
> | one row of three lines, 20pt bottom padding | first line + padding at 720.02 — the row splits |
>
> So the whole box — top padding, full lines, the last paragraph's after-spacing, bottom padding —
> has to clear the margin, and the whole-table path's 4% slack had let tables overhang it where
> Word moves the row. COMPASS's stocktake report showed it: two option rows placed 21pt past the
> margin, one only 0.9pt past by its bottom padding with its text well inside, both moved by Word,
> and the report ran a page short of Word from there. Taking the slack off Word tables moved no
> Word document in the corpus but `resumes/13`, onto Word's pages 3-5; the Excel grids it would
> have spilled (`check-register` gained a page) are what `IsSheetGrid` keeps it for.
>
> Probe-measured row rules (`_probe_multirow_*`, `_probe_straddle_*`, `_probe_cantsplit_*`,
> `_probe_trail2_*`, plus `resumes/06` and `letters/04` measured in situ, 2026-08-07):
>
> 1. **Rows flow into the remainder.** A multi-row table starting near the page bottom puts as
>    many rows as fit there, with or without a keep-next heading above it (Word band-measured:
>    4 of 10 rows fill a 204pt remainder, the rest overleaf).
> 2. **A straddling row splits at a line boundary** when at least one of its lines fits
>    (`_probe_straddle_25`/`_35`: exactly 2 and 3 of the row's 4 lines placed); with no room
>    for a single line it moves whole. A first row with the whole remainder splits the same way
>    (`_probe_cantsplit_fit_off`: 13 of 20 lines, 7 overleaf).
> 3. **The split-acceptance test**: a first fragment offered only a region remainder stands
>    only when something continues overleaf AND the placed content fits the space; otherwise
>    the split is rejected and the row moves whole. This is what turns unbreakable content
>    (a nested table force-placed into the remainder) and floor-only misses into the moves
>    Word makes, and its absence is what wrecked the two earlier trigger attempts (129 pages
>    then 3 documents regressed). LibreOffice implements the same rejection
>    (`lcl_RecalcSplitLine`, tabfrm.cxx:868-884).
> 4. **A page breaks between the rows of a vertical merge as between any others**, a row 1pt
>    over the margin moving and one with room for a line splitting, and the merged text carries
>    on overleaf (Vertical Merge, probed 2026-12-23). Until then the engine held a continuation
>    row to the one above and let it run off the paper, read off `resumes/06`'s sidebar
>    (2026-08-07), whose last rows the engine set past the margin then. Fixes to the heights above
>    them have since brought the table to an end at 707pt of a 792pt page, and the document
>    keeps its three pages without the rule.
> 5. **An atLeast `w:trHeight` floor participates in break decisions and reserves STRICTLY.**
>    Probed four ways (`_probe_floorfit_single`/`_last`/`_mid`/`_enddoc`): a 30pt-floored row
>    of one 12pt line offered a 24pt remainder moves whole in every structure — single-row
>    table, last row, mid row, end of document — and `business-plans/13`'s landscape pages
>    break exactly where the floored row's floor crosses the bottom margin (box to 519.4pt,
>    floor to 541.2, margin 540). A content-only fit was briefly landed off an in-situ
>    letters/04 reading; that keep was upstream height drift, not a fit law — the drift was
>    root-caused on 2026-08-08 as the cell-measure contextual-spacing hole (see Contextual
>    Spacing), which sized that document's address row 54pt over its drawn content. A
>    content-sized row is strict too (see the 2026-09-30 probe above): the reading that Word
>    kept `business-plans/15`'s content-sized 79.6pt boundary table 13pt past the margin was,
>    like the letters/04 one, a measurement of drift rather than a law — that document did not
>    move when the slack came off, and so is a row of a vertical merge (rule 4). An exact row's declared box is verbatim in both
>    directions and fits as declared. A whole row carried to a region top keeps the authored
>    floor (`_probe_trail2_nested`: AFTER text at 174.72pt, margin plus the full declared
>    height).
> 6. **Fragment chrome**: a fragment pays its own horizontal border edges out of the cell
>    budget, draws its full box including rules at the split edges (Word closes the outgoing
>    fragment at 708.96 and reopens the continuation at 72.00 in `_probe_cantsplit_tall_off`),
>    and sizes tight to its content rather than stretching to the region bottom. Repeated
>    `w:tblHeader` rows re-emit above every fragment that follows a break, including a first
>    fragment carried by the sliver advance — and they do **not** cost the row beneath them the
>    carried-to-a-region-top floor of rule 5. That flag has to be snapshotted before the header
>    loop, which advances the cursor and clears it; reading it afterwards sized
>    business-plans/13's first data row from content at 11pt against its declared 21.6pt on
>    pages 14, 16 and 20, putting the eight rows below it 23px up the page at 150 DPI.
> 7. **`w:cantSplit` is honoured until the row exceeds a full region's height**, at which point
>    the row overflows and clips rather than splitting (`_probe_cantsplit_tall_on`) — and a
>    cantSplit row that fits a fresh page moves whole (`_probe_cantsplit_fit_on`). A row with no
>    `w:cantSplit` of its own takes its table style's (`w:tblStyle`'s `w:trPr`, the nearest
>    declaration on the `w:basedOn` chain winning; `TableStyleParser.ResolveStyleCannotSplit`).
>    COMPASS's stocktake report settles it (2026-09-30): its rows take cantSplit from the table
>    style alone, Word carried a straddling three-paragraph row of it whole to the next page, and
>    once the style's cantSplit was taken out Word split that row at exactly the line boundary the
>    engine uses. Before this only the row's own flag was read, so every such row split. It moved
>    no corpus document: `resumes/05` (FigureTable) and `header_full_bleed_banner` (Bidtable)
>    define such a style, but none of their tables uses it.
> 8. **Trailing empty rows are carried, never absorbed** (`_probe_trail2_*`: 108 borderless
>    12pt exact-line rows filling two bands, then a 100pt trailing row, then a text paragraph
>    whose position on the continuation page reads the row's fate). A trailing row holding an
>    empty paragraph, an empty nested table or a bordered nested table all move overleaf with
>    their height honoured — the paragraph after the table starts at 174.72pt (72pt margin +
>    100pt row + the first-line ink offset), where absorption predicts ~74.4. LibreOffice has no
>    absorption rule either. The engine's old `lastVisibleRow` absorption was removed 2026-09-24
>    with no corpus page changing.
> 9. **The page a document-final empty paragraph overflows onto is rendered**
>    (`_probe_trail2_flowblank`: 54 exact lines plus a trailing empty paragraph is two pages,
>    page 2 blank). Mid-document it is the same, with one exception, settled 2026-10-01 on a page
>    filled exactly by 54 exact 12pt lines (`_probe_sbo1`-`_sbo5`): the empty paragraph that
>    CARRIES a next-page section break takes no page when it overflows — the next section opens on
>    page 2 — while an empty paragraph overflowing ahead of that mark, of a page break or of a
>    page-break-before paragraph gets a blank page of its own (3 pages each). `Fragmenter.PlaceSectionMark`
>    takes such a mark back off the fresh page it overflowed onto. It replaced a blanket drop of every
>    mid-document page holding only empty lines, recorded as compensating for upstream height drift in
>    14 documents. That drop was standing in for the mark rule: by 2026-10-01 it removed 28 pages in
>    19 documents, every one the empty mark of a next-page break. Two of those documents also hid
>    bundled-font errors that pushed an ordinary empty paragraph over with the mark: cards/08 bundled
>    a third-party "The Hand" (a 1.44em line box against Office's 1.20em) and newsletters/04 an old
>    Euphemia (version 5.00, whose 84-unit hhea gap Office's 6.00 drops). Both now bundle Office's
>    faces, and every Word scenario's page count matches. `resumes/06` paid the final-page
>    rule with a fourth page until 2026-10-01; the recorded cause, ~13.6pt of drift in rows 0-9,
>    was wrong. Its education table ran 149pt long — every skill-bar nested table charged a flat
>    50pt and its trailing mark a full line — and the margins sat inside its 158.4pt floor
>    (see Nested Tables and Row Heights). With those measured it is three pages, as Word's.


### 4.4 Advanced Table Features


#### Floating Tables `DONE`

Tables with absolute positioning on the page.

- **OOXML**: `w:tblpPr` (table positioning properties)
- **Model**: `TableProperties.IsFloating`, `FloatingXOffsetPoints`/`FloatingYOffsetPoints` (`tblpX`/`tblpY`), `FloatingHorizontalAnchor`/`FloatingVerticalAnchor`, and `FloatingDistance` (`leftFromText`/`rightFromText`/`topFromText`/`bottomFromText`); the side a table names, from `tblpXSpec` (left, center, right, inside, outside) or else its `w:jc`, is `FloatingAlignment`, which outranks the offset.
- **Render**: in the body, a text-anchored floating table takes room in the flow at its offset (`Fragmenter.PlaceFloatingTable`); a page- or margin-anchored one stands at its absolute position on the page its anchor paragraph is on — the closing section's last page when that paragraph is the empty one carrying a next-page section break. Body text does not wrap beside a body floating table. In a cell, one anchored to the text both ways has the cell's text wrap round its box out to its distances: a paragraph that meets it sets in the strip beside it when that is 36pt or wider, otherwise under it with the space in front of it kept, and the row grows to hold the table and its `bottomFromText` (`CellFloatWrap`, shared by the cell placement and `TableHeightCalculator`; Word-probed on `_probe_cellfloat`). One anchored to the margin or the page stands there vertically, outside the cell's flow. Across, a table in a cell anchored to the text or to the margin is measured from the cell's text and pulled back so it ends no further right than the cell's edge; only a page anchor is measured from the page (Word-probed on `_probe_nestedfloat`, a 216pt cell whose text starts at 72.6pt: `tblpX` of 1 twip, 72pt and 144pt set the nested text at 73.2, 145.2 and 216.0, 288pt still at 216.0, and a margin anchor at 72pt at 145.2, as the text anchor). agendas-minutes/14's address block, measured from the page margin, stood 50pt right of Word's; it now sets its text at 430.05pt against Word's 429.43.
- **Where it stands across (2026-12-24, XPS-read on `_probe_cells` 4 to 6)**: at the side it names of the page, the margins or the column, whichever `horzAnchor` says, `outside` being the right of an odd page and the left of an even one; Morph had read none of these on a body table. `w:tblpX` is stored one more than it means ([MS-DOC] `XAS_plusOne`), so the 1 that Word writes is no offset and 301 is 300 (`TableStyleParser.FloatingOffset`). In mode 15 the offset places the outer edge of the first rule and `w:tblInd` counts for nothing; in modes 12 and 14 it places the first cell's text, `w:tblInd` further in. Not modelled: a table with no rules that names the right or the centre stands 0.75pt or half that further left in mode 15, where one aligned by `w:jc` does not.
- **Test**: `CellFloatingTableTests`, `CanonicalFragmenterTests` (floating tables), `TablePlacementTests`, `labels/09`, `agendas-minutes/14`

> **AI**: Text wrapping beside a floating table is modelled only inside a cell, and there per paragraph: Word decides each line against the table's box, and sets even a strip a letter wide (an 8.6pt strip took "AFTERA" a letter a line), where a strip under 36pt sends the paragraph under the table here. Body text never wraps beside a body floating table; a text-anchored one pushes the text below it instead.


#### Table Auto-fit `DONE`

Automatic column width adjustment based on content.

- **OOXML**: `w:tblLayout` with `w:type="autofit"` or `"fixed"`
- **Model**: `TableProperties.IsAutoFit` (default `true`, matching Word's behaviour for tables without an explicit layout type)
- **Parse**: `DocumentParser.ParseTable()` reads `w:tblLayout/@type`; only `fixed` flips the flag
- **Render**: `TableLayout.CalculateColumnWidths`. **Overflow and width source both depend on the mode.** An autofit table that overflows with NO width of its own is scaled back to the text column; one with a declared `w:tblW` (dxa or pct) keeps it, as a FIXED one keeps its declared width, bleeding past the margins — XPS-read on `_probe_wide12` / `_probe_wide15` (2026-09-05): a 630pt dxa autofit table on a 468pt column stays 630 whether left-aligned (off the page), centred (−9 to 621, on the column's centre) or right-aligned (ending on the column's right edge), and a 120% pct table is 561.6 in mode 15 and 575.4 in mode 12. `Fragmenter.ComputeTableX` lets that slack go negative. business-plans/15's cover was the victim: its 630pt centred title table, squeezed to the column, wrapped "Business Plan" to a third line and pushed the floored contact table below off page 1. A fixed one keeps its declared width and bleeds past the margin, which is how a template's banner table spans the full page (`nonstandard_main_part_name`'s header declares a 625.4pt grid at a −79.65pt indent inside a 487.35pt column and Word draws it edge to edge). And for a fixed table the **`w:tblGrid` is authoritative while the per-cell `w:tcW` is advisory** — `labels/13`'s grid is exactly its text column while its cells declare 17.4pt more, and Word lays the sheet out at the grid. Those two rules are joined at the hip: reading the tcW sum only looked right while over-wide tables were squeezed back, because the squeeze was cancelling the wrong width. When `IsAutoFit` is true *and* the cells leave a column's width unsaid, `ContentBasedColumnWidthSteps` measures each cell's preferred (single-line natural) and minimum (longest unbreakable token) width via `IParagraphMeasurer` and `FitColumns` distributes the table's width — preferred when it fits, interpolated min↔preferred when preferred overflows but min fits, or scaled-down min when even min overflows.
- **A column its cells give no width takes its text's, whatever the grid says (2026-12-24, read over COM on 200 tables, `_probe_tables1` to `_probe_tables6`)**: such a table had kept its grid, grown to the text column. `w:tblGrid` moved nothing in any table with a column no cell states: "Alpha" and "Bravo two" on a grid of 200 + 200pt are 36.55 + 56.5pt, as on a grid of 400 + 400, one without widths, or none, and with `w:tblW` absent, `auto` or 0. A `w:tblW` in points or percent is shared out in proportion to the text (183.85 + 284.15 at 100%). A column stated 150pt keeps it while the others take what is left, and gives way only when they are down to their longest words. A column stated as a share of an automatic table makes the table as wide as its own text and the others' need (50% beside 93.25pt of text: 186.5). A `w:tcW` of 0pt keeps the column to its longest word, and `auto` says nothing whatever its number. A `w:tblLayout` or a `w:tblW` in the table's style is not read by Word, nor by Morph. Compatibility modes 12 and 15 agree but for the text column's width.
- **A percentage narrows the columns too (2026-12-24, XPS-read on 160 tables, `_probe_cells6` and `_probe_cells7`)**: a table whose `w:tblW` is a percentage had grown its columns to it and never shrunk them, so one whose grid adds up to more ran off the page. Word takes the excess out of the columns in proportion to each one's room above its minimum: its longest word in an automatic table (`FitColumns`), and its cells' margins, or half their rules where wider, and one point in a fixed one, whatever its text (`NarrowColumns`). 100 + 500pt at 25% of 468 come to 26.1 + 90.9 fixed and 28.4 + 88.6 automatic, where the widths' own proportion is 19.5 + 97.5. The widths it starts from are the cells', and the grid's only where they state none. Every fixed table of the probes lands on Word's pixels and every automatic one within one. A grid a twip over its percentage only because it is whole twips is scaled by that much, which decides a half pixel (agendas-minutes/17).
- **What a column's content is (the same probes)**: the widest line with its indents (the first line's, a hanging one's and a list marker's included) or the longest word with the indents of its line; a spanned cell widens its columns in proportion to what they already are, so one no cell stands in alone gets nothing; a nested table counts for what its own cells state or hold and not for its grid, unless its `w:tblW` is in points; `w:noWrap` keeps a cell that states no width to one line; and text set down the column takes its lines' height, spacing included. All of it lands within 0.1pt of Word but for the vertical text (0.67pt a line under), a negative left indent (5.45pt under) and columns whose longest words together pass the text column (up to 3.4pt off). No corpus table with a grid leaves a column unsaid, so none moved.
- **What Word measures (probed 2026-10-02, `_probe_autofit` / `_probe_autofit2`)**: the text's LINEAR advance — design units scaled at the size as authored, plus GPOS kerning scaled the same way — and not the whole-pixel advances it draws with, which are what its XPS output records. 990 single-cell tables with no `w:tblW`, no `w:tcW` and an empty grid (66 texts in each of 15 variants: Calibri, Arial, Aptos and Times New Roman; 10, 11 and 12pt; compatibility modes 12 and 15; kerning on and off; borders of 0.5, 3 and 6pt; cell margins of 0, 5.4 and 20pt), each column read off the XPS from the centre of one border rule to the centre of the next: content width = linear width + 2 × max(cell margin, half the border) to within 1px on 902 of them and within 1.7px on all. What it runs over by is a rounding: Word takes the linear width up to a whole twip, and stands text in the cell on the nearest pixel (2026-12-28, `TableLayout`, `TableAutofitTests.AColumnOfText_IsAWholeNumberOfTwips`). Read the column from the rules, not from the cell's clip rectangle, which spans border centre to border centre for a hairline and inner edge to inner edge for a thick border. Each text was set at four run lengths so the slope separates the measures whatever the margins do: 12pt Calibri `n` grows the column 10.53px a glyph (10.51 linear, 11 drawn) and `c` 8.47px (8.46 linear, 8 drawn), so forty `n` make a 420px column where the drawn advances say 440. Kerning enters linearly: ten `To` set solid are 185px wide, 203 unkerned. When the preferred widths exceed the page, the min↔preferred interpolation above reproduces Word's split to within 0.6px a column on 18 two- and three-column tables when it is fed linear widths, which is what the measurer supplies; fed the drawn widths the `.wordadvances` sidecars carried until 2026-10-02 it was up to 15px out.
- **How Word distributes (probed with monospaced content whose preferred and minimum widths are arithmetic — a 15-token cell, a single 30-character token, a short cell)**: the CSS auto-table rule. Word lays the three out at 278.2 / 180.7 / 23.3pt against the auto-table prediction of 276.5 / 180.0 / 25.5, and refutes proportional-to-preferred, which wants 304.4 / 152.2 / 25.4. `ContentBasedColumnWidthSteps` implements that rule and reproduces Word's columns and wrap point exactly; a corpus table that had skewed 11/9 wide was its input, a style `w:sz` inherited through `w:basedOn` that the whole-table `w:rPr` reader dropped (`ResolveStyleRunProperties` walks the chain; the columns land within 0.9pt of Word, three of seven exact).
- **Declared cell widths are a size, not a shape (2026-10-12)**: an autofit table with `w:tblW="auto"` whose every column is covered by a declared `w:tcW` keeps those widths and does not grow to its container. agendas-minutes/14's centred table declares 461.8pt of cells on a 468pt column and Word draws it 461.8pt wide, 3.1pt in from each margin; table_text_direction's 300pt of cells stay 300pt on a 451pt column. Growing them to the container moved every column edge and the wraps with it: 22 of the 36 pages the change touched came closer to Word, table_text_direction from 3.33 to 0.34. A column only a spanned cell declares counts (2026-12-24): resumes/10's tables are 319.5 + 148pt in Word on a 468pt column, and resumes/17's 539.2pt on 540, where both had grown to the column.
- **An empty cell holds 0.3pt (2026-12-16, read over COM on `_probe_emptycell`, `_probe_pad12` and `_probe_padnormal`)**: an empty cell between 0.5pt paddings is 1.3pt wide whether its mark is 4, 12 or 48pt and whether or not it holds an empty run, and 0.3pt wider than its paddings under 0, 5.4 and 10.8pt ones too, while a cell of text takes its text alone ("a" in 10pt Times New Roman, 4.45pt inside the paddings). `ColumnContentWidthSteps` gives every cell at least that much content; it had given an empty one none.
- **Test**: `table_autofit_no_widths/`, `TableAutofitTests`, `TableColumnFitTests`, `UnstyledTablePaddingTests`

> **AI**: Not done: a table every column of which its cells state, some only by spanned cells, keeps its grid, where Word works the columns out from the cells and the text (a grid of 50 + 250pt under a span of 300 and a first cell of 100 is 100 + 200 in Word). Word writes a grid that agrees, so this is another program's file. A FIXED table's `w:tcW` also stands over its grid in Word (150 + 50 stated on a grid of 100 + 300), which labels/13 seemed to say it does not.


#### Header Row Repeat `DONE`

Repeats the first row(s) as header on each page when a table spans multiple pages.

- **OOXML**: `w:tblHeader` within `w:trPr`
- **Spec**: [Table Header](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.tableheader)
- **Model**: `TableRow.IsHeader`
- **Parse**: `DocumentParser.ParseTable()` reads `w:trPr/w:tblHeader`
- **Render**: `Fragmenter.PlaceTableRowByRow` re-emits the contiguous leading header rows after each break before continuing with the data row, and `Fragmenter.PlaceSplitRow` does the same above every fragment that follows one (the continuations, and a first fragment the sliver advance carried to a fresh region).
- **Test**: `header_row_repeat/`, spec test `CanonicalFragmenterTests.A_row_carried_under_repeated_headers_keeps_its_declared_height`

> **Contributors**: Only the row-by-row path repeats headers — a table placed whole draws them once. Both re-emission sites build the header with `BuildRow` off the shared `rowHeights`, so a repeated header is the same box as its original; `PlacedTableRow.IsRepeatedHeader` marks it for painters. Header rows that would leave no room for the row after them, or for its first line where it may split, are not repeated on that page. The re-emission moves the cursor and clears `atRegionTop`, which is why the row beneath it needs the flag snapshotted first — see rule 6 under Multi-page Tables.


#### Table Alignment `DONE`

Horizontal alignment of the table on the page (left, center, right).

- **OOXML**: `w:jc` within `w:tblPr`
- **Spec**: [Table Alignment](http://officeopenxml.com/WPtableAlignment.php)
- **Model**: `TableProperties.Alignment` (`TextAlignment` enum; Justify is treated as Left)
- **Parse**: `DocumentParser.ParseTable()` reads `w:tblPr/w:jc` (`TableJustification`)
- **Render**: `PageRenderer.ComputeTableX` shifts the table by `(ContentWidth - tableWidth) / 2` for Center and `(ContentWidth - tableWidth)` for Right; both backends
- **Test**: `table_alignment/`, spec test `TableAlignmentTests`

> **Contributors**: When the table is wider than the content area, `Math.Max(0, slack)` keeps it pinned at the left edge instead of shifting off-page.


#### Right-to-Left Tables `DONE`

A table whose columns run from right to left, as Arabic and Hebrew documents have them.

- **OOXML**: `w:bidiVisual` within `w:tblPr`
- **Spec**: [BiDiVisual](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.bidivisual)
- **Model**: `TableProperties.IsRightToLeft`
- **Parse**: `DocumentParser.ParseTable`, the table's own switch alone: Word passes over one in a table style
- **Layout**: `Fragmenter.CellLeft` and `FromItsStart` place the cells and the table, `TableLayout.AsPlaced` its borders, and `TableStyleParser.ResolveTableShifts` how far it hangs past the margin
- **Export**: `dir="rtl"` on the `<table>`, each cell turning its own text back with `dir="ltr"`
- **Test**: `RightToLeftTableTests`

> **Word-probed (2026-12-27, three tables' worth of alignments, indents and rules in modes 12 and 15, in the page, a cell, a header and floating, off the XPS).** The table is its left-to-right self seen in a mirror. It starts at the right margin, its first column there, and an indent is from there; `w:jc w:val="right"` puts it at the left. The border Word calls left is drawn at the right, and a cell's own likewise, but a cell's margins keep their sides, and so does its text. The columns a row leaves out before its first cell are at the right. A floating one stands at the side it names. Morph laid all of them out from the left. Its rules are within two of Word's 120-dpi pixels: Word rounds a mirrored table's by a rule that is not known.


#### Table Cell Text Direction `DONE`

Rotated text direction within cells (bottom-to-top, top-to-bottom).

- **OOXML**: `w:textDirection` within `w:tcPr`
- **Model**: `CellTextDirection` enum (`LeftToRight`, `BottomToTop`, `TopToBottom`); `TableCellProperties.TextDirection`
- **Parse**: cell-properties parser reads `w:textDirection` and maps `btLr` → `BottomToTop`, `tbRl` → `TopToBottom`
- **Spec**: [TextDirection](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.textdirection)
- **Render**: Skia's `PageRenderer.RenderVerticalCellContent` wraps the cell's content draw in `SKCanvas.Save / Translate / RotateDegrees(±90) / Restore` around the bottom-left (btLr) or top-right (tbRl) of the content rect. ImageSharp renders the unrotated text into a temp `Image<Rgba32>` and applies `Mutate(_ => _.Rotate(±90))` before blitting at the cell's content origin.
- **Export**: `HtmlExporter.CellStyle` maps `btLr` → `writing-mode: sideways-lr` and `tbRl` → `writing-mode: vertical-rl`, so the browser lays out (and wraps) the vertical text itself
- **Test**: `table_text_direction/`, `RotatedCellTests`
- **Layout**: `Fragmenter.LayoutRotatedCellContent` lays the content out in an unrotated box of the cell's height by its width, centred on the cell, and wraps it in a `PlacedRotatedGroup` (−90° for `btLr`, +90° for `tbRl`) that every painter draws rotated about that box's centre — restored 2026-09-05; the direction had been parsed and never consumed since the engine flip (feature_capture/01's "Header" ran horizontal)

> **Contributors — a rotated cell's text asks nothing of its row (2026-10-21).** `TableHeightCalculator.MeasureVerticalCellHeight` charges an auto row only what the cell's paragraphs would need with their text taken out: a line at each paragraph mark's pitch. The text then wraps against the height the row takes from its other cells, breaking mid-word where a word is longer (the long-word split), and a rotated cell clips its content at its box in both directions (`PlacedCell.ClipVertically`). Word-probed (`_probe_rotated`, a 20pt rotated "Header" per row, 150 DPI): beside one 20pt line the row is 52px, that line's height, and the word sets "He / ad / er"; beside four lines it is 203px and the word stands whole; alone, or beside an empty cell, it is 32px, one 11pt mark line, the word broken a letter a column with its "r" cut off at the cell's side; a 36pt mark makes that row 95px; 8pt and 72pt text leave it at 32px, the 72pt "H" cut at the box. Morph lands 53 / 206 / 33 / 33 / 94 / 33 / 33px with the same breaks. The engine had grown the row to the text's natural width, so feature_capture/01's "Header" stood whole in a 35pt row where Word sets "Hea / der" in 24pt. Vertical alignment within rotated cells is still treated as Top.


#### Row-Level Table Property Exceptions `DONE`

Per-row overrides of table-level properties — most commonly used to suppress borders or override cell margins for an individual row without affecting the rest of the table.

- **OOXML**: `w:tblPrEx` within `w:tr` (containing `w:tblBorders`, `w:tblCellMar`)
- **Spec**: [TablePropertyExceptions](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.tablepropertyexceptions)
- **Model**: `TableRow.OverrideBorders`, `OverrideInsideHBorder`, `OverrideInsideVBorder`, `OverrideCellPadding`
- **Parse**: `DocumentParser.ParseTable` reads `w:tblPrEx/w:tblBorders` and `w:tblPrEx/w:tblCellMar` from each row. An inside-border override is stored whenever the ELEMENT is present, visible or not — `w:insideH`/`w:insideV` `val="none"` is an explicit suppression, and skipping invisible values let the table style's inside borders resurface on rows that switched them off (newsletters/04's layout tables nil every row's borders through `w:tblPrEx` and grew column dividers Word never draws).
- **Render**: `TableLayout.ResolveCellBorders`, `GetEffectivePadding`, and `GetEffectiveMargin` accept the row and prefer its overrides over `TableProperties` defaults; cell-level explicit values still win over both. The resolver is also NEIGHBOUR-aware: a facing cell's explicit `w:tcBorders` whose shared edge is invisible suppresses this cell's style-inherited inside border (Word lets a direct `nil` beat a table-style border from either side), following a vertical merge up to its span head since the merged region is one cell.
- **Test**: `TablePropertyExceptionsTests` (unit + end-to-end against `newsletters/04`)

> **Contributors**: Resolution order is **cell explicit → row override → table default**. Only border + cell-margin overrides are modelled; less-common `w:tblPrEx` children (e.g. `w:tblLayout`, `w:shd`) are ignored.


#### Conditional Formatting (Banded Tables) `DONE`

Cell-level flags selecting which `w:tblStylePr` block applies (first row, last row, first column, banded rows, banded columns, etc.). Affects header-row colouring, banded rows/columns, and corner-cell styling.

- **OOXML**: `w:cnfStyle` within `w:tcPr` / `w:trPr`; `w:tblStylePr` blocks inside the table style; `w:tblLook` gating which conditions auto-apply
- **Spec**: [ConditionalFormatStyle](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.conditionalformatstyle)
- **Model**: `ConditionalFormatFlags` mirrors `w:cnfStyle`; `TableStyleBorderInfo.Conditionals` holds per-region `ConditionalFormat` (borders, shading and the region's `DeclaredRunProperties`)
- **Parse**: `TableStyleParser.ParseConditionalFormatFlags` reads cell/row flags. `ParseTableLookMask` reads `w:tblLook`. `ResolveActiveConditions` cascades regions in ECMA-376 priority order (whole-table → bandHorz → bandVert → lastCol → firstCol → lastRow → firstRow → corner cells). The whole-table `w:tblBorders` under the regions comes from `ResolveStyleBorders`, which walks `w:basedOn` per side (see below)
- **Render**: not a separate render step — the cascade resolves to the existing `Borders` and `BackgroundColorHex` cell properties, which both backends already paint
- **Test**: `ConditionalFormattingTests` (spec tests + end-to-end against `agendas-minutes/15` which uses `BlueCurveMinutesTable` with a `firstRow` shading override); `TableStyleBorderInheritanceTests` for the `w:basedOn` merge, end-to-end in `header_full_bleed_banner/` (two sibling styles over one inherited grid, differing only in their `firstRow` fill)

> **Contributors**: Cell- and row-level explicit `w:shd` / `w:tcBorders` win over conditional formatting. When a row/cell carries no `w:cnfStyle`, the cascade derives flags from grid position (firstRow, lastRow, firstColumn, lastColumn, banding) — but only for the conditions that `w:tblLook` permits (e.g. `w:noHBand="1"` suppresses horizontal banding). Run properties inside `w:tblStylePr` (font, size, colour, bold/italic/caps) are cascaded — see the ladder below — and of its paragraph properties the alignment is (Table Style Paragraph Properties); its spacing and indents are not.

> **Contributors — the `w:tblStylePr` run-property ladder.** Resolved in `ParseRunProperties` against `tableStyleRunDefaults`, the whole-table `w:rPr` with the cell's matching conditional region layered over it, computed before the cell's content is parsed (save/restore, so nesting cannot leak). The rung sits between the document defaults and the paragraph style, which is why it needs `DeclaredRunProperties` — every member nullable, so "this rung said nothing" stays distinguishable from "this rung said the default". That tri-state modelling is the prerequisite an earlier attempt lacked; it mirrors what `StyleParagraphSpacing` already does for the `w:pPr` side.
>
> Word-probed with a table style declaring `Courier New` + `w:b` + `sz 18` + red on its `firstRow`, and `sz 40` + blue for the whole table, against a paragraph style declaring `sz 28` + green + `w:b w:val="0"`:
>
> | cell | paragraph style | direct | Word renders |
> | --- | --- | --- | --- |
> | A1 | — | — | Courier, bold, 9pt, red |
> | A2 | sz 28, green, `b=0` | — | Courier, **bold**, 14pt, green |
> | A3 | — | sz 32 | Courier, bold, 16pt, red |
> | A4 | — | `b=0` | Courier, not bold, 9pt, red |
> | B1 (no conditional) | — | — | 20pt blue |
> | B2 (no conditional) | sz 28, green | — | 14pt green |
>
> A2 is the informative one: size and colour come from the PARAGRAPH style, font from the conditional — the ladder is whole-table < conditional < paragraph style < direct (ECMA-376 §17.7.2), exactly as the `w:pPr` side already resolves.
>
> **Toggles do not follow that ladder — they XOR** (§17.7.3), and Word really behaves this way. Probed with a `firstRow` region declaring `w:b`: a paragraph style that ALSO declares `w:b` renders **not bold**, one declaring `w:b w:val="0"` renders bold, and one silent on it renders bold. Direct formatting is not a style rung and overrides the result outright. Implemented as `DeclaredRunProperties.ToggleAcross`, which the character style goes through as well (Style Inheritance & Cascading). An override-style implementation passes the ordinary cases and silently unbolds the both-on case, so this is worth keeping measured.
>
> **The whole-table `w:rPr` inherits through `w:basedOn`**, resolved by `ResolveStyleRunProperties` the same way `ResolveStyleBorders` and `ResolveStyleCellPadding` walk the chain for sides and margins — each property from the nearest ancestor that declares it. Same template shape those two exist for: a base style carries the formatting and a per-variant style based on it adds nothing but its own `w:tblStylePr` blocks. Reading only the leaf dropped the base's `w:sz` entirely, and because the autofit measurement runs off the parsed run properties the damage was not just visual — a summary table whose chain sets 9pt measured its cells at the document default 11pt, inflating every preferred width by 11/9 and skewing the column distribution. Fixing it took that table's columns from up to 10pt out to within 0.9pt of Word, three of seven exact.
>
> **The CONDITIONAL blocks inherit per child block (Word-probed 2026-10-30, `_probe_tblinherit`).** A region's `w:tcPr` and `w:rPr` each come WHOLE from the nearest style in the chain whose `w:tblStylePr` for that region declares that block (`TableStyleParser.ResolveStyleConditionals`). The base's first row set 20pt text over a red fill and a 6pt blue bottom rule: a derived first row declaring only `w:b` kept the fill and the rule and set its bold at the default size; one declaring only a green `w:shd` kept the 20pt text and lost the blue rule. The per-property merge modelled here before kept the base's size and rule in both, and the region taken whole (before that) dropped the base's bold under a derived recolour.
>
> Landing this moved 13 of 325 scenarios, five of them closer to Word and most of the rest metric-invisible. It also raised the corpus AE sum by +0.10, effectively all of it `business-plans/15` p14, where the now-correct `w:caps` makes "ANNUAL %" wrap in a column Morph sizes too narrow — the autofit gap tracked as `src/todo.md` #10, not a fault in the cascade.

> **Contributors — the style's own `w:tblBorders` inherit through `w:basedOn`.** `ResolveStyleBorders` walks the chain taking each side (plus `insideH`/`insideV`) from the NEAREST ancestor that declares it, exactly as `ResolveStyleCellPadding` does for the margins; a side declared `w:val="none"` STOPS the walk for that side, since that is a derived style switching a base's rule off. The common template shape makes this load-bearing: a base style carries the grid and a per-variant style based on it adds nothing but a `w:tblStylePr` header colour. Reading only the leaf's own `w:tblPr` dropped every rule in such a table while the header band still painted, so it looked deliberately borderless rather than broken. The CONDITIONAL blocks inherit per child block instead (above).

#### Table Style Paragraph Properties `DONE`

A table style's own style-level `w:pPr` applies to every paragraph inside tables that reference it. ECMA-376 resolves a paragraph in a table as **docDefaults → table style `w:pPr` → paragraph style chain → direct `w:pPr`**, so the table style overrides the document defaults and yields to anything the paragraph's style chain declares.

- **OOXML**: `w:pPr` as a direct child of `<w:style w:type="table">` (distinct from the conditional `w:tblStylePr/w:pPr` above)
- **Model**: `StyleParagraphSpacing` — nullable spacing, indent and alignment fields, so "declared as zero" stays distinguishable from "not declared"; `ConditionalFormat.Alignment` for a region's
- **Parse**: `DocumentParser.ExtractDeclaredSpacing` builds one map per style type, each resolved through `w:basedOn`; `ParseTable` publishes the table's style id (save/restore, so nesting cannot leak) and the paragraph resolution applies the table value wherever the paragraph style chain is silent
- **Test**: `TableStyleParagraphSpacingTests`, `TableStyleAlignmentTests`

> **Contributors — alignment (`w:jc`), Word-probed 2026-12-27 with document defaults that align left, centre and not at all, off the XPS.** A table style's alignment stands over the document's defaults and under a paragraph style that declares one, Normal included, as the spacing does. A region's (`w:tblStylePr/w:pPr/w:jc`) stands over the style's, and its first row's over its first column's. A paragraph's own `w:jc` stands over them both, unless it only repeats what the paragraph has without the region: Word drops such a one as it reads it, so `w:jc="left"` in a first row that its style centres is drawn centred. A text box in a cell is outside the style, and what an embedded HTML file makes of it is in `docs/html-import.md`. Morph passed the alignment over.

> **Contributors**: The archetype is `resumes/07`, whose tables use `TableGrid` declaring `<w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr>` — zero space-after and single line spacing for every cell paragraph, immune to that document's 8pt after and its 1.158 docDefault line. Word-probe verified three ways: stripping that `w:pPr` takes Word from 1 page to 2 (and shifts 4% of its pixels); sweeping the docDefault `w:after` 0/160/600 leaves its cell rows at 28/28/27px while non-table gaps move sharply; and the same sweep on `table_default_style` (no table-style `w:pPr`) moves its row pitch 68/100/193, so Word does charge a cell paragraph's after in general — it is simply absent here.
>
> The three line values (multiplier, points, rule) layer as a unit: a re-declared `w:line` replaces all three, so splitting them would let an Auto multiplier survive under a later `Exactly` rule. **35 scenarios** use a table style with a style-level `w:pPr` (40 declare `w:spacing`, 2 `w:ind`). Landing it alone is close to neutral (21 scenarios, −0.05 AE but −0.25 SSIM); its value is as the missing prerequisite for the docDefaults `w:line` cascade, which lands cleanly on top of it.
>
> **Precedence trap:** the lookup for "did the paragraph style declare this?" must use the EFFECTIVE style id (`styleId ?? defaultParagraphStyleId`), not the explicit `w:pStyle`. A paragraph with no `w:pStyle` still uses the document's default paragraph style, and that style's declarations outrank the table style. `business-plans/02` is the case — its `Normal` declares `w:line="336"` (1.4) while its tables use `TableGrid` declaring 240, and Word keeps 1.4 inside those tables. Reading only the explicit pStyle let the table style win and set the cell text single-spaced, costing 11px on every affected gap (+0.17 AE on that scenario alone, and regressions across five more). Guarded by `DefaultParagraphStyleDeclaration_OutranksTableStyle`.


#### Diagonal Cell Borders `DONE`

Diagonal lines drawn corner-to-corner inside a cell (top-left to bottom-right or top-right to bottom-left). Applied additively on top of the four side borders, with their own colour and width.

- **OOXML**: `w:tl2br`, `w:tr2bl` elements within `w:tcBorders`
- **Spec**: [TopLeftToBottomRightCellBorder](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.topleftatobottomrightcellborder), [TopRightToBottomLeftCellBorder](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.toprighttobottomleftcellborder)
- **Model**: `TableCellProperties.Diagonals` (a `CellDiagonals` record with `Down` and `Up` `BorderEdge`s) — kept separate from `CellBorders` so cell-level diagonals don't break the four-side cell→table cascade
- **Parse**: `DocumentParser` reads the two diagonal children inside `w:tcBorders`. The four-side `cellBorders` is only materialised when at least one of `w:top`/`w:right`/`w:bottom`/`w:left` is explicitly present, so a diagonals-only cell still inherits `w:tblBorders` for its sides.
- **Layout**: `PlacedCell.Diagonals` carries the record onto the placed cell
- **Render**: each painter's `PaintCellDiagonals` strokes a corner-to-corner line for each visible diagonal after the edges, at `BorderStroke.DiagonalThickness` — the single band floored to the 120-dpi grid, one pixel for Word's 0.5pt hairlines. Restored 2026-09-05: the diagonals were an engine-flip orphan, parsed and never carried to `PlacedCell`, so `table_diagonal_borders/01` rendered none.
- **Export**: `HtmlExporter.DiagonalGradient` — CSS has no diagonal border, so each diagonal is a corner-keyword `linear-gradient` band at the declared width and colour: the CSS spec constructs `to bottom left` so the perpendicular through the 50% stop passes exactly through the top-left and bottom-right corners (mirrored for `to bottom right`), making the coloured band the corner-to-corner line at any cell aspect ratio.
- **Test**: `TableDiagonalBordersTests` (unit + end-to-end against `Tests/Inputs/table_diagonal_borders/01`), `CellDiagonalPlacementTests`


#### Cell Spacing (Detached Borders) `DONE`

Non-zero spacing between adjacent cells, producing the "detached" border layout where each cell has its own visible outline with gaps in between, plus an outer frame around the whole table.

- **OOXML**: `w:tblCellSpacing` within `w:tblPr` (or on the table style's `w:tblPr`)
- **Spec**: [TableCellSpacing](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.tablecellspacing)
- **Model**: `TableProperties.CellSpacingPoints` (in points; non-zero switches the table to detached-border mode)
- **Parse**: `DocumentParser.ReadTableCellSpacing` reads `w:tblCellSpacing/@w:w` (twips → points), honours only `type="dxa"`. Falls back to the table style's value when the document doesn't specify its own.
- **Render**: `TableLayout.ResolveCellBorders` returns the table's outer borders on all four edges of every cell when spacing is set. The engine's detached geometry (`Fragmenter.BuildRow` + `TableLayout.CellSpacingInsets`, 2026-08-19) insets each cell's drawn box by `CellSpacingPoints` per inner edge and by DOUBLE that on the table-outer edges, widens the first/last row slots by one spacing each, and emits the table frame as a content-less synthetic `PlacedCell` at the row extent — so every drawn gap is `2 × spacing` between the facing rules plus one rule width, the law `_probe_cellspacing` measured at 2/6/12pt (frame-to-cell 11/27/52px at 150 DPI, cell-to-cell the same from two adjacent single insets). Each inset is `TableLayout.SpacingInset`: the spacing PLUS the edge's declared width, since 2026-09-05 — read as the spacing alone, `table_cell_spacing/01`'s 1pt rules faced each other across 8px against Word's 10 and its table came out 7px short of Word's 188 (four inner gaps of one width each).
- **Export**: `HtmlExporter.WriteTable` overrides the stylesheet's `border-collapse: collapse` with `border-collapse: separate; border-spacing: 2 × CellSpacingPoints` and puts the table's own borders on the `<table>` as the outer frame — the per-cell boxes already ride on the cells, so the browser renders the same detached model.
- **Test**: `TableCellSpacingTests` (unit + end-to-end against `Tests/Inputs/table_cell_spacing/01`)

> **Contributors**: ECMA-376 §17.4.43 says the value applies as additional cell margin on every side, so the visible gap between two adjacent cells is `2 × CellSpacingPoints` (one half from each cell). The corpus only uses cellSpacing inside `TableWeb*` table-style definitions; no document.xml overrides it directly. Style-level cellSpacing is captured in `TableStyleBorderInfo.CellSpacingPoints` and surfaced when the document doesn't specify its own.


#### Cell No-Wrap `DONE`

Marks a cell as not-allowed-to-wrap. In an auto-fit table it keeps a column that states no width as wide as the cell's text on one line; a cell with a `w:tcW` of its own keeps that width, as in Word (100pt holds 170pt of text in two lines, read over COM 2026-12-24).

- **OOXML**: `w:noWrap` within `w:tcPr`
- **Spec**: [NoWrap](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.nowrap)
- **Model**: `TableCellProperties.NoWrap`
- **Parse**: `DocumentParser` reads the element on `w:tcPr`, off where its `w:val` says so
- **Layout**: `TableLayout.ColumnContentWidthSteps`
- **Test**: `OnOffElementTests`, `TableColumnFitTests`


#### Hide End-of-Cell Mark `DONE`

Suppresses the end-of-cell paragraph mark for height measurement so an empty cell can collapse below one line of text. Only takes effect when the cell's only content is an empty paragraph; cells with real content ignore the flag.

- **OOXML**: `w:hideMark` within `w:tcPr`
- **Spec**: [HideMark](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.hidemark)
- **Model**: `TableCellProperties.HideMark`
- **Parse**: `DocumentParser` reads the element, off where its `w:val` says so
- **Render**: `TableHeightCalculator.MeasureCellHeight` short-circuits to padding-only when `HideMark` is set and the cell holds a single empty paragraph
- **Test**: `TableHideMarkTests`, `OnOffElementTests`

> **Contributors**: Independently of `w:hideMark`, Word collapses the unavoidable empty end-of-cell paragraph mark that directly follows a nested table to zero height. `DocumentParser` marks it (`ParagraphElement.IsCollapsedCellMark`) and all three backends skip its line.


#### Row Banding Size `DONE`

Number of rows per band when applying alternating row styles via a table style. Companion to the already-supported `w:tblStyleColBandSize`.

- **OOXML**: `w:tblStyleRowBandSize` within the table style's `w:tblPr`
- **Spec**: [TableStyleRowBandSize](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.tablestylerowbandsize)
- **Model**: `TableStyleBorderInfo.RowBandSize`
- **Parse**: `DocumentParser.ExtractTableStyleBorders` reads `w:tblStyleRowBandSize/@w:val` from the style-level `tblPr`
- **Render**: `DerivePositionalFlags` divides `(rowIndex - 1) / rowBandSize` to assign `band1Horz` / `band2Horz` conditional flags during cnfStyle resolution


#### Table Caption / Description `DONE`

Accessibility metadata describing the table for screen readers and exported alt-text. Has no visual effect, so Morph reads neither value but acknowledges them as accepted.

- **OOXML**: `w:tblCaption`, `w:tblDescription` within `w:tblPr`
- **Spec**: [TableCaption](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.tablecaption), [TableDescription](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.tabledescription)
- **Render**: no-op — both elements only matter for assistive-technology consumers


#### Floating Table Overlap `PARTIAL`

Whether two floating tables on the same page may overlap. Only meaningful for floating tables (`w:tblpPr`); inline tables ignore it.

- **OOXML**: `w:tblOverlap` within `w:tblPr` (values: `overlap` / `never`)
- **Spec**: [TableOverlap](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.tableoverlap)
- **Parse**: not read
- **Render**: what a floating table does follows from where it is placed, not from the flag. A body-level text-anchored one flows (`Fragmenter.PlaceFloatingTable`), so two never overlap — `never`'s behaviour whatever the document says. One in a cell stands at its offset and the cell's text wraps round it (`CellFloatWrap`), but a floating table is never moved for another, so two anchored alike would overlap — `overlap`'s behaviour, with `never` unhonoured. Neither corpus document that sets the flag (labels/09 and agendas-minutes/14, both `never`, one float per cell) has two floats that could meet, so it is unprobed.
- **Test**: `labels/09` (a floating table in each ticket's stub cell)

> **Contributors — a floating table stays in its cell (2026-10-21).** The parser used to lift every floating table out of the cell it was written in and append it to the END of the document, to keep it out of cell clipping and pagination. labels/09's ticket numbers are four such tables, one in each stub after the first, so all four were laid out after the last ticket, beyond the page, and tickets 2-5 rendered with blank stubs; agendas-minutes/14's only looked right because its table is the last thing in the document. They now stay in the cell and stand at their `tblpX`/`tblpY` offset from the cell's text (or the margin or page their anchors name), outside the cell's flow, which `TableHeightCalculator` already assumed.
>
> **Contributors — the cell's text wraps round it (2026-11-19).** "Outside the cell's flow" had been taken to mean the text ignored the table, so a paragraph after a text-anchored floating table was drawn over it — a nested table nearly as wide as its cell had the two paragraphs after it set across its second row. Word wraps the text round the table instead, and grows the row to hold it; `_probe_cellfloat` measured the rules, which `CellFloatWrap` records. The row height now follows the text past each floating table in document order, rather than summing the cell's contents in any order, so it agrees with where the text is placed.

---


## 5. Page Layout & Sections

Model: `PageSettings`, `SectionBreakElement` in `DocumentElements.cs`.
Parse: `DocumentParser.ParseSectionBreak()`.
Render: `PageRenderer.RenderDocument()` manages page creation, `RenderContextBase` tracks page state.


### 5.1 Page Size & Orientation


#### Standard Page Sizes `DONE`

A4 (595.28 x 841.89pt), Letter (612 x 792pt), Legal (612 x 1008pt), and custom dimensions.

- **OOXML**: `w:pgSz` — `w:w`, `w:h` (in twentieths of a point), `w:code` (printer paper code)
- **Spec**: [Page Size](http://officeopenxml.com/WPsection.php)
- **Model**: `PageSettings.WidthPoints`, `HeightPoints`
- **Paper code**: `w:code` carries the Windows `DMPAPER_*` constant naming the paper, and Word gives it priority over the `w:w`/`w:h` beside it — those are a rounded copy of a size the code names exactly. `DocumentParser.SnapToPaperCode` resolves the code against `paperSizePoints` and substitutes the exact dimensions. Only metric papers can actually move: an inch-defined size is a whole number of points and exactly representable in twips, while a millimetre-defined one never is (A4's 841.8898pt is 16838 twips at best, and Word writes 16840 in some files).
- **Test**: `page_a4/`, `page_letter/`, `page_legal/`, `nonstandard_main_part_name/` + `PaperCodePageSizeTests`

> **Contributors**: Default page size is region-based — Letter for North America (US, CA, MX, etc.), A4 elsewhere. Controlled by `DefaultPageSize` class. Can be overridden via `DefaultPageSize.UseLetterSize`.

> **Contributors**: The paper-code substitution only fires when the declared size ALREADY matches that paper to within half a point, in either orientation (Word writes `w:w`/`w:h` already swapped for landscape). A stale code is otherwise free to destroy the page — `cards/03` is a 7×5in card still carrying code 23, a 5×11.5in envelope, from whatever it was branched off. An unknown code falls through untouched, so the lookup can only refine a declared size, never invent one.

> **Contributors**: **Word prints a page one pixel of its 120-dpi grid larger each way than the paper (2026-12-17, `PageStretch`, XPS- and PDF-read).** A page P pixels across (612pt = 1020px) is drawn as P + 1, so everything on it stands (P + 1) / P times as far from the page's top-left corner as the layout puts it: on a Letter page x runs 1.000975 (1021/1020) and y 1.00075 (1321/1320), on a landscape one x 1.00076. A 72pt margin's text starts at 72.075; a page-wide table's last rule stands 0.7pt right of its place, and a Letter page's last line 0.6pt low. Read off three probes' XPS — twelve-column tables of fractional-pixel columns (`_probe_colsnap`, `_probe_colsnap2`), 25 rows exactly 601 twips high and a page with a 2in margin (`_probe_colsnap3`) — with the boundaries' fractions drifting 0.05px a 50px column, and off Word's own PDF export of the second, whose positions are the XPS's to the hundredth. Text, table rules and shading take the stretch; a picture, a shape and WordArt do not: cards/08's photos stand at their 17.85pt margin, exactly their 360pt wide, and on a Letter page (`_probe_stretch`) a floating picture at 450, 600pt, a text box's 3pt outline at 250, 650pt, a filled rectangle at 520, 730pt and an inline picture ending at the 576pt margin stand exactly where they were put, while the text box's text starts at 324.32 (324 stretched) and the space after the inline picture at 576.55. Each painter scales the page by it and draws pictures (inline and floating), shapes and WordArt under its inverse (`SkiaPainter.Unstretch`, `ImageSharpPainter.Unstretch`, which keeps the transform in force since ImageSharp's nested `Save` replaces it, `PdfPainter.Unstretch`, `SvgPainter`'s `Unstretched`). Only Word prints this way: a workbook's or a slide's page is not stretched (`DrawsAtLinearAdvances`, `UsesSlideLinePitch`; stretched, PowerPoint's slides fell 0.99 SSIM in sum and Excel's sheets were even). Corpus effect on the Word scenarios, SSIM in sum: Skia +4.71 over 564 pages (358 closer, 103 further, none worse than −0.028), ImageSharp +5.07 over 567 (383, 97), PDF +8.35 over 568 (445, 54), with the error metric down about 1.0 on each; business-plans/12 p14 +0.10, labels/15 +0.09, newsletters +0.86 across 38 pages on Skia, and p14's column rules came from up to 2px short of Word's to within a pixel either way.
>
> **And starts every line of text on a whole pixel of that grid (2026-12-24, XPS-read on `_probe_cells`, `_probe_cells3` and `_probe_cells5`, modes 12 and 15).** Indents, first lines, right indents, tab-free lines in cells and page margins were stepped a twip, a twelfth of a pixel, at a time. A line starts on the pixel nearest its exact place, and in a cell the edge its text starts from and its indent are each put on a pixel first, then added: read on 1,607 lines in the cells of 26 corpus documents, that puts 1,525 on Word's pixel where rounding their sum puts 1,492. A place exactly half way goes up from pixels 0, 2 and 3 of every five and down from 1 and 4, which held for each of 120 indents and 34 page margins: a 2cm margin is 94.5 pixels, and its text stands at 94. What is left over beside a right-aligned or centred line is its room, as a whole number of pixels, less the width it is drawn at: all of it goes before the one, and half of it, rounded down, before the other. A list's marker is placed the same way by itself. `WordPixel` is the rounding and `Fragmenter.LineStart` the lines; the line's own box, its pictures and what wraps are left at their exact places, since only the drawing is on the grid. A workbook's and a slide's text is not (`CompatibilitySettings.DrawsOnWordPixels`). Of the corpus pages this and the rules above moved, 238 came nearer to Word and 69 went further off on Skia, 246 and 60 on ImageSharp, 226 and 94 in PDF; those further off are mostly WordArt, tables sized to their text (`src/todo.md`, #43) and drawings whose glyphs are snapped to the 150-dpi pixel beside the one Word's picture has.


#### Landscape Orientation `DONE`

Page rotated to landscape (width > height).

- **OOXML**: `w:pgSz` with `w:orient="landscape"`
- **Model**: Width/Height swapped in `PageSettings`
- **Test**: `page_landscape/`


### 5.2 Margins


#### Page Margins `DONE`

Top, bottom, left, and right margins controlling the content area.

- **OOXML**: `w:pgMar` — `w:top`, `w:bottom`, `w:left`, `w:right`
- **Spec**: [Page Margins](http://officeopenxml.com/WPsectionPgMar.php)
- **Model**: `PageSettings.MarginTopPoints`, `MarginBottomPoints`, `MarginLeftPoints`, `MarginRightPoints`
- **Test**: `custom_margins/`

> **Contributors**: Content area calculated as page size minus margins. Stored in `RenderContextBase` as `ContentLeft`, `ContentTop`, `ContentBottom`, `ContentWidth`.


#### Gutter Margins `DONE`

Extra margin space on the binding edge for printed documents.

- **OOXML**: `w:pgMar` with `w:gutter`, plus `w:gutterAtTop` in document settings
- **Spec**: [Gutter](http://officeopenxml.com/WPsectionPgMar.php)
- **Model**: `PageSettings.GutterPoints`, `PageSettings.GutterAtTop`
- **Parse**: `DocumentParser.ExtractPageSettings` reads `w:pgMar/@w:gutter`. The gutter is folded into `MarginLeft` (or `MarginTop` when `w:gutterAtTop`) at parse time, so the rest of the pipeline doesn't need to know about it; the original gutter value is preserved for consumers.
- **Render**: not a separate render step — covered by the existing margin handling.
- **Test**: `gutter_margins/`, spec test `GutterMarginsTests`

> **Contributors**: Folding gutter into the effective margin is deliberate: every renderer already knows how to handle margins, so we avoid threading a "gutter offset" through `RenderContextBase`.


#### Page Vertical Alignment `DONE`

Where a section's content sits between the top and bottom margins of each page — Page Setup › Layout › Vertical alignment: top, center, justified or bottom.

- **OOXML**: `w:vAlign` in `w:sectPr` — `top`, `center`, `both`, `bottom`
- **Spec**: [VerticalTextAlignmentOnPage](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.verticaltextalignmentonpage)
- **Model**: `PageSettings.VerticalAlignment` (`PageVerticalAlignment`)
- **Parse**: `DocumentParser.ParsePageVerticalAlignment`
- **Render**: `Fragmenter.AlignPage` / `JustifyPage`, at page close — the first moment a page's slack is known. Every output format inherits it from the engine; the text exporters reflow and ignore it.
- **Test**: `page_vertical_alignment/`, `PageVerticalAlignmentTests`

> **Contributors — Word's rules (probed 2026-09-30, `_probe_valign` / `_valign2` / `_valign3`, 24pt text against a 1in top and 3in bottom margin, read off the XPS).** The extent runs from the band top to the LOWEST thing on the page: the last line plus its paragraph's space-after, and every float — behind-text ones included, so a full-page background leaves no slack; a float wholly above the text widens nothing. `center` moves the page down by half the slack and `bottom` by all of it, **page-anchored floats included**. `both` shares the slack equally between units — a paragraph's lines stay together, but each paragraph and each TABLE ROW is its own unit, so a table comes apart row by row; a page with one unit stays at the top. Every page of the section is aligned on its own, full pages and the section's or document's last page alike, and a page ended by a page break is no exception. A page with a footnote never moves (its note area reaches the margin), and a page carrying two sections — a continuous break — is top-aligned whichever of them asked. Not modelled: under `both`, Word ties an anchored float's paragraph to the paragraph the float overlaps and moves page floats with the last unit, where the engine moves a float with the unit above it; `both` in a multi-column section is unprobed and left top-aligned. The spreadsheet `printOptions/@verticalCentered` (`PageSettings.VerticallyCentered`) is a separate rule with Excel's extent — the print area's own box.


### 5.3 Columns


#### Multi-column Layout `DONE`

Document content flowing across 2+ columns per page.

- **OOXML**: `w:cols` — `w:num` (count), `w:space` (spacing between)
- **Spec**: [Columns](http://officeopenxml.com/WPsectionColMultiple.php)
- **Model**: `PageSettings.ColumnCount`, `PageSettings.ColumnSpacing`
- **Test**: `two_columns/`, `three_columns/`, `CanonicalFragmenterTests` (the balancing cases)

> **Contributors**: Column width = `(ContentWidth - spacing * (count - 1)) / count`. Content flows left-to-right across columns before moving to next page.
>
> **Only a continuous break balances.** A multi-column section is newspaper-flowed — each column filled to the bottom before the next — unless a CONTINUOUS section break ends it, when its last page's columns are balanced to equal heights (`Fragmenter.BalanceCurrentColumns`). Word-probed 2026-09-30 (`_probe_balance`, nine 36pt lines in three columns, the ending break varied): continuous balances 3/3/3, whether into one column or into three again, and on the spill page of a section that overflowed its first page; next-page, even-page and odd-page breaks leave all nine in column 1, like the document's end. After a continuous break the next section starts below the lowest column, in the first column, even at the same column count. The engine reproduces all 117 probe lines' pages and positions.


#### Column Breaks `DONE`

Force content to the next column (or next page if in last column). A paragraph that ENDS at a
column break still has its mark, and Word places it at the top of the NEXT column as a line of
its own — the following paragraph starts one line (plus the break paragraph's after-spacing)
further down. The parser emits an empty mark paragraph after the `ColumnBreakElement` for that
case; measured against Word's references it took `column_breaks`' second column from one line
high to within 1px, and `mixed_breaks`' post-break content from ~1.5 line heights high to within
1px. Deliberately not done for page breaks — page counts are Word-exact and the page-break mark
interacts with `FinishPage`'s blank-page rules, so that flip needs its own adjudication.

- **OOXML**: `w:br` with `w:type="column"`
- **Model**: `ColumnBreakElement`
- **Test**: `column_breaks/`, `mixed_breaks/`, `ColumnBreakTests`

> **A column break in one column is a page break, a page of its own even at a page's top, and no break at all in a table cell (2026-11-25, `ColumnBreakTests`).** XPS-read on `_probe_colbreak` (nine next-page sections, compatibility modes 12 and 15 with identical results), LibreOffice's `TREAT_SINGLE_COLUMN_BREAK_AS_PAGE_BREAK`: in a single-column section, or from a section's last column, a column break starts a new page, and two in a row leave a blank page between, which Morph already did. Two rules it did not: a section that OPENS with a column break leaves its first page blank and sets its text on the next — as a page break's page is kept (`Fragmenter`'s `ColumnBreakElement` case marks the page explicit, so `FinishPage` keeps it empty) — where Morph had dropped the empty page and put every later page one early; and a column break in a table cell is ignored, "before " + break + "after" drawing as the one line "before after" with the paragraph after the table under it (`DocumentParser.IgnoresBreak`, which every paragraph-splitting site consults; `ParseRun` already took no column break for a line break, so the run's text survives). The paragraph after a column break keeps its space before (48pt put its baseline 61.8pt under the break's mark line), where after a page break it is dropped at the page's top.


### 5.4 Breaks


#### Page Breaks `DONE`

Explicit break forcing content to the next page.

- **OOXML**: `w:br` with `w:type="page"`
- **Model**: `PageBreakElement`
- **Test**: `page_breaks/`, `explicit_break_blank_page/`, `mixed_breaks/`, spec tests `BreakInRunTests`

> **Contributors**: Blank trailing pages (created by trailing breaks with no significant content) are automatically removed via `RemoveBlankTrailingPage()`.
>
> A page or column break that shares a run with text closes the paragraph on the text ahead of it, and the text after it opens the next (python-docx writes `<w:t>End.</w:t><w:br w:type="page"/>` as one run): `ParseRun` records where each such break falls among the runs it makes (`placesAt`), and the paragraph splits them there. The runs of a tracked change and of an inline content control are read the same way, so a break never takes its run's text with it.


#### Line Breaks `DONE`

Soft return within a paragraph (shift+enter).

- **OOXML**: `w:br` (no type or `w:type="textWrapping"`)
- **Model**: a run carrying `Text = "\n"` at the break's document position, so text on either side of it survives in order
- **Test**: `line_breaks/`, `text_wrapping_break/`, `nonstandard_main_part_name/`

> **Contributors — exporters**: `HtmlExporter` turns each newline run into a `<br />`. The catch is `DocumentExportHelpers.IsBlank`, which drops whitespace-only paragraphs: a `w:br` arrives as a `"\n"` run, so a break-only paragraph is all whitespace and was dropped whole before reaching the break code — `nonstandard_main_part_name`'s Notes cell exported as an empty `<td>`. `IsBlank` takes a `lineBreaksRender` flag (alongside `vectorShapesRender`) that HTML passes and Markdown does not, since a lone newline there is a soft break that renders as a space.

> **Contributors — U+2028/U+2029 are NOT line breaks**: despite the names LINE SEPARATOR and PARAGRAPH SEPARATOR, and despite UAX #14 classing both as mandatory breaks, Word does not break on either. A probe rendering `LINESEPAAA` U+2028 `LINESEPBBB` keeps both words on one line with a blank gap, while a `w:br` control in the same document splits; a trailing separator adds no empty line; U+2029 behaves identically. Word's line break is `w:br`, so a literal separator in `w:t` is stray content from a converter or a paste. `StringExtensions.ReplaceSeparatorsWithSpace` substitutes a space at the `w:t` ingestion points in `DocumentParser` (run text, WordArt text, both field-result paths — field *instruction* text is left alone, never being drawn); without it the characters reach a backend and paint a missing-glyph box, as `business-plans/01` did twice. Known residual: Word advances ~2.4 space widths (18px against 8px for one space, Calibri 16pt at 150dpi) where this gives exactly one — the corpus only ever carries the character at paragraph end, where the advance is invisible. Note that C# counts both as source line terminators, so they must be written `\u2028`/`\u2029` in code; a literal one breaks the lexer, and in a string literal it silently normalises to a plain space and makes a test vacuous.

> **Contributors — a DASH is a break opportunity (2026-09-04)**: the wrap broke only at U+0020 and `\n`, so any hyphenated token was unbreakable. Word breaks after a dash, and the break falls AFTER it — the dash stays on the upper line. Probed by squeezing a token in an autofit table's first column against a second column long enough to take every spare point, then comparing against the same token's natural single-line width (`_probe_hyphen`, natural → squeezed in points): `well-known-example-string` 128.05 → 78.95, `2024-2025-2026-2027` 104.55 → 61.45, en dash U+2013 119.45 → 83.30, em dash U+2014 132.95 → 88.00, against a solid 29-character word (128.10, unmoved), a slash-separated one (143.35, unmoved) and — the control that proves the effect is the character rather than the length — the NON-BREAKING hyphen U+2011 (116.85, unmoved). A LEADING dash breaks: `-Supercalifragilisticexpial` went 118.10 → 115.70, and that 2.40pt is exactly the hyphen's own advance, so Word put the lone dash on the upper line. A trailing dash needs no exemption, measuring as unbreakable on its own. `CanonicalTextMeasurer.SplitAfterDashes` implements it for both wrap paths (`TokenizeText` marks the pieces `BreaksBefore` so the word-gathering loop stops there; `WrapLines` mirrors it, which `CanonicalWrapAgreementTests` holds to). This is distinct from AUTOMATIC hyphenation, which inserts dashes at syllable points and is still unimplemented. The autofit minimum is what makes it load-bearing: a column's minimum is its longest unbreakable token, so seeded identifiers like `E2E-FinalisedActions-44b577b2` inflated one 700pt-wide table's Name column from a 81.0pt minimum to 132.0pt, which raised the min/preferred interpolation ratio and handed that column ~12pt taken from the other seven — re-wrapping 1,267 rows and losing 2 pages against Word across a 137-page document. Corpus effect: 17 scenarios moved, 46 page/backend pairs better against Word's references and 10 worse (worst +0.00026, noise), mean AE 0.04602 → 0.04507, with the wins concentrated in `table_autofit_no_widths` (−0.0147 on all three backends) and `table_grid_styling_padding` (−0.004).

> **Contributors — leading spaces stay where nothing was wrapped (Word-probed 2026-11-28, `_probe_lead`).** Spaces before a line's first word stay on the line and push the word along at a paragraph's start and after a `w:br`; only at a wrap are they left behind, hanging at the end of the line above. At 24pt Aptos (150 DPI) four leading spaces stood the text 40px in at a paragraph's start and after a break alike, eight moved a centred line 40px (half their width, so they are part of the line that centres), and four spaces at a soft wrap left the next line at the margin. The measurer used to drop the spaces ahead of every line's first word but for a bordered run's own (`CanonicalParagraphMeasurer`, `OpenLine`), which set every such line at the margin; Excel prints a cell's leading spaces the same way, so `modern-basic-purple-timesheet-invoice`'s `" INVOICE"` now stands a space in from its cell's edge (`LeadingSpaceTests`). The spaces set no line height, as spaces anywhere else do not (`SetsNoHeight`).

> **Contributors — `xml:space` edge trimming (2026-08-20)**: a `w:t` (or `w:delText`) without `xml:space="preserve"` sheds its XML edge whitespace — space, tab, CR, LF, but not the no-break space, which is content (`DocumentParser.EffectiveText`). document_capture/01 authors `<w:t>Footnote ref </w:t>` unpreserved and Word sets the reference mark flush after "ref". Word's own writer stamps `preserve` wherever an edge space is real, so Word-authored packages are unaffected; only hand-authored XML hits it.

> **Contributors**: A paragraph that ENDS on a break still gets the line box that follows it — N trailing breaks lay out as N+1 lines. Every layout engine flushed its final line only when fragments were pending, so that last box was dropped and a break-only cell came out one line short. Each now keeps the last break's font metrics and emits the empty line when the paragraph runs out with nothing on the current line, which is exactly the case where the break was its last content (anything after a break lands in the fragment list, and a wrap can only fire while that list is non-empty). Measured against Word by rendering probe copies of `nonstandard_main_part_name` with 1/3/7 breaks: Word's box grows 26.17px per break at 150 DPI and its intercept only fits the N+1 model.


#### Section Break: Next Page `DONE`

Starts a new section on the next page with new page settings.

- **OOXML**: `w:sectPr` with `w:type="nextPage"`
- **Model**: `SectionBreakElement` with `SectionBreakType.NextPage`
- **Test**: `section_break_next_page/`


#### Section Break: Continuous `DONE`

Starts a new section on the same page. Resets column layout.

- **OOXML**: `w:sectPr` with `w:type="continuous"`
- **Model**: `SectionBreakElement` with `SectionBreakType.Continuous`
- **Test**: `section_break_continuous/`, `image_wrap_square/`, `CanonicalFragmenterTests.A_continuous_break_keeps_the_pages_margins_until_the_next_page`, `ContinuousSectionTests`

> **A page of another size starts a page.** A continuous section whose `w:pgSz` differs from that of the section before it opens on a page of its own (`DocumentParser.ParseSectionBreak`). Word-probed 2026-12-24 with the next section 1, 10, 20 and 100 twips wider, 10 and 100 taller, on A4 after Letter, on its side, and with `w:orient` alone changed: each started a page, and only the same size went on down the one before.

> **Margins wait for the next page.** The page a continuous break lands on keeps the top and bottom margins it opened with; the new section's page setup governs from the following page. Word-probed 2026-09-30 (`_probe_contmargin`: a 1in-bottom section continued by a 4in-bottom one and the reverse, with and without a change to two columns): the first page fills to the FIRST section's bottom, and the next opens at the second section's top and stops at its bottom. A new column count applies at once, from the break point (`Fragmenter.ApplySectionBreak`, `pendingSettings`). A continuous break is also the only one that balances the columns of the section it ends (Multi-column Layout).

> **The page stays the earlier section's.** Everything else about the page a continuous break lands on is the section it started in, whatever the columns do: its header and footer, title page, page border and page number (`_probe_contband`, `_probe_contcols`, `_probe_contrestart`; see Headers & Footers and Page Number Format / Start). So `LaidOutPage.Settings` is the section the page starts in, and the columns a break switched it to are `LaidOutPage.ColumnRegions`, each from the y its columns begin at — which is what `EditMap` boxes a paragraph by (`LaidOutPage.ColumnsAt`), so a heading above the break and the columns below it each open at their own width. Test: `SectionBandTests.A_continuous_section_restart_numbers_the_page_after_the_one_it_begins_on`, `EditMapTests.OnAPageAContinuousBreakGivesNewColumns_EachParagraphIsBoxedInItsOwnColumns`.


#### Section Break: Even / Odd Page `DONE`

Starts a new section on the next even or odd page, inserting a blank page if needed.

- **OOXML**: `w:sectPr` with `w:type="evenPage"` or `w:type="oddPage"`
- **Model**: `SectionBreakElement` with `SectionBreakType.EvenPage` / `OddPage`
- **Test**: `section_break_even_page/`, `section_break_odd_page/`


### 5.5 Headers & Footers


#### Default Headers / Footers `DONE`

Content repeated at the top/bottom of every page.

- **OOXML**: `w:headerReference` / `w:footerReference` with `w:type="default"`, one set per `w:sectPr`
- **Spec**: [Headers & Footers](http://officeopenxml.com/WPheaders.php)
- **Model**: `PageSettings.Bands` → `SectionBands` (the six variants of one section, inheritance applied); `ParsedDocument.Header` / `Footer` hold section 1's for the text exporters
- **Parse**: `DocumentParser.ExtractSectionBands` walks the `w:sectPr` list in order, each section taking the previous section's part of any type it declares no reference for (a reference to an empty part is an explicit "nothing" that later sections inherit); the sets ride on the section settings the section breaks carry
- **Render**: `Fragmenter.SelectVariant` picks a page's band from the set of the section the page STARTS in (on a page a continuous break falls on, the earlier section, whatever the columns) — the first-page variant on a section's first page under `w:titlePg`, the even variant on an even page under `w:evenAndOddHeaders`, else the default
- **Test**: `header/`, `footer/`, `header_footer/`, `header_banner_table/` (a shaded banner table at text width), `header_full_bleed_banner/` (the same shape bleeding off both edges, and tall enough that the body has to clear it), `header_float_image/` (front- and behind-text anchored pictures in the header and the footer), `section_header_inheritance/` (three sections, XPS-read 2026-09-06), `SectionBandTests`, `BandMarginStripTests`, `FooterReserveTests`

> **Contributors — the body stops at the top of a tall footer (2026-11-25, `Fragmenter.FooterReservedBottom`, `FooterReserveTests`).** A positive `w:pgMar/@bottom` is a minimum as the top one is: a footer laid up from the footer distance that reaches above the margin lifts the body's foot to the footer's top, nothing between them. XPS-read on `_probe_hdrspace` (a section a page, each with its own header and footer, 60 numbered 12pt Times New Roman lines on a Letter page with 1in margins and 0.5in band distances, where the margin alone takes lines 1 to 46): an eight-line footer stopped the body at line 41; one footer line with 60pt after, or 60pt before, at 44; two footer lines 60pt apart at 43. `_probe_ftrstep` stepped one footer line's space after a point at a time from 58 to 72pt and the last body line went from 44 to 43 between 63 and 64pt, exactly where the footer's top (756 − 13.8 − after) crosses line 44's foot at 678.98pt. Under a NEGATIVE `w:bottom` (`PageSettings.BottomMarginIsAbsolute`, ECMA-376 §17.6.11) Word ran the body to line 46 over the eight-line footer. The footer's height is the header's sum (`Fragmenter.BandHeight`): every paragraph's lines and every table, with the space kept between them. Morph had always run the body to the bottom margin. The same probe's six header cases — a last paragraph's space after, an empty last paragraph's, a first paragraph's space before, a header table — all matched Word already, which settles LibreOffice's `HEADER_SPACING_BELOW_LAST_PARA`.

> **Contributors — a band's paragraphs share their spacing (2026-12-24, `SpaceAbove`, `BandAndNoteSpacingTests`).** Two neighbouring paragraphs of a header or footer stand the larger of the first's space after and the second's space before apart, `w:contextualSpacing` included, exactly as in the body (`ParagraphGap`); a table shares neither side. Word-probed in headers and footers alike: paragraphs spaced 0/10, 30/20 and 5/0pt keep 30 and 20 between them, three at 25/25 keep 25, two contextual ones of a style nothing, and 30 after with 25 before either side of a table keep both. `LayoutBand`, `BandHeight` and `FooterBand` had added the two, 22pt too many over a header of five paragraphs. A footer's height now counts an empty last paragraph's space after too: 24 and 60pt after one lifted the footer's first line from 798.6 to 774.5 and 738.5pt in Word, where Morph left it.

> **Contributors — where a band's floats stand (2026-11-19).** `Fragmenter.ResolveBandImages` places a header or footer float from what the page's bands laid out, as Word does (`_probe_bandmargin`, Word-probed: Letter, 72pt margins, bands 36pt from the edge on exact 20pt lines, 40pt rectangles). Anchored to a band paragraph, it stands from that paragraph's pre-spacing top (`LayoutBand` records each), and a footer's paragraphs start where Word lays the footer out upwards from the footer distance: the third of six footer lines put a rectangle at 676pt. The footer's floats had stood at the footer's foot. Anchored to the `topMargin` or `bottomMargin` strip (`MarginStrip`), it stands in the strip the bands leave — from the page top to the body's top (`HeaderReservedTop`), or from the footer's top (or the margin, when higher) to the page foot — at its offset from the strip's top or aligned in it: centred, a one-line header's rectangle stood at 16pt and a six-line one's at 58pt, a six-line footer's at 694pt; an offset of 10pt in that footer's strip, at 646pt. Both strips had been read as the general margin box, so a footer's label centred in the bottom margin was drawn at the top of the page. A text box that resizes to its text (`FloatingTextBoxElement.FitsText`) is aligned by the height its text gives it, though it is still drawn at the extent it declares. A body float anchored to a strip keeps the general margin anchor — the probe measured only the bands.

> **Contributors — per-section sets and inheritance (2026-09-06).** Before this the parser took the FIRST matching reference across every section and applied it document-wide, so business-plans/12's fourteen body sections rendered the cover's footer (no page numbers) and business-plans/13's section footers never changed. Word's rule, read off `section_header_inheritance` — section 1 declares all six parts and `w:titlePg`, section 2 declares only a default header, section 3 declares nothing but `w:titlePg`: section 2's pages show its own default header over section 1's default footer, its even page section 1's even header and footer; section 3's first page shows section 1's FIRST header and footer (through section 2, which never declared them) and its second page section 1's even pair. So inheritance is per TYPE and unconditional on `w:titlePg` — the first-page parts pass down through a section that does not use them. The engine's `HeaderReservedTop` reserves each section's own default header, and a section's first page is the page a non-continuous break opens (or page 1); a page a continuous break falls on takes the header and footer of the section in force at its START. Word-probed 2026-10-30 (`_probe_contband`: section 1 headed HDR-ONE runs to the middle of page 3, a continuous section 2 headed HDR-TWO takes over there): page 3 shows HDR-ONE and FTR-ONE, and section 2's pair starts on page 4. The engine draws the same.
>
> **Contributors — and when the continuous break changes the column count (2026-12-09, `_probe_contcols`).** The engine drew the next section's bands there, because such a break adopts its columns at once (`Fragmenter.ApplySectionBreak`) and the page was recorded with that section's settings — its header and footer, its `w:titlePg` and its page-number restart, or lack of one. A patents journal converted from PDF lost its `w:start="5274"` that way, its pages numbered physically. Word-probed, read off the XPS, four sections each with a header and a footer naming it: section 1 sets `w:titlePg` and breaks continuously into three columns on page 1; section 2 spills onto page 2; section 3 starts page 3 at `w:start="7"` and breaks at once into three columns; section 4 runs onto page 4. Word shows S1-FIRST-HDR and "S1-FIRST-FTR - 1 -" on page 1, S2's pair at 2 on page 2, S3-HDR and "S3-FTR - 7 -" on page 3, and S4's pair at 8 on page 4 — the section the page starts in, columns or not. A page now records that section (`Fragmenter.pageStarted`, set as each page opens) beside the settings it was laid out at: its bands, their page fields and its restart read the first (`AssemblePages`, `PageNumbers`), while `LaidOutPage.Settings` keeps the second, the new columns, for the painters and for `EditMap`, which sizes a paragraph's edit box from the page's columns. A page field in the body still reads the section it was laid out in. `SectionBandTests.A_page_a_continuous_break_gives_new_columns_shows_the_bands_of_the_section_it_starts_in` mirrors the probe.

> **Contributors — the body clears the header its own page shows (2026-10-11).** A header that reaches past the top margin pushes the body down (`Fragmenter.HeaderReservedTop`), and the header in question is the one `SelectVariant` picks for that page: the first-page variant on a title page, the even variant on an even page, the default otherwise (`Fragmenter.ReserveHeader`, `SectionBandTests.Each_page_reserves_room_for_the_header_it_shows`). Until then a page kept whatever the page before it had reserved, so a tall first-page header held every later page's body down under a header that was no longer there, and a tall default header under a short first one was not cleared at all. menus/01's third page is the corpus case, and is band-for-band Word's since.
>
> **Contributors**: Header/footer content supports paragraphs, tables, inline images, and anchored (floating) images — including full-page `behindDoc` background images used by many Word templates. Rendered at fixed positions based on `HeaderDistance`/`FooterDistance` from page edge. Image relationships (`r:embed`) inside header/footer parts are resolved against the host part, not the main document part.

> **Contributors — a band float is admitted whatever its `behindDoc`.** `Fragmenter.ResolveBandImages` used to match `FloatingImageElement {BehindText: true}`, which silently dropped every front-of-text picture anchored in a header or footer — including the commonest case there is, a right-aligned logo with `wrapNone`, for which `behindDoc="0"` is what Word writes. The band SHAPE branch beside it had already been widened for the same reason (cards/05's fold-guide rules); the image branch had not, and no corpus scenario carried a front-of-text band PICTURE, so nothing caught it. The gate was never a Word rule to begin with: `behindDoc` orders a float against the body TEXT and says nothing about the bands, which sit under the body either way — Word-probed in `docs/floating-art-pipeline.md` (`_probe_footerz`). Covered by `header_float_image/`, which pairs a `behindDoc="0"` and a `behindDoc="1"` picture in one header so the behind-only model cannot pass it.

> **Contributors — HTML export stylesheet**: the boilerplate stylesheet must carry only what the exporter cannot express per element, and must not assert Word's BUILT-IN look over the document's own. Cells are `box-sizing: border-box` (2026-10-12) because `w:tcW` is the whole cell, its side margins included: read as the content box, every column with a declared width came out wider than Word's by its padding (html_table_styled's 75pt column measured 91pt against Word's 74). It sizes `h1`-`h6` and makes them bold — bold is safe to assert because the run writer pairs it, suppressing `<strong>` inside a heading and emitting `font-weight: normal` for an explicitly non-bold run. Italic is NOT asserted, though Word's built-in Heading 4/6 are italic: there is no matching suppression, so `h4 { font-style: italic }` simply forced italic onto every h4 whose style is upright, and of the 12 corpus scenarios using Heading 4 not one declares italic. A heading whose style really is italic arrives as italic runs and emits `<em>` regardless (`HtmlExporterTests.Heading4NotForcedItalic`).

> **Contributors — HTML export**: HTML has no pagination, so `HtmlExporter` emits the header once before the body and the footer once after, wrapped in `<header class="doc-header">` / `<footer class="doc-footer">` (the stylesheet gives each a separating rule and leaves the authored formatting alone). It prefers the DEFAULT variant — what most of the document carries — and falls back to the first-page one, testing for CONTENT rather than null, because a blank first-page header is Word's way of suppressing the header on page 1 and must not mask a real default. Header/footer floating shapes also count toward the body's `position: relative`, or a template whose only floating art is a header banner would resolve it against the viewport. Known gap: a page-number field keeps its cached value, so an export can read "Page 2 of 2" with no pages to speak of. `MarkdownExporter` still drops both — Markdown has no equivalent structure.

> **HTML export — each section's header and footer (2026-12-14).** With `HtmlExportOptions.SectionHeadersAndFooters` each section shows the header and footer its first page would (`HtmlExporter.SectionBand`, off `PageSettings.Bands`, so inheritance and `w:titlePg` hold): the first section's header opens the export, a section whose header differs from the one before has it written where it starts, one whose footer differs from the one after has it written before its break, and the last section's footer closes the export. Two sections that share a part share its parsed instance, which is what "differs" compares (`SectionHeaderFooterExportTests`).

> **HTML export — no header or footer (2026-12-15).** With `HtmlExportOptions.WriteHeadersAndFooters` off, the export is the body alone: neither the document's pair nor, under `SectionHeadersAndFooters`, any section's is written, so neither is the floating art anchored in them, and no header or footer variant is reported as lost (`HtmlHeaderFooterExportTests`, `SectionHeaderFooterExportTests`).

> **Contributors — footer anchoring**: `w:pgMar/@footer` is the distance from the bottom of the PAGE to the bottom of the FOOTER, so a footer grows UPWARD — adding paragraphs leaves its last line where it was. `PageRendererBase.RenderFooter` therefore starts the block at `pageHeight − footer − MeasureHeaderFooterHeight(activeFooter)`, measuring the ACTIVE footer since first/even/default differ in height. Verified against Word with probe copies of `nonstandard_main_part_name` carrying 1 and 3 footer paragraphs: the final line held at y=1684..1705 in both while the block extended up. `MeasureHeaderFooterHeight` sums the flow elements (paragraphs and tables); floating shapes and images position independently and contribute nothing, matching Word, whose header/footer extent is its text flow.

> **Contributors — header space reservation**: A positive `w:pgMar/@top` is a MINIMUM, not a fixed offset. Word starts the body at `max(top, header + headerContentHeight)`, so a header taller than the top margin pushes the body down instead of being drawn through by it — and it shortens the page's content area, which moves where pagination breaks (`header_footer`'s page 1 holds 24 paragraphs like Word's, not 25). `PageRendererBase.RenderHeader` reserves the space via `RenderContextBase.SetPageHeaderBottom` from the header it just painted, PER PAGE: the active header varies (first/even/default) and those differ in height, so a `titlePg` banner in the first-page header reserves nothing if only the default header is measured. Reserving from the rendered header also removes any chance of a separate measurement pass drifting out of step with what is drawn. A page with no header releases the previous page's reservation. A NEGATIVE `w:top` is exempt (ECMA-376 §17.6.11 makes it the absolute body offset and Word lets the header overlap) — spec-driven, but note no corpus scenario exercises that render path: `agendas-minutes/11` is the only document with a negative `w:top` and it has no header at all.

> **Contributors — the engine reserves from a MEASUREMENT, and must measure band tables.** `Fragmenter.HeaderReservedTop` is the live implementation of the rule above (the `PageRendererBase` account beside it is history). Unlike the deleted renderer it cannot reserve from what it just painted — the body flows before the bands assemble — so it re-measures the header, and it has to stack it the same way `LayoutBand` will: paragraphs AND tables. Counting only the paragraphs reserved a banner header's two lines of marking text and none of the bar below them, dropping the body ~40pt and landing the first heading inside the bar (`header_full_bleed_banner` and `nonstandard_main_part_name`, page 1 of each). `FooterBand` had always summed both; the two now agree.

> **Contributors — an empty header paragraph's space after counts (2026-10-21).** In the body an empty paragraph's after-spacing is dropped (`CanonicalParagraphMeasurer.MeasureParagraphHeightWithWidth`), but the header's reservation keeps it: `HeaderReservedTop` sums every paragraph's before, lines and after. Word-probed by cloning wedding/01 and varying only its header's lone empty paragraph (`_probe_hdrafter_*`, read from the XPS): 24pt after put the body's first baseline at 54.12pt and 48pt at 78.14pt, 24pt apart, and a paragraph holding "X" at 48pt put it at 78.14pt too. Morph lands 54.05 / 78.05 / 78.05. wedding/01's own 6pt held its whole page that much high (SSIM 0.555 → 0.835).


#### First-Page Different Headers / Footers `DONE`

Different header/footer content for the first page of a section.

- **OOXML**: `w:titlePg` flag (`w:val="0"` is off, as in every on/off element), `w:headerReference` with `w:type="first"`
- **Model**: `SectionBands.FirstPageHeader` / `FirstPageFooter` (inherited like every other part), `PageSettings.DifferentFirstPage` per section
- **Render**: the first page of each section whose settings set `w:titlePg` takes the first-page variant — null when no section up the chain declares one, and Word shows nothing there rather than the default (`section_header_inheritance` page 5 shows section 1's first-page pair three sections on)


#### Even / Odd Page Headers `DONE`

Different header/footer content for even vs. odd pages.

- **OOXML**: `w:evenAndOddHeaders` in document settings, `w:type="even"` references
- **Model**: `SectionBands.EvenPageHeader` / `EvenPageFooter`, `SectionBands.EvenAndOddHeaders`
- **Parse**: `DocumentParser.ExtractSectionBands` reads `w:settings/w:evenAndOddHeaders` and keeps the `HeaderFooterValues.Even` parts only when it is set — Word ignores them otherwise (`section_numbering`: every page shows the odd header)
- **Render**: `Fragmenter.SelectVariant` picks first-page → even-page → default in that order by the physical page number
- **Test**: `even_odd_headers/01`, `even_odd_headers/02`, `section_numbering_even_odd/`, `section_numbering/`, `SectionBandTests`

> **Contributors**: When `w:evenAndOddHeaders` isn't set, even pages take the default header/footer. When it IS set, an even page takes its section's even part or NOTHING — Word does not fall back to the default: `section_numbering_even_odd` declares only a default footer and its even pages carry no footer at all (XPS-read 2026-09-06). The first-page selector still wins on a section's first page.

> **Contributors — the parity filler page.** Under `w:evenAndOddHeaders`, a section whose `w:pgNumType/@w:start` has the opposite parity to the physical page it would open on gets a bare filler page first — no header, no footer, uncounted in `SECTIONPAGES`, counted in `NUMPAGES` — so the odd/even bands keep agreeing with the printed numbers: `section_numbering_even_odd`'s start=1 section reached on page 4 opens on page 5 behind a blank page 4 (nine pages), while the same document without the setting (`section_numbering`) opens it on page 4 with no filler (eight pages). `Fragmenter.ApplySectionBreak` emits the filler beside the even/odd-break fillers; `AssemblePages` gives it no band.


#### Page Numbers in Headers `DONE`

Page number field rendering within headers/footers.

- **OOXML**: `w:fldSimple` with `PAGE` instruction
- **Model**: Page number substituted during header/footer rendering
- **Layout**: `Fragmenter.SubstitutePageFields`, per page, for paragraphs and for the cells of band tables
- **Test**: `page_numbers/`, `A_page_field_in_a_footer_table_cell_resolves_per_page`

> **A field inside a band table is substituted too (2026-10-01).** business-plans/10's footer sets its `PAGE` field in the right-hand cell of a three-cell table. The substitution walked only the band's top-level paragraphs, so the cell kept the field's cached "1" on every page where Word counts 2-5. Only a table holding a field is rebuilt per page; the others keep their identity and their cached geometry.


### 5.6 Line Numbering


#### Line Numbering `DONE`

Sequential line numbers displayed in the left margin. Configurable start value, count-by interval, distance, and restart rules.

- **OOXML**: `w:lnNumType` — `w:start`, `w:countBy`, `w:distance`, `w:restart`
- **Spec**: [Line Numbering](http://officeopenxml.com/WPsectionLineNum.php)
- **Model**: `PageSettings.LineNumbers` → `LineNumberSettings`
- **Render**: the Fragmenter emits each counted body line's ordinal as an extra `PlacedRun` on the line itself, right-aligned `DistancePoints` left of the text column at the line's own font — restored 2026-08-19 (the deleted production `RenderLineNumber` paths drew these and the engine did not, so the gutters vanished in the flip). Every fixture now matches Word's reference band-for-band.
- **Test**: `line_numbers_continuous/`, `line_numbers_count_by_5/`, `line_numbers_custom_distance/`, `line_numbers_restart_page/`, `line_numbers_restart_section/`, `line_numbers_suppressed/`

> **Contributors**: Three restart modes: Continuous (never reset), NewPage (reset in `FinishPage` — the OOXML default), NewSection (reset in `ApplySectionBreak`). **`w:start` holds the value BEFORE the first counted line** — Word's UI "start at 1" writes `w:start="0"`, and the references for the fixtures' `start="1"` number their first line 2 (`count_by_5` marks lines 4/9/14/19, whose VALUES are 5/10/15/20); the parser default is therefore 0, and numbers display at value % `countBy` == 0. Suppressed per-paragraph via `SuppressLineNumbers` (a suppressed paragraph is skipped and does not advance the counter). The HTML export deliberately carries no gutter — a per-layout-line feature has no place in reflow.


### 5.7 Page Decoration


#### Page Background Color `DONE`

Solid background color for the entire page.

- **OOXML**: `w:background` with `w:color`
- **Model**: `PageSettings.BackgroundColorHex`

> **AI**: The HTML export paints all three backings — a `w:background` page colour becomes the body's `background-color`, and floating shapes and wrap-NONE floating images are placed absolutely behind the text at `z-index: -1`. A long-standing note here claimed the opposite and blamed white-on-white text on a missing background; that was wrong. The panels were painted, and the text was landing OFF them because wrap-none floating images were emitted in flow and displaced it (see the wrap-NONE placement rule under Text Wrapping). When white text still reads white-on-white, check where the text landed before suspecting the paint.
>
> A template without `w:background` often paints its page colour as a solid, unrotated rectangle behind the text that covers the whole page. The HTML export takes that colour for the body too and leaves the rectangle out (`HtmlWriter.IsPageBackdrop`, when every such rectangle in the body shares one colour): as a shape it covered one page's height of a flow that runs longer, and labels/15's cream stopped two-thirds down the export.


#### Page Borders `DONE`

Decorative borders around the page edges.

- **OOXML**: `w:pgBorders` — `w:top`, `w:bottom`, `w:left`, `w:right` with style, color, size
- **Spec**: [Page Borders](http://officeopenxml.com/WPsectionPgBorders.php)
- **Model**: `PageBorders` record (`Morph/Parsing/PageBorders.cs`); `PageSettings.PageBorders`
- **Parse**: `DocumentParser.ParsePageBorders()` (DOCX-only — HTML has no per-page concept), including `w:offsetFrom` (`PageBorders.MeasureFromText`; "text" is the OOXML default)
- **Render**: every painter frames the page after its items via the shared `PageBorders.EdgeRect` geometry (`SkiaPainter.Paint` / `ImageSharpPainter.Paint` / `PdfPainter.Paint`); the HTML export carries the frame as body borders (`HtmlExporter.AddBodyBorder`). Restored 2026-08-19 — the engine flip deleted the production `DrawPageBorders` and nothing consumed the model until then. A page carrying two sections takes the border of the section it STARTS in, even where a continuous break on it changes the column count (`_probe_contrestart`, 2026-12-09: 6pt borders in a colour per section, read off the PNGs — section 1's red and section 3's green on the pages sections 2 and 4 began on); the painters read `LaidOutPage.Settings`, which is that section.
- **Test**: `page_borders/`, spec test `PageBordersTests`, `BorderStrokeTests.Page_edges_are_paragraph_edges_on_the_grid_from_their_inner_face`, `SectionBandTests.A_continuous_section_restart_numbers_the_page_after_the_one_it_begins_on`

> **On the grid (2026-09-05, XPS-read on `_probe_pgbdr`: `single` at 0.75/3/6pt, `double` 1.5pt, `thinThickSmallGap` 3pt and `threeDEmboss` 3pt, at text and page offsets).** A page frame is the paragraph stack: the declared width floored to the 120-dpi grid (0.75pt draws 0.6, a 1.5pt `double` 1.2/1.2/1.2), the asymmetric families in page order on every edge (the thick line outermost on the top and left, innermost on the bottom and right), stacked outward from the inner face. In text mode that face sits exactly the declared space outside the text boundary (48.0 for space 24 on a 72pt margin, whatever the width); in page mode the OUTER face sits the space from the page edge (24.0), so `PageBorders.EdgeRect` returns the inner face one drawn stack in. The PNG-probed page model it replaces drew the declared width unfloored and the thin/thick family the other way round; the corpus carries only single page frames, so no baseline moved. The emboss shades Word draws for a black declaration (C0C0C0 / 606060 / 000000) are not the multiplicative 0.33 / 0.41 of the 808080 paragraph probe and stay unmodelled.

> **Contributors**: Line styles flow through the shared `BorderStroke`, so double/dashed/etc. render as they do on cells; the ~160 art borders are not modelled. Per-edge `space` defines the inset in points (Word default 24pt). Word-measured on `page_borders/01` (offsetFrom="page", space=24pt, sz=3pt): the border's OUTER edge sits exactly the space from the page edge — rows 50–55 at 150 DPI — which is what `EdgeRect` reproduces; in "text" mode the space grows outward from the text boundary.


#### Watermarks `DONE`

Text or image watermarks displayed behind page content.

- **OOXML**: Implemented as a header shape (VML `v:shape` carrying a `PowerPlusWaterMarkObject`, `WordPictureWatermark` or `WordTextWatermark` id/class). Design › Watermark writes a text watermark as a `_x0000_t136` WordArt shape: `v:textpath` on with `fitshape`, `rotation:315`, `fillcolor="silver"`, `v:fill opacity=".5"`, centred on the margin box.
- **Model**: `Watermark` record (image bytes + gain/blacklevel, or text + font/colour/rotation); `ParsedDocument.Watermarks`. The legacy `Features.HasWatermarks` flag is retained, derived from `Watermarks.Count`. A text watermark is also its header's `FloatingWordArtElement` with `IsWatermark` set (see Legacy VML WordArt below), which is what is drawn.
- **Parse**: `DocumentParser.ExtractWatermarks` walks every header part for `v:shape` elements whose attributes contain the watermark marker (`IsWatermarkShape`), then extracts either the embedded `v:imagedata` (with `gain`/`blacklevel` decoded from fixed-point /65536) or the `v:textpath` (string + CSS-shorthand font style). `DocumentParser.ParseVmlWordArt` reads the text watermark's shape into the header's elements.
- **Render**: **Picture watermarks are parsed but intentionally not drawn**: Word's own page exports render standard-washout picture watermarks as nothing at all — pixel-scans of the Word-generated references (business-plans/04/06/07/08) show zero trace even over coloured page backgrounds, so any visible wash diverges from the reference output. A text watermark is drawn as the header's VML WordArt: the `Plain` envelope stretches the word to its shape, a `PlacedRotatedGroup` turns it 315° about the shape's centre, and its fill carries the `v:fill` opacity as `AARRGGBB`. The HTML export writes it with its header, turned by CSS; the text, Markdown and selectable-text exports leave it out.
- **Test**: `business-plans/04`, `business-plans/06`, `business-plans/07`, `business-plans/08` (picture watermarks, standard washout preset — verify no wash is drawn); `VmlWatermarkTests` (text watermark: parse, layout, every backend, the PDF's vector fallback, HTML, text exports).

> **AI**: If visible picture watermarks are ever wanted (e.g. as an opt-in), the washout formula is `out = in × gain + blackLevel` per channel plus an alpha fade; note SkiaSharp's colour-matrix translate column is 0..1-normalized, not 0..255 — a 255-scaled bias saturates every channel to white. Watermark presence still reaches consumers via `ParsedDocument.Watermarks` / `Features.HasWatermarks`. Text watermarks render on every page (ignoring `differentFirstPage` because that's strictly a header/footer setting in Word, not a watermark setting).

---


## 6. Graphics & Media


### 6.1 Images


#### Inline Images `DONE`

> **The drawing's `wp:extent` is the picture's size, not the picture's own `a:ext` (2026-10-31).** Where the two disagree Word draws and lays the picture out at the drawing's: newsletters/02's photo declares 320.65 x 186.94pt there and 324.5 x 189.2 in its `pic:spPr/a:xfrm/a:ext`, and Word's XPS draws it 320.58 x 186.9; read from the `a:ext`, its line stood 2.3pt taller and the article under it 4px low. Eight plain inline pictures of the corpus disagree (brochures/04, brochures/06, business-plans/06, cards/10, letters/10, newsletters/01, newsletters/02, wedding/11), every one by 0.3-1.3% with the drawing's the smaller. `TryParseInlineImageRun` reads the `wp:extent` for an unrotated picture; a rotated one keeps the `a:ext`, unprobed.

Images embedded in the text flow, advancing with surrounding content.

- **OOXML**: `w:drawing` > `wp:inline` > `a:graphic` > `a:graphicData` > `pic:pic`
- **Spec**: [Inline Drawing](http://officeopenxml.com/WPdrawing.php)
- **Model**: `ImageElement` with `ImageData`, `WidthPoints`, `HeightPoints`, `ContentType`
- **Parse**: `DocumentParser.ParseParagraph()` — drawing extraction
- **Layout**: the image's bottom sits on the baseline; `CanonicalParagraphMeasurer.ImageLineHeight` makes the line the image's height PLUS the text descent when the image is the taller. The line reserves the picture's layout box — the extent grown by `wp:effectExtent` on every side (`ImageEffectExtent`, `LaidOutImage.BoxWidth`/`BoxHeight`) — and `Fragmenter.MapImages` draws the picture inside it, offset by the left and top edges (`InlinePictureEffectExtentTests`)
- **Frame**: a picture's own `pic:spPr/a:ln` (`ImageOutline`, parsed by `DocumentParser.ReadPictureOutline` for inline and anchored pictures alike) is stroked by every painter as a band lying entirely outside the picture's box, or, when the picture has an `a:sp3d/a:bevelT`, centred on its edge (`algn="ctr"`) or inside it (`algn="in"`), over the picture (`ImageOutlinePlacement`). A line that names no width is 0.75pt (Word-probed 2026-12-24, inline and floating). The bevel's shading is not drawn. Round a picture cut to an ellipse or a geometry the line lies outside the cut, in Word 16 and PowerPoint 16 alike (lines of 12 and 20pt round an ellipse, a rounded box and a freeform, 2026-12-24): `Fragmenter.PlacePicture` lays a line of twice the width under the picture, which covers the inner half, and so a see-through picture shows a line there that Office's does not. A line with round or bevelled corners goes on the cut moved out by half its width instead, each corner kept sharp, as Word's XPS has it (`CutPictureLine`, 2026-12-28), so a round corner has half the line's width for its radius and not the whole of it; round an uncut picture the painters do the same on its box. A slide's `p:pic` has the line it names or the one of its slot in the layout (`SlideShapeParser.PictureOutline`; the four photos of the `memo` deck's eleventh slide), where it had none until that day. The HTML export writes the line as a CSS `outline`, which a picture cut to a polygon goes without. A dashed line is drawn whole
- **Test**: `inline_image/`, `multiple_images/`, `icon_with_text/`

> **A line-spacing multiple adds its share of the MARK's pitch to a picture line (2026-10-11).** Word-probed on `_probe_picline` (a 72pt picture alone in a paragraph between exact-pitch references): under a 10pt Arial mark (11.5pt pitch) the line is 71.9 single, 77.9 at 1.5 and 83.9 double; under a 30pt mark (34.5) it is 71.9, 89.3 and 106.7, and 65.3 at 0.8. So the line is the single-spaced one plus `(multiple − 1)` of the mark font's pitch, not a share of the picture, and the picture stands at the line's top with the leading under it (through the top of a line the multiple shortened). Beside two letters of text the same three read 74.3, 79.7 and 113.3. Beside text a multiple under 1 shrinks the line too: the text's ascent and descent as they shrink alone, and the picture's reach over the baseline by `(1 − multiple)` of that ascent (2026-12-28). Blanks and tabs beside a drawing set no height, so a paragraph of two drawings with spaces between them is as tall as one of a drawing alone, where it had been about 15pt taller; a no-break space counts as text. `ImageLineHeight` had taken the larger of the multiplied mark line and the picture, which under any multiple dropped the leading from a tall picture's line: 5.3pt under each of `business-plans/02`'s page-wide photos (Normal spaced at 1.4), and the same on `cards/08`, `business-plans/03` and `newsletters/05`. The measured height (`LayoutLines`, which sizes rows) sizes a picture-only line exactly as the placed line is sized, floored on the mark line (since 2026-10-27; until then it left the floor out, and a row could stop short of the line drawn in it — brochures/02's 11pt picture in a 12pt run made its row 2.6pt short, and the next row started that much high of Word's XPS). In a cell the mark line is the picture's own run (`MarkProperties`), which is what Word floors on there: brochures/06's 9.4pt picture in an 8pt run under an 11pt mark has its baseline at the 11pt mark's ascent (10.4pt under the line top), above the 8pt run's 9.8pt pitch, so taking the mark's own 11pt line instead set its rows 3-4pt low. cover-letters/06 and resumes/19, whose icon rows had kept the floor out, read within 1.7pt of Word's XPS with it in. A straight connector with no height is a box with no height: it stands on the baseline and adds nothing to the line (`resumes/11`'s divider rules had been given a 12pt stand-in box and drawn at its top).

> **Line height with an inline picture or shape (2026-09-05, XPS-read on `_probe_inline`: 6/24/48pt pictures and 4/12/30pt inline rectangles in a 10pt Calibri line).** The bottom of both sits on the baseline (a 24pt picture spans 125.7–149.7 against a 150.1 baseline, a 4pt rectangle 262.3–266.3 against 266.6), the line above sits the image height plus its own descent over the baseline (3.2 + 24 = 27.2, read 27.6), and the line below keeps the plain pitch (2.7 descent + 9.5 ascent = 12.2, read 12.0) — so a text line holding a picture is `image + descent`, not `max(pitch, image)`. Taking the max dropped the descent on every such line, which is why icon_with_text's paragraph after its inline star sat 10-13px high. The descent is the text runs' own: a paragraph holding ONLY the image keeps none under it — the first regeneration charged one to every image line and drifted the image-only stacks of cards/16, postcards/02, labels/13 and resumes/11 (card art, label icons, short inline rules) further from Word than the plain image height, so the rule is scoped to text-bearing lines. `_probe_inline2` then read the image-only case directly: a picture or inline rectangle alone in its paragraph makes a line of max(mark pitch, image height) — a 6pt picture or 4pt rectangle under a 12pt mark leaves the 14.65 mark line, a 24pt picture makes a 24.5 line, a 48pt one 47.9, a 30pt rectangle 29.9, a 24pt picture under a 24pt mark the mark's 29.3 — with no descent under it. Where the image sits inside that line was the last piece (`_probe_r12`, a mimic of resumes/12's cell, XPS-read the same day): the paragraph mark's space glyph — Word's baseline for the line — sits 14.8pt under the line top for a 3.6pt rectangle alone in a 12pt Calibri Light paragraph, the full 14.65 pitch, where a text line's baseline sits 11.4. So an image-only line puts its baseline, and the image's bottom, on the line BOTTOM; the engine had it on the mark font's ascent, 3.2pt high, which was resumes/12's coral rule (9px) and the same offset on every small image alone in its paragraph.

> **Frame and effect extent (2026-09-06, XPS-read on `_probe_picln2`: a 150 × 112.5pt picture at a 72pt margin under 12pt and 24pt `a:ln` lines, `algn` ctr and in, `wp:effectExtent` of 0, 12, 24 and 30pt, with and without the line, with and without `a:sp3d`).** The picture draws at the paragraph origin plus the effect extent's left and top edges (84pt for 12pt, 96 for 24, 102 for 30), the line reserves the extent plus all four edges — the caption's baseline under it moves down by exactly the bottom edge, 12, 24 and 30pt, whether or not a line is present — and the outline is stroked as a band lying entirely OUTSIDE the extent, from the picture's edge to the line width beyond it, for `ctr` and `in` alike (the 12pt line's path runs 66..228 around a 72..222 picture with its 12pt stroke covering 60..72; the 24pt line's 84..258 around 96..246). `sp3d` changes nothing geometric. newsletters/01's photos (7pt white line, 10.5pt effect extent each side) match: Word's frame box measures 273 × 167pt around a 261 × 154pt photo whose top sits 10pt below the cell content top, the engine's now within 3-4pt. That residue is the image-only line's height: the probe's picture lines measure 2.4-3.5pt taller in Word than the extent, the descent the corpus adjudication above declined to charge (cards/16, postcards/02, labels/13, resumes/11), so it stays recorded in `src/todo.md` under newsletters/01. (2026-10-11: that extra is the leading the paragraph's line-spacing multiple adds under a picture, measured on `_probe_picline` and charged since; the note above has the rule. Whether newsletters/01's own residue went with it has not been re-read.) Reserved effect extents were already honoured for inline shape groups (`ParseInlineShapeGroupRun` folds them into the box); anchored pictures keep their extent as the drawn box and the outline outside it, with no effect-extent reservation modelled.

> **A bevelled picture's line follows its alignment (2026-12-16).** `sp3d` changes nothing geometric only while it holds no bevel. Word draws a picture with an `a:sp3d/a:bevelT` through its 3-D path, rasterised into one bitmap in its XPS, and that path lays the line as `a:ln/@algn` says. Probed on `_probe_picln4`: a 150 × 100pt picture with a 5pt yellow edge band and green stripes every 15pt, under red 12pt and 24pt lines, at 150 dpi.
>
> - **Centred**: a 12pt line under a 2pt-wide or a 10pt-wide bevel frames the picture 162pt across around a 138pt opening, the extent ± 6pt. A 24pt line gives 174pt around 126.
> - **Inside**: `algn="in"` gives 150pt around 126, all inside.
> - **The picture is not scaled**: its yellow edge lies hidden under the line, and the stripes keep their 15pt pitch.
> - **No bevel**: an `a:sp3d` with only a contour colour (newsletters/01's first pages) keeps the outside band, as does a picture without one.
>
> newsletters/01's page-4 photos are bevelled under 7pt centred white lines. Word framed the left one 120.5pt across around a 106.8pt photo, its 113.49pt extent ± 7pt, where Morph's frame ran 3.5pt further out on every side. Test: `PictureOutlinePlacementTests`.

> **Contributors — PDFsharp dedups images by their PIXELS, not their palette.** `PdfImageTable.ImageSelector` keys an imported bitmap by a hash of its pixel data, so two indexed PNGs sharing pixel indices and differing only in `PLTE` — the same icon recoloured, menus/06's white icon vs red sheep — collide, and whichever draws second renders as the first everywhere. `PdfRenderContext.GetImage` detects the pair via `IndexedPngNormalizer.PixelIdentity` (hash of IHDR+IDAT+tRNS vs hash of PLTE) and re-encodes only the collider as RGBA (`ExpandPaletteToRgba`), putting its colours into the data PDFsharp hashes; every PDF without such a pair is byte-identical to before. Reproduced outside Morph with a three-image PdfSharp 6.2.4 program, ruling out everything Morph-side.

> **Contributors — Skia resamples a picture between mipmap levels (2026-11-22).** `SkiaShapeDrawing.DrawCropped`, the one path every placed picture takes, had drawn with `DrawBitmap` and no paint, which samples the nearest pixel: a photo drawn at a quarter of its size came out with half again the pixel-to-pixel contrast of the reference (sketchlines' field, 41.8 against PowerPoint's 27.4 mean step, where ImageSharp's resampler gave 27.5). It draws through `SKSamplingOptions(Linear, Linear)` now. Rendered on the host against the commit before, 124 Word pages changed, 97 of them toward Word and none away, and sketchlines' title slide rose from 0.79 to 0.94 SSIM on that change alone.

> **Consumers**: Supported formats: PNG, JPG, GIF, WEBP (via SkiaSharp codec), SVG (via Svg.Skia), EMF and WMF (played by `MetafileReader`). Images scale to fit within available width.

> **A picture that is a metafile (EMF or WMF) is drawn as the shapes and the text it holds (2026-12-25).** No painter decodes one, so `Fragmenter` plays it (`MetafileDrawing.For`, read once for each picture part; `MetafileComposer`) into the box the picture's crop gives the whole of it, and cuts, lines, mirrors and turns that as it would a bitmap (`Fragmenter.Played`: a `PlacedClipGroup` inside a `PlacedRotatedGroup`, which can be mirrored for this). It is one path wherever a picture stands: in the line, floating, behind the text, in a cell, a header or a group, as a shape's fill, on a slide and on a sheet. Until then its place was blank on the pages and in the PDF, and letters/10's signature with it, where the HTML export wrote it as an SVG. Read off 56 pictures of one EMF in Word 16's XPS and PDF:
>
> - Word crops, letterboxes, mirrors and turns it as any other picture, cuts it to an ellipse or an outline, lays its line outside its box, and cuts one in the line at an exact line's top and at its paragraph when turned.
> - **Its letters are stretched with it.** A box twice as wide as the frame's shape has letters twice as wide at the same height, and mirrored ones read backwards. `MetafileText.In` gives a text its size, how much wider it is than that makes it (`RunProperties.CharacterScalePercent`) and the angle it comes to; an angle between the two axes is taken along the line and across it, without the slant it has in Word.
> - **Greyscale, duotone, washout, black and white and a colour changed for another are done to each colour it draws in** (`MetafileDrawing.Recolored`), which comes to the same as doing them to its pixels. A colour made clear and a transparency are not: what lies under it in the picture does not show through. Such a picture, and one with soft edges or a blur, is drawn into pixels first (`PlacedImage.Metafile`, `SoftPictures.Drawn`), at the conversion's own fonts (`RenderFonts`), and once however many pages or rows it is on, since a layout composes a metafile once for each size, crop and recolour; with no raster backend beside the PDF it is drawn sharp and opaque.
>
> Not as Word has it: the letters stand at their face's own advances and not at those the metafile gives, one drawn on an opaque background (`SetBkMode`) has no box behind it, a file of EMF+ records alone is blank, and a metafile that a shape repeats as tiles (`a:tile`) is not drawn. In the HTML export a metafile keeps sharp edges and a colour made clear. `MetafilePictureTests`; corpus: letters/10

> **Contributors — a picture wider than its cell is cut, not scaled (Word-probed 2026-10-12, `_probe_widepic`).** A 300pt picture in a 150pt cell of a fixed-layout table is drawn at its own size from the cell's left content edge, whatever the paragraph's alignment, and cut at the cell's right border; in an autofit table the column grows to hold it; in a body paragraph a 600pt picture runs past the margin to the page's edge. A shape, a text box and a group in the line are cut at the same place (Word-probed 2026-12-24: 200pt of each in a fixed 120pt cell drew 120). 15 pages came closer to Word, postcards/04's photo among them (`CellContentPlacementTests`).
>
> **Where a picture in a line is cut, with its line and its shadow (Word 16, XPS-read 2026-12-28, modes 12 and 15, `PictureInLineCutTests`).** A picture is drawn under a clip of what holds its paragraph, and its line, its shadow and the corners of a turned one are cut by it as it is.
>
> - In the body and in a header, at the top and the foot of its paragraph, from where the space before starts to where the space after ends, and not to the sides. A paragraph broken over two pages or columns cuts each part at that part's own ends.
> - In a table cell, at the cell's box, on every side.
> - In a text box, at the text rectangle, on every side.
> - A shape, a group, a chart and a VML picture are drawn whole, but for the sides of a cell (above).
>
> The painters see a `PlacedClipGroup` round the picture (`CutsPicture`). Not probed, and drawn whole: a picture in a turned cell and one in a footnote. Word also paints a picture over the text of the lines and paragraphs after its own, where Morph paints that text on top.

> **What stands in an exact line has its foot on the text's baseline (Word-probed 2026-12-24).** That is four fifths of the way down the line, 16, 40 and 80pt down lines of 20, 50 and 100pt, whether or not text stands beside it, for a picture, a shape, a text box and a group alike; they had stood lower. A picture is cut off at the line's top, so a 60pt one in a 20pt line shows its lowest 16pt, and so is the line round it, which runs past its sides. A shape, a text box and a group are drawn whole, over the lines above. `ExactLineDrawingTests`

> **A line breaks on either side of a drawing (Word-probed 2026-12-24).** No space is needed there, whatever the character beside it, for a picture, a shape and a text box in modes 12 and 15 alike: four pictures of 150pt with nothing between them wrap three and one on a 468pt line, where Morph had run them off the page as one word. An autofit column is kept by them to the widest and not to their sum: four 100pt pictures beside a column of words took 186.8pt of a 468pt table. `InlineDrawingBreakTests`

> **Contributors — the run that holds an inline drawing keeps its run properties (2026-10-12).** `TryParseInlineImageRun` used to be handed an empty `RunProperties`, so the line a picture stands on was measured in the default 11pt face whatever its run declared. resumes/05's monogram stands in a 48pt run, and the cards family's pictures in 30pt ones. The run's own properties now go through `ParseRunProperties` with the paragraph's style: 33 of the 48 pages the change touched came closer to Word.

> **Contributors — PDF and GIF.** PDFsharp's cross-platform build decodes only BMP/PNG/JPEG, so a GIF was dropped from the export entirely — `image_wrap_square`'s globe reserved its square-wrap band and rendered nothing inside it. `GifToPng` unpacks the first frame (GIF is LZW-compressed indexed colour) and re-emits it as an 8-bit indexed PNG, carrying the palette and a single transparent index through `tRNS`; the raster backends already decode GIF through their own codecs. PDF saturated-pixel count on that scenario went 2462 → 6509 against Word's 6488.

> **Contributors — PDF and sub-8-bit indexed PNGs.** PDFsharp builds an image's soft mask from the PNG's `tRNS` transparency, and for an indexed PNG at a packed bit depth (1/2/4) it emits an **all-zero** SMask — a fully transparent alpha channel. The picture is written into the PDF, referenced from the page and drawn at the right position, yet renders as nothing, which makes it look like a missing-art bug rather than an image one. `cards/19`'s card-back stripe motif is a 4-bit indexed PNG and all ten draws on pages 2 and 4 came out invisible while the 8-bit backgrounds on pages 1 and 3 masked correctly. `IndexedPngNormalizer` re-encodes those to 8 bits before `XImage.FromStream`, keeping the palette, `tRNS` and pixel indices identical; anything else — other colour types, depth ≥ 8, interlaced, malformed — passes through untouched. Diagnosed by dumping the emitted PDF: the content stream showed 10 correct `Do` calls per page, so the mask was the only thing left. Landed at −0.0802 AE / **+0.1786 SSIM** on `cards/19`.


#### Floating Images `DONE`

Images with absolute positioning and text wrapping behavior.

- **OOXML**: `w:drawing` > `wp:anchor` with positioning and wrapping elements
- **Model**: `FloatingImageElement` with anchor enums, wrap type, position offsets, and the picture's `a:ln` frame (`Outline`, stroked outside the box exactly as an inline picture's — see Inline Images). The picture's `pic:spPr` geometry crop rides along as `ClipToEllipse`/`ClipSubpaths` — Word's circular picture style (brochures/03) clips the draw in Skia (`ClipPath`) and PDF (`PushClip`) and is cut out of the pixels in ImageSharp (`GetClippedImage`). A turned or mirrored picture is cut in its box and turned with the cut (2026-12-24): ImageSharp and SVG had left a turned one whole, and PDF a turned or a mirrored one. `fashion-photo-album` and `wedding/04` came closer to Office by it (a mean of 44 and 33 levels off where they changed, now 16 and 10).
- **Test**: `multiple_images/`, `CellFloatLayoutTests`

> **A shape, picture, text box or floating WordArt anchored in a table cell stands where Word puts it (2026-12-17, `Fragmenter.ResolveCellFloats`).** The parser detaches them into `TableCell.Floats`, and the layout drew only the floating shapes there, so the rest were dropped from every rendered page (letters/13 has one, 735pt above its margin, off the page either way). Word-probed (`_probe_cellfloat`, compatibility mode 15, a table indented 72pt whose second cell, its box at 288.3, had 36pt left padding; 36pt pictures read off the XPS): every anchor resolves against the cell, `layoutInCell="0"` alike. Across, a page anchor counts from the cell's box (page 18 drew at 306.5) and the margin, column and character anchors from its text inside the padding (all at 342.3). Down, page and margin count from the cell's text top inside its top border and padding (a 6pt top border moved both 5.5pt, as it moved the text, and 24pt top padding 24pt more), and paragraph and line from the anchor paragraph's top before its spacing (the foot of the line above a 48pt-before paragraph, 12pt down drawing 12pt under it). Morph matches each within half a point. Not modelled: a percentage offset (taken of the cell's box, unprobed), and an in-front one joins the cell's content and is cut at its sides, where Word lets it overhang. Nothing holds one inside the cell: menus/06's bar, 736pt above its paragraph, is off the page in Word. Shapes had been drawn from the cell's top-left corner whatever the anchor; on these rules brochures/06's purple bars over its photo moved onto Word's rows (page 1 SSIM 0.940 → 0.953 on Skia).
>
> **Contributors**: Horizontal anchors: Page, Margin, Column, Character. Vertical anchors: Page, Margin, Paragraph, Line. Behind-text flag controls rendering layer. Floating images don't advance `CurrentY`. A body float's Column or Character anchor is placed from the left of the column its anchor paragraph's first line is set in (`Fragmenter.FloatX`, the character anchor approximated by its column), and a percentage offset or a `wp:align` against it is a fraction of, or aligned within, that column's width; see `docs/floating-art-pipeline.md`, Anchor resolution (horizontal).


#### Text Wrapping `PARTIAL`

How text flows around floating images and shapes.

- **OOXML**: `wp:wrapNone`, `wp:wrapSquare`, `wp:wrapTight`, `wp:wrapThrough`, `wp:wrapTopAndBottom` (+ `@wrapText` side, `@distL/T/R/B` clearances), `wp:wrapPolygon` (`wp:start`, `wp:lineTo`)
- **Model**: `ParagraphElement.Wraps`, a `WrapArea` for each floating drawing anchored to the paragraph that text goes round: its place, size, turn, flips, effect extents, polygon, `WrapType` (Square, Tight, Through, TopAndBottom), `WrapTextSide` and clearances. `FloatingImageElement` and `FloatingTextBoxElement` carry the same wrap for the HTML exporter
- **Parse**: `DocumentParser.ReadWrapArea` makes the area of any `wp:anchor` that wraps, whatever it holds: a picture, a shape, a group, a chart, WordArt or a text box. `ParseWrap` reads the anchor's wrap element, its `@wrapText` side preference and EMU clearance distances. The anchor's own `wp:anchor@distL/T/R/B` come first, and the wrap element's count only where the anchor says nothing (Word-probed 2026-12-25: 10 and 20pt sides at the anchor counted, and 30 and 3pt ones at the element did not). Word writes them at the anchor (2026-10-31): read from the wrap element alone, image_wrap_square's 9pt sides came out 0 and its paragraph ran against the picture's edge.
- **Render**: a float that text goes round is an obstacle of its page (`WrapObstacles`, `Fragmenter.AddWraps`): its box and the clearances, added as its paragraph is placed and moved with it to the next column or page. A paragraph is set a line at a time (`ParagraphRows`): each line asks which stretches its own box leaves free, is broken to them (`CanonicalParagraphMeasurer.NextLine`), and has the full measure again below the float. `wrapTopAndBottom` leaves no stretch, so the line goes under it. A paragraph that meets no float keeps the lines it was measured in once. Every backend draws the one layout.
- **Test**: `image_wrap_square/` (issue #145 sample: left-anchored wrapSquare images with text flowing beside them), `TextWrapLayoutTests`, `WrapShapeLayoutTests`, `WrapOutlineLayoutTests`, `LineWalkTests`, `EditMapTests`

> **Consumers**: The HTML exporter emits these floats as CSS floats with a same-side `clear` so successive floats stack vertically as their anchors do in Word.
>
> **Contributors — a line at a time (Word-probed 2026-12-25).** Read off the XPS of Word 16: Arial 10 in 11.5pt lines on Letter with 72pt margins, round pictures of 100 by 100pt and others, in compatibility modes 14 and 15.
> - **Which lines meet a float**: those whose box overlaps the float's with its clearances. The box is the line's height without the space a multiple adds under it; the paragraph's first line has the space before in its box too, so a 20pt float under a 40pt space before still narrows it. A line that a taller word makes taller is asked again. The first line past the foot has the full measure, mid-paragraph.
> - **Both sides**: `bothSides` sets one line in every stretch left free, on one baseline, the left one first and in a right-to-left paragraph the right one; two floats leave three stretches. `left` and `right` keep text to that side of the float, `largest` to the wider. Each stretch is aligned within itself. A stretch of 18pt or more is used and one of 17.9pt is not (`WrapObstacles.LeastBesideDrawing`), between two floats as at the margin.
> - **A word too long** for a stretch goes to the next, then to the lines below, and is broken only at the full measure. A `w:br` goes on in the next stretch of the row. A new paragraph starts a new row.
> - **Indents, tabs and lists** count from the column. A stretch that starts past an indent starts the text where it does; a first-line indent is added to that; the second stretch of a row has none. A left tab stop past a stretch's end takes the text to the next stretch, and a right, centred or decimal one acts at the end. A list's marker stands at the stretch's start, with its text at the hanging stop if that is ahead and else at the next default stop: 144pt beside a 100pt picture.
> - **A paragraph no line of which fits beside a float** goes under its foot, with its own space before there.
> - **A drop cap** keeps to the column's left whatever float stands there, and its lines keep clear of both.
> - **Not done**: a table beside a float is set at its own place, where Word moves it to the first stretch as wide as itself and else under the float. A float anchored lower than text it covers leaves that text as it was, where Word sets the page again round it. A float past the bottom margin is left there, where Word moves it up, and its paragraph to the next page if it would stand above it. Borders of a paragraph are drawn as if no float stood there. The lines of a cell beside a floating table are not set one by one (Floating Tables), and a drawing anchored in a cell turns none of the cell's text, where Word sets it round and makes the row as tall as the drawing: beside a 60pt picture 100pt into a 300pt cell a line had two stretches. A drawing placed by `wp:align` stands with its bare extent at the edge, and Word's with its effect extents inside it (`docs/floating-art-pipeline.md`, Anchor alignment).
>
> **Contributors — what text keeps clear of (Word-probed 2026-12-25).** Until then only pictures and text boxes turned text, and only by their unturned size. The same probes, with drawings of 100 by 40pt:
> - **Every kind of drawing** turns text alike: a picture, a shape, a group (once, by its own box, and not by its members) and a text box, drawn before the text or behind it (`behindDoc`). A paragraph with only a shape in it still has the text of the paragraphs below go round.
> - **Turned** at least 45 and under 135 degrees either way, a drawing is as wide as it is tall: the text left a hole 40 by 100pt about its middle. Turned 30, 44 or 135 degrees it left the hole of one that is not turned. In mode 12 a turn changes nothing; in 14 it does.
> - **Effect extents** (`wp:effectExtent`) are part of the drawing, with the clearances outside them, turned or not: 5, 10, 15 and 20pt made the hole 120 by 70. A tight wrap goes without them.
> - **A line without height** is in nothing's way until it has clearances or effects. Wrapped tight, it narrows the one line it runs through.
> - **Where a float ends with a line**, the least it reaches past counts: under a line of 11.499pt, a float 11.49pt tall leaves the next line its whole measure and one of 11.5pt narrows it.
> - **Headers and footers**: the band's own text goes round its floats, and so does the body's where they reach into it: a 60pt picture 20pt under a header's line narrowed the body's first four lines. The band is as tall as its text comes to be: a 40pt picture over a header's line puts the body under that line.
> - **Text frames**: a drawing anchored in a frame, a drop cap's included, turns no text, the page's or the frame's.
> - **Tab stops** in modes 12 and 14 stand where they are, past a float or over it. In mode 15 they end where the float starts.
>
> **Contributors — the outline of a tight or through wrap (Word-probed 2026-12-25, `WrapOutline`).** A picture of 200 by 100pt, 130pt into the measure, with polygons of several shapes. No document of the corpus has either wrap.
> - **Each line** keeps off all that the polygon reaches across between the line's top and its foot. Beside a diamond the text started 23, 46, 69, 92 and 100pt right of its middle and then came back in, and 20pt text went by its own taller box. The clearances above and below move the two heights the polygon is read between, and those at the sides are added to what it reaches.
> - **Gaps**: `wrapTight` keeps off everything between the outermost edges on a line. `wrapThrough` sets text in a gap as well, 18pt wide or more, where text may stand on both sides. With `left`, `right` or `largest` it goes to one side of the whole, judged line by line. A gap open to the side is room beside it for both.
> - **The polygon** is in 21600ths of the drawing. It may reach past the drawing or stay within it, is turned and flipped with it at any angle and in mode 12 too, and is as tall as a text box fitted to its text comes to be. Effect extents are no part of it. One with no two corners that can be read, or with more than 1,000, is taken as the drawing's box.
> - **No room**: beside a box text goes on at the foot. Beside an outline it steps down a line at a time until it has room: a picture as wide as the measure and 30, 40 or 60pt tall put 11.5pt lines 34.5, 46 and 69pt down. The step is the height of a line with the first word alone, without what a multiple adds under it and with the paragraph's space before.
> - **A line that starts at the foot** of an outline still keeps off it, and one at the foot of a box does not: beside 40pt pictures the third line of 20pt was narrowed by a tight one and not by a square one.
>
> **HTML export — wrap NONE is placed, not flowed.** A wrap-NONE float sits over or under the text without displacing it, so the exporter places it absolutely (shapes as `<svg>`, images as `<img>`) with `z-index` from the behind-text flag, rather than emitting a block that consumes flow height. `w:wrapTopAndBottom` is the exception and keeps its paragraph — it is the one non-wrapping type that genuinely does displace text. The coordinates resolve against an empty, zero-height `position: relative` wrapper emitted at the float's own place in the flow, NOT against the document origin: across the corpus 128 of ~207 wrap-none floats declare `wp:positionV relativeFrom="paragraph"` against only 24 page-relative ones, so a document-origin placement mis-positions the common case, and — because the export has no pages — it stacks every page's background art onto page one. The wrapper is empty so it collapses through and costs the flow nothing. A float anchored inside a TABLE CELL is placed against the cell instead, which is Word's own rule (`wp:anchor@layoutInCell`, default true), and the cell carries `position: relative` for it: the DOCX parser detaches such floats out of the cell's flow content into `TableCell.Floats` so the cell measures without them, and an exporter that reads only `Content` drops the artwork entirely. Known limit: a page-RELATIVE float approximates its page top by the anchor's flow position, exact when the art is anchored at a page's first paragraph (the usual template shape) and drifting otherwise, so a multi-panel brochure can still overlap where Word separates by page.
>
> **HTML export — what the wrapper stands for, and what an authored page break keeps (2026-10-12).** Four rules, each pinned by `HtmlPageExportTests`:
>
> - **The wrapper is where the page's CONTENT starts.** A page-relative offset is measured from the paper's edge, and the content starts one top margin below it, so `FloatOrigin` subtracts the top margin for every anchor. The wrapper stood for the paper's edge before, which set every page-relative drawing one top margin low against the text of its own page: business/02's shaded panel started under the COMPANY NAME heading it backs, agendas-minutes/14's two top stripes lay across the title they sit above, and letters/07 and letters/13 drew their header bands a margin down the page. What reaches up into the margin draws in the body's top padding on the first page.
> - **The footer's wrapper is where the content ENDS.** The footer is written after the body, so a page-absolute drawing in it is measured from the content box's bottom (`HtmlWriter.WriteFooter`). Measured from the top, letters/11's footer rule — declared 720pt down the page — was placed a page below the footer.
> - **A page is at least as tall as its art reaches.** `WriteBody` splits the body at each authored page boundary (a page break, a section break that starts a page, a paragraph with `w:pageBreakBefore`, which takes the art declared directly ahead of it along) and wraps a page in a `<div>` carrying `min-height` — the furthest any of its absolutely placed art reaches below its own place in the flow, a lower bound on what the page needs — and, on a later page that OPENS with art reaching above its first paragraph, `padding-top` for that reach, capped at the top margin (`PageReserve`). The last page is held open no further than the content box, since the body's bottom padding is the bottom margin. Without the room, the next page's content started under the art: agendas-minutes/08's footer band and the next page's header band ran across NEW BUSINESS and the principal's report, business-plans/08's first heading sat hidden under the cover, business-plans/09's cover wash cut through its first table, and cover-letters/05's corner art sat on the next copy's contact block. A page with no such art is written bare. This is not pagination: nothing is known of where a page fills up, and a page that overflows in Word is one block here.
> - **A wrapped picture stops wrapping at the end of its page.** A page that follows one holding a CSS float is written inside `clear: both` (image_wrap_square's paragraph after the break ran on beside the previous page's picture).
>
> Residue, inherent to a reflow: art anchored late in the flow at a large offset still draws wherever that lands, past the end of the text if need be (wedding/02's 0.5pt fold rule, 700pt under the last paragraph, lengthens the page by that much); and the header takes flow height in the export where Word keeps it in the margin, so page-relative body art sits a header's height low on a document with one.
>
> **HTML export — the one page is a first page (2026-10-30).** Under `w:titlePg` the export writes the first-page header and footer, or none where there is none, never the default: the export is one page and Word's first page shows the first-page pair (`HtmlExporter.PickHeaderFooter`). Writing the default put letters/11's 7.5pt navy rule at the head of a one-page letter whose page Word never draws it on, and agendas-minutes/01's "Page 1" footer under a page Word leaves bare.
>
> **HTML export — shapes (2026-10-12, `HtmlShapeExportTests`).** A shape's `<svg>` is `overflow: visible`: nothing in DrawingML clips a shape to its box, an outline is stroked centred on the geometry and a rotated shape turns out of the box it was declared in (agendas-minutes/08's 15pt ring lost its outer half and read as a rounded square; business-plans/08's accent rule, a 374pt bar turned a quarter, kept only the 2pt that crossed its unrotated box). A shape with no extent on one axis is a line connector and is drawn as a `<line>` in a viewport as thick as its stroke (`WriteLineShape`) — an `<svg>` with a zero dimension renders nothing, which had dropped every fold, cut and tear guide of cards/12, cards/15, cards/18 and labels/03, cards/06's divider and agendas-minutes/14's stripes. `LineDashPattern` becomes `stroke-dasharray`, scaled by the line width (labels/03's `sysDot` tear lines, letters/05's dashed arcs), as the painters stroke it (`ShapeStroke.DashLengths`). The outline width follows `ShapeStroke` as the painters do. A picture fill wins over a fill colour the shape also resolved, and is the picture cut to the shape — its `a:srcRect`/`a:fillRect` crop, its contours or ellipse as a `<clipPath>`, an `a:tile` as a `<pattern>` — with the outline stroked over it (`AppendShapePicture`, mirroring `Fragmenter.ShapeImage`): tested the other way round, newsletters/08's cover photo, newsletters/12's six photos, newsletters/13's arch, newsletters/14's portrait and menus/08's whole background each drew as a block of the colour.


#### SVG Images `DONE`

A picture stored as SVG is drawn from the SVG by every backend, as vector paths. The raster Office saves beside it is the fallback for a document the reader does not take.

- **OOXML**: `a:blip/a:extLst/a:ext[@uri='{96DAC541-7B7A-43D3-8B79-37D633B846F1}']/asvg:svgBlip` — the SVG part — beside the blip's own `r:embed` raster. PowerPoint also writes pictures whose `a:blip` has no `r:embed` at all, only the extension
- **Parse**: `DocumentParser.ReadBlipImage` (Word) and `ShapeParser.ExtractPicture` (sheets and slides) keep the SVG as `ImageData` with content type `image/svg+xml` and the raster as `RasterFallbackData`. Until 2026-10-12 the sheet and slide parsers read the raster alone, so an SVG-only slide picture was dropped
- **Model**: `SvgReader` (`src/Morph/Svg/`) turns the document into an `SvgDrawing`: a flat list of `SvgPath` — figures of lines and cubics, fill, stroke, alpha, optional `SvgClip` — already in the frame's coordinates, with every transform, style rule, `use` and basic shape resolved. `SvgDrawing.For` caches one reading per picture part. The layout engine carries it as `PlacedImage.Vector` beside the fallback bytes in `Data`
- **Render**: `SkiaVectorDrawing` (an `SKPath` per path, straight onto the page canvas), `ImageSharpVectorDrawing` (rasterised with `PathBuilder` at the box's own pixel size, then through the same flip, rotation and outline cut as a decoded bitmap) and `PdfVectorDrawing` (a form XObject of path operators, stored once however often it is drawn, so the picture stays vector in the PDF). Crop, rotation, flip, outline clip and Recolor apply as they do to a raster picture. Pictures inside an inline group go the same way in ImageSharp and PDF; Skia still hands those to Svg.Skia (`SkiaShapeDrawing.RenderGroupPicture`), and draws the raster where that cannot read one
- **Test**: `icon_svg/`, `icon_with_text/`, `icons_multiple/`; `src/Tests/SpecTests/Svg/`

> **What the reader takes** (surveyed over the corpus's 116 SVG parts, 108 distinct documents): `path`, `rect`, `circle`, `ellipse`, `line`, `polyline`, `polygon`, `g`, `use`, `clipPath`; every path-data command including arcs; `fill`, `stroke` and their width, cap, join, miter limit and opacities as attributes, in a `style` attribute, or by element, `#id` and `.class` rules from a `style` element; `transform`; `display` and `visibility`; `opacity` where folding it into each path is exact. 103 of the 108 are read.
>
> **What makes it fall back** — decided for the whole document, so a picture is never drawn with a part missing: a gradient or pattern paint (`inventory-list-with-highlighting`, `wedding/10`), a mask, filter or embedded image (`labels/06`), opacity on a group whose shapes overlap (`cards/12`, `postcards/02`, `postcards/03`), text, a dashed stroke, a stroke under a transform that squashes or skews it, a nested `svg`, a selector beyond name/id/class, an at-rule, markup that is not well-formed XML, and a drawing too large to read: more than two million segments, or more than about a second's work, counting an element again each time a `use` or a clip brings it in (groups that each use the one before twice made 1.5 KB of markup take twice as long for each one more). Only what is actually drawn counts: an unused gradient, or anything under `display: none`, does not. `SvgPictureLayoutTests` pins the corpus list by scenario.
>
> **A style rule outranks the attribute beside it.** Office writes a theme colour twice — `class="MsftOfcThm_Accent1_Fill_v2"` with a rule in a `style` element, and a `fill` attribute — and when the two differ (`to-do-list-for-projects`: rule `#003780`, attribute `#FAD5D5`) Office's own raster is the rule's colour, as the CSS cascade has it. Six corpus documents differ this way. Svg.Skia is handed markup with the rules and classes stripped (`SvgPreprocessor`), so the Skia inline-group path draws the attribute's colour.
>
> **The frame is whole pixels, with the viewBox fitted and centred** (measured 2026-10-12). Office treats an SVG as an image of `round(width)` by `round(height)` pixels, a half rounding up, and places the viewBox in it by `preserveAspectRatio` (default: uniform scale, centred). Of 49 uncropped pictures of fractional-size SVGs, 20 are framed in the rounded proportions to within 0.01% (`menus/05`: a 44.02 by 25.36 document framed 548640 by 311728 EMU, 44:25). Against the raster Office saves, over the 41 such documents that have one, the mean per-channel difference is 0.31 fitted and centred, 0.73 with the viewBox stretched over the image and 1.43 unscaled from the top left. `SvgReader.ReadFrame` implements it.

> **And the image is a pixel larger each way, the drawing half a pixel in from every edge** (`_probe_svgsize`, 2026-10-31). Word's XPS draws a 24-unit document's full-size square from 0.31 to 14.71 of a 15.0 canvas, at 48pt, 100pt and 200pt frames alike, and a 240-unit document's from 0.31 to 144.31 of 144.59: a constant half unit, not a share of the frame, so a small icon shrinks most. icon_svg's 24-unit star drew 4% larger than Word's (coverage 2850px against 2620 at 150 dpi) and draws 2639 since. PowerPoint frames a slide's SVG without the border: every corpus deck with one drew further from its reference with it and none nearer (offset's first slide SSIM 0.888 to 0.875), so a slide's picture part is read without it (`SvgDrawing.ReadAsSlidePicture`).
>
> **Verification** (2026-10-12, on the host): 77 of the documents the reader takes have a PNG from Office beside them. Drawn by each backend at that PNG's own pixel size and compared with it over mid grey, 71 (Skia), 73 (ImageSharp) and 71 (PDF, rasterised by PDFium) differ by a mean of under 1 level in 255 per channel, and none but three has more than 0.8% of its pixels over 48 levels off. The three are the documents whose raster is a different drawing: `icon_svg`'s star, and `icons_multiple`'s red and green stars, whose rasters are one blue PNG. Svg.Skia on the same bytes manages 66, losing the class-coloured documents.
>
> **Contributors**: `XForm.DrawingFinished` does not write a form's content stream on PDFsharp 6.2.4 — disposing the form's `XGraphics` does. `DrawingCanvas.Clip` reads every clip path as nonzero whatever the drawing options say (ImageSharp.Drawing 3.1.2), so `ImageSharpVectorDrawing` cuts a clipped run by a coverage mask filled under the clip's own rule. A PDF form's coordinates are scaled by a power of ten only: PDFsharp writes three decimals, and a scale that turns whole numbers into rounded thirds puts an edge a hair past a pixel boundary.
>
> **Consumers**: a text export of a sheet or deck now carries an SVG picture as SVG, as a Word export always has, and gains the slide pictures that are stored as SVG alone.


#### Image Cropping `DONE`

Displaying only a portion of an image.

- **OOXML**: `a:srcRect` within `a:blipFill` (crop percentages from each edge, in 1000ths of a percent)
- **Spec**: [Source Rectangle](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.drawing.sourcerectangle)
- **Model**: `ImageCrop` record (`Left/Top/Right/Bottom` as 0..1 fractions); `Run.InlineImageCrop`, `ImageElement.Crop`, `FloatingImageElement.Crop`
- **Parse**: `BlipReader.ReadCrop()` reads `a:srcRect` (1000ths-of-percent → fraction) for both inline and drawing-element image paths. Negative values are kept (clamped to −10..1): a negative edge is padding — Word letterboxes the picture inside its frame with empty space on that edge (`business-plans/02`'s section-marker arrows).
- **Render**: every placed image — inline, block or floating — reaches its backend as `PlacedImage.Crop` and is drawn by `SkiaShapeDrawing.DrawCropped` (Skia: `SKCanvas.DrawBitmap(src, dest)`, shared with the group-picture path) / `ImageSharpRenderContext.GetProcessedImage` (`image.Mutate(_ => _.Crop(...))`) / `ImageCrop.Expand` + `IntersectClip` in `PdfPainter.PaintImage` (PDF — PDFsharp has no source-rectangle API, so the whole image is drawn enlarged and clipped back to the box). **`SkiaPainter.PaintImage` ignored `Crop` until 2026-08-12** — the engine-path painters were written from the drawing primitives up and Skia's never got the source-rectangle port its shape path already had, so on that backend alone every cropped picture drew as a full-bitmap stretch (business-plans/13's cover photo, `l="15077" t="1231" r="15076"`, was 79% of that page's error; reconstructing both candidates from the source JPEG scored Word/ImageSharp/PDF at 1.7/1.3/1.0 mean abs error against the cropped image and Skia at 0.5 against the *uncropped* one). Fixing it moved 16 DOCX scenarios by −0.443 aggregate and 9 decks by −0.504, with no page-count change and the other two backends untouched. Rotation and flip landed on that path 2026-08-19 (`SkiaPainter.PaintImage` transforms about the box centre, mirroring `PdfPainter`); until then Skia drew rotated inline images UPRIGHT while the other backends rotated. Padding crops (`ImageCrop.HasPadding`) bypass the raster source-rectangle fast paths — a source rect can't extend beyond the bitmap — and instead draw at `Expand`'s inset rectangle: Skia clips to the frame and draws the padded rect; ImageSharp composes the resized picture onto a transparent frame-sized canvas in `GetProcessedImage`; the PDF/HTML expand-and-clip paths handle negative fractions with no special casing (`Expand` returns a rectangle inside the box).
- **Export**: `HtmlExporter.AppendImageTag` wraps a cropped image in a hidden-overflow inline block the frame's size, with the full image inside offset by the cropped-away edges via `ImageCrop.Expand` — the browser clips exactly as the raster backends do.
- **Test**: `image_cropping/`, `PictureFillTests`

> **The crop SHAPE is read for an inline picture as for a floating one (2026-10-27).** `pic:spPr`'s geometry — an `a:prstGeom prst="ellipse"` or a custGeom — cuts the picture to that shape (`BlipReader.ReadPictureClip`, onto `Run.InlineImageClipToEllipse` / `InlineImageClipSubpaths` and through `LaidOutImage` to the `PlacedImage`, where every painter already clipped a floating picture by it; the HTML export gives the `<img>` or its crop box `border-radius: 50%` or a `clip-path` polygon). Until then only the floating path read it, and brochures/03's inline round photo on page 2 drew as a rectangle in every output.

> **The fill rectangle is the other half of a crop (2026-10-11, `PictureFillTests`).** `a:stretch/a:fillRect` says where the used part of the picture is stretched to, as insets from the box's own edges — positive inside the box, negative beyond it, which is how Word stores a picture zoomed inside a shape. `ReadCrop` folds it with `a:srcRect` into the one `ImageCrop`: along an axis the box shows the picture from `srcNear − fillNear / fillSpan × srcSpan`, where `fillSpan = 1 − fillNear − fillFar`. newsletters/03's banner photos (`l="-33058" r="-48258"`) reach a third of the box past its left edge and half past its right; read without the fold they were squeezed whole into the box, which was most of that scenario's error (four pages from 16–26 mean grey levels to 2.5–4.5), and brochures/04, brochures/08 and business-plans/10 carried the same.
>
> **A picture-filled shape paints as the picture cut to the shape.** `Fragmenter.ShapeImage` hands the fill's crop and the shape's own outline — its contours, or its ellipse — to the `PlacedImage`; until 2026-10-11 it passed neither, so brochures/04's brick wall, a triangle cut from a photo, painted as the whole photo over the text beside it. The Skia and ImageSharp painters also drew EVERY `PlacedImage` uncut — `ClipToEllipse` and `ClipSubpaths` had a reader in the PDF painter only, another orphan of the engine flip — so newsletters/13's arch and newsletters/08's cover photo were rectangles on both. Skia clips the canvas to the outline inside the picture's own turn and mirror (`SkiaPainter.ImageClip`); ImageSharp masks the processed bitmap's alpha with the outline (`ImageSharpRenderContext.GetClippedImage`), since its canvas clip rebases coordinates, and leaves a turned picture uncut as the PDF painter does. A band (header or footer) picture now carries its rotation, flip, crop and cut like a body picture's. Not modelled: `a:tile` fills, which Word repeats at the picture's natural size (brochures/04's brick wall, the wood grain in menus/07 and the two `inline_group_*` fixtures) and the engine stretches over the box.

> **Contributors**: Several existing scenarios that ship `a:srcRect` (cards/16, newsletters/14, business-plans/02, business-plans/03, brochures/06, wedding/02-10, labels/11, letters/13, brochures/02, cover-letters/12, newsletters/01) re-snapshot to the cropped output — most move closer to Word's reference, with `wedding/10` improving from 0.151 → 0.118 pixel-diff.


#### Image Rotation `DONE`

Rotating an image by a specified angle.

- **OOXML**: `wp:anchor` or `wp:inline` > `a:xfrm` with `rot` attribute (in 60,000ths of a degree)
- **Model**: `Run.InlineImageRotationDegrees`, `ImageElement.RotationDegrees`, `FloatingImageElement.RotationDegrees`
- **Parse**: `DocumentParser.ReadRotationDegrees()` converts `rot` (60,000ths of a degree) to degrees; applied in `TryParseInlineImageRun` and `ParseDrawingElements`
- **Render**: inline images rotate around their centre via `SKCanvas.RotateDegrees` (Skia) / `image.Mutate(_ => _.Rotate(...))` then recentre (ImageSharp) / `RotateAtTransform` in `PdfTextEngine.DrawImage` (PDF). Block-level images go through `PageRenderer.DrawBlockImage`, and anchored/floating images through `PdfPageRenderer.RenderFloatingImage`, applying the same rotation transform after crop and resize. `a:xfrm/@flipH`/`@flipV` mirror the picture around its centre inside the rotated frame on the same paths (Skia canvas scale, ImageSharp `FlipMode` pipeline steps, PDF scale transform). The HTML export emits the same transforms as CSS — `transform: rotate(..) scale(±1, ±1)` on the `<img>` (or on the crop wrapper), scale listed last since CSS applies the list right-to-left and DrawingML rotates the already-flipped picture; CSS transforms don't affect layout, which coincides with the un-rotated-footprint reservation below.
- **Test**: `image_rotation/`, `inline_group_rotation`, spec tests `ImageRotationTests`, `QuarterTurnedInlineTests`

> **A rotated INLINE picture is cut to its paragraph's band (2026-10-28), as an upright one is (Inline Images).** Word clips it vertically to the paragraph, from where its spacing before starts to where its spacing after ends, and lets the corners run past the margins sideways. `_probe_rotclip` (image_rotation/01's 45-degree 150 x 112.5pt picture in paragraphs spaced 0/0, 0/30 and 30/0) read bands of 112.8, 142.6 and 143.0pt off the PNG against the XPS baselines: the frame plus whichever spacing the paragraph had. The engine had drawn the whole diamond, over the line above it.

> **Contributors — every painter turns a drawing about the centre of its box.** Two did not until 2026-10-12: the ImageSharp painter drew a turned picture's bitmap from the box's top-left corner, where the rotation had grown it (letters/13's left banner was off the page, page distance 12.07 to 1.02), and the PDF painter drew a rotated preset shape unrotated (resumes/06's side strip). `RotatedDrawingPaintTests` holds all three painters to the same box.
>
> **An anchored drawing turned a quarter is ALIGNED by the box it is seen in, in modes 14 and 15 (Word 16, 2026-12-28, `WrapArea.BoxStaysUnturned`).** One turned into [45°, 135°) or [225°, 315°) and aligned to the page, a margin or the column stands with its seen frame there; in mode 12 its box unturned is aligned. Placed by an offset, the corner of the box unturned is at the offset in every mode.
>
> **A quarter turn swaps the line's box, in modes 14 and 15 (2026-12-15, `DocumentParser.QuarterTurned`, `QuarterTurnedInlineTests`).** Word never lays an inline drawing out on its turned bounding box. A picture, shape or group turned into [45°, 135°) or [225°, 315°) takes its height across the line and its width down, and is drawn at its own size centred in that box; any other turn keeps the drawing's own box. `_probe_inlinerot` (a 144x36pt rectangle, group or picture between "X" and "Y" in Arial 12, read off Word 16's XPS): 144pt of line and a 36pt-tall line at 0°, 30°, 44°, 136° and 200° (the 30° bounds are 142.7 x 103.2), 36pt and a 144pt line at 46°, 90°, 134° and 270°, and a 36x144pt drawing the other way round. Mode 14 swaps too; mode 12, and a document that declares no mode, never do. The swap is carried as effect edges, negative on the sides where the box is narrower than the drawing, so the line reserves the swapped box and the drawing keeps its middle. inline_group_rotation's Main Course group (126.9 x 130.1pt, turned 90°) had ended its row 3.2pt low, and every row under it with it.


#### Blip Color Effects (Duotone / Recolor) `DONE`

Color transformations applied to an embedded image at render time. Word templates frequently ship a grayscale or two-tone source PNG and re-color it via a `<a:duotone>` effect so the decoration picks up the document's theme accent. Other blip effects include `a:biLevel`, `a:grayscl`, `a:lum`, `a:alphaModFix`, and `a:clrChange`.

- **OOXML**: `a:blip` children inside `a:blipFill`: `a:duotone` (pair of colors — typically `a:prstClr`/`a:srgbClr`/`a:schemeClr` possibly with `a:tint`, `a:shade`, `a:lumMod`, `a:lumOff`, `a:satMod`), `a:biLevel`, `a:grayscl`, `a:lum`, `a:alphaModFix`, `a:clrChange`
- **Spec**: [Blip Fill (ECMA-376 §20.1.8.13)](https://c-rex.net/samples/ooxml/e1/Part4/OOXML_P4_DOCX_blipFill_topic_ID0EDIAB.html)
- **Model**: `ImageElement.Recolor` (`FloatingImageElement.Recolor`, `Run.InlineImageRecolor`, and for the picture that fills a shape `FloatingShapeElement.ImageRecolor` and `GroupShape.ImageRecolor`) is an `ImageRecolor`: the blip's effects as an ordered list of `ImageRecolorStep`s, each an `ImageColorChange`, an `ImageBlackAndWhite` or an `ImageColorMatrix`, and null when it has none, so a plain picture keeps every painter's untouched fast path. The layout tree carries the same value on `LaidOutImage`/`PlacedImage`. Transparency is separate and orthogonal: `ImageElement.Opacity` (and `FloatingImageElement`/`Run`/`FloatingShapeElement`/`GroupShape`'s equivalents), 1 when absent. Presence still flagged on `Features.HasDuotoneEffects`.
- **Parse**: `BlipReader.ReadRecolor` reads every colour effect of the `a:blip`, in document order. A colour is an `a:srgbClr`, `a:schemeClr`, `a:sysClr` or `a:prstClr` with its transforms and its `a:alpha`; one of a duotone's that cannot be read keeps its position, and that end of the ramp is black or white. `ReadBlipOpacity` reads `a:alphaModFix` apart, `@amt` as a percentage in thousandths (`50000` = 50%): a picture may declare a colour transform AND a transparency. Both go to inline `ImageElement`s, anchored `FloatingImageElement`s and the inline-image RUN path (`TryParseInlineImageRun`; brochures/03's greyscale circle photo is an inline pic in a table).
- **Render**: `ImageRecolor` is the one recipe all outputs transform from, by one of two ways. A recolour that is only matrices is stated as rows per output channel (weights on the source R/G/B plus a constant, in 0-1 sRGB) rather than a flat matrix, because the backends disagree on layout: Skia's colour matrix is row-major over output channels and ImageSharp's `ColorMatrix` is its transpose. Skia hangs `SkiaImageEffects.Filter` on the draw paint (no decode, no re-encode); ImageSharp applies `ImageSharpImageEffects.ColorMatrixFor` as one more step in `GetProcessedImage`'s decode pipeline; the PDF backend, which embeds encoded bytes and has no pixel pipeline, bakes the transform in through `IImageEffects` located reflectively by `ImageEffectsFactory` (with no raster backend deployed the picture embeds its original colours); the HTML export emits an SVG `feColorMatrix` per matrix and references them as `filter: url(#morph-recolor-N)`, since CSS has no duotone. A recolour with a colour change or black and white in it (`ImageRecolor.NeedsPixels`) is no filter: `ImageRecolor.Apply` works all its steps out on the decoded pixels, in one pass, before anything scales the picture. Skia keeps the recoloured bitmap beside the plain one (`SkiaRenderContext.GetBitmap`), ImageSharp does it as the picture is decoded for `GetProcessedImage`'s cache (which the pages' SVG draws from too), and the PDF and the HTML export embed the PNG that `IImageEffects.Bake` makes, one for each picture and recolour however often it is drawn. The HTML export needs a raster backend deployed for that too, and writes the picture as it is stored without one. Transparency uses each backend's native alpha instead of the colour matrix's alpha row (Skia's paint alpha, ImageSharp's `Opacity` processor, CSS `opacity`), so none of them has to know whether its filter sees premultiplied data; the PDF backend bakes it in with the recolour.
- **Test**: `ImageRecolorTests`, `BlipRecolorTests`, `PictureRecolorPaintTests`, `PictureFillRecolorTests`

> **AI**: Greyscale, duotone and washout are each one affine map per channel. Duotone puts luminance on the two-colour ramp (`out_c = dark_c + L·(light_c − dark_c)`), greyscale is that ramp from black to white, and `a:lum` is a slope about the middle of each channel and an offset. An unresolved dark end falls back to black and light end to white, so the Recolor-gallery `(darkColor, white)` form is what a single resolved colour produces; letters/02's frame pairs `prstClr black` with a tinted accent, so neither end can be assumed (treating the first RESOLVABLE colour as the dark end painted that frame with its highlight colour). Greyscale remains the fallback when neither resolves.
>
> **Set Transparent Color (`a:clrChange`), measured 2026-12-24.** Word 16 (the pictures it stores in its XPS) and PowerPoint 16 (its slides) agree on a picture whose cells step a colour a level at a time. By default (`useA`) a pixel is replaced where each channel, alpha too, is within ONE level of `clrFrom`: 199 to 201 of 200, not 198 or 202, and alpha 254 but not 253 of an opaque colour. The two are compared multiplied by their alpha, which shows with a half-clear `clrFrom` (red 199 to 202 of 200 at alpha 128). The pixel becomes `clrTo` whole, its alpha too: the command writes the same colour at alpha 0, an opaque `clrTo` is painted opaque, and one of 50% is half clear. `useA="0"` leaves alpha out: the very colour only, whatever its alpha, takes `clrTo`'s colour and keeps its own alpha, so the same colour at alpha 0 changes nothing. Office holds a picture's colours multiplied by their alpha, in whole levels, and reads 199 back for 200 at alpha 128, so a translucent pixel is found only at the alphas that give its colour back (`PixelAlpha.Held`).
>
> **Black and white (`a:biLevel`), measured 2026-12-24.** White where the luminance reaches `thresh` rounded to a whole level (128 at 50%, 191 at 75%), black below, the alpha kept and not counted. The luminance is 0.2125/0.7154/0.0721 of the sRGB levels: 32,768 random colours at each of 25, 33, 50, 62.5 and 75% come out as Office's but for 0, 0, 2, 0 and 1 of them, where 0.2126/0.7152/0.0722 misses 2 to 4 and Rec. 601's weights 1,600 to 2,100.
>
> **Brightness and contrast (`a:lum`), measured 2026-12-24.** `slope × (c − 0.5) + 0.5 + bright × (1 + slope) / 2` in each channel, where the slope is `1 + contrast` for a contrast below 0 and `1 / (1 − contrast)` for one above: Word 16's grey ramps for 18 pairs of the two come out to a level everywhere. Word's Washout (bright 70%, contrast −70%) is so `0.3 × c + 0.805`, black at 205; it was drawn as `0.85 × c + 0.25`, black at 64, and a negative brightness or a contrast alone was dropped. No corpus blip has one.
>
> **Office's order is its own, not the blip's.** Colour changes come first, on the picture's own colours and one after another, then black and white, then the matrices in document order, clamped between them (sixteen pairs, each written both ways round). All of it is done to the picture's own pixels before it is scaled: 1,600 columns of the key and blue, with the key made green, print a tenth of the size as 007F80 in both, and a black and white picture shrunk prints its greys.
>
> **Rec. 709 luminance (0.2126/0.7152/0.0722), not 601.** The deleted production renderers disagreed with each other here — Skia used BT.601 while ImageSharp inherited 709 from its own `Grayscale()` — and 709 is the one that measures right: on brochures/02 at 150 DPI the mean over saturated pixels lands within 1 unit per channel of Word's own render on both pages, and the same luminance step feeds the duotone ramp, so a wrong coefficient would show up there first.
>
> This was dead code between the 2026-08 engine flip and 2026-08-29: the effect was parsed and modelled but `PlacedImage` had no field for it, so every `GetProcessedImage` call passed `None` and Skia and PDF had no consumer at all. Restoring it moved all five affected corpus scenarios (brochures/02, brochures/03, letters/01, letters/02, newsletters/01) — mean ErrorMetric −0.0290 over the 16 changed page/backend pairs, every one an improvement, letters/01 by −0.108.
>
> **Transparency lives on SHAPE FILLS, not pictures** (measured 2026-08-29). brochures/08 is the corpus's only `a:alphaModFix`, and all five of its blips sit under `wps:spPr/a:blipFill` rather than `pic:pic` — greyscale sources drawn at 50% over a navy panel, which reads as a navy duotone and was recorded as one for a year. Plumbing the opacity through the picture carriers alone changed nothing: the photos travel `FloatingShapeElement.ImageData`, so the read is in `ShapeParser` and the carry is `FloatingShapeElement.ImageOpacity`. Landing it took its two pages from a whole-page mean of (201.8, 168.2, 145.3) against Word's (184.2, 154.2, 134.7) to (185.4, 155.3, 136.0), with the worst photo tile going from 65.9 mean absolute difference to 0.3.
>
> **A shape's picture fill takes the colour effects too (2026-12-25).** Word 16, PowerPoint 16 and Excel 16 draw duotone, greyscale, washout, black and white, a colour made transparent, and that with a duotone, on a picture that fills a shape as they do on a picture, stretched or tiled (measured 2026-12-24 on the same probe pictures, no corpus document has one). So does Morph, with text in the shape or none, wherever it stands: alone or in a group, behind the text or over it, in the line, on a slide, in a slide's table or its cells, and on a sheet. A shape fill reaches the HTML export as an SVG `<image>` inside the shape's `<svg>` (`WriteShape`), not as an `<img>`, so its transparency is an `opacity` attribute there rather than the CSS `opacity` a picture gets, and its recolour a `filter` on the `<image>`.


#### Soft Edges & Blur `DONE`

A picture or a shape that fades out towards its edges, or is blurred as a whole.

- **OOXML**: `a:softEdge@rad` and `a:blur@rad`/`@grow` in the `a:effectLst` of the `pic:spPr`, `wps:spPr`, `p:spPr` or `xdr:spPr`, a slide's placeholder taking its layout's (radii in EMU)
- **Model**: `ImageSoftening` (`FloatingImageElement.Softening`, `ImageElement.Softening`, `Run.InlineImageSoftening`, `FloatingShapeElement.Softening`, `FloatingTextBoxElement.Softening`), null for one with neither; `LaidOutImage`/`PlacedImage` carry it to the painters, and a shape with one is placed whole, as a `PlacedImage` whose `Shape` it is
- **Parse**: `BlipReader.ReadSoftening`. A radius of 0 is none: dappled and savon write one
- **Render**: `SoftPictures`, the one place all outputs draw it from. The raster backend draws the picture with its crop, outline, line and recolour, or the shape with its fill and its line, into pixels of its own (`IImageEffects.Draw`), `PixelSoftening` cuts the edge back and blurs, and the painter draws the PNG of that as a plain picture, turned and mirrored about the same middle. One picture is drawn once however often it is used. Skia, ImageSharp and the pages' SVG draw it at 192 dpi or their own resolution if that is finer; the PDF, which finds a raster backend through `ImageEffectsFactory`, and the HTML export embed it at 150. A picture so large that this makes more than 9 million pixels is drawn at a lower resolution
- **Test**: `PictureSofteningTests`, `ShapeSofteningTests`, `SheetPictureTests`; powerpoint/luminous's first slide

> **What Office draws, measured 2026-12-24.** Word 16 prints a softened picture or shape to its XPS and its PDF as one 120-dpi bitmap with its line and its turn in it; the numbers are read off those, and PowerPoint 16's slides and the bitmaps Excel 16 saves to a web page agree.
>
> - **A soft edge** cuts the shape back by a disc of nine tenths of the radius and blurs what is left by a bell curve whose deviation is a third of it, so the picture is half clear 0.9 of the radius inside its edge and never leaves its box (18 radii of 1 to 75pt). Office cuts by a whole number of pixels, so its fade sits up to half a pixel from this one's; at 5, 10 and 12pt, where nothing is rounded, the two are within 5 levels in 255 everywhere.
> - **The colours are not blurred, and the picture's own alpha is not either**: the fade multiplies it. A half clear picture fades as an opaque one does, and a step from 255 to 96 inside a picture stays sharp.
> - **A hole in the picture is an edge too**, where its alpha falls under 2: it grows by the same fade. One made by `a:clrChange` counts.
> - **The line belongs to the shape**, so the fade starts from the line's outer edge.
> - **A blur** is the same bell curve, a third of the radius, over the colours multiplied by their alpha. It spreads out of the box, half clear at the picture's own edge; with `grow="0"` it is cut there. With both, the edge is softened and then blurred.
>
> - **A shape's fill and its line are softened together**, as one drawing, whatever fills it: 21 shapes of 240 by 180pt filled with a colour, half clear or not, a gradient that turns with the shape and one that does not, a picture, or nothing, in seven outlines, with lines of 6 to 24pt, upright and turned 30 degrees. A line alone fades from its outer edge and from its inner one. **Its text stays sharp**, and a shape of text alone has nothing to soften.
>
> Three things are left out. Across a sharp step down to an alpha of about 20 or less that is not 0, Office fades both sides as if each ended there. A blur with `grow="0"` on a turned shape is cut at the turned box, where this one is cut at the upright box around it. And a soft edge under a point wide is not seen at all on the turned strip of powerpoint/archive's twelfth slide (0.5pt), which fades over about a pixel here.
>
> A shape, a text box or a picture in the line of text, alone or in a group, is softened as a floating one is (Word 16's XPS and PDF of 16 such drawings, 2026-12-25).


#### Image Adjustments & Artistic Effects `DONE`

Office 2010's "Corrections", "Color", "Artistic Effects" and "Remove Background" (`a14:imgProps`). There is nothing to draw: Office stores the picture as it looks with the effect as the blip, and the original as an HD Photo layer (`a14:imgLayer`) for the pane that edits it.

- **OOXML**: `a14:imgProps`, `a14:imgLayer`, `a14:imgEffect` and what it holds: `a14:brightnessContrast`, `a14:colorTemperature`, `a14:saturation`, `a14:sharpenSoften`, `a14:backgroundRemoval` and the artistic filters (`a14:artisticBlur`, `a14:artisticPencilSketch`, `a14:artisticGlowEdges`, `a14:artisticPaintStrokes` and the rest)
- **Render**: the blip as it is stored

> **Measured 2026-12-24.** One picture, plain and under each of a blur, a pencil sketch, glow edges, paint strokes, full softening, brightness 60%, saturation 0, a colour temperature of 11200 and a removed background, none of them carried out in the stored blip: Word 16's XPS holds the blip byte for byte in every case, and PowerPoint 16 draws all ten slides alike to the pixel.


#### Percentage-Sized & Percentage-Positioned Floating Drawings `DONE`

Image / shape sizes *and* offsets specified as a percentage of the page or margin rather than fixed EMU values. Morph reads `wp14:pctWidth`/`pctHeight` for sizing and `wp14:pctPosHOffset`/`pctPosVOffset` for positioning (both stored ×1000 of the percentage; e.g. 50000 = 50%) and the `relativeFrom` axis on the parent `wp14:sizeRelH`/`sizeRelV` or `wp:positionH`/`wp:positionV`, then multiplies the resolved reference (page width/height for `relativeFrom="page"`, content-area width/height otherwise) at render time. Word's `leftMargin`/`rightMargin`/`topMargin`/`bottomMargin`/`insideMargin`/`outsideMargin` variants all collapse to the content area — mirror-margin layouts aren't yet honoured. Word writes `<wp14:pctWidth>0</wp14:pctWidth>` as a placeholder when the explicit EMU value is authoritative; the parser collapses zero to null so the fallback stays in effect. `wp:positionH`/`wp:positionV` may be wrapped in `mc:AlternateContent` (typical layout: a `wp14:pctPosHOffset` Choice with a `wp:posOffset` Fallback for legacy consumers); the parser unwraps the `mc:Choice` when it requires `wp14`, otherwise falls back to `mc:Fallback`. A header's or footer's float takes its percentage offset the same way (`Fragmenter.ResolveBandImages`): until 2026-10-30 the band placement read the EMU offset alone, so the fold guides of `cards/01`, `cards/07` and `wedding/03` — 0.5pt rules at half the page each way, a header's page-anchored `prst="line"` connectors — were drawn along the page's left and top edges rather than across its middle, where Word draws them.

- **OOXML**: `wp14:sizeRelH`, `wp14:sizeRelV` containing `wp14:pctWidth`, `wp14:pctHeight`; `wp14:pctPosHOffset` / `wp14:pctPosVOffset` inside `wp:positionH` / `wp:positionV` (value × 1000)
- **Spec**: [SizeRelativeHorizontally](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.office2010.word.drawing.relativewidth)
- **Model**: `FloatingImageElement.WidthPercent`/`HeightPercent` (with `SizeRelativeFrom` Page or Margin) and `HorizontalPositionPercent`/`VerticalPositionPercent`; same fields on `FloatingShapeElement`, `FloatingTextBoxElement`, `FloatingWordArtElement`
- **Parse**: `OpenXmlExtensions.ParsePositioning` reads `wp14:sizeRelH`/`sizeRelV` siblings of `wp:anchor` and the `wp14:pctPosHOffset`/`pctPosVOffset` children of `wp:positionH`/`wp:positionV`, transparently descending into `mc:AlternateContent` when the position elements are wrapped. Values flow through `AnchorPositioning` to all four floating element kinds. Grouped sub-shapes intentionally don't propagate the anchor's percentage *sizing* — they're already sized by the group's EMU transform, so applying it again would double-scale; positioning percentages do propagate so the group anchor itself stays placed correctly.
- **Render**: `FloatingPosition.ResolveEffectiveSize` resolves percent sizes; `FloatingPosition.ResolveX`/`ResolveY` (and the shape-anchor `ResolveShapeX`/`ResolveShapeY`) honour percent positions when supplied, multiplying the fraction by the page or content-area reference based on the anchor.
- **Test**: `PercentageSizingTests`, `PercentagePositioningTests`, `RelativeSizeTests`

> **A relative size replaces the extent, for every reader (2026-10-11, `_probe_pctsize2`, `RelativeSizeTests`).** Word sizes a percentage-sized anchor from the page it lands on; the `wp:extent` beside it is only what that came to on the page the file was last saved for. The layout engine read the extent and nothing else — the percentage fields were an engine-flip orphan, consumed by the HTML exporter alone — so a Letter-size sidebar declared 100% of the page's height stopped 50pt short of an A4 page's foot (cover-letters/09, resumes/04), menus/09's 93%-wide chalkboard ran 9pt narrow and newsletters/08's cover group 7pt tall. `OpenXmlExtensions.FoldRelativeSizes` now writes the resolved size into the anchor's extent before the part is parsed (body anchors against the page of the section they stand in, header and footer anchors against the first section's), so every size reader and every group's child scale takes it. The probe drew ten rectangles, each declared 72x36pt, on a Letter page with margins left 90, right 54, top 108, bottom 72:
>
> | `relativeFrom` | Declared | Word drew |
> | --- | --- | --- |
> | `page` | 50% wide | 306pt |
> | `margin` | 50% wide | 234pt (the text area) |
> | `leftMargin` / `rightMargin` | 100% wide | 90pt / 54pt |
> | `insideMargin` / `outsideMargin` | 100% wide | 54pt / 90pt — the RIGHT and left margins on that first page |
> | `page` | 10% tall | 79.2pt |
> | `margin` | 10% tall | 61.2pt |
> | `topMargin` / `bottomMargin` | 50% tall | 54pt / 36pt |
> | `insideMargin` / `outsideMargin` | 50% tall | 54pt both — half the TOP margin |
>
> A percentage of zero is Word's placeholder for "not sized relatively" and leaves the extent alone. Where the percentage is a rounded restatement of the extent (72.7% of a 612pt page against a 444.24pt extent) the fold moves a drawing by under a point.


### 6.2 Shapes & Drawings


#### Floating Shapes (Solid Fill) `DONE`

Positioned shapes with solid color fill, typically used as background decorations. The
cross-cutting pipeline — parse-path authority, nested-transform composition, z-order
and the attempted-and-reverted decision log — is documented in
[floating-art-pipeline.md](floating-art-pipeline.md).

- **OOXML**: `wps:wsp` within `wp:anchor` with `a:solidFill` — or `a:grpFill`, which defers to the nearest ancestor group's fill (`WordShapeFill.Group` walks the grpSp/wgp chain, looking through fill-less wrapper groups; labels/07's collage clusters inherit their group's accent colour this way). Nothing of a group is cut at its frame: Word 16 draws a member that reaches out of it whole, whatever it is (2026-12-28)
- **Model**: `FloatingShapeElement` with `FillColorHex` (and `RotationDegrees`, applied about the shape's centre)
- **Parse**: `ShapeParser.cs`; group children also via `DocumentParser.ParseAllShapesFromDrawing` → `ParseSolidFillShape` (authoritative for cell-anchored groups). Nested `wpg:grpSp` transforms compose through `AccumulatedTransform.Of` as a full affine — each group's `a:xfrm/@rot` rotates about its own centre and composes with the child's `@rot` (labels/14's 270° wave sub-groups, cards/09's ±45° cancelling pairs), with `MapRectangle` swapping which outer scale hits which child axis under 90°-family rotations. Group `@flipH`/`@flipV` compose into the same affine for shape and picture geometry (cards/03's streamer group is flipH'd; a text box is placed by the mirrored transform too, its text upright under a `flipH` and turned half round under a `flipV` — see `floating-art-pipeline.md`). A group's children — across all three parse sweeps (ShapeParser shapes, pictures, walk text boxes/fills) — re-interleave into the group's DOCUMENT order via per-element source tracking (`childSources` → `GroupDrawables` ordinal), reproducing Word's back-to-front child painting; every walk emission carries the anchor's `relativeHeight` so the batch z-sort keeps same-anchor children together.

> **Contributors**: All three backends paint the fill (rectangle, ellipse, or custom path) and then stroke the shape's `a:ln` outline (`LineColorHex`/`LineWidthPoints`/`LineAlpha`, colour+width falling back independently to the theme style `wps:style/a:lnRef` names) — BOTH parse paths emit the stroke, for filled, image-filled and outline-only (`a:noFill` + visible `a:ln`) shapes alike; behind-text shapes are pre-scanned and rendered at page start before content. Skia/ImageSharp via `RenderBackgroundShape`; the PDF backend via `PdfPageRenderer.RenderBackgroundShape` using `XGraphics` fills. Line connectors (`prstGeom prst="line"`, parsed by `ParseLineShape`) additionally support preset DASH patterns (`FloatingShapeElement.LineDashPattern`, alternating on/off lengths in multiples of the line width per ECMA-376 ST_PresetLineDashVal — Skia `SKPathEffect.CreateDash`, ImageSharp `PatternPen`, PDF `XPen.DashPattern`) and quarter-turn rotations (90°/270° transpose the box about its centre, 180° is a no-op; oblique angles still bail — the rect-stroke path can't draw a diagonal). `labels/03`'s tear lines are 90°-rotated sysDot connectors.


> **Contributors — a line runs corner to corner, and an oval end is a disc (2026-11-28).** A `prst="line"` or `straightConnector1` shape whose box has both extents is one segment from corner to corner, flips choosing the corners (`ParseLineShape` gives it an open `Subpaths` segment): it had been stroked as its box, so wedding/04's spine, 1.6pt wide and 914pt tall, drew as two rules 1.6pt apart where Word draws one leaning across the box. An `a:headEnd` / `a:tailEnd` of type `oval` is a disc of the line's colour on the end point, DrawingML's sm / med / lg making it 2 / 3 / 5 line widths across (`w`) and along (`len`), the box grown to hold it: wedding/04's 2pt section rules end in Word's 6pt dots. The other end types (arrows, stealth, diamond) are not drawn yet; no corpus line uses one. `LineShapeTests`.

> **Contributors — a shape that is only a line, or has only its style's fill (2026-12-24).** Word 16 draws an anchored shape in front of the text whose own properties name no fill: the line round it, and the fill its `wps:style/a:fillRef` names. Morph drew one behind the text alone, and left one in front of it out. A `fillRef` or `lnRef` of `idx` 0 is no fill or no line whatever colour it carries, where Morph filled such a shape with that colour. An index of 2 or 3 is a gradient of the theme's (Office's own theme), here as in Word. No corpus page has such a shape. `WordShapeStyleTests`.

> **Contributors — dashes (Word 16, XPS-read 2026-12-28; `LineDashReader`, `LineDashTests`).** One reader gives every outline of a Word document, a slide and a sheet its dashes, as on and off lengths in multiples of the line's width.
>
> - `a:custDash` is read: stops of 300% and 100%, then 100% and 200% are 3 1 1 2.
> - Under `cap="rnd"` a dash's round ends are within its length, so what is stroked is a line's width shorter and the gap as much longer: a `dash` of 4 3 is 3 4, and a `sysDot` of 1 1 is 0 2, dots that touch. `cap="sq"` is for the line's two ends alone, and a dash stays flat; Morph leaves the two ends of a dashed line flat as well.
> - The dashes of a rectangle start from its top left corner and go clockwise, those of an ellipse from its left, and both are mirrored with the shape. Round a picture they start from the topmost corner of the line, the leftmost of two, and those of an ellipse from its top.
>
> ImageSharp and the PDF leave a notch at the first corner of a dashed outline that closes, where Word joins its last dash to its first.
>
> **Contributors — how a line goes round its corners (2026-12-28).** `StrokeJoinReader` reads it and `StrokeJoin` holds it, on every outline of the model. Probed with 32 shapes under 16pt lines in Word 16 and PowerPoint 16, and in Excel 16 on those of them it saves to a web page; the three agree throughout.
>
> - The line's own `a:round`, `a:bevel` or `a:miter` comes first, then that of the theme line its `a:lnRef` names (`ThemeColors.LineStyleJoins`; index 0 is none), and a line with neither is round. A document with no theme has Word's own, whose three line styles are mitred.
> - An `a:miter` with no `lim` has a limit of 8. Past its limit a corner is a bevel, as PowerPoint draws it; Word's XPS squares the point off where the limit is reached, which Morph does not follow.
> - 31 presets, most of the stars and block arrows among them, have their corners drawn out to a point where another shape's would be round, even under `a:round`. A bevel is a bevel on these too. Every preset was drawn without a join and with each of the three in both programs.
> - Text boxes, pictures, groups, connectors, dashed lines, slides' shapes and sheets' follow the same rules. The lines of a chart that name no join are round whatever the theme says, and no preset counts there. The line round letters is bevelled where it names none (Text Outline, WordArt).
> - A VML rectangle, text box or shape of a `v:shapetype` is mitred whatever `v:stroke/@joinstyle` says, and VML WordArt is joined as it says, round where it says nothing.
>
> Each painter hands the join to its own library (`SkiaShapeDrawing.Join`, `ImageSharpShapeDrawing.Pen`, `PdfShapeDrawing.Joined`), and SVG and HTML write `stroke-linejoin` and `stroke-miterlimit` where SVG's own default says otherwise (`StrokeJoin.SvgAttributes`). A text box's frame in HTML is a CSS border, whose corners are rounded by half its width or cut by `corner-shape: bevel`. Until 2026-12-28 no join was read, and every corner was a mitre, or a bevel in ImageSharp. A shape with no height or no width is stroked as the line it is (`FloatingShapeElement.Stroked`), so that no join is drawn round its ends. `LineJoinTests`, `line_joins/`.

#### Floating Shapes (Image Fill) `DONE`

Positioned shapes with an image texture fill — including Word's "fill a shape with a picture" (a circle-cropped profile photo is an ellipse `wps:wsp` whose fill is the photo).

> **A tiled fill repeats the picture at its own size (2026-10-11).** `a:blipFill/a:tile` parses to an `ImageTile` (`BlipReader.ReadTile`): the picture's pixels at the resolution the fill names (`@dpi`) or, when that is absent or zero, the one the file's own header declares (`ImageHeader`, which reads PNG, JPEG, GIF and BMP headers with no decoder; 96 dpi when none is declared), scaled by `sx`/`sy`, aligned by `algn` and shifted by `tx`/`ty`. `PlacedImage.Tile` carries it and each painter repeats the picture under the clip already set for the shape: Skia as one shader fill, ImageSharp composed into a box-sized picture whose tiles are each resized to the whole pixels between their own edges, PDF tile by tile. `brochures/04`'s brick wall (a 500 × 334pt photo across a 794 × 256pt triangle) and the wood grain of `menus/07`, `inline_group_crop` and `inline_group_rotation` had been one picture stretched over the box. A tiled fill on a shape in a line of text, alone or in a group, is drawn the same way (Inline Shape Groups). The tile's `flip` is not read, and the HTML export still stretches.

> **The shape's line, and a header's picture (2026-12-24).** The line of a shape filled with a picture lies on its outline as any shape's does, half of it over the picture (Word 16, PowerPoint 16 and Excel 16, lines of 6 and 12pt round a box, an ellipse and a freeform). Word shapes had theirs in the HTML export alone; `Fragmenter.ShapeItems` places it over the picture, in the body, in a cell and in a header or footer, and the arch of `newsletters/13` and the page-wide picture of `menus/08` have their edges (a mean of 75 and 59 levels off Word there, now 10 and 26). The picture of a shape in a header or footer is read from that part, where it was looked for among the body's and not found. `PictureFilledShapeTests`.

- **OOXML**: `wps:wsp` with `a:blipFill` in `wps:spPr`
- **Model**: `FloatingShapeElement` with `ImageData`, `ImageContentType`
- **Parse**: `ShapeParser.ExtractBlipFillImage` (the behindDoc sweep), and `DocumentParser.ParseSolidFillShape` (the composed-transform walk) — the walk path is what reaches blip fills inside walk-owned groups (cell-anchored, non-identity nesting) and FRONT-of-text anchored standalones, which enter the group branch via `hasAnchoredBlipShape` (see `docs/floating-art-pipeline.md`)
- **Render**: all three backends clip the picture to the shape's geometry when one is declared — ellipse preset (page-space, unrotated only) or contours (all three since 2026-10-11). Contours come from `a:custGeom` or, for image fills only, from `PresetShapeGeometry.TryBuild` (`newsletters/13`'s arch-top photo is a `round2SameRect`). Front-of-text floating shapes render whatever their fill — solid front shapes draw at flow order over the content painted so far, with the same page-advance as behind-text ones (see `floating-art-pipeline.md`)
- **Test**: `cover-letters/09` (inline standalone ellipse — see Inline Shape Groups), `newsletters/08` (front-anchored blip-filled freeform cover photo), `newsletters/12`, `letters/11` + `resumes/10` (front-anchored solid shapes)


#### Floating Text Boxes `DONE`

Text containers with optional background, outline, shape geometry and rotation: floating, in a line of text, or in a group of either kind.

- **OOXML**: `wps:wsp` with `wps:txbx` content
- **Model**: `FloatingTextBoxElement` with content, rotation, background color, `a:ln` outline (`LineColorHex`/`LineWidthPoints`) and `Subpaths` (the shape's `a:custGeom` or built preset — roundRect/stadium label chrome, plaque frames)
- **Vertical anchor**: `wps:bodyPr/@anchor` (`ctr`, `b`) stands the text in the middle or at the foot of the box, through the same `LayoutCellContent` alignment a table cell uses (`FloatingTextBoxElement.VerticalAlignment`, `ShapeParser.TextAnchor`, 2026-11-01). A slide's shape takes the anchor its layout or master placeholder gives it when it states none (`SlidePlaceholders.ResolveTextAnchor`), and a sheet's labelled shape reads it as well. An ellipse box draws its fill and frame as an ellipse (`ShapeParser.TextBoxOutline`), where it had drawn its rectangle.
- **One paragraph or many (issue #199, 2026-11-02; one paragraph 2026-12-24)**: an anchored `wps:wsp` in no group, its text not warped, is a text box however little it holds (`ParseTextBox`). `ParseWordArt` used to claim it first and draw all of its text as one line, shrunk to fit, in its first run's look and with no fill, frame, insets or wrapping round it; from issue #199 on it kept only a box of one paragraph. Each paragraph of its `w:txbxContent` is laid out with its own indent, size and wrap inside the `wps:bodyPr` insets (`FloatingTextBoxElement.Insets`, applied by `Fragmenter.LayoutTextBoxContent` in the body and in headers and footers). `MultiParagraphTextBoxLayoutTests`, `OneParagraphTextBoxTests`
- **Where a box's text stands (Word-probed 2026-12-24)**: inside its insets, inside half its line (3pt in under a 6pt frame, 6pt under a 12pt one; the width counts where the line is `a:noFill` or names no colour, and a style's where the shape states none), and inside the rectangle its preset sets aside for text (`ShapeParser.TextInsets`: an ellipse's text 44pt in on a 300pt box, a triangle's in its lower half; thirteen presets, each within a pixel of Word). A box with `wrap="none"` is as wide as its longest line from the left edge it was given, whatever width the file states (`FloatingTextBoxElement.NoWrap`, `TextBoxSize`; `max-content` in HTML).
- **The colour of a box's text (Word-probed 2026-12-24)**: text of no colour, or of `auto`, takes the one the shape's style names (`wps:style/a:fontRef`, white in the shapes Word inserts), and with no style white on a solid fill Word counts as dark (`3A3A3A` is, `3C3C3C` is not, by the rule of dark shading) however transparent. That reaches the text of a table in the box. A colour of its run, its style or the document defaults wins (`DocumentParser.ParseBoxContent`).
- **Page numbers (2026-12-24)**: `PAGE`, `NUMPAGES`, `SECTIONPAGES` and `PAGEREF` in a box read its page, as Word prints them: a box in the body, in a cell, in a table in a box, in a line, in a frame, in a header or footer, in a group or in VML, and warped text (`WordArtElement.FieldParagraph`). They had kept the number the file was saved with, a header's box the same one on every page. The layout sets a copy of whatever holds a field with the number read (`Fragmenter.Flow.MapPageFields`), and what hangs from such a paragraph finds it by the paragraph as parsed (`ParagraphElement.Parsed`). A slide's number is the one its file holds, since a deck can start anywhere (`p:presentation/@firstSlideNum`). `TextBoxPageNumberTests`; `ElementCopyTests` hold each copy to every property.
- **In a group (Word-probed 2026-12-24)**: a group's box sets its text as one alone does, by its insets (7.2pt and 3.6pt by default), its line, its geometry and its anchor; it had laid out on the box's edge. Nothing of it scales with the group: insets, line and text keep their sizes in a group drawn at half its size, and it is painted at its place among the group's shapes. `GroupTextBoxTests`
- **In a line of text (Word-probed 2026-12-24)**: a box in the line (`wp:inline`) stands there as a picture does. Its foot is on the baseline, the line grows by it, takes room for its `wp:effectExtent` and breaks on either side of it; its paragraphs, lists and tables are set in it as in any box. It had been one centred line of its text in one look, on a line of its own, and was left out of headers and footers. `DocumentParser.ParseInlineTextBoxRun` makes it a run (`Run.InlineShapeGroup`, whose `Members` hold the box; Inline Shape Groups).
  - Its size is the drawing's `wp:extent`, and `wp:inline/@distT` and the rest are ignored. `w:position` raises it with its run.
  - One turned a quarter takes the room it is seen to take, and one turned 30° that of the box unturned. In mode 12 every one takes that of the box unturned.
  - In modes 14 and 15 it is drawn inside its effect edges, and in mode 12 its frame is drawn the left and top edges further in again and its text is not: for edges of 12pt and 18pt the frame stood at 109.9 and 119.5, against 97.9 and 101.5 in mode 15, where the text was in both.
  - A box wider than the text area has a line to itself and runs past the margin; one with no room left on the page takes its line to the next.
  - Markdown and plain text write a box's text after the line it stands in, and HTML draws it in the line. The editor opens the paragraphs in it, as in any box (`SourceIndex`, `EditMap`). `InlineTextBoxTests`
- **Fitted to its text (Word-probed 2026-12-24)**: a box with `a:spAutoFit` is as deep as its text, whatever size the file states (`TextBoxSize`). That is its lines, the space before the first and after the last, the insets and the whole width of its line: two lines of 10pt Arial came to 30.2pt declared 14pt or 100, 42.2 under a 12pt line, and an empty paragraph to 18.7. The room its geometry sets aside for text counts once, at the size stated (an ellipse stated 200 by 100pt came to 59.5). Text is wrapped round the size it comes to.
  - Placed by an offset it keeps its top left corner, whichever way its text is anchored. Aligned to the page, its margins or a margin's strip, it is aligned at the size its text gives it: on the margin's foot at 689.8 to 720, in the middle at 380.9 to 411.1.
  - With its text running up or down, its width follows its lines. Turned nearer a quarter round than upright, it is placed by the box as it is seen.
  - In a floating group it keeps its corner in the group and moves nothing beside it, but the group is placed by what it comes to: its box is the one about all its members, drawn or not, at the sizes they are drawn at, the corner of that box stands at the anchor's offset, that box is aligned, and text is wrapped round it. A turned group has the box in its own axes and turns about that box's middle (Word 16, 2026-12-28; `FloatingGroup`, `GroupPlace`, `TextBoxSize.Place`, `FloatingGroupTests`).
  - In a line of text, the line takes the room it comes to; for a group in the line, that of the box about its members. `FittedTextBoxTests`
  - Turned a quarter and placed by an offset, it keeps the top left corner its stated box is seen at in modes 14 and 15. Not done: in mode 12 Word takes what the text's height differs by out of the box's width (200 by 100pt stated, one line of 11.4pt: 111.4 by 100), and in mode 14 one aligned to the page's right stands with its left at 540 of 612pt whatever its height.
- **Turned, and with its text up or down (Word-probed 2026-12-24)**: the text of a box turns with it (`a:xfrm/@rot`), and is turned half round in one flipped upside down (`@flipV`), while `@flipH` mirrors the box alone. `wps:bodyPr/@vert` runs it down the box (`vert`, `eaVert`), up it (`vert270`), or down it from the left (`mongolianVert`, `wordArtVert`, `wordArtVertRtl`); lines are then as long as the box is tall, the insets stay on the sides they are written for, and the anchor counts from the first line's side (`TextBoxDirection`). A box alone was drawn as if it were neither. Text wrapped round a box at 90° or 270° goes round the box as it is seen, and at 30° round the box unturned (`FloatingTextBoxElement.Frame`). HTML writes `writing-mode` and `transform`. `TurnedTextBoxTests`
- **Cut at its text rectangle (Word-probed 2026-12-24)**: a box of a fixed size shows only the text inside its insets, line and geometry, and a line that crosses the edge is cut through: a 200 by 36pt box at 172, 183.5 under a 0.75pt line shows 187.3 to 216.2, under a 6pt line 190.3 to 213.2, and with no insets 183.8 to 219.8. To the sides it shows `lIns` and `rIns` further. Text with more lines than fit starts at the top whatever its anchor, `vertOverflow` is ignored, insets that leave no room show nothing, and floating, inline and grouped boxes are alike (`FloatingTextBoxElement.HidesOverflow`, `SideRoom`; `Fragmenter` puts the text in a `PlacedClipGroup`). HTML cuts it at the same place, with a `clip-path` inside the box, so its line and its fill are whole. `TextBoxOverflowTests`, `DrawingExportTests`
- **Pictures in a box (Word-probed 2026-12-24)**: each stands in its line of the box, one with an anchor of its own too. It had been drawn twice, once in the box and once beside it, or not at all where the box held nothing else. `TextBoxPictureTests`
- **Fill and line of its style (Word-probed 2026-12-24)**: a shape that says nothing of its fill takes the theme's fill that `wps:style/a:fillRef` points at, in the reference's colour: 0 is none, 1 the solid one, 2 and 3 the theme's gradients (`WordShapeFill`). Its line is `a:lnRef`'s in the same way, and a line that has a colour and names no width anywhere is 0.75pt. The same holds for floating, inline and grouped shapes, with text or without; boxes in front of the text were drawn bare and shapes there not at all. Automatic text goes by the shape's own fill (the average of a gradient's or a pattern's colours) and never by the style's: Word sets it black on a black fill of the style's. `WordShapeFillTests`, `WordShapeStyleTests`
- **Wrapping (2026-11-10)**: a body-level box the text wraps round (`wp:wrapSquare`, `wrapTight`, `wrapTopAndBottom`) is placed as a wrap-none one is and carves its exclusion out of the measure as a picture does, with its `wp:anchor` clearances and side (`FloatingTextBoxElement.WrapTextSide`/`WrapDistance*Points`, read by `ParseWrap`), and the text goes round it line by line, at the size its own text gives it (`WrapArea.Round`; Text Wrapping). Before, the Fragmenter placed only wrap-none boxes and dropped a wrapped one whole, its text with it: none of the corpus has one (every body-level box is wrap-none), so no baseline moved; WordProbe's `text-box` fixture, Word's own square-wrapped box, is the case. A turned box did not until 2026-12-24 (below). Its frame is read as any shape's is (`ShapeParser.ExtractLineStyle`: its own `a:ln`, else the style's `lnRef`; 2026-11-11 — this path read none), and a colour written as a preset (`a:prstClr`, Word's `black` frame) is read by name in every solid fill (`PresetColors`, the CSS/X11 names with `dk`/`lt`/`med` and either grey; `PresetColorTests`). Neither moved a page of the corpus: every page hashed the same before and after on the host (`WrappedTextBoxLayoutTests` cover the fixture).
- **Slides (2026-11-22)**: a slide's text boxes lay their text out inside their `a:bodyPr` insets — `lIns`/`tIns`/`rIns`/`bIns`, else DrawingML's 0.1in and 0.05in — taken from the first of the slide, its layout and its master placeholder that declares them (`SlidePlaceholders.ResolveBody`). Without them every slide's text stood on its box's edge, 7.2pt left of PowerPoint's: probed in PowerPoint 16 with outlined 72pt boxes at default, zero and 0.5in insets, top- and bottom-anchored, every one within a pixel since. A placeholder also takes its fill, outline and geometry from up the chain when its own `p:spPr` declares none (`ResolveFillSource`, `ResolveOutlineSource`, `ResolveGeometrySource`: fashion-infographics-poster's accent "$2Bn" label, sketchlines' blob title, angled-tri-fold-brochure's translucent triangles), and its text runs in the columns `numCol`/`spcCol` give it, poured down each column to the text rect's foot (`Fragmenter.LayoutTextBoxColumns`). A translucent fill keeps its alpha (`BackgroundAlpha`). A shape with `useBgFill` takes the slide's background (savon's and luminous's white panels). A placeholder with `idx` 4294967295, PowerPoint's orphan, matches nothing on its layout and takes only its master's slot. Elsewhere on a slide: a group's `rot` turns everything in it about the group's centre (`SlideTransform` is an affine map; leaf's leaf stood upright in its 45° group), a custom geometry with no `a:close` is stroked open (`FloatingShapeElement.OpenOutline`; pebble's curve drew a straight line back across its photo), a tab written into `a:t` lays out as a tab rather than a missing glyph, and an empty paragraph carries no bullet. `SlideFidelityTests`
- **Slide line placement (2026-11-22, 2026-12-24)**: a slide's line is 1.2 em of its largest text times its spacing in every face, East Asian ones included. PowerPoint divides the single line in the proportions of the text's own ascent and descent (`CanonicalParagraphMeasurer.SlideAscent`), read from the Windows cell without the line gap, or from the typographic box with it where the font sets USE_TYPO_METRICS (`FontMetrics.SlideExtentUnits`): at 100% Arial's baseline stands 0.972 em down, Batang's 1.030 and Meiryo's 0.848. Runs of several faces or sizes bring each their line so divided, and the tallest ascent and deepest descent among them are scaled to the line together. A line pressed under 100% keeps the descent and loses its space from the top; one spaced past it stands its baseline at three quarters of the line, 0.9 em × m, whatever the face, and so does one pressed so far that this is the lower place; exact spacing is a line of that depth divided the same way (`LineAscent`, with the case of a descent over a quarter of the line, Meiryo's). A text body ends at its last line's descent rather than at the foot of that line (`BodyEndTrim`): 72pt Arial at 150% is 1.578 em deep and not 1.8, so text in the middle of its shape stands half that lower, text at its foot all of it, and a table's row is that much shorter. A bullet never deepens its line, not at four times the text's size. Probed in PowerPoint 16 with "HH" at 72pt and 36pt, over COM and off the exported pictures: 38 faces, ten pairs of faces and sizes, 50 to 300%, exact spacings of 40, 72 and 120pt, one line and two in the middle and at the foot of a box, and in a table's cell; every height is within 0.0005 em of this and every baseline within a pixel at 2px a point (`SlideLineTests`). The text of a chart on a slide is none of this: it stands on the face's own line as Word's does (`CanonicalParagraphMeasurer.ChartText`; Charts). `a:normAutofit/@lnSpcReduction` takes its percentage points off every paragraph's line spacing (luminous's 110% agenda sets on 100%). Word's drawing grid is not applied to slides: PowerPoint draws a line at its linear advances, and its bold simulation thickens strokes without widening a glyph (25 glyphs of Franklin Gothic Book bold are 4px wider than regular at 40pt and 1px at 12pt, where Word's 0.6pt a glyph gives 20px).
- **Slide numbers (2026-12-24)**: an automatic number goes on from the one before it at its level only while both the scheme and the `startAt` stay as they were, a `startAt` of 1 being the same as none (PowerPoint 16's `Bullet.Number` over 18 runs, `SlideTextAndArtRulesTests.AutoNumber_GoesOnWhileItsSchemeAndStartDo`). So 1, 2 and then two paragraphs that start at 5 are 1, 2, 5, 6, and one after them that starts nowhere is 1 again, where Morph counted 3, 4, 5. A deeper paragraph leaves a run as it was, one of the same level with a bullet or none ends it, and an empty one takes no number but ends it where its own scheme or start is another (`DrawingTextParser.AutoNumberCounters`).
- **Slide fills, outlines and bullets (2026-11-22)**: a shape filled with a picture (`a:blipFill`) is that picture cut to its outline, duotone and all (`SlideShapeParser.PictureFilled`: sketchlines' agenda blobs drew in the style's accent red); a member filled `a:grpFill` takes its nearest group's fill (funky-shapes-dark's wave and dot grid drew nothing); a shape hidden in the selection pane (`cNvPr/@hidden`) is not drawn, on a slide or a sheet; and an outline keeps its `a:prstDash` and round cap (offset's dashed frame). A bullet takes its colour from the nearest `a:buClr`, which holds the colour directly, its size from `a:buSzPct` of its text or `a:buSzPts`, and is drawn in its own `a:buFont` unless that is a symbol font (`NumberingInfo.DrawsInOwnFont`: color-block's Arial dot is half its body face's); a symbol font's code is mapped to Unicode (leaf's Wingdings `0x9E`, a middle dot), and drawn in the paragraph's face where the embedded bullet subset lacks it (`FontHelpers.UseBulletFont`). PowerPoint leaves a paragraph's space-after and the next one's space-before between them, both (shoji's agenda steps 60px: a 30pt line, 9.3pt before and 6pt after), where the layout engine keeps Word's larger of the two, so a slide paragraph's before carries the after it follows (`DrawingTextParser.Parse`). Translucent text carries its opacity in its colour (`AARRGGBB`) and is composited over whatever is under it — lines' presenter name over its photo — and the HTML export writes such a colour as `rgba()`.
- **Slide shadows (2026-11-22)**: a shape's outer shadow drawn hard (no `blurRad`) is a copy of its outline behind it, grown by `sx`/`sy` about the point `algn` names and moved `dist` along `dir`, in the shadow's colour (`SlideShapeParser.HardShadow`): sketchlines' title blob stands on a halo of its own white at half alpha, 107% of its size about its centre, taken from its layout's placeholder (`SlidePlaceholders.ResolveEffectSource`). A blurred shadow is still left out on a slide.
- **Sheet rows and margins (2026-11-28)**: an empty cell measures at its own font at the sheet's scale (`SheetGridBuilder`'s `ParagraphMarkRunProperties`), where it took the document default's line: simple-list's blank rows 1 and 3 (8.2pt printed) grew to that line and stood its grid 10.5pt under Excel's, its header row 13px low (0.877 to 0.966 SSIM). A merge grows no row pinned at an exact height, in a sheet or a document (`TableHeightCalculator`): modern-corporate-green-standard-invoice's 50pt "INVOICE" merges two custom-height rows, and growing the second stood every row under it 7px low. And a sheet's header and footer print in its margins without moving the grid (`SheetHeaderFooter`: `TopMarginIsAbsolute`, `BottomMarginIsAbsolute`), as Excel prints them, where Word's body clears a header taller than its margin allows.
- **Sheet merges across pages (2026-11-28)**: Excel breaks a sheet's pages between rows whatever merges cross them, and fits a merge's rows strictly, as Word does. What the two do with the merged cell differs (Vertical Merge; `Fragmenter.PlaceTableRowByRowSteps`, `IsSheetGrid`). A merge the break parts prints on both pages, each cut at the rows its page holds: the page breaking off cuts every cell running past its last row (`CutAtFoot`), the text left where the whole merge places it and clipped, and the first row overleaf resumes the merge as its head draws it from above the page (`BuildRow`'s `resumeMerges`, `ResumeMerges`); neither part draws the edge at the cut. weekly-lesson-planner's five-row "FRI" label (B25:B29) keeps its text centred on all five rows at the foot of page 1 and prints its last two rows as the label's fill at the head of page 2, where the merge used to run 29px past the margin (`SheetMergePaginationTests`). A data bar in a merge the page's right edge cuts is laid over the whole merge, as the merge's text is (`CellDataBar.CutBeforePoints` / `CutAfterPoints`): to-do-list's progress fills a third of I:L, though its page ends at K.
- **Page breaks, print areas and titles (2026-12-24, `ManualBreaks`, `SheetPrinting`, `PrintSettingsTests`)**: a page break put in by hand starts a page (`TableRow.StartsPage` for a row, a strip of its own for a column, `SpreadsheetParser.Strips`), except the way a sheet is fitted to pages: Excel lists the row's break and not the column's under `fitToHeight="0"`, the column's and not the row's under `fitToWidth="0"`, and neither where both are stated. A break without `man` is where Excel last broke the page itself, and is worked out again. Every range a print area names prints on pages of its own, in the order named, at one zoom. The title rows above the range head its first page too, and those under a banner, as nearly every template's are, head the pages after their own, with the rule under them that the row beneath draws (`Fragmenter.RepeatHeaders`, `UnderHeaders`; wedding-invitation-tracker's page 2). Read over COM without a printer (`HPageBreaks`, `VPageBreaks`, `PageSetup`), so the pages themselves are unprobed: the zoom of several ranges fitted, and title rows too tall for the page, which are left out as a table's header rows are. Title columns are fitted in but still not repeated.
- **Number formats (2026-12-24, `NumberFormat`, `NumberFormatTests`)**: a code is read into tokens and filled as Excel fills it, read off `Range.Text` for some 300 codes. A locale group (`[$-409]`) names the language of a date's words and prints nothing itself, so probate-inventory's `[$-409]mmmm d, yyyy` is a date again; `0.00E+00`, engineering's `##0.0E+0` and fractions (`# ?/?`, `# ??/16`) show as such; commas after the last placeholder scale by a thousand each on either side of the point (`0.0,,"M"`); `General "units"` keeps General's digits and a number under `@` is General's; the first `m` after an hour is a minute whatever text stands between (`h"h"mm`). What rounds to nothing shows no minus sign. Left out: Japan's eras, and digits of other scripts.
- **Conditional rules (2026-12-24, `ConditionalFormats`, `ConditionalFormatTests`)**: beside colour scales, bars, icon sets and formulas, the rules of the first or last so many, above or below average, duplicate and unique values, text, blanks and errors are decided from the cells' saved values, as `DisplayFormat` has them over some 140 probe workbooks. `cellIs` compares with a cell or a formula as well as a constant, `stopIfTrue` keeps the rules after it off the cell, and an icon set's thresholds may be percentiles. A rule over several ranges reads its formula from the top-left cell of the box around them all, which need be in none. A rule resting on TODAY, NOW or RAND, the date rules among them, is not applied, since the reference was printed on another day.
- **Cell colours (2026-12-24, `CellColors`, `CellColorTests`)**: a tint applies to a literal and an indexed colour as it does to a theme's, within two levels of 255 of Excel's over seventeen colours and sixteen tints; a workbook's own `indexedColors` stand for the default palette's, for as many entries as it lists; and a pattern fill draws as one colour, its foreground over its background by the share of the cell the pattern covers, where it drew as solid foreground: construction-proposal's `lightUp` cells average a quarter of theirs across Excel's page. A solid fill with no foreground is white. A `[Color10]` in a number format still reads the default palette, and gradient fills are not drawn.
- **Logicals and errors in cells (2026-12-24, `SheetGridBuilder.IsLogicalOrError`, `CellColorTests`)**: TRUE, FALSE and the likes of `#N/A` stand centred under General, never run over the cells beside them, and fill a cell too narrow for them with `#`, as a number does.
- **Sheets with far-apart cells (2026-12-24, `SheetExtent`, `GridLimitTests`)**: the grid drawn is bounded by the cells that fill it. A range of more than 100,000 positions has at most twenty for each cell the sheet holds in it, its outlying cells left out until it does, so a workbook of A1 and XFD1048576 alone prints A1 where it ran out of memory.
- **Wrapped sheet rows and bold heights (2026-11-29)**: Excel stacks a wrapped cell's lines at the standard row height of each line's font, and an auto-height row grows to those lines (`ExcelRowHeights.LinePitch`, `RunProperties.LinePitchPoints`). Probed over COM by autofitting one to six lines of eight faces at 6 to 28pt: every face steps by exactly its standard height per line. A bold face has its own (`ExcelBoldRowHeights.txt`, `scripts/excel-row-heights/probe-bold.ps1`: Arial 12 is 25px regular and 26 bold, 25 of 91 families differ), so business-plan-checklist's three-line rows, a bold "Strengths:" opening the first line, are 26 + 25 + 25px, what Excel autofits them to, where the face's own lines made them 12% short (+0.099). The block aligns as one line would: the extra over the face's box goes above the text in a bottom-aligned cell, under it in a top-aligned one (`RunProperties.LinePitchShareAbove`), the lines a closing line feed leaves empty take the last run's font, and a sheet's edges reserve nothing in its rows. Unmodelled: under a body taller than the face Excel adds up to 3px to the first line of a small one, which follows the body's family rather than its size.
- **Column widths in whole device pixels (2026-11-29, `ColumnUnit`, `ColumnWidthTests`)**: Excel holds a column in whole pixels of its 120-dpi screen, ECMA-376's `Truncate(((256w + Truncate(128 / digit)) / 256) × digit)` for a stored width `w`, and prints those pixels at `round(pixels ÷ screen digit × printer digit)` pixels of its 600-dpi printer; each digit is the body font's widest digit's advance at that device's whole ppem, rounded (9 and 47px under Calibri 11, 10 and 50 under Segoe UI 11, 10 and 51 under Century Gothic 11, 11 and 56 under Georgia 11, 9 and 46 under Arial 10). Probed over COM and Excel's XPS with the Print Spooler running: columns set to every half character from 0.5 to 20 under six body fonts, their printed gridlines read off the XPS. The unrounded advance had run Segoe UI's columns 1.2% narrow and Calibri's 1.1% wide, the "column unit about 1% off" that moved simple-list's page break, social-media-editorial-theme-calendar's zoom and simple-blue-timesheet-invoice's width; the rounding reproduces every unit fitted to printed gridlines before the rule was known (7.519 for Calibri 11, 7.685 Corbel, 8.167 Consolas).
- **Default column width (2026-11-30, `ColumnUnit.DefaultCharacters`, `ColumnWidthTests`)**: a column the sheet gives no width to, under a sheet that states no `defaultColWidth`, is `baseColWidth` digits (8 unless stated) and `2 × ceil(digit / 4) + 1` pixels of padding, rounded up to a whole eight screen pixels: 80px under Calibri 11, printed at 50.16pt, where a fixed 8.43 characters printed it at 47.64pt. Probed over COM: `baseColWidth` absent, 5, 8, 10, 12 and 20 under eighteen body fonts, all 126 columns as the rule has them given Excel's digit, where a padding of 5px whatever the digit misses 21. A stated `defaultColWidth` is a stored width like a column's own. The corpus's only sheet to leave a used column to it, personal-budget's "Chart Data", is hidden, so no baseline shows it.
- **Zoomed columns in whole printer pixels (2026-11-30, `ColumnUnit.Points`, `ColumnWidthTests`)**: a column prints at `round(p × zoom)` printer pixels, `p` being its whole pixels at 100%, each column on its own and a half rounding up — the rule the fit to width already chose its percent by, where the grid was then laid out unrounded. Probed over COM, sixty columns under seven body fonts at fifteen zooms from 10 to 200%, their gridlines read off the XPS: all 6300 are this, where scaling alone is 1533, rounding the edges 4914 and flooring 3544; the corpus's own sheets printed bare give 2037 of 2038. Scaling alone left a grid up to 20 printer pixels out across its width, half of which a centred sheet is shifted by. Against the corpus's sheets as Excel fits them, with their gridlines on, the predicted column edges on an Excel line go from 119 to 144 of 201 and no grid loses any, and no line of text wraps differently. SSIM hardly sees it (18 PDF pages closer and 18 further, net +0.010, from -0.0028 to +0.0054): every column edge moves under a pixel at 96 dpi, and Excel's printed edges sit about 2 printer pixels left of these throughout, which is unmodelled.
- **Excel's digits (2026-11-30, `ExcelDigits`, `ColumnWidthTests`, `scripts/excel-digits`)**: the digit a column is sized by is GDI's, which is the advance rounded except on a face whose hinting or bitmaps move its digits: Calibri's and Aptos Narrow's are 7px at 15ppem (9pt on a 120-dpi screen) where 7.60 rounds to 8, Batang's 9 at 17ppem where rounding has 10, and Californian FB, Georgia and Times New Roman differ at several sizes. `ExcelDigits.txt` holds GDI's where they differ, by family and ppem, so it serves the screen and the printer, with the digit's advance, so a substitute or another file of the same name is rounded. Probed over COM: from 7pt GDI's default width is Excel's screen digit in all 4956 readings of 84 families at 6 to 36pt in half points, where rounding misses 64; under 12ppem Excel does not measure the font, and its screen digit is 2 to 6px by ppem under every family. The printer's is GDI's in all but one of the columns measured (Tenorite 25.5, which the table has as printed). Karla, Bodoni MT Condensed and three sizes of Roboto are still not Excel's, because the bundled face is not the one Office installs and the grid follows the face drawn.
- **Fit to width and height (2026-11-29, `SpreadsheetParser.ResolveScale`)**: Excel takes the largest whole percent at which its columns, each printed in whole printer pixels at that zoom, fit a point less than the margins leave (measured 0.92 to 1.04pt at 0.7 and 0.75in margins by sweeping a column's width a screen pixel at a time); business-plan-checklist's columns fit at 70% that way where scaling their sum by the ratio gives 69.99%. A page's rows fill six printer pixels less than its margins leave (rows of Calibri 11's 121px standard height swept by the top margin: a 51st row printed with 6178px between the margins and moved over with 6176px), which moves social-media-editorial-theme-calendar's first page break a row up to Excel's (page 2 +0.12). Together with the column unit: social-media-editorial-theme-calendar +0.224, simple-blue-timesheet-invoice +0.187, address-and-phone-list +0.145, inventory-list-accessibility-guide +0.106, simple-list's page 2 +0.059, 35 pages closer and 10 further (none by more than 0.005). The rows themselves were never the fault: Excel's printed rows match `ExcelRowHeights` at 100% and at its fit zoom.
- **Blank text widens the print range (2026-11-29, `SheetGridBuilder.OverflowPoints`)**: text of spaces alone prints nothing but still runs into the empty columns beside it, and Excel widens the print range over them, a centred cell's right half included: org-charts-visual's "Layered 5 level" X8 holds 417 centred spaces, and Excel prints the sheet from A to AI at 27% where its cells end at X; X cleared, it prints A to P at 50%, and with Y:AI narrowed to a character 43 columns (probed over COM). Page 2 +0.067.
- **Drawings through the print ratio (2026-11-29)**: Excel maps a drawing's offset into its row and its height through the body font's two standard heights as it maps the rows (`ExcelRowHeights.PrintRatio`, `SheetRows.PrintRatio`, `SheetDrawingParser.Marker`); widths go through the zoom alone. inventory-list-accessibility-guide's buttons, 33pt tall in a 231pt row under a Gill Sans MT 11 body (0.92), print 24px tall and 40px apart where their EMU as points drew them 27 and 45 (+0.034).
- **Sheet shape text and rules (2026-11-28)**: a shape's text that no run colours takes its shape style's `a:fontRef` colour (`DrawingTextParser.Parse`'s fallback): basic-business-invoice's "LOGO GOES HERE" is lt1, white on its blue square, where it drew black. A cell's bottom edge is handed down to the cells beneath when together they start and end where it does, not only when one cell does (`SheetGridBuilder.HandEdgesDown`): text that overflows makes its cell span the columns it crosses, and simple-basic-pink-blue-timesheet's rule under its spilling "Email" vanished under the spacer row's fill but for its last column.
- **A picture stands on its fill (2026-11-28)**: a slide picture's own `spPr` fill, or else its placeholder's, is drawn under it, showing where the picture is transparent (`SlideShapeParser.PictureFill`): fashion-infographics-poster's logo is a PNG clear around its lettering in a layout placeholder filled bg1, and PowerPoint sets it on that black box. The fill is drawn a pixel inside the picture's box so its antialiased edge stays under the picture, and not at all under a JPEG, which has no transparency: drawn to the box's edge, it fringed lines' opaque photos in their teal placeholders.
- **Blurred shadows under sheet pictures (2026-11-28)**: a picture on a sheet casts its blurred outer shadow as Excel prints it, read off `inventory-list-accessibility-guide`'s screenshot (`#333333` at 65%, `blurRad` 23pt, `dist` 11pt at 45°, at a sheet scale of 0.632): the picture's box moved `dist` along `dir` and blurred by a Gaussian whose sigma is a third of `blurRad`. At 96 DPI the darkening across the right and bottom edges fits sigmas of 6.0 to 6.8px where a third of the blur is 6.5px, it is at half the shadow's alpha on the moved box's edge, and the 9% left along the picture's top and left edges is the same curve's tail 6.6px (the offset) outside the box. It is built as 32 rectangles of the shadow's colour, stacked from three sigmas outside the moved box to three inside it, each translucent enough that together they climb to the shadow's alpha as the blur does (`SoftShadow`), so it needs nothing of the layout or the painters, which have no blur in common; at 16 the 2.4px steps showed as bands. A turned picture's shadow is left out, and so are sheet shapes' (no corpus shape carries one).
- **What is done to a sheet's pictures (2026-12-25)**: a picture on a sheet is drawn cropped (`a:srcRect`), cut to its outline, with its line, its colour effects, its transparency, and its soft edges or blur, and a shape is filled with the picture its `a:blipFill` names, stretched, cropped or tiled, with the same (`SheetDrawingParser`); all of it was passed over, and a shape filled with a picture was drawn as its line alone. Excel 16 does each as Word and PowerPoint do, read off the bitmaps of 150 to the inch it saves to a web page: a picture's 12pt line lies all outside it (450 by 200 pixels for a picture of 400 by 150) and a shape's about its edge (425 by 175), a tile is of the picture's own size, and a picture softened by 12pt with a 12pt line has an alpha of 38 of 255 at 5.25pt outside its edge, 93 at 2.25 and 253 at 8 inside. A shape filled with a picture has its text in a box of its own over it, which nothing softens. On a sheet printed smaller the line of a picture, the tiles and the radii shrink with it. Two corpus workbooks have any of it, all of it crops: `to-do-list-for-projects`'s decorations take the height they have in Excel's print (mean difference from it, first page 4.81 to 4.46 on Skia and 4.85 to 4.55 on ImageSharp, second 3.62 to 3.51 on both), and `inventory-list-accessibility-guide`'s last page has no screenshot to hold it to. `SheetPictureTests`
- **Slide colours (2026-11-22)**: every colour on a slide is read through the colour map in force on it — the slide's `a:overrideClrMapping`, else its layout's, else its master's `p:clrMap` (`ThemeColors.ColorMap`, `PresentationParser.ColorMapFor`). Five decks map `bg1` to `dk1` and `tx1` to `lt1` (leaf, pebble and fashion-infographics-poster in their masters, memo and minimalist-light-sales-pitch in a layout), and drew dark on light where PowerPoint draws light on dark. Translucent text is drawn as the colour it shows over the slide's background, and text filled with a gradient in the colour halfway along it. A slide's gradients blend as PowerPoint's do (`GradientBlend`, "Gradients" below), and a gradient of more than two stops keeps them all (`GradientFill.Stops`, in every painter and the HTML export).
- **Slide themes (2026-12-24)**: a slide takes its colours and fonts from the theme of the master it stands on (`PresentationParser`, one `SlideShapeParser` per theme and colour map), where every slide of a deck merged from several templates had taken the first master's. Checked against PowerPoint 16's export of a two-master deck. `SlideThemeTests`
- **Slide shape styles (2026-12-24)**: a shape style's `a:fillRef` and `a:lnRef` point into the theme's format scheme by index, and 0 (1000 for a background fill) is "none" whatever colour the reference carries. A fill reference paints the theme's fill with the reference's colour in place of its `phClr` (`ThemeFillStyles`), a gradient included; a line reference gives the line style's width where the shape's `a:ln` states none, and with neither the width is 0.75pt. A gradient and a dashed outline are drawn behind text as they are without it (`FloatingTextBoxElement.Chrome`). Read off PowerPoint 16's export of a deck whose theme declares its lines 3, 6 and 12pt and its three fills plain, halved and a gradient; color-block's section slide has its gradient over the photo again. `SlideFillTests`.
- **Slide backgrounds and picture fills (2026-12-24)**: a slide's `p:bg` is drawn as the picture it names, stretched by its `a:fillRect` or repeated as `a:tile` says (`SlideShapeParser.PictureFilled`); it drew white. A `p:bgRef` paints the theme's background fill it points at, a gradient or a picture included, where it had been the reference's colour alone. A shape that says `useBgFill` shows the part of the background picture it stands on, unless it is turned (nothing then). A picture-filled shape keeps its outline and its text, over the picture. A shape hidden in the selection pane (`cNvPr/@hidden`) is left out on a layout or master as on a slide. Checked against PowerPoint 16's export of a deck of each; sketchlines' picture blob has its thin outline. `SlideBackgroundTests`
- **Slide text formatting (2026-12-24)**: `a:rPr/@baseline` raises or lowers a run by that share of its size and draws it at two thirds, its line as tall as without it (`RunProperties.BaselineOffset`, `VerticalRunPosition`; Word's own superscript is a third up at 65%). `a:highlight` stands behind its run the height of the line. A run with an `a:hlinkClick` or `a:hlinkMouseOver` is drawn in the theme's link colour and underlined whatever it says of either, unless `ahyp:hlinkClr` is `tx`, which keeps the run's colour, and an address outside the deck is a link in the HTML, Markdown and PDF exports. Spacing before and after given as a percentage is of a single 1.2 em line of the largest text on the paragraph's first line (before) or last (after). The space after the last paragraph is dropped. Measured in PowerPoint 16 at 20 to 72pt. `SlideTextFormatTests`. An Excel sheet's shapes read their text through the same parser.
- **Slide table styles (2026-12-24)**: a table's `a:tableStyleId` names one of the 74 styles PowerPoint builds in, which most decks do not define, or one of `ppt/tableStyles.xml`. PowerPoint's own are kept in `BuiltInTableStyles.txt` as PowerPoint 16 writes them, and win over a definition of the same id in the deck, as they do there. A table that names no style, or one that is not known, is drawn as "No Style, Table Grid": 1pt black lines, and none of what `a:tblStyleLst/@def` describes. A part's `a:fill` of `a:noFill` clears the fill under it, its `a:fillRef` and `a:lnRef` are the theme's fills and lines, a `cmpd="dbl"` line is two lines of a third of its width a third apart, the four corner parts rank over their row and column, and `a:tblBg` is drawn behind the table. A translucent band keeps its opacity over whatever is behind the table: memo's stands on a panel of its own, and its bands had blended with the slide's background. A style's text colour and bold rank under the cell's own list style and its runs, so a header run that says `b="0"` is not bold (`TableStyleResolver`, `SlideTableStyleTests`). Until then a python-pptx table, and color-block's agenda, had no header, bands or lines.
- **Slide table merges (2026-12-24)**: a slide's row writes an `a:tc` for every column, those a merge covers included, so a cell's place among them is its column, and the cells a `gridSpan` reaches over are dropped by their place whether or not they say `hMerge`. The first cell's borders are the merge's (`SlideTableParser.ParseRow`, `SlideTableMergeTests`). Read one after another, every cell after a merge stood a column too far right.
- **Slide table layout (2026-12-24)**: a slide's table is laid out by PowerPoint's rules, not Word's (`TableProperties.IsSlideTable`). A row's `@h` is the whole row, margins included, and grows only for its text; a border takes no room and is drawn centred on the cell's edge at the width it declares, where Word's hangs down from its line in whole pixels of a 120-dpi grid; and a cell keeps its own top margin whatever the others in its row say. Measured on rows of 10 and 40pt under lines of 0, 1, 6 and 12pt, which PowerPoint 16 stands at the same pitch (`SlideTableLayoutTests`); each row was 7.2pt and its border too tall.
- **Slide table fills (2026-12-24)**: a gradient, a pattern or a picture (`a:blipFill`, stretched, cropped or tiled) fills a cell, its own (`a:tcPr`) or its style's, over the cell with all it is merged over, to the grid lines and as tall as its row has grown. Each cell has the whole gradient, the cells of a header row whose style names a gradient included. The table's own fill (`a:tblPr`) stands in place of its style's `a:tblBg`, an `a:noFill` too, and runs over the whole table at the height its rows come to, whatever the frame says; it is seen through each cell with no fill of its own. A cell's picture tiles are laid from the table's corner and run on from cell to cell, and a centred or far alignment and an offset are worked out in a box of the cell's size but laid from there too (within 0.4pt over twelve tables). `TableCellProperties.Fill` and `TableProperties.Fill` are shapes without a size, which the layout places over the box (`Fragmenter.PlaceFill`, `PlacedTableRow.Fills`) and the HTML export draws as an `<svg>` under the cell or the table. Until then a gradient or a pattern was its average colour, a picture was not drawn, and neither was the table's own fill (`SlideTableFillTests`). Not drawn: the shadow a Themed style gives its table, the opacity of a line round a cell, and a picture's recolouring and its tiles' `flip`. A style a deck defines for itself is drawn as it says; the one export of PowerPoint's looked at drew a plain grid.
- **Slide shapes and connectors (2026-12-24)**: a flipped shape is mirrored and its text is not, and one flipped upside down is turned over with its text (`SlideShapeParser.TextBoxTurn`). Text too tall for its shape keeps its anchor, centred text hanging over both ends and bottom text over the top (`FloatingTextBoxElement.AnchorsOverflow`, on slides and sheets); it had started at the top, which set the titles of pebble and funky-shapes low. A bent or curved connector follows its preset's path and its arrowheads its first and last stretches (`ParseLine`); each had run straight from corner to corner. A picture whose `a:prstGeom` is not a rectangle is cut to that shape (`BlipReader.ReadPictureClip`), in Word and Excel files too. Checked against PowerPoint 16's export of a deck of each. Not drawn: the outline of such a picture, and `vertOverflow="clip"`. `SlidePresetShapeTests`
- **Legacy VML text boxes (2026-12-06)**: a `w:pict` holding a `v:shape` (or `v:rect`, `v:roundrect`, `v:oval`) with a `v:textbox` and no DrawingML twin, as Word 2007 writes a text box and later Words do in Word 97-2003 compatibility mode, is read as a `FloatingTextBoxElement` (`DocumentParser.VmlTextBoxes.cs`); its text had been dropped. One inside an `mc:AlternateContent` whose other branch holds a `w:drawing` is skipped, the drawing being the box, and so is one with `visibility:hidden`, on itself or a group around it. A box with `position:absolute` floats as an OLE object's shape does (`OlePreviewParser.Float`); any other stands in the flow as an inline DrawingML box does. A box in a `v:group` is placed through each group's `coordorigin`/`coordsize`, and an alignment (`mso-position-horizontal:center`) aligns the outermost group's box. Read: the fill (`OlePreviewParser.Fill`), the outline from `v:stroke`, then the shape, then its `v:shapetype` (`stroked`, `strokecolor`, `strokeweight`; black 0.75pt by default), the `v:textbox` `inset` (DrawingML's 0.1in and 0.05in by default), the shape's `v-text-anchor`, and `mso-fit-shape-to-text` for `FitsText`. One of a fixed size shows the text inside its text rectangle and no more, and text with no room for it starts at the top whatever `v-text-anchor` says, as a DrawingML one's does (Word 16, modes 12 and 15, 2026-12-28). Not drawn: the shape's geometry, an oval's included, whose text rectangle is the box's here, rotation, gradients and shadows. A box that is not `position:absolute` stands in the line in Word, and has a paragraph of its own here. `VmlTextBoxTests`
- **Editing**: a box's paragraphs are on the page's text layer like any other, so the editor opens, types into and drags into and out of them (`SnapshotTests.TextBox_ItsTextIsTypedInto`, `DragDrop_IntoATextBox_AndOutOfIt`). Word writes a box's text twice, in `mc:Choice` and in the VML `mc:Fallback`; every edit writes the Choice's and then makes the Fallback's a copy of it (`TextBoxFallbacks`, from `DocumentReading.Edit`; `EditParagraph.Fallback` marks the copies, `TextBoxFallbackTests`).
- **Render**: Skia/ImageSharp/PDF draw the fill and outline through the shape's contours (even-odd) before the text content; the text lays out in the text rectangle of the box's preset or of its own geometry (`a:rect`), in a group too. All three rotate the whole box (chrome + text) about its centre when `a:xfrm/@rot` (or a composed nested-group rotation) is present — the PDF via `RotateAtTransform`.
- **Export**: a body-level text box the text does not wrap round (`WrapType.None` — every body-level text box of the corpus) is placed like a wrap-NONE picture since 2026-10-12: absolutely, at its anchor offsets and its own size, out of the flow (`HtmlExporter.WriteAbsoluteTextBox`, `HtmlTextBoxExportTests`). It follows `Fragmenter.PlaceTextBox`: the fill and frame are a shape of the box's size and geometry behind the text (so contours draw, and an empty box is that shape alone), a box that hides its overflow is `overflow: hidden` at its height, and a rotated box turns about its centre with its text. Written into the flow, each box took the room of its text where Word gives it none and pushed everything after it down against the art placed around it: labels/06's twenty ADMIT ONE stubs stacked as a column at the head of the sheet, cards/02's two code boxes opened the page above the first ticket, cards/13's page-sized wash drew as a strip one line tall, and labels/10 and labels/11 ran a label late against their artwork. A text box the text DOES wrap round stays in the flow, wrapped in its chrome — fill, `a:ln` frame and the box's own insets (`TextBoxOpenTag`). A CELL-anchored text box places absolutely against its cell like the images and shapes (`AppendCellFloats`) — it previously fell off that dispatch entirely, which is how `brochures/06`'s quote text vanished from the export. WordArt exports as a styled paragraph — family, size, weight, fill colour (`AppendWordArtParagraph`). A box in a line of text (`business/06`'s outlined LOGO box, `brochures/08`'s "Contoso Logo" frame) is an `<svg>` in its line, its paragraphs in a `foreignObject` over its fill and frame, each with its own looks (2026-12-24). Warps have no reflowable-HTML form and are deliberately not attempted.


#### Inline Shape Groups `DONE`

A `wpg:wgp` group inside a `wp:inline`, flowing with the text instead of floating: the connector-line arrow glyphs on heading rows, and Word's icon/photo bubbles — a coloured circle with an icon graphic or a circle-cropped photo on top. A `wps:wsp` standing alone in the line, with text or without, is carried as a group of one.

- **OOXML**: `wpg:wgp` (nested groups via `wpg:grpSp`) holding `wps:wsp` shapes and `pic:pic` pictures, inside `wp:inline`
- **Model**: `InlineShapeGroup` on `Run.InlineShapeGroup`. Each `GroupShape` carries child-space coordinates, a `GroupShapeGeometry` (`Line` / `Rectangle` / `Ellipse`), either a solid fill or an `ImageData` fill, a stroke, and an optional `GroupShadow`. Fill and stroke each carry their own `a:alpha` opacity (`FillAlpha`, `LineAlpha`). What a `GroupShape` has no room for is a member (`InlineMember`, in `InlineShapeGroup.Members`): a box with text as a `FloatingTextBoxElement`, a shape with a gradient, a pattern, or a picture that is tiled, faint, flipped, turned or cut to an outline as a `FloatingShapeElement`, and a picture (`pic:pic`) that is turned, mirrored, cut to an outline of points or softened as a `FloatingImageElement` (2026-12-25; Word draws those as in a floating group, where they had been left upright and whole, `InlineGroupPictureTests`). `Fragmenter.MapImages` places the shapes and the members in the order they are painted and hands the painters what it made of them (`PlacedImage.Composed`).
- **Parse**: `DocumentParser.ParseInlineShapeGroupRun` walks the group's drawables in document (back-to-front) order via `GroupDrawables`. A picture's `pic:spPr` carries its own `a:prstGeom` (the shape Word crops it to) and `a:ln` (the ring around it), so a picture is modelled as an image *fill* of a geometry rather than a geometry of its own. A `wps:wsp` child whose `spPr` carries an `a:blipFill` is the same thing authored the other way round (`newsletters/03`'s inset photos) and fills `GroupShape.ImageData` identically. A STANDALONE inline wsp — no `wpg:wgp` wrapper — wraps into a one-element group via `ParseInlineShapeRun`: a blip fill (`cover-letters/09`'s circular profile photo; the ellipse clip still applies), a solid fill (`cover-letters/10`'s custGeom letterhead logo, `labels/12`'s ornament flourishes, `business-plans/01`'s accent art), a stroke alone (`brochures/04`'s roof chevrons), or any other. A single inline shape reserves its `wp:effectExtent` as a picture does (`Run.InlineImageEffectExtent`): the line holds extent + effect edges, and the shape draws inside at the left and top edges. A group bakes the same edges into its child space instead. SVG icons keep their `a:blip` raster as a fallback for backends that can't rasterize SVG.
- **As a floating shape is drawn (Word-probed 2026-12-24)**: a shape in a line, alone or in a group, takes any fill a floating one does, turned, flipped and faint as it is (`DocumentParser.ParseRichShape`); it had taken a solid colour or a whole picture and drawn nothing for the rest. 45 rules, 30 filled shapes and 22 that draw little or nothing were read off Word's XPS, each within 0.6pt since. `InlineShapeTests`
  - What draws nothing keeps its room: a shape with neither fill nor line, an empty box and an empty group each put the text after them where a filled one of 100pt did.
  - A rule takes its extent and no height: one 5pt thick and 0 tall lies on the baseline of a line no taller for it.
  - A rule, or an outline, is drawn with the colour and width of its own `a:ln` and, for what that leaves out, its style's `a:lnRef`; a colour with no width anywhere is 0.75pt. A width with no colour, an index of 0 and `a:noFill` draw nothing.
- **Fill resolution**: a shape may name no fill in `spPr` at all and take it from the style's `wps:style/a:fillRef` instead — Word writes exactly that for a template's accent rules and bands. Inline: `resumes/12`'s coral bar under "Manager" is a `rect` with `<a:ln><a:noFill/>` whose colour lives only in `<a:fillRef><a:schemeClr val="accent1">`. `WordShapeFill` reads the fill of every Word shape, that reference included. Floating: the same goes for anchored `behindDoc` bands — `business-plans/13`'s full-width cover band and `menus/06`'s pale-blue page background are both `fillRef`-only rects that were being dropped (they fell through to the outline-only path, which has no line to draw either). This mirrors what the stroke path has always done with `lnRef`; landing the floating half measured −0.81 AE on `menus/06` and −0.25 on `business-plans/13` per backend. A shape may instead name `<a:grpFill/>`, deferring its fill to the ancestor `wpg:wgp` group's `a:solidFill` — `brochures/06`'s accent stripes and hot-air-balloon line-art fill the group once (`accent1`→`#492A86`) and let every child rect inherit it (outline `a:noFill` too). `ParseInlineShapeGroupRun` resolves this via the shared `WordShapeFill.Group` (the floating path already did); before that every grpFill child parsed to `FillColorHex == null` and drew as nothing on p1 in every backend (+0.030 page-1 SSIM on Skia once resolved).
- **Stroke resolution**: `ReadGroupStroke` layers the shape's own `a:ln` over the theme line style that `wps:style/a:lnRef/@idx` selects from `ThemeColors.LineStyleWidthsEmu`. So an `a:ln` that sets only a colour still strokes, at the theme's width; an `a:noFill` outline never strokes, even when it also carries an `a:ln/@w`. The resolved width is ABSOLUTE EMU and every backend converts it straight to points — the group's child→display transform scales geometry only. `a:chExt` is not reliably EMU (a VML-converted group carries the legacy twip grid: `newsletters/06`'s icons are `a:ext=908050` over `a:chExt=1430`), so folding the child-space factor into the stroke turns a unit conversion into a 635× stroke. Measured both ways against Word in `docs/floating-art-pipeline.md`.
- **Line caps (2026-11-29)**: a group's line ends flat unless its `a:ln/@cap` declares round or square (`GroupShape.RoundCap` / `SquareCap`), in every painter. newsletters/07's 5pt rule under its subtitle declares none, and Word's XPS strokes it from 41.4 to 131.6pt with no cap, its extent's 90.2, where square caps drew it 95. The arrow icons' connector lines declare `cap="sq"` and keep it. A standalone inline line reserves its `wp:effectExtent` about its extent as a picture does: the same rule, 0pt tall with 1.5pt of edge above and 3pt below, stands 3pt over the baseline as Word's does, where the stroke's own 5pt box set it 2pt higher.
- **Turned groups turn about their extent's centre (2026-11-29)**: `InlineShapeGroup.PivotX` / `PivotY` place the turn inside the box the effect edges widen, and every painter turns about it. inline_group_rotation's dessert group, turned 200° with 7.3pt of edge right and below, drew its photo 5.8pt right and 8.3pt low when it turned about the box's centre, exactly what the edges predict, and the 30° and 90° groups' photos stood off by what theirs give (+0.015). The dessert row stood 3.6pt low of Word's for the Main Course group above it, laid out unswapped (Image Rotation, a quarter turn).
- **Open outlines**: a DrawingML contour is open unless it ends in `a:close`, and an open one strokes without its closing segment while a fill still closes it. `GroupShape.OpenOutline` records those of a layer with no `a:close`, and `RoundCap` its `a:ln/@cap="rnd"`; every backend then strokes the contours open with the declared cap (flat by default, round when declared — the PDF pen's square cap stays for closed shapes and connectors), and the HTML export leaves the SVG path's `Z` off. `brochures/04`'s chevrons are a three-point `moveTo`/`lnTo`/`lnTo` stroked 5pt and 6pt round-capped; closed, each would draw as a triangle. Measured against Word's page 2, the chevron spans rows 27-62 against Word's 28-61 and the headline under it 81-115 against 80-115, which also settles the effectExtent reservation above (without it the chevron line is 4.4pt short).
- **Colour resolution**: `ExtractFirstFillColor` resolves `a:srgbClr`, `a:sysClr` (via its cached `@lastClr` — `@val` names a host UI colour) and `a:schemeClr`, applying each one's `lumMod`/`lumOff`/`tint`/`shade` children. Dropping those turned Word's "Lighter 80%" tints back into the saturated base colour, and an unrecognised `a:sysClr` fell through to black.
- **Drop shadows**: `ReadOuterShadow` reads `a:effectLst/a:outerShdw`, turning `@dist` (EMU) and `@dir` (60,000ths of a degree, clockwise from +x in screen space) into an x/y offset. The circle-cropped photos on `menus/07` sit on one. What it looks like is below.
- **Crops**: a picture's `a:srcRect` is read by `ReadCrop` onto `GroupShape.ImageCrop`, and composes with the `pic:spPr` crop shape (the ellipse) rather than replacing it. Skia and ImageSharp have a source-rectangle API and use it; the PDF backend and the HTML exporter have none, so `ImageCrop.Expand` gives them the enlarged rectangle the whole image must occupy for its visible sub-rectangle to land on the shape's box, which they then clip back. A rect picture only needs that clip once it is cropped.
- **Outline dashes**: `LineDashReader` reads `a:ln/a:prstDash` and `a:custDash` onto `GroupShape.LineDashPattern` (and the floating paths onto `FloatingShapeElement.LineDashPattern`) as on/off lengths in multiples of the line width (Floating Shapes, dashes). `ShapeStroke.DashLengths` scales them by the stroke, and each painter strokes them: Skia through `SKPathEffect.CreateDash`, ImageSharp through a `PatternPen`, the PDF through `XPen.DashPattern` with a flat cap. Until 2026-10-12 only line connectors were dashed; a dashed outline on a box, a freeform or a group member was drawn solid. 30 pages came closer to Word.
- **Effect extents and the compatibility mode (Word-probed 2026-10-12, `_probe_arrowpos`, `_probe_arrowmode15` / `14` / `12`)**: the line reserves the group's extent plus its `wp:effectExtent` edges in every mode (a second arrow starts 75.4pt after the first: the extent and its two side edges). Where the group is DRAWN inside that frame depends on the mode. In modes 14 and 15 it is drawn at the inner box, its ink from x=72.0, y=94.6 for a group alone on a line at a 72pt margin. In mode 12, and in a document that declares no mode, it is drawn its left and top effect edges further in again: x=85.4, y=106.6 for edges of 13.5pt and 12pt, so the ink runs past its frame on the right and at the foot. Wrapping the drawing in `mc:AlternateContent` makes no difference. `ParseInlineShapeGroupRun` records the move as `InlineShapeGroup.DrawOffsetXPoints` / `DrawOffsetYPoints` and `Fragmenter.MapImages` adds it. A lone shape moves the same (2026-12-24: 109.9 and 119.5 in mode 12 against 97.9 and 101.5 in mode 15, for edges of 12pt and 18pt), and the text after either starts in the same place; `inline_shape_arrows` (no mode declared) went from a page distance of 3.86 to 0.47, and business-plans/12, the same arrows in mode 15, did not move.
- **A lone shape's rotation**: a single inline `wps:wsp` (no group) turns by its own `a:xfrm/@rot` about the centre of its extent, as a group does (`ParseInlineShapeRun` sets `InlineShapeGroup.RotationDegrees`, 2026-10-31); the spill is the `wp:effectExtent` the line already reserves. menus/07's mint waves are custGeom rules at rot -4.55° and were drawn level, their right ends 6px low and left ends 13px high of Word's.
- **Group rotation**: `wpg:grpSpPr/a:xfrm/@rot` rotates the whole group — shapes and pictures — around its centre. Each backend applies it as one canvas transform over the group: Skia `RotateDegrees`, PDF `RotateAtTransform`, HTML an SVG `<g transform="rotate(...)">`. ImageSharp pushes the transform too, but its `DrawingCanvas.Apply` (the ellipse-clip path) ignores it while `DrawImage` honours it — so a rotated ellipse-clipped photo is drawn from a pre-clipped standalone bitmap (`GetEllipseClippedImage`) via `DrawImage` instead of `Apply`, and the transform then turns the circle into place.
- **Nested groups**: a member of a nested `wpg:grpSp` is declared in that group's child space, and each group on the way out scales it into its own box and turns it about its centre. `PlaceGroupMember` maps the member through the same accumulated transform the floating path uses (`AccumulatedTransform.Of`) and bakes any turn — the groups', or the member's own `a:xfrm/@rot` — into its outline, restating the outline inside its turned bounds, so the painters need know nothing of it; a line stays a line with its flips saying which way it runs, and a turned picture is a member that says its turn. Until 2026-10-11 the nested transform was dropped: newsletters/03's banner hexagons, which sit in a nested group drawn at 65% (one turned half way round), covered half the photo.
- **Render**: all three backends draw the group inline, on the text baseline. Skia clips pictures with `ClipPath`, ImageSharp masks them with `DrawingCanvas.Apply`, and the PDF backend clips with `XGraphics.IntersectClip`; each then strokes the outline. `PdfTextEngine` floors the line box at `EmptyLineHeight` so a hairline connector rule keeps its paragraph's line — before the group had a line item at all, that height came from the zero-line fallback.
- **Export**: `HtmlExporter` emits an inline `<svg>` whose `viewBox` is the group's child coordinate space, so shape geometry needs no conversion; an ellipse-cropped picture gets a `<clipPath>`. Stroke widths are given in CSS pixels with `vector-effect="non-scaling-stroke"`, which is also what keeps them absolute (above): SVG would otherwise scale a stroke by `sqrt(|det(CTM)|)`, rendering a 0.5pt rule ~65px thick inside a zero-height connector's near-degenerate viewBox. A rule's `<svg>` is as high as its stroke, its own box having no height, and caps are written only where the file declares them (2026-12-24; resumes/19's and menus/03's rules were missing). `MarkdownExporter` emits only the group's pictures and, after the line, the text of its boxes, since Markdown has no vector primitives; `DocumentExportHelpers.IsBlank` takes `vectorShapesRender` so a picture-less group leaves its paragraph blank there but not in HTML.
- **Test**: `brochures/01`, `brochures/04`, `cover-letters/09`, `menus/07`, `menus/09`, `newsletters/03`, `letters/05`, `resumes/03`, `resumes/18`, `inline_shape_arrows`, `inline_group_crop`, `inline_group_rotation`, `InlineStrokedFreeformTests`, `InlineShapeTests`, `InlineTextBoxTests`
- **Rotation**: a text box with an `a:xfrm` rotation lays its content out in its own box and the painters draw it rotated about the box centre with the chrome (`PlacedRotatedGroup`, 2026-09-05) — before that only the chrome turned, and labels/06's "ADMIT ONE" stubs lay flat across their ticket seams

> **Contributors**: `ParseWordArt` and `ParseTextBox` both read the drawing-level `wp:extent` and claim the first `wps:wsp` they find, so they must decline a shape that shares a group with siblings (`HasGroupSiblings`). Word hangs a hidden descriptive text box off the icon circle, and without that guard the text box swallowed the entire icon.

> **What a shadow looks like (Word 16, 28 shapes and pictures in a line of text, alone and in a group, 2026-12-28; `DrawingShadow`, `DrawingShadowTests`).** The same for a shape of any fill, a picture and a text box, turned, mirrored, cut or softened or not:
>
> - It is the outline of everything drawn, fill and line together, in the shadow's colour, as clear as each part is: a half clear fill casts one half as dark, a gradient that clears one that clears with it, a picture with a hole one with a hole, and a line round nothing the shadow of a line.
> - `rotWithShape`, which is on unless it says 0, turns and mirrors the way it is thrown with the shape; with 0 it is thrown the same way on the page whatever the turn.
> - `sx` and `sy` grow it about the point `algn` names, the middle of the foot where it names none.
> - `blurRad` blurs it by a bell curve whose deviation is a third of the radius. Without one its edge is a ramp of about 2px at 150dpi.
>
> A shape's shadow is drawn from its own geometry where that is all it takes (a solid fill and line, no blur), and from a raster backend's picture of the drawing otherwise (`SoftPictures`). HTML writes a `drop-shadow` filter, which cannot grow a shadow.
>
> **An HTML drawing in the line keeps the room the line keeps (2026-12-28, `DrawingExportTests`)**: the effect edges as margins, and a quarter turn's swapped box as margins that make up the difference.

> **AI**: Shadow gaps: a line shape in a line of text casts none, nor does the text of a box with no fill; a perspective shadow (`kx`, `ky`) is drawn unskewed; one a shape has from its theme's effect style (`a:effectRef`) is not read; `innerShdw`, `glow` and `reflection` are not read. Slides' shapes and sheets' keep readers of their own (`SlideShapeParser.HardShadow`, `SoftShadow`).

> **AI**: Markdown emits the whole picture — it can express neither an `a:srcRect` crop, a group rotation, nor a size, so a cropped/rotated group picture exports unmodified, and any `width`/`height`-less SVG renders at the browser's default box (why the icon graphics look oversized in `md_result` snapshots). All shared with the plain inline-image path. A general (non-90°) group rotation grows a picture's bounding box, so it can overrun its group's layout extent, which the raster backends clip to the page but not to the group.

> **Contributors**: The corpus has no substantial `a:srcRect` inside a group — `menus/07`'s only value is a negative `t="-168"`, a 0.17% top letterbox (honoured since negative-srcRect support landed, but visually sub-pixel) — so `inline_group_crop` exists to cover it. It is `menus/07` with a different crop on each of the three photos (30% left, 30% top, and asymmetric), chosen so a swapped axis or a flipped sign fails visibly; `expected_0001.png` is Word's own rendering via `RenderHelper`.


#### Behind / In-front of Text `DONE`

Controls whether floating elements render behind or in front of document text.

- **OOXML**: `wp:anchor` with `behindDoc` attribute
- **Model**: `FloatingImageElement.BehindText`, `FloatingShapeElement.BehindText`


#### Gradients `DONE`

Gradient fills for shapes: along a line, or out from a focus to a circle, a rectangle or the shape's own outline.

- **OOXML**: `a:gradFill` with its stops (`a:gsLst`), and `a:lin` or `a:path` (`path="circle|rect|shape"` with `a:fillToRect`), `a:tileRect` and `rotWithShape`
- **Model**: `GradientFill` on `FloatingShapeElement.Gradient` and `FloatingTextBoxElement.Gradient`: start and end colour, angle, and the two stops' `a:alpha` as `StartAlpha` / `EndAlpha`. A gradient of more than two stops, or whose stops do not sit at its ends, keeps them all in `Stops`, where an eased one (below) has those laid between its colours. One along a path has `Path`, and `Focus` for its `a:fillToRect`; `Tile` is its `a:tileRect`, and `TurnsWithShape` is `rotWithShape`. Stop alpha landed 2026-09-05: labels/04's pale hexagons declare their stops at partial alpha over the page and drew saturated without it; the SVG export emits it as `stop-opacity`.
- **Parse**: `ShapeParser.ExtractGradientFill` reads the stops (sorted by position), `a:lin/@ang` (60000ths-of-degree → degrees) and `a:lin/@scaled`; `ShapeGradientPath` reads the rest. One with neither `a:lin` nor `a:path` runs from left to right.
- **Layout**: `GradientPlacement.Of` works out once, for every painter and the HTML export, where a gradient stands on a shape: a line (`PlacedLinearGradient`), a circle or an ellipse (`PlacedRadialGradient`), or a fan (`PlacedFanGradient`): a linear gradient for each side or edge it runs out to, inside the wedge of the shape that is nearest to it.
- **Along a line**: the stops run between the two points `GradientFill.Axis` gives: on the line through the box's centre in the gradient's direction, only far enough apart that the box's corners take the end colours. Probed in PowerPoint 16 at eight angles, scaled and not (2026-12-24); it had been the box's diagonal at every angle, so a gradient straight across or down never reached its end colours, and the HTML export had the two axes swapped. Word draws the same axis: cover-letters/06's bands match its reference at both ends.
- **Along a path (2026-12-24)**: it drew as a line from left to right. Read off PowerPoint 16's export, pixel by pixel, on grey ramps of two stops and three, boxes of three proportions and some twenty focus rectangles, on and off centre. With `l`, `t`, `r` and `b` the focus rectangle's insets (`r` no more than `1 - l`, `b` no more than `1 - t`), the focus is at `l / (l + r)` across the box and `t / (t + b)` down it, the start of the box where both are 0. No `a:fillToRect` is the middle. The last stop is at the far end:
  - `circle`: the circle through the box's four corners, about its middle. A pixel's place is its distance from the focus over the circle's along the same ray. The size of the focus rectangle plays no part, only the focus it gives. A focus outside the circle (the Office 2007 theme's background has one 80% above the slide) runs to the circle's far side.
  - `rect`: the first stop fills the focus rectangle and the last is at the box's sides, a pixel's place being the furthest along of the four; a side the focus rectangle reaches plays no part.
  - `shape`: the same to the edges of the shape's outline, from the outline drawn in about the focus to `1 - l - r` of its width and `1 - t - b` of its height. PowerPoint does not follow the outline of a freeform, nor of 73 of the presets (most arrows, ribbons, braces and callouts: `ShapeGradientPath.circular`), and draws `circle` in them. A can's body runs to its own edges, not to the whole can's.
- **The box and the turn (2026-12-24)**: the box of every gradient, one along a line too, is the bounds of the shape's outline, which for a callout reach to the end of its tail, not the box its `a:xfrm` gives. An `a:tileRect` with negative insets reaches beyond it, except for `path="shape"`. A gradient turns and flips with its shape; with `rotWithShape="0"` it stays level, over the bounds of the outline as it stands turned. A shape that says `useBgFill` shows the part of the slide's gradient it stands on, turned or not.
- **A gradient over a part of the shape (2026-12-24)**: an `a:tileRect` with positive insets is a gradient over that part, repeated to fill the rest, each repeat the mirror image of its neighbour. `flip` plays no part: `none`, `x`, `y` and `xy` draw alike in all three programs. A line is carried on past its ends, back and forth; insets that pass each other (60% and 60%) run it backwards from 60 to 40%, and ones that meet leave the average of its colours. A rectangle's is mirrored across and down by the part, with the focus where it is on the shape rather than on the part. A circle's goes through the part's corners, and what repeats is the square round the circle, the last stop filling its corners; from a focus outside the circle the gradient also runs to its near side. `path="shape"` takes no notice of the part. 43 shapes compared with PowerPoint's export: the mean difference is up to 0.4 levels for a line, 1.4 for a rectangle and 2.1 for a circle, which PowerPoint itself cuts short beside a focus on the circle (3.1). A repeated path is drawn a piece at a time (`GradientPlacement.Repeated`), and as its average colour past 5,000 pieces, which a circle over a twentieth of the shape comes to.
- **Between the colours (2026-12-24)**: `GradientBlend`, in documents, slides and sheets alike. A gradient from one opaque colour to another, or out to a second colour and back to the first, is not blended plainly: the colours are mixed as light (gamma 2.2) and the share of the second follows the area under a bell curve cut off at two standard deviations either side (GDI+'s sigma blend). Halfway from black to white is 186, where a plain blend gives 128. Probed with 58 gradients, along lines and paths, drawn by Word 16, PowerPoint 16 and Excel 16, which agree on every one:
  - Eased: two stops at 0 and 100%; three stops at 0, anywhere between and 100% whose first and last colours are the same, each side a curve of its own.
  - Mixed as light but not eased: the same three stops along a path, where the share runs evenly from stop to stop.
  - Plain sRGB, the opacity included: three colours (one level's difference between the ends is enough), four stops or more, a stop short of an end, an end said twice, and any opacity that does not come to 255 of 255 (99.85% does, 99.8% does not).
  - PowerPoint's export of a line from one colour to another is within half a level of the curve. The stops are laid where a straight run would stray more than a level from it: 5 for a pale gradient, about 20 for red to blue. Until 2026-12-24 slides had an approximation up to 8 levels off, and documents and sheets the plain blend.
  - What Word PRINTS differs from what it shows, and the XPS the references are made of is printed: a colour between two others along a line is at 50% wherever the document puts it, and the first stop does not fill the focus rectangle of a `rect` or `shape` path but only its focus. Word's screen agrees with PowerPoint and Excel in both, and is what Morph draws.
- **Render**: Skia's two-point conical and linear shaders, ImageSharp's `RadialGradientBrush` and `LinearGradientBrush`, SVG's `radialGradient` and `linearGradient` and the PDF's own shadings. A fan is a polygon for each piece under the shape's clip, or in ImageSharp a brush of its own (`FanGradientBrush`). ImageSharp blends its stops with the opacity multiplied in, up to 30 levels from Office's between two stops that differ in both colour and opacity, so sixteen more stand between those (`ImageSharpPainter.ColorStops`). Against PowerPoint's export of 21 path gradients the mean difference inside the shapes is under 1 level of 255 with Skia and under half a level with ImageSharp and SVG, 6 at most; the PDF's, read by PDFium, is 1.1.
- **Test**: `GradientBlendTests`, `GradientPlacementTests`, `PathGradientPaintTests` (all five outputs), `PathGradientTests`, `PaintedFillTests`, `SlideFillTests`; `luminous`, `business/04`, `menus/02`

> **AI**: Word prints the repeats of a path unmirrored, and shows them on the screen mirrored, as here. PowerPoint cannot draw a slide with a path over a part without a size, whose gradient here runs over the shape. A PDF reader that draws a shading in 256 steps (PDFium does) shows a line repeated ten times and more coarsely. A can filled along its shape from a focus rectangle that is not a point is 2.6 levels off. Theme-coloured stops resolve through `ThemeColors.ResolveColor` so accent colours come through.


#### Pattern Fills `DONE`

A shape filled with one of the 54 preset patterns in two colours: dots, lines, checks, bricks.

- **OOXML**: `a:pattFill/@prst` with `a:fgClr` and `a:bgClr`
- **Model**: `PatternFill` on `FloatingShapeElement.Pattern` and `FloatingTextBoxElement.Pattern`: the preset, and each colour with its own opacity. A slide's table cell has one through its `TableCellProperties.Fill`. `PatternCells` has the 54 cells, 8 pixels by 8.
- **Parse**: `ShapeParser.ExtractPatternFill`, for a slide's shapes, text boxes and background, the theme fill a style points at and the fill a shape takes from its group (`SlideShapeParser`, `ThemeFillStyles`), and for Word's and Excel's shapes and text boxes (`WordShapeFill`, `SheetDrawingParser`). Until 2026-12-24 none was read: a slide's shape took its style's colour, or none.
- **The rules (2026-12-24)**: read off PowerPoint 16's export of all 54 presets at 1280, 1920 and 3840 pixels across, where every cell of a box agreed on every pixel.
  - A pattern pixel is 0.75pt square (1/96 inch), so a cell is 6pt. It grows with the export and never with the shape. At a size that gives it no whole number of pixels each is the average of what it covers (`PatternTile`).
  - The cells stand from the SLIDE's corner, not the shape's: twelve boxes at fractional offsets read on across each other. They do not turn, flip or stretch with the shape or its group.
  - The thin lines corner to corner (`dnDiag`, `upDiag`, `diagCross`) are smoothed: black on white is 21 on a line and 191 beside it. The other 51 are of the two colours only.
  - No `prst` is `pct5`, no `a:fgClr` black and no `a:bgClr` white. Each colour's `a:alpha` is over what is behind the shape: half red over white is FF7F7F.
  - Word draws the same cells, level in a turned shape too (its page metafile, 2026-12-24).
- **Render**: Skia repeats the cell as a bitmap shader, and ImageSharp as a brush (`TiledPatternBrush`; its own `PatternBrush` has nothing between the two colours). The SVG, the HTML export and the PDF repeat a cell of rectangles themselves, so the pattern stays sharp at any zoom. Against PowerPoint's export at 1920 pixels across no pixel is more than 1 level of 255 off on Skia and ImageSharp; the mean is 0.7 on the SVG and 1.5 on the PDF, whose readers smooth the cell's edges themselves.
- **Test**: `PatternCellsTests`, `PatternTileTests`, `PatternFillPaintTests` (all five outputs), `PatternFillTests`, `PaintedFillTests`. No corpus input holds one.

> **AI**: A slide's table cell and its table take a pattern as a shape does (Slide table fills, above). Excel is unprobed and takes PowerPoint's cells and size. The size Word prints a pattern at is unmeasured: its metafile draws a hatch in the device's pixels.


#### Complex Shapes (Bezier/Path) `DONE`

Shapes defined by custom geometry paths with curves and arcs.

- **OOXML**: `a:custGeom` with `a:avLst`, `a:gdLst`, `a:rect` and an `a:pathLst` of `a:path` (`w`, `h`, `fill`, `stroke`) containing `a:moveTo`, `a:lnTo`, `a:cubicBezTo`, `a:quadBezTo`, `a:arcTo`, `a:close`
- **Model**: presence detected via `ParsedDocument.Features.HasBezierShapes`. `CustomShapeGeometry` gives `FloatingShapeElement.Subpaths` — the contours of the filled paths, each a flattened polyline in the unit square of the shape's box — and `FloatingShapeElement.Layers`, what the shape is painted in, along with `RotationDegrees` / `FlipHorizontal` / `FlipVertical` from the shape's `a:xfrm`.
- **Paths (2026-12-24)**: PowerPoint 16, Word 16 and Excel 16 agree. Each `a:path` is filled by itself and by the even-odd rule: a contour in another of its path is a hole whichever way the two are wound, the middle of a five-pointed star is empty, and two paths one in the other are both filled, a translucent fill twice where they meet. Every path is filled before the first line is drawn. `fill="none"` leaves a path its line and `stroke="0"` its fill; `lighten`, `lightenLess`, `darken` and `darkenLess` shade the fill as they do a preset's (4472C4 to 8FAADC, 698ED0, 294476 and 375C9E), a gradient's stops alike. A contour with no `a:close` is filled as if it had one and its line left open, whatever the path's other contours do. A path that draws before any `a:moveTo` or after an `a:close`, or a geometry without one that draws, leaves nothing of the shape to see. Contours were filled nonzero as one outline, closed all or none, until then: with the paths, `letters/05`'s dashed arcs no longer close into crescents (its three pages 73 to 12 in mean difference where they changed), and of the 11 corpus pages that moved 7 came closer to Office's and 4 went a pixel's edge further.
- **Pictures (2026-12-28, `PictureInPathsTests`)**: a picture that fills a shape, or is cut to one, fills each of its paths by itself, by the even-odd rule, and is shaded as the path's `fill` shades a colour; `fill="none"` shows none of it, and what a path covers outside the shape's box, a callout's tail, shows as well. All three programs draw both kinds alike (Word 16, 2026-12-28). `FloatingShapeElement.Parts` gives the painters one filled contour set for each path. Where the paths are one and unshaded, HTML cuts an `<img>` by a CSS `polygon()`, with the contours wound by `ContourNesting` and run together into one. A picture with more to it is an `<svg>` (`HtmlExporter.IsDrawn`): one of several paths or shades, one cut to a polygon with a line or a shadow, which that would cut off too, and one with a dashed line or corners that are not square. The picture runs over the extent of the filled paths and not over the shape's box, and a tile is aligned in that extent, in PowerPoint 16, Word 16 and Excel 16 alike (outlines of a corner and of the middle of their box, 2026-12-24): `BlipReader.OverOutline` folds that into the picture's crop and the tile's offsets, for a picture cut to a geometry or a preset and for a shape filled with one, floating, in a group or in the line, and the painters know nothing of it. No corpus page moved, since every outline there reaches the sides of its box.
- **The line round a picture that is cut (Word 16's XPS, all 185 presets it can cut one to and freeforms of one path and of several, 2026-12-28; `CutPictureLine`, `EvenOddOutline`, `CutPictureLineTests`)**: each stroked path has a line of its own, and every line is over every fill. A contour that closes is moved out by half the line's width from what its path covers, into its holes as well, with sharp corners up to a mitre of 8, and that is stroked with the line's own join. So nothing of the line is on the picture, or shows through a clear one, and a five-pointed star drawn in one stroke has a line of ten sides outside and one of five in its empty middle. A contour that is left open has such a line all round it, half the line's width past each end. A path with `extrusionOk="0"`, the inner lines of most presets of several paths (`centred` in `PresetShapes.txt`), is stroked along its middle, as every line of a shape is. The line round a picture in a group is laid the same way, floating or in a line of text.
- **Guides**: `ShapeGuides` works out `a:avLst` and `a:gdLst` in turn, and a coordinate, a radius, an angle or a side of `a:rect` is a number or a name. The names (`w`, `hc`, `ssd8`, `3cd4`, …) and the operators were read off bars drawn to each guide's length in PowerPoint 16, Word 16 and Excel 16 (2026-12-24), which agree: `*/` and `+/` with nothing to divide by leave the number undivided, `pin` looks at its lower bound first, `at2` takes x before y, `mod` is the length of three numbers, a name given again is the later number from there on (Office's own names too), and numbers on the way are not rounded. A guide sees only those before it, so none can go round in a circle; Office will not open a file with one that names a later one, and here it reads as 0. A geometry is worked out at the size the shape is drawn at, in a stretched group too; a sheet printed at a percentage is worked out before it.
- **Arcs**: an `a:arcTo` begins at the point the path is at, which lies in the direction `stAng` from the ellipse's centre as it is seen, and goes `swAng` round from there, no further than once round (450° and 720° draw a whole ellipse), the other way below zero. A radius of 0 goes straight along the other axis, and one below zero turns the ellipse about and still goes the way the swing says: radii of −40 and 40 draw three quarters round for a quarter's swing. An arc is worked out in its path's own grid and stretched with it. A path without a `w` or an `h` (or with 0) is in the shape's own units along that axis. A shape with an arc in it was its bounding rectangle until 2026-12-24, and one of a Word group was not drawn.
- **Text**: a shape's text is set in its geometry's `a:rect`, which is in the shape's own units whatever grid its paths have and may reach outside the box, with the body's insets inside it. A rectangle without a size is taken for the whole box: Word shows no text in one, and PowerPoint one line that runs on from the corner.
- **Render**: `CustomShapePath` works out an `a:path`, starting a new contour at each `a:moveTo`, and flattens its curves and arcs into chords of the size the shape is drawn at, none longer than 4pt and never fewer than 12 to a curve or to a quarter turn. Word's and Excel's curves had 12 whatever their length until 2026-12-24, and a page-wide wave drew as facets: with the size, 26 corpus pages moved closer to Word's and 9 further, the 9 by where an edge falls inside a pixel. Each layer is a shape of its own by the time it is painted (`FloatingShapeElement.Parts`): the painters fill its contours by its rule (`EvenOdd`) through `BuildPolygonPath` (Skia `SKPath`) / `BuildPath` (ImageSharp `PathBuilder`) / `BuildShapePath` (PDF), applying flip-then-rotate-then-translate around the bounding-box centre, and the HTML exporter emits one `M…L…Z` sub-path per contour. Keeping the contours separate is what reproduces multi-piece line-art (e.g. a leaf-cluster silhouette) instead of fusing them into one self-crossing blob. `ShapeParser.IsDecorativeShape` only filters degenerate thin-line aspect ratios.
- **Bounds**: a coordinate is held within 100,000pt of the shape and a curve to 128 chords, and a guide that comes to no number is 0.
- **Test**: `CustomGeometryTests`, `GeometryPathTests`, `ExtractPolygonPointsTests`, `PictureFilledShapeTests`


#### Preset Shape Geometry `DONE`

Built-in shape outlines beyond rect/ellipse/line (`a:prstGeom` presets).

- **OOXML**: `a:prstGeom/@prst` with `a:avLst/a:gd` adjust values
- **Model**: every preset of `ST_ShapeType` is defined in `PresetShapes.txt`, a file of its own small notation (its head says how it reads): the handles and what they are when a document sets none, guides worked out from them, the paths, and the rectangle the text stands in. `PresetShapeDefinition` reads it, `ShapeFormula` works its expressions out at the shape's size, and `PresetShapePath` flattens the arcs and curves (3° a chord, 11.25° for a corner). `PresetShapeGeometry.TryBuild` gives the outline as the normalized unit-square contours an `a:custGeom` parses into; it is null for a rectangle, an ellipse and a straight line, which the painters draw themselves.
- **Shapes of several paths (2026-12-24)**: a can has a paler lid, a cube a darker side, a bracket a fill with no line and a line that is open, a smiley a mouth. `TryBuildLayers` gives those as `ShapeLayer`s, bottom first, each filled or stroked or both, open or closed, with the shade of its fill; `FloatingShapeElement.Parts` makes a shape of each, so the layout places one `PlacedShape` a layer and no painter knows of them. An inline shape or a member of an inline group is one `GroupShape` a layer. PowerPoint fills a 4472C4 shape's lighter and darker faces 8FAADC and 294476 (two fifths of the way to white and black) and the less light and less dark ones 698ED0 and 375C9E (50/255) (`HexColor.Shaded`).
- **Text**: a shape's text is set in its preset's text rectangle, in from which the body's own insets are taken (`PresetShapeGeometry.TextInsets`): the shaft of an arrow, the square inside an ellipse. PowerPoint, Word and Excel all do so. An `arc` and a `blockArc` set theirs in the whole box, where PowerPoint takes the arc's own extent.
- **Evidence**: all 187 presets were laid over PowerPoint 16's picture of them at 192 dpi, wide and tall and with their handles at 160% and 45% (610 shapes): with a pixel allowed for where an edge lands, no shape differs in more than 2.2% of its pixels, and five in six in less than 0.5%. The text rectangles are within 0.3pt of `TextRange.BoundLeft` and its fellows, but for a gear's with its handles moved (up to 5pt). Word 16's PDF of eight of them, floating, inline and grouped, has the same outlines and shades.
- **Test**: `PresetShapeTests`, `WordPresetShapeTests`, `SlidePresetShapeTests`; `newsletters/03` / `labels/04` (hexagons), `labels/10` (stadium roundRects), `cards/02` (plaque + star5), `letters/10` (frame), `menus/07`/`menus/09` (octagon, plaque), `simple-corporate-yellow-standard-invoice` (flowChartDocument), `invoice-accessibility-guide` (leftBrace)

> **AI**: Until 2026-12-24 fourteen presets were built and any other filled its box. To put one right, change its lines in `PresetShapes.txt`; nothing else names a preset.


#### 3D Effects `DONE`

Three-dimensional effects on shapes (bevel, depth, rotation).

- **OOXML**: `a:sp3d`, `a:scene3d`
- **Model**: presence detected via `ParsedDocument.Features.Has3dEffects`.
- **Render**: shapes carrying `a:scene3d` / `a:sp3d` render their 2D base geometry (fill, outline, text) without the 3D extrusion or lighting. The transform's only visible effect on most templates is a soft shadow + slight bevel, which the existing flat render approximates closely enough that the page layout doesn't shift.

> **AI**: True 3D projection (extrusion, perspective camera, lighting model) is a substantial feature on its own and not in scope for a document-to-image converter; a 2D fallback is the documented behaviour and matches Word's "Print to PDF" path on machines without GPU acceleration.


#### Connectors `DONE`

Lines connecting shapes (straight, elbow, curved).

- **OOXML**: `wps:cxnSp` (connection shape)
- **Model**: presence detected via `ParsedDocument.Features.HasConnectors`.
- **Render**: connector shapes are dropped from the rendered output — the same 2D fallback as 3D Effects: the surrounding diagram (typically a SmartArt or shape group) carries enough fill/outline structure that the missing connector lines are visually inconspicuous on most templates. The presence flag remains so consumers can detect documents whose layout depends on connectors.

> **AI**: True elbow/curved-connector routing requires solving an avoidance pathfinding problem between the connected shapes, which is outside the scope of a render-only pipeline. The corpus has no scenarios with bare `cxnSp` shapes (only `cxnSpLocks` protection elements), so a straight-line approximation can't be visually validated yet — leaving the renderer as a no-op avoids introducing unverified geometry.


#### Legacy VML Shapes `WONTFIX`

Word 2007-compat VML markup used by older documents and inside `mc:Fallback` branches. **Not planned.** VML is the pre-DrawingML vector format kept around as a fallback for `mc:Fallback` blocks and legacy `w:pict` content. Modern Word always emits a DrawingML version inside the matching `mc:Choice`, which Morph already consumes — so the `mc:Fallback` VML is redundant for any document round-tripped through a 2010+ build of Word. The only documents that would benefit are pure Word-2007-era files plus a few form-control overlays, neither of which is in scope. Re-implementing a parallel VML pipeline (CSS-like positioning, `o:spt`-driven preset geometry, separate fill/stroke/shadow vocabulary) is a substantial effort with diminishing returns.

**Legacy VML pictures are read (2026-12-25, `DocumentParser.VmlPictures.cs`)**, because Word wrote every picture so before 2007, and still draws one it reads out of an RTF file so. A `v:shape`, `v:rect`, `v:roundrect` or `v:oval` with a `v:imagedata`, alone in a `w:pict` or in a `v:group`, is a picture in the line at its place in the run, or one that floats under `position:absolute` (`OlePreviewParser.Float`); one with a DrawingML twin, a watermark's and one that has a `v:textbox` are left to what draws those. `OlePreviewParser.Picture` reads the crop (`cropleft` and the rest, in 65536ths or as a share), `grayscale`, `bilevel`, `gain`/`blacklevel` (the washout's `19661f` and `22938f` are DrawingML's brightness of 70% and contrast of -70%, drawn alike), `chromakey`, the style's `rotation` and `flip`, the stroke, and the outline of an oval or a rounded box, whose corners take `arcsize` of the shorter side, 0.2 where it says nothing. Read off Word 16's PDF of 60 such pictures:

- VML turns a shape and then mirrors it, so one mirrored one way turns the other way round: `rotation:30;flip:x` is what DrawingML's `flipH="1"` turned by -30 degrees is.
- One in the line is cut neither to an exact line nor, turned, to its paragraph (`Run.InlineImageUncut`), where a DrawingML picture is cut to both. Turned, it takes the room of its turned bounds, with the picture at the top left of that, and hangs from the line's top.
- A line is drawn round one that floats, outside a picture's own frame (`o:spt="75"`) and centred on the edge of any other shape, and never round one in the line. `chromakey` does nothing to a metafile. `visibility:hidden` hides one that floats, and not one in the line.
- A metafile draws only its marks, and shows the shape's fill between them. The same fill under a raster picture with clear parts is not drawn.

No corpus document carries a bare VML shape — every `w:pict` outside an OLE object or a watermark sits in the `mc:Fallback` of a DrawingML `mc:Choice` (checked 2026-10-30 with an XML parse; a regex that strips `mc:AlternateContent` non-greedily mistakes the nested one a `wp14` position writes inside the drawing for the end of the block, and reports the Fallback's `v:line`s as bare). A shape missing beside its Fallback VML is a DrawingML defect, not a VML one.

The watermark feature already extracts the small VML subset Morph cares about (`v:shape` carrying `PowerPlusWaterMarkObject` / `WordPictureWatermark` / `WordTextWatermark` ids); see Watermarks for the special case. A legacy VML text box's text, fill and outline are read too (see Floating Text Boxes), but not its shape.

**Legacy VML WordArt** (`DocumentParser.VmlWordArt.cs`) is read too, because Word still writes its text watermark that way: a floating `v:shape` whose `v:textpath` is on (from the shape or its `v:shapetype`) becomes a `FloatingWordArtElement` — placed by `OlePreviewParser.Float`, turned by its style's `rotation` (`RotationDegrees`), filled as `OlePreviewParser.Fill` reads it with `v:fill opacity` folded into the colour as `AARRGGBB` (an unfilled shape is a transparent fill, so the drawers' default black never applies), stroked from `v:stroke` / `strokecolor` / `strokeweight`, its font from the textpath's CSS (`font-family`/`font-size`/`font-weight`/`font-style`, or the `font` shorthand, whose family runs from after the size to the end). With `fitshape` the text is the `Plain` envelope, stretched to the shape; without it the text keeps its own size, centred. Only plain text: a curved Word 2003 WordArt's path (another `o:spt`) is not followed, and an inline VML WordArt or one in a `v:group` is left out. With no raster backend the PDF draws the text's outline as vector paths (`PdfWordArtDrawing`), without its effects.

- **OOXML**: `v:shape`, `v:shapetype`, `v:group`, `v:line`, `v:oval`, `v:rect`, `v:roundrect`, `v:polyline`, `v:textbox`, `v:imagedata`, `v:fill`, `v:stroke`, `v:shadow`, `v:formulas`, `v:path`, `w10:wrap`, `w10:anchorlock`, `o:fill`, `o:lock`
- **Spec**: [VML Reference](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odraw/)
- **Workaround**: documents that need VML rendering can synthesize an equivalent DrawingML representation upstream rather than relying on Morph to teach the renderer a second drawing language


### 6.3 WordArt


#### WordArt Text with Effects `DONE`

Decorative text with fill, outline, shadow, reflection, and glow effects.

- **OOXML**: `wps:wsp` with WordArt-style text and `a:effectLst`
- **Model**: `WordArtElement`, `FloatingWordArtElement` (both implement `IWordArtVisual`)
- **Parse**: `DocumentParser` — WordArt extraction
- **Render**: `SkiaPageRenderer` / `ImageSharpPageRenderer` — `RenderWordArt` (warps + effect layers). The PDF backend has no vector WordArt path: it embeds the shape as a transparent PNG produced by an optional raster backend, so a PDF gets the same warps/effects as the PNG output.
- **Test**: `wordart/`, `wordart-envelope/`, `wordart-astral/`

> **Contributors — the envelope warps step per rune, not per UTF-16 code unit.** Fade and Triangle
> are the only warps that reach the per-glyph loop in `TryRenderWordArtEnvelope`; Inflate / Deflate /
> CanUp / CanDown are claimed earlier by `TryRenderWordArtPathWarp`, which outlines the whole string
> at once and is surrogate-safe by construction. That loop used to split with `text[i].ToString()`,
> which cleaves a supplementary-plane character into two lone surrogates: neither backend draws
> the glyph for those (measured — Skia draws nothing, ImageSharp an empty box for each half), yet
> both still consumed an iteration, so a 5-glyph label counted 6 and `t = i / (glyphCount - 1)`
> scaled every glyph against the wrong denominator.
> `wordart-astral` pins it with U+10780 at each position against an all-BMP control; see its
> `notes.md` for the measured per-row bands and for why a fixture built on `textInflate` proves
> nothing.
>
> **Contributors — inline WordArt in a cell keeps its paragraph's spacing (2026-11-28).** The box stands where its paragraph would, so the gap before it is the larger of the previous paragraph's after and its own before, and its own after separates it from what follows, in a cell as in the page flow (`PlaceWordArt`): the Fragmenter's cell arm and `TableHeightCalculator` had both charged the previous after and then started over from nothing. wedding/08's ampersand badge (an inline oval holding a text box, which was read as WordArt until 2026-12-24, in a Normal paragraph with 8pt after) stood flush on the Title under it, everything below 18px high; Word leaves the 8pt (XPS: the badge foot at 254.6pt, the Title's line at 262.8). `TableRowHeightRulesTests` pins the measure.
>
> **Contributors — inline WordArt is placed by its paragraph's alignment.** `ParseWordArt` emits the
> element as a SIBLING of its paragraph rather than a run inside it, so the paragraph's `w:jc` does
> not reach it on its own. `WordArtElement.Alignment` carries it, and every backend offsets the box
> within the content width (clamped at 0 so an over-wide box still starts at the left). Without it a
> centred WordArt always drew at the content-box left edge: `wordart-envelope`'s stack sat ~27px left
> of Word's, and brochures/08's logo frame 43px left. Landing it measured **−0.1101 AE / +0.0591
> SSIM** across `wordart`, `wordart-envelope`, `wedding/08` and `brochures/08`.
>
> **Contributors**: `ParseWordArt` takes a shape only when its text is warped, in a line of text as when it floats: anything else is a text box (`ParseTextBox`, and `ParseInlineTextBoxRun` in a line; Floating Text Boxes). Until 2026-12-24 it took every inline box, one line of its text in the first run's look, with `Box*` properties on `WordArtElement` for its frame; those went with it. What the corpus had taught that path holds for boxes: menus/03's "EVENT INTRO" labels carry no run properties and take their 10pt white from the Heading1 to Normal chain, wedding/08's `&` badge is white purely through a `fontRef` of `lt1`, and `w:color w:val="auto"` does not count as a colour of the run's own (The colour of a box's text). `InlineTextBoxStyleTests`. Effects parsed: shadow, reflection, glow, outline (color, width and join, a bevel where it names none), fill color. The raster backends draw styled text with effect layers directly. The PDF backend rasterizes each WordArt shape (`SkiaWordArtRasterizer` / `ImageSharpWordArtRasterizer`, discovered reflectively by `WordArtRasterizerFactory` — Skia preferred, then ImageSharp) into a transparent PNG at 300 DPI via the core `IWordArtRasterizer` contract (`WordArtRasterization.cs`) and embeds it at the shape's box. When neither `Morph.Skia` nor `Morph.ImageSharp` can be loaded, or `PdfExportOptions.RasterizeWordArt` is false, it falls back to the shape's plain text. The rasterizer reuses the full page renderer on a single-element transparent page (`RenderContextBase.TransparentBackground`), so the embedded image is pixel-identical to the raster backends' inline WordArt.


#### WordArt Transforms `DONE`

Text warped into decorative shapes (arch, wave, chevron, etc.).

> **Envelope warps stretch the text's ink box between the preset's two guides (2026-10-11).** Every preset other than the arches and the circle is an envelope: a top and a bottom guide path drawn in the shape's text rect by the formulas of the format's `presetTextWarpDefinitions`, with the text stretched between them. `WordArtEnvelope` holds the guides for 28 presets (plain, stop, triangle and its inverse, both chevrons, the four waves, inflate and deflate and their one-sided forms, both cans, the four fades, both slants, both curves, both cascades), their first adjust value (`a:avLst`, read by `ParseTextWarpAdjust`) pinned to the definition's range, and `Warp`, which both raster drawers feed the line's outline as polylines. Word-probed on `_probe_warp_a` / `_probe_warp_b` (400 × 100pt boxes behind a hairline outline, black Arial under each preset, ink read against the box per column). What is stretched is the INK box of the line, not its font box or its advance width: under `textPlain` "HHHH", "xxxx", "gggg" and "Hxgy" each span 0.001–1.001 of the width and 0.005–1.003 of the height, at 36pt and at 12pt alike, leading and trailing spaces not counted, and with the default insets the same text spans 0.019–0.983 by 0.038–0.965, which is the text rect. Read at every eighth of the width, the edges of a row of capitals follow the definitions to within the 1% the sampling window allows for slant, triangle, wave, inflate, deflate and both cans; a can's arcs are the definition's ellipse taken by x, not by arc length. The drawers had laid chevron, wave and slant text along a path at its declared size and scaled fade and triangle glyphs one by one, so a 36pt line stood at 180px in a box Word fills at 430. Two paragraphs in one shape share one envelope, each line keeping its own place in the joint ink box; the model carries one line, so that case is not drawn. The HTML export bends the same way (2026-10-31): `GlyphOutlines` reads the face's TrueType outlines (`glyf`/`loca`, composites included) without a backend, `HtmlWriter.EnvelopePath` warps the line's outline through `WordArtEnvelope.Warp` and writes it as one SVG path, where the text had been stretched straight across the rect. A face with CFF outlines has no `glyf` and keeps the stretched text.

> **`textCircle` is the arch construction on the whole ellipse (2026-10-11).** `WordArtArch.Place` runs it clockwise from the ellipse's left end, so centred text sits about the right end reading downward and left-aligned text climbs from the left. The scale takes the LONGER side of the text rect where an arch takes the width: 36pt Arial draws at 30.73pt in a 300 × 300, a 300 × 150 and a 200 × 300 box alike (`_probe_circle_*`, glyph em, origin and turn read off the XPS). Impact in a square box and Arial in an oblong one land within 0.7pt and 0.3° of Word's glyphs. Arial in a SQUARE box does not: Word sets it about 3.7° back along the path with its glyphs 2.7% closer at 36pt and 0.6% at 18pt, unexplained and unmodelled.

> **A WordArt box keeps its paragraph's spacing and alignment wherever it lands (2026-10-11).** A box carried to a fresh page keeps its space-after (`Fragmenter.PlaceWordArt` noted it ahead of the move, and the new page started without it: `wordart`'s wave stood flush on the chevron under it), and a box in a table cell stands where its paragraph's `w:jc` puts it, as in the page flow (`wedding/08`'s centred ampersand badge stood 43pt left of the names).

- **OOXML**: `a:prstTxWarp` with `prst` attribute
- **Model**: `WordArtElement.Transform` — `WordArtTransform` enum; `WarpAdjust` for the preset's first adjust value

Supported presets (32, each mapped from its own `prst` name by `DocumentParser.textWarpPresets`):

| Transform | Preset | Drawn by |
|-----------|--------|----------|
| None | `textNoShape` | flat text |
| ArchUp, ArchDown | `textArchUp`, `textArchDown` (and the `Pour` forms) | `WordArtArch`: glyphs along half the ellipse |
| Circle | `textCircle`, `textCirclePour` | `WordArtArch`: glyphs along the whole ellipse |
| Plain, Stop | `textPlain`, `textStop` | `WordArtEnvelope` |
| Triangle, TriangleInverted | `textTriangle`, `textTriangleInverted` | `WordArtEnvelope` |
| ChevronUp, ChevronDown | `textChevron`, `textChevronInverted` | `WordArtEnvelope` |
| Wave, WaveInverted, DoubleWave, DoubleWaveInverted | `textWave1`, `textWave2`, `textDoubleWave1`, `textWave4` | `WordArtEnvelope` |
| Inflate, InflateTop, InflateBottom | `textInflate`, `textInflateTop`, `textInflateBottom` | `WordArtEnvelope` |
| Deflate, DeflateTop, DeflateBottom | `textDeflate`, `textDeflateTop`, `textDeflateBottom` | `WordArtEnvelope` |
| CanUp, CanDown | `textCanUp`, `textCanDown` | `WordArtEnvelope` |
| FadeRight, FadeLeft, FadeUp, FadeDown | `textFadeRight`, `textFadeLeft`, `textFadeUp`, `textFadeDown` | `WordArtEnvelope` |
| SlantUp, SlantDown | `textSlantUp`, `textSlantDown` | `WordArtEnvelope` |
| CurveUp, CurveDown | `textCurveUp`, `textCurveDown` | `WordArtEnvelope` |
| CascadeUp, CascadeDown | `textCascadeUp`, `textCascadeDown` | `WordArtEnvelope` |

A preset with no entry (the rings, the button, the multi-line deflate-inflates) is drawn unwarped.

> **AI**: Spec tests `WordArtTransformTests`, `WordArtEnvelopeTests` and `WordArtArchTests` cover the parsing and the geometry. To add a preset, add it to the `WordArtTransform` enum, map its `prst` name in `DocumentParser.textWarpPresets`, and give `WordArtEnvelope.At` its two guides (and `WordArtEnvelope.Covers` its name) from the preset's definition; neither raster drawer needs touching.

> **Contributors — the arches (`textArchUp` / `textArchDown`) are Word-probed.** `WordArtArch` holds the
> geometry and both raster drawers place every glyph through it (`TryRenderArch`); the PDF embeds the
> Skia raster. The rules were read off Word's XPS glyph transforms (em size, baseline origin, rotation) in
> `_probe_arch`: 32 boxes varying the box width and height, the font size, the face (Impact and Arial),
> the text length and the alignment.
>
> - **The text is drawn smaller than declared**, by `W' / (W' + 2·ink)`: the text rect width over that
>   width plus twice the text's ink height at the declared size. 36pt Impact in wordart's 432x108pt box
>   draws at 31.25pt, and the rule lands within 0.05pt on every probe. The box height plays no part.
> - **The path is the half ellipse inscribed in the text rect** (the box less its `bodyPr` insets, now
>   parsed into `Insets`), scaled by that same factor about the rect's centre: the upper half for an
>   arch up, the lower for an arch down.
> - **The paragraph is laid along the path by arc length**, by the alignment of the text inside the box
>   (`TextAlignment`, the first paragraph's resolved `w:jc`): centred text straddles the apex, and
>   left-aligned text starts at the path's left end.
> - **Each glyph turns to the path's tangent at its centre**, with its baseline `usWinAscent −
>   sTypoAscender` below the path in its own frame. That is 0.218 em on Impact (fitted 0.223) and
>   0.177 em on Arial Bold (fitted 0.178), and it holds across all sizes and texts.
>
> The earlier model was a chord-sagitta circle fitted to the text width. It drew the text at full size
> on a far tighter curve with its baseline on the box top, so wordart's "Arc Text Up" stood 15% too large
> over the subtitle. Known residual: Word draws bold Impact with synthetic bold, which widens every
> advance by about 3% and thickens the strokes. The WordArt drawers never embolden, so the arches run
> about 4% narrow.
>
> **An inline WordArt keeps its paragraph's spacing.** `ParseWordArt` emits the WordArt in place of its
> paragraph, so `WordArtElement.SpacingBeforePoints` / `SpacingAfterPoints` carry the paragraph's
> `w:spacing`. `Fragmenter.PlaceWordArt` takes the larger of the previous after and its own before, then
> leaves its own after for the next block. wordart's arch-up paragraph declares 10pt after. Dropping it
> lifted every warp below the arch, which put "Wavy WordArt" and "Slanted Down" a page early. The line
> itself is exactly the box height: in `_probe_archflow`, consecutive 72pt boxes sat exactly 72pt apart
> at both a 12pt and a 48pt paragraph font.
>
> **A box of WordArt alone in its paragraph takes that paragraph's line, as a picture alone on its
> line does** (`WordArtElement.HostParagraph`, `CanonicalParagraphMeasurer.BoxLine`, 2026-10-27): the
> mark's line floored on the box with its `wp:effectExtent`, and the leading a multiple adds under it.
> business/06's 32.3pt LOGO box (2.2pt of effect extent under it) on a 1.2-spaced 12pt mark takes 37.5pt
> in Word's XPS, where the engine gave it exactly its own height and everything under it sat 5.3pt high.
> At a single-spaced mark the leading is nothing, so the arch boxes above still sit their box height apart.
>
> **HTML export of a warped WordArt (2026-10-28, `HtmlWriter.AppendWordArtSvg`).** An SVG the size of its box: an arch or a circle places each glyph by `WordArtArch.Place`, its advances read off the face, as the painters do; an envelope warp bends glyph outlines, which only the raster backends have, so its text is set straight across the text rect (`textLength`), sized so the face's whole height fills it. Until then every warp exported as a flat line of text at its nominal size.

> **Contributors — an arch draws the bold simulation (2026-10-31).** Bold in a face with no bold of its own (Impact) is Word's simulation in WordArt too: each glyph placed along the arch a pixel of the layout grid wider (`BoldSimulation.AdvancePoints`) and, in the raster drawers, its strokes thickened. "Arc Text Up" runs 302px as Word's does (288 without); "Arc Text Down" and the circle now run about 10px over Word's (they ran 6 and 4px short).

> **The overrun is not the bold (`_probe_archbold`, `_probe_archtext`, 2026-10-31).** With the bold taken off, "Arc Text Down" still runs 7px over Word's at 150 dpi, and the simulation adds 18px where Word's adds 14; "Arc Text Up" matches either way. Word draws each arched text at the size its OWN ink gives `WordArtArch.Scale`, as the raster drawers do: "Arc Text Down", which has no descender, at 31.625pt, "Arc Text Up" at 31.25. Read off the XPS, Word's glyph angles stand within 0.27 degrees of the model's, and no ellipse axes fit the positions better (2.5pt rms at every scale tried), so the path is right; it is the spacing. A text's glyphs stand about 2% further apart on an arch down than on an arch up, as the baseline outside the path predicts ("Arc Text Up" 0.999 of its advances up, 1.019 down; "gyp jqy" 0.988 and 1.007), except "Arc Text Down" itself, 0.993 both ways. Word draws whole-pixel advances on its 120-dpi grid, about 2% a glyph at this size, so one text's spacing does not separate a rule from that rounding; it is left unmodelled.

> **The tighter spacing is a window of sizes, not a rule of the text (`_probe_archscale`, `_probe_archscale2`, 2026-10-31).** The same bold arch down at nine box scales from 0.80 to 1.08, "Arc Text Down" and "Arc Text Up" on each, read as the chord between neighbouring glyph origins over their advances. Outside a few windows the ratio holds steady with size and Morph's own placements (`WordArtArch.Place`, read off the HTML export) match it within 0.3%: "Arc Text Down" 1.0567 / 1.0554 / 1.0540 / 1.0536 / 1.0527 in Word at 0.80 / 0.86 / 0.92 / 0.98 / 1.04 against 1.0593 / 1.0574 / 1.0559 / 1.0547 / 1.0534. Inside one, Word's spacing drops about 2.3% at once: "Arc Text Down" at 0.99, 1.00 and 1.01 (31.575-31.675pt; 1.031) and at 1.08 (31.9pt; 1.030), "Arc Text Up" at 0.92 (30.875pt) and 1.01 (31.3pt). The windows are not monotonic in size and fall at different sizes for the two texts, so no kerning threshold explains them, and Impact carries no `hdmx` widths near these sizes. The `wordart` scenario's box is scale 1.00, inside a window, which is its whole overrun.

> **The windows are not a rule that can be modelled (`_probe_archdense`, `_probe_archdense2`, `_probe_archfine`, 2026-10-31).** Swept over 16 scales at 36 and 72pt, bold and not, and in 0.0025 steps around the scenario's own box, the spacing takes exactly two values: the model's, or that over 1.0217 (bold 1.0214, unbold 1.0217 and 1.0212, at 36 and 72pt alike), while the drawn em moves smoothly. Which one a box gets is not ordered by anything measured: at 36pt bold, scale 0.9975 (em 31.616) is spaced as modelled and 1.0000 (em 31.618) tight, 1.0125 and 1.015 tight around a 1.0175 that is not. Bold flips more often than plain text (seven tight scales of sixteen against two), and the two texts at the same em differ. The ink spans under half the text rect at every scale, so it is not the text failing to fit, and no ratio of Impact's metrics gives 1.0217. A state that a 0.002pt change in size switches is the trace of an iterative fit stopped on a convergence test, which only Word's own arithmetic reproduces; Morph keeps the modelled spacing, which is Word's wherever the fit does not stop short.

### 6.4 Ink / Handwriting

#### Ink Strokes `DONE`

Handwriting and pen annotations with stroke properties and optional pressure data.

- **OOXML**: `mc:AlternateContent` containing InkML (`ink:ink`)
- **Model**: `InkElement` with `InkStroke` collection
- **Parse**: `InkParser.cs` — InkML parsing, brush definitions, stroke extraction
- **Render**: `TextRenderer` — ink drawing
- **Test**: Spec test: `InkElementTests`

> **Contributors**: Each stroke has: color (hex), width (points), transparency (0-255), pen tip shape (Ellipse/Rectangle), pressure data per point. Himetric-to-points conversion. Canvas scaling preserves aspect ratio.
> **Consumers**: Pen annotations and highlighter strokes render accurately. Pressure-sensitive width variation supported.


### 6.5 Charts, SmartArt, & Embedded Objects


#### Charts `DONE`

Embedded chart visualizations (bar, line, pie, area, etc.).

- **OOXML**: `c:chartSpace` in separate `chart.xml` part, referenced via `c:chart` inside an `a:graphicData`.
- **Model**: `ChartModel` (`Parsing/ChartModel.cs`), read by `ChartReader` — the same model and reader a sheet's charts use. An inline chart is a `Run` carrying `InlineChart` (its box is the run's inline extent); an anchored one is a `FloatingChartElement`. Presence is also flagged on `ParsedDocument.Features.HasCharts`.
- **Parse**: `DocumentParser.ParseInlineChartRun` (inline) and `AnchoredChart` (`wp:anchor`, positioned by the anchor as a picture is). An anchored chart in a table cell stays in the cell's content, ahead of its paragraph, where the parser detaches pictures and shapes into `TableCell.Floats`; the layout places it from the cell as it does those (`Fragmenter.ResolveCellFloats`, `CellFloatLayoutTests.AChart_IsDrawnWhereItIsAnchored`), where it had been dropped until 2026-12-17.
- **Render**: composed at layout by `ChartComposer` — bar and column (clustered, stacked, percent; vertical or horizontal), line (standard, stacked, percent), pie and doughnut, area (standard, stacked, percent), scatter, bubble, stock (high-low-close and open-high-low-close), radar (line, marked and filled), surface (3-D and contour), the 3-D bar, line, area, pie and surface charts, and combination charts with a secondary axis, with the title, legend, axes, gridlines, data labels and point markers (`c:marker`: circle, square, diamond, triangle, x, plus, star, dash, dot; by the series' place where it names none) — in every backend. An inline chart is composed when its line is placed (`Fragmenter.MapImages`), into its box on the line, and the painters draw the result (`PlacedImage.Composed`); an anchored one is placed as a body float (`Fragmenter.PlaceChart`). An area or line chart whose value axis crosses between categories (`c:crossBetween="midCat"`, an area chart's default) puts its points on the category ticks, edge to edge, rather than mid-category. A scatter chart's horizontal axis is its second `c:valAx` (the one at `axPos` b or t), scaled from the series' `c:xVal` as a value axis is; a series whose line is `a:noFill` draws its markers alone. A radar chart lays its categories clockwise from twelve o'clock, draws the value axis's gridlines as a web, its labels up the first spoke, and spokes only where the category axis has gridlines (PowerPoint draws none from the axis line). Data labels (`c:dLblPos`) stand right of a line's or scatter's point, centred in an area's band, out along a radar's spoke by a fifth of its radius, and past a bar's end. A combination chart's plots after the first are `ChartModel.Overlays`, drawn over the first's categories in plot-area order; one whose `c:axId` names a value axis other than the first plot's is on the secondary axis, scaled on its own and labelled at the plot's right. A series without a colour of its own takes the one its chart's style has for its `c:idx` (`ChartStyle`), so a combination chart's first line takes the second accent. A bubble chart sizes the largest bubble to a quarter of the plot's shorter side (`c:bubbleScale`), the rest by area (or width), and pads both axes so the bubbles fit; a 3-D bubble is a lit sphere (`ChartSpheres`). A line or a stock chart draws its drop lines (`c:dropLines`), high-low lines (`c:hiLowLines`) and up-down bars (`c:upDownBars`, open where the close is higher), and an area chart its drop lines. 3-D charts (`ChartComposer.ThreeD.cs`) stand in a box (`ChartStage`) seen in perspective, or at right angles where `c:rAngAx` is 1 (`ChartCamera`), every face of them shaded by a light (`ChartLight`), as the note on them below says. A surface is split by value into bands at the value axis's major unit, in `c:bandFmts` colours; a 2-D surface chart is the same as a contour plot. A 3-D or surface chart's value axis is not padded, and a 3-D one steps by half a power of ten up to a range of five of them inclusive. Data labels on a 3-D chart stand where PowerPoint sets them (chart-3d-labels and chart-3d-labels-pie, PowerPoint-referenced): a bar's about the middle of its front face or past its end, a line's right of its point on the ribbon's front edge, a 3-D pie's on its top; a surface chart carries none in Office. A series without a `c:dLbls` of its own takes the plot's, where a chart's Data Labels switch writes them. Bar shapes other than a box (`c:shape`: cylinder, cone, pyramid) are drawn as boxes. A pie of pie or bar of pie (`ofPieChart`, `ChartComposer.OfPie`) draws its second plot's points as one slice of the first pie, "Other", and beside it the second pie or the bar that breaks it out, as the note on them below says; the split is by position, value, percent or `custSplit`, by position probed. A category, axis or label in the system short date (built-in format 14, cached as `m/d/yyyy`) is shown in `ExportOptions.Culture`'s date order (`NumberFormat.Localize`), as Office follows the machine's region; the invariant default keeps `m/d/yyyy`. The scenario suite sets Windows' en-AU (`d/MM/yyyy`), the culture its references were rendered in. A PowerPoint slide's chart frame (`p:graphicFrame`) goes through the same reader and composer (`SlideShapeParser.ParseChart`, a page-anchored `FloatingChartElement`); a legacy MS Graph chart embedded as an OLE object (`p:oleObj`) is not a `c:chart`, and is drawn from the preview picture the object stores, as PowerPoint draws it (`SlideShapeParser.ParseOle`): the `p:pic` blip (inside `mc:Fallback`), else the `v:imagedata` of the VML shape its `spid` names, stretched over the frame's `xfrm`. A raster preview is placed as a picture; an EMF or WMF one is played by `MetafileReader` (polygons, polylines, Béziers, rectangles, ellipses, paths, pens, brushes, fonts, `ExtTextOut`/`TextOut`, 8-bit text in code page 1252; the map modes with isotropic scaling, the fill mode, and a WMF's window over its placeable box; bitmaps, clipping and EMF+ skipped) into shapes and text boxes (`MetafileElements`). `MetafilePlaybackTests` holds the rules, each checked against GDI+ and GDI (2026-12-24). Two are Morph's own: a WMF's map mode and viewport are passed over, where GDI+ obeys a map mode and draws the picture at a size that depends on what it is played on, and a clip cuts nothing off. A damaged file shows what was drawn before the damage, as GDI's does. Only an object with no readable preview leaves the slot blank. Test: `ole-chart-preview/` (a LibreOffice-saved deck whose chart is an MS Graph object with an EMF preview), `MetafileReaderTests`. Its labels are set in Liberation Sans, which `FontHelpers.FontFallbacks` maps to Arial, as Windows does (and Liberation Serif and Mono to Times New Roman and Courier New). A title with no text of its own reads as its one series' name, or as Office's placeholder "Chart Title" over several series. The HTML export composes a floating chart the same way (`HtmlExporter.WriteChart`, 2026-11-01): its bars, slices, rules and markers as SVG shapes in the chart's own viewport, its labels as text boxes where the composer sets them, the whole placed absolutely at its anchor as a floating shape is. A chart in a run goes the same way (`AppendInlineChart`), a pie or doughnut among them since 2026-12-24: it had been written from a second reading of its slices, with neither its title nor its labels nor its legend (business-plans/12's "SWOT" was missing).
- **Test**: `chart_column_line/` (an inline column chart and line chart, Word-referenced), `chart_anchored/` (a page-anchored horizontal bar chart), business-plans/12 (the SWOT doughnut and its title); `ChartHtmlTests`; PowerPoint: `chart-bar-column/`, `chart-stacked-line/`, `chart-pie/`, `chart-pie-of-pie/`, `chart-bar-of-pie/`, `chart-area/`, `chart-scatter/`, `chart-radar/`, `chart-labels/`, `chart-labels-area-radar/`, `chart-combo/`, `chart-bubble/`, `chart-stock/`, `chart-3d-column/`, `chart-3d-pie/` (with a 3-D line), `chart-3d-labels/`, `chart-3d-labels-pie/`, `chart-3d-area/` (with a standard 3-D column), `chart-surface/` (PowerPoint-referenced); 3-D charts: `ChartPerspectiveTests`, `ChartLightTests`, `ChartSurfaceTests`, `ChartDepthLabelTests`, `ChartDepthAxisTests`, `ChartDepthPieTests`, `ChartDepthStepsTests`, `ChartSphereTests`; damaged parts and each setting: `DamagedChartTests` and the `Chart*Tests` of `SpecTests/Charts`

> **Contributors — Word's charts through the sheet chart composer (2026-10-21).** Word charts had been pie and doughnut slices only, with no title, legend or labels, and every other kind left an empty box. They now go through the reader and composer built for sheets, which gave Word documents bar, column and line charts in one step; `chart_column_line` and `chart_anchored` were authored for it, with Word's renders as their references. What reading Word's renders of them added:
> - A title with a manual layout (`c:title/c:layout`) stands where that puts its box, and Word sets the text 2.9pt in and 1.4pt down inside it, the same at 14pt and 36pt (`_probe_charttitle`, read off the XPS); an automatic one is centred 7.4pt down the chart. The title is drawn last, over the plot — business-plans/12's "SWOT" sits in its doughnut's hole, where a plot laid out over the whole chart had painted over it.
> - A point's own outline (`c:dPt/c:spPr/a:ln`) strokes its slice: the SWOT ring's white separators.
> - A line series is keyed in the legend by a stroke of its line, where a column series takes a square swatch.
> - Horizontal bars side by side list their series in the legend bottom-up, as they stand ("South, North" for North then South).
> - A series line declared `a:ln cap="rnd"` (Office's chart styles write it for every line series) is drawn round-ended: `ChartStroke.RoundCap` rides onto each segment's `FloatingShapeElement.RoundCap`, which every painter strokes round-capped. The line is drawn a segment at a time, so the round ends also close the notches the butt ends left at each data point (2026-10-30).
>
> **Where the parts of a chart stand (2026-12-24, `ChartComposer`).** Word and PowerPoint place them by the same rules, which go by the text and never by the chart's size. Probed over 170 charts, each drawn by PowerPoint 16 (its pictures at 4px a point) and most of them by Word 16 as well (its PDFs, exact to 0.01pt): pies, doughnuts, split and tilted pies, columns, bars, lines, areas, scatters and radars, with text at 12 to 48pt in up to fourteen faces, in charts of 840 by 460pt, 420 by 230 and 300 by 460. The two agree to 0.25pt throughout. Each part comes off what the one before it left:
> - **The title** takes its own lines and 9pt off the top; its lines start 7.4pt down.
> - **The legend** stands in a box 6pt from its edge, centred along it. Down the side the box is as wide as its widest entry's text and twice its key and 6.05pt more, so with "HH" beside it the plot gives up 51.25pt at 12pt and 107.5 at 36. The entries stand 0.99 of their text's ascent and descent and 6.02pt apart (20.5pt at 12pt Calibri, 49.5 at 36), and across the top or foot the box is that high.
> - **A square key** is 0.45 of its text's ascent and descent (0.549 of the size in Calibri, 0.503 in Arial, 0.45 in Batang) with the text half a key after it. A legend that keys any series by a stroke gives every key 21.75pt at any size, the text 0.75pt after it, a column's bar among them 1.5pt shorter at each end, and its box is the text and 30.1pt. A marker in a key is no larger than three fifths of the text, both in whole points (7 at 12pt, 14 at 24, 28 at 48), and is as it is in the plot where that is smaller.
> - **A row of entries** has the same gap between all of them, whatever their own widths. With *n* entries it is (*n* × (0.405 of the ascent and descent + 0.2 of the mean text width) + half a key) / (*n* + 1), or beside strokes (*n* × (6pt + 0.2 of the mean text width) + 2pt) / (*n* + 1): at 24pt "HH" stands 63.8pt apart twice and 65.7 five times. The row stands right of the middle by half of what leads it, which is half a key and 1.5pt.
> - **A legend short of room** (`LegendLayout`; PowerPoint alone, 360 charts with 1 to 40 entries). Across the top or foot, entries that take no more than 0.9 of the chart's width with a key either side of each text (24pt beside strokes) stand in one row a fifth wider than they are, or that 0.9 where a fifth more is over it, which is what tightens the gaps of a nearly full row. More are set in as few rows as they go in and then in as few columns, each column as wide as the widest entry: four of "HH" at 36pt under a chart 300pt wide stand two and two. A name wraps in the 0.9 less a point and a half, a word longer than that broken. The rows' text takes at most 0.57 of the height and none starts under the middle of it; the rest are left out, the place of the first of them kept. Down the side a name wraps in a third of the chart's width, and a column taller than 0.9 of the height is cut short, never set in two. A name of more lines than there is room for ends in an ellipsis. `legendPos="tr"` stands beside the plot in the corner, and over it as well when it is no more than a third of the height. In a box of its own (`c:layout` with a `w` and an `h`) the rows and columns share the whole of the box, and one that gives a place alone keeps the size it had. Test: `ChartLegendTests`.
> - **A title or a legend moved from its place** (`c:layout`) still has the room it would have taken there kept for it, where the plot had run under it, and one that overlays the plot (`c:overlay`) has none, where it had been given it all the same. One with no `c:overlay` at all overlays the plot. Under an overlaid title the legend has the whole height of the chart. Probed in PowerPoint over 41 charts; test: `ChartOverlayTests`.
> - **The plot** stands 11pt inside what is left, on every side and whatever its kind. A pie fills that box, and a 3-D chart as its view has it.
> - **An axis's labels** come out of those 11pt. They end 6.5pt from the side they stand along and 0.925 of their size from the plot; under it they start 0.632 of their size and half a point down and end 6pt from the foot. Where they hang half over the end of their axis they come to 5pt from the edge (never less than 11 for the plot), and a last label centred on the plot's corner adds its half to the 11.
> - **Text beside a tick or a key** stands higher than centring its line there puts it, by 0.27 of what the face's ascent and descent have over its size, less 0.26pt (`BesideMiddle`): 0.283 of the size and that quarter point from the middle to the baseline in Calibri, 0.311 in Arial, 0.326 in Segoe UI. The values up a radar's first spoke are centred, their size from the spoke.
> - **A radar's** web keeps a name's width at each side, or its line and 0.317 of its size less 5.6pt over it, or a quarter of the room where a low chart leaves less than that. With no names it is up to the half line that the highest number stands out over it. Its names stand 1.04 of the radius out, the top one 0.09 of its size further. The steps go by half of the chart's shorter side less 5pt, each 1.11 lines, and not by what the names leave: 5 numbers from 145pt of height at 12pt, and 9 from 275. An inner layout is the web's own box, and any other holds the names too. Read off 1,000 charts of 100 to 600pt by 80 to 480 (2026-12-27); at first the names had been put 8.1pt out and the steps counted from the web, which is right at one size alone. Test: `ChartRadarTests`.
>
> The rules before these had been read off one chart or one size at a time and differed between a slide's charts and a document's, which was Morph's doing and not Office's. A sheet's charts take the same ones, which are Excel's own: 465 of the probe charts put in a workbook and exported by Excel 16 (2026-12-25; `Chart.Export` writes an SVG with no printer installed, where `ExportAsFixedFormat` fails) have every text within a point of where PowerPoint sets it, which is Excel's pixel of 0.6pt and what it rounds to that: axes, titles, units, legends in rows and columns, rings and scatter and bubble plots. In a sheet printed smaller than life all of a chart shrinks alike, lines and markers with it (`ChartScaledTests`); a combination chart's second plot, a stock chart's bars and a 3-D chart's depth axis had kept their size. Test: `ChartMarginTests`, `SlideChartTextTests`, `WordChartTests`.
>
> **A slide's chart sets its text on Word's line, not the slide's (2026-12-24).** Probed in PowerPoint 16 on chart-pie's slide with a title of three lines at 24pt and 48pt: the lines stand 1.151 em apart in Arial, 1.221 in Calibri, 1.219 in Impact, 1.299 in Batang and 1.948 in Meiryo, which are Word's lines for them, where the slide's own text stands on 1.2 em in every face. The first baseline is at Word's ascent, and the plot under the title moves by the title's own depth. Fragmenter lays the chart's labels out in a flow of their own over `CanonicalParagraphMeasurer.ChartText`. Test: `SlideChartTextTests`.
>
> **Category labels on the plot's edges (2026-11-28).** A line or area chart whose points stand on the category ticks (`c:crossBetween="midCat"`) centres its first and last category labels on the plot's left and right edges, half of each past the plot, and PowerPoint narrows the plot to keep them clear: chart-area's last label ends 21px short of the legend, where the plot ran on to the legend's gap and the label under its keys, and its first label's half (32px of "1/05/2002") sets the plot's left edge where it is wider than the value labels and their gap (30px). The plot stands in by the larger of the two at each side (`ChartComposer`).
>
> **What a chart's settings do (2026-12-24).** Read off PowerPoint 16's own exports of probe decks that varied one setting each; the tests are in `SpecTests/Charts`.
> - **A cache's counts are not believed.** `c:ptCount` and `c:pt/@idx` are numbers in a file: a chart of a few hundred bytes naming two billion points asked for 32GB, and a point at -1 lost the whole deck. A cache reaches as far as its points do, with the empty places between and after them kept (a range is often taken past the end of its data) only up to 100 and 8 for each point it has, and then out of 20,000 shared by the chart (`ChartReader.Places`). A value that is not a finite number is a blank, a major unit that would set over 1,000 ticks is not used, and a chart part whose XML cannot be read (`ChartReader.Root`) leaves its place empty and the rest of its slide, sheet or page as it was. Nor are its sizes: text of `sz="Infinity"`, a layout at 1E299 or such a bubble scale lost a PDF the whole document, so a text size or line width past its schema type, and a layout a hundred charts away, are not taken, and a gap, scale or rotation stops at the end the schema gives it (`ChartReader.Within`). Test: `DamagedChartTests`.
> - **`a:noFill` paints nothing** (a null `ChartSeries.Fill` or `ChartPoint.Fill`): the base of a waterfall chart had been filled with the accent a series without a fill takes. The series still holds its place in the stack, its outline and labels are drawn, and the legend keeps its name with no key beside it, or a clear one in its outline; a point's own fill (`c:dPt`) stands over the series' either way. Test: `ChartNoFillTests`.
> - **Gradients, patterns and pictures** (`ChartPaint`) fill whatever a colour does: columns, slices, areas, filled radars, bubbles, markers, up-down bars, the plot and the chart behind them. All had been painted in an accent colour, and the plot and the chart in none. Each shape takes the whole gradient or picture over its own box, a slice over the slice and not the pie, and a two-colour gradient is blended as it is in any shape (`GradientBlend`); a pattern's cells are laid from the page's corner. A legend's square key is a small one of the same, fill and outline both, the outline at its full width: the white rule round `chart-pie`'s slices takes its keys from 6.6pt to the 5 PowerPoint shows. Where only one colour can be drawn, in a line and on a 3-D shape's faces (each its share of that colour by its light), a gradient or a pattern gives its average. The HTML export writes them as it writes a shape's. Read off PowerPoint's pictures of 76 charts. Not done: a line stroked with a gradient, and a picture stacked up its column (`c:pictureOptions`), which is stretched. Test: `ChartPaintTests`.
> - **A chart that says nothing of its look has its style's** (`ChartStyle`, `ChartReader.Looks.cs`, 2026-12-27). `c:style`, or `c14:style` less 100, is a number from 1 to 48, and 2 where there is none: six rows of eight. The column, `(n - 1) % 8`, says what the series are coloured with: greys of the theme's dark 1 in the first, the six accents in the second, and shades of one accent in the rest. The colour of series *i* of *n* (by `c:idx`, *n* the highest in any plot and one) is made lighter or darker in linear light by `(i / turn + 1) / (n / turn + 2) * 1.4 - 0.7` in whole divisions, *turn* the six greys or accents, or in shades of one accent by `(i + 1) / (n + 1) * 1.4 - 0.7`, **rounded down to a whole percent**: that has 125 of 126 colours exactly, where no rounding and rounding to the nearest do not. Points that vary go by their own number and count, and a surface's bands by all the bands of its axis. The row says the rest. An automatic series line is 3, 5, 5, 7, 5 or 5 times as wide as the theme's first line, with round caps; its markers are 5, 7, 7, 9, 7 or 7pt, a diamond, square, triangle, x, star, circle, plus, dot (the right half of a dash) and dash by the series' place, in its automatic colour and outlined in that, whatever colour its line is given. Bars, slices, areas and bubbles are outlined in light 1 in the second row and in half the shade of their colour, their accent or dark 1 in the fifth, and in none of the others. Axes and major gridlines are `tx1` in the theme's first line, minor ones a lighter one. A chart on a slide has no area, and in Word and Excel a white one outlined in 898989 with a white plot; the fifth row has a white area and a grey or accent plot in all three, and the sixth a black one. A line that has a colour and no width, or a width and no colour, has the other from the style. Up-down bars, high-low lines, a pie of pie's joins and a 3-D chart's floor (which is outlined, as its walls are not) have theirs in the same way. **A series with no `c:marker` has markers** in a line, scatter, stock or unfilled radar chart. Every one of these had been drawn in the pure accents, with 0.75pt lines, no markers, and the area white with a D9D9D9 outline. Read out of PowerPoint 16's PDFs of some 600 charts under different themes, and Word 16's and Excel 16's of those where they could differ. Test: `ChartStyleTests`, `ChartUnsaidTests`.
> - **Bars under the axis are inverted** unless `c:invertIfNegative` is 0: one without the element is, in PowerPoint, Word and Excel alike (31 charts in each), and so is a `c:dPt` without it, whatever its series says. A colour turns white, with a black outline of 0.75pt where it has none, or to the colour of `c14:invertSolidFillFmt`; a gradient runs the other way, a pattern's two colours change places, and a picture stays as it is. The legend's keys turn with their points, and a 3-D bar as a flat one does. All had been drawn as those above the axis. Test: `ChartInvertedTests`.
> - **A 3-D chart's view that is not said** depends on whether any of it is (`ChartReader.View3D`): with no `c:view3D` a chart is tilted by 15 degrees and turned by 20, a pie turned by none, in perspective; with one, an angle it leaves out is 0 and its axes are at right angles. PowerPoint's pages of 35 such charts and Word's of 21 are the same to the pixel as those that say so, and Excel's pictures of 7 as near. It had been 15 and 20 at right angles either way, a pie tilted by 30 and a contour plot seen from above. Test: `ChartUnsaidTests`.
> - **A stock chart draws its bars over its lines**: the series that have a line of their own with their markers, over them the high-low lines and over both the up-down bars. The markers of a series that has no line, as the close of most stock charts, are over them all. A `dot` is the right half of a `dash`. PowerPoint rounds a marker to the pixels of its screen, in steps of 0.6pt at 120 dpi, so that its dot of 3pt is 0.9pt wide where Morph draws the 1.5pt of the file (20 sizes, 2026-12-27). Test: `ChartUnsaidTests`.
> - **A point's own look has nothing of its series'** (`ChartPoint`): a `c:dPt` with a `c:spPr` is drawn by that alone, so one given an outline is filled in the theme's accent whatever its series' fill, and one given a fill has no outline, and a column's and a bubble's own outline is drawn, where the series' always was. A series' own fill covers every point of it, a pie's slices with them, and only where it names none does each point take its turn in the theme. `c:varyColors` left out is on, in a pie, a doughnut and a chart of one series and one plot, but for an area or a filled radar, which is one shape. The legend lists the categories of a pie always, and of a doughnut or a chart of one series where its colours vary or any point of the series has a look of its own, even one past its end. It has as many entries as the longest series has values: those past the last category have no name, and where there are no categories at all they are numbered. Read off 56 charts in PowerPoint 16, and more on 2026-12-27. Test: `ChartPointTests`.
> - **Lines stack.** A line plot whose `c:grouping` is `stacked` or `percentStacked` draws each line at the running total of the series up to it (3, 1 and -2 stand at 3, 4 and 2), or at that total's share of the sum of the category's sizes; its labels read each series' own value, the axis takes in the totals, and a line plot over a column plot stacks apart from it (`ChartComposer.Levels`). They had been drawn as a standard line chart's, at their own values. A 3-D line chart's ribbons stack the same way. Test: `ChartStackingTests`.
> - **Smoothed lines are curves.** `c:smooth` on a line, scatter or stock series draws a cubic Bézier from each point to the next (`SmoothedLine`), and **a series that leaves the element out is a smoothed one**, where every line had been drawn straight; a radar's never is. The arms of the curve from P1 to P2 lie along P0P2 and P1P3, and are *f* of them long: a sixth, or less where the stroke is short beside its neighbours, *f* = min(1/6, P1P2 / 2·P0P2, P1P2 / 2·P1P3), the same for both arms. At the line's own end the point missing is the far one mirrored, which makes the arm a third of the stroke; at a gap it is the end itself, which makes it a sixth. A line that spans its blanks curves past them as if they were not there. The control points of 86 curves in PowerPoint's PDFs come out within a hundredth of a point. Test: `ChartSmoothTests`.
> - **A 100% axis ends at 100%.** It is the one axis PowerPoint leaves no room past the data on, where the 5% every other takes had ended it at 120%. It reaches below nothing as far as the shares do, and no further than -100%. Its step is found as any axis's is, below. Test: `ChartPercentAxisTests`.
> - **Where an axis that does not say starts, ends and steps** (`ChartScale.Automatic`). It takes in 0 unless its values keep within a sixth of the greatest, when it starts below the least by half of what they spread over: 84 to 100 runs from 75 to 105, 83.3 to 100 from 0 to 120, and values below nothing the same turned over. Every axis had started at 0. What counts is where the series reach: a stack's running totals, a share of 100%, a blank shown as 0. The far end has 5% of the axis past it, a 3-D chart's and a radar's nothing, and a scatter's that starts away from 0 has 5% of what its points spread over at both ends. The unit is the smallest of 1, 2 or 5 times a power of ten that takes no more steps than there is room for, ten at the most: up a chart, two fewer than the lines of its labels that would fill what its title and legend leave of it less 11pt at each end (95 at 12pt first gets ten steps on a chart 197.8pt tall), whatever box the plot has of its own; across it, one to every seven and a half noughts, of the plot's own box where it has one, and no more than the axis's longest number leaves room for at nine eighths of it a step and 0.6 of it over (2345678 takes three steps on a chart 280pt wide and five on one of 320, `0,,` or not). That is exact to 0.1pt of height in seven faces at 6 to 48pt; Morph took ten or fewer whatever the height, so a low chart's labels ran together. A 3-D axis goes by its own rule, below. Ticks count from a fixed minimum (89 gives 89, 91 to 101).
> - **Bubbles are measured against the chart**: the largest is 0.3 of what it leaves of the shorter side, times `c:bubbleScale`, once the title, the legend and 5pt at each end are off it, where it had been a quarter of the plot. An axis under them leaves 0.15 of its length past the outmost points, times the scale, whatever their own sizes: 1 to 9 runs from -2 to 12. Test for both: `ChartAxisRangeTests`.
> - **Which bubbles there are** (2026-12-27, 80 charts). One of a size below 0 is as large as one of that size above it, and turned about as a bar under its axis is, whatever `c:invertIfNegative` says; `c:showNegBubbles` of 0 leaves it out, with its label, and the largest is then the largest of the rest. A sphere turned about has no outline. A series has as many points as it has sizes, and with no size at all it scales the axes and draws nothing. Each bubble goes over those before it, where the smaller had gone over the larger. A label can show the size (`c:showBubbleSize`, shown where it is unsaid), last of its parts. A chart with no bubbles that is told to show it has labels as if it did: an area's name at each point and not once in its middle, a pie's name and percent on one line. A number in a label is in the label's own format, or else in that of its cells: y, x and size each their own. The axis along the foot and a legend that lists the points give x in the format of its cells too. Test: `ChartBubbleTests`.
> - **An axis stands where the other one says**, its labels beside it (`ChartComposer.Axes.cs`). `c:crosses` and `c:crossesAt` are read on both axes: at the other's least, greatest, 0 or a value as near as it goes, and along the categories before the one numbered (on its point where points stand on the ticks), a date axis's date apart. The category axis had always been at 0 with its names at the plot's foot, and the value axis at the left. Bars and areas stand on the category axis wherever it is, not on 0. `c:tickLblPos` is honoured: `nextTo` is left of an upright axis or under a level one, `low` and `high` outside the plot at the other axis's least or greatest end. A reversed axis takes the other to its far side with its labels beyond it, and `crosses="max"` turns them over again, though `crossesAt` the same value does not. Labels outside the plot take the same room at either side; those of an axis inside it only what would bring them within 5.5pt of the chart's edge. Over an axis a label's last line ends 0.742 of its size from it. A second value axis at the same end as the first, as one is that does not say `max`, stands 1.5pt past its labels. A scatter's two axes follow the same rules. Within 0.5pt of PowerPoint's lines and labels over 170 charts at 12 to 36pt. Test: `ChartAxisPlaceTests`.
> - **Areas, then bars, then the axes, then lines** (`ChartOrderTests`): a chart's plots are drawn in that order however the file lists them and whichever axis each is on, a second axis under the first and the category axis over both, and stock charts, scatter lines and bubbles go over the axes as lines do. They had been drawn in the file's order with every axis on top. Read off PowerPoint 16's PDFs of 23 charts, 2026-12-25.
> - **What joins the points of a category** (`ChartComposer.Joins`, `ChartJoinTests`) is drawn in a chart of lines as in a stock chart, where only the latter had it, and a chart of areas has drop lines. A drop line goes through all the points to the category axis, a high-low line from the highest to the lowest, and an up-down bar from the first series to the last, up where the last is higher on the page and down where the two are level. In a chart whose series stack they go by the running totals, and one series has drop lines alone. Drop lines are under high-low lines and those under the bars. At the ends of an axis whose points are on its ticks the bars are moved inside the plot. Read off 40 charts, 2026-12-27.
> - **A chart has as many categories as its longest series has values** (`ChartReader.Named`, `ChartCategoryNameTests`), over all of its plots and in every kind: 6 names and 3 values are three bars, where there had been room for six. With fewer names than values the last ones have none. A plot with no names has those of the first plot that has any, and where none has they are numbered from 1. Names that are all empty take no line under the axis, though the gap to it stays, and none round a radar. Read off 80 charts, 2026-12-27.
> - **Axes have their tick marks, and both kinds of gridlines** (`ChartComposer.Ticks.cs`, `ChartAxis.MajorTicks`, `MinorTicks`, `MinorUnit`, `MarkSkip`), of which only a value axis's major gridlines had been drawn. A mark is as long as a third of its labels' face's ascent and a minor one a quarter (3.8 and 2.9pt in 12pt Calibri, 11.4 and 8.5 at 36, 10.8 and 8.2 in Arial), in the axis line's own colour and width, on both sides where the file does not say; an axis with no line or deleted has none, and a mark moves no label. Out is where labels beside the axis stand, wherever its own do. On a value axis they are at each step, and at each minor unit from its foot or a fifth of a step; on a logarithmic one at 2, 3 and on times each power, whatever the minor unit; on categories between two, or on the points where those are on the ticks, every `c:tickMarkSkip` of them, with a minor one halfway and one more at the last. Under several levels of names a mark is a line down the whole innermost level. Gridlines are drawn for every axis, a second one's too, the minor ones first; none stands where the crossing axis has its line, no minor one under a major one, and `a:noFill` is none rather than the automatic grey. A radar chart's value axis has its line up every spoke and none of its major marks; its minor ones, of which PowerPoint draws a few pixels at each spoke, are not drawn. Read off PowerPoint 16's PDFs of 89 charts, 2026-12-25 (`ChartTickTests`).
> - **A title is its runs** (`ChartReader.RichText`, `TitleBlock`). Each has its own face, size, weight, colour and underline over the first paragraph's `a:defRPr`, where the whole title had taken the paragraph's; what later paragraphs say of their runs is passed over, and a first one with no `a:defRPr` leaves plain Arial at 18pt in black, whatever the chart says. Under both is the chart's own `c:txPr` made bold, at 1.2 of its size, or at 10pt where it gives none: titles had been 14pt and grey, and labels 9pt. A title linked to a cell shows what the file keeps of it. Lines wrap in 0.8 of the chart's width, less what the title's box keeps at each end, and what is deeper than half the chart is cut and ended with an ellipsis (`ChartTextCut`, the legend's rule). `rot` and `vert` turn it: its box, 2.9pt longer than its text at each end and 1.45pt deeper at each side, takes what it then covers down the chart and 6.1pt more. PowerPoint's own lines at 12, 24 and 48pt in four sizes of chart, and Word's titles are the same. In HTML each run is a `span`. Test: `ChartTitleTests`.
> - **A chart's text in a Word document is not on the page's pixels.** The lines of a Word page are drawn on whole pixels of its 120-dpi grid; a chart is a drawing, and its labels stand where the composer puts them (`Fragmenter.ComposeChart`, `WordChartTextTests`). Rounded to the grid, chart_column_line's title was 0.6pt to the right of Word's (2026-12-25).
> - **How the glyphs of a chart's text are spaced in a Word document** (`ParagraphProperties.IsChartLabel`, `CanonicalParagraphMeasurer.DrawAtWordPixels`; Word 16, read off its XPS 2026-12-28 in Calibri, Arial, Verdana, Georgia and Times New Roman at 8 to 14pt). A title and a data label are drawn as a line of the page is (Kerning, "how Word's pen goes along a line"). An axis's values and names, and the names in a legend, are not: each glyph starts on the pixel nearest to where the font's own advances put it, counted from the start of the text, so that "South" in 10pt Calibri goes by 8, 8, 9 and 6 pixels where the pen would take 8, 9, 9 and 5. All of 450 glyphs of values are where this has them, 1,034 of 1,050 in the names of categories and 798 of 810 in a legend, the rest a pixel off. A name turned to run up the page is spaced the same way. A slanted one Word writes as outlines, whose places have not been read, and it is drawn as the others are.
> - **Axes have their titles and their units** (`ChartAxis.Title`, `Unit` and `UnitName`, `ChartComposer.AxisNames.cs`), neither of which had been read. A title stands 12.4pt in from the chart's edge, on the side its axis's labels would be with nothing to move them, in the middle of the plot, or from its start where it is the longer; up an upright axis unless its `rot` or `vert` says. It takes its lines and 9pt off the plot (`c:overlay` takes nothing), or turned across its axis the length of its line and 12pt, and wraps in 0.8 of the chart along the axis and 0.2 across it. `c:dispUnits` divides an axis's labels and its series' data labels, and `c:dispUnitsLbl` names the unit past the labels, at the top of an upright axis and the right of a level one, for a line and 9pt more: Hundreds, Thousands, Millions, Billions and Trillions by their names, any other as `x 10000`. In a plot whose box the chart's layout gives, both stand past the axis's own labels and move nothing. A radar and the 3-D charts are drawn with neither. Within 1.3pt of every label in 128 of PowerPoint's 133 charts at 12, 18 and 24pt; a title turned by neither 0 nor 90 degrees is broken otherwise. Test: `ChartAxisTitleTests`.
> - **Names up the side of bars are wrapped, and turned as they say** (`SideLabels`), where each had been set on one line however long: names as wide as the chart had left no plot, and nothing was drawn. PowerPoint gives them half of what the plot could be wide: the chart less 11pt at each side, less a title of that axis, less half the first and half the last of the numbers across. There they wrap, a word longer than that broken, on as many lines as the bands of their categories hold; the last ends in an ellipsis where there is more. The block is as wide as its longest line without the ellipsis, which hangs past it, and each line is in its middle. With an inner plot box of the file's own they have the room up to the chart's edge. `rot` turns them as it turns the names under a level axis, with the axis turned a quarter. Of 440 charts of 2 to 12 categories, at 12 and 24pt and 160 to 600pt wide, 416 have every line within 1.3pt of PowerPoint's. **Where the plot they leave has less to a step than the longest number across is wide, every second number is drawn, with its gridline**, between the same ends; one 0.98 of a step wide is drawn at every step and one of 1.005 is not. A `c:majorUnit` of the file's own is kept, and an axis up the side is not thinned. **A number an axis writes has nine characters at the most** in the General format (800000000, then 1E+09; -8E+08; 1E-08), and a data label's eleven. Not the same: names cut short on a slant keep a word or two more in PowerPoint; names beside an axis that stands inside the plot can run 9pt out of the chart there and are kept in it here; a chart under 200pt wide with names of 20 words and more starts its plot 5 to 17pt lower there; and an inner plot box of the file's own is squeezed there where its last number would pass the chart's edge. Test: `ChartSideLabelTests`.
> - **A legend lists its series as they stand in the plot, from the top down.** What is stacked, columns, lines and areas alike, is listed last to first in a legend beside the plot and first to last over it or under it, where it had always been listed first to last. Bars across a chart are listed last to first wherever the legend is, unless their category axis is reversed or they are stacked, where every one had been. Each plot of a combination is listed so by itself, in the file's order (`c:order` makes no difference), and a surface's bands are lowest first over or under the plot. Read off 78 charts. Test: `ChartLegendOrderTests`.
> - **A legend's entries can be taken out** (`c:legendEntry` with `c:delete`, `ChartLegend.Deleted`), which had not been read. `c:idx` is the entry's number in the order the legend lists them, over every plot of a combination, and not a series' index: 0 of three stacked columns is the third series in a legend beside the plot and the first in one under it. A pie's are its slices. What is left is laid out as a legend of those alone, and one with nothing left keeps its two margins, 12pt. An entry's own look (its `c:txPr`), which PowerPoint honours, is not read. Test: `ChartLegendEntryTests`.
> - **Blank cells.** `c:dispBlanksAs` is honoured: `zero` draws the point at 0 with its marker and label, `gap` breaks the line and parts the area, each piece falling straight down from its ends, and `span` joins the points either side (`ChartComposer.Drawn`, `Passed`). **A chart without the element draws 0**, the schema's default, in a line, an area and a scatter chart alike, where Morph had drawn a gap in every chart. Stacked, a blank adds nothing whatever the setting; an area takes `span` as `zero`. **`#N/A` in a line or scatter chart is joined across whatever the setting**, with no marker or label, and at either end nothing is drawn; `c16r3:dispNaAsBlank` makes it a blank like any other, as it is in an area chart without it. A column has no bar for it but labels it `#N/A` (`ChartSeries.Unavailable`). Test: `ChartBlankTests`.
> - **A series is cut at the edge of its plot.** Bars, lines, areas, bubbles, up-down bars and high-low lines stop where the plot does, whether a fixed `c:max` or `c:min` or their own stroke takes them past it, where a bar taller than a fixed maximum had run up over the title. A marker is drawn whole or, for a point outside, not at all. A data label stands where its value puts it and its box is then moved in to the chart's edge, so the label of a column twice the axis's height is at the chart's top. Labels are drawn over every bar rather than each over its own. The shapes that need it are in a `PlacedClipGroup` (`ChartComposer.AddClipped`), and a nested `svg` in the HTML export. Test: `ChartClippingTests`.
> - **Logarithmic axes.** `c:logBase` (2 to 1,000) is honoured on every value axis, a scatter chart's horizontal one with them (`ChartScale.Powers`), where every axis had been drawn linear. It runs from 1, or from the power of the base at or under a least value below 1, to the power at or over the greatest, with none of the 5% a linear axis takes past its data; `c:majorUnit` is the factor from one tick to the next, and without one the powers are skipped that would take more steps than the axis has room for, as below, but with no limit of ten: 13 are labelled up a chart 240pt tall, and 7 at 220. (PowerPoint gives the labels of such an axis room by powers it does not always draw, so the plot can start 3 to 25pt aside from here; its rule is not found.) Bars and the category axis stand at 1, so a value of 0.1 hangs down from it. What has no logarithm is not drawn: no bar, no marker, and a break in the line. PowerPoint still labels such a point, at the top of the chart, and Morph does not; a surface chart's axis stays linear. Test: `ChartLogScaleTests`.
> - **Slices pulled out of a pie.** `c:explosion` had been ignored. The series' percent shrinks the pie to 1/(1 + percent) of its radius and moves each slice out along its middle by that percent of the new radius, so the whole reaches as far as before (probed at 10, 25, 50, 100 and 200%). A point's own (`c:dPt/c:explosion`, 0 among them) stands over it for that slice's move and does not shrink a flat pie, so a slice pulled a whole radius out stops at the chart's edge, at the most whole percents that keep it inside (34 pies, 2026-12-24). A doughnut's hole shrinks with it, both plots of a pie of pie pull apart about their own centres, and a slice's label moves with it. A 3-D pie shrinks for the slice pulled out furthest, whichever says so, and shows the sides of the cut that face the viewer, its slices drawn from the back. Test: `ChartExplosionTests`.
> - **A doughnut's rings.** Each series is a ring, the first inmost, where only the first had been drawn, at the full radius. The rings share alike what `c:holeSize` leaves of the radius (two round a hole of 50% are 69.5 to 104.25 and 104.25 to 139pt of a 139pt one; one to five rings and holes of 1 to 90%, exact to 0.02pt), a doughnut without the element has no hole, and a ring whose values are all nothing keeps its place empty. Only the outermost ring is pulled apart by its series' and its points' explosion, all of them shrinking with it. A negative value is a slice of its size, in a pie too. A legend keys the categories in the first ring's colours, or, where the colours do not vary, the rings.
> - **A pie's labels take room.** Where a pie has a label that could stand outside it (`outEnd`, `bestFit` or no place named), or a doughnut any label, its box stands a further sixteenth of what the title and the legend leave in from every side: 120.25pt of radius for 139 in a chart 300pt tall, whatever the label's size, and none of it in a plot laid out by the file. Test: `ChartRingTests`.
> - **A pie's label stands where its place says** (`ChartComposer.PieLabels.cs`), where every one had been two thirds of the way out. `ctr` is half way out along the middle of the slice. `inEnd` is there too, the box ending where it meets the edge of a circle of 26/27 of the radius: its middle is that far out less half its width over the sine of the slice's angle or half its height over the cosine, whichever is less. `outEnd` is past the rim, 1.0508 of the radius across and 1.04 up or down, and from there half the box away to the side, less within 18.4 degrees of straight up or down, and half the box up or down, less within 45 of straight across. `bestFit`, and a label with no place, is in its slice where it goes in: pushed into the slice's corner against both its sides (in a slice of half the pie or more, with a corner of the box or the middle of one side at the pie's), then out along the middle of the slice by whatever its furthest corner leaves of the radius, 3.75pt short of the rim. A label that shows no box is fitted by its text alone, whatever its insets (0, 3 and 10pt stand alike in PowerPoint, 2026-12-25), where it had stood up to 4pt too far in. A label too big for that is broken into narrower lines, no word cut, and takes the widest that go in; where none do it is past the rim as for `outEnd` (1.02 of the radius both ways), 3.75pt inside the chart and clear of the pie. A doughnut's is in the middle of its ring whatever it says. Read off PowerPoint's PDFs of 200 pies of 54 to 250pt of radius at 12, 24 and 48pt: the named places are exact, all 835 labels tried are in or out of their slices as here, and those inside are within a point where they have one line or two. Test: `ChartPieLabelTests`.
> - **The boxes of a chart's text are drawn.** The fill and the outline (`c:spPr`) of a data label, a title, an axis's title, its units' name and the legend had been left out. Each is the box its text is laid out in: a label's as above, turned with it, a title's 2.9pt past its text at the ends and 1.45 over and under, and a legend's where `LegendLayout` keeps it clear of the plot, 89.2 by 20.5pt for three short names in a row at 12pt. All are within a quarter of a point of PowerPoint's in 230 charts, but for lines it breaks elsewhere because it kerns. A layout (`c:manualLayout`) places the box's corner: the chart's right and bottom edges hold one dragged past them; a place outside the chart, less than 0 or more than 1, is not used at all, a plot's neither; and where `c:xMode` is not `edge` it is how far the box is moved from its usual place, or a plot's middle from the middle of its room. No chart of the corpus has any of these. Test: `ChartShapeTests`.
> - **One labelled point labels no other.** A point's `c:dLbl` is its own label with its own flags, format, look and place (`ChartDataLabels.For`), and where the series' flags are off only it is drawn; one label had turned on every point's. It takes the series' separator where it has none, but not its place, and with its flags off it shows nothing. Its format, shape and look (`c:numFmt`, `c:spPr`, `c:txPr`) are the series' where it gives none of the three; one of its own leaves the other two as they are without a series: the value's own format, no box, the chart's text. Typed over (`c:rich`), it then goes by what the text says, and in the series' look by what its runs say alone, not their paragraph nor how the body is turned. A body that says nothing of its runs is in 18pt Arial, a title's too (2026-12-25, `ChartShapeTests`). A flag left out is on, so an empty `c:dLbls` says series, category and value. The parts read in that order with the percent last, `c:separator` between them, or else a comma and a space, or a line break between a pie's category and percent when they are all it shows. Text typed over a label is drawn, its fields filled in from the point, those from cells out of `c15:datalabelsRange`. A percent is of a pie or doughnut only.
> - **A column's label stands where `c:dLblPos` puts it**: past its end, inside it, in its middle or at its foot, and the same turned over for a column that hangs down. Without one it is past the end, or in the middle of a stacked column; all had been drawn over the top of the column, or over the axis for a negative one. A label dragged from its place moves in every kind of chart, not a pie alone. Not drawn: a label's legend key. Test: `ChartDataLabelTests`.
> - **A data label is set in a box** (`DataLabelBlock`, `ChartComposer.DataLabels.cs`), where each had been one line however long. The box is at most a fifth of the chart's width and half its height, or the size the file gives it (`c15:layout`), its text 3pt inside it at the sides and 1.5 over and under (`a:bodyPr/@lIns` and the rest). The text wraps in that, a longer word broken; past its last line it ends in an ellipsis after the last word that goes in whole, or over the end of the word where that leaves the ellipsis no room. `wrap="none"` keeps it in one line, placed as if it were a fifth of the chart wide and running out of that alike at both sides. `rot` and `vert` turn it about its middle, in the largest box that goes turned into the same fifth and half, and it stands on its point by the corners it is turned to. The box, not the text, is what the chart's edges hold and what stands 3pt off: off a bar's end or foot, off the edge of a line's marker, one of 5pt taken where there is none, and 5.5pt off a bubble, which its label had been drawn over. A bar shorter than its label has it 3pt clear of its foot, but in a stack. An area's series name is one label in the middle of the area rather than one at every point. Read off PowerPoint's PDFs of 310 charts, which outline each box: every label is within 1.5pt, and a radar's within 3.5. Test: `ChartDataLabelBoxTests`.
> - **Category labels that have no room are wrapped, turned, then left out** (`CategoryLabels`), where they had been set over one another: 60 of them made a black band. PowerPoint tries every label, then every second, every third and so on, each time upright and wrapped at its spaces (its longest word has to fit), then at -45° (a line's height has to fit along the slant), then at -90° (a line's height), and stops at the first where none touches the next: probed with 2 to 200 names of one word and of several, at 6, 9, 12 and 18pt. `c:tickLblSkip` settles how many are left out and `a:bodyPr/@rot` how far they turn, and the rest is worked out from there; labels an axis insists on may touch, as they do in PowerPoint. A turned label hangs by the corner nearest its category, or by its middle at 90°, and the plot's ends stand in as far as the labels reach past them. The labels take no more than the lower half of the chart, and a turned one longer than that loses its last words to an ellipsis. Under a plot whose box the layout gives, upright labels push the foot up and turned ones keep to the room there is. Labels up the side of horizontal bars are left out alone, where a line is higher than the bars are apart. 3-D and contour charts do the same.
> - **A pie of pie and a bar of pie** (`ChartComposer.OfPie.cs`, 2026-12-25) had been laid out from the two of the corpus, too large and too far right, without labels. The gap between the two is `c:gapWidth` of the first pie's radius, or half that to a bar; the second pie's radius, or the bar's width, is `c:secondPieSize` of it, the bar twice as high as wide. They stand centred in the plot's box, the first pie as large as the box holds both across and no higher than it is; a second pie larger than the first runs out over the top and the foot, and a bar that would is as high as the box, half as wide, beside a first pie half as high. The combined slice is centred at three o'clock in the colour after the last point's, the others running clockwise from its lower edge, the second pie starting at that same angle and the bar at its top. Lines join them only where the file has `c:serLines` (`OfPieSplit.Join`, black at 0.75pt where it gives no line), from the slice's rim to the bar's corners or as tangents to the second pie. The labels are a pie's own, "Other" for the combined slice, and a bar's stand to its right unless told to be in it. Read off PowerPoint's PDFs of 65 charts of gaps 0 to 500% and sizes 5 to 200%, to a tenth of a point, and the labels within a point or two; Word draws one alike. Test: `ChartOfPieTests`.
> - **Categories of several levels** (`c:multiLvlStrRef`, `ChartModel.CategoryLevels`, `CategoryTiers`), of which the innermost had been shown alone. Each level past it has a tier of its own beyond the names of the one before: a name in the middle of its categories, wrapped in what these have of the axis, and lines in the axis's own stroke between the groups, the innermost names parted where the next level is. A tier is as deep as its longest name, the gap an axis's labels have, and 0.3pt (23pt at 12pt, 45.3 at 24); beside bars the names read up the chart and it is 0.8pt; the outmost ends 5pt from the chart's edge. Beside bars a name takes no more than half of the chart, less a line, and ends in an ellipsis. The innermost names are never half turned to make room, only a quarter; a name whose first category's label is skipped is left out; an empty one starts nothing; and points stand in the middle of their categories, an area's too. **An axis with `c:noMultiLvlLbl` on, or without that element, has them in one label**, each name under the innermost of the category it starts at. Away from an axis (a pie's legend, a radar, a data label) a category is all its names, "2024 Q1". Of 128 charts, 97 have every line and every name within a point of PowerPoint's. Not the same: a name of ten lines and more under columns, which PowerPoint sets in a few very long lines over its neighbours and off the chart, is cut short here; and a 3-D chart shows its innermost names alone, where PowerPoint gives it tiers too. Test: `ChartCategoryLevelTests`.
> - **HTML labels are the size they are measured at.** A chart's `svg` has the point for its unit, and text sized in `pt` inside one is drawn at 4/3 of that many units, so every label, title and legend was a third too large for its box and category names ran together. They are sized in `px`, which there is one unit (`ChartHtmlTests`).
>
> **3-D charts are drawn as PowerPoint draws them (2026-12-25).** They had been drawn obliquely in a frame read off one clustered column, whatever `c:rAngAx`, `c:perspective`, `c:hPercent` and `c:gapDepth` said, with tops and sides of two fixed shades. The rules are read off PowerPoint 16's PDFs of 180 charts, whose tick marks give the box's corners, and off the pixels of its pictures; the corpus's 3-D pages went from a mean difference of 6 to 63 levels to 0.4 to 1.4. Three of them in a Word document stand where Word puts them too, but for the width of its text.
> - **The camera** (`ChartCamera`). A chart in perspective is turned about its upright by `c:rotY` and tilted by `c:rotX`, and seen from as far off as it takes for its corners to fill the plot's box, less 2.8%. From there the height of the box takes up half of `c:perspective`, which is twice the angle PowerPoint's dialog shows. At right angles the front stays upright and the depth goes `sin(rotY)` across and `sin(rotX)` up. Turns all round, tilts of -60 to 90, angles of 0 to 240 and boxes of 200 to 460pt: within 0.4pt.
> - **The box** (`ChartStage`). With a series to a row it is a category deep to each row, by `c:depthPercent`; a single row is as deep as a bar and the gap round it (`c:gapDepth`), which holds for a slab and a ribbon too. It is as high as `c:hPercent` of its width, or as the plot's own proportions, and with a series to a row only so many categories' share of that: half of the rows and categories together. A contour plot is the same box from straight above, so it keeps its proportions in a wider plot. Which walls are drawn, and which edges carry the axes, goes by the quarter it is turned to.
> - **How many steps its value axis takes** (`ChartComposer.Steps3D`, `ChartDepthStepsTests`; 2026-12-27, 66 charts at up to 52 sizes each) goes by the axis as it would stand with no labels to make room for: the box fitted inside the margins, or in the layout the plot has of its own, with the proportions of the chart less 5pt at each end. Up the chart it is two fewer than the lines of its labels that would fill that, and across it as many as a flat axis so long takes. It had been one fewer than would fill the axis as drawn, so that long names or a tilt changed the steps where in PowerPoint they do not, or the other way round. A surface has room for four steps at the least, however low it is, and for five where it is seen from straight above and its axis has no height.
> - **A surface's legend and its steps settle each other.** The legend is laid out for the fewest bands, then for the bands of the plot beside that, and the bands of the plot beside this second one are what is listed, from the second one's corner. In 260 charts with a legend at each side and at 6 to 18pt the bands, the corner and the axis are PowerPoint's, but for a few heights with the legend in the top right corner.
> - **The light** (`ChartLight`). A face has 0.39 of its colour wherever the light falls, up to 0.75 more the straighter it falls, and a little white where it mirrors the light to the viewer. Bars, slabs, ribbons and walls are lit from the front of the chart whichever way it is turned, a surface from over the viewer's right shoulder and a pie from over the left. Bars and walls at 96 turns are within 3 levels of 255, 500 slopes of a surface within 1, pies within 9.
> - **What is drawn.** Faces the viewer does not see are left out and rows go from the furthest to the nearest, so a chart seen from behind or below is right too. A line is a ribbon 0.0025 of the chart's width thick, filled as its bars would be and outlined by its line. A surface's cell is split along the diagonal whose ends stand higher together. A surface of more than 50,000 pieces is drawn from every second, third and so on of its points, whatever the file asks for.
> - **The axes' labels** hang under an axis along the foot, or stand beside it where it is steep on the page (from 34 to 40 degrees), and take their room from the plot before the box is fitted (`ChartDepthLabelTests`). The data labels stand on a bar's front face: in the middle of it, or clear of the end, where the face's first corner is; 39 charts within 2pt.
> - **The axes' lines** (`ChartDepthAxisTests`). A category axis that crosses the values higher up has its line at the front of the chart and at the back, and over the floor as well; the line of the series' axis, deleted or not, joins the two at both sides, and a chart without one has none there. The two further from the viewer are under the bars and the two nearer over them. The marked line of horizontal bars is the one on the wall behind, with a plain one at the front. Bars turned until they run leftwards have their names and marks on the right of the axis, which take no room, and their values stand beside the foot where it is steep. The names under the others go by how steep the foot is and not the line higher up. The ends of 41 lines in 11 charts turned all round are within 1.2pt. A 3-D stack piles the values above the axis and those under it apart, as a flat one does, where one running total had set them over one another.
> - **A 3-D pie** is a disc 0.12 of its width thick, by `c:hPercent`, fitted to its own rims, or to the disc that would hold every slice pulled out as far as the furthest. `c:rotY` turns its first slice, and `c:rAngAx` and `c:depthPercent` count for nothing. The rim's shade changes round it, drawn as a gradient, and the sides of a cut are lit as if they faced into their slice. An outline is 0.41 of its width in a pie as wide as its plot, and less in a smaller one. Extents of 21 pies are within 0.8pt (`ChartDepthPieTests`). Its labels stand on the end at the top: half way out for `ctr`, by the flat pie's own rules between the end's middle and its rim for `inEnd` and `outEnd`, and for `bestFit` equally far from both sides of the slice with the furthest corner 0.99 of the way out; within 3pt in their slices.
> - **A 3-D bubble** (`c:bubble3D`, `ChartSpheres`) had been a circle under a gradient from its top left to its lower right, and is a sphere under three lights: over the viewer's left shoulder (1.135 of its colour where it falls straight), from below (0.505) and from behind, which lights the rim (0.98). Each mirrors 74.2 levels of white to the eighth power of how straight it does, as strong on a bubble that is seen through, and no light is everywhere. Fitted to PowerPoint's spheres in seven colours and three sizes, within a level at the mean and 14 at the most. No gradient has those shades, and PowerPoint writes a picture of one into its PDFs: so it is here, 32 to 128 pixels across and cut to the circle, shared by the bubbles of a colour and a size. A chart's come to two million pixels at the most, and any more bubbles are flat. The legend's key is a small one. In an HTML export without pictures they are flat (`ChartSphereTests`).


#### SmartArt `DONE`

Diagram layouts (organization charts, process flows, hierarchies, etc.).

- **OOXML**: `dgm:relIds` referencing layout, data, colors, quickStyle parts.
- **Model**: presence detected via `ParsedDocument.Features.HasSmartArt`.
- **Render**: same approach as Charts — SmartArt renders as empty space matching the drawing's extent so the page layout reserves the slot. The diagram's layout algorithm is not interpreted.

> **AI**: SmartArt has four parts (layout, data, colors, quickStyle) plus its own positioning math; rendering it from source needs the full diagram engine, which is out of scope. As with Charts, an `mc:Fallback` cached image would let the placeholder become a real picture; none of the corpus scenarios ship one.


#### Drop Caps `DONE`

Large decorative first letter spanning multiple lines at paragraph start.

- **OOXML**: `w:framePr` with drop cap attributes (`w:dropCap`, `w:lines`, `w:wrap`)
- **Model**: `DropCapPosition` enum (`None`, `Drop`, `Margin`); `ParagraphProperties.DropCap`, `ParagraphProperties.DropCapLines`, `ParagraphProperties.DropCapSpacePoints`
- **Parse**: `ParseParagraphProperties` reads `w:framePr/@w:dropCap`, `@w:lines` and `@w:hSpace` (the dialog's "Distance from text") — and honours them only when the framePr also anchors the frame (`w:wrap`/`w:hAnchor`/`w:vAnchor` present). Word ignores a bare `dropCap`+`lines`: `feature_capture/01` declares exactly that and Word's reference renders the paragraph as one normal-size line; Word's own authoring always writes the anchoring attributes beside `w:dropCap`.
- **Layout** (2026-12-17): Word writes a drop cap as a paragraph of its own — the capital at the size its lines need, on an exact line, lowered by `w:position` — before the paragraph it drops into. The `Fragmenter` holds that paragraph back (`HoldsDropCap`, `pendingDropCap`) and draws it when the next paragraph's first line is placed, its top on that line's top. A dropped cap stands at the text's left and the first `w:lines` lines are set narrower and start its advance plus `w:hSpace` in (`DropCapCut`, which `CanonicalParagraphMeasurer.BuildWrap` takes off `LineWrapWidth` and keys its wrap cache on); a cap in the margin ends at the text's left and narrows nothing. A paragraph shorter than its cap ends below it. The cap's `w:position` lowers it as any run's does (Baseline Shift); its exact line keeps its height.
- **Probe** (`_probe_dropcap`, made by Word's Drop Cap command over COM and read off its XPS, 2026-12-17): a 3-line cap with no distance — 67.25pt "W" — starts lines 1-3 at 131.52pt against a 72.08 margin (59.44, its advance) and its baseline is line 3's (117.70 against 117.70); a 5-line cap with 18pt — 120.1pt — starts lines 1-5 at 197.00 (106.89 + 18) with its baseline 277.40 against line 5's 278.00; line N + 1 is back at the margin; a 3-line cap in the margin ends at 72.08. Morph's render of the probe on the host matches the wraps line for line and the caps' ink within 2px (Morph sets Aptos where Word drew Calibri).
- **Not modelled**: Word wraps the paragraph AFTER the one the cap drops into round the frame too, where it is shorter than the cap; here that paragraph starts below the cap. Tabs on the cut lines are measured from the margin, not from beside the cap. The cap's own paragraph in a table cell, header or text box is laid out as a paragraph above the text as before. `DropCapsExpander` (`Morph/Rendering/DropCapsExpander.cs`) is the deleted renderers' approach and is unused.
- **Test**: `DropCapLayoutTests`


#### Embedded Objects (OLE) `DONE`

Embedded objects from other applications (Excel spreadsheets, Visio diagrams, etc.).

- **OOXML**: `o:OLEObject` or `w:object` referencing embedded parts
- **Model**: `EmbeddedObject` record (ProgId, RelationshipId); `ParsedDocument.EmbeddedObjects`. The preview is drawn as a picture: a `FloatingImageElement` for a floating object, else an inline picture `Run`. A metafile preview also carries the drawing it plays into (`FloatingImageElement.Metafile`, `Run.InlineMetafile`) beside its bytes, which the text exporters still embed.
- **Parse**: `DocumentParser.ExtractEmbeddedObjects` walks `w:object` descendants and pulls the `o:OLEObject` ProgID + relationship id. The preview is read by `OlePreviewParser`, from each `w:object` (or `w:pict` holding an `o:OLEObject`) in a run: the `v:imagedata` of the VML `v:shape` the object's `ShapeID` names, with that shape's crop, turn, mirror, recolour and line, as any VML picture's (see Legacy VML Shapes). It is sized by the shape's style `width`/`height`, else by `w:dxaOrig`/`w:dyaOrig`. A shape with `position:absolute` floats: `left`+`margin-left` and `top`+`margin-top` from what `mso-position-horizontal-relative`/`-vertical-relative` name (the column and the paragraph by default), an `mso-position-horizontal`/`-vertical` alignment folded in against the page or its margins as a `wp:align` is, a negative `z-index` behind the text, and `w10:wrap` for the wrap (none when absent) with `mso-wrap-distance-*`. Any other shape stands in the line. In an `mc:AlternateContent` only the branch the parser draws counts — the first holding a drawing or an object, and its objects only when it holds no `w:drawing`, which the drawing path draws instead.
- **Render**: as Word draws an embedded object, from the preview picture it stores — its server (LibreOffice's chart, MS Graph, Excel) is not there to draw it again. A raster preview is placed as a picture. An EMF or WMF preview is played by `MetafileReader` (as for a slide's OLE object, under Charts) and composed into the picture's box at layout by `MetafileComposer` — shapes and laid-out text, through `MetafileElements` — inline (`Fragmenter.MapImages`, `PlacedImage.Composed`) or floating (`Fragmenter.PlaceImageItems`, with the picture's wrap and z-order), as every picture that is a metafile is (see Inline Images). A filled VML shape (`filled`, `fillcolor`, from its `v:shapetype` where it has none, VML's white by default) puts its fill under the metafile, which draws only its marks. An object with no preview, or one `MetafileReader` cannot read, leaves its place blank. What the metafile clips is cut: `MetafileReader` keeps the clip with the rest of its state as a `MetafileRegion` (trapezoids that do not overlap, so every mode of `ExtSelectClipRgn` and `SelectClipPath` is one sweep down the edges of two of them), each item it draws carries what it is cut to (`MetafileItem.Clip`, none for one that lies wholly inside), and the composer puts the items under one clip in a `PlacedClipGroup` with the clip's `Figures`; the SVG the text exporters write has a `clipPath`. On a slide, whose object is otherwise shapes and text boxes of its own, a clipped stretch is a picture of the same drawing. Not drawn: a gradient or picture fill (taken as its colour); a raster preview ignores the fill. Consumers wanting to recover the embedded payload itself read it via `RelationshipId`.
- **Test**: `ole_chart_preview/` (a LibreOffice-saved document whose chart floats as an OLE object over an EMF preview; its references are printed from Word, which cannot export the file — see its `notes.md`), `MetafilePlaybackTests`, `MetafileClipTests`, `MetafileRegionTests`, `OlePreviewTests` (in the line, unsized, behind the text, centred, turned and cropped, in a `w:pict`, in an `mc:AlternateContent`, PNG and WMF previews, no preview)

> **How Office clips a metafile** (2026-12-24: 147 metafiles of a rectangle under each clip record, 1000 units square at 300pt, drawn by Word 16 and PowerPoint 16 as a picture and as an object's preview).
>
> - The picture is cut at its frame: a WMF's box, an EMF's `rclFrame`.
> - `IntersectClipRect` turns and scales with the world transform and the window. One whose right is not past its left, or whose bottom is not past its top, is passed over, even in a window that runs up the page.
> - `ExcludeClipRect` takes its rectangle in device units, whatever the transforms. So does `ExtSelectClipRgn` its region, as GDI does.
> - `OffsetClipRgn` moves by a logical distance; `SelectClipPath` takes the path with the fill mode in force when it is played, and passes over one that was never made or has nothing in it. All five modes combine as in GDI, from the whole frame where nothing is clipped to yet.
> - A clip is saved and restored with the rest. `SetMetaRgn` is passed over by Word and played by PowerPoint; here it is passed over.
> - `ETO_CLIPPED` cuts a text to its record's rectangle.
> - **A WMF's regions, and what it excludes, are in pixels of the screen Office runs on**, from the point its units start at, at the picture's own size: 109.2 to the inch here, from a screen that calls its 3440 pixels 800 mm. A pixel is a 96th of an inch in Morph, so such a clip is not where Word puts it on any one machine.
> - Word exports an *object's* preview through another player, whose clip starts out empty: an `ExcludeClipRect` with nothing clipped to before it leaves none of the drawing, a turned `IntersectClipRect` becomes the upright box between its two corners, and an excluded rectangle does follow the transforms. The other three ways agree with each other, and Morph follows those.
>
> Clips are bounded: a file's clips may pass 5 million edges between them and hold 100,000 figures, after which one is passed over or taken as its box. EMF+ records are not played, clips among them: a file with EMF records beside them (what GDI+ writes unless told otherwise) is drawn and clipped from those, and one of EMF+ alone is blank.

> **Contributors**: True OLE rendering — re-running the embedded application — is not feasible in a static image renderer. Word's own behaviour for embedded objects is to display the cached preview image, which is what Morph does. Until 2026-10-27 this entry said the preview already rendered "through the existing image pipeline"; it did not — no VML picture was drawn then (see Legacy VML Shapes), so every `w:object` was blank.

---


## 7. Form Controls


### 7.1 Content Controls (Structured Document Tags)

Content controls are modern form fields introduced in Word 2007, using Structured Document Tags (SDT).

Model: `ContentControlElement` in `DocumentElements.cs`.
Parse: `DocumentParser` — SDT parsing with type detection.

> **Contributors — a block-level control can hold another directly.** A form that wraps a template's control in one of its own nests `w:sdt` > `w:sdtContent` > `w:sdt` > `w:sdtContent` > `w:p`, and the inner control's paragraphs and tables print like any other. The body and table-cell paths unwrapped only the outer control and took its direct `w:p`/`w:tbl` children, so an inner control and everything in it vanished without a trace: a briefing's whole answer, and the division in its clearance table, so the date below it moved up into the division's line. Every path now reads `UnwrappedChildren()` (`OpenXmlExtensions`), which unwraps nested controls and the other wrappers however deep, in document order (see Content in Wrapper Elements). Spec test: `NestedContentControlTests`.


#### Rich Text Content Control `DONE`

Free-form rich text input area.

- **OOXML**: `w:sdt` with `w:sdtPr` > `w:richText` (or no specific type)
- **Model**: `ContentControlElement` with `ContentControlType.RichText`
- **Test**: `content_control_inline/`


#### Plain Text Content Control `DONE`

Single-line plain text input.

- **OOXML**: `w:sdt` with `w:sdtPr` > `w:text`
- **Model**: `ContentControlElement` with `ContentControlType.PlainText`

> **Contributors — a FILLED run-level control stays inline, whatever its type.** Once `w:sdtContent` holds runs, those runs ARE the value and Word's print output lays them out inline with the rest of the paragraph — plain "☒ Yes", "Medium", "2025-06-15" with no box chrome (`content_control_inline`'s reference), and `labels/07`'s `[Name]` centred in its cell through the paragraph's own style. Routing a filled control through the block path emitted a `ContentControlElement` widget and split the paragraph around it, which cost three things: the value vanished from any header or footer (the band renders paragraphs and tables only, so a `COMPASS | <Title>` footer lost its title and stranded its page number on a second line — and the HTML cell path dropped it outright, losing all eight `[Name]`s), a centred label sat at the margin instead of inside its box, and an inline `Name: John Doe` came out as two paragraphs. This landed first for plain text (net corpus AE −0.058) and was widened 2026-08-19 to checkbox/combo/dropdown/date: `IsContentControlType` returns true only for controls whose cached content is EMPTY, a picture control without a picture among them — the checkbox glyph from its checked state, a date formatted from `w:fullDate`, or the grayed placeholder are the things the cached content genuinely cannot supply.


#### Checkbox Content Control `DONE`

Modern checkbox (checked/unchecked state).

- **OOXML**: `w14:checkbox` within `w:sdtPr`
- **Model**: `ContentControlElement` with `ContentControlType.CheckBox`
- **HTML**: the runs showing its value carry a `FormControl` (`Run.FormControl`); with `HtmlExportOptions.WriteFormControls` the export writes a disabled `<input type="checkbox">`, as it does for a legacy FORMCHECKBOX once in their place (`FormControlExportTests`)


#### ComboBox Content Control `DONE`

Editable dropdown allowing custom text input.

- **OOXML**: `w:comboBox` within `w:sdtPr` with `w:listItem` options
- **Model**: `ContentControlElement` with `ContentControlType.ComboBox`
- **HTML**: the runs showing its value carry a `FormControl` (`Run.FormControl`); with `HtmlExportOptions.WriteFormControls` the export writes a disabled `<input>` with a `<datalist>` of its items once in their place (`FormControlExportTests`)


#### DropDown Content Control `DONE`

Fixed-option dropdown selection.

- **OOXML**: `w:dropDownList` within `w:sdtPr` with `w:listItem` options
- **Model**: `ContentControlElement` with `ContentControlType.DropDownList`
- **HTML**: the runs showing its value carry a `FormControl` (`Run.FormControl`); with `HtmlExportOptions.WriteFormControls` the export writes a disabled `<select>`, its shown item chosen once in their place (`FormControlExportTests`)


#### Date Picker Content Control `DONE`

Date selection control with format string.

- **OOXML**: `w:date` within `w:sdtPr`
- **Model**: `ContentControlElement` with `ContentControlType.Date`
- **HTML**: the runs showing its value carry a `FormControl` (`Run.FormControl`); with `HtmlExportOptions.WriteFormControls` the export writes a disabled `<input type="date">` when it holds a `w:fullDate` once in their place (`FormControlExportTests`)


#### Picture Content Control `DONE`

Image placeholder that users can click to insert a picture.

- **OOXML**: `w:picture` within `w:sdtPr`
- **Model**: `ContentControlElement` with `ContentControlType.Picture`
- **Test**: `DataBindingTests` (one in a line keeps its picture there: it stood on a line of its own, without the picture, and split its paragraph in two)


#### Custom XML Data Binding `DONE`

An XPath that ties a content control to XML the file carries. Word shows what the XML says when it opens the file; the text in the markup is only what it showed when the file was last saved, and a program that fills in a template's XML leaves it stale.

- **OOXML**: `w:dataBinding` and `w15:dataBinding` within `w:sdtPr` (`w:xpath`, `w:storeItemID`, `w:prefixMappings`); `w:placeholder`, `w:showingPlcHdr`; `w15:repeatingSection`, `w15:repeatingSectionItem`
- **Parse**: `ContentBindings` (`src/Morph/OpenXml/Binding/`) fills the controls in the document's tree before the parser reads it, in the body, headers, footers, notes, comments and text boxes; `DataStores` finds the node, `BoundDate` writes a date, `PlaceholderParts` reads the glossary, `BoundPicture` a picture
- **Render**: every output, since the model already says it
- **Editing**: an edit of a bound control's text is written to its XML as well (`BoundEdits`, `DataStoreWriter`), or the next parse would put the old text back. The runs put in have no `Run.Source`, so what the page shows of a stale control is not taken for the text in the markup; opened for typing, the paragraph reads as the markup has it
- **Spec**: [DataBinding](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.databinding)
- **Test**: `DataBindingTests`, `BoundControlEditTests`

> **Contributors — what Word shows (Word 16, mode 15, read off its XPS, 2026-12-25).**
>
> - **The node** is the first the XPath finds, and counts only when it is an attribute or an element with nothing in it but one text (a CDATA section too). One that holds an element, a comment or an instruction, a `text()` node, a function's result, an XPath that finds nothing or is none, or a prefix with no namespace leaves the control as it is.
> - **The text** replaces what the control holds wherever the two differ, in the control's own `w:sdtPr/w:rPr` over the paragraph's style, whatever look the old text had; where they are alike the content and its look stay. White space is kept. A line break is one in a `w:text` with `w:multiLine` and under `w15:dataBinding`; in any other control the lines run together. A control of one paragraph, or in a cell, keeps the paragraph's properties.
> - **A blank node** shows the placeholder: the text held, when `w:showingPlcHdr` says that is it, or else the glossary's building block that `w:placeholder` names, in the block's own look, or else five spaces.
> - **A list** shows the item whose value the node is (exactly), or the node's text. **A date** is read from `yyyy`, `yyyy-MM`, `yyyyMMdd`, `yyyy-MM-dd` and that with `THH:mm`, seconds and a zone, and written in `w:dateFormat` and `w:lid`; one before 1900 is 1 January 1900, its seconds are always 0, and anything else is shown as it stands. **A checkbox** is checked by `true` and `1` alone, and shows the mark of its state. **A picture** is base64, fitted in the box of the one held at its own proportions.
> - **The store** is the one `w:storeItemID` names. With no id, or one the file does not have, every store is asked. Three are always there with these elements, blank when the file has no value: the core properties (`{6C3C8BC8-…}`: title, subject, creator, keywords, description, category, contentStatus), the extended ones (`{6668398D-…}`: Company, Manager) and the cover page (`{55AF091B-…}`: PublishDate, Abstract, CompanyAddress, CompanyPhone, CompanyFax, CompanyEmail).
> - **A repeating section** has an item for each node its XPath finds: those over the number go, and a missing one is a copy of the last, bound to its own node. An XPath that finds none leaves it alone.
> - **Formatted text** (`w15:dataBinding`) is a whole file as Flat OPC in the node, whose blocks take the control's place.
>
> Where Morph differs: a time in a zone is shown in UTC, not in the machine's own; a blank or unreadable picture node leaves the picture held, where Word draws a picture of its own; formatted text with a picture or a list in it, and formatted text of several paragraphs in a line, leave the control as Word last showed it. Of the corpus only `business/01` has a bound control, its title's, which is blank and shows its placeholder either way.

> **Contributors — the XML and the XPath come from the file.** A part is read with no document type and no resolver, `System.Xml.XPath` has no function that opens anything, and `BindingBudget` bounds what one document may cost: the XML read (32 MB), the moves an XPath makes (`BudgetedNavigator`; `//*[count(//*) = 0]` over 20,000 nodes would make 400 million), the text put in, and the elements copied for placeholders and the items of repeating sections, where 64 characters of XML count as an element does (`BindingBudget.SizeOf`). What is left over keeps the text it holds. An edit finds the nodes of all the controls it changed off one budget as well, and reads and writes each part it changes once (`DataStoreWriter`): read again for each control, a store of 2 MB ran out at the eighth, and the text typed in the rest was gone at the next parse.


### 7.2 Legacy Form Fields

Legacy form fields from Word 97-2003, using `w:fldChar` / `w:ffData` markup. `w:ffData` nests
INSIDE the begin `w:fldChar`; `ParseFormField` reads it there (with a run-level fallback).
Rendering follows Word's PRINT layout: only the checkbox draws a widget glyph — text and
dropdown fields print their cached result text inline through the ordinary field plumbing.

Model: `TextFormFieldElement`, `CheckBoxFormFieldElement`, `DropDownFormFieldElement` in `DocumentElements.cs`.


#### Legacy Text Fields `DONE`

Text input form fields with type variants (regular, number, date, current date/time).

- **OOXML**: `w:ffData` > `w:textInput` with `w:type`
- **Model**: `TextFormFieldElement` with `TextFormFieldType` enum, `MaxLength`, `DefaultText`, `Value`
- **Render**: the cached result runs between the field's separate/end flow inline — "Date: 01/01/2024" on one line, exactly Word's print output. No block widget is emitted (drawing one double-rendered the value).
- **HTML**: the result runs carry one `FormControl` (`FormControlKind.Text`, set at the field's end by the field tracker); with `HtmlExportOptions.WriteFormControls` the export writes a disabled `<input type="text">` holding the result, as wide as it, once in their place (`FormControlExportTests`)
- **Test**: `form_text_fields/`


#### Legacy Checkboxes `DONE`

Checkbox form fields with checked/unchecked state.

- **OOXML**: `w:ffData` > `w:checkBox` with `w:checked`, or `w:default` where the box has no `w:checked` (Word, over COM, 2026-12-24, `OnOffElementTests`)
- **Model**: `CheckBoxFormFieldElement` with `Checked` state
- **Render**: an INLINE run — ☐ U+2610 / ☒ U+2612 from the embedded `Morph Bullets` face (box ≈1.15em dipping below the baseline, matching Word's field rendering), sized by the ffData half-point size when present. Flows with the label text like Word ("☐ Option 1").
- **Test**: `form_checkboxes/`


#### Legacy Dropdowns `DONE`

Dropdown form fields with a list of options and selected index.

- **OOXML**: `w:ffData` > `w:ddList` with `w:listEntry` items and `w:result`
- **Model**: `DropDownFormFieldElement` with `Items` list and `SelectedIndex`
- **Render**: like text fields, the selected entry's cached text flows inline; no dropdown chrome in print output.
- **HTML**: as for text fields, the result runs share one `FormControl` holding the `w:listEntry` items; with `HtmlExportOptions.WriteFormControls` the export writes a disabled `<select>`, the shown entry chosen (`FormControlExportTests`)
- **Test**: `form_dropdowns/`

---


## 8. Themes & Styles


### 8.1 Theme Colors


#### Theme Color Resolution `DONE`

Resolving theme color references (Dark1, Light1, Accent1-6, etc.) to RGB values with color transforms.

- **OOXML**: `w:themeColor` / `w:themeFill` attributes, theme part `a:themeElements` > `a:clrScheme`
- **Spec**: [Theme Colors](http://officeopenxml.com/WPtheme.php)
- **Model**: `ThemeColors` with 12 named colors, `ColorTransforms` + `ColorTransform` records
- **Parse**: `ThemeParser.cs`; transforms read by `ShapeParser.ExtractColorTransforms`
- **Render**: `ColorTransforms.ApplyTo` — the single implementation for every colour path
- **Test**: `color_transform_shade_tint/`, `color_transform_hsl/`, `color_transform_order/`, `color_transform_theme_fill/` — one scenario per row of the model table below, each with its measured values in `notes.md`. Spec tests `CT_SchemeColorTests`, `HslColorConversionTests`

##### The colour transform model

OOXML carries **two unrelated families** of colour transform. They are not two encodings of one
operation, and applying either model to the other's input is wrong by up to half the channel range.
Measured against Word over 104 rendered swatches, kept as corpus fixtures so a regression fails a
test rather than going unnoticed — each carries its measured values in its own `notes.md`:

| Transform | Encoding | Model | Evidence | Fixture |
|-----------|----------|-------|----------|---------|
| `a:shade` / `a:tint` (DrawingML) | 0-100000, full precision | **Linear light**: `lin' = lin·f`, and `lin·f + (1−f)` for tint | exact on 24/24; an sRGB blend is out by up to 127 per channel, HSL luminance by up to 69 | `color_transform_shade_tint` |
| `a:lumMod` / `a:lumOff` / `a:satMod` / `a:satOff` | 0-100000+ | **HSL**; luminance clamped, **saturation NOT clamped** | unclamped exact on 24/24; clamping is out by up to 51 | `color_transform_hsl` |
| `w:themeShade` / `w:themeTint` (WordprocessingML) | 0-255 byte | **HSL luminance**: `L·(S/255)`, and `L·(T/255) + (255−T)/255` for tint | exact to 1 LSB on 12/12; linear light is out by up to 62 | `color_transform_theme_fill` |
| composition | — | **document order** | `lumMod`-then-`shade` gives 142748 where the reverse gives 182948; any fixed order mispredicts one by up to 94 | `color_transform_order` |

Three consequences worth keeping:

- **Saturation must not be clamped.** Word lets `a:satMod` drive HSL saturation past 1 and clips at
  the RGB byte, so 4472C4 at `satMod 400%` renders 003CFF, not the 0961FF a clamp parks it at. Over
  97% of the corpus's `a:satMod` values exceed 100%, so this is the common case, not an edge.
- **Identity transforms are skipped, not applied.** Word writes plenty of them — the corpus carries
  250 `a:shade val="100000"` and 36 `a:satMod val="100000"`. Both spaces quantise back to a byte per
  channel, so applying a nominal no-op still shifts a channel by one; it moved 176 corpus pages
  before `ColorTransform.IsIdentity` guarded it.
- **Consecutive HSL operations accumulate in HSL** rather than round-tripping through 8-bit RGB
  between each. `lumMod` immediately followed by `lumOff` is the commonest sequence in the corpus by
  a wide margin (1442 occurrences), and quantising between the pair costs an LSB.

The residual against Word is a single LSB on some byte-form theme shades, consistent with a rounding
difference in the HSL round trip; neither `Math.Round` nor truncation clears it on every sample.

> **Contributors**: every colour path — literal `a:srgbClr`/`a:sysClr`, `a:schemeClr`, `w:themeFill`
> shading and `w:themeColor` runs — resolves through `ColorTransforms.ApplyTo`. Adding a second
> implementation is how this subsystem went wrong before: a literal colour once took an sRGB blend
> while the identical transform on a scheme colour took HSL luminance, six shape-fill call sites
> dropped the transform children entirely, and `w:themeFillShade`/`w:themeFillTint` were parsed
> nowhere, so every tint of an accent painted as the flat accent.


### 8.2 Theme Fonts


#### Major / Minor Theme Fonts `DONE`

Theme-defined fonts for headings (major) and body text (minor).

- **OOXML**: `a:majorFont`, `a:minorFont` in theme part
- **Model**: `ThemeFonts.MajorFont`, `ThemeFonts.MinorFont`
- **Parse**: `ThemeParser.cs`

> **Contributors**: When a run references `w:rFonts` with theme values (`majorHAnsi`, `minorHAnsi`), the theme font name is substituted during parsing.


### 8.3 Style System


#### Style Inheritance & Cascading `DONE`

Style definitions with inheritance chains. Properties cascade: document defaults -> table styles -> numbering styles -> paragraph/run styles -> direct formatting.

- **OOXML**: `styles.xml` with `w:style` elements, `w:basedOn` for inheritance
- **Spec**: [Styles](http://officeopenxml.com/WPstyles.php)
- **Parse**: `DocumentParser` — style resolution during paragraph/run parsing

> **Contributors**: The parser resolves the full style chain during parsing, merging properties from base styles up to direct formatting. Style defaults (`w:docDefaults`) applied as the lowest-priority layer.
>
> **A paragraph that names no style is of the one marked `w:default`, whatever its id is (2026-12-24, `DefaultParagraphStyleTests`).** An id is the style's name in the language of the Word that made the document, so a German one has `Standard`. Text took the look of the style with the id `Normal` until then, and so none at all in such a document: with the default style bold, green and 24pt under either id, Word sets text of no style bold, green and 24pt, in a table too, and a style that only goes by the name Normal has no part in it.
>
> **The style levels and the toggles (2026-12-24, asked of Word 16 over COM, `StyleLevelTests`).** Within a level, the nearest style of the `w:basedOn` chain that declares a property has it, character styles included: a character style based on another brings the other's font, size, colour, spacing, scale, position, underline, border, shading and vertical alignment, a `w:color w:val="auto"` in the child resets the parent's, and a style based on one of another type takes nothing from it. Across the levels most properties go to the nearest level that declares them (character, paragraph, table, document defaults). `w:b`, `w:i`, `w:strike`, `w:caps`, `w:smallCaps`, `w:vanish`, `w:emboss`, `w:imprint` and `w:outline` do not: each level that declares the opposite of the document's default flips the state. So bold in the paragraph style and in the character style is regular, bold in all three is bold, and `w:val="0"` in a character style leaves a bold paragraph bold (agendas-minutes/09's `Strong`, SSIM +0.0057 on it). Where the document defaults are bold themselves it is the `w:val="0"` that flips. `w:dstrike` is not one of them, and direct formatting outranks the lot. `DocumentParser.ExtractStyleRunProperties` reads each chain into a `DeclaredRunProperties` (what the chain declares, apart from what it resolves to), and `ParseRunProperties` combines them.
>
> **A style defined twice is its LAST definition (2026-10-11, `_probe_headname_a` to `_f`, `StyleDefinitionRulesTests`).** complex_tables' styles part defines `Heading1` and `Heading2` twice — blue, regular, 16pt and 13pt first, and again at its end bold, black, 18pt and 14pt with space above and below. Word set the headings at 18.025 and 13.8pt on the second definitions' spacing in every variant of the probe (the styles renamed, lower-cased, given explicit zeros, a Normal defined beside them), and italics, centring and an indent added to the FIRST definition moved nothing: the later definition replaces the earlier whole. Every reader of the styles walks the part in order and takes the first match, so `DocumentParser.DropRedefinedStyles` removes the earlier definitions from the tree before anything reads it. That fixture's reference had been recorded as a Word style-repair anomaly; it was this rule, and with it the fixture's first page went from 34.7 mean grey levels to 2.5.
>
> **A literal line feed in `w:t` is a space, not a break.** The same fixture carries `COMPLEX` LF `MERGE` and `15-16` LF `Event` in single `w:t` elements, and Word's page has each on one line with a word space between; only `w:br` breaks a line. `ReplaceSeparatorsWithSpace` — which already did this for U+2028 and U+2029 — now covers LF and CR, which had been read as the engine's own mark for a `w:br`.


#### Document Defaults `DONE`

Default paragraph and run properties applied when no style or direct formatting overrides.

- **OOXML**: `w:docDefaults` > `w:rPrDefault`, `w:pPrDefault`
- **Model**: `DefaultFontSettings` — font "Aptos" (configurable). Size is resolved per document by `DocumentParser`, not held here: `builtInDefaultFontSizePoints` (12pt) or `specDefaultFontSizePoints` (10pt), per the rule below

> **Contributors**: The docDefaults text colour (`w:rPrDefault/w:color`, theme-resolved) is the base of the colour cascade — white defaults included; styles absorb it as they are built, and an explicit `w:color w:val="auto"` in a style or run resets it (see Text Color).
>
> **Default run size** (`DocumentParser.ResolveDocDefaultFontSizePoints`) keys on `docDefaults` *presence*, mirroring the after-spacing rule above. No styles part or no `docDefaults` element → Word's normal.dotm built-in **12pt** (`builtInDefaultFontSizePoints`, evidence-backed against `long_paragraph`). `docDefaults` present but no `w:rPrDefault/w:sz` → the ECMA-376 §17.3.2.38 default of 20 half-points = **10pt** (`specDefaultFontSizePoints`), because Word reads the omission as an explicit 10pt rather than falling through to its built-in. A `w:sz` on the `Normal` style still outranks the document default. Verified by rendering doctored copies through Word: injecting `w:sz="20"` into `brochures/05` (which declares `docDefaults` and no `w:sz` anywhere) reproduces Word's render with zero differing text pixels, while `w:sz="24"` repaginates it from 4 pages to 5. 23 corpus scenarios declare `docDefaults` without a `w:sz`. Test: `DocDefaultFontSizeTests`.
>
> **Default line spacing** (`DocumentParser.docDefaultLineSpacingMultiplier`): `pPrDefault/w:spacing/@w:line` under the auto rule is a document-wide multiplier (`w:line ÷ 240`) that styles inherit when they declare none of their own. Word-probe-confirmed three ways — doubling `agendas-minutes/07`'s declared `w:line="264"` to 480 takes Word's own render from 2 pages to 3 and removing it leaves Word single-spaced; it *does* reach table-cell paragraphs, so the long-suspected "cells are exempt" rule is wrong (`brochures/05` is almost entirely cell text and doubling its docDefault takes Word from 4 pages to 7); and an explicit style `w:line="240"` means single and outranks it. Where a document declares no `pPrDefault` `w:line`, the invented fallbacks still apply (1.04 for a style with no base, 1.08 for the no-style path, and `builtInLineSpacingMultiplier` 278/240 when there is no styles part, no `docDefaults`, or no `w:pPrDefault` element alongside no default paragraph style — see the after-spacing rule under Spacing Before / After).
>
> Landing it took three attempts and two prerequisites — the table style `w:pPr` step above, and the rule that an Auto multiplier must not scale an inline image — because it is half of a compensating pair with the default run size: the same documents omit `w:sz`, so an inflated 12pt was cancelling an under-inflated pitch. Together: 75 scenarios move, 55 better / 20 worse, net **−1.8694 AE**, SSIM **+3.8378**, and zero page-count changes in either direction. Measurements per experiment are in `src/page_counts.md` (17–21).

---


## 9. Typography


### 9.1 Hyphenation


#### Automatic Hyphenation `DONE`

Automatically breaks long words at syllable boundaries using hyphenation dictionaries.

- **OOXML**: `w:autoHyphenation` in document settings
- **Model**: `HyphenationSettings.AutoHyphenation`, carried onto each paragraph that does not suppress it as `ParagraphProperties.AutoHyphenation`
- **Render**: `CanonicalParagraphMeasurer.Wrap` breaks a word that does not fit at the latest of its hyphenation points (`Hyphenator`: Liang's algorithm over TeX's American English patterns, bundled in `src/Morph/Hyphenation/` with their notice, at least two letters before a break and three after) whose head and hyphen still fit — only where wrapping it whole would leave more than the hyphenation zone empty, within the consecutive-hyphen limit, and never in a word of capitals under `w:doNotHyphenateCaps`. The head's text carries the hyphen, so every painter draws it. Since 2026-10-28; until then the settings were read and nothing hyphenated.
- **Test**: `hyphenation_auto/`, `hyphenation_suppressed/`, spec tests `HyphenatorTests`

> **Contributors**: Word's current references break "hy-/phens", "an-/other" and "Telecommunica-/tions", and the render breaks every line of both fixtures where Word does (XPS, 2026-10-28). Only a word within one run is hyphenated, and only English patterns are bundled, whatever the run's language.


#### Soft Hyphens `DONE`

Optional break points inserted manually — hyphen shown only if word breaks there.

- **OOXML**: `w:softHyphen`, parsed to the Unicode soft hyphen (U+00AD)
- **Render**: dropped from the text `CanonicalParagraphMeasurer.Flatten` lays out, so it takes no room and paints nothing; `SourceIndex.Cursor.Find` steps over it as over a dropped space. Breaking a word at one is not modelled.
- **Test**: `hyphenation_soft/`, `TextDrawingTests`

> **Contributors — shown mid-word from 2026-11-08 to 2026-11-28.** The engine kept U+00AD in the text, which the shaping draw used to hide; once every glyph was drawn where Word's pen stands (`PlacedRun.GlyphX`) it drew the face's hyphen glyph and took its width (hyphenation_soft: "hy-phens", "in-vis-ible", its first line 34px past Word's). Word's XPS shows none: in `_probe_smallcaps` "Soft" and "hyphen" stand flush.


#### Non-breaking Hyphens `DONE`

Hyphens that prevent line breaks at that position.

- **OOXML**: `w:noBreakHyphen` element
- **Render**: parsed to U+2011, which `CanonicalParagraphMeasurer.Flatten` swaps for a plain `-` after tokenizing, so it is measured and drawn as the face's hyphen and is still no place to break (the dash split never sees it); `SourceIndex.Cursor.Drawn` mirrors the swap. Until 2026-11-28 the engine drew U+2011 itself, which Aptos does not map: hyphenation_nonbreaking's "non-breaking" and phone number drew `.notdef` boxes.
- **Test**: `hyphenation_nonbreaking/`, `TextDrawingTests`

> **The no-break space (U+00A0) follows the same shape** (`CanonicalParagraphMeasurer.Flatten`): tokenization splits only on ' ', so an nbsp glues its neighbours into one unbreakable token, and the token's TEXT then swaps the nbsp for a plain space before measuring and painting — Word draws it at the ordinary space advance, while a face that leaves U+00A0 unmapped resolved it to `.notdef`'s wide advance (business-plans/05 drew "designed to improve" with a double-width gap). The HTML export mirrors the presentation half (`HtmlExporter.SoftenNoBreakSpaces`): a single inter-word nbsp exports as a plain space so the browser's substitute face cannot widen it, while one beside another space, or at a text edge, keeps its `&#160;` against collapsing.


#### Hyphenation Zone `DONE`

Maximum distance from the right margin that a word can extend before hyphenation is attempted.

- **OOXML**: `w:hyphenationZone` in document settings
- **Model**: `HyphenationSettings.HyphenationZone`


#### Consecutive Hyphen Limit `DONE`

Maximum number of consecutive lines ending with a hyphen.

- **OOXML**: `w:consecutiveHyphenLimit`
- **Model**: `HyphenationSettings.ConsecutiveHyphenLimit`


#### Don't Hyphenate Caps `DONE`

Prevents hyphenation of all-uppercase words.

- **OOXML**: `w:doNotHyphenateCaps`
- **Model**: `HyphenationSettings.DoNotHyphenateCaps`


### 9.2 Tab Stops


#### Tab Stops `DONE`

Positioned alignment points within a paragraph. Types: left, center, right, decimal. Optional leader characters (dots, dashes, etc.).

- **OOXML**: `w:tabs` > `w:tab` with `w:val` (type), `w:pos` (position), `w:leader`; `w:defaultTabStop` in settings.xml; `<w:tab/>` character in runs; `<w:ptab/>` absolute position tabs
- **Parse**: `DocumentParser.ParseTabs()`, `ExtractDefaultTabStop()` in `Morph/OpenXml/Parsing/DocumentParser.cs`
- **Model**: `ParagraphProperties.TabStops`, `ParagraphProperties.DefaultTabStopPoints`, `Run.IsTab` in `Morph/Parsing/DocumentElements.cs`
- **Render**: `TabStopResolver` in `Morph/Rendering/TabStopResolver.cs`; `HandleTab` + `RenderTabFiller` in each `TextRenderer`; bar-tab rules via `DrawBarTabs` in each raster `TextRenderer` and `Morph.Pdf/PdfTextEngine.cs`; leaders by `LeaderTiling` in `Morph/Rendering/LeaderTiling.cs` and each painter's `DrawLeader`
- **Test**: `tab_stops`, `decimal_tabs`, plus `TabStopResolverTests` in `src/Tests/SpecTests/Section2_Structures/` and `LeaderTilingTests`, `TabPullBackTests`, `TabRunOverTests`, `TabAdvanceWrapTests`, `TabPastIndentTests` and `DrawnLineTests` in `src/Tests/SpecTests/Layout/`
- **Spec**: [Tab Stops](http://officeopenxml.com/WPtab.php)

> **AI**: Implemented: left/center/right/decimal explicit stops, default-tab fallback (`w:defaultTabStop`), `w:val="clear"` removal, inherited stops via paragraph styles, dot/hyphen/middleDot leader glyphs drawn on Word's grid of the page (below), underscore and heavy leaders as a baseline rule across the underscores Word draws there. Decimal alignment scans the following runs for the first `.` and aligns that x at the tab position; falls back to Right when no decimal is present (matches Word). Centre or decimal text that would run past the right indent (from a stop inside it) or the margin (from a stop at or past an indent, mode 15 only) is pulled back to end there, as a right stop there would set it; mode 14 centres text on a stop past the indent and lets it run over (Word-probed over COM 2026-12-15, `TabStopResolver.PullBackEnd`, `TabPullBackTests`). A tab is a place to break the line, even inside a word: a left or default tab whose text does not fit goes to the next line with it (Word-probed the same day, `TabAdvanceWrapTests`); text a right, centre or decimal stop cannot fit goes to the next line the same way in mode 15 and, from a stop inside the right indent, in mode 14, where the words that fit end at the stop and the rest wrap. Mode 14 sets the text of any stop at or past the right indent as the stop says and never wraps for it, a right stop's from the pen and a left stop's from the stop (rendered through Word and read off its XPS, `TabStopResolver.RunsOver`, `TabRunOverTests`, `TabPastIndentTests`). Mode 15 lets the line run on into a right indent instead: a tab to a stop at or past the indent and not past the margin stays on the line, a right stop's text that cannot end at the stop starts at the pen, centre and decimal text is pulled back to end at the margin rather than the indent, and the text after the tab, left stops' too, breaks at the margin, mid-word if it must; the next line wraps at the indent again (rendered through Word 2026-12-16, `TabStopResolver.ReachesMargin`, `TabPastIndentTests`). A tab whose text does not fit the line it wraps to has nowhere further to go, and its text is broken where that line ends, in either mode, although it would fit a line of its own; when none of it fits, the tab takes a line to itself (`CanonicalParagraphMeasurer.BuildWrap`, `BreakTabbedWord`). A word longer than the whole measure has already been cut into measure-long pieces (`SplitOverlong`), and breaks from those: 80 "M"s from the pen at a stop at the indent set 21, 22 and 37 on three lines, where Word sets 21, 43 and 16. Bar tabs draw a vertical line at the stop's position on every line of the paragraph (independent of `<w:tab/>` characters) — `DrawBarTabs` in each backend. `num` tabs alias to Left (the parser falls them through to `TabAlignment.Left`) since their behaviour in modern Word is identical to a left-aligned tab inside a numbered-list paragraph. When a tab destination falls behind the cursor it goes on to the next default stop; how a tab's advance counts against the line is below. A Right/Center/Decimal stop past the paragraph's wrap width CLAMPS to the wrap width, or to the right indent where the paragraph has one (where Word ended 100pt of text from stops at 480 and 500pt, and sent 300pt to the next line to end there: `TabStopResolver.ClampedEnd`) — TOC styles carry full-page stops into narrow cells, and Word right-aligns the page numbers at the cell edge (business-plans/12/13, verified against Word's renders). The clamp is compatibility mode 15's alone (`CompatibilitySettings.ClampsTabStops`, Word-probed 2026-11-01 on `_probe_tabspill`, a right stop before 16pt text): in a 250pt cell with 36pt right padding, stops at 241pt (inside the padding), 450pt and 550pt all end the text at the content edge, 214pt, in mode 15, and on the stop itself in a document declaring no mode — out past the cell's edge, and in a body paragraph out past the right margin. The edge is the content edge in every case, never the cell's: an earlier reading of business-plans/12 had Word's page numbers spilling into the right padding, and they end within 2px of Morph's.

> **A leader's glyphs stand on a grid of the PAGE, a whole number of pixels apart (2026-11-03, `LeaderTiling`, `LeaderTilingTests`).** Word-probed with `_probe_leader`, read off its XPS: dot leaders in Calibri, Times New Roman and Arial at 8 to 48pt, in compatibility modes 14 and 15 (they drew identically). Word draws a leader as its glyph repeated `round(advance × round(ppem))` pixels of its 120-dpi grid apart — the glyph's advance at the em rounded to a whole pixel, rounded to a whole pixel, the same rounding `DrawAtWordPixels` gives text — so 11pt Calibri's dots are 5px (3pt) apart where their advance is 2.78pt, and 10pt's 4px (2.4pt) where it is 2.52pt. It puts them on the places of that pitch counted from the page's left edge: the first at or after the tab's start, the last the last to END by the text after the tab. A 24pt Calibri leader's first dot stepped from place to place of a 6pt grid as the text before its tab grew a thin letter at a time, and stayed put as the indent grew by fractions of the pitch, in a section whose margin was 3pt wider, and in a table cell starting 50.15pt into the text. So a table of contents' dots line up from entry to entry, and a leader can start up to a pitch past the text before it. An underscore leader and a heavy one are both drawn as underscores (`_`) on the same grid; the painters stroke a rule across exactly the extent those underscores cover. The painters had tiled each leader from its own start at the glyph's linear advance: 146 dots across table_of_contents/01's line where Word draws 135, the earlier claim that this was the measured pitch having read Word's 6.3px as the linear 5.78. Word draws each run of 32 glyphs from a place about 0.1% further on than the grid, so a page-wide leader's last dots stand up to 0.4pt right of it: that is the whole page's stretch, which the painters apply since 2026-12-17 (`PageStretch`, under Standard Page Sizes). Not modelled, under half a point: at 48pt the pitch came out 0.025pt over its whole pixels. Corpus effect: every page with a leader moved closer to Word on Skia and ImageSharp and none moved away — business-plans/15 page 2 SSIM 0.850 → 0.888, table_of_contents/01 0.974 → 0.981, brochures/05 page 2 0.938 → 0.944 — and table_of_contents/01's full-width entries now draw Word's 135 dots from the same first pixel to the same last. The PDF file places every dot exactly, but its pages score a little behind the raster ones (business-plans/15 page 2 fell 0.851 → 0.842) because PDFium, which renders them for the comparison, rounds a font's declared widths to whole thousandths of an em (Calibri's dot, 252.44, to 252), so its dots fall about 0.02px a pitch behind and a full line's last ones stand 2-3px short. business-plans/15's bold entries still end a dot short of Word's: their page numbers stand 3px left of Word's, which is the number's placement and not the leader's.

> **The first line's tabs, and the hanging indent's stop.** A tab on a paragraph's first line resolves from where that line's text starts (`CanonicalParagraphMeasurer.FirstLineTextStart`): LeftIndent + firstLine − hanging, or past a list paragraph's marker (`MarkerTextShift`); stops stay measured from the margin. A hanging first line also has a Left stop at the LeftIndent, the hanging indent's own (`WithHangingStop`): "5.1⇥De" hanging 28.5pt from a 28.5pt LeftIndent, with a centre stop at 207.65pt, sets "De" at the LeftIndent. Word's compatibility option `w:noTabHangInd` ("Don't add automatic tab stop for hanging indent", `CompatibilitySettings.NoHangingIndentTabStop`) takes that stop away, and the tab goes on to the paragraph's own stops or the defaults. A tab straight after a tab starts from the stop the first reached, not from the pen rounded onto the pixel grid, which can fall a hair short of it. `HangingFirstLineTabTests`; the first-line, list and `noTabHangInd` cases are not Word-probed.
>
> **Where a tab's text is drawn, and the default stops (Word 16, XPS-read 2026-12-28, modes 12, 14 and 15; `DrawnLineTests`, `TabStopResolverTests`).** The text after a left tab starts on the pixel nearest its stop, and right, centred and decimal text is set by the width it is drawn at, not by the one it was laid out on (Kerning, "how Word's pen goes along a line"). Right, centred or decimal text too wide for its stop starts at the pen, in every mode. The default stops are the multiples of the default width counted from the MARGIN, on both sides of it, whatever the paragraph's indent: a paragraph hanging out of the margin has them at −36pt and 0. A stop within a hundredth of a point of the pen is one the pen has reached. The resolver is handed the pen and the text's width unrounded; on the pixel grid they had taken a tab to the stop before or after Word's.
>
> **What a tab costs its line, and bar stops (Word-probed over COM, Word 16, modes 14 and 15, 2026-12-06; `TabAdvanceWrapTests`, `TabStopResolverTests`).** A tab is part of the word around it, and the line breaker charges the pen it moves (`BuildWrap`'s `TabbedPixels`, which lays the line out as `BuildLineItems` will, without making its segments). A tab to a left stop or a default stop is charged in full: the text after it wraps at the margin as from anywhere else. A tab to a right, centre or decimal stop is not charged: "Name⇥word1 word2 …" with any of the three at 200pt runs on past the margin no differently than without the tab. A LEFT tab after one of those charges again from its own stop, so the aligned tab's advance stops being forgiven there: "Name⇥Value⇥word1 …" in Arial 12, with a right stop at 200pt and a left at 250pt, puts word5 at 394.2pt and word6 at 430.2pt, and wraps after word6 on a 468pt measure and after word5 on a 451.3pt one. A bar stop (`w:val="bar"`) only draws its rule: a tab passes it by for the next stop (a bar at 100pt and a left stop at 200pt send a tab at 8pt to 199.8pt), and the default stops do not start after it (a bar alone sends a tab at 8pt to the 36pt default, and one ending near 136pt to 144pt) — `TabStopResolver.IsStop`. Morph had stopped tabs at bar stops and counted them as the last explicit stop.
>
> **Absolute position tabs (`w:ptab`).** These snap to no stop list: they jump to a position taken from the text area and align the following text there, which is how Word pins a footer's page number to the right margin or centres a header's marking without a stop. Modelled on `Run.PositionalTab` rather than resolved at parse time, because the position depends on the measure the paragraph is finally laid out in; `CanonicalParagraphMeasurer` resolves it against the column width beside the ordinary stop path, and a `w:leader` fills the gap exactly as a stop's does. `w:relativeTo` margin and page both resolve to that measure, `indent` to the paragraph's own left indent. A ptab that would pull text back behind the pen collapses, as a stop does. Word-probed against left/right/centre stops and right/centre/leadered ptabs in one render — Morph now lands all five within 3px.
>
> **Exporters**: the HTML export lays a paragraph with DECLARED stops out as a flex row
> (`HtmlExporter.TryWriteTabbedParagraph`): a left/center stop sizes the preceding segment's box
> to the stop position; a right/decimal stop at (or within 40pt of) the content's right edge
> becomes a stretching filler carrying the leader as a dotted/dashed/solid rule — the TOC and
> signature-underline patterns; a mid-line right/decimal stop right-justifies the following
> segment inside a box ending at the stop (decimal degrades to right, which coincides with it
> when the column's values carry equal fraction digits — `decimal_tabs/01`). Tabs pair with
> stops in declaration order; a tab riding the DEFAULT 36pt grid still collapses to a single
> space, because its landing position depends on the text width before it, which a reflowing
> export cannot know (`resumes/14`/`resumes/16` are that residue). Markdown keeps the
> single-space collapse. HEADINGS take the same flex form inside their `<hN>` tag
> (`PlanTabbedHeading` + `WriteTabbedSegments`, 2026-08-20) so a tabbed heading keeps its
> semantics and stylesheet weight — resumes/18's "date<tab>title" Experience rows are the
> shape that demanded it, previously collapsing to one space-joined line. A paragraph in a
> TABLE CELL takes the form too (2026-10-12, `HtmlTableCellExportTests`): it is written as a
> block of flex boxes instead of being joined inline with the rest of the cell, and its stops
> are read against the cell's own measure (`CellMeasure`: the declared width less the side
> margins) rather than the page's, so a right stop past the cell's edge — where Word draws it
> AT the edge — stretches its leader to the edge. table_of_contents/03's entries and the
> contents panels of brochures/05, business-plans/12 and business-plans/13 had run their
> page numbers on after the titles with no leader.
>
> A tab goes to the first stop PAST the pen, so tabs no longer pair with the first stops
> declared whatever the text before them (`ReachableStops`, `HtmlTabStopExportTests`). The
> export measures nothing, so the pen is a lower bound — 0.2em for every character — and only
> a stop the text has certainly passed is skipped; a stop it may or may not have reached is
> taken, as every stop was before. resumes/11's three columns stand on stops at 36, 216 and
> 396pt behind an entry wider than 36pt, and business-plans/13's contents style declares two
> stops 22pt and 25pt in ahead of the ones its page numbers use.

> **A leading tab must survive the split anchored art causes.** `ParseParagraph` breaks a paragraph's runs around anchored art so the art keeps its place in document order. Runs made only of tabs are not a paragraph though: flushing them strands the tab from the text it was advancing, so the continuation restarts at the indent, and a phantom blank line is left behind. That is how `Classification`'s header — a leading `<w:tab/>` against a centre stop, with an anchored decorative rule between it and the text — rendered its marking hard against the left margin, one line low. `IsTabOnly` holds those runs back to join the continuation; the art is out of flow, so nothing about the ordering changes.


### 9.3 Bidirectional Text


> **Contributors — a decimal stop stands the decimal point on it (2026-11-28).** `TabStopResolver` takes the width of the text up to its decimal point and aligns that on a decimal stop, falling back to a right stop's alignment where the text has none; the measurer never passed it (`CanonicalParagraphMeasurer.MeasureDecimalPrefix`), so every decimal stop aligned its text's end. decimal_tabs/01's prices stood 29px left of Word's.

#### Right-to-Left (RTL) Text `DONE`

Support for RTL languages (Arabic, Hebrew) and mixed-direction paragraphs.

- **OOXML**: `w:bidi` (paragraph direction), `w:rtl` (run direction)
- **Spec**: [BiDi](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.bidirectional)
- **Model**: `ParagraphProperties.IsRightToLeft`, `RunProperties.IsRightToLeft`
- **Parse**: `BiDi` on paragraph properties and `RightToLeftText` on run properties — both are OnOff toggles
- **Render**: a right-to-left paragraph's `w:jc` and `w:ind` name its start and end sides, which the parser turns into left and right (`DocumentParser.ParseParagraph`): no `jc`, `left` and `start` align it right, `right` and `end` left, `center` stays, and `w:left` indents from the right margin and `w:right` from the left. Its first line's indent is at the right too: the layout narrows the first line by it without moving its left edge (`Fragmenter.StartShift`). Glyph order within RTL runs is not reversed (no BiDi shaper), so Arabic/Hebrew text still flows left-to-right within each run, but the line lands on the correct edge. A justified RTL paragraph's last line, which is not stretched, ends at the right (`Fragmenter.PlacedAlignment`; a footnote's lines are left as they were). A `w:rtl` run, or one marked `w:cs`, is set in the complex-script slot (2026-11-29, `DocumentParser.ParseRunProperties`): `rFonts/@cs`, `w:szCs`, `w:bCs` and `w:iCs` in place of the Latin ones, the face falling back to docDefaults' `@cs` and then to Times New Roman. `_probe_rtlfont` (feature_capture/01, whose package has no styles part) draws "All features" in Times New Roman at 12pt where its Latin text is Aptos, and Morph had drawn it in Aptos. Not read: a complex-script face or size a style declares, and the theme's `cstheme` slots, which the Office themes leave empty.
- **Test**: `rtl_paragraph/`, `feature_capture/01`, `ParagraphDirectionTests`

> **Contributors — probed in Word 16 (`_probe_bidi`, 2026-11-28)**, 14pt lines on a Letter page with 1in margins: with no jc, jc="left" or jc="start" the line ends at the right margin (x=1125 at 150 DPI), with jc="right" or "end" it starts at the left (152); `w:left="1440"` ends it at 975 and `w:right="1440"` leaves it at 1126; `w:firstLine="1440"` ends the first line at 975 and the second at 1123; and a justified paragraph's last line ends at 1123. The engine never read `IsRightToLeft` after the per-backend renderers went (an engine-flip orphan), so rtl_paragraph and feature_capture/01 set their RTL lines at the left until then. In a left-to-right paragraph `w:jc="end"` is the right, which the parser read as left.

> **AI**: Full BiDi rendering needs the Unicode BiDi algorithm + an RTL-aware shaper (HarfBuzz available in SkiaSharp via `SKShaper`, but the line-layout pipeline assumes LTR run order). The right-edge-flip is the largest layout win without that infrastructure — for RTL templates whose runs are already authored in visual order (a common pattern for entirely-RTL documents) the result matches Word.

---


## 10. Document Infrastructure


### 10.1 Compatibility


#### Compatibility Mode `DONE`

Word version compatibility affecting layout behavior (Word 2010 = mode 14, Word 2013+ = mode 15).

- **OOXML**: `w:compat` > `w:compatSetting` with `w:name="compatibilityMode"`
- **Model**: `CompatibilitySettings.CompatibilityMode`
- **Test**: `compatibility_mode_14/`

> **Contributors**: Mode affects line spacing tolerances and table cell spacing rules. Mode 15 = 2% page tolerance, mode <= 14 = 1%. A document that declares no compatibilityMode parses as mode 12 (ECMA-376), matching Word; the `CompatibilitySettings` record default of 15 applies only to HTML-sourced documents. Mode >= 15 also gates the drop of spacing-before after explicit page breaks (see Spacing Before / After).
>
> **Contributors — a file saved as "Strict Open XML Document" (`StrictToTransitional`, `OoxmlUnits`; 2026-12-24).** `StrictToTransitional.Normalize` rewrites the namespaces and relationship types before the SDK opens the package. What it leaves, the readers read, since a Transitional file may carry it too:
>
> - **A measure may carry its unit** (`ST_UniversalMeasure`). Word writes nearly every one in points in a Strict file: `w:pgSz w:w="612pt"`, `w:spacing w:line="12.95pt"`. Read them with `OoxmlUnits.TwipsToPoints` or `HalfPointsToPoints`, which go by the attribute's text, never with `double.Parse` or the SDK's typed value: the first throws and the second has no value at all for "612pt". A `w:line` under the auto rule is 240ths of a line written as if they were twips, so 12.95pt is 259 (`LineMultiple`). A `w:tblW` or `w:tcW` in percent is "100.0%" (`WidthFraction`), and `w:w` "150%". `MeasureWithUnitTests` holds a page per measure.
> - **The sides are named by the reading direction**: `w:ind w:start`, a table's and a cell's `w:start` and `w:end` borders and margins, `w:jc w:val="end"`. LibreOffice writes a table's borders so in a Transitional file. `OpenXmlExtensions.LeftSide`, `RightSide`, `LeftPoints` and `RightPoints` read either.
>
> - **A cell's text direction** is `lr`, `rl` or `tb` for `btLr`, `tbRl` or `lrTb`.
>
> Only a Strict file spells a drawing so, and `StrictDrawings` rewrites it with the namespaces: Word puts a shape, a group and a canvas in the drawing's own namespace (the one of `wp:inline`) with a text box's content as `wne:txbxContent`, and writes DrawingML's percentages with their sign (`a:lumMod val="50%"`), thousandths of a percent in a Transitional file and whole percents in a chart.
>
> 84 documents of the corpus saved by Word both ways: before, 83 of the Strict copies threw; now 81 lay out as their Transitional copy does, and the other three differ by what Word itself changed (it drops `doNotUseHTMLParagraphAutoSpacing`, and writes a table's indent of -5 as `0.25pt`).
>
> **Contributors — a relationship to a part the file does not hold (`WordPackage`; probed over COM, Word 16, 2026-12-24).** The SDK throws for one as soon as it reads any part's tree. Word opens a file whose picture (`media/missing.png`, `../NULL`), styles, settings, numbering, font table, embedded object or thumbnail is missing, and calls it corrupt for a theme or custom XML, and for a header, footer, note, comments, chart or `w:altChunk` the document uses; Morph throws for those still. Open a Word package through `WordPackage`, never `WordprocessingDocument.Open`. An edited file keeps the relationship, led to `NULL`. Word keeps a missing picture's room with a placeholder; Morph leaves the picture out (`MissingPartTests`).


#### Content in Wrapper Elements `DONE`

Markup that marks text or blocks without changing how they print: smart tags, custom XML markup, content controls, text set in a direction of its own and alternate content. What a wrapper holds prints as if it stood in the wrapper's place.

- **OOXML**: `w:smartTag`, `w:customXml`, `w:sdt`, `w:dir`, `w:bdo`, `mc:AlternateContent`, around runs, paragraphs and tables, rows or cells, in the body, headers, footers, notes, comments and text boxes, and inside one another
- **Parse**: `OpenXmlExtensions.UnwrappedChildren` (blocks, rows and cells), `DocumentParser.ParagraphChildren` (what stands in a line), `DocumentParser.RunChildren` (an `mc:AlternateContent` in a run), `SmartTags` (smart tags)
- **Test**: `WrappedContentTests`, `NestedContentControlTests`, `LivePackageTests.SmartTags_AreDrawnFromALivePackage_AndKeptInIt`

> **Contributors — one set of walks, for every wrapper (Word-probed 2026-12-23).** Each place that read a container's children used to name the wrappers it knew, and each knew different ones, so the same wrapper kept its text in the body and lost it in a table, a header or a link: of 104 probe documents, each one wrapper in one place, 20 printed the words Word prints. Every walk now goes through the methods above, and 90 do. A new place that reads children goes through them too, and a new wrapper is added to them, not to the caller.
>
> - **Smart tags are taken out before the parser reads anything.** Word 2002 to 2007 wrapped each date, place and name it recognised in one, so a sentence printed without its date. `SmartTags.Strip` takes the tags out of the XML of a part `PartLoader` loads; `SmartTags.Unwrap` takes them out of a tree the SDK has loaded, and joins the `restore` journal, so an edited document keeps its tags. `SourceRuns` counts a run in one as it does any other, so its text has a `Source` and can be edited where it stands. OfficeOpenXml has had a class for `w:smartTag` (`SmartTagRun`) since 0.5.0, and loaded the tag and everything in it as `OpenXmlUnknownElement` before: a version that gives a class to an element Morph looks for as an unknown one makes Morph miss it, without an error.
> - **An `mc:AlternateContent` reads the first `mc:Choice` whose namespaces are understood, else its `mc:Fallback`** (`SelectedBranch`). Word writes an emoji as one inside a run (`w16se:symEx`, the character itself as the fallback) and its font as another in the run's properties (`DeclaredFonts`).
> - **A run can hold text and a drawing.** python-docx writes such runs, and all of their text was dropped. `ParseRun` reports how many model runs come before each drawing (`placesAt`), and the paragraph draws it there.
> - **A link in a content control keeps its address.** The control's runs were read without the link around them, so resumes/05's and newsletters/06's e-mail and web addresses reached the HTML and Markdown as plain text.
>
> Still short of Word: Latin text in `w:bdo w:val="rtl"` prints in its own order, where Word reverses it; and a `w:fldSimple`, `w:hyperlink` or `w:customXml` directly inside `w:ins`, which the schema does not allow and Word does not write, is not read, as the SDK loads it as unknown.


### 10.2 Font Resolution


#### System & Office Font Discovery `DONE`

Multi-source font lookup: system fonts, Office private fonts, cloud font cache, user fonts.

- **Model**: `FontCacheLoader.cs`, `FontHelpers.cs`, `RenderContext.cs`

Font search locations:

| Source | Path |
|--------|------|
| System | Default OS font directories |
| Office Private | `Program Files\Microsoft Office\root\vfs\Fonts\private\` |
| Cloud Cache | `%LOCALAPPDATA%\Microsoft\FontCache\4\CloudFonts\` |
| User Fonts | `%LOCALAPPDATA%\Microsoft\Windows\Fonts\` |
| macOS Office | `/Applications/Microsoft */Contents/Resources/DFonts` |

> **Contributors**: Resolution order: effective candidate (weight suffix stripped) -> original name -> stripped base name -> `FontFallbacks` dictionary -> custom callback -> error. Typefaces cached per `(family, weight, slant)` tuple.


#### Font Fallback Mappings `DONE`

Known substitution pairs for common font families.

- **Model**: `FontHelpers.FontFallbacks` dictionary

Known mappings include:
- Segoe UI Variable Display/Text/Small -> Segoe UI
- Segoe UI Variable (the bare family, which Word cannot select: `FontHelpers.WordCannotSelect`) -> Calibri, even where the face is installed; see `docs/fonts.md`
- Avenir Next LT Pro -> Century Gothic
- AvenirNext LT Pro / AvenirNext LT Pro Medium (a misspelling Word cannot select) -> Calibri
- Sagona -> Georgia

> **A face Word itself draws in its substitute is covered (2026-11-29).** Two of the mappings are not stand-ins but the face Word draws, read off its XPS: "Segoe UI Variable" and newsletters/07's misspelt "AvenirNext LT Pro Medium", both Calibri (`FontHelpers.WordDrawsInFallback`). `FontResolver.Covers` counts them as served, so their text is drawn at Calibri's whole pixels as Word draws it (`CanonicalParagraphMeasurer.DrawAtWordPixels`), where a true stand-in, with pixels of its own, is drawn as laid out. newsletters/07's subtitle, tracked 1pt, had its spaces drawn 2px short of Word's 7 at the linear advances (+0.016 and +0.025 on its two pages), and agendas-minutes/02 and resumes/19 came closer too.

> **Consumers**: Set `ExportOptions.FontFallback` to provide custom mappings for fonts not covered by built-in fallbacks. (The PDF backend resolves through the same shared resolver, so the delegate applies to it exactly as to the raster backends.)


### 10.3 Conversion Options


#### DPI Setting `DONE`

Output resolution in dots per inch (default 150).

- **Model**: `ImageExportOptions.Dpi`

> **Consumers**: Higher DPI = larger images with more detail. 150 DPI is good for screen viewing. Use 300 for print quality.


#### Font Width Scale `DONE`

Multiplier applied to character width measurements for Word-compatible layout (default 1.0; use 1.08 to better match Word).

- **Model**: `ImageExportOptions.FontWidthScale`, `PdfExportOptions.FontWidthScale`

> **Consumers**: Adjusts text wrapping to better match Word's layout engine. Values > 1.0 produce earlier line wrapping. The default is 1.0; 1.08 provides good compatibility with Word. Honoured by every backend: the PDF engine (`PdfTextEngine`) scales the glyph advances that drive wrapping and right/decimal tab stops, and advances the draw pen by the same widths.


#### Custom Font Fallback Callback `DONE`

User-provided function to resolve missing font names.

- **Model**: `ExportOptions.FontFallback` — `Func<string, string?>`

> **Consumers**: Return a font name to use as a substitute, or null to continue with built-in fallback chain. Honoured by every backend: the PDF path through the same shared resolver the raster backends use. It sits on the shared record rather than the two rendering ones because a workbook resolves fonts at PARSE time — Excel's column-width unit is a glyph of the body font — so it decides the grid geometry of the HTML and Markdown exports too.

---


## 11. Annotations & References


### 11.1 Hyperlinks


#### Hyperlinks `DONE`

Clickable links to external URLs or internal bookmarks. Rendered as styled text (typically blue/underlined).

- **OOXML**: `w:hyperlink` with `r:id` (external) or `w:anchor` (internal)
- **Spec**: [Hyperlinks](http://officeopenxml.com/WPhyperlink.php)
- **Model**: Parsed as styled runs within `ParagraphElement`; the resolved target is captured on each run as `Run.HyperlinkUrl` (`r:id` → relationship URI, `w:anchor` → `#anchor`). A picture inside a link (a logo, a social icon) is drawn as anywhere else: an inline one is a picture run carrying the link (`Run.WithHyperlink`), a floating one a floating element. A link's children are read as the paragraph's own are, each run taking its address, so a page number in one is live (see Field Codes). The address is looked up in the part the link is in (`DocumentParser.HyperlinkUrls`): relationship ids are the part's own, so a header's `rId1` is not the document's.
- **Test**: `hyperlinks/`, spec tests `LinkedPictureTests`, `FieldRunsTests`

> **Consumers**: Hyperlink text renders with its styled formatting. Links are visual only in the raster (PNG/PDF) output — the page does not contain clickable regions — but the HTML and Markdown exporters emit real `<a href>` / `[text](url)` links from `Run.HyperlinkUrl`. The HTML anchor carries `color: inherit; text-decoration: inherit`: the link's LOOK comes from the document's own resolved runs (a Hyperlink-styled run emits its blue and underline itself), so a plain-styled link — resumes/03's black bare email — no longer picks up the browser's default blue underline on top.


### 11.2 Comments & Tracked Changes


#### Comments `DONE`

Reviewer comments attached to document ranges.

- **OOXML**: `comments.xml` part, `w:commentRangeStart` / `w:commentRangeEnd` in document
- **Spec**: [Comments](http://officeopenxml.com/WPcomments.php)
- **Model**: `Comment` record (id, author, initials, text and paragraphs, date, the face its first run resolves to, `Number` — the order its range starts in the body — and optional AnchorParagraphIndex); `ParsedDocument.Comments`. A run inside a range carries the innermost comment's id as `RunProperties.CommentId`
- **Parse**: `DocumentParser.ExtractComments()` reads `WordprocessingCommentsPart` and matches each comment to the body paragraph that contains its `w:commentRangeStart`; `BodyScan.CommentedRuns` follows the range marks through the body walk, and `ParseRun` stamps each covered run
- **Render**: off by default, which draws the page as Word prints without markup. `ExportOptions.ShowComments` draws it as Word prints with All Markup (`CommentMarkup`, a step after layout): the page laid out unchanged, shrunk together with a grey pane beside it (`PlacedScaledGroup`), the commented text highlighted and bracketed, and a balloon per comment tied to its text by a dotted line. Skia, PDF and SVG draw the group through a transform; ImageSharp, whose canvas replaces rather than composes transforms, draws it full size on an image of its own and shrinks that. HTML highlights each range (`<mark class="comment">`) and links it to a trailing `<section class="comments">`; Markdown ends each range with a `[^comment-n]` footnote. The scenario suite turns it on, since Word's references are printed with markup.
- **Review**: the Blazor viewer lists comments as threads and highlights the text each is on; it adds, answers, rewords, resolves and deletes them. `DocumentReview` reads them (`ReviewComment`: thread, resolved state from `commentsExtended.xml`, the quoted text, the runs covered) and `ReviewEditor` writes them, both in `src/Morph/OpenXml/Review/`. A new comment is dated twice, as Word dates its own: the author's clock in `w:date`, and the UTC time in `commentsExtensible.xml` (see the probe notes under Tracked Changes).
- **Test**: `comments/`, `comments/02` (four comments over two pages: a five-line balloon, a two-paragraph one, one pushed down by the one above it), spec tests `CommentsTests`, `CommentMarkupTests`, `DocumentReviewTests`, `ReviewEditorTests`

> **Word's All Markup print, XPS-read on seven `_probe_comment_*` fixtures (Word 365, 2026-10-25).**
> They varied the right margin (1in, 3in), the left margin (1in, 3in), the page width (8.5in, 6in) and
> height (11in, 7in), and put four comments over two pages. Everything below is in the page's own
> points, before the shrink.
>
> - **The page paginates exactly as without markup.** The 26-paragraph probe broke after the same
>   line; the markup is drawn over a finished page.
> - **The pane starts 7.3pt right of the right margin and is 259.2pt (3.6in) wide** at every width
>   and margin (259.2-259.4 read); the left margin moves nothing. Page and pane are shrunk together
>   to the paper's width, left-aligned and centred down it: scale = width ÷ (width − right margin +
>   7.3 + 259.2), 0.7588 on Letter with 1in margins against Word's 0.7590. Word's scale runs a little
>   larger than the pane fits — its pane overhangs the paper by 0.1pt (Letter), 1.3pt (3in right
>   margin) and 1.9pt (6in page) — so the model's pages are up to 0.4% small there (6px down a 6in
>   page at 150 dpi). Unmodelled.
> - **A balloon stands 23.4pt in from the pane's left and 3pt from its right**, its text 4.8pt in
>   from its left. The text's measure is bracketed by the five-line comment's wraps: Word set a line
>   of 224.02pt of Calibri 9pt and refused one of 225.53pt, so its right inset is 3.2pt (± 0.7).
> - **A balloon's top is its range's line top**, or 2.4pt under the balloon above it when that
>   reaches lower. Its first baseline is 12pt down, its lines are the face's single spacing at 9pt
>   (bold "Commented [R1]: " leading the first paragraph, each later paragraph on a line of its own,
>   no space between), and its bottom is 3.6pt under its last baseline. Corners are 3pt round.
> - **The number in the label is the comment's order down the body**, after the author's initials.
> - **The connector** runs dotted along the range's line bottom from its end to 3pt short of the
>   pane, then slants to the balloon's left edge 6pt below its top. Strokes are #D13438 at ~0.6pt,
>   the highlight and balloon fill #F8DCDD, the pane #F2F2F2.

> **Contributors**: `Comment` keeps only the paragraph its range starts in, which is all an exporter needs. A range's exact extent is `ReviewComment.Runs`: the ordinals of the main-part `w:r` elements between its marks. A range always starts and ends between runs in the file — Word splits a run where a comment begins — so run ordinals say exactly what is covered, and `ReviewEditor.AddComment` splits a run the same way (`Split`) when a new comment starts mid-run.
>
> Tying a range to the PAGE is the viewer's business, not the layout engine's. The parser stamps each model run with the `w:r` it came from and the position within it (`Run.Source`, only under `captureSources`; `SourceRuns` defines the coordinates), and `SourceIndex` in `Morph.Blazor` follows each laid-out paragraph's lines back through its runs. The engine itself carries no source link, so none of this can move a pixel: the corpus renders byte-identically with and without it.


#### Tracked Changes (Revisions) `DONE`

Insertions, deletions, and formatting changes tracked with author/date metadata.

- **OOXML**: `w:ins` (insertions), `w:del` (deletions), `w:rPrChange` (formatting changes)
- **Spec**: [Revisions](http://officeopenxml.com/WPrevisions.php)
- **Model**: `TrackedChange` record (id, author, date, type, text); `ParsedDocument.TrackedChanges`; per run, `RunProperties.Revision` (inserted or deleted) and `RunProperties.Unmarked` (its look before the markup)
- **HTML**: `HtmlExportOptions.TrackedChanges` — `Printed` (default, as Word prints it), `Markup` (`<ins>`/`<del>` in the text's own look), `Accepted` or `Rejected`; a paragraph whose mark and every run the change deleted (accepted) or inserted (rejected) is left out whole, by `ParagraphElement.MarkRevision`, rather than written empty, the next keeping its own properties. A paragraph whose mark alone the change took away is joined to the paragraph after it, in the body and in cells, keeping its own properties, as Word joins them (Word-probed over COM 2026-12-15, `HtmlExporter` `Joined`); a mark before a table, which Word never records as deleted, is left (`TrackedChangeExportTests`)
- **OOXML (moves)**: `w:moveFrom` / `w:moveTo`, tied by the `w:name` of the `w:moveFromRangeStart` / `w:moveToRangeStart` each sits in
- **Parse**: `DocumentParser.ExtractTrackedChanges()` walks `w:ins` and `w:del` descendants for the model record. `ParseRun` reads each run's `RevisionMark` off the markup around it (`RevisionOf`: the nearest `w:ins` / `w:del` / `w:moveTo` / `w:moveFrom` between the run and its paragraph) and layers it onto the resolved run properties, so a revision is drawn wherever the run was reached from — the paragraph, a content control, a hyperlink.
- **Render**: **markup view**, which is what Word PRINTS — an insertion underlined, a deletion struck through, both in the revision colour. `w:delText` is read alongside `w:t` (it is a sibling type, not a subclass, so a deleted run yielded no text at all before it was handled). Moved text is drawn as a deletion where it was and an insertion where it went. A picture in the line takes its run's mark (`LaidOutImage.Revision`) and the layout draws Word's rules over it as `PlacedShading` after its line (`Flow.RevisionRules`): an inserted picture is underlined as its run's text would be, a deleted one struck through its vertical middle, across its width, by a 1.8pt rule drawn over it, and either bars its line. Word-probed 2026-12-06 (`_probe_tracked_pictures`, read from the XPS): the strike was 1.8pt for pictures 40, 50, 100 and 150pt tall in 8, 12 and 24pt runs, centred on the middle to within Word's pixel snapping (≤0.35pt), while the underline followed the run's font (0.6pt at 12pt, 1.8pt at 24pt). A floating picture is drawn plainly, with only a bar beside the line holding its anchor, which is **not modelled**: the layout does not know which line an anchor falls on.
- **Review**: the Blazor viewer lists tracked changes and accepts or rejects them, singly or all at once. `DocumentReview` gathers the elements of one edit into one `ReviewChange` (adjacent revisions of one kind by one author, the paragraph marks between them and a content control put in with them included), and lists what changed in a style too; `ReviewEditor` settles them, and settling them all settles those in the numbering and in comments as well, which Word does not count and the pane does not list — both in `src/Morph/OpenXml/Review/`.
- **Editing**: the Blazor viewer also WRITES tracked changes. With the document's `w:trackRevisions` on (the viewer's Track changes button sets it), or its protection enforcing tracked changes, text typed into a paragraph is a `w:ins`, text deleted a `w:del`, a paragraph split an inserted mark, a join a deleted one, and a formatting or alignment change a `w:rPrChange` / `w:pPrChange` holding what was there. `DocumentEditor` in `src/Morph/OpenXml/Editing/`.
- **Test**: `tracked_changes/`, spec tests `TrackedChangesTests`, `RevisionMarkTests`, `ChangeBarTests`, `TrackedPictureTests`, `BreakInRunTests`, `DocumentReviewTests`, `FormatWordsTests`, `ReviewEditorTests`, `ResolveAllTests`, `DocumentEditorTests`, `TrackedHandInTests`, `EditCorpusTests`

> **Contributors**: Rendering "as accepted" (dropping deletions) was the original choice and it is **wrong against Word**: Word's own render of `tracked_changes/01` shows "removed." struck through in red on the page, so accepting the change silently deleted ink Word draws. The revision colour is `D13438`, sampled from that render at 150 DPI; Word cycles a palette per author and only the first entry is modelled, which covers the whole corpus (exactly one document carries tracked changes). The model record on `ParsedDocument.TrackedChanges` is unaffected either way, so a consumer that wants the accepted text still has it.
>
> The left-margin change bar landed 2026-08-19: a 0.75pt black rule at half the left margin, in every
> painter — Word-measured on `tracked_changes/01` (a ~1px column at x=75 = 36pt inside the 72pt
> margin at 150 DPI). Which lines get one, and how far it runs, is the layout's
> (`PlacedLine.ChangeBar`), Word-probed 2026-11-07 on `_probe_changebars` (three-line 16pt paragraphs,
> each carrying one kind of revision, then the same at 24pt before and after; bars read off the
> 150 DPI render):
>
> - **A run inserted, deleted or reformatted** (`w:rPrChange`) bars its own line. A reformatted run
>   keeps its new look uncoloured (`RunProperties.IsRevisionMark` without the recolouring).
> - **Changed paragraph properties** (`w:pPrChange`, `w:numberingChange`) bar the paragraph's FIRST
>   line only, and a **revised paragraph mark** (inserted, deleted, moved, or `w:rPrChange` on it) its
>   LAST (`ParagraphElement.PropertiesRevised` / `MarkRevised`).
> - **A bar spans its line's box**, and on a paragraph's last line also the paragraph's space after:
>   63px (47 + 16, Word's 8pt) where a middle line's bar is 47px, for an insertion on the last line as
>   for a revised mark, and 97px with 24pt after. On the first line it also takes in the space the
>   paragraph keeps before it — the excess over the previous paragraph's after (`ParagraphGap`): 24pt
>   before after 8pt after started the bar 16pt above the line; at a page top, where the before is
>   dropped, at the line. `tracked_changes/01`'s one-line paragraph reads 52px in Word, which the line
>   box alone drew 34px.
>
> Word sets a move apart from an insertion and a deletion — green, with doubled rules — and that
> distinction is not modelled.
>
> The mark used to come from HOW the parser reached a run: the paragraph's `w:ins` and `w:del` cases
> passed it down, and every other path passed nothing. So a revision inside a content control was
> drawn as plain text, one inside a hyperlink was dropped (the link read only its direct `w:r`
> children), and moved text was not drawn at either end (no case matched `w:moveFrom` / `w:moveTo`).
> The bundled sample keeps its body text in content controls, which is how it surfaced: the viewer's
> review pane listed a deletion the page showed as ordinary text. No corpus document was affected —
> `tracked_changes/01` is the only one with revisions, and its are direct children of the paragraph.
>
> **What accepting and rejecting do**, where it is not obvious (`ReviewEditor`):
>
> | revision | accepted | rejected |
> | --- | --- | --- |
> | insertion, move destination | the wrapper goes, the text stays | the text goes |
> | deletion, move source | the text goes | the wrapper goes, and `w:delText` becomes `w:t` again |
> | a paragraph mark inserted | the mark stays | the paragraph joins the next |
> | a paragraph mark deleted | the paragraph joins the next | the mark stays |
> | formatting (`w:rPrChange`, `w:pPrChange`, `w:sectPrChange`, table properties) | the record of the old formatting goes | the old formatting is put back |
> | a table row or cell inserted | the mark goes | the row or cell goes, and a table left without rows with it |
> | a table row or cell deleted | the row or cell goes | the mark goes |
> | cells merged or split (`w:cellMerge`) | the cell is merged as `w:vMerge` says | as `w:vMergeOrig` says |
> | a list put in (`w:numPr/w:ins`) | the mark goes | the mark goes, and the list stays unless a `w:pPrChange` says what was there |
> | a content control put in or moved to (`w:customXmlInsRangeStart`, …) | the marks go | the control goes, what it holds stays |
> | a content control taken out or moved from | the control goes, what it holds stays | the marks go |
>
> **Word-probed 2026-09-27** (Word 16 over COM — `Documents.Open` read-only, then the object model;
> the fixtures are the documents `ReviewEditorTests` builds):
>
> - **Joined paragraphs keep the FOLLOWING paragraph's formatting.** A centred `first ` whose mark is
>   a tracked deletion, followed by a right-aligned `second`: after `Revisions.AcceptAll()` Word has
>   one paragraph `first second`, `Alignment = 2` (right). The same pair with the mark a tracked
>   INSERTION, after `RejectAll()`: the same paragraph, right-aligned again. Formatting lives in the
>   paragraph mark, and the mark left standing is the second one's. The first implementation kept
>   the first paragraph's formatting — reasoned, not measured, and wrong.
> - **A paragraph deleted whole leaves its neighbours as they were** — `keep` / (deleted, centred) /
>   `after` (right) accepts to `keep` and a right-aligned `after`. This follows from the rule above
>   and needs no case of its own.
> - **The next paragraph can be in a table** (2026-12-24, `ResolveAllTests`). A paragraph whose mark
>   goes just before a table joins the first of its first cell: an empty one is gone, and text left in
>   it heads the cell. The same between two tables, before a table in a cell, and first in the
>   document. Before a content control an empty paragraph goes too; one with text Word joins only
>   where the control holds a single paragraph, by making it a control within the line, which
>   `ReviewEditor` does not do: the paragraph stays apart, as Word leaves it before a longer control.
> - **Word settles revisions it does not count.** `AcceptAllRevisions` and `RejectAllRevisions` settle
>   those in the numbering's levels and in the comments, though `Revisions` lists neither; a changed
>   style is one revision of its own (`wdRevisionStyleDefinition`), "Style Definition: …".
> - **Word counts the same changes.** Insertions `one ` and a bold `two` with an inserted paragraph
>   mark and `three` in the next paragraph, then `alone`, then another author's `bob` and their
>   deleted `gone`: `Revisions.Count` is 4 — `one two¶three`, `alone`, `bob`, `gone` — which is what
>   `DocumentReview` reads. Adjacent revisions of one kind by one author are one change, across
>   formatting and across a revised paragraph mark; unrevised text, another author, or a change of
>   kind ends it.
> - **Word reads back what `ReviewEditor` writes**, with no repair prompt: a comment across a
>   revision boundary, a two-paragraph reply, a resolved thread (`Comment.Done`), authors, initials
>   and dates, before and after the document's changes are accepted or rejected.
> - **`w:date` is the author's wall clock, whatever it is stamped.** A comment Word made at 21:43
>   in a UTC+10 zone is written `w:date="2026-09-27T21:43:00Z"` — local time, with a `Z` that is
>   not true — and the moment itself goes in `commentsExtensible.xml` as
>   `w16cex:dateUtc="2026-09-27T11:43:00Z"`, tied to the comment through the `durableId` that
>   `commentsIds.xml` gives its last paragraph's `w14:paraId`. Read back (`Comment.Date`):
>
>   | `w:date` | Word reads |
>   | --- | --- |
>   | `2026-01-15T12:00:00Z` | 12:00 |
>   | `2026-01-15T12:00:00` | 12:00 |
>   | `2026-01-15T12:00:00+02:00` | 10:00 — its UTC time, at face value |
>   | `12:00:00Z` beside a `dateUtc` of 02:00 or of 05:00 | 12:00 either way |
>
>   So `ReviewEditor` takes a `DateTimeOffset` and writes both, and `RevisionElements.ParseDate`
>   reads a date the way the table does. The first implementation wrote the right form from the
>   wrong clock: the viewer asked .NET for the time, which in a WebAssembly app built without
>   time zone data (`BlazorEnableTimeZoneSupport` off, as in `Morph.Web`) is UTC, and Word showed
>   a comment just made as made ten hours ago. The viewer now asks the browser for its offset.
>   Word keeps minutes only — seconds written are read, and dropped when it saves.
> - **Word keeps the UTC date only where every comment has one to keep.** Given a document whose
>   one older comment had no `w14:paraId` and no entry in `commentsIds.xml`, Word read the new
>   comment correctly but, on saving, gave every comment new ids and wrote no
>   `commentsExtensible.xml` at all. Where the comment parts were Word's own, or there were none
>   before, the ids and the dates `ReviewEditor` wrote came back out of Word unchanged.
>
> A comment whose reference mark goes with rejected or deleted text is deleted with it. One that
> only starts or ends in that text keeps the rest of its range.
>
> **Editing text** (`DocumentEditor`, `DocumentOutline`, `TextDiff` — the viewer's in-place editor
> is `morph-edit.js`). The editor hands back a paragraph as it NOW READS, in stretches each said to
> be formatted like one of the paragraph's runs; what changed is worked out against the markup, and
> only that is written. Three things follow from doing it that way:
>
> - **What is not text stays where it is.** A paragraph is read as units: text, and between the
>   stretches of it a field (from its `begin` to its `end`, however many runs and paragraphs that
>   takes), a drawing, a note's reference, a page or column break, and the runs of a tracked
>   deletion. Each stretch of text between two of those is compared on its own, so they cannot be
>   moved, reordered or lost, and an edit that leaves one out is refused.
> - **A character is only the same character in the run it was in.** Compared by character alone,
>   two spaces are one space and which was typed is a toss-up; compared with the run each belongs
>   to, it is not. Text replaced WITHIN a word is the whole word replaced (`lazy` made `sleepy`
>   keeps its `y`, but nobody rewrote three letters of four); text only typed or only deleted is
>   left as it is.
> - **Tracked, a space retyped is not a change.** A paragraph often ends in a space that is a run
>   of its own; selected with the rest and typed over, it comes back as part of the run before it.
>   Where the two runs are formatted alike it is left where it was — a reviewer has no use for
>   "deleted a space, inserted a space". Untracked there is nothing to report, and it goes where
>   the editor said, which may be inside a link or a comment's range.
>
> Line by line what the editor writes was checked against Word (**probed 2026-09-27**, Word 16 over
> COM, interactive edits made with `Selection.Delete`, `TypeBackspace` and `TypeParagraph`):
>
> | edit in Word | result |
> | --- | --- |
> | centred `first ` joined to right-aligned `second` | one centred paragraph |
> | `Heading 1` joined to right-aligned body text | one `Heading 1`, not right-aligned |
> | EMPTY centred paragraph joined to right-aligned `second` | right-aligned `second` |
> | `first`, then an empty right-aligned paragraph, joined | `first`, centred as it was |
> | Enter at the END of a centred `Heading 1` (style names `Normal` next) | an empty `Normal` paragraph, left-aligned |
> | Enter in the MIDDLE of it, or at its START | two centred `Heading 1` paragraphs |
>
> Delete at the end of the first paragraph, Backspace at the start of the second, and the mark
> selected and deleted all gave the same. **The first paragraph keeps its formatting unless it is
> empty** — and that is the OPPOSITE of what settling a tracked deletion of the same mark gives
> (above: the FOLLOWING paragraph's formatting stands). Both are Word's, both are measured, and
> `DocumentEditor.Merge` and `ReviewEditor.MergeWithNext` each do their own.
>
> Word opens what `DocumentEditor` writes with no repair prompt — tracked and untracked, a split, a
> join, formatting, an insertion inside another author's insertion — and its own `AcceptAll` and
> `RejectAll` on the tracked file leave the same paragraphs, text and alignment as `ReviewEditor`'s.
>
> `EditCorpusTests` makes two edits to a sample of the paragraphs of every corpus document: one
> that changes nothing, which has to leave every paragraph's text as it was, and one that types at
> a paragraph's end, which has to change that paragraph and no other. It found the one bug the
> fixtures had not: U+2028, which a document can hold as a character, was being taken for a line's
> end on its way back in.


### 11.3 Footnotes & Endnotes


#### Footnotes `DONE`

Numbered references with content at the bottom of the page.

> **A note cited with a custom mark is placed (2026-12-17).** A `w:customMarkFollows` reference parses to an empty run that takes no number (the author's text after it is the mark), and the measurer skipped empty runs with the note's id, so no line cited the note and its body never reached the page bottom (or the endnotes). `CanonicalParagraphMeasurer.Flatten` now carries the id onto the text that follows, or onto the paragraph's last piece when none does. `CustomNoteMarkTests`; no corpus document has one.

> **A table in a note stands in the note area whole (2026-11-01)**, as one row laid out as a nested table is (`NoteRowKind.Table`); it had been left out. It counts as the note's first content for keeping a reference with its note. Not Word-probed: no corpus document has one.

- **OOXML**: `footnotes.xml` part, `w:footnoteReference` in document, `w:footnoteRef` in the note body, the `separator` / `continuationSeparator` entries
- **Model**: `Footnote` record (id, plain text with a paragraph to a line, and the body as parsed `Elements`); `ParsedDocument.Footnotes`; the reference run carries the citation-order number as superscripted `Text` plus `FootnoteReferenceId`; `ParsedDocument.FootnoteSeparator` / `FootnoteContinuationSeparator` hold the separator paragraphs (runs stripped); `DocumentNotes` bundles all of it for the layout engine
- **Parse**: `DocumentParser.ExtractFootnotes()` reads `FootnotesPart` after the body, so the citation numbers are known: each user note's body parses as ordinary paragraphs (`ParseNoteBody`, the header path) with its `w:footnoteRef` run drawing the note's number in the run's own formatting (Word's `FootnoteReference` style supplies the superscript; a note authored without the run shows no number, as document_capture/01's reference does). Reference marks number by citation order (`footnoteCitationNumbers` — footnotes.xml ids start at 2, so ids are never the display number; repeat citations reuse their number), format via the document's `w:footnotePr`/`w:endnotePr` `w:numFmt` (Word defaults: decimal footnotes, LOWERCASE-ROMAN endnotes — an undeclared endnote mark reads "i", not "1"; document_capture/01, 2026-08-20), and render through the ordinary superscript path in every backend. The separator entries parse to paragraphs with their runs stripped (`ParseSeparatorParagraph`): Word sizes a separator by the paragraph's STYLE and ignores every run size the entry declares, on the run or on the mark — `_probe_fn_i`/`_j` (30pt and 10pt marks) rendered identically to the unmarked `_probe_fn_a`, while `_probe_fn_l`/`_m`/`_n` moved exactly with docDefaults (20pt, 40pt) and a 40pt Normal. An empty entry, or none, gets Word's own: an empty single-spaced paragraph with nothing after — document_capture/01 declares empty entries and Word draws the rule anyway. The exporters branch on `FootnoteReferenceId` before `Text` and keep their own marker emission.
- **Layout** (`Fragmenter`, 2026-09-05, XPS-read on fourteen `_probe_fn_*` fixtures): a cited note's rows — each paragraph's lines wrapped to the column, the first and last with the paragraph's kept spacing, and its tables — stack in the column's page-bottom **area** (`NoteArea`, one per column), whose bottom is the content bottom and whose top is the effective bottom the body breaks against (`contentBottom` rises by the area, `pageContentBottom` stays the margin). The area opens when the citing line lands (`CommitLineNotes` → `CommitFootnotes`), or when a table row carrying a cell reference is placed (`CommitRowNotes`, `_probe_fn_k`: two cell references and one after the table stack 1, 2, 3). Measured laws:
  - **The body stops where the area begins.** `_probe_fn_d`: 44 twelve-point lines fit the page alone; with a two-paragraph note on line 5 and another on line 30, page 1 takes 40, the area 58.6pt (separator 14.65 + three 14.65 lines), the rule at 668.9pt and the last note baseline at 717.55 with its descent on the 720pt margin.
  - **A citing line keeps its note's first line.** `_probe_fn_e`: a six-paragraph note cited on line 42 of 44 — page 1 keeps line 42, the separator and note paragraph 1 (32.7pt left, 29.3 needed); paragraphs 2-6 continue on page 2's bottom under a full-width continuation rule. The fit loop charges a citing candidate its whole box plus `NoteMinimum` (the separator when the area is empty, then through the first note line), and the candidates after it see the bottom risen by the note.
  - **A long note displaces the body after its reference.** `_probe_fn_f` (70-paragraph note cited on line 3 of 10): page 1 holds lines 1-3, the separator and note paragraphs 1-40 down to the margin; page 2 opens with lines 4-10 at the top and paragraphs 41-70 at the bottom under the continuation rule. `_probe_fn_g` (40 paragraphs, 60-line body): the whole note fits page 1 with lines 1-3, and lines 4-47 open page 2. So the note takes what it needs from the citing line down, split at a line boundary (`AcceptNoteRows`), the remainder pulled into the next page's first-column area before that page's body flows (`PullPendingNotes`); a note still spilling past the last body page continues onto pages of its own.
  - **The separator rule is the mark font's strikethrough stroke, two inches long.** Every fixture draws it 72.075 → 216.2pt (144.125) from the column left on a 468pt column; the continuation rule spans the column (468.45). Its top sits `yStrikeoutPosition` above the separator paragraph's mark baseline and it is `yStrikeoutSize` thick, on the 120-dpi grid: Aptos 12pt 4.2 / 0.6pt measured against 4.28 / 0.6 predicted, Calibri 20pt 4.8 / 1.2 against 5.0 / 1.2, Calibri 40pt 10.2 / 2.4 against 10.0 / 2.4, Times New Roman 40pt 10.2 / 1.8 against 10.35 / 1.8 (`_probe_fn_a`, `_l`, `_m`, `_o`; `CanonicalParagraphMeasurer.StrikeoutBand`, `FontMetrics.StrikeoutPosition/Size`). The separator paragraph's line box is its style's mark line — 14.65pt for the no-styles Aptos 12 default — and the rule is emitted as a black `PlacedShading` band (`SeparatorRule`), which every painter already fills.
  - document_capture/01 renders band-for-band Word: the endnote rule at 320px against 320, the footnote rule at 1434 against 1435, both note lines within 3px.
- **Export**: HTML writes a note's parsed paragraphs. Markdown and plain text write its text, a paragraph or a `w:br` to a line (`DocumentParser.NoteText`): `<br>` within Markdown's one definition, as a comment's paragraphs are written, and a new line in plain text.
- **Test**: `document_capture/01`; `NoteParagraphExportTests` the paragraphs of an exported note; `FootnoteLayoutTests` pins the pinning, the strikethrough rule, the body stopping at the area, the split with the continuation rule, the citing line moving with its note's first line, repeat and cell citations, and the endnote block.

> **Contributors — spacing in and around the notes (2026-12-24, `Fragmenter.AppendNoteRows`, `BandAndNoteSpacingTests`).** Word-probed on 453 documents of one to five pages, each varying one spacing; Morph puts every line of 448 on Word's page (the other five are the probe's own unstyled reference marks, which Word draws full size and wraps):
>
> - **Paragraphs share their spacing as the body's do** (`ParagraphGap`), whether they are of one note or of two neighbouring ones, footnotes and endnotes alike; a table in a note shares neither side. They had been added up.
> - **A separator shares nothing.** Its space after and the first note's space before add up: 20 and 30pt leave 50. Under endnotes Word ignores the separator paragraph's space BEFORE, so the rule follows the body's last space after alone.
> - **A continuation separator is set as the separator's paragraph is**, spacing and line height both, whatever its own entry says (`SeparatorRow`; sixteen pairs of the two).
> - **A note runs over with its spacing.** A page's last paragraph of a note fits only with its space after, which stays there; the next page opens with the excess of its first one's space before over that after.
> - **A citing line needs its note's first paragraph's spacing too**: with 50pt before or after a one-line note, it moves to the next page 50pt sooner.
> - **Body text fits whole above a note.** Where a page has footnotes, a line needs its whole box above them, a multiple's leading included, and a paragraph's last line the space after that it keeps against the next element (`Fragmenter.SpaceAboveNotes`: a contextual one that drops counts nothing). Without notes on the page all of that may hang past the margin.
> - **Nothing of the body follows on a page a note runs on from**, or stands on a page a note fills, though a line or two would fit under what the note could not split (`CommitFootnotes`, `PullPendingNotes`). A body line that a note carried over leaves no room for waits for the next page, where it used to be drawn on the note.
>
> **Placement variants, Word-probed 2026-11-01** (`_probe_fn_*`, `_probe_en_*`, Aptos, compatibility mode 15):
>
> - **`w:footnotePr/w:pos="beneathText"`** sets a page's footnote area straight under its last line of text: the separator's line opens at the body's bottom, the leading a 278/240 line hangs under its baseline included (`PageSettings.FootnotesBeneathText`, `Fragmenter.EmitNoteAreas`). The first note baseline stands 31.56pt under a last 12pt body baseline and 48.60pt under a 48pt one; Morph places them at 31.62 and 48.18. Word reads the position from the section's `sectPr` alone — the same element in settings.xml moved nothing.
> - **`w:endnotePr/w:pos="sectEnd"`** (settings.xml) closes each section with its own cited endnotes, under the section's last line and before the break (`ParsedDocument.EndnotesAtSectionEnd`). An empty paragraph holding only a next-page break is the break's mark and the notes stand before it: section one's first note 31.68pt under its last baseline, exactly as the last section's. Morph lands each within 0.4pt.
> - **`w:numRestart w:val="eachSect"`** in a section's `w:footnotePr` / `w:endnotePr` numbers its notes from 1 again (`DocumentParser.ParseSectionBreak`): the second section's endnote reads "i" where it ran on to "iii" without. `eachPage` is not modelled.
> - **A note paragraph keeps widow/orphan control across a split** (`Fragmenter.WidowOrphanSplit`, `NoteMinimum`). A six-line note paragraph of 20pt lines, cited lower down the page each time, left 4, 4, 4, 3, 2 and 2 lines on the page — 4 and 2 even where five fit — and with room for only one line under the reference, Word carried the citing line to the next page with the whole note.
> - **A second reference on a page whose first note is spilling** goes to the next page itself: the 60-line note cited on line 2 fills page 1, line 3's reference opens page 2, and its note follows the first note's last ten lines there. Morph already did this, line for line.
>
> > **AI**: Not modelled: a table inside a note body, `eachPage` note numbering, and `w:numStart`. Footnotes in a multi-column section stack under their own column, and a spill continues in the next page's first column.


#### Endnotes `DONE`

Numbered references with content at the end of the document or section.

- **OOXML**: `endnotes.xml` part, `w:endnoteReference` in document, `w:endnoteRef` in the note body
- **Model**: `Endnote` record (id, plain text with a paragraph to a line, the body as parsed `Elements`); `ParsedDocument.Endnotes`, `EndnoteSeparator` / `EndnoteContinuationSeparator`
- **Parse**: `DocumentParser.ExtractEndnotes()` reads `EndnotesPart` exactly as the footnotes part is read — note bodies as paragraphs with the `w:endnoteRef` run drawing the citation number in the endnote format, separators as run-stripped paragraphs
- **Layout** (`Fragmenter.PlaceEndnotes`, 2026-09-05): the cited endnotes flow after the last body element, in citation order, as ordinary paragraphs under the endnote separator — Word ends the document with them rather than pinning them (document_capture/01 and `_probe_fn_a`: the rule follows the last body line's box and the note follows the rule's mark line). The separator's own spacing-before counts for nothing and its spacing-after adds to the first note's spacing-before (Word-probed 2026-12-24, see Footnotes); the separator and the first note line stay together, and when they miss the space left — strictly, not by the flow's 2% slack — the block opens the next page at the margin top (`_probe_fn_h`: 43 lines leave 18pt, the block needs 29.3, Word's page 2 opens with the rule at 79.5pt). The rule is the same strikethrough stroke, two inches long.
- **Test**: `document_capture/01`, `FootnoteLayoutTests`

> **AI**: Section-end placement (`w:endnotePr/w:pos="sectEnd"`, one endnote group per section) and per-section restarts are not modelled; everything flows at document end.


### 11.4 Bookmarks


#### Bookmarks `DONE`

Named locations within the document for cross-references and navigation.

- **OOXML**: `w:bookmarkStart` / `w:bookmarkEnd` with `w:name`
- **Spec**: [Bookmarks](http://officeopenxml.com/WPbookmark.php)
- **Model**: `Bookmark` record (id, name, optional ParagraphIndex); `ParsedDocument.Bookmarks`
- **Parse**: `DocumentParser.ExtractBookmarks()` collects every `w:bookmarkStart` and resolves the enclosing paragraph's body ordinal via parent-chain walk
- **Render**: not visible — bookmarks pass through with no draw step. `DocumentConverter.GetBookmarkPages` resolves each one to a page number for cross-reference fields (PAGEREF / REF) to consume, joining `ParagraphIndex` to the page its paragraph was laid out on (`PlacedLine.Paragraph` → `LaidOutPage.Number`); a document outside `EngineCoverage` reports nothing rather than a guess.
- **Test**: spec tests `BookmarksTests`, `BookmarkPageTests`

> **Contributors**: Internal anchors like `_GoBack` and `_Hlk*` are kept; consumers can filter by name prefix. Bookmarks at body level (between paragraphs) have `ParagraphIndex == null`.


### 11.5 Table of Contents


#### Table of Contents `DONE`

Auto-generated listing of headings with page numbers.

- **OOXML**: `w:sdt` with TOC type, or `w:fldSimple` / complex field with `TOC` instruction
- **Spec**: [Table of Contents](http://officeopenxml.com/WPtableOfContents.php)
- **Model**: detected via `ParsedDocument.FieldCodes.Where(_ => _.Keyword == "TOC")`. The cached body of the TOC is already in the run text and renders as normal paragraphs.
- **Render**: cached TOC content renders inline (paragraphs with page numbers) — Word always emits a freshly-computed cache when it saves, so the rendered output matches what users see in Word. Entry runs carry `rStyle=Hyperlink` (from the TOC field's `\h` switch), which Word's print layout suppresses inside TOC entries — `ParseRunProperties` drops the Hyperlink character style when the paragraph style is `TOC*`, so entries render in the TOC N style's formatting (no underline, no link colour). The TOC styles' full-width right-leader tab clamps to the host cell's wrap width (see Tab Stops).

> **Contributors**: Two scope-bounded gaps remain: (1) regenerating from headings when the cache is missing — only happens for documents that disabled cache persistence, very rare in the wild; (2) live hyperlink navigation from TOC entry to anchor — only useful for interactive PDF, not for raster image output, which is the renderer's target.

> **HTML export (2026-12-14).** The entries (paragraphs in the TOC 1 to TOC 9 styles) are a `<nav aria-label="Table of contents">`, in the flow or in a table cell (a brochure's contents panel). With `HtmlExportOptions.RegenerateTableOfContents` they are written afresh from the body's headings, at the levels of the TOC field's `\o` (else 1 to 3), as nested lists of links without page numbers, which also covers gap (1) for the HTML export (`TableOfContentsExportTests`).


### 11.6 Field Codes


#### Field Codes `DONE`

Dynamic content fields (date, time, author, page count, expressions, etc.).

- **OOXML**: `w:fldSimple` (simple fields), `w:fldChar` (complex fields) with instruction text
- **Spec**: [Fields](http://officeopenxml.com/WPfields.php)
- **Model**: `FieldCode` record (`Instruction`, `Result`, derived `Keyword`); `ParsedDocument.FieldCodes`. Page-numbering fields additionally tag their result run via `Run.PageField` (`PageFieldKind`), with `ParsedDocument.RequiresTotalPageCount` flagged when a NUMPAGES/SECTIONPAGES field is present.
- **Parse**: `FieldParser.ExtractFieldCodes()` walks both complex-field begin/separate/end runs (concatenates `w:instrText` and result text, nested fields tracked via stacks) and `w:fldSimple` legacy single-element fields. Independently, `ParseParagraph` classifies `PAGE`/`NUMPAGES`/`SECTIONPAGES` fields (both forms, including SDT-wrapped page-number content controls) and collapses each into one `PageField`-tagged run carrying the cached text and the `\*` numeric-format switch. The field's characters are read where they stand among a run's children (`AddRun`, `ReadFieldCharacter`), whether they have a run each or share one.
- **Render**: most fields render Word's cached result inline. `PAGE`/`NUMPAGES`/`SECTIONPAGES` are evaluated per page instead: `PageRendererBase.ResolveParagraphPageFields` (and its header/footer/table walk) substitutes the live value using `RenderContextBase.CurrentPageNumber` / `TotalPageCount` before measurement. The total comes from a gated counting pass the raster/PDF converters run first when `RequiresTotalPageCount` is set. Section-restarted numbering (`w:pgNumType` `@start`/`@fmt`) applies through the render context's display offset and section format (see Page Numbering).
- **Test**: `field_codes_simple/`, `page_numbers/`, spec tests `FieldCodesTests`, `FieldRunsTests`

> **`PAGEREF` reads its bookmark's page (2026-11-01).** Word recomputes it when it prints: `_probe_pageref`'s reference to a chapter heading on page 2, cached as "99", printed "2-2" (the chapter carried as a PAGE field there carries it). The parser tags the result run `PageFieldKind.PageReference` with its bookmark (`Run.PageFieldBookmark`); the body pass that evaluates page fields (`Flow.BodyPageFieldTexts`) reads the page and chapter of the paragraph the bookmark stands in, so a table of contents follows the layout. One asking for "above"/"below" (`\p`), or naming a bookmark the layout did not place, keeps its cached result, and the text exporters write the cached number.

> **What Word prints of a field (Word-probed 2026-12-24, 40 forms).** The rules `ParseParagraph` follows:
>
> - **A page number is live wherever its field stands**: in a link as beside one, simple or complex, in the body, a cell or a footer. A linked one printed its cached number.
> - **The field's characters can share a run** with each other and with the text either side: python-docx's recipe for a page number is one run holding the beginning, the code and the end. Such a field printed nothing, and took the rest of the run's text with it.
> - **A page number with no cached result is worked out all the same.** Any other field without one prints nothing.
> - **Nothing in a field's code prints**, neither text in a `w:t` there nor the result of a field nested in it: `{ IF { PAGE } = 1 "a" "b" }` prints its own result alone.
> - **A field with no end is text**: what follows its beginning prints. A text box's fields are the box's, and do not end one of the paragraph it is anchored in.
>
> Still short of Word: `REF`, `IF` and formula fields print their cached result, where Word works them out again.

> **Contributors**: Both forms (legacy single-element `w:fldSimple` and modern `w:fldChar`-bracketed) round-trip through the same `FieldCode` record. The HTML/Markdown exporters evaluate page fields as a ONE-page document — the reflow really is one page, so "Page 1 of 3" exports as "Page 1 of 1" and a header cached mid-document reads 1 rather than its stale ordinal. Presentations are exempt (`ParsedDocument.PageFieldsPreEvaluated`): each slide's `a:fld` caches that slide's own number, which IS the right text per slide-div. `DocumentExportHelpers.CanMerge` refuses to coalesce a field run into its neighbours so the field identity survives to the writer. The counting pass is skipped for documents without a NUMPAGES/SECTIONPAGES field.

---


## 12. Advanced Content


### 12.1 Math Equations


#### Office Math (OMML) `DONE`

Mathematical equations using Office Math Markup Language.

- **OOXML**: `m:oMath` elements containing fractions, radicals, matrices, integrals, etc.
- **Model**: presence detected via `ParsedDocument.Features.HasMath`; the actual content flows through paragraph runs. Each equation's runs also hold its MathML (`Run.Math`, from `OmmlToMathMl`: fractions, scripts, radicals, n-ary operators, delimiters, functions, limits, accents, bars, group characters, matrices, equation arrays, boxes and phantoms).
- **HTML**: by default (`HtmlExportOptions.WriteMathMl`, on since 2026-12-15) the export writes each equation's `<math>` once in place of its runs, `display="block"` for an `m:oMathPara` (`MathMlExportTests`)
- **Parse**: `ParseParagraph` recognises `m:oMath` and `m:oMathPara` children inline and emits the concatenated text of all `m:t` descendants as a regular text run via `AppendMathText`.
- **Render**: `WalkMath` recursively turns the math tree into runs with the right typography — italic variables, upright digits/operators, raised superscripts (`m:sSup`), lowered subscripts (`m:sSub`/`m:sSubSup`), and built-up fractions (`m:f`, since 2026-10-28): the numerator stacked over a 0.6pt bar over the denominator, each level at Cambria Math's 73% script size, placed by `MathFractionLayout` as `_probe_math` read them off Word's XPS at 12pt and 24pt (bar top 3.6pt above the baseline, numerator baseline 7.2 above, denominator baseline 6.0 / 9.6 below), as an inline box the line makes room for above and below (`MathFraction`, `LaidOutFraction`, composed by `Fragmenter.ComposeFraction`). A linear or skewed fraction (`m:type` lin / skw) stays inline `a/b`. The HTML export stacks the levels in an inline-flex span; Markdown writes `a/b`. Radicals, big operators, n-aries, and matrices walk through the default branch and surface as plain text inline. Math sets in **Cambria** — Word's math face is Cambria Math whatever the body font, and plain Cambria gives the same serif letterforms at a normal line box (Cambria Math's own vertical metrics are sized for stretchy operators and inflated every math line ~55px when tried) — and single-character binary operators/relations gain Word's surrounding spaces ("a² + b² = c²").

> **AI**: Math operator spacing is not modelled: Word sets a binary operator like `+` with medium math spaces either side, and "a+b" over "2" measures 3pt (12pt) to 4.8pt (24pt) wider in Word than here. Square-root glyphs and integral signs render as plain text without their associated symbols (`√`, `∫`). The visible difference vs Word is big-operator glyphs and operator spacing; sub/superscripts now match Word's typography.


### 12.2 Embedded Files


#### Embedded Files (AltChunk) `PARTIAL`

Another Word document, an RTF file, an HTML page, a page saved in one file with its pictures (MHT) or a text file embedded in the document, printed as if its content stood in its place.

- **OOXML**: `w:altChunk` with `r:id`, wherever a paragraph can stand: the body, a table cell, a header, a footer, a note or a text box, and in a content control or custom XML markup in any of them; `w:altChunkPr/w:matchSrc`, which keeps a Word file's own look
- **Parse**: `DocumentParser.AddBlock`, the one reader of the blocks of every story, hands a chunk to `ParseAltChunk`, which finds the file among the relationships of the part the chunk is in, reads its bytes within the document's `EmbeddedBudget` and goes by its content type (`EmbeddedKinds`): HTML goes to `HtmlParser`, as does the page `WebArchive` (`src/Morph/Mime/`) finds in an MHT file, a Word file to `ParseEmbeddedWord` (`DocumentParser.Embedded.cs`), which reads it with a `DocumentParser` of its own and joins its styles, lists, notes and sections to the document's. An RTF file is made a Word file in memory first (`RtfImport`, `src/Morph/Rtf/`, into a `WordDraft`) and goes the same way, as Word reads one, and so is a text file (`PlainText`). `src/Morph/OpenXml/Embedding/` has the rest: `EmbeddedWordFile` opens a file (Flat OPC through `FlatPackage`), `EmbeddedStyles` and `StyleLook` say what a style of it looks like here
- **Model**: ordinary paragraphs and tables. `HtmlTextDefaults` is what the document gives them: its Normal style for text in no paragraph, list items and table cells
- **Test**: the `html_*` scenarios, spec tests `EmbeddedWordTests`, `EmbeddedRtfTests`, `EmbeddedTextTests`, `EmbeddedArchiveTests`, `EmbeddedHtmlTests`, `HtmlParserTests`, `HtmlLooseTextTests`, `HtmlListTests`, `HtmlNestedTableTests`, `HtmlLinkTests`, `HtmlHiddenElementTests`, `HtmlFontSizeTests`, `HtmlLineHeightTests`, `HtmlTableWidthTests`, `HtmlTableFillTests`, `HtmlCaptionTests`, `HtmlListMarkerTests`, `HtmlStyleTests`, `HtmlMarginTests`, `HtmlTableLookTests`, `HtmlFontElementTests`, `HtmlStyleSheetTests`, `HtmlStyleScaleTests`

> **Contributors — an embedded Word file (`DocumentParser.Embedded.cs`; probed over COM and read off Word's XPS, Word 16, 2026-12-24).** Its content goes in as a paste that uses the destination's styles does:
>
> | what | rule |
> |---|---|
> | A style both files define | the document's. Styles are paired by name, as written but for the built-in ones, never by id. Normal is always the document's |
> | A style the file alone defines | the file's, whole: what it bases itself on in the file goes with it, and the file's document defaults with that where the document's differ. The file read first that defines it says it for those after |
> | The theme, the default tab stops, the compatibility settings | the document's |
> | A table | its own style as above, over the document's Normal Table: the cell margins that say nothing are the document's |
> | A paragraph in a list, by itself or by its style | the file's own paragraph format, indents with it; its text as the rules above say |
> | A list | numbered by itself, from its own start, unless its definition has the `w:nsid` of one of the document's: then it goes on from that one, with the document's labels and the file's indents |
> | A list that a style both files define numbers | the document's, or none where the document's style is in no list |
> | Footnotes and endnotes | numbered on with the document's, in the document's look |
> | An anchored picture, where the file stands in a text box | in its line, as any in a box's text (`DocumentParser.AnchorOf`) |
> | A file of one section | the page, the headers and the footers are the document's, and the file's are dropped |
> | A file of more sections | the document's section ends at the file's first break, on Word's default page (A4 with an inch round it) under the document's header and the file's together; the sections between keep their own; what is left goes on in the document's. A continuous one goes on down the page only where that is the same size, by the default page and not by what the first of them says |
>
> With `w:matchSrc` a style both files define keeps the file's look as well, written into the text as formatting of its own over the document's Normal. The file's last paragraph does not: it takes the document's, but for one in a list. Notes, headers and footers are set as without it, and so are a table's borders and shading where the document defines its style.
>
> Word opens a host whose part is `…wordprocessingml.document` or its `.main+xml`, or Flat OPC as `application/xml`, and calls the host corrupt for the template and macro kinds and for a file that is not what its type says. Morph reads the template and macro kinds too, and leaves a file it cannot read out of the document. An empty file leaves an empty paragraph, as in Word. Files in files are read 16 deep (Word read the 12 it was given), all of a document's together to 256 MB unpacked (`EmbeddedBudget`), so that one that embeds itself ends.
>
> **Contributors — an embedded RTF file (`RtfImport`; Word 16, 2026-12-24).** Word reads it into a document of its own and puts that where the file stands, by the rules above, with these of RTF's own:
>
> | what | rule |
> |---|---|
> | What a run or a paragraph says of its look | only what differs from its style is its own; the rest is the style's, which may be the document's. A file with no style sheet differs from Word's own Normal, so its text is single spaced with nothing after it |
> | A style of a table's paragraphs | the same, with what the table style says for that row and column |
> | Text in bytes | in the character set of its font, `\u` first. A font that names none is in the file's `\ansicpg` here, and in the code page of the Windows it runs on in Word |
> | A group marked `\*` whose word is not known, `\info`, `\comment` | passed over; the words of an unknown group that is not marked are text. The entries of an index and a table of contents (`\xe`, `\tc`) print where they are not hidden, as in Word |
> | A row | its cells end at their `\cellx`, and its text starts `\trgaph` in from `\trleft`, so that `\trleft-108\trgaph108` lines up with the text above. `\trleft` is where the first cell's edge is, whatever its border and the document's mode; with `\tblind` the row is indented as `w:tblInd` does it (2026-12-25: under a 6pt border, 77.5 and 80.5 in mode 15). The last `\trowd` before `\row` holds. A cell's border is only what it says itself, and `\clpadl` pads the top and `\clpadt` the left, as in what Word writes |
> | A note | at the foot of the page where the file has `\ftnbj` or `\ftntj`, and otherwise an endnote, as is one with `\ftnalt` |
> | A list | from the list table, or numbered by itself from its `\pn` where the paragraph has one; the text in `\pntext` and `\listtext` is not printed twice |
> | A picture | `\picwgoal` by `\pichgoal`, scaled, less its crop: 60 by 45pt cropped by 30pt on the left and 15pt at the top is 30 by 30pt. PNG, JPEG, GIF, EMF, WMF and bitmaps, in hexadecimal or `\bin`, known by their bytes; one whose kind is not named is not printed. It is one of VML in Word (see Legacy VML Shapes), which no line of an exact height cuts (2026-12-25) |
> | A drawing beside the text (`\shp`) | from the page's margins with text round it where the file does not say, white with a black line of 0.75pt. `posrelh` and `posrelv` count only after `\shpbxignore` and `\shpbyignore`. One turned 45 to 135 degrees has the edges of the box it fills on its side |
> | Headers, footers and pages | those of a file of one section are the document's, as for a Word file |
>
> A file of either type, `application/rtf` or `text/rtf`, is read; Word calls the host corrupt for the second, and for a file whose braces do not match. One nested more than 1,000 groups deep, or that comes to more than 64M characters of markup, is left out, and nothing in a file is fetched: the picture of an `INCLUDEPICTURE` is the one the file holds.
>
> **Contributors — an embedded text file (`PlainText`; Word 16, 2026-12-24).** Every character of it is text, `<b>` and `&amp;` too. A return and a line feed end a paragraph, and so does a line feed by itself; a return by itself and a vertical tab are a line of the same one, a form feed starts a page, and the other controls print nothing. The return and line feed a file ends in end its last paragraph, where a line feed by itself leaves an empty one after it. The paragraphs are in the style Word calls Plain Text, single spaced with nothing between them, at the left and in black whatever the document's Normal says, and in Courier New of 10.5pt where the style has Consolas. A document with a Plain Text of its own gives them the rest of its look, but not the face or the size.
>
> A text with no byte order mark is in the `charset` of its content type here, then UTF-8 where it is that, and windows-1252 otherwise. Word takes no `charset` (it calls the host corrupt) and guesses: it read `cafés résumés` in windows-1252 as Japanese and `Müller öffnet die Türe` as Chinese, so no one print of such a file is there to match. It calls the host corrupt too where the text is HTML or RTF by its first bytes, which prints as the text it is here; a zip is left out.
>
> **Contributors — an embedded MHT file (`MimeReader`, `WebArchive`; Word 16, 2026-12-24).** The page is the first part that is HTML, however deep the multiparts hold it: Word passes over the part a `start` names. It goes to `HtmlParser` as an HTML file does. An `<img>` is looked for among the file's own parts, by `cid:` and `Content-ID` or by its address and `Content-Location`, both against the page's own location and its `<base>`; **nothing is ever fetched**, and a picture the file does not hold is left out. Word stands a picture of an MHT file at its pixels over its own resolution (96 to the inch where it says none), and a side the page does not size keeps that where the other is sized: 40 by 30 pixels with `width=80` are 60 by 22.5pt, where a picture written into an HTML page as `data:` follows its proportions. A style sheet a `<link>` names becomes a `<style>` of the page.
>
> **Contributors — the encoding of an HTML or MHT file (`EmbeddedCharset`; Word 16, 2026-12-24).** Word goes by a byte order mark, then by the page's `<meta>`, and otherwise reads it in the code page of the Windows it runs on, whatever the MIME headers say: `é` in a UTF-8 page that says so in its headers alone prints as `Ã©`. Here the headers are taken at their word, and a page that names no encoding at all is UTF-8 where it can be and windows-1252 where not.
>
> **Contributors — an embedded HTML file**: The spacing around a chunk and the look of its text are Word's, probed 2026-12-24; `docs/html-import.md` has the rules and the numbers. A chunk in a cell, a header, a note or a text box was dropped without a trace before that. In a content control or custom XML markup of a cell the Open XML SDK loads the element as unknown, so it is matched by name.
>
> Still short of Word: a Word 2003 XML file and any other XML under `application/xml` are left out. Of an RTF file, a drawing Office has no name for (one drawn by hand), WordArt, a gradient (its first colour is painted) and the drawing objects of Word 95 (`\do`) are not drawn, an equation is its picture or nothing, and `\b` over a style the document has bold leaves it bold, where Word turns it off. A section break in a file embedded in a table cell is dropped, and the comments of an embedded file are not taken. The last line of a `w:matchSrc` file that is a list item on a 1.5 line is about 3pt taller than in Word. A picture an MHT file asks for and does not hold leaves nothing, where Word leaves a square of 24pt.
>
> Of CSS an element's own `style` and the page's `<style>` elements are read, with the selectors Word knows and the class selectors it does not (probed 2026-12-24). A linked style sheet is never fetched. Word also reads `text-transform`, `letter-spacing`, `vertical-align: super` and `sub`, `page-break-before`, `<basefont>`, the `text` of a `<body>`, and the looks of `<tt>`, `<kbd>`, `<samp>`, `<var>`, `<cite>` and `<dfn>`, which are not read here.


### 12.3 Document Protection


#### Document Protection `DONE`

Read-only mode, form protection, and editing restrictions.

- **OOXML**: `w:documentProtection` in document settings
- **Model**: `DocumentProtectionSettings` (`IsProtected`, `EditingMode`); `ParsedDocument.Protection`
- **Parse**: `DocumentParser.ExtractDocumentProtection()` reads the `Edit` attribute (ReadOnly / Comments / TrackedChanges / Forms)
- **Render**: no rendering effect — protection is an editing concern, not a visual one
- **Editing**: the Blazor viewer honours it while enforced (`DocumentOutline`, `DocumentReview`): read-only and forms protection allow no edit, comments protection allows comments alone, and tracked-changes protection allows any edit and has it tracked whatever `w:trackRevisions` says.
- **Test**: spec tests `DocumentProtectionTests`, `DocumentOutlineTests`

> **Contributors**: Password / hash details and `w:formatting` / `w:enforcement` are intentionally not surfaced; consumers that need them can read settings.xml directly.

---


## Summary


### Feature Count by Category

| Category | Done | Partial | Todo | Wontfix | Total |
|----------|------|---------|------|---------|-------|
| 1. Text Formatting | 32 | 0 | 0 | 0 | 32 |
| 2. Paragraph Formatting | 25 | 1 | 0 | 0 | 26 |
| 3. Lists & Numbering | 9 | 0 | 0 | 0 | 9 |
| 4. Tables | 29 | 1 | 0 | 0 | 30 |
| 5. Page Layout & Sections | 20 | 0 | 0 | 0 | 20 |
| 6. Graphics & Media | 27 | 1 | 0 | 1 | 29 |
| 7. Form Controls | 11 | 0 | 0 | 0 | 11 |
| 8. Themes & Styles | 4 | 0 | 0 | 0 | 4 |
| 9. Typography | 8 | 0 | 0 | 0 | 8 |
| 10. Document Infrastructure | 7 | 0 | 0 | 0 | 7 |
| 11. Annotations & References | 8 | 0 | 0 | 0 | 8 |
| 12. Advanced Content | 2 | 1 | 0 | 0 | 3 |
| **Total** | **182** | **4** | **0** | **1** | **187** |


### Coverage

```mermaid
pie title Feature Implementation Status
    "Done" : 182
    "Partial" : 4
    "Todo" : 0
    "Wontfix" : 1
```

**Overall coverage: ~97% fully implemented**, and nothing at `TODO`. What is open within a feature is in `src/todo.md`, and the tags the parser does not read are in `src/missingTags.md`, which came of scanning every `document.xml` (and related parts) under `src/Tests/Inputs/`.

Not planned (see `src/missingTags.md` for rationale): legacy VML shape family.
