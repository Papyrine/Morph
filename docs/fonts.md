# Fonts

Morph resolves fonts by reading each font file's own metadata, not by querying the OS font manager or matching against a hardcoded table of names. This page describes how that works, what the public knobs do, and how to control resolution for tests and deterministic builds.

## How resolution works

When a Word document declares a font like `<w:rFonts w:ascii="Segoe UI Semilight"/>`, Morph treats that string as authoritative — it is literally Name ID 4 of `segoeuisl.ttf`. The resolver:

1. **Indexes every available font file by every name it declares.** At first use, Morph scans each font directory (system, user, Office, cloud, or a custom directory supplied via `FontDirectory`), parses each file's OpenType `name` and `OS/2` tables once, and indexes the file under all of:
   - **Family Name** (Name ID 1) — `Segoe UI`
   - **Full Name** (Name ID 4) — `Segoe UI Semilight`
   - **PostScript Name** (Name ID 6) — `SegoeUI-Semilight`
   - **Typographic Family** (Name ID 16) — `Segoe UI`
   - **Typographic Family + Subfamily** — `Segoe UI Semilight`, when both are present
   - **Family + Subfamily** when the subfamily isn't `Regular`/`Bold`/`Italic`/`Bold Italic`

   English-language Windows records (platform 3, language 0x0409) are preferred over Mac Roman or non-English records when the same name is declared multiple times.

2. **Looks up the requested name directly.** A request for `"Segoe UI Semilight"` matches Name ID 4 of `segoeuisl.ttf` immediately — no string parsing, no suffix-stripping, no platform font manager involved.

3. **Picks the best face by metric distance.** When a single name resolves to multiple faces (e.g. `"Segoe UI"` matches every face of the family), the resolver picks the one whose `OS/2` metrics are closest to the request:
   - **Italic mismatch** is heavily penalised — an upright face at the wrong weight beats an italic face at the right weight when an upright was requested.
   - **Width** distance is next (`usWidthClass`: 5 = Normal, 1–4 = Condensed, 6–9 = Expanded).
   - **Weight** distance is the smooth tie-breaker (`usWeightClass`: 100 = Thin, 350 = Semilight, 400 = Regular, 700 = Bold, 900 = Black).

4. **Derives the target weight from the requested name when possible.** A request for `"Segoe UI Semilight"` targets weight 350; `"Segoe UI Bold"` targets 700; `"Arial"` with `bold=false` targets 400. The bold flag from the run still applies as a fallback when the name carries no weight word.

The implementation is in:
- `src/Morph/Fonts/OpenTypeReader.cs` — minimal `name` + `OS/2` parser.
- `src/Morph/Fonts/FontFace.cs` — per-face metadata record.
- `src/Morph/Fonts/FontFileCache.cs` — name-indexed view of a font directory.
- `src/Morph/Fonts/FontHelpers.cs` — weight inference, scoring, fallback dictionary.
- `src/Morph/Fonts/GlyphBorrower.cs` — a font for each character the run's own font lacks.
- `src/Morph/Fonts/GlyphLenders.cs` — the fonts Word borrows from, by Unicode block.

## Search path

By default, Morph indexes fonts from these locations in order. The first cache that produces a hit wins; faces from that cache are then scored against the request.

| Tier | Windows | macOS | Linux |
|---|---|---|---|
| User | `%LOCALAPPDATA%\Microsoft\Windows\Fonts` | n/a | n/a |
| Office | `%PROGRAMFILES%\Microsoft Office\root\vfs\Fonts\private` | `/Applications/Microsoft Word.app/Contents/Resources/DFonts` (and Excel/PowerPoint) | n/a |
| Cloud | `%LOCALAPPDATA%\Microsoft\FontCache\4\CloudFonts` | n/a | n/a |
| System | `%WINDIR%\Fonts` | `/Library/Fonts`, `/System/Library/Fonts` | `/usr/share/fonts`, `/usr/local/share/fonts` |

If `ExportOptions.FontDirectory` is set, **only** that directory is searched (recursively). System/user/Office/cloud caches and the OS font manager are ignored, and unresolved fonts throw immediately. Use this for hermetic, machine-independent rendering.

## Fallback behaviour

When a name doesn't match any indexed face, Morph falls back in this order:

1. **Suffix-stripped lookup.** `"Calibri Bold"` → strip ` Bold` → look up `"Calibri"`. The full list of recognised weight/width suffixes lives in `FontHelpers.StyleSuffixes`. This is a defensive safety net — well-formed fonts declare their full name in the `name` table and hit step 1 directly. The named family is always the first candidate and the stripped one the second, whatever the run's weight (`FontHelpers.GetCandidateNames`): a bold run used to lead with the stripped name, and the PDF resolver, which takes the first name it knows, then drew a different family from the raster backends. A family with no bold face is drawn in its regular face with Word's bold simulation — see *Bold* in [word-features.md](word-features.md).
2. **Built-in alias dictionary.** A small map handles commonly-missing fonts:

   | Requested | Substituted |
   |---|---|
   | `Segoe UI Variable Display/Text/Small` | `Segoe UI` |
   | `Segoe UI Variable` (the bare family) | `Calibri`, always — see below |
   | `Avenir Next LT Pro` and variants | `Century Gothic` |
   | `Eras Light/Medium ITC` | `Century Gothic` |
   | `Sagona`, `Sagona ExtraLight/Light` | `Georgia` |
   | `Grandview Display` | `Grandview` |
   | `Cambria Math` | `Cambria` |

   **The bare `Segoe UI Variable` is a name Word cannot select** (`FontHelpers.WordCannotSelect`). It is a variable font, and GDI lists it only by its named instances (Display, Text, Small), so a run naming the bare family draws in Word's fallback, Calibri, even where the face is installed or bundled. agendas-minutes/02's theme minor font is the case: Word's XPS embeds Calibri for all of that text, at Calibri's line height. `_probe_segvar` (2026-10-27) set the bare name beside Segoe UI at 40pt and 10pt and read Calibri's 1.2207-em pitch off both sizes, where Segoe UI kept its 1.330. The resolver therefore sends that one name straight to its alias without looking for its own face.

3. **User `FontFallback` delegate**, if `ExportOptions.FontFallback` is supplied. Called with the original family name, also when the alias above names a family that is not available; return an alternative or `null`. The alternative is looked up in the indexed fonts, then the platform font manager, then the Aptos faces embedded in `Morph.dll`, so `FontFallback = _ => "Aptos"` renders every unresolved family on any host, including one with no fonts installed.
4. **Platform font manager.** Skia's `SKTypeface.FromFamilyName` / ImageSharp's `SystemFonts` get a final chance, useful for fonts the user installed after Morph's caches loaded.

If all four fall through, an `InvalidOperationException` is thrown listing every directory that was searched.

A list marker is the exception. One whose font none of the first three steps finds is drawn in its paragraph mark's font, or else in its text's, and so is measured in it too (`CanonicalParagraphMeasurer.DrawnMarkerProperties`, `MissingMarkerFontTests`). Word's own nested bullet is an "o" in Courier New, which Linux does not have, so every document with a nested list threw there although its text could be drawn. Put Courier New where Morph looks, or name a stand-in with `FontFallback`, to have the bullet closer to Word's. HTML exports keep the font the document names.

This chain is the shared `FontResolver`, used by the Skia and ImageSharp backends. The PDF backend uses it too: `PdfRenderContext` resolves a `FontResolver<PdfFace>` built exactly as `LayoutFonts` builds the measurer's, and Krilla embeds the face it returns, so the painter draws the face the line was measured in. The delegate is asked only when its answer could be used — when nothing matched, or the match is a poor weight fit.

### How `FontResolver` picks a face

The numbered list above is the order the tiers are described in. The resolver itself runs them in this order:

```mermaid
flowchart TD
    Request["Requested family + bold/italic"] --> Cache{"Resolved already, or one of<br/>the Aptos faces in Morph.dll?"}
    Cache -->|yes| Done(["Use that face"])
    Cache -->|no| Mode{"FontDirectory set?"}

    Mode -->|no| Host{"In the indexed host fonts?<br/>user, Office, cloud, system"}
    Host -->|no| Platform{"Platform font manager<br/>has it?"}
    Mode -->|yes| Dir{"In FontDirectory?"}

    Host -->|yes| Weight
    Platform -->|yes| Weight
    Platform -->|no| Name
    Dir -->|yes| Weight
    Dir -->|no| Name

    Weight{"Weight within 300<br/>of the request?"}
    Weight -->|yes| Done
    Weight -->|no| Name

    Name{"Next fallback name?<br/>built-in alias, then FontFallback"}
    Name -->|no, and a face was found| Done
    Name -->|"no, nothing found,<br/>no FontDirectory"| ThrowHost(["InvalidOperationException<br/>listing every searched directory"])
    Name -->|"no, nothing found,<br/>FontDirectory set"| ThrowDir(["InvalidOperationException<br/>naming the directory"])
    Name -->|yes| Alias{"That name found in the same places,<br/>then in Morph.dll's Aptos faces?"}

    Alias -->|"yes, and closer than<br/>any face already found"| Fallback(["Use the fallback face"])
    Alias -->|"yes, but no closer"| Done
    Alias -->|no| Name
```

The first fallback name that resolves settles it, so an alias that loads keeps `FontFallback` out of it, but an alias whose family is absent moves on to `FontFallback` rather than leaving the request unresolved — `Avenir Next LT Pro` maps to `Century Gothic`, which a directory of only the Aptos faces does not hold, and until 2026-10 that threw, so `business-plans/13` could not be drawn in the Blazor app at all (`FontFallbackOrderTests`). So `FontFallback = _ => "Aptos"` never throws: the last place a fallback name is looked for is the Aptos faces embedded in `Morph.dll`, which every host has.

## Characters a font lacks

A font holds a fraction of Unicode: Calibri has no ✓, no 中 and no 😀. Word draws such a character in another font, and so does Morph. The layout chooses the font, so the text is measured in the font it is drawn in, and every rendered output agrees on it: PNG from both backends, PDF, and the pages the Blazor components show. HTML and Markdown exports are not laid out, and leave the choice to whatever shows them.

`GlyphLenders` holds the fonts Word 16 borrows from, in its order, by Unicode block. They were read off its PDFs: 10,247 labelled characters beside Calibri, Arial and Times New Roman, and fewer beside fifteen more fonts. The first font of the list that is available and has the character draws it. In short:

| Characters | Beside a sans-serif font | Beside a serif font |
|---|---|---|
| Greek, Cyrillic, rarer Latin | Calibri | Cambria |
| Hebrew, Arabic, phonetic letters, punctuation | Arial | Times New Roman |
| Mathematics, arrows, circled digits | Cambria Math | Cambria Math |
| Symbols, dingbats, braille | Segoe UI Symbol | Segoe UI Symbol |
| Emoji | Segoe UI Emoji | Segoe UI Emoji |
| Kana, ideographs | MS Mincho | MS Mincho |
| Hangul | Malgun Gothic | Batang |
| Other scripts | Windows' font for each (Nirmala UI, Leelawadee UI, Ebrima …) | the same |

- **Sans, serif or fixed pitch** is read from the run's font, by its PANOSE classification (`FontKind`). A fixed-pitch font borrows letters from Courier New.
- **After Word's fonts** come what macOS and the Linux distributions ship for the same characters, then the embedded `Morph Bullets` and Aptos, then any font there is that has the character, in order of name. Word prints a box for some of those last. **A character that no font here has stays in the run's font**, which prints its box, or which a browser draws in a font of its own.
- **East Asian text goes by the font named for it** (`w:rFonts/@w:eastAsia`, in the run, its styles, the document's defaults or the theme's font for the document's East Asian language), whatever the run's own font has. The list is for what that font lacks, or for a document that names none. A font may be named as Windows shows it in its own language (`ＭＳ 明朝`, `微软雅黑`).
- **An emoji is a picture** when it is one by default (😀) or a U+FE0F follows it (☎️), and an outline in Segoe UI Symbol after U+FE0E. A keycap, a skin tone and a joined profession are one glyph. The members of a family or a couple stand side by side, where Word draws one picture.
- **Bold** text borrows the bold face of the same family. Cambria Math and the embedded `Morph Bullets` have none, and their one face is emboldened.
- **The line** is as deep as the borrowed font asks, except for Cambria Math, whose own box is five times its em: a line that borrows from it is set as if it held Cambria.

With `FontDirectory` set, only that directory's fonts and the embedded ones lend. A directory without an emoji font prints boxes for emoji in PNG and PDF, and so does a PDF made in the browser, which has the embedded fonts alone: add `seguiemj.ttf`, `NotoColorEmoji.ttf` or whatever the documents need. The pages the Blazor components draw are the browser's own text, and take the reader's fonts.

## Symbol fonts

Wingdings, Symbol and their kind key their glyphs by a single byte, through a Windows Symbol (3,0) `cmap` that places them at `F020`–`F0FF`; they have no Unicode `cmap`. `FontMetricsReader` reads that subtable when a font has no Unicode one, so a `w:sym` (`<w:sym w:font="Wingdings" w:char="F0FE"/>`) is measured and drawn from the font like any other character.

Neither font ships with Linux or macOS, nor with Morph. Where the symbol font does not resolve — or resolves to a stand-in without the glyph — a `w:sym` is drawn as its Unicode equivalent (`SymbolFonts`: Wingdings' checkboxes, checks, bullets and arrows; Symbol's Greek and mathematical characters), from the embedded `Morph Bullets` face, which carries ☐ ☑ ☒ ✓, else from the default font. The run is never left naming the missing font, which the raster painters would throw for under a `FontDirectory`. So a document's checkboxes survive a `FontDirectory` without Wingdings; put `wingding.ttf` in the directory to draw Word's own glyphs. See *Symbol Characters* in [word-features.md](word-features.md).

## Configuration

Font configuration is split between the shared [`ExportOptions`](../src/Morph/Export/ExportOptions.cs) base record and the per-format records that derive from it — the layout-affecting knobs only exist where they can take effect, so **which options are available depends on the output format**:

| Option | Type | Default | Available on | Description |
|---|---|---|---|---|
| `FontDirectory` | `string?` | `null` | `ExportOptions` — every format | Path to a directory of fonts to use exclusively. When set, system/user/Office/cloud caches and OS font fallbacks are bypassed. |
| `DefaultFont` | `string?` | `null` (uses `Aptos`) | `ExportOptions` — every format | Family used when the document doesn't declare a default in `docDefaults`. Per-conversion override; doesn't affect other callers. |
| `FontFallback` | `Func<string, string?>?` | `null` | `ExportOptions` — every format | Called when a requested font isn't resolved any other way. Return an alternative family name or `null` to throw. |
| `FontWidthScale` | `double` | `1.0` | `ImageExportOptions`, `PdfExportOptions` | Scale factor for measured glyph advances. `1.08` better matches Microsoft Word's text rendering and causes earlier line wrapping to compensate for Skia/ImageSharp running glyphs slightly tighter than GDI. |
| `DeterministicRendering` | `bool?` | `null` (uses static default `false`) | `ImageExportOptions` only | When `true`, the Skia backend disables sub-pixel positioning and font hinting, falling back to integer-positioned greyscale anti-aliasing. Output is pixel-identical across machines and rasterizer versions; text is slightly softer. Intended for snapshot tests; leave off in production. |

The HTML and Markdown exporters emit font *names* rather than measuring glyphs, so they take only the three `ExportOptions` entries. The process-wide equivalents of `DefaultFont`, `FontWidthScale` and `DeterministicRendering` live on the internal `DefaultFontSettings` and must be set before the first render.

`FontFallback` is on the shared record rather than the two rendering ones because **a workbook resolves fonts at parse time, whatever it is being exported to**. Excel's column-width unit is a glyph of the body font (see [`ColumnWidthTests`](../src/Tests/SpecTests/Spreadsheet/ColumnWidthTests.cs)), so the grid every format is built on — HTML and Markdown included — is sized by whichever face the chain above lands on, and step 3 is what names it for a family the directory does not hold. At 11pt the swing is not subtle: Aptos measures 7.835, Arial 8.157, Georgia 9.002, so a map pointing at Georgia rather than falling through to `DefaultFont` widens every column by 15%. Pass the same `FontFallback` (and `FontDirectory`) to `ExcelDocument`'s constructor as to the export, or the parse and the paint will disagree.

`FontWidthScale` reaches PDF text through the shared layout engine, the same way it reaches the raster backends: `CanonicalTextMeasurer` widens the measured glyph advances that drive line wrapping and right/decimal tab-stop resolution, and `PdfPainter`'s render context carries the same scale into the draw, so the pen advances by those same widths — one measure-equals-draw model for every backend. At the default 1.0 it is an exact no-op, so it never moves PDF output unless set.

## Recipes

### Render the same way on every machine

Bundle the required fonts with the app, point Morph at them, and disable subpixel rendering:

```csharp
var options = new ImageExportOptions
{
    FontDirectory = Path.Combine(AppContext.BaseDirectory, "Fonts"),
    DeterministicRendering = true,
};
```

With `FontDirectory` set, text in an unresolved font throws immediately rather than silently falling back to a different system font. A list marker in one is drawn in its paragraph's font.

### Substitute a missing font

```csharp
var options = new ImageExportOptions
{
    FontFallback = name => name switch
    {
        "Helvetica Neue" => "Helvetica",
        "Proxima Nova" => "Open Sans",
        _ => null,
    },
};
```

Returning `null` propagates to the next fallback tier (the OS font manager); throwing surfaces as a regular exception.

### Match Word's text width

Word's GDI rendering tends to be slightly looser than Skia/ImageSharp. If long lines are wrapping later than Word does, scale glyph advances up by ~7%:

```csharp
var options = new ImageExportOptions { FontWidthScale = 1.08 };
```

## Why this differs from `SKTypeface.FromFamilyName`

SkiaSharp's family-name lookup defers to DirectWrite (Windows), CoreText (macOS), or Fontconfig (Linux). DirectWrite collapses `"Segoe UI Semilight"` to the parent `"Segoe UI"` family at weight 400 — even though Windows reports Semilight as a separate `InstalledFontCollection` family. The same applies to other extended families (`Light`, `Black`, `Variable Display/Text/Small`, etc.).

Reading the `name` table directly bypasses the platform font manager entirely, so:

- Resolution is identical on Windows, macOS, and Linux.
- Vendor-specific naming (`Avenir Next LT Pro`, `Eras Light ITC`) works without a fallback table.
- A document targeting an extended weight (`Semilight`, `Black`) gets that weight even when the OS doesn't expose it as a separate family.
- `.ttc` collections work uniformly — each face is indexed independently with its own weight/width/italic.
