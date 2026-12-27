# HTML input

How HTML becomes a `ParsedDocument`, and the rules that were established by measuring Word rather than by reading a spec.

Two entry points share one parser:

- **AltChunk** — a DOCX embeds an HTML part via `w:altChunk`. `DocumentParser.ParseAltChunk` resolves the part by relationship id and hands the markup to `HtmlParser`, wherever the chunk stands (`docs/word-features.md`, Embedded Files, which has the other kinds of file as well; the spacing around it is under *A chunk in its document*).
- **HTML input converters** — `HtmlConverter` / `SkiaHtmlConverter` / `ImageSharpHtmlConverter` / `PdfHtmlConverter` parse the same way.

Everything below therefore applies to both. Parsing is AngleSharp-based and async; the output is the ordinary `DocumentElement` tree, so all four exporters and both raster backends see HTML-sourced content as though it came from OOXML.

The reference for "correct" is Word's own AltChunk import, captured as `expected_*.png` for the `html_*` scenarios in `src/Tests/Inputs/word/` and compared the same way as everything else (`fidelity-audit.md`).

## What is never shown

`HtmlHiddenElements` takes an element that is never shown out of the page before it is read: `<script>`, `<style>`, `<template>`, `<head>`, `<title>`, `<datalist>`, `<noembed>`, `<noframes>`, `<iframe>`, anything `hidden`, and anything whose style, its own or a style sheet's, says `display: none` or Word's own `mso-hide: all`. `<noscript>` is shown, as no script is run.

Of these Word 16 (2026-12-24) leaves out `<script>`, `<style>` and `display: none`, and prints the text of the rest, `hidden` included. Morph follows the HTML standard there: that text was never meant for a reader. What is `visibility: hidden` both print.

## An element's style

`HtmlStyle` is what CSS says of one element: its own `style`, over the rules of the page's style sheets (below). `HtmlDeclarations` reads the declarations into it, a value to each property of `HtmlProperty`, and takes the shorthands apart: `font`, `background`, `border` and its parts, `margin`, `padding` and `list-style`. `HtmlParser.CharacterFlow` lays what it says of characters over the text around the element, and `BodyFlow` does for a `<p>` and a heading, whose own `style` had been dropped once.

Word-probed 2026-12-24, in the same host as loose text, each value in a paragraph, a heading, a line's text and a cell:

| what | rule |
|---|---|
| A value that is none of its property's (`color:junk`), and `inherit` | leaves what was said before it |
| `!important` | over what comes after it without one, in any case and with white space after the `!` |
| `font` | any of `italic`, `oblique`, `small-caps`, `normal` and a weight, then the size, with or without a line height (`30pt/200%`), then the family. The family may be left out, which no browser allows, and `font:italic` is italic. With any other word in it (`Arial 30pt`, `caption`) it says nothing |
| What a `font` does not name | stays as it was, where a browser puts it back |
| `font-weight` | bold for `bold`, `bolder` and 600 on, and not for `normal`, `lighter` and up to 500, in a heading, a `<b>` and a `<th>` too |
| `font-style`, `font-variant`, `text-decoration` | `normal` and `none` take off what the text around has. `line-through` in underlined text is both |
| `background`, `background-color` on a block | a band across the column, which is paragraph shading and no highlight. A `<div>`'s and a list's is behind each of their paragraphs (`ContainerFlow`) |
| `background`, `background-color` on text within a line | behind that text |
| The colour in a `background` | wherever among the rest it stands: `yellow url(a.png) no-repeat`. One with no colour (`none`, a picture, a gradient) leaves what was there |

Named colours resolve through the full CSS Color Level 4 set (147 entries in `namedColors`). `transparent` is not one of them: it means "no fill", not a colour.

Where Morph parts from Word: of a `font-family`'s list Word takes the first that is installed, which is not known here. Morph takes the first that is a font's name, passing over those by which a browser is asked for the system's own (`-apple-system`, `BlinkMacSystemFont`, `system-ui`), and `serif`, `sans-serif` and `monospace` are Times New Roman, Arial and Courier New. A `font-size:` with nothing after it is Word's 12pt again, and here says nothing.

## Style sheets

`HtmlStyleSheet` reads the page's `<style>` elements, and `HtmlStyles` finds what they say of each element. AngleSharp reads no style sheet without another package, and the selectors it does have know more than Word's and are asked about one element at a time, so both readers are Morph's own. Word-probed 2026-12-24, in the same host as loose text:

| what | Word |
|---|---|
| Where a `<style>` stands | in the head or anywhere in the body, and it is of the whole page, what is above it included |
| The selectors that are read | a type, `.class`, `type.class`, `#id`, `type#id`, one standing in another (`.report td`), `:link`, and lists of them. No case is told apart in the names |
| `:hover`, `:active`, `:visited`, `:first-letter` | known, and of nothing |
| `*`, `>`, `+`, `~`, `[title]`, `:first-child`, `:nth-child`, `:root`, `:focus`, `::before`, `::first-line` | not known, and **the whole rule is left out**, the selectors beside it in a list too |
| Which of two rules counts | the one that names the element the closest, by ids, then classes, then types; of two alike the later. The element's own `style` is over them both, and `!important` over all that is not |
| `@media` | none of the rules in it, whether for `print`, `screen` or `all` |
| `@page`, `@font-face`, `@charset`, `@import` | passed over |
| `<style media="print">`, `<style media="screen">` | both are read |
| `<!-- -->`, `/* */`, a brace that closes nothing, a declaration that is none | do no harm |
| `display: none` and `mso-hide: all` | hide the element, unless its own style has a `display` that shows it |
| `html { }` | is of all text but that in tables, as a `<body>`'s own style is |
| `body { }` | is of all text, **that in tables too**, a table in a cell included. `body.report { }` and `#main { }` are of the body's as its own style is |
| A `<p>` or a heading named by its type alone as standing in another: `.report p { }`, `td p { }`, `.report h1 { }` | is **the document's Normal** and not HTML's paragraph: its font, size, colour and line, with what the rule says over them. A heading keeps its size and is bold. The 14pt round it stay, and a margin of 0 leaves Normal's space: 5pt in a host whose Normal has 5pt after it, 3pt for `margin: 3pt 0`. A `<p>` that a rule names by a class too stays HTML's |

Nothing a page links to is ever fetched, by a `<link rel="stylesheet">` or an `@import`.

Where Morph parts from Word:

- Every class of an element counts, and two names of one element are read (`.a.b`, `p.a#b`). Word has only an element's first class, and leaves such a rule out.
- A `<style>` of another type (`text/less`), and one of a `media` that is not `all`, `print` or `screen` (`speech`, `only screen and (max-width: 480px)`), is left out. Word reads any.
- A last rule that is never closed counts, as CSS has it. Word shows nothing at all of such a page.
- A list with nothing before its first comma (`, p { }`) is left out. Word reads the rest of it.
- `.report h4 { }` keeps the 12pt of an `<h4>`, where Word has Normal's size, and an `<address>` or a `<pre>` named so stays HTML's.
- A `<p class="MsoNormal">` is what the sheet says of it. In Word it is the document's Normal whatever the sheet says. Pages that Word writes say all of it in their sheets, and so come out with the look they were saved with.
- What stands in `<!--[if gte mso 9]>` is a comment, and what stands in `<![if !mso]>` is read, as in a browser. Word has it the other way round.

The page is gone through once. Each selector is kept by the element it is looking for next, and how far it has got is noted as elements open and close, so that an element costs what the rules that could be its own do, and not what the page's do. `HtmlStyleScaleTests` holds it to that: a page four times as long takes four times the steps and the memory. A page made to have every rule be of every element is read without its sheets from 50 million steps on, which takes a few seconds at the most, and no more than 10,000 combined styles are kept to be used again.

### Not read

Word reads these, and Morph does not: `text-transform`; `letter-spacing`; `vertical-align: super` and `sub` on text; `page-break-before`; `<basefont>`; the `text` of a `<body>`, which is of its `<p>`s alone; the Courier New at 10pt of `<tt>`, `<kbd>` and `<samp>`; the italic of `<var>`, `<cite>` and `<dfn>`.

## Lengths, text sizes and line heights

`HtmlLength` reads the lengths of CSS and of HTML's size attributes, `HtmlLineHeight` a `line-height`. All of it was Word-probed 2026-12-24, in the same host as loose text, each property at two or more values, off the document Word made and off its XPS.

A **length** is a number with its unit written up against it: `px`, or no unit, at 0.75pt, `pt`, `pc` (12pt), `in`, `cm` and `mm`. `40 px`, `40foo` and a number that is not finite are no length, and what declares one is as if it said nothing. An `em` is the text's size and an `ex` half of it.

### `font-size`

A pixel had been a point, so that `16px` text, the commonest size there is, was set at 16pt where Word sets 12, and percentages and `em`s were not read.

| `font-size` | Word |
|---|---|
| `40px`, `80px`, `40` | 30, 60, 30pt |
| `40pt`, `5pc`, `1in`, `1cm` | 40, 60, 72, 28.5pt |
| `2em`, `200%`, `4ex` in 12pt text | 24pt: of the text around the element, which for an `<h1>` is 12pt and not its own 24 |
| `11px`, `13px`, `15px`, `17px`, `10.25pt` | 8.5, 10, 11.5, 13, 10.5pt: whole half-points, a quarter going up |
| `xx-small` to `xx-large` | 7.5, 10, 12, 13.5, 18, 24, 36pt |
| `larger`, `smaller` in 12pt text | 13.5 and 10pt, the next of those sizes |
| `0` | 1pt |
| less than 0, or no size at all | as if it were not there |

A `rem` Word takes no notice of. Morph takes it of 12pt, the size of unsized text, as a browser takes it of the page's. A `text-indent` is read the same way; Word takes its `em` of 12pt text whatever the element's size, and Morph, as every browser, of the element's own. In percent it is of 612pt: 61.2pt for `10%`.

### `<font size>`, `<big>` and `<small>`

They had stood at 8 and 14pt for 1 and 4, and at a share of the text around for the other two.

| what | Word |
|---|---|
| `<font size>` 1 to 7 | 7.5, 10, 12, 13.5, 18, 24, 36pt, the sizes of `font-size`'s words |
| `+1`, `+2`, `-1` | so many on from the third, 13.5, 18 and 10pt, **whatever the text around is**: in 24pt text, an `<h1>` and another `<font>` too |
| 0, 8, `+9`, `-9` | the first or the last |
| `4.9`, ` 5 ` | 4 and 5 |
| `<big>`, `<small>` | the next of those sizes from the text around: 13.5 and 10pt in 12pt text, 36 and 18 in 24pt |

A `color` needs no `#`, a `face` is read as a `font-family` is, and the element's CSS is over all three. Where Morph parts from Word: `size="5px"` is 5, as HTML says, where Word takes no notice of it.

### `line-height`

Only a number was read, and only on the paragraph itself.

| `line-height` | Word |
|---|---|
| a length: `40px`, `80px`, `1in` | the **least** a line stands: at least 30, 60 and 72pt (`w:lineRule="atLeast"`) |
| a percentage: `50%`, `150%`, `300%` | a multiple of the font's own line: 0.5, 1.5, 3 |
| a number: `3` | the same multiple |
| `normal` | single, whatever is around |
| less than 0, or no height at all | as if it were not there |
| a length with `mso-line-height-rule: exactly`, on the element or around it | that and no more (`exact`) |

It is handed on to the paragraphs, headings, list items and loose text in the element, and the nearest wins. On text within a line (`<span>`) it does nothing. A table's, a row group's, a row's, a cell's and a caption's reaches the cells, and one around the table does not: they stand on Normal's 278/240 line in it.

Where Morph parts from Word:

- Word drops a number's fraction, setting `1.5` on single lines and `2.9` on double. Every browser keeps it, and so does Morph: `1.5` is what most pages that say anything say.
- An `em` Word takes of 12pt text whatever the element's size is; Morph of the element's.
- Where loose text with a `line-height` is the last thing before a cell, Word sets that cell's own text on a single line in place of Normal's, whether or not the table is in the same element, and does not where a `<p>` or nothing comes between. Something left over from the paragraph before, by the look of it, and not followed.

## Links

The runs of an `<a href>` carry its address in `Run.HyperlinkUrl`, as a Word link's do, white space around it trimmed and one that `DocumentExportHelpers.IsSafeLink` refuses (`javascript:` and the like) left out. It is `0000FF` and underlined whatever is around it, and its own `style` is over that, as in Word (2026-12-24): `html_complex`'s link is the `#0066CC` it asks for, where it had been `0000FF`. An `<a>` with no `href`, the target of a link, is plain text; its name is not kept, so a `#name` link of an HTML export goes nowhere.

## Which font unstyled HTML gets

`HtmlParser.Parse(html)` defaults to **Times New Roman**, and for body text that is right: Word renders an AltChunk's paragraphs and headings in the browser-default serif, not in the destination document's Normal. Verified by rendering `html_basic_formatting` — which declares no CSS at all — through Word, where every line comes back serif. Repointing the AltChunk path at the host document's default font measured **+0.2790 AE / −0.2595 SSIM across 55 scenario/backend pairs**, so the hardcoded serif is load-bearing, not an oversight.

**But it does not hold inside tables and lists, nor for text in no paragraph** (Loose text, below). A probe carrying one word in a paragraph, a table cell, a `ul`, an `ol` and a heading renders the paragraph and heading in Times while the cell and both list items come back in the host document's default — Aptos where the package declares no styles part. `html_complex` and `html_lists` confirm it in production references: headings and lead-in paragraphs are serif, list items and cell text sans.

`ParseAltChunk` passes both looks in an `HtmlTextDefaults`: `Text`, the serif that body paragraphs and headings keep, and `Normal`, `NormalParagraph`, `Cell` and `CellParagraph`, which are the host document's Normal. Standalone HTML input has no host document, so `HtmlTextDefaults.Of` gives it one face throughout. Landing the font measured −0.0136 AE / +0.0082 SSIM over 28 pairs, the tables gaining most (`html_table_styled` −0.0074 AE / +0.009 SSIM per backend); the list scenarios tick up a hair on AE from the new-ink offset as their glyphs move to the correct narrower font, which the crops confirm is closer to Word.

**It is the whole of Normal, not its font alone** (2026-12-24, a host with a 20pt red Calibri Normal on a double line): loose text, list items and cell text take its size and colour too, and its line and its space after, but for the text beside a list item's marker. A `<p>` in a cell stays in the serif, at 12pt and black, as one outside a table does. All that body paragraphs take of the host's is the weight and colour of a table style: a chunk in the first row of a table whose style sets that row in bold red comes out bold and red, at its own 12pt where the style says 16. A table of the chunk's own stands outside that style.

**The alignment of a table style shows wherever a chunk's paragraph has only Normal's** (2026-12-27, a chunk in a table whose style aligns right, in one whose first row is centred, and where Normal aligns right or says left). A `<p>`, a heading and a `<pre>` are to the left, and loose text, a `<div>` and a list item are as Normal is. Word drops an alignment that Normal has anyway, `align="left"` and `text-align:left` among them, so all of these stand as the style around the chunk says; where Normal aligns right, a `<p>` is kept at the left. A Normal that says left itself stands over the style, as it does for the document's own text. One thing is not followed: a list that comes after a `<center>` is to the left in Word whatever the style says.

## Loose text

Text that is in no `<p>`, heading, list or cell — `<body>Hello <b>World</b></body>`, a `<div>`'s own text, what stands between two `<p>`s — is **one paragraph from the block before it to the block after it, in the document's Normal**: its font, size, colour, line and space after, where a `<p>` is the browser's serif on a single line with 14pt round it. `HtmlParser.Flow.cs` reads a page that way: text, pictures and inline elements gather into a line, and any block ends it, wherever the block stands: `<b>one<p>two</p>three</b>` is three bold paragraphs. Each text node and each inline element had been a paragraph of its own.

Word-probed 2026-12-24 with some 150 fragments, each a chunk between marked paragraphs in a host whose Normal is 16pt red Calibri on a double line with 5pt after it, read off the document Word made of it and off its XPS. Morph stands their lines within 1.1pt of Word's, those beside a picture or a rule apart.

| what | rule |
|---|---|
| Between a loose line and a `<p>`, a heading or a list, either way round | the larger of Normal's space and the 14pt |
| Above a loose line that opens a chunk, or that follows a table | nothing of its own |
| A `<div>`'s vertical margins | the larger of them and the space of the block they are outside of: `margin:0` leaves Normal's space, and a `<p>`'s 14pt, as they are; `margin:60px` makes 45pt of either |
| A `<div>`'s side margins | set in all that is in it, over its paragraphs' own; the `<body>`'s do the same, whose background and border do nothing |
| What a `<div>`, a `<center>` or the `<body>` says of its text (font, size, colour, `text-align`, `align`) | reaches loose lines, `<p>`s, headings (not their size or weight) and list items, but no table cell. A style sheet's `body { }` does (Style sheets) |
| `<blockquote>` | 36pt in on both sides, `<p>`s and loose lines alike; a `margin` of its own is in place of that, a side at a time |
| `<dt>`, `<dd>` | loose lines, the term not bold, the description 36pt in with the `<p>`s in it, whatever its own side margins say |
| `<pre>` | HTML Preformatted: 10pt Courier New, single, no space round it, its inline elements kept |
| `<address>` | HTML Address: the serif in italic, single, no space round it |

**A `<br>` that ends a line ends it as the block after it does**, and shows nothing more; a second one leaves 12pt under the line in place of an empty one, and only from the third on is there an empty line. A `<br>` with nothing else in its line is an empty paragraph. A space after a `<br>` is dropped.

**After a list, the first loose line has no space under it** (`followsClosedLine`), whatever stands between the two but another paragraph: in the first cell of a table that follows a list the text has none, so that a row of cells centred on their middle stands it 2.4pt lower than the cell beside it. A line that ended in two `<br>`s does the same to the one after it. The header row under a list in `quarterly-review`'s HTML is the one place in the samples it shows, where the first header stands 4pt lower than the rest.

**A paragraph of class `MsoNormal`, the mark of a page Word or Outlook wrote, is loose text** (`WordPage`): Word sets it in the document's Normal, whatever the page's style sheet has the class look like and whoever wrote the page, with the formatting its own `style` has over that. Such a page's `margin:0cm` leaves Normal's space after it here, where Word takes it off.

Morph parts from Word in one thing: `<legend>`, `<section>`, `<article>`, `<figure>`, `<figcaption>`, `<summary>` and the other elements of HTML5 are blocks, as in every browser, where Word reads them as inline elements and runs their text together.

## A chunk in its document

Word-probed 2026-12-24 with one chunk between marked paragraphs, in the body, a cell, a header, a footer, a note and a text box, read off Word's PDF. The rules are the same in all of them.

| what | rule |
|---|---|
| Above the first paragraph, heading or list | **14pt**, collapsing with the space after what stands above: 14pt under a paragraph with none, 30pt under one with 30. A `margin:0` of its own stays 0. |
| Above loose text | only what stands above and Normal ask for: no 14pt |
| At the top of a cell, a header or the document, or right after a page break | none |
| Below a chunk that ends in a table, or holds nothing | an empty paragraph in the document's Normal |
| A cell that ends in the chunk (no paragraph after it) | the cell ends in the chunk's last paragraph: no empty one is added, and a last `<p>` or heading loses its 14pt after. A list keeps its own. |

`HtmlParser.Spaced` opens the first paragraph (`underBlock`) and closes the last (`endsCell`), and `ParseAltChunk` does the rest. The part's content type decides how Word reads the file: it refuses to open a document whose chunk is not what its type says.

## Measured constants

These are Word-derived numbers. They are not defaults anyone would guess, and changing one shifts every `html_*` baseline.

| rule | value | how it was established |
|---|---|---|
| Unsized text | **12pt**, in paragraphs, table cells and list items alike | XPS-read off Word's import of `html_complex` (`_probe_htmlsize`, 2026-10-11): every glyph run of body, cell and list text carries an em of 12.00, headings 24.02 and 18.02, superscripts 7.80. The model's default of 11pt stood in until then and set every line 8% narrow. |
| Line spacing of a paragraph or list item | **single** | The same probe: a two-line paragraph's baselines are 13.8pt apart, 12pt Times New Roman's own line, and list items 14.4pt apart. A 1.08 multiple had made nearly the same pitch out of the 11pt text. A cell's own paragraph is the exception, a 1.15 line with 8pt after it (Cell paragraph spacing). |
| Block paragraph pitch | `spacing-after` **14pt**, headings included | Word's AltChunk `<p>` pitch measures ≈57px at 150 DPI against a ~29px line box. The obvious 8pt packed paragraphs ~6pt too tight and every band and line drifted up the page. Headings took 12pt until `_probe_htmlheadings` (2026-10-30): h1 to h6 between paragraphs, back to back and wrapping onto two lines, every gap read off the XPS as the baseline step less the line metrics either side. All twenty-eight came to 14pt within ±1pt, which is the whole-pixel line metrics' noise (p to p 13.8, h1 to p 14.2, h2 to h2 14.1, h5 to h5 13.7, h6 to h6 13.6), and the 12pt had set each heading's successor ~1.8pt high, so `html_complex` drifted 11pt by its foot. |
| Heading sizes | h1 **24**, h2 **18**, h3 **13.5**, h4 **12**, h5 **10**, h6 **7.5**pt | Word's own heading table, not a browser's em multiples (`_probe_htmlheadings2`): an h3 sized to fit the measure at 13.5pt but to wrap at 14pt stays on one line, and h5 and h6 come back on 10pt's and 7.5pt's ems (10.2 and 7.8 on Word's 120-dpi grid, where 11pt and 10pt would read 10.8 and 10.2). |
| `<img>` dimensions | CSS px **× 0.75** → points; a missing side follows the picture's proportions | `width`/`height` attributes are CSS pixels. Treated as points they render ~33% oversized — a 312×234 image where Word draws 234×175 — and each caption pushes further down the page (`ParseDimensionAttribute`). Where only one is declared the other is taken from the picture's own pixels, and where neither is, the picture's pixels at 0.75pt (`HtmlParser.ImageSize`): the missing side stood at 100px until 2026-10-30, so `html_images`' `width="150"` picture of a 100×75 image drew 150×100 where Word draws 150×112.5, its block 14pt taller. |
| `margin-left` indent | CSS px **× 0.75** → `LeftIndentPoints` | Word's staircase for `html_css_margin_padding` measures 78px and 156px at 150 DPI for `margin-left: 50px`/`100px` — exactly 37.5pt/75pt. The `margin` shorthand's left component carries the same meaning (a `margin: 20px` paragraph starts 31px ≈ 15pt in). |
| A cell's `width`, by CSS or attribute | its **whole box**, padding and all; its column takes the spacing round the box besides | Word sets a 200px cell 150pt wide padded by 0, 12 and 30pt a side alike, and its grid has 152.25pt for the first column at the default spacing: twice the spacing's 0.75 and once more at the table's edge (2026-12-24, `HtmlParser.WithSpacingInWidths`). That is `html_table_styled`'s 100px and 200px columns too, 161px and 315px at 150 dpi against 156 and 312 declared, which had been put down to the padding. |
| A cell's CSS `margin` | **more cell margin**, at 0.75pt a pixel, on top of its padding: the row shares its top and bottom as it shares any cell margin, and a bottom deeper than the plain one is taken out of the 8pt under the cell's text first | `html_table_cell_margin_css` (2026-10-31): the `margin: 10px; padding: 5px` cell's text stands 25px in from its border at 150 dpi, the `margin-left: 20px` cell's 35px, both cells of the `margin-top: 15px` row set their text 40px under the row's top, and the rows stand 42.7 and 43.7pt (44.6 and 46.6 since). Read as a gap outside each border, in pixels as points, the boxes stood apart and the text 1px in; read as padding with the 8pt kept, the rows stood 52pt. |
| Empty `<p>` | dropped | Word renders a normal single paragraph gap between the neighbours of `<p></p>`, not a blank line (`html_paragraphs` bands match Word only with the element gone). Whitespace-only counts as empty; `&nbsp;`, images and `<br>` are content (`HtmlParser.EndLine`). |

## Tables

`HtmlParser.ParseTable` handles row fills, zebra shading, alignment, colours and widths from CSS.

### Geometry: Word aligns cell TEXT to the margin

Word does not put an imported table's frame on the text margin — it puts the cell **text** there, and outdents the table by everything that sits to the left of that text (the cell padding and the border). Probed by rendering one document through Word with four tables differing only in those values, measured at 150 DPI:

| table | frame x | first glyph x |
|---|---|---|
| `border=1`, no cellpadding | 143 | **152** |
| `border=1 cellpadding=0` | 144 | **152** |
| `border=1 cellpadding=15` | 125 | **152** |
| `border=3 cellpadding=5` | 137 | **152** |

The glyph never moves; the frame moves to suit. `ParseTable` reproduces this with a negative `IndentPoints` of `cellPadding.Left + borderWidth`. Anchoring the frame at the margin instead — what Morph did until 2026-07-24 — pushed cell text up to 30px right of Word's and made `cellpadding=15` wrap a line that Word fits.

`cellpadding` counts CSS pixels, so it converts at 0.75 like the image attributes. Read as points it inset text by a third too much (33px against Word's 27px).

### Declared table widths

A table's width is its **whole box**, whatever its cells are padded by and however far they stand apart, and the `width` attribute says the same as CSS's, which is over it (Word-probed 2026-12-24; the attribute was not read before):

| width | Word |
|---|---|
| `width=400`, `width:400px`, `width:300pt` | 300pt |
| `width=200` | 150pt |
| `width="100%"`, `80%`, `50%`, `border=1` on a 451.3pt column | 457.3, 365.9 and 228.7pt: a share of the column and of what the table hangs out by at each end, 3pt |
| the same, with `cellpadding=0 cellspacing=0` | 452.8 and 226.4pt (100% and 50%) |
| `width=2000` | 1500pt, past the page |
| less than its cells' longest words | those |
| on a `<tr>` | nothing |

`HtmlLength.Dimension` reads the attribute by HTML's rule, a number whatever follows it, in percent where that is a `%`: Word takes no notice of `width="400px"`, which every browser reads as 400. CSS `padding` on a table is its cells', at 0.75pt a pixel and a side at a time over `cellpadding`: `cellpadding=5` with `padding-left:40px;padding-top:80px` pads by 30 and 60pt there and by 3 on the other two sides.

The widths of `<col>` and `<colgroup>` are not read, by Word either. A table with no width whose cells ask for more than the text column between them is squeezed to the column: three 200px cells at `cellspacing=20` stand 146pt apart where Word's stand 155, the table running on into the right margin by what it hangs out by at the left.

A declared width also bounds the **flexible** columns. `TableLayout.CalculateColumnWidths` shares the leftover space among zero-width columns, and that leftover is measured against the table's `PreferredWidthPoints` when it has one, not against the whole text column — otherwise a `width:400px` table with two fixed columns stretches its third to the page edge (976px against Word's 622px). A table with no declared width takes its text's width, its flexible columns included, and not the text column's: Word (over COM, 2026-12-24) sets "Alpha" in a 100px cell beside "Bravo two" at 77.25 + 50.95pt, at 77.25 + 222.75 in a 400px table and at 77.25 + 389.95 in one of 100%, where a flexible column had filled the text column before. This is the path a DOCX table takes (`TableLayout.FitColumns`; docs/word-features.md, Table Auto-fit).

**The padding rule is applied only to auto-width tables; the outdent to all (2026-11-29).** Word widens a `width:100%` table by the inset at each end so its cell text still spans the text column exactly: `html_css_alignment`'s `border=1` full-width table puts "Top aligned" on the margin and its frame 3.75pt left of it. Such a table now hangs by the inset like any other and runs as far past the right margin (`TableProperties.WidthOverhangPoints`, twice the inset), its columns shared out over the widened box, where it had stood on the margin with its text 8px right of Word's (html_table_styled +0.006, html_complex +0.001). Correcting the full-width table's cellpadding rate alone still moves every column away from Word — `html_complex` measured +0.015 AE per backend — so that half stays, and has to land with the column distribution. HTML's default padding is 0.75pt in such a table as in any other: at 1pt it stood 457.8pt wide against Word's 457.3.

### Tables in cells, lists and wrappers

A table is a table wherever it stands: in a cell, a list item, a `<center>`, a `<form>` or any other element. In a cell or a wrapper it was the text of its cells run together. Tables are read 64 deep, as `DocumentParser` reads a document's; what is in one deeper is read as lines.

Word-probed 2026-12-24, in the same host as loose text:

| what | rule |
|---|---|
| A table in a cell | among the paragraphs around it, its frame where the cell's text starts and its own text 3.6pt further in: on the page a table hangs out by that, in a cell it does not |
| The end of a cell that ends in a table | no height, the `<br>`s after the table included |
| A table in a `<blockquote>`, a list item, a `<dd>` or a `<div>` with a left margin | set in as far as the text there is, and by its own `margin-left` |
| A table in a `<center>`, or in an element whose text is centred or set right by `align` or `text-align`, a cell included | stands there itself, its own `align` first; its cells' text does not |
| `align` on a `<td>`, `<tr>` or `<tbody>` | where the text of their cells stands: the nearest first, a `text-align` over an `align`. A `<th>`'s is centred unless it says other itself. |
| The column of a cell with a table in it | as wide as that table's columns together, or the width it declares |
| The column of a cell with indented text | holds the indents with the text, a list item's with its marker's room once more: Word's column for a 16pt "a" is 13.0pt, and 67.7pt for it in a list |

The last two are the column fit's (`TableLayout.MeasureCellContentWidth`), for tables that have no grid of their own, as no HTML table has. A nested table's place in its cell is `Fragmenter.NestedTableLeft`'s, which a Word document's nested tables share.

Where Morph parts from Word: a table whose own `align` is `left` or `right` floats in Word, the text after it beside it, and here has that text below it.

### Captions

A `<caption>` was dropped. In Word it is **a row of the table**, over its others wherever among them it is written: one cell across every column, in the table's frame, without rules of its own, its text centred and set as a cell's is (Word-probed 2026-12-24). `HtmlParser.WithCaptions` makes that row, and `TableRow.IsCaption` tells the exporters to write a `<caption>` again; Markdown has none, and there it is text above the table or below it.

| what | rule |
|---|---|
| `align="bottom"` | the row stands under the others; `top`, `left` and `right` change nothing |
| `text-align`, `color`, `font-size`, `font-weight`, `line-height` | as on a cell. The table's look is its too, but for `text-align`: it is centred unless its own says other |
| `background-color` | shades its paragraph |
| An empty one | none |
| One in a table with no rows | a table of the caption alone |

Where Morph parts from Word: `caption-side`, on the caption or on the table, is followed, as in every browser (Word reads `align` alone). Two captions are a row each, in order, where Word sets the text of one over the other's. The caption of a filled table stands on the page, as in a browser, where Word leaves it a white cell in a coloured surround. In a table with a `border` the row is 1 to 1.8pt taller than Word's, which keeps no room for the cell rules it does not draw.

### What fills a table

Word-probed 2026-12-24 with red, green and blue tables, the boxes read off the XPS. The `bgcolor` attribute was not read, nor a fill on the table itself.

| what | rule |
|---|---|
| `bgcolor`, `background-color`, `background` on a table, a row or a cell | its fill, CSS over the attribute, and the nearest in front: cell, row, table |
| A **table's** fill where the cells stand apart | between them too, and round them out to the frame: `bgcolor="red" cellspacing="20"` is one red box from 59.5 to 114.7pt, the cells' boxes in it |
| A **row's** or a **cell's** | the cells' boxes alone, the page showing between them |
| `bgcolor="FF0000"`, without the `#` | the same colour |

What shows between the cells is `TableCellProperties.GapColorHex`, which only an HTML table with a fill and a spacing has. The layout puts a box of it over the whole place of each cell in its row (`PlacedTableRow.Gaps`), and the painters lay those down before any cell. A row too tall for one page is set without its spacing, and so without gaps.

Where Morph parts from Word, each time with the browsers: `#F00`, `rgb()` and the names past HTML's first sixteen are read as colours; a row group's fill (`<tbody bgcolor>`) is behind its rows; a cell that is `transparent` shows the table's fill, where Word leaves a white hole.

### The look of a table's text

What a table, a group of its rows, a row or a cell says of its text (Word-probed 2026-12-24; only a cell's own had been read):

| what | rule |
|---|---|
| `font-size`, `font-family`, `color`, weight, slant, `text-decoration`, `font`, `text-align`, `line-height`, `text-indent`, `white-space` | of all the text in the cells, loose text, `<p>`s and lists alike, the nearest over the rest: cell, row, group, table |
| A size in percent or in `em`s | of the part around, and a table's of 12pt whatever Normal's size is: 200% on a table and on its row, with 50% on a cell, is 24pt |
| Headings and `<pre>` | keep their own size, and a `<pre>` its Courier New |
| `text-indent` | of every paragraph but a list's items |
| A table in a cell | takes none of it, as no table takes anything of the elements around it |
| `<th>` | bold and centred, whatever the table and the row say. Its own style changes both, its `align` the second |

`HtmlParser.TableFlow` is what a table's cells start from, and `PartFlow` lays each part's style over it.

### Borders, fills and cell spacing

Probed against Word with one filled table per variant, measured across the header row at 150 DPI:

| table | fills | rules |
|---|---|---|
| `border=1 cellspacing=0` | touch, separated by a 1px rule | thin light rule, `(204,210,223)` over the fill |
| `border=1` (default cellspacing) | **~3px of page white between them** | grey rule per cell |
| **no `border` attribute** | ~3px of page white between them | **none at all** |

Two rules fall out. **A table with no `border` attribute is borderless** — Word draws not one rule, so `ParseTable` starts from an empty `CellBorders` rather than `CellBorders.All`, which had been drawing an outer box around every borderless table. And **cell spacing is independent of the border attribute**: the ~3px gap is there even with no borders at all, so the fills are per-cell boxes separated by the HTML default `cellspacing` of 2px.

### Borders are detached, not collapsed — the landed model (2026-08-20)

A second probe amplified the variables (`_probe_htmlborders`: `border=8`, cellspacing absent/0/12, a colored header row per table, measured at 150 DPI) and settled the full law:

- Word renders an attribute-bordered table DETACHED: every cell is its own box carrying a 1-CSS-px grey rule on **all four edges**, the fills split by a white gap of exactly the cellspacing (3 device px at the default 2, 18 at cellspacing=12), and the `border` attribute's width draws only on the table **frame** (as 3-D grey chrome; Morph draws a flat grey band at the declared width).
- `cellspacing=0` (or `border-collapse: collapse`) collapses the boxes: fills abut and the rules become shared inside edges (Word draws the two abutting cell rules, ~3 device px; Morph's single 0.75pt rule is the close form).
- **The colored-fill fear that sank the fourth landing attempt is refuted**: Word itself splits a colored header row into per-cell boxes with seams whenever the spacing is non-zero. Four attempts (2026-07-24) had been reverted — the first drew a collapsed grid (wrong model), the second and fourth measured +0.047/+0.049 AE because the autofit columns paid the spacing out of the content area and re-wrapped text, and the crops were mis-read as Word wanting one continuous colour bar.

The mapping (`ParseTable`): `CellSpacingPoints = cellspacing_px × 0.75 / 2` — the model's detached law draws every gap at 2 × spacing — applied to EVERY html table, borderless included; per-cell `Borders` of 0.75pt `B2B2B2` when detached; `InsideHorizontalBorder`/`InsideVerticalBorder` when collapsed; the frame stays on `DefaultBorders` at the attribute width. The spacing insets join the column measure (`TableLayout.ColumnContentWidthSteps` adds `CellSpacingInsets(...).Horizontal` per cell) so the gaps are not paid out of the text measure — the re-wrap that sank the earlier attempts — and the table outdent carries the outer cell's 2 × spacing inset so cell text still lands at the text margin. CSS-shorthand borders (`style="border: ..."`) keep the frame-only footing; the probe covered the attribute form. Landing measured +0.045 AE over 26 pages — the new-ink offset penalty of many thin rules — while the probe and the `html_table_cellpadding`/`html_complex` crops show the structure matching Word box for box.

## CSS box borders, padding and margins — the landed model (2026-08-24)

A first attempt (2026-07-21) was reverted for three named blockers; by the retry, the engine's
`BorderStroke` had already dissolved the first two (every line style strokes correctly, and the
`w:pBdr` reservation/grouping machinery was in place), and the third — "tune padding until box
heights match Word" — dissolved once the mapping was probed instead of guessed. The decisive probe:
**round-trip amplified CSS fixtures through Word itself** (open the `.htm` over COM, `SaveAs2` to
DOCX, read the OOXML it produces) — that yields Word's exact import mapping losslessly, where pixel
measurement had led the first attempt to invent a padding→indent rule Word does not have.

The measured mapping (amplified probes: 8/16px borders, 20/40px paddings, 60px margins, every
style token; both probe packages re-rendered through RenderHelper for the drawn geometry):

- **A paragraph border is `w:pBdr`, not a CSS box.** The text stays at the margin and each border
  outdents by `w:space + width` (probed at 8px + 40px padding: box edge at x=72 for a margin of
  150 at 150 DPI). Word never indents the text for border or padding — the first attempt's
  padding→indent mapping, judged "load-bearing" off crops, is refuted by Word's own conversion,
  which emits **no `w:ind` at all** for bordered, padded paragraphs.
- **Width:** CSS length × 0.75pt/px, capped at Word's 6pt border maximum (16px solid → `w:sz 48`,
  same as 8px), stored in whole eighth-points. `double` divides the declared width across its
  three bands (12px → `w:sz 24`: 3pt per line, stacking back to 9pt); `groove`/`ridge` divide by
  two. Style tokens: solid→`single`, dashed→`dashed`, dotted→`dotted`, double→`double`,
  groove→`threeDEngrave`, ridge→`threeDEmboss`, inset→`inset`, outset→`outset`.
- **Padding is each bordered edge's `w:space`,** in whole points (20px → 15, 5px → 4, rounded to
  nearest). Padding on a borderless edge is **dropped entirely** — Word renders a padded,
  borderless `<p>` or `<div>` as a plain unpadded band, so `html_css_margin_padding`'s "padded
  div" is a thin band in Word's own reference.
- **Margins:** horizontal → `w:ind` left/right, vertical → `w:spacing` before/after, all at
  0.75pt/px (60px → 900 twips each way). A declared vertical margin replaces the NormalWeb-style
  auto spacing outright — `margin: 0` converts to explicit `w:spacing` 0.
- **A side at a time** (2026-12-24): `border:6pt solid red;border-top:none` has no line at the top, and a cell's border
  and padding are over its table's by the side. A border with no style is none (`border:0`, `border:1px`, `border:3pt red`),
  and one of no width is `medium`: `border:solid` is 3pt, `thin` 0.75 and `thick` 4.5, black where no colour is named.
  Padding holds a paragraph's border off its text by 31pt at the most.
- **In `em`s and in percent** (2026-12-24): an `em` is 12pt in Word whatever the element's size, and here the element's
  own. A percentage is of 595.3pt, the width of an A4 page whatever the page is, at the sides of a `<p>`, a heading, a list
  and an item (`10%` is 59.5pt), and of next to nothing over and under them and at every side of a `<div>`, a
  `<blockquote>` and a table (0.5pt). Padding in percent is of 612pt, as a `text-indent` is. `auto` is the space there is
  when nothing is said, and less than 0 sets out at the sides and is 0 over and under.
- **Margin collapsing:** Word spaces adjacent paragraphs by the LARGER of the facing margins, an
  undeclared margin counting as the ~14pt auto (a `margin: 0` paragraph before an unstyled one
  still gets the full auto gap; two `margin: 0` paragraphs pack tight). The engine's
  `max(spacing-after, next spacing-before)` reproduces every case except a declared bottom
  smaller than an undeclared neighbour's auto — `HtmlParser.SpaceAfter` lifts exactly those.
- **CSS cell padding is the cell's margins at 0.75pt a pixel, and a first cell's left padding hangs
  the table** (2026-10-28, `_probe_pad`: one-row bordered tables with 40px or 80px on one side of the
  first cell). 40px of top padding dropped the text 30pt and 80px 60pt; 40px of left padding put the
  table's edge 33pt left of the margin and its text on the margin, as the table's own cellpadding
  already did. The padding had been read 1pt a pixel and the table left at the margin.
- **A block under a table takes the auto gap as its own Before.** A table leaves no spacing-after
  for the auto to collapse into, so `HtmlParser.SpaceBefore` gives an undeclared top 14pt there:
  html_complex's "3. Lists" heading had opened flush against the data table above it, where Word's
  XPS sets its line 14.0pt below (2026-10-28).
- **A bordered `<div>` renders identically to a bordered `<p>`** — Word stores it as `w:divBdr`
  in `webSettings.xml` (same units) and draws one contiguous box around all the div's paragraphs.
  `HtmlParser.ReadContainer` gives each child paragraph the box; identical border records then group
  into a single box through `SharesBorderGroupWith`. (Round-tripping through Word's own DOCX
  and Morph's OOXML parser LOSES these boxes — Morph does not read `webSettings.xml` — so the
  HTML path is the more faithful one.)
- **A cell's own CSS border is its `w:tcBorders`,** same width law (8px → `w:sz 48`, 2px gray →
  `w:sz 12` `808080`), overriding the table chrome for that cell.

Landing judged 2026-08-24: only `html_css_borders`, `html_css_margin_padding` and `html_complex`
moved. AE rose on all three (+0.003 to +0.021) — the same new-ink offset penalty the detached
border landing paid — while SSIM rose where structure dominates (`html_css_borders` 0.891 → 0.932)
and the crops match Word band-for-band: all seven bordered paragraphs within 1-4px of Word's box
extents, and `html_complex`'s Info/Warning/Error boxes at h76 x126-1148 against Word's h76-77
x123-1152 (its p2 SSIM dip is those taller boxes sitting on the pre-existing intro-wrap reflow
offset, not a defect).

**Residual, engine-level:** Morph strokes a paragraph border CENTERED on the box rectangle where
Word strokes it OUTWARD from the text-side edge (probed at 6pt: Word's rule at x135-146 against
Morph's x144-155 for a margin at 150). Half the border width of offset per side — ≤1px at the
corpus's usual 0.5-1pt, so invisible everywhere except amplified fixtures. Changing it means
re-judging every DOCX `w:pBdr` baseline; tracked in `src/todo.md`.

## Lists

An item's content is read as a page's is, and the first paragraph in it has the marker (`HtmlParser.Lists.cs`): inline
formatting, links, line breaks and pictures stay in its line, `<p>`s, headings, tables and any number of nested lists
are their own. An item had been one run of its text, and of the lists in it only the last was read.

Word-probed 2026-12-24, in the same host as loose text:

| what | rule |
|---|---|
| Text beside a marker | the host's Normal, on a **single** line whatever Normal's is |
| `<li><p>`, `<li><h3>` | the marker stands before the `<p>` or the heading, in its own look and line |
| What follows the first paragraph in an item | set in where the item's text is, without a marker: a `<p>` as one elsewhere, loose text on Normal's own line |
| Between two paragraphs with a marker, of one list and those in it | nothing, `<li><p>`s too |
| Between any other two, and at the list's ends | 14pt. An item's own vertical `margin` replaces it, a list's does nothing. |
| A list's side `margin` | is more than the 36pt its place sets it in by; `padding` does nothing |
| The marker's look | the item's, not that of the text after it: the bullet of `<li><b>a</b> b</li>` is not bold. The painters draw a marker as the first run is, so an empty run holds the item's look where the two part (`WithMarkerLook`). |
| An item with nothing in it, or that opens with a list or a table | has its marker by itself, and counts |
| What is in a list and in no item | set in as the items are, without a marker, the list in one a level down |

Where Morph parts from Word:

- The text after a table in an item goes on without a marker, where Word gives it a second bullet or number.
- The items of `<menu>` and `<dir>`, and those in no list, have the same bullets as a `<ul>`'s. Word types a bullet character before their text.

### What marks an item

A list's `type`, CSS's `list-style-type` and `list-style`, and an item's `type` and `value` (Word-probed 2026-12-24; none were read, and every numbered list counted in figures):

| what | rule |
|---|---|
| `<ol type>` `1`, `a`, `A`, `i`, `I`; `list-style-type` `decimal`, `lower-alpha`, `upper-alpha`, `lower-roman`, `upper-roman` | that way of counting, from `start` on; CSS over the attribute; any other type in figures |
| Letters past z | aa, then bb, as Word's own lists count (`Numerals`) |
| Roman numerals | stand to the left of the number's place, ending where the others start |
| `<ul type>`, `list-style-type` `disc`, `circle`, `square` | that bullet |
| A number format on a `<ul>`, a bullet on an `<ol>` | marks it that way |
| `<li value="7">` | is 7, and the next 8; `4.5` is 4, and what is no number counts for nothing |
| `<li type>` | marks that item **and those after it** |
| `<li style="list-style-type">` | marks that item alone |
| What a list hands on to those in it | `circle` and `square`, to the bulleted ones, through a numbered one and from a `<div>` too; no `disc` and no way of counting |

Where Morph parts from Word:

- `list-style-type: none` has no marker, and the item stands where its text would. Word marks it all the same, which no browser does and a navigation menu never means.
- `lower-latin` and `upper-latin` are the letters they are; Word counts them, and every way of counting it has no name for, in figures. The last Morph does too.
- A `value` of 0 or less is counted from, where Word takes no notice of it.
- An item with a `list-style-type` of its own keeps its place in the list; Word sets it at the margin.
- Names are read in any case, where Word reads no `CIRCLE`.

`reversed` is not read, by Word either. The HTML and Markdown exports keep an item's own `value` and `type`: one passed on to is written with its `value` (in Markdown it begins another list), and one that goes back, or is marked another way, begins another list.

### Bare line boxes, one block gap

Word's imported list rows measure the bare line box — 30.5px/row at 150 DPI against the line's own
~30px, so items carry NO after-spacing (a 4pt item spacing overshot to 38.5px/row) — and the pitch
runs uniform straight through every nesting level (`html_nested_lists`' six items land on one
30.5px grid, sub-list boundaries included). Only the LAST item of the outermost list block carries
the ordinary 14pt block pitch, giving the ~42px gap the references show before whatever follows
(`HtmlParser.SpaceAfter`).

## Edge whitespace sheds

Source indentation such as `<p style="…">\n    text\n</p>` renders in neither a browser nor Word,
but the literal newlines became soft breaks and each took a line box — a bordered box grew two
blank lines taller than Word's until `TrimEdgeWhitespace` dropped them. A `<br>` is no white space (Loose text).

INTERNAL whitespace collapses by CSS's own rule (`HtmlParser.CollapseWhitespace`, 2026-10-11): a run
of spaces, tabs and line ends is one space, none where the text before it already ended in one or in a
`<br>`, and `<pre>` or a `white-space: pre…` style keeps its text as typed. Source line ends had become
breaks, each its own line. The collapse was first tried 2026-07-21 and reverted, because with the
breaks gone `html_complex`'s intro set on one line where Word sets two; the cause was the text
size (11pt against Word's 12, Measured constants), and at 12pt the intro wraps where Word wraps it.

### Cell alignment and row heights (2026-11-01)

A header cell (`<th>`) centres its text unless its own `text-align` or `align` says other, as a browser's does and as Word imports it: html_table's three header cells each stood 18px left of Word's (`HtmlParser`, `Table_HeaderCellsCentreTheirText`). What its row or its table says does not move it, in Word (2026-12-24).

`_probe_valign` set one word per cell beside a six-line cell. Word keeps a cell's `vertical-align`
or `valign` (top, middle, bottom; `baseline` stands at the top), else its row's (`<tr valign>` or
`style`), else the MIDDLE — a cell that says nothing is centred, as in a browser. A table's own
`height` is ignored (`html_css_alignment`'s 100px table is as tall as its text), but a row's is not:
a height on a `<tr>` or a `<td>`, in `style` or as the attribute, is the row's least height.

`_probe_rowheight2` read it at two heights each, through a red cell fill:

| declared | 100px | 300px |
|---|---|---|
| `style="height"` | 76.3pt | 226.6pt |
| `height=` | 61.4pt | 181.4pt |

200px more is 150.3pt and 120pt more, so CSS converts at 0.75pt a pixel and the attribute at the
table attributes' 0.6. The fill is the height and 1.3pt over, at the default 2px spacing; the engine
sets a row's spacing gaps inside its height, so the parser adds two spacings' worth (four of Word's
half-spacings) to it, which puts all four fills on Word's to the pixel.

### Block children of a cell (2026-11-01)

A cell's content is read as a page's is (Loose text; `TableFlow` says what its text is set in), so that
headings, lists, quotations, preformatted text and rules in it are their own. The rules were first read off cells of
`<p>`s and `<div>`s (`_probe_cellblocks`, 24pt text, cellpadding and cellspacing 0, off the XPS). A `<div>` is a cell
paragraph like the cell's own text: the cell's Aptos, 278/240 lines and 8pt after (two `<div>`s: 42.0pt
between baselines, an 83.5pt cell). A `<p>` is a body paragraph: Times New Roman, a single line and
the 14pt auto spacing after it, except after the last, where Word's auto spacing stops at the cell's
edge (two `<p>`s: 41.67pt between baselines, a 69.1pt cell, against a 33.84pt pitch for two lines
broken by `<br>`). Morph's cells measure within 1px of all five.

Loose text or inline elements beside those blocks are a cell paragraph of their own, as a `<div>` is,
one for each run of them between blocks (`_probe_cellmixed`, the same 24pt cells). The loose text is set
in the cell's Aptos and the `<p>` beside it in Times New Roman. Between baselines:

| cell | Word | Morph |
| --- | --- | --- |
| `Xx<p>Aa</p>` | 47.76 | 47.19 |
| `<p>Aa</p>Xx` | 41.79 | 42.10 |
| `Xx<p>Aa</p>Yy` | 47.76, 41.78 | 47.19, 42.10 |
| `<b>Xx</b> Zz<div>Aa</div>` | 41.88 | 41.69 |
| `Xx<p>Aa</p><p>Bb</p>` | 47.91, 41.52 | 47.19, 41.60 |

So loose text before a `<p>` stands 6pt further from it than a `<div>` would: the `<p>`'s 14pt auto
spacing stands over the cell paragraph's 8pt after, which `HtmlParser` writes as 14pt after the loose
text.

## Measurements

### Default padding (2026-10-30)

A table that sets no padding, by attribute or CSS, takes HTML's default of **1px**, at the same 0.6pt a
side. `_probe_htmltabledefaults`, borderless two-column tables of 12pt text, row pitch off Word's XPS:

| attributes | row pitch |
|---|---|
| none | 28.02pt |
| `cellpadding="0"` | 26.62pt |
| `cellspacing="0"` | 26.42pt |
| both 0 | 25.02pt |
| `cellspacing="10"` | 32.62pt |
| `cellspacing="20"` | 38.63pt |

The default padding is the 1.4pt between the first and third rows; without it `html_table`'s rows stood
1.7pt short.

**The defaults convert at 0.75pt a pixel, the attributes at 0.6** (2026-10-31, `_probe_htmlrows`: twenty-row
borderless tables, so the pitch reads to a few hundredths off the XPS):

| attributes | row pitch | added |
|---|---|---|
| `cellpadding="0" cellspacing="0"` | 24.99pt | — |
| `cellpadding` 1 / 2 / 4 | 26.20 / 27.40 / 29.79pt | 1.21 / 2.41 / 4.80 |
| `cellspacing` 1 / 4 / 10 | 25.60 / 27.39 / 30.98pt | 0.61 / 2.40 / 6.00 |
| default padding | 26.49pt | 1.50 |
| default spacing | 26.50pt | 1.51 |
| both defaults | 27.97pt | 2.99 |

So `ParseTable` takes HTML's 1px padding and 2px spacing at 0.75 and an attribute's pixels at 0.6. At 0.6
throughout, `html_table`'s rows stood 0.5pt short. Every row of the probe now stands 0.14pt short of
Word's, the same on every variant: a residue of the cell's own line, unmodelled.

**A bordered table's cells are spaced by their own rules, not the frame** (`_probe_htmlrows2`: `border`
8 and 1 at cellspacing 4 and 12). The rows stand the two 1 CSS px cell rules and the spacing apart
whatever the frame's width (27.99pt at `border=8` with the default spacing, 33.69 at cellspacing 12,
33.68 at `border=1`), and the first row's text drops below the table's top by the frame's width once
and twice the spacing. The detached model had taken the frame's width for every cell's inset, as a DOCX
table's cells carry the frame's edges, and stood each row of a `border=8` table 11pt taller than
Word's. `TableProperties.DetachedCellRule` carries the cell's rule (`TableLayout.CellInset`), and the
cell's own rule is not charged again above its content.

### Cell paragraph spacing (2026-10-21)

A cell's own paragraph — the text written straight into a `<td>` — is set as Word's own Normal, on a
**278/240 auto line with 8pt after it** (the line read as 1.15 until 2026-11-01, below), and `cellpadding` converts at **0.6pt a pixel a side**, not the 0.75 every other pixel takes
(`HtmlParser.ParseTable`). Both were read off Word's XPS, glyph baselines and rule paths rather than ink,
which is what the two earlier attempts lacked: they added a flat after-spacing, and no flat value fitted
both `html_table` and `html_complex` because the padding was converted at the wrong rate underneath it.

`_probe_cellpad`, two-row bordered tables at `cellpadding` 0 / 10 / 20 / 40:

| cellpadding | row pitch | cell text below the table's top | second column moves |
|---|---|---|---|
| 0 | 26.52pt | — | — |
| 10 | 38.55pt | +6pt | +12pt |
| 20 | 50.52pt | +12pt | +24pt |
| 40 | 74.52pt | +24pt | +48pt |

1.2pt of row per pixel, 0.6pt a side, horizontally as well. `_probe_cellsize`, the same table at
`cellpadding=0` with different cell text — the content height between the rules against the lines it holds:

| cell | content | lines | left over |
|---|---|---|---|
| 12pt, one line | 24.84pt | 16.85pt | 8.0pt |
| 24pt, one line | 41.91pt | 33.69pt | 8.2pt |
| 36pt, one line | 58.83pt | 50.54pt | 8.3pt |
| 12pt, two lines (`<br>`) | 42.0pt | 2 × 16.85pt | 8.3pt |

The two `<br>` lines stand 16.92pt apart, 1.15 of Calibri's 14.65pt line, and what is left over is 8pt
whatever the size and the line count: space after the paragraph, not a taller line. The probe also showed
a `<td style="font-size:36pt">` setting its text at 36pt; the cell's own font styling had not reached its
runs before (only `<span>`s inside it), and does now.

**The line is 278/240, not 1.15** (2026-11-01, `_probe_cellpitch`: eight-row borderless tables, cellspacing
0, of Aptos at 12, 24 and 48pt, and of 12pt at `cellpadding` 20 and 40). The rows stand 8pt plus 1.414 of
the size apart at every size, which is Aptos's 1.2207 line at 278/240 — the line Word's own Normal
declares, as the 20 corpus documents carrying Word's current defaults do — to 0.02pt. At 1.15 every line
fell 0.75% short, which read as padding composing tight and an after-spacing that grew with the size
(the `_probe_cellsize` table above, measured that way). Morph now stands every row of the probe within
0.02pt of Word's:

| table | Word | Morph |
| --- | --- | --- |
| 12pt | 24.96 | 24.97 |
| 24pt | 41.96 | 41.94 |
| 48pt | 75.89 | 75.87 |
| 12pt, `cellpadding="20"` | 48.97 | 48.97 |
| 12pt, `cellpadding="40"` | 72.99 | 72.97 |

A full-width table takes the padding rate vertically too, and keeps its pixel-as-point horizontal padding
for the column distribution (`ParseTable`'s comment). `html_complex` (`cellpadding=8`, `width:100%`) now
stands 35.20pt a row against Word's 35.28.
