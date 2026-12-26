# Morph.Blazor

Reusable Blazor WebAssembly components that convert Word `.docx`, Excel `.xlsx` and PowerPoint `.pptx`
files to **PNG**, **HTML**, **Markdown** or **plain text**, show them as they are — the way a
browser shows a PDF — or edit a Word document the way Word does, entirely in the browser. No file ever
leaves the device. **PDF** is added by a package of its own, [`Morph.Blazor.Pdf`](#pdf).

This is the converter, viewer and editor that power [morph.papyrine.org](https://morph.papyrine.org/),
packaged so any Blazor app can drop them in. The app in `src/Morph.Web` is now only a shell — header,
navigation, theme toggle and footer — around the `MorphConverter`, `MorphViewer` and `MorphEditor`
components from this package.

Every icon the components draw is [Lucide](https://lucide.dev/)'s, through
[IconifyBundle](https://github.com/Papyrine/IconifyBundle): only the icons named are compiled in, each
rendered as an inline `<svg>` in the text colour, so the package fetches no icon font or sprite. IconifyBundle
is used at build time only: the icons are embedded into this assembly, so the package brings no IconifyBundle
dependency into an app.

## Install

```
dotnet add package Morph.Blazor
```

## Set up

Three things, all in the host app:

1. Register the services:

    ```csharp
    builder.Services.AddMorph();
    ```

2. Make sure a base-addressed `HttpClient` is registered — the Blazor WebAssembly template already does
   this. The components use it to fetch the bundled fonts and samples out of this package's static web
   assets.

3. Link the stylesheet in `index.html`, **before** the host's own, so the host can override anything in it:

    ```html
    <link rel="stylesheet" href="_content/Morph.Blazor/morph.css" />
    ```

No `<script>` tag is needed: the JavaScript ships as an ES module and the components import it themselves.

Then use it:

```razor
<MorphConverter />
```

That is the whole widget — upload panel (click it, or drop a file anywhere on the converter; or one of
three bundled samples), a live page-image preview,
an output-format picker with per-format options, and a download button. On a viewport wider than 1200px
it also shows the selected format's real output beside the preview: Markdown and plain text inline, HTML
(and [PDF](#pdf), where it is added) in an iframe. A PNG save, which paints every page, offers Cancel
beside the download button while it does; a cancelled save saves nothing.

### `MorphConverter` parameters

| parameter | default | what it does |
| --- | --- | --- |
| `ShowSamples` | `true` | Offers the bundled sample document, workbook and deck. |
| `ShowResultPane` | `true` | Lets a wide viewport show converted output beside the preview. Off also stops the conversion feeding it. |
| `ResultPaneMinWidth` | `1200` | Viewport width at or above which that pane may show. Match it to the stylesheet if the breakpoint is overridden. |
| `Formats` | every format the app writes (`ConversionService.WritableFormats`) | Restricts the output formats offered. |
| `InitialTarget` | `OutputFormat.Png` | The format selected on first render. |
| `PreviewDpi` | `110` | Resolution of the on-screen preview. The PNG download uses the user's own choice. |
| `MaxFileSize` | 25 MB | Largest upload the component will read. |
| `ShowIssueLink` | `true` | Whether an unexpected failure offers a pre-filled GitHub issue against the Morph repo. |
| `Class` | — | Extra CSS classes for the root element. Any other attribute is splatted onto it too. |

## PDF

Writing PDFs takes a second package, [`Morph.Blazor.Pdf`](/src/Morph.Blazor.Pdf/readme.md), and one more call:

```
dotnet add package Morph.Blazor.Pdf
```

```csharp
builder.Services.AddMorph();
builder.Services.AddMorphPdf();
```

`MorphConverter`'s picker and `MorphEditor`'s File menu then offer PDF, and `ConversionService.ToPdf` writes
one. It is apart because PDFs are written by a native library, Krilla, which has to be linked into the app's
own `.wasm`: an app that adds it is a native build (`WasmBuildNative`), needs the `wasm-tools` workload, and
downloads about 4.7 MB more runtime (1.7 MB gzipped). This package on its own brings nothing native: an app
needs neither the workload nor a native build for it.

Up to 1.33 PDF was part of this package.
[What changes for an app that used it](/src/Morph.Blazor.Pdf/readme.md#coming-from-morphblazor-133-and-earlier).

## Selectable text

Every rendered page, in the converter's preview and in the viewer, carries a **text layer**: a transparent
copy of the page's text laid exactly over the image — the technique PDF.js uses to make a rendered page
selectable. Text can be dragged over, copied and found with the browser's own find, as in a PDF viewer.

The layer is read from the same single layout pass the image is painted from, so every run sits where it
was drawn:

- one absolutely positioned element per line, with its runs inline — the browser's find cannot match
  across two positioned elements, so a word-per-element layer would leave every phrase unfindable;
- sized in container-query units of the page, so it tracks the image at any displayed width or zoom
  without any script running on resize;
- set in the same Aptos faces the browser raster uses, with only the spaces a justified line removed
  re-spaced to their drawn gaps, so selection highlights land on the drawn glyphs;
- copied through its own `copy` handler, so every engine yields the same plain text: words re-spaced
  where the layout removed spaces, a tab between table cells (a copied worksheet row pastes back into a
  spreadsheet as cells), a line break after each paragraph and row, the footer after the body. No
  rich-text flavour is offered, which would otherwise paste invisible transparent-coloured text into an
  editor.

Warped WordArt is one figure with no line geometry, so its whole box stands in for its text.

## Viewer

```razor
<MorphViewer Source="bytes" FileName="report.docx" />
```

`MorphViewer` shows a `.docx`, `.xlsx` or `.pptx` without converting it, with the toolbar of a browser PDF
viewer — and, for a Word document, lets its comments and tracked changes be read and settled in a pane
beside it. Its text is not edited here: that is [`MorphEditor`](#editor)'s. The file
is parsed and laid out once; after that only the pages in view are painted, one at a
time, at the resolution the zoom and the screen's pixel density call for — so a long document opens fast
and stays responsive on the single-threaded WebAssembly runtime, and zooming in sharpens the page rather
than stretching it. While a file opens, its progress bar offers Cancel, which leaves nothing open. On
WebAssembly the cancel is heard between two steps of the layout; under Blazor Server, where the work has
a thread of its own, it is heard wherever the work has got to, the reading of the file included.

The viewer fills its box: give it a height (the stylesheet's default is `80vh`). Its setup is the
converter's — `AddMorph()`, a base-addressed `HttpClient` and the stylesheet.

| control | what it does |
| --- | --- |
| Sidebar | Page thumbnails; the current page is marked, and a click goes to it. |
| Find (Ctrl+F) | Match count, next/previous (Enter / Shift+Enter), match case. A phrase matches across a line break, a paragraph or a table cell — which the browser's own find cannot do over positioned text. |
| Page navigation | Previous/next, and a page (or slide) number to jump to. |
| Zoom | Out/in through PDF.js's steps; Automatic zoom (page width for portrait, page fit for landscape, never above 125%), Actual size, Page fit, Page width, 50–400%. Ctrl+wheel and a trackpad pinch zoom about the pointer. |
| Rotate | A quarter turn clockwise, pages and thumbnails together. |
| Open (Ctrl+O) | Picks a file; a file dropped anywhere on the viewer opens too. |
| Presentation mode | Fullscreen, one page at a time, fitted to the screen. Arrow keys, Space, Page Down, a click or a swipe advance; Escape leaves. Where the browser refuses fullscreen (an iPhone, an embedded frame) a full-window overlay stands in. |
| Print (Ctrl+P) | Renders every page at `PrintDpi` and hands them to the browser's print dialog, each on its own sheet at the page's size. |
| Save a copy (Ctrl+S) | Saves the file — as it was opened, or as since edited in the review pane. |
| Comments and changes | Word documents only. Opens the review pane; the badge counts the tracked changes and the comment threads not yet resolved. See [Review](#review). |

Keyboard, with focus in the viewer: ←/→ page when the page does not scroll sideways, Home/End go to the
first/last page, Ctrl+`+`/`-`/`0` zoom in/out/back to automatic (the numpad's too), Ctrl+A selects the
pages' text. Ctrl+F also works before anything has the focus. Each key is the viewer's only where it can
do something — Ctrl+S and Ctrl+P only where Save or Download, and Print, are offered, Ctrl+O only where
Open is, none of them with no file open — and otherwise the browser keeps it. In `MorphEditor` Ctrl+=
and Ctrl+Shift+= are Word's subscript and superscript, and Ctrl+0 its space before, so there the
numpad's + and 0 zoom in and back to automatic (Ctrl+- and the numpad's - zoom out).

### Pages drawn as SVG

A page is not painted on the WebAssembly runtime (`VectorPages`, the default): `SvgPainter` (in
Morph.ImageSharp, beside `ImageSharpPainter`) writes the laid-out page as SVG in points, and the browser
draws it — at any zoom, so a page is never asked for twice. Writing a page takes tens of milliseconds where
painting it took most of a second. Pagination and positions are still Morph's: every glyph carries its own
`x`, taken from the layout the PNG painter draws, and the text is set in the text layer's Aptos faces
(`Morph Text`). Rules, shading, borders, shapes, gradients and pictures are SVG elements. A picture stored
as SVG is written as the paths Morph reads it into (`SvgDrawing`), the very paths the PNG painter fills,
so the browser draws it recoloured, cropped and clipped as the PNG painter does. A picture repeated on a
page at one size is written once, by its first copy, and each copy after it is a `<use>` of that: a sheet
of 30 labels went from 835k characters to 187k. Not from `<defs>`, which WebKit holds as well as each
`<use>`'s copy, so a picture drawn once was held twice. Kept in WebKit's web process with the viewer's 24
pages drawn, a large illustration as paths costs 3–5 MB a page more than its bitmap did (the sample
repeated over 60 pages: 850 MB to 915 MB), and that sheet of labels repeated 30 times about what its
bitmaps did (926 MB to 934 MB; 1,061 MB with every copy's paths written out). Rasterising one in .NET
instead made it most of an edit: on the app's sample, whose illustration is 1,330 paths, an edit went from
240 ms to 96 ms from hand-in to page redrawn on the AOT build, and opening it from 1.6 s to 0.8 s to the
first page (2026-12-05). A raster picture the browser cannot take as it is (tiled, recoloured, a format no
browser decodes) and warped WordArt are embedded as the bitmap the PNG painter draws of them. Thumbnails and
printed pages are SVG too. A page the SVG cannot carry whole (`SvgPage.Complete`) is painted as a PNG.

The SVG stands in an `inert`, `aria-hidden` holder that draws no box (`display: contents`): its text is
the text layer's to select, copy and find, and it leaves out spaces, which draw nothing. The holder is
what makes it inert — `inert` is an HTML attribute and does nothing on an `<svg>`, where the browser's own
find bar counted every word three times (the text layer, the page and its thumbnail). Pages far from the one in view are let go like painted ones (24 kept) and
drawn again when they come near.

`?pages=png` in Morph.Web paints instead; `?pages=svg-timed` sets `MeasurePaint`. `VectorPageComparison`
(Morph.Web.Tests, explicit) compares SVG pages with painted ones over the corpus,
`SnapshotTests.Benchmark_VectorPages` times both on the real runtime, and `SnapshotTests.Benchmark_Memory`
measures the browser's memory with illustrated pages kept, as the figures above were.

## Editor

```razor
<MorphEditor />
```

`MorphEditor` is a word processor for Word documents in the image of Word: a **File** menu and a ribbon of
tabs over the pages, and a status bar under them with the page, a word count, Insert or Overtype (a press turns it over, as the Insert key does) and the zoom; only the status bar's note is announced as it changes. It is the
viewer underneath — the same pages, sidebar, find bar and review pane — with a Word document's text
edited where it stands. It takes every `MorphViewer` parameter; with nothing open it offers a new blank
document or workbook, Open, and (with `ShowSamples`) the sample document and workbook. An Excel workbook
is edited in a grid ([below](#workbooks)); a deck opens to be read.

The ribbon is laid out as Word's: the tabs on a title band with the file's name and Save, the chosen
tab open onto the ribbon under it; each tab's commands in named groups, a group's main command a large
button with its name under its icon and the rest small buttons beside it. In a narrower window the
groups give up room rather than wrap, as Word's do, measured as the window changes: first the groups that
can get smaller do — the style gallery shows fewer styles, the Clipboard's and Editing's buttons keep only
their icons — then whole groups fold into one button with their name, which opens the group under it,
those Word gives up first folding first (Editing and Styles before Font). A group whose button would be no
narrower than it is, one command alone, stays as it is. On a phone most groups are folded; a group opened
there wraps to the screen's width.

| ribbon | what it does |
| --- | --- |
| File | New blank document (Word's own, as Word makes it), Open, Save a copy, Export as PNG, HTML, Markdown or plain text (or [PDF](#pdf), where it is added), Print. A new document over edits not yet saved asks first, and so does another file opened over them — from Open, dropped on the editor, or handed in as `Source` or `Url` — which opens once the edits are saved or discarded, and not at all on Cancel. |
| Home | Undo, Redo (greyed out with nothing to undo or redo; an open paragraph counts as having its own); Paste, Cut and Copy (Paste reads the clipboard, which the browser may ask the reader for; refused, the status bar says to use Ctrl+V; in a browser with no clipboard API — an insecure page, an older browser — Paste is greyed out, on the ribbon and the right-click menu); Format Painter — pressed, it picks up the character formatting where the caret is and its paragraph's, and the text selected next on the pages takes them: the characters' in place of its own, and a paragraph's too where the selection takes the paragraph whole, as Word's painter does; pressed again, it is off; the style gallery — the styles of Word's gallery drawn as their text looks, two rows at a time with arrows to page through, and a button for every style the document offers; the font (the document's own first, then common ones) and size, each a box a name or a size can be typed into, set on Enter or on leaving it; grow and shrink font; bold, italic, underline, strikethrough, superscript, subscript (each pressed as the caret moves); Change case (Shift+F3), lower to Title to upper case in the open paragraph; font colour and highlight, each a button for the colour last chosen beside a palette; clear formatting; bullets and numbering, each a button beside its library — Word's six bullets (disc, circle, square, diamonds, arrow, check mark) and seven numberings (1. 1) I. A. a) a. i.), which a list the caret is in takes whole and other paragraphs start or join — with Restart at 1 and Continue numbering under the numbering's; decrease and increase indent; Show/Hide ¶ (Ctrl+Shift+8), Word's formatting marks over the pages — a dot for each space, an arrow for each tab, a pilcrow at each paragraph's end and ¤ at a cell's; alignment; line spacing (1 to 3) and space before and after; paragraph shading, and paragraph borders (bottom, top, left, right, none, all, outside, inside horizontal, at a width — a box round several paragraphs is the same borders on each, as Word draws it); find, and replace (Ctrl+H). The launchers at the foot of the Font and Paragraph groups open Word's dialogs: Font — the font, style, size, colour, underline style (single, words only, double, thick, dotted, dashed, wave) and effects (strikethrough, double strikethrough, superscript, subscript, small caps, all caps, hidden), with a preview; Paragraph (also the spacing menu's Line spacing options…) — alignment, left and right indents in centimetres, a first-line or hanging indent, space before and after in points, line spacing (single, 1.5, double, at least, exactly, multiple), and widow and orphan control, keep with next, keep lines together and page break before. A dialog sets only what was changed in it, and Enter presses its OK. |
| Insert | Page break; Blank page, two page breaks with the caret on the page between them; table, sized on an 8 × 10 grid (greyed out with text selected, as Word's is); picture (PNG, JPEG, GIF, BMP); link, to a web address or to one of the document's bookmarks (`#name`, which the address field offers) — text selected in a link starts from its address, and a selection over paragraphs or cells greys Link out — and Remove link; Bookmark, Word's dialog — a name for the caret's place or the text selected, the document's bookmarks listed to delete or go to; Header and Footer, which open the section's for typing (made if it has none); Page number — the page's number, or the number of pages, as a field at the caret, which the pages draw for each page they are on; Date & time, Word's dialog — a date in a format of its kinds (the culture's own short and long dates first, where the runtime has culture data), from the reader's own clock, as text or, with Update automatically (off at first, as in Word), a field that updates; greyed out with cells selected; Symbol, a palette of common symbols put in at the caret. |
| Layout | The page of the section the caret is in: margins (Word's Normal, Narrow, Moderate and Wide, or custom, in centimetres), portrait or landscape, the paper size; columns (one, two or three, a line between them or not); breaks — a page break, a column break, or a section break that starts the next section on a new page or on the same one; Paragraph — the caret's paragraph's left and right indents in centimetres and space before and after in points, each set as it is typed in; Wrap text, for the picture selected — in line with text, square, tight, top and bottom, behind text, in front of text. Custom margins keeps the twips of a side left as it was shown. Page setup and wrapping are not tracked. |
| References | Table of contents — Word's Automatic Table 1 before the caret's paragraph: a "Contents" heading, then the body's headings of levels 1 to 3, each a link to it with its page's number, worked out from the pages as they are once the table is in; Update table, which lists the headings again as they now are; Footnote and Endnote: a note at the caret, opened for typing (from the body alone, as is a table of contents); Next footnote and Previous footnote, the caret to the next or the last note's mark in the body. |
| Table | Shown while the caret is in a table, after the other tabs, as Word's Table Layout is: insert a row above or below, a column left or right; delete the row, the column or the table; merge the cells a selection spans, and split a cell into columns and rows (or a merged cell back into its cells); a column's width in centimetres (the box shows the caret's cell's, and holds what is typed to 0.1–55.87 cm), distribute the columns, AutoFit to contents, to the window or fixed; the table's borders (all, outside, inside, none, at a width) and the cells' shading. Table formatting is not tracked. |
| Review | Word count; New comment on what is selected, or at a caret on the word it is in; the comments and changes pane; Track changes; Accept all, Reject all (greyed out where changes cannot be resolved); Previous and Next, the pane opened to the change before or after the one it has active. |
| View | Thumbnails; the Ruler — Word's, over the current page: the page in centimetres counted from the left margin, the margins grey, and the paragraph's first-line, hanging, left and right indent markers, dragged in quarter-centimetre steps (Alt for none) to set its indents; zoom, with One page and Page width; page navigation; presentation mode. |

A ribbon press does not take the focus: it acts on the paragraph being typed in — what was typed is
handed in first — and the caret is back where it was afterwards, the paragraph laid out again in its new
style, list or spacing. With text selected across the pages instead, it acts on every paragraph the
selection touches.

A command that cannot be used where the reader is, is greyed out rather than taken away, as Word's are,
so the ribbon never moves under the pointer: the Table tab's commands outside a table (the tab itself is
there only inside one), Remove link outside a link, Restart at 1 and Continue numbering outside a
numbered list, Wrap text until a picture is selected, Update table until there is a table of contents,
Undo and Redo with nothing to step, Accept all and Reject all where changes cannot be resolved, a table of contents and notes outside the body, and every edit in a read-only document. A
button, its menu's items and its key are one command (`MorphEditor.Commands`), enabled by one rule, so a
key does nothing where its button is greyed out; a button's tooltip names its key, as Word's do.

What each does to the file is what Word does, probed against Word over COM: a style is Word's own
definition, added the first time it is used, and applying one clears the paragraph's own formatting and
character formatting that covers the whole of it; a list is Word's nine-level bullet or number list, in
List Paragraph, joining a list of the same kind beside it; Increase Indent goes a list level deeper, or
to the next default tab stop; a page break is a paragraph of its own between the two halves of the one
it divides; a table is Table Grid, as wide as the text, between the two halves; a link is a
`w:hyperlink` in the Hyperlink style. Each is tracked when changes are tracked, and settled in the
review pane like any other change.

### Workbooks

An Excel workbook opens in `MorphEditor` as Excel shows one rather than as pages: a toolbar, a name box
and formula bar, the grid with its column letters and row numbers, the sheets' tabs, and a status bar
with Excel's mode (Ready, Enter, Edit, Point) and the average, count and sum of what is selected. The grid
is `SheetEditor`, which can be used on its own; it draws only the cells in view, so a long sheet costs no
more than a short one.

Typing into a cell sets it when the reader moves on, read as Excel reads typing: `=` starts a formula, and
so does `-` or `+` before anything but a number (`-A1`, `-1/2`); `'` keeps text as text; `50%`, `$1,200`,
`1 1/2`, `3/14/2026` and `10:30` are numbers in the format their shape says, an amount owed (`-$1,200`) in red
and in brackets. `3/14` is a day of this year and `Jan 2024` a month, but in a cell that shows numbers
`3/14` is a fraction. In a cell that shows percentages a `%` goes in after a number as it is typed, so `5` there
is 5%, and 500% once that `%` is deleted. A formula that cannot be read is refused, and the status bar says why; pasted, it is
text, so a list with a dash before each line can be pasted. Every formula in the workbook is then worked out
again — by Morph's own formula engine, which the corpus's every formula is checked against Excel's cached
values — so what depends on the cell changes with it, and the file saved holds the new values. A function
the engine lacks keeps the value Excel last gave the cell, and the file asks Excel to work everything out
when it opens.

A formula is kept as Excel 365 keeps one typed: `=A2:A9*2` fills as many cells as it comes to, from its own
down and across, and `=SUM(LEN(A2:A9))` adds up the lengths of them all. The cells it fills show its formula
greyed in the formula bar and hold nothing themselves; anything put in one is in the formula's way, and it is
`#SPILL!` until that is cleared. `C2#` is what the formula in C2 fills. A formula from an older Excel, which
takes one value of a range, is shown with an `@` there, as Excel shows it.

A formula typed in a cell of no format takes the one Excel gives it: `=TODAY()` is a date, `=PMT(C2/12,36,C3)` is
money, and `=SUM(B2:B9)` is a percentage where `B2` is one. A cell given a format keeps it, but for a percentage, an
exponent, a fraction, a date or a time of Excel's own, which gives way to something of another kind.

| key or gesture | what it does |
| --- | --- |
| Arrows, Tab, Enter, Home, Page Up/Down | Move, as Excel's do: Ctrl+arrow to the edge of the data, Shift to extend, Enter and Tab round a selection; Ctrl+Home, Ctrl+End; Ctrl+Page Up/Down change sheet. |
| Typing, F2, a double click, the formula bar | Edit the cell: typing replaces it (Enter mode, where the arrows hand it in), F2 and the others keep it (Edit mode, where they move the caret); Alt+Enter breaks the line, F4 cycles `$` in the reference at the caret, Ctrl+Enter sets every selected cell, Escape abandons. A click or the arrows where a formula wants a reference puts it in. |
| Delete, Backspace | Clear the selection's contents; Backspace starts the cell afresh. |
| Ctrl+C, Ctrl+X, Ctrl+V | Copy and cut as tab-separated text; pasted back in the grid, cells keep their formulas — relative references moved — and formats. Text pasted from elsewhere fills cells from the selection's corner. |
| Ctrl+Z, Ctrl+Y | Undo and redo, a hundred steps. |
| Ctrl+B, I, U; Ctrl+D, Ctrl+R; Ctrl+; ; Ctrl+\` | Bold, italic, underline; fill down and right; today's date; show formulas. |
| Headers | A click selects a column or row (Shift or a drag, several); dragging an edge sizes it, a double click on a column's edge fits it. |

The toolbar sets the selection's font, size, bold, italic, underline, strikethrough, borders, fill and font
colour, vertical and horizontal alignment, wrapping and number format (with currency, percent, comma and
decimal places), and offers AutoSum, Clear (all, formats, contents) and Find. Typing into a table's header
renames its column, and the structured references that name it, as Excel does — the two must agree or Excel
repairs the file. Save, Export, Print and the drafts work on the workbook as edited.

Rows and columns are inserted and deleted from the menu of a right click, or with Ctrl++ and Ctrl+-, and
sheets are added, renamed, moved and deleted at their tabs.

Not yet: merging cells, freezing panes (a frozen pane scrolls with the rest), a chart or picture over the
cells (a chart sheet says to open it in the viewer), references joined with a comma (`(A1:A5,C1:C5)`), and a few of
Excel's functions: `GROUPBY`, `PIVOTBY`, `GETPIVOTDATA`, `FILTERXML`, `PHONETIC`, the four that begin with
`FORECAST.ETS`, and those that ask a server, such as `WEBSERVICE`. A cell with one of these keeps the value it has,
and Excel works it out when it opens the file.

### Typing

A click on a paragraph opens it for typing **where it stands on the page**: the same
text in the same face, set to the same measure, so it sits on the picture of itself. Typing happens in
the browser, at the browser's speed; nothing is converted until the reader moves on — to another
paragraph, or with Ctrl+Enter — and then the paragraph is written into the file, the file is laid out
again, and the page redrawn.

| while editing | what it does |
| --- | --- |
| A click on a paragraph | Opens it with the caret where the click was — a paragraph of a text box too, whose copy for older readers is kept the same as it. Text selected within one paragraph — a double click, a drag — opens it with that selected, so typing replaces it. |
| Typing, Backspace, Delete, paste | Edit the text. What is pasted from a web page, Google Docs or Word keeps its paragraphs and line breaks, headings, bulleted and numbered lists with their levels, alignment, links, and bold, italic, underline, strikethrough, superscript and subscript — but not its fonts, sizes or colours, which are the document's (as Word's Merge Formatting). A paragraph pasted into the middle of one joins it and takes its look; one the paste makes whole keeps its own. Plain text — Ctrl+Shift+V, or text copied off the pages — is pasted a line to a paragraph. Text typed or pasted at either end of a link is not part of the link, as in Word. |
| Enter, Shift+Enter, Tab | A new paragraph, formatted as the one it was split from; a line break; a tab. Enter at the end of a heading starts the style the heading names as its next, as Word does, and what is typed there is in that style. |
| Tab, Shift+Tab in a list | Moves the paragraph a level in or out of the list, wherever the caret is in it, as Word's keys do; no tab is typed. In the list's first paragraph they move the whole list a quarter inch in or out instead, as far as the margin. |
| Enter in an empty paragraph of a list | Ends the list: the paragraph is taken out of it, at no indent. |
| Backspace at the start of a list's paragraph, or an indented one | Takes its number or bullet off and leaves the text where it stood; then takes its indent off a step at a time, as Word does — first to where the paragraph above starts its first line, when the text lines up under that paragraph's — and only then joins it to the paragraph before. |
| Ctrl+Alt+1, 2, 3; Ctrl+K | Heading 1, 2 or 3; a link on what is selected. |
| Ctrl+L, E, R, J; Ctrl+1, 2, 5; Ctrl+Shift+L | Align left, centre, right, justify; single, double or 1.5 line spacing; bullets — as Word's keys, on the open paragraph or the paragraphs selected on the pages. |
| Ctrl+[, Ctrl+]; Ctrl+=, Ctrl+Shift+=; Ctrl+Space | Shrink and grow the font; subscript and superscript; clear formatting — on what is selected, or the word the caret is in, as the ribbon's buttons do. |
| Backspace at the start, Delete at the end | Joins the paragraph to the one before or after it. The first of the two keeps its formatting, unless it is empty. |
| A click on a picture in the line | Selects it and frames it: its corner handles size it in proportion, its side handles stretch it one way, and Reset size puts it back to the size its image was made for. Its size shows as it changes. |
| A click on a picture that floats | Selects it and frames it on the page: its right-hand corners size it in proportion from its top left, and Layout > Wrap text sets how it stands with the text. A picture behind the text is behind it for the mouse too: a click on a character over it opens the text, and only one on the picture's bare part selects it. |
| Backspace or Delete beside a picture, a page break, a field or a note's reference | Deletes it, whole, as a selection that takes one in does. A note's reference takes its note with it. The place a floating picture is anchored at is not seen in the text, so Backspace, Delete and Overtype pass over it to the character beyond, and the picture stays. |
| Copy, Cut; dragging selected text | Copy what the paragraph reads: plain text, a field as its result, and HTML with its paragraphs, alignment and emphasis. Selected text dragged to another place — in the paragraph, or anywhere else on the pages, where a dotted caret shows where it will go — is moved there, as Word moves it: dropped inside a word it lands at the word's start (or past it, near its end), a whole word moved takes a space with it and is spaced from its new neighbours, and it is left selected (undone, it is selected again where it was). Within the paragraph the fields, pictures and notes' references in it go with it so long as they keep their order among the paragraph's others. With Ctrl held it is copied. Text selected across paragraphs on the pages drags the same way, and a picture in the line is pressed and dragged by itself, clicked first or not. Text or HTML dragged in from another application goes in where it is dropped, as a paste of it would; a picture's file (PNG, JPEG, GIF, BMP) dropped on the pages is put in there, as Insert › Picture puts one in — any other file opens, as Open does. Cells selected across a table and dropped on a cell are pasted as cells from there, as Word pastes them: each into the cell as far across and down, a row too short given cells, the cells they came from left empty. Tracked, a moved paragraph is recorded as a move, anything shorter as a deletion and an insertion. |
| Dragging a floating picture | Moves it by as much; with Shift held only along the way it went furthest, and with Ctrl held it is left where it was and a copy goes where it was dragged to. |
| F8, Shift+F8 | Word's extend mode: the first F8 starts it at the caret, each after takes in more — the word, the sentence, the paragraph, the document — and Shift+F8 steps back; an arrow extends the selection, and a typed character extends it to that character's next occurrence. The status bar shows Extend selection while it is on; Escape, Delete, Backspace or a click end it. |
| On a Mac | Command takes Ctrl's place in these keys. Option+← → steps by words; Command+← → goes to the line's start or end, Command+↑ ↓ to the story's, and Command+Shift+↑ ↓ selects to the paragraph's start or end. Control is left to the system's own keys. |
| ↑ ↓ ← → at the paragraph's edge | Goes on to the paragraph that way: ↑ and ↓ to the nearest line that way, under the caret as near as can be — across the gap to the next or previous page, and past a header or footer to the body's text, the story being kept. Where there is none to go to, the paragraph left is opened again where the caret was. |
| Ctrl+Enter, Ctrl+Shift+Enter | A page break, on a paragraph of its own, or a column break, in the line, as Word's keys put them in; typing goes on after the break. |
| Escape | Hands the paragraph in and leaves it: what was typed is kept, and Ctrl+Z takes it back. With a menu or a dialog open, Escape closes that instead. While a dialog is open no other key reaches the pages behind it. |
| A right-click | Word's right-click menu, where the pointer is. What is under it is selected first, as Word selects it — a picture; text already selected, left as it is; anywhere else, the paragraph there, opened as a click opens it — and the menu offers what belongs there: Cut, Copy and Paste; Font… and Paragraph…; for a picture, Wrap text; in a numbered list, Restart at 1 and Continue numbering; in a table, Insert (a row above or below, a column to the left or right), Delete (the row, the column, the table), Merge cells and Split cells…; Link…, or Remove link in a link; New comment. What belongs but cannot be done there is greyed out, by the ribbon's own rules. Shift+right-click gives the browser's own menu, and its spelling suggestions. |
| Bold, Italic, Underline, Strikethrough (Ctrl+B / I / U) | Applies to what is selected in the open paragraph — or, with none open, to text selected across the pages. With nothing selected it applies to what is typed next. |
| Font, size, grow and shrink, colour, highlight, superscript, subscript, clear formatting | Apply to what is selected — in the open paragraph or across the pages — or, with nothing selected, to the word the caret is in, as Word's do. The paragraph opens again with the same text selected. The font and size shown are those of the text at the caret. |
| Align left, centre, right, justify | Aligns the open paragraph, or the paragraphs of the text selected on the pages. |
| Delete with text selected on the pages | Deletes it, across paragraphs if need be. The paragraphs at either end stay apart, each with its own formatting, as Word leaves them; only typing over the selection joins them. |
| Undo, Redo (Ctrl+Z / Y) | Within an open paragraph, what was typed there. Otherwise the last edit made to the file, whatever made it — typing, the ribbon, the review pane. Each button says what it would take back, as Word's do — "Undo Move", "Undo Bold", "Undo Typing \"abc\"" — where Word's name for the step is known, and plain "Undo" where it is not. |
| Track changes | Turns the document's own tracking on and off (the same setting Word's button changes). While it is on, what is typed, deleted, formatted or split is recorded as a tracked change under the reader's name, shows in the revision colour, and is listed in the review pane to accept or reject. In the open paragraph, as in Word, what is deleted stays in its place struck through, the caret going before it for Backspace and after it for Delete, and what was typed since — or inserted before under the same name — goes outright when deleted again. |

The edit is worked out from the paragraph as it reads before and after, not from the keys that were
pressed, and only what differs is changed in the file. Everything the editor does not show — bookmarks,
the anchors of comments, a run's own spelling of its properties — stays exactly as it was, and a
paragraph handed in unchanged leaves the file unchanged.

What is not text is shown as one character: a picture, a field (a date, a page number, a
cross-reference), a page break, a footnote's reference. The caret steps over it, and Backspace, Delete
or a selection deletes it whole — tracked, when tracking is on, so that rejecting the deletion puts it
back. It cannot be typed into. Text a tracked change has deleted is **left in place**, to be settled in
the review pane, and so is a field that begins in one paragraph and ends in another.

### Unsaved work

While the document has edits that have not been saved, the page asks before it is closed or reloaded,
and the file is kept as a draft in the browser's own storage (IndexedDB) a moment after each edit, or as
the page is left. After a reload, a crash or a closed tab, the editor's start page offers it back: Recover
opens it, still marked as edited; Discard lets it go. Saving a copy, or discarding the edits for a new
document, removes the draft. Each tab keeps its own draft, so a document edited in another tab never takes its place; the
start page offers the tab's own, or else the newest a closed or crashed tab left, and like the document
a draft never leaves the device. Where the browser refuses storage — a private window, blocked site data — there is
no draft, and the prompt before leaving is all there is. `KeepDrafts="false"` keeps no draft either —
`MorphWopi` sets it, since the file is the host's to keep and there is no start page to offer it on.

### What is .NET's and what is the script's

The editor is split between C# and two ES modules in `wwwroot/`, and the line between them is
deliberate. **.NET decides what happens to the file**: what a command or a key does, the rules for
when a command can be used (`MorphEditor.Commands`), layout, and reading and writing the document.
**The script takes the input and does the drawing the browser has to do**:
`morph-edit.js` is the box a paragraph is typed in, and `morph-viewer.js` the pages, zoom, scrolling,
the ruler, the ribbon's folding and the keys and selection on the pages. Each hands .NET what it
gathered by name (`OnEditKey`, `OnEditCommand`, `OnEditPaste`, …) and .NET hands back JSON.

What keeps a piece in the script:

- **Cancelling an event depends on what it is.** The box takes `beforeinput` and `keydown` before the
  browser touches the page, and whether to cancel one depends on the key and on the paragraph's model.
  Blazor's `preventDefault` is fixed in the markup, and a .NET handler runs after the browser has
  already acted, so only a listener in the script can decide it per event.
- **Typing must not cross to .NET.** WebAssembly runs .NET on the page's one thread, and every call
  costs a render. So nothing crosses while the reader types: the box keeps its own model of the
  paragraph and hands it in when the reader leaves it. For the same reason the script keeps what changes
  as the caret moves — bold's, sub- and superscript's and the alignments' pressed state, Insert > Table greyed out with text selected, Cut and Copy greyed out, Overtype and
  F8's extend mode.
- **Some browser APIs answer only inside the event.** The clipboard (`execCommand('copy')`,
  `navigator.clipboard`) works only within the press that asked for it, which is why Cut, Copy and Paste
  are the script's (`data-edit-command`); the selection (`getSelection`, `Selection.modify`) and an input
  method's composition are read and set there too.
- **Measuring belongs where the elements are.** The pages' geometry, the render queue (the script asks
  .NET for the pages it needs), the ruler's drags and the ribbon's folding — every group measured whole,
  squeezed and folded within one frame — would each be many round trips a frame through interop.

A new feature's rule goes in .NET; only the part that has to answer an event as it happens, or measure
the page, goes in the script.

## WOPI

`MorphWopi` is the editor as a [WOPI](https://learn.microsoft.com/en-us/microsoft-365/cloud-storage-partner-program/online/)
client: the component a WOPI host's file opens in, as it would open in Office for the web or Collabora
Online. It is the root component of a WebAssembly app that an ASP.NET Core application serves with
[`Morph.Wopi`](/src/Morph.Wopi/readme.md), which publishes the discovery the host reads, answers the action
URL the host posts the access token to, and carries the editor's requests to the host, signed with a proof
key.

```csharp
// the WebAssembly app's Program.cs
builder.RootComponents.Add<MorphWopi>("#app");
```

A Word document opened to edit is locked while it is open, the lock refreshed every ten minutes (a third of
WOPI's 30, unless the connection's `LockLasts` says otherwise), and Save puts it back over itself on the host;
a lock that lapsed is taken again before a save. A lock someone else took is not: once a refresh is refused
with a lock that is not the page's (a 409 naming one), the page keeps the lock no more and saves no more,
even after they let it go, as they may have saved over what it opened by then. A file the user may not
save, or that someone else has locked, opens read only, with the reason over the editor, and so do a
workbook, a deck and any file opened to view. The host's breadcrumb (`BreadcrumbBrandName`,
`BreadcrumbFolderName`) and its `CloseUrl` go in a bar over the editor; `DisablePrint` and `DisableExport`
take Print and Download away, Ctrl+P and the download Ctrl+S would make with them. Leaving the page unlocks the file.

### A host's own connection

A host the page can reach itself, without Morph.Wopi, passes an `IWopiConnection` as `Connection`, with
`Action` (`edit`, the default, or `view`). An example is a host whose own API takes the user's cookies on
the page's origin. MorphWopi then reads no launch from the page and joins no coauthoring session. It asks
the connection for the file's info and content, then locks, refreshes, saves and unlocks through it, as it
does through Morph.Wopi's proxy. A 409's `Reason` is shown over the editor, and an `HttpRequestException`'s
message is shown in place of the file.

`LockLasts` says how long the host keeps a lock that is not refreshed: WOPI's 30 minutes unless the
connection says otherwise. MorphWopi refreshes the lock every third of it, so it outlasts two refreshes that
go unanswered. A host whose lock lasts 90 seconds has it refreshed every 30.

```razor
<MorphWopi Connection="connection" Action="edit" ShowIssueLink="false" />
```

`LeaveAsync` gives the request the browser sends as the page goes away, to let the lock go. Without
`Headers` or a `Body` it is a beacon that posts `Fields` as a form. With either it is a fetch kept alive
past the page, for a host that takes a write only with a header of its own, such as a request digest, or
only in a body of its own. It is asked again each time the lock is refreshed, so anything it carries that
expires is current. A refresh that finds the lock lost drops it, so the page going, or MorphWopi being
disposed, never lets go of a lock that is someone else's now.

`Body` is posted exactly as given, as UTF-8, and its `Content-Type` is the one in `Headers` (without one,
the browser sends `text/plain;charset=UTF-8`). A request posts a form or a body, never both: setting
`Body` on a `WopiLeave` with `Fields`, or `Fields` on one with a `Body`, throws an
`InvalidOperationException`. A browser sends at most 64 KiB in the bodies of requests kept alive past the
page. A SOAP request is the case it is for, such as the MS-FSSHTTP `ExitCoauthoring` that lets
SharePoint's coauthoring lock go, framed as MTOM:

```cs
public Task<WopiLeave?> LeaveAsync(string id, Cancel cancel = default)
{
    var boundary = $"urn:uuid:{Guid.NewGuid()}";
    var body = $"""

        --{boundary}
        Content-ID: <http://tempuri.org/xml/0>
        Content-Transfer-Encoding: 8bit
        Content-Type: application/xop+xml;charset=utf-8;type="text/xml; charset=utf-8"

        {ExitCoauthoringEnvelope(id)}
        --{boundary}--

        """.ReplaceLineEndings("\r\n");
    return Task.FromResult<WopiLeave?>(
        new($"{web}/_vti_bin/cellstorage.svc/CellStorageService")
        {
            Body = body,
            Headers = new Dictionary<string, string>
            {
                ["Content-Type"] = $"multipart/related; type=\"application/xop+xml\"; boundary=\"{boundary}\"; start=\"<http://tempuri.org/xml/0>\"; start-info=\"text/xml; charset=utf-8\"",
                ["SOAPAction"] = "\"http://schemas.microsoft.com/sharepoint/soap/ICellStorages/ExecuteCellStorageRequest\""
            }
        });
}
```

## Review

A Word document's **comments** and **tracked changes** open in a pane beside the pages, one card each, in
the order they occur in the document. The page itself shows what Word prints: an insertion underlined and
a deletion struck through in the revision colour, with a change bar in the margin. While the pane is open
the text each unresolved comment is attached to is highlighted on the page.

| in the pane | what it does |
| --- | --- |
| A card | Choosing one scrolls to its text and highlights it. Clicking revised or commented text on a page chooses its card. A formatting change says what it changed, in the words Word's balloon uses: "Font: Bold, Font color: Red", "Centered, Space After: 12 pt". |
| Accept / Reject | Settles one tracked change and moves to the next. A change is everything Word recorded for one edit: an insertion running across a bold word and into the next paragraph is three elements and a paragraph mark in the file, and one card here. |
| Accept all / Reject all | Settles every tracked change, the ones in headers, footers, notes and styles included, and with them those in the numbering and in comments, which Word settles too though neither it nor the pane lists them. |
| New comment | Attaches a comment to the text selected on the pages. The selection can start and end anywhere, and run across paragraphs and pages. |
| Reply, Resolve / Reopen | Adds to a thread, or marks it resolved — a resolved thread stays listed, dimmed, and is no longer highlighted. |
| Edit, Delete | Rewords or removes a comment. Deleting the comment that started a thread removes its replies with it. |
| Undo / Redo | Steps back and forward through the edits made since the file was opened. |
| Show | Lists comments, changes, or both. |

Every edit is made to the file itself and the result laid out again, so the pages always show exactly
what Download will save; `OnDocumentChanged` hands the host the same bytes after each edit. Comments are
written the way Word writes them — range marks in the document, `comments.xml`, and the thread and
resolved state in `commentsExtended.xml` — so an edited file opens in Word with its threads intact.

A comment is dated by the **reader's** clock, which the viewer asks the browser for. .NET's own would be
the server's under Blazor Server, and UTC in a WebAssembly app built without time zone data — and Word
reads a comment's date at face value, so one dated in UTC shows there as made hours ago. The UTC time is
written beside it (`commentsExtensible.xml`), as Word does.

What is recognised as a tracked change: inserted, deleted and moved text (paragraph marks included) and
content controls; character, paragraph, list, style, table and page-setup formatting changes; inserted and
deleted table rows and cells, and merged cells. Rejecting a formatting change puts back the formatting it replaced.

Limits worth knowing:

- Text is edited where the pages show it — the body's paragraphs, table cells and text boxes, and
  the headers, footers and footnotes, which a click on them opens as it opens the body. Comments go on
  the body's text, and the word count is the body's. A header's or footer's look is set as the body's
  is; a first-page or even-page header that a document has of its own is edited where the pages show
  it, and the editor makes only the one every page shows.
- Pictures, tables, page breaks and links are put in from the ribbon; a picture, a field or a note
  already there can be deleted but not typed into. A workbook or a deck is not edited.
- A picture that floats is sized from its top left and is not moved; one in a header or footer, in a
  rotated group, or an SVG without a raster copy, is not selected on the page. A picture made to float
  stands at the column's left, level with its paragraph — Word leaves it where it stood in the line —
  and Tight wraps round its box, where Word wraps a little inside it.
- A table of contents numbers its pages by their place in the document, from 1: a section that starts
  its numbering afresh is not followed. What is typed into a table of contents is lost when it is
  updated, as in Word.
- The menus are not walked with the arrow keys: a line is chosen with the pointer, and Escape or a
  press anywhere else closes a menu.
- A pasted table's rows are pasted as paragraphs, their cells a tab apart, and a pasted picture is
  left out.
- An underline style other than single or double, and double strikethrough, are written to the file as
  Word writes them, but the pages draw them as a single underline and no strikethrough.
- The ruler leaves out its indent markers in a table, whose ruler in Word is the cell's, and shows no tab
  stops.
- A font chosen is written to the file and shown in the ribbon, but the pages here are drawn in the
  bundled Aptos faces whatever the font (see [Fonts](#fonts)); Word draws it in the font itself.
- Ctrl+Shift+Enter in a table is greyed out: Word splits the table at the row there.
- Replace replaces text within a paragraph: a match running from one paragraph into the next, or across a
  picture or a field, is left as it is.
- The editor is set in the face the page was drawn in, to the width the page set it, so its lines break
  where the page's do. Justified text is set ragged while it is open, and text turned on its side is not
  opened in place.
- A document's own protection is honoured: one restricted to comments accepts comments and leaves its
  text and its tracked changes alone, one that has every change tracked has them tracked, and a
  read-only one lists everything and changes nothing. `ReadOnly` does the same for any document.
- An ISO 29500 *Strict* document is listed but not edited: saving it would change its conformance class.
- Comments are anchored in the document body. A tracked change in a header, a footer or a note is listed
  and can be settled, but has no place on a page to scroll to.
- Moved text is drawn as a deletion where it was and an insertion where it went, not in Word's own green.

## `MorphViewer` and `MorphEditor` parameters

`MorphEditor` takes every one of these.

| parameter | default | what it does |
| --- | --- | --- |
| `Source` | — | The file's bytes. Changing the reference opens the new file. |
| `FileName` | — | Required with `Source`: its extension says which format the bytes are, and it names the download. |
| `Url` | — | A file to fetch and show when `Source` is not set, through the injected `HttpClient`. |
| `ShowOpenFile` | `true` | Offers Open, and opens a dropped file. |
| `ShowSamples` | `false` | Offers the bundled sample document, workbook and deck while nothing is open. |
| `ShowDownload` | `true` | Offers Download. |
| `ShowPrint` | `true` | Offers Print. |
| `ShowReview` | `true` | Offers the review pane for a Word document. |
| `OpenReview` | `false` | Opens the review pane with a document that has comments or tracked changes. |
| `ReadOnly` | `false` | Shows the document, its comments and its tracked changes without offering to change any of them — in the editor, its text too. |
| `Author` | — | The name new comments and tracked changes are signed with. Left unset, the reader is asked for one, and is "Guest" until they give it. |
| `OnDocumentChanged` | — | Called with the file's bytes after every edit, undo and redo — in the viewer's review pane, or anywhere in the editor. Handing them back as `Source` does not reopen the file. |
| `OnTypingChanged` | — | `MorphEditor` only in practice: called with `true` when the paragraph open for typing comes to hold typing of its own — not in the file, and not in `OnDocumentChanged`'s bytes, until the paragraph is handed in — and with `false` when it stops. Only then, never per keystroke. A host's "saved" mark is not true while it is; `MorphWopi` hides its "Saved" for it. |
| `OnSave` | — | Saves the file where it came from. Given one, Save and Ctrl+S hand it the file instead of downloading it; the file counts as saved once it returns, and what it throws is shown, the file still edited. Download then saves a copy. |
| `ShowNew` | `true` | `MorphEditor` only: offers a new blank document or workbook, in the File menu and while nothing is open. Turn it off where `OnSave` saves one file in place, so a new document cannot be saved over it. |
| `KeepDrafts` | `true` | `MorphEditor` only: keeps a draft of a document with edits not saved in the browser's storage, for the start page to offer back. Off, the page still asks before it is left; `MorphWopi` turns it off. |
| `Culture` | — | `MorphEditor` only: the culture dates are spelt in — the Date and Time dialog's first formats, and its month and day names. Left unset, `CultureInfo.CurrentCulture`, or the reader's browser's dates on a runtime with no culture data (`InvariantGlobalization`). `InvariantCulture` offers Word's list alone. |
| `InitialZoom` | `ViewerZoom.Auto` | The zoom a file opens at: `Auto`, `PageFit`, `PageWidth` or `ActualSize`. |
| `InitialPage` | `1` | The page (or slide) a file opens at. |
| `PrintDpi` | `150` | Print resolution, lowered automatically for a very long document. |
| `MaxRenderDpi` | `288` | The sharpest a zoomed page renders; a page too large for its pixel budget renders lower still. |
| `MaxFileSize` | 25 MB | Largest file the viewer will read. |
| `ShowIssueLink` | `true` | Whether an unexpected failure offers a pre-filled GitHub issue against the Morph repo. |
| `VectorPages` | `true` | Draws pages as SVG the browser rasterises rather than painting PNGs. See [Pages drawn as SVG](#pages-drawn-as-svg). |
| `MeasurePaint` | `false` | With `VectorPages`: also paints each page as a PNG, unseen, and logs both times to the console. |
| `Class` | — | Extra CSS classes for the root element. Any other attribute is splatted onto it too. |

Print is vector text, the pages' SVG; with `VectorPages` off, a raster at `PrintDpi`. A document mixing page sizes prints each at its
own size where the browser supports named pages (Chromium, Firefox); elsewhere every sheet takes the first
page's size.

## Theming

The components declare no colours of their own. Every rule reads a `--morph-*` custom property with a
literal fallback, so they look right with no configuration — and a host that sets those properties always
wins, whatever the stylesheet link order:

| property | what it colours | default |
| --- | --- | --- |
| `--morph-primary` | headings, focus accents, the download button | `#2b579a` |
| `--morph-surface` | raised panels (upload area, option and convert panels) | `#ffffff` |
| `--morph-background` | recessed areas (preview well, select backgrounds) | `#f8f9fa` |
| `--morph-text` | body text | `#333` |
| `--morph-muted` | secondary text (captions, notes, progress labels) | `#6c757d` |
| `--morph-border` | every border and divider | `#dee2e6` |
| `--morph-band` | the editor's title band, which carries its tabs and the file's name | `--morph-primary`, darkened |
| `--morph-on-band` | text and icons on the band | `#ffffff` |
| `--morph-selection` | selected text on a rendered page | `rgb(0 96 223 / 0.3)` |
| `--morph-find` | the viewer's find matches | `rgb(255 200 0 / 0.45)` |
| `--morph-find-current` | the viewer's current find match | `rgb(255 110 0 / 0.55)` |
| `--morph-comment` | the text a comment is attached to, on the page | `rgb(255 214 102 / 0.4)` |
| `--morph-review-current` | the text of the comment or change chosen in the review pane | `rgb(124 92 255 / 0.35)` |
| `--morph-comment-accent` | the edge of a comment's card, and of the text it quotes | `#d9a400` |
| `--morph-change-accent` | the edge of a tracked change's card, and its text | `#d13438` |

To follow a palette the host already has, map them once — including through a light/dark switch, since both
blocks land on the same element:

```css
:root {
    --morph-primary: var(--primary-color);
    --morph-surface: var(--surface-color);
}
```

## Building a custom UI

`MorphConverter` is the batteries-included option, not the only one. Everything under it is public:

- **`ConversionService`** — the conversion itself, over `byte[]` in and `byte[]` out:
  `RenderPngPages`, `ToHtml`, `ToMarkdown`, `ToText`, and `BuildDownload` (which picks the right
  extension and MIME type, zipping a multi-page PNG render), and `ToPdf` once [PDF](#pdf) is added.
  `WritableFormats` lists what the app writes. Also `Detect`, to identify an upload by
  extension — the browser's reported MIME type is unreliable for Office files.
- **`ConversionService.RenderPages`** — every page for display from one layout pass: the full-page PNG,
  the page size and its `PageTextLayer`. `PageTextLayer.Text` is the page's text as copying it yields.
- **`FontStore.EnsureAsync(http)`** — materialises the bundled fonts and returns the directory to hand
  the renderers. Idempotent, so call it early to take the download off the render's critical path.
- **`DocumentPreview`**, **`FormatSelector`**, **`ExportOptionsPanel`**, **`ConversionProgress`**,
  **`ErrorPanel`** — the individual pieces, each usable on its own. `DocumentPreview.TextLayers` takes the
  pages' layers alongside their image URLs and makes the preview selectable.
- **`MorphInterop`** — the browser bridge: file downloads, blob URLs for an iframe, viewport width, and
  `RenderTextLayerAsync`, which builds a page's text layer into an overlay of a custom page view.

Rendering is CPU-bound and the WebAssembly runtime is single-threaded, so wrap a conversion in
`Task.Run` — it yields once, which lets a busy state paint before the compute begins.

Each conversion takes a `Cancel` as well, which the reading of the file hears as much as the rendering.
On the browser's one thread nothing can ask for a cancel while a conversion holds the thread, so there
it is heard where the work hands the thread back; under Blazor Server, where the work has a thread of
its own, it is heard wherever the work has got to.

## Fonts

Rendering needs real font files, and a browser has none of its own. The four **Aptos** faces (400/700,
upright and italic) ship as static web assets, are fetched once, and are written into the WASM in-memory
filesystem; that directory is handed to every converter, with every unresolved family
mapped to Aptos. So any file renders — its own fonts (Calibri, Times New Roman, "Aptos Light", …)
**substituted with Aptos**. Layout and structure are preserved; exact glyph shapes are not. Shipping the
real Microsoft fonts isn't an option.

Why a directory rather than the fonts embedded in `Morph.dll`: the renderers, given no directory,
walk an OS-font fallback chain that throws in the browser the moment a document names a weight the
embedded set doesn't include. A pinned directory sidesteps that. The text exports (HTML, Markdown, plain
text) rasterise nothing but take the directory too: Excel's column-width unit is the widest digit of the
workbook's body font, so a sheet's `td` widths come out of whichever face resolves — left to the OS the
same workbook exports different columns on every machine.

To take the ~940KB off the first render's critical path, preload them during the WASM boot:

```html
<link rel="preload" href="_content/Morph.Blazor/fonts/Aptos_400.ttf" as="fetch" crossorigin />
```

`crossorigin` matters: without it the browser won't reuse the preload and downloads each font twice.
`FontStore.AssetPaths` lists all four.

## Trimming

Nothing to configure: `PublishTrimmed=true` trims Morph and everything it brings, OfficeOpenXml,
AngleSharp and ImageSharp included, since all of them declare themselves trimmable.

## AOT

An app can publish with `RunAOTCompilation=true` (the `wasm-tools` workload installed, and trimming on, as
a Blazor WebAssembly publish has by default). The same targets then supply the two workarounds it needs:

 * SixLabors.Fonts' `UnmanagedCallConv` attributes are trimmed away
   (`Morph.Blazor.AotLinkAttributes.xml`), since Mono's WebAssembly AOT compiler (10.0.13, and 11.0 RC2)
   crashes decoding them ([dotnet/runtime#136351](https://github.com/dotnet/runtime/issues/136351)). It uses
   an internal SDK setting; if that stops working, the publish fails with a build error rather than the app
   at runtime.
 * The app starts with `MONO_INTERPRETER_OPTIONS=-precise` (a `WasmEnvironmentVariable`), since a garbage
   collection could otherwise freeze the page for good while a file is opened
   ([dotnet/runtime#134743](https://github.com/dotnet/runtime/issues/134743)). An app that sets
   `MONO_INTERPRETER_OPTIONS` itself has to keep `-precise` in it.

With `RunAOTCompilation` in the project file, every build needs the workload, not only a publish: the tests'
too. It has to be in the SDK that builds. An SDK that a CI step installs into a folder of its own has
none, whatever the machine's own .NET has, and the build fails with NETSDK1147. That covers Azure
Pipelines' `UseDotNet`, which installs into the agent's tool cache, and `actions/setup-dotnet` with
`DOTNET_INSTALL_DIR`. Install the workload after that step, as `.github/workflows/deploy-blazor.yml` does.

What it is worth: on morph.papyrine.org an edit to an 18-page document is back in 0.53 s rather than
2.5 s. It costs a bigger download, a 15–25 minute publish, and a `dotnet.native.wasm` that changes with
every change to the code.

The same targets also decide what AOT leaves interpreted. Compiled whole, `dotnet.native.wasm` was 113 MB
(28 MB gzip), and WebKit could not boot it on an iPhone. So the conversion libraries stay interpreted, except
SixLabors.Fonts. That gives 51.5 MB (15.9 MB gzip). OfficeOpenXml's element tree was compiled too while it was
an assembly of its own (DocumentFormat.OpenXml.Framework), which made an 18-page document's edits as fast as
compiling everything; they have not been measured since. Interpreted code is
slower where it is hot: calls between compiled and interpreted code make ImageSharp 2.7x slower than an
interpreted build. A picture stored as SVG no longer goes through it on an SVG page (see
[Pages drawn as SVG](#pages-drawn-as-svg)); a recoloured or tiled raster picture still does. The list and
its measurements are in `build/Morph.Blazor.targets`; see also `src/Morph.Web/readme.md`.

That size is the compiled code, and the SDK's size settings barely move it. Measured on an editing app's
publish (Release, which already compiles with `-Oz`), `-p:EmccLinkOptimizationFlag=-Oz
-p:WasmBitcodeCompileOptimizationFlag=-Oz` saved 8.5 KB of the 41 MB, and `TrimMode=full` saved 0.95 MB.
Those measurements were taken while the conversion libraries were still rooted whole; trimming them since
took the `.wasm` from 45.6 MB to 43.7 MB.

Serve `.wasm` compressed. Chromium's HTTP cache won't keep an entry the size of the uncompressed runtime.
From a host that sends `.wasm` as it is, as IIS does unless `application/wasm` is among its compression
types, the browser downloads all 41 MB on every visit, even though the runtime's fingerprinted URL hasn't
changed. Compressed, the browser stores it as it arrives: 12.6 MB gzip, 8.1 MB brotli. The limit is a
share of each browser's cache size, so it varies by machine. GitHub Pages serves gzip, so morph.papyrine.org
isn't affected. Where the host can't compress, keep the runtime in Cache Storage instead. Start Blazor
with `autostart="false"` and return the runtime from `loadBootResource` for `dotnetwasm`;
[dotnet/runtime#138636](https://github.com/dotnet/runtime/issues/138636) has the script, and
[BlazorBoot](https://github.com/SimonCropp/BlazorBoot), which starts `Morph.Web`, does it by itself for a
runtime of 25 MiB or more. (.NET 10 removed the cache the runtime used to keep there.)

## Backends

The package uses **ImageSharp** for PNG, pure-managed so it runs in WebAssembly with nothing native.
`Morph.Skia` is deliberately avoided: SkiaSharp needs a native `browser-wasm` build that its NuGet packages
don't ship. PDF is written by **Krilla**, which is native and does ship a `browser-wasm` build, but one each
app has to link into its own `.wasm`; hence [a package of its own](#pdf).

The viewer and the text layer read Morph's laid-out pages directly — `Morph` and `Morph.ImageSharp` grant
this package their internals — so it has to be used with the `Morph` packages of the same version. They
are released together from one repository at one version number.
