# content_controls_form

A real-world two-page form built from content controls, sent in with a bug report against a Word to
HTML export: the HTML's paragraph spacing, its field fonts (sans-serif in place of the document's),
its labels (neither bold nor coloured), one table row's fields (out of line) and a table column (out
of line) all differed from Word.

80 content controls: 78 in the body and two in the header.

| | count |
| --- | --- |
| rich text | 46 (two in the header) |
| date picker | 15 |
| combo box | 12 |
| drop-down list | 7 |
| block, in the body | 12 |
| inline, in a paragraph | 36 (two in the header) |
| around a table row | 7 |
| around a table cell | 21 |
| directly in another's content | 4 |
| showing their placeholder | 12 |

61 are `sdtLocked`, 12 `sdtContentLocked` and one `contentLocked`.

* Page 1 is Times New Roman label/value paragraphs, the labels in bold character styles, each field
  its own block content control. Neighbouring fields share a style with `w:contextualSpacing`, so
  Word drops the spacing between them.
* Page 2 is one table of shaded clearance blocks in Calibri: content controls around whole rows and
  single cells, coloured labels from character styles, and placeholders drawn in their grey
  Placeholder Text style.
* The glossary part holds only Word's default placeholder building blocks.

The document's custom properties, SharePoint `customXml` parts, author, last editor and company were
stripped before it was added. Nothing Word lays out was changed.

| Expected (Word) | Skia | ImageSharp |
| --- | --- | --- |
| **Page 1**&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp; | **Page 1. ErrorMetric: 0.0800 · SSIM: 0.8526** | **Page 1. ErrorMetric: 0.0800 · SSIM: 0.8534** |
| <img src="expected_0001.png" width="500"> | <img src="skia_result%23page_0001.verified.png" width="500"> | <img src="imagesharp_result%23page_0001.verified.png" width="500"> |
| **Page 2**&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp; | **Page 2. ErrorMetric: 0.1303 · SSIM: 0.8042** | **Page 2. ErrorMetric: 0.1319 · SSIM: 0.8048** |
| <img src="expected_0002.png" width="500"> | <img src="skia_result%23page_0002.verified.png" width="500"> | <img src="imagesharp_result%23page_0002.verified.png" width="500"> |
