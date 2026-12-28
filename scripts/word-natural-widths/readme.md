# Word's drawn widths

`src/Morph/Fonts/NaturalWidths.txt.gz` holds, for every bundled face whose hinting moves its
advances, the pixels Word adds to (or takes from) a glyph's rounded advance when it draws the
glyph. `NaturalWidths.cs` reads it and `CanonicalParagraphMeasurer.DrawAtWordPixels` applies it.

Word 16 draws each glyph at the hinted width GDI reports for `CLEARTYPE_NATURAL_QUALITY`
(DirectWrite's GDI-natural measuring), in every compatibility mode. This was read off Word's XPS
(exported over COM) and compared with DirectWrite's widths, 2026-12-28: 78 bundled faces have glyphs
whose hinted width differs from the rounded advance at 8 to 14pt, and Word drew the hinted width for
2,923 of 2,924 of them in each of modes 12, 14 and 15. Two exceptions:

- Where the face's `gasp` table does not ask for grid fitting, or there is no such table, Word draws
  the linear advance, rounded up from 30/64 of a pixel (692 of 692 glyphs of 15 such faces).
- A run of mode 15 that the font's OpenType tables set (kerning, a ligature, a number form) is drawn
  at its linear advances.

The widths cannot be computed from the font file without running its hinting, so they are
DirectWrite's own, asked of it here.

## Regenerating

On Windows, with fontTools installed, from the repository root:

```powershell
python scripts/word-natural-widths/build.py
```

DirectWrite opens each bundled file itself, so the fonts the machine has installed do not matter. The
table is keyed by each file's `head.checkSumAdjustment`: a face that differs from the one measured
(another version, another foundry's file of the same name) is not given its widths. It covers Basic
Latin, Latin-1, Latin Extended-A and general punctuation at 6 to 100ppem, only at the sizes where the
face's `gasp` table asks for grid fitting, and never a face with no `gasp` table. The same fonts
always make the same bytes.

## Caveat: the references and today's Word

Word 16 as installed on 2026-11-29 draws a face with no `gasp` table unhinted on a 600-dpi grid
(business-plans/05's Baskerville Old Face: a 12.96pt em for 13pt, advances of 14.6 and 7.6px), and
draws agendas-minutes/01's mode-12 Century Gothic the same way. The corpus references, rendered by an
earlier build, lay both out on whole pixels, and Morph follows the references. Compare a fresh
export with the reference before taking a drawing rule from it.
