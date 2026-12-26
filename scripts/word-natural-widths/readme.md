# Word's mode-15 drawn widths

`src/Morph/Fonts/NaturalWidths.txt.gz` holds, for every bundled face whose hinting moves its
advances, the pixels Word adds to (or takes from) a glyph's rounded advance when it draws in
compatibility mode 15. `NaturalWidths.cs` reads it and `CanonicalParagraphMeasurer.DrawAtWordPixels`
applies it.

Word 16 in mode 15 draws each glyph at the hinted width GDI reports for
`CLEARTYPE_NATURAL_QUALITY` (DirectWrite's GDI-natural measuring). Read off Word's XPS (exported
over COM) against GDI's widths (asked over ctypes), 2026-11-29: of the glyphs where that width and
the linear advance rounded to the pixel differ, Word drew the hinted width 91 of 91 times in
agendas-minutes/08 and 92 of 109 in resumes/13. Mode 12 keeps the rounded advance. The widths
cannot be computed from the font file without running its hinting, so they are GDI's own, asked
of it here.

## Regenerating

On Windows, with fontTools installed, from the repository root:

```powershell
python scripts/word-natural-widths/build.py
```

It takes about two minutes. Only faces installed on the machine **as the same file** are measured:
the table is keyed by each file's `head.checkSumAdjustment`, and GDI reads the installed copy, so a
bundled face that differs from the installed one (another version, the bundled Times New Roman and
Segoe UI here) is skipped rather than given another file's widths. It covers Basic Latin, Latin-1,
Latin Extended-A and general punctuation at 6 to 100ppem, only at the sizes where the face's `gasp`
table asks for grid fitting, and never a face with no `gasp` table.

## Caveat: the references and today's Word

Word 16 as installed on 2026-11-29 draws a face with no `gasp` table unhinted on a 600-dpi grid
(business-plans/05's Baskerville Old Face: a 12.96pt em for 13pt, advances of 14.6 and 7.6px), and
draws agendas-minutes/01's mode-12 Century Gothic the same way. The corpus references, rendered by an
earlier build, lay both out on whole pixels, and Morph follows the references. Compare a fresh
export with the reference before taking a drawing rule from it.
