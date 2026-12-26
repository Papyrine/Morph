# Excel's digits

`src/Morph/Spreadsheet/ExcelDigits.txt` holds the widest of the digits 0-9, in whole pixels, for the
faces and sizes where it is not the face's advance rounded. Excel sizes every column by it, on its
screen (120 dpi) and on its printer (600 dpi), so one pixel out is a column 1 to 2% out at body sizes.
`ExcelDigits.cs` reads it and `ColumnUnit` applies it.

It is keyed by family and ppem, so one table serves both devices, and each line carries the digit's
advance: a face that resolves to another advance (a substitute, or a different file of the same name)
is rounded instead of being given the table's numbers.

## Regenerating

On Windows, standard library only, from the repository root:

```powershell
python -I scripts/excel-digits/build.py
```

It asks GDI, so it takes a few seconds and needs no Excel. A family that is not installed (the Office
cloud fonts) is measured from its bundled file, loaded for the script's process alone.

## Evidence

Probed 2026-11-30 (Excel 16, a 120-dpi screen, Microsoft Print to PDF), 91 families at 6 to 36pt in
half points.

- **Screen, from 12ppem (7pt):** GDI's default width is Excel's digit in all 4956 readings of the 84
  families installed. The rounded advance misses 64, and ClearType's natural width, which Word draws by
  (`NaturalWidths`), is worse than rounding. The font's own `hdmx` table is not enough: Calibri has none.
- **Screen, under 12ppem:** Excel does not measure the font. Its digit is 2, 2, 2, 2, 3, 3, 3, 4, 5, 5,
  6 and 6px at 0 to 11ppem under every family (91 at 10 and 11ppem; 6 or 7 at 2 to 9ppem; 0 and 1ppem,
  under 0.9pt, are assumed). `ExcelDigits.cs` holds these.
- **Printer:** read off the width an exported column prints at. GDI's width in 215 of 216 columns, 126
  of them where the rules disagree, and 427 of 427 for the seven cloud families. The exception, Tenorite
  25.5, is `printed` in `build.py`.

`probe.ps1` re-reads the screen's digits from Excel, given a CSV of `family,size`:

```powershell
./probe.ps1 -In families-and-sizes.csv -Out excel.csv
```

It takes a fresh workbook for every reading, since a workbook whose Normal font is changed repeatedly
reports stale values, and resumes where it stopped. Run over the whole grid it takes about four minutes
and Excel can hang on exit afterwards: check for an `EXCEL.EXE` started by it.

## What the bundled fonts do not match

Karla (the bundled static file is not the variable one Office installs), Bodoni MT Condensed (the
bundle has its italic and bold but no regular) and Roboto at three sizes measure as the face Morph
draws with, not as Excel's, which keeps the grid and the text in one face.
