# line_joins

Pins how an outline goes round its corners: `a:round`, `a:bevel`, `a:miter`, and what a line that names none of
them does.

Floating drawings of 64 x 42pt, 104pt apart across and 76pt down, under 12pt lines so that the three joins stand
5pt and more apart at a corner. The theme's three line styles were changed to name no join, `a:bevel` and
`a:miter lim="800000"`.

| row | left to right |
| --- | --- |
| 1 | a rectangle's own join: none, round, bevel, miter; none over line style 2 (bevel) |
| 2 | none over style 0, 1 (no join) and 3 (miter); round over style 2; bevel over style 3 |
| 3 | `star5` with none, round and bevel (6pt lines); `triangle` with none and miter |
| 4 | text boxes with none, bevel and miter; `bentConnector3` with none and miter |
| 5 | pictures with none, bevel and miter; pictures cut to a triangle with none and bevel |
| 6 | `sysDash` lines with none, bevel and miter; a dashed straight connector; `hexagon` with none |
| 7 | in a line of text: rectangles with none, bevel and miter; a picture with none |
| 8 | `w14:textOutline` with none, round, bevel and miter |
| 9 | charts whose bars and plot area have none, bevel and miter |

What Word draws:

- A line's own join comes first, then that of the theme line its `a:lnRef` names, and a line with neither is round.
- `star5` is one of 31 presets whose corners run to a point where another shape's would be round, even under
  `a:round`. A bevel is a bevel on these too. `StrokeJoinReader` lists them.
- The line round letters is the exception to the default: naming none, it is bevelled.
- The line round a picture lies outside it. Its corners are those of the picture's edge moved out by half the line's
  width, so a round one has half the line's width for its radius and not the whole of it. The same goes for a
  picture cut to an outline (`CutPictureLine`).
- No corner here is sharper than its mitre's limit. Past it PowerPoint draws a bevel, and so does Morph, while the
  XPS these references are made from squares the point off where the limit is reached.

The picture in row 7 is cut off at the top of its line in Word, which is `src/todo.md` #50 and no matter of joins.

| Expected (Word) | Skia | ImageSharp |
| --- | --- | --- |
| **Page 1**&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp; | **Page 1. ErrorMetric: 0.0360 · SSIM: 0.9823** | **Page 1. ErrorMetric: 0.0375 · SSIM: 0.9823** |
| <img src="expected_0001.png" width="500"> | <img src="skia_result%23page_0001.verified.png" width="500"> | <img src="imagesharp_result%23page_0001.verified.png" width="500"> |
