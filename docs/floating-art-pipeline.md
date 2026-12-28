# Floating-art pipeline

How Morph parses and renders anchored/floating DrawingML art — shapes, pictures, text boxes and
WordArt inside `wp:anchor` drawings, including `wpg:wgp` groups. This domain produced the largest
share of fidelity findings in the 2026-07 full-corpus audit, and the rules below were each forced
by corpus evidence; the **decision log** at the end records approaches that were attempted,
measured and reverted, so they are not re-attempted from scratch.

Rendered output is compared against Word's own renders (see `fidelity-audit.md`). "SP" below is
`ShapeParser`; "the walk" is `DocumentParser.ParseAllShapesFromDrawing` and its helpers.

## Parse paths

A floating drawing reaches the model through up to three sweeps, all launched from
`ParseParagraph`'s group branch when a run contains an anchored drawing:

1. **ShapeParser (`ParseBackgroundShapes`)** — behind-text anchors only. Emits
   `FloatingShapeElement`s (solid, gradient or image fills) using FLAT scaling: each child's raw
   EMU coordinates are mapped through the root group's `chOff`/`chExt` → anchor-extent transform
   only. Nested `grpSp` transforms are ignored, which is correct precisely when nesting is
   identity (`chOff==off`, `chExt==ext`, no rotation) — Word's most common authoring pattern,
   where child coordinates already live in the root space.
2. **`ParseDrawingElements`** — pictures (`pic:pic`). Emits `FloatingImageElement`s (or inline
   `ImageElement`s when there is no anchor). Nested transforms compose through
   `AccumulatedTransform.Of` (below).
3. **The walk (`ParseAllShapesFromDrawing`)** — per `wps:wsp`: a text box
   (`ParseTextBoxFromShape`), else — when the txbx is absent or text-free — a
   fill shape (`ParseSolidFillShape`) or a line connector (`ParseLineShape`). Uses the same
   composed nested transform as the picture path. `ParseSolidFillShape` also parses blip-filled
   (image-textured) shapes into `FloatingShapeElement.ImageData`; the renderers clip the picture
   to the shape's geometry (ellipse preset / custom contours), and the group-frame clip exempts
   image fills the same way it exempts pictures.

The group branch is entered when SP emitted something, the drawing holds a `wpg:wgp`, or the
anchored drawing contains a blip-filled, solid text-free, or LINE-CONNECTOR text-free wsp
(`hasAnchoredFillShape`) — the last route exists because a FRONT-of-text anchored standalone
shape reaches neither SP (behindDoc-only) nor the pic-based image path (newsletters/08's cover
photo is a front-anchored blip-filled freeform; resumes/10's accent circle a front-anchored
solid custGeom; cards/01's fold/cut guides are front-anchored zero-extent line connectors in
the HEADERS, invisible until `IsLineShape` wsps qualified for the route). Text-carrying
solid shapes stay on the ParseTextBox path. At render, front-of-text `FloatingShapeElement`s
draw over the content painted so far, at flow order, whatever their fill — the front-SOLID
corpus experiment ran 2026-07-19 at net −0.46 (letters/11's logo + tile strip, brochures/06's
olive quote box, newsletters/12's purple dash overlay, menus/02's dark burst, resumes/10's
circles), with two co-requisites: front shapes take the same `AdvanceToBackgroundsTargetPage`
page-advance as behind ones (a front shape anchored to a continuous-section paragraph that
overflows must follow its content to the next page), and the empty-anchor-paragraph rule counts
ANY `FloatingShapeElement`, not only behind-text ones — otherwise routing a front shape through
the group branch swallowed its anchor paragraph's line and shifted the whole flow.

Cell-anchored floats additionally detach into `TableCell.Floats` and are placed when the layout
builds the cell's row (see "Cell-attached floats").

## Authority: which sweep owns a group's children

Both SP and the walk traverse the same `wgp`, so a body-level group would double-emit. The rules,
each corpus-calibrated:

- **Identity-nested body groups** — dual-parse + dedup. SP's flat output is authoritative;
  the walk's `FloatingShapeElement` twins are dropped when position AND size match within 0.5pt.
  Blanket walk authority was tried and regressed agendas-minutes/02 (+0.92), newsletters/12
  (+0.97), newsletters/01 (+0.78), wedding/11 (+0.75): for those templates the flat math is the
  correct one.
- **Cell-anchored groups** (`cellGroup`: the paragraph has a `TableCell` ancestor) — the walk
  owns everything; SP output is skipped and the dedup is skipped (it would compare against
  absent SP output and eat the only copy — labels/14's navy card bodies vanished that way).
  SP's flat scaling emitted the same shapes 2.4× oversized for these (business/05's corner
  tiles over the body text).
- **Non-identity nested groups** (`HasNonIdentityNestedGroup`: any nested `grpSp` whose xfrm
  remaps offset, scale or rotation) — the walk owns the SHAPES; SP's flat math cannot represent
  the remapping, so its copies land at garbage positions and the size mismatch defeats the
  dedup, leaving both copies visible (labels/16's stray bear fragments; labels/08's oversized
  overlapping tickets). History: while the walk could not parse blip fills, SP's IMAGE-filled
  emissions were carved back into the merge (newsletters/12's photo disappeared under full
  suppression, +1.00); once `ParseSolidFillShape` gained blip-fill support the carve-out became
  a double-draw and walk-owned groups now suppress SP output entirely.

Inline (`wp:inline`) drawings are a separate subsystem (`InlineShapeGroup`, a run's, flowed with the
text as a picture is), read by `TryParseInlineImageRun`: a group by `ParseInlineShapeGroupRun`, a
`wps:wsp` alone by `ParseInlineTextBoxRun` when it holds text and by `ParseInlineShapeRun` when it does
not, either as a group of one. What a `GroupShape` can say (an outline, a colour or a whole picture, a
stroke, a shadow) is one of the group's `Shapes`. For anything else the inline path has no code of its
own (2026-12-24): the member is read by the floating path, `ParseTextBoxFromShape` for a box with text
and `ParseSolidFillShape` for a gradient, a pattern or a picture that is tiled, faint, flipped, turned or
cut to an outline (`ParseRichShape`), and `ParsePicture` for a `pic:pic` that is turned, mirrored,
cut to an outline of points or softened, as an element placed from the top left of the box the line keeps
(`InlineMember`). `Fragmenter.MapImages` places it with the code that places floats and puts the shapes
and the members, in the document's order, in `PlacedImage.Composed`, which every painter draws as it
draws a page's items. So a rule about a floating box or shape holds for one in a line, and a new one
goes in the floating path.

An inline drawing keeps its room in the line whether or not it draws anything: one with no fill, no line
and no text is a group with no shapes, and never no run.

## Nested-transform composition

`AccumulatedTransform.Of` builds a full 2×2 affine + translation from the child's ancestor
`grpSp` chain, composed innermost-out. Each group contributes `R·F·diag(scale)` about its own
centre — `F` its `@flipH`/`@flipV` mirror: a child point maps as
`c + R·F·(off + (p − chOff)·scale − c)`. `MapRectangle` maps a child rect's centre exactly,
sizes by the basis-vector lengths (a 90°-family rotation therefore swaps which outer scale
applies to which child axis), and returns the composed rotation plus a canonical flip: a
negative determinant (odd flip count) decomposes as rotation + flipV, since any mirrored
similarity is `R(θ)·diag(s, −s)` with θ read off the first basis column. Consumers combine
with the child's own transform via `F·R(θ) = R(−θ)·F`: total rotation = group θ ± child θ
(sign flips under a mirroring ancestor), child flipV XORs with the group's. Flips compose
only for SHAPE and PICTURE geometry (`composeFlips: true`); text boxes keep the flip-free
transform — Word mirrors box geometry, never text (cards/03's streamer sits in a flipH'd
nested group and rendered mirrored until this). The child's own `@rot` adds on top. An
anisotropic outer scale over a rotated inner group would be a skew; that residual is dropped.

History note: the pre-affine implementation composed offset+scale only, and in the wrong order
for non-identity chains (outermost-first with an innermost-first update rule) — harmless for
identity nesting, which is why it survived until labels/14's 270°-rotated wave sub-groups and
cards/09's ±45° cancelling pairs exposed it.

Degenerate extents: a group of zero-width vertical connectors legitimately has `cx=0` in the
anchor extent AND its child space (cards/06's page-2 fold lines) — the root scale went 0/0 and
NaN'd every child position. Both root-scale computations (SP and the walk) clamp each
degenerate length to 1, matching `AccumulatedTransform.Of`'s long-standing nested-group
clamps, and a zero-area group frame skips the child clip entirely.

## Stroke widths under a group transform

A group member's `a:ln/@w` is **absolute EMU and does not ride the group transform**. All four
renderers convert it straight to points (`w / 12700`) and scale only by the page's device
factor; the child→display scale (`sx`/`sy`, or the HTML export's `viewBox`, which is neutralised
by `vector-effect="non-scaling-stroke"`) applies to geometry alone.

The trap is that `a:chExt` is NOT reliably EMU. The schema types it as a coordinate, but a group
converted from legacy VML carries the VML `coordsize` grid instead — newsletters/06's icons are
`a:ext=908050 EMU` over `a:chExt=1430`, i.e. **1 child unit = 635 EMU = 1 twip**. So
`pixelWidth / ChildExtentX` is "pixels per child unit", and multiplying `LineWidthEmu` by it
silently folds a *unit conversion* into the stroke: those icons' 2pt frame drew at 2646px and
flooded four whole pages with solid navy. Because `a:ext / a:chExt` is 635 in that unit-change
case and 0.59 in business-plans/12's honest resize case, the ratio alone cannot tell the two
apart — which is the real reason there is no correct way to scale the stroke by it.

Measured against Word both ways, at opposite extremes of the ratio:

| scenario | `a:ext / a:chExt` | authored `a:ln/@w` | Word renders |
| --- | --- | --- | --- |
| newsletters/06 balloons frame | 635 (twip child grid) | 25400 EMU = 2pt | 4–5px @150dpi = **2pt** |
| business-plans/12 header arrow | 0.592 (genuine resize) | 165100 EMU = 13pt | 28px @150dpi = **13pt** |

Both are the authored width untouched. Note the second row is the same drawing as the
document-body arrow (`a:ext == a:chExt == wp:extent`) shrunk to fit the header: the geometry
scales, the stroke does not.

## Anchor alignment (`wp:align`)

`wp:positionH`/`wp:positionV` carry EITHER a `wp:posOffset` or a `wp:align`
(center/right/bottom/…) that aligns the object within its `relativeFrom` box.
`ParsePositioning` folds the alignment into the position points AT PARSE, using the anchor's
`wp:extent` and the first section's page metrics (passed by `DocumentParser`, threaded into
`ShapeParser.ParseBackgroundShapes` as `alignmentPage` — BOTH dual-parse sweeps must fold
identically or the position/size dedup breaks). Parse-time folding is what lets group
children inherit the group's centring delta through the ordinary transform math — an
over-wide centred group overhangs both margins symmetrically (inline_group_crop's 568pt
board on a 468pt margin area starts 50pt LEFT of the margin; unfolded it sat AT the margin,
~100px right of Word, and menus/07 shared the defect). Deliberate limits: cell- and
txbx-nested anchors skip the fold (cell floats re-base against the CELL box at render);
margin-strip references (`leftMargin` etc.) and paragraph/line-relative vertical alignment
have no parse-time box and don't fold; `inside`/`outside` approximate as odd-page
left/right; later sections reuse section 1's page box. A `column`-relative alignment folds
within one column's width (`PageSettings.ColumnWidth`, section 1's columns), since the layout
places a column-relative offset from its anchor's column (below). A fold of zero is common — full-page
centred backgrounds have extent == reference box, which is why only 4 of the corpus's 9
align-carrying scenarios moved when this landed (−0.10..−0.11/backend on the three
board-menu scenarios, zero regressions).

**Not done: the effect extents.** Word aligns the drawing with its `wp:effectExtent` taken in, and the fold
aligns the bare extent. Word-probed 2026-12-25 in mode 15: a picture of 100 by 40pt with effect extents of
5, 10, 15 and 20pt (left, top, right, bottom) stood 5pt in from the left it was aligned to, 15pt in from
the right, 10pt down from the top, 20pt up from the bottom and 5pt left of the middle, with a square wrap
and with none (the top with a square one only). In the corpus it comes to 1.1pt at most (the centred groups of cards/06, cards/18, menus/07,
wedding/06, inline_group_crop and inline_group_rotation). `TextBoxSize` aligns a box fitted to its text
again, so it has to follow the same rule.

## Relative sizes (`wp14:sizeRelH` / `wp14:sizeRelV`)

An anchor sized as a percentage of the page or of a margin takes that size from the page it
lands on, and its `wp:extent` is only what that came to when the file was saved. The fold is
made at parse, like the alignment fold and for the same reason: `FoldRelativeSizes` writes the
resolved size into the anchor's extent before the part is read, so the group scale
(`extent / chExt`), the group frame, the alignment fold and every single-shape and picture
size come out of the one number. Body anchors resolve against the page of the section they
stand in; header and footer anchors against the first section's. The reference lengths are
Word-probed (`docs/word-features.md`, Percentage-Sized Drawings). The fields
`WidthPercent`/`HeightPercent` still ride on the model for the HTML exporter, which resolves
them against its own page box and arrives at the same size. Before 2026-10-11 the engine read
the extent alone: a Letter-size sidebar group declared 100% of the page's height stopped 50pt
short of an A4 page's foot (cover-letters/09, resumes/04).

## Anchor resolution (horizontal, body floats)

`Fragmenter.FloatX`: `page` → the page's left edge, `margin` → the content's left, and
`column` or `character` → the left of the column the anchor paragraph's FIRST line is set in
(a character anchor approximated by its column). A `wp14:pctPosHOffset` is a fraction of the
same box's width: the page, the content area or the column. With one column the column is the
content area, so only multi-column sections see the difference. Before this rule a float
anchored in a second column was placed from the page margin, inside the first column.

The column is recorded per paragraph (`paragraphColumns`, beside `paragraphPreSpacingTops`), so
a float whose drawing follows an anchor paragraph that has run on into the next column still
takes the column the paragraph started in, and a float deferred to its anchor takes the column
that paragraph's first line moved to. One that wraps is no exception since 2026-12-25: the paragraph
itself says what its text keeps clear of (`ParagraphElement.Wraps`), so the float need not be placed
ahead of it.

## Anchor resolution (vertical, shapes)

`FloatingPosition.ResolveShapeY`: page → 0, margin → top margin, paragraph/line → the top
margin as an approximation (background shapes typically anchor to a page-top paragraph, and
the approximation is deliberately immune to flow drift — agendas-minutes/05's corner
triangles piled up when they followed the cursor). Two exceptions resolve against the
cursor: header/footer rendering (`RenderContextBase.InHeaderFooter` — the cursor is the
header paragraph's position at HeaderDistance; cover-letters/10's full-page band bleeds off
the page top, letters/10's white card, labels/16's sheet) and a shape the margin
approximation would land entirely above the page (menus/06-class deep-negative offsets —
under the approximation those were invisible, so the cursor can only improve them).
`AdvanceToBackgroundsTargetPage`'s look-through for the next break-driving element stops at
section breaks: a background's anchor paragraph is in its own section, so it never lifts to
the page the next section's table opens. Preset rect/ellipse fills and strokes rotate about
their box centre like any other xfrm (resumes/06's corner strips are 90°-rotated rects;
business-plans/08's accent rule).

### The paragraph-anchor reference (2026-10-30)

In the engine a paragraph-relative float resolves from `Fragmenter.paragraphPreSpacingTops`: the
previous paragraph's bottom WITH the space-after it kept, before the anchor paragraph's own
space-before. Two probes settle both halves. `_probe_anchor_ref`: an offset-0 shape on a paragraph
with 60pt before sits at the previous paragraph's bottom edge. `_probe_anchorafter`: under a
paragraph with 48pt after, an offset-0 shape sits 48pt below that edge, at the anchor line's top, in
DrawingML and VML alike, and stays there when the anchor paragraph asks 24pt before as well (the gap
being their max). A bare VML shape (`v:rect` and the like, outside an
`mc:AlternateContent` and not an OLE preview) is still not drawn; three corpus documents carry them,
all near-invisible fold guides.

### Rotation and the footprint text goes round

In a document of compatibility mode 12 Word wraps text around a rotated picture's UNROTATED box
(`_probe_rotwrap`, 2026-10-30): a 200×40pt picture turned 90° and wrapped square keeps four 10pt lines
beside a 200pt-wide footprint while the rotated bar runs down through the text below, and wrapped
top-and-bottom it reserves 40pt, not 200. The rotated art overlapping text is Word's own rendering.
From mode 14 on a drawing turned at least 45 and under 135 degrees either way is as wide as it is tall
(probed 2026-12-25, 100×40pt pictures and shapes: `WrapArea.Box`), and one turned less keeps its box.
One aligned to the page, a margin or the column is aligned by the same box (2026-12-28, pictures, shapes,
text boxes and groups: `AnchorPositioning`), and one placed by an offset has the corner of its box unturned
there.

## Z-order and paint order

- Text on both sides of a floating drawing's anchor is ONE paragraph. The drawing is lifted out of
  the line, so the runs before and after it share a line; `DocumentParser`'s `EndParagraphAhead`
  closes the paragraph at a drawing only when that drawing takes a place in the flow (warped
  WordArt, ink). Closed at every anchor, `brochures/06`'s page-opening paragraph (a space, an
  anchored group, a space, all at 4pt) had been two paragraphs and two lines, and the page stood a
  line low. The floats are emitted ahead of the paragraph and wired to it as their anchor.
- Body floats paint in the order the document declares them, whatever page-resolution queue they
  went through: a page-anchored float waits in `pendingFloats` for its page while a
  paragraph-anchored one is placed at once, so each carries its place in the sequence
  (`Fragmenter.floatOrder`) and a page sorts its behind and in-front floats by it.
  `page_vertical_alignment` declares such a pair on one paragraph (z 101 and 102) and they had
  swapped over.
- That wait ends at the first line with visible content (`ResolvePendingFloats`), so a page-2
  background declared before page 1 finishes lands on page 2 (`brochures/01`), and an empty spacer
  paragraph at a page boundary cannot claim it. A next-page section break also ends it, on the page
  the break closes: the float's anchor can be the empty paragraph carrying the break, leaving no
  visible line in its section, and waiting on carried a landscape section's page-anchored floating
  table onto the portrait page after it, over that page's text
  (`CanonicalFragmenterTests.An_absolute_body_float_stays_in_the_section_a_next_page_break_closes`).
- `wp:anchor@relativeHeight` is Word's z-value across ALL floating drawings.
  `SortFloatingBatchesByZ` stable-sorts each maximal run of consecutive floating elements in the
  parse stream; behind-text vs in-front routing is untouched. Group children share their
  anchor's value, so intra-group order is decided by stream position.
- WITHIN a group, Word paints children back-to-front in DOCUMENT order. The three sweeps destroy
  that order by construction (all shapes, then all pictures, then all walk output), and no
  concatenation is ever right: labels/11 needs its white base boxes UNDER its brush art while
  labels/06 needs its captions OVER its ticket pictures. Every sweep therefore records each
  emitted element's source node (`childSources`), and the group branch stable-orders the union
  by the node's position in `GroupDrawables(wgp)`. Elements without a mapped source
  (txbx-nested pictures) keep their relative order at the end.
- All walk emissions carry the anchor's `RelativeHeight` so the batch sort keeps same-anchor
  children together. `LayoutInCell` rides along the same way.
- HEADER/FOOTER content gets the same `SortFloatingBatchesByZ` pass after
  `AppendHeaderFooterElements` — letters/02's header stacks an opaque white JPEG
  (z 251658240) UNDER its frame PNG (251658241), and painting in document order whited out
  the whole letterhead.
- Because of that, `ResolveBandImages` admits a band float whatever its `behindDoc`. It used
  to take images only when `BehindText` — which dropped the commonest header picture there is,
  a right-aligned logo with `wrapNone`, since `behindDoc="0"` is what Word writes for one. The
  shape branch had already been widened (cards/05's fold-guide rules); the image branch had
  not, and no corpus scenario carried a front-of-text band PICTURE until `header_float_image`.
  The `_probe_footerz` result below is the authority for admitting both: `behindDoc` is
  meaningless inside a band.
- A band float's position waits for the page's bands. A paragraph anchor resolves to the
  band paragraph's pre-spacing top, which `LayoutBand` records, and a `topMargin` /
  `bottomMargin` anchor to the strip the header or footer leaves (`MarginStrip`, carried from
  `ParsePositioning` because the strip's extent is unknown at parse) — `docs/word-features.md`,
  Headers & Footers, has the `_probe_bandmargin` numbers.
- The header/footer STORY as a whole sits below every body item, floats included.
  `Fragmenter.AssemblePages` emits
  `backgroundImages, footerImages, headerBand, footerBand, behindFloats, body, frontFloats`,
  and `w:behindDoc` orders a float only against the body TEXT — it says nothing about the
  bands, which are under it either way. Word-probed (`_probe_footerz`, 2026-08-13): a footer
  of three tab-separated words with two opaque page-anchored rectangles over the first two,
  one `behindDoc="1"` and one `behindDoc="0"`, has BOTH words buried outright while the
  uncovered third proves the footer rendered; the same rectangle pair over a line of body text
  shows the ordinary behind/in-front split, so the fixture cannot be blamed for the result.
  The footer band used to paint LAST, over everything, which drew business-plans/13's cover
  footer on top of the grey title rectangle — a behind-text body float running from 575.4pt to
  the page bottom — where Word has it buried (measured: 1896 ink pixels in that strip against
  Word's 0, now 0). The header band was already ordered correctly. Worth −0.0013 on
  business-plans/13 and −0.0001 on business-plans/15 across all three backends, with thirteen
  further PDF scenarios re-snapshotting for content-stream order alone at identical pixels.

## Fills

- A TILED picture fill (`a:blipFill/a:tile`) is the picture repeated at its own size, not stretched:
  `FloatingShapeElement.ImageTile` → `PlacedImage.Tile`, drawn by each painter under the shape's
  clip (`docs/word-features.md`, Floating Shapes (Image Fill), has the rule and the three draws).
- An outline is stroked at the width it declares, however thin (`ShapeStroke.WidthPoints`): 75
  outlines in the corpus are a quarter of a point and 200 are 0.34pt, and a half-point floor had
  drawn them at up to twice Word's ink. A declared zero is the hairline, half a point.
- `prstGeom prst="octagon"` reads its cut from the guide named `adj`, as the definition names it.
  Read as `adj1` it was never found and every octagon took the default 29289 (`menus/07`'s frame
  declares 11057).
- `WordShapeFill.Read` is what a Word shape is filled with, on every path (2026-12-24): its own fill, and
  when `wps:spPr` holds none the theme's fill that `wps:style/a:fillRef` points at, gradients included.
  Text boxes had not read the style's at all.
- `a:grpFill` defers a child's fill to its group: `WordShapeFill.Group` walks the ancestor
  `grpSp`/`wgp` chain to the nearest group whose `grpSpPr` carries a solid fill. Fill-less
  wrapper groups are looked through (labels/07 nests clusters two wrappers deep); an ancestor
  with a concrete non-solid fill (gradient/blip/noFill) stops the walk rather than inheriting a
  wrong colour. Both the floating walk (`ParseSolidFillShape`) and the INLINE group parser
  (`ParseInlineShapeGroupRun`) resolve it — brochures/06's accent stripes and balloon line-art are
  inline `wpg:wgp` clusters whose every rect defers via `grpFill` (outline `a:noFill` too), so
  before the inline path resolved it they drew as nothing on p1 in every backend.
- `a:gradFill` parses in BOTH group paths (SP's grouped branch and the walk) — every
  corpus gradient sits on a group child (labels/04's 90° accent bars, cover-letters/06's
  banner wash + page-bottom band), and until 2026-07-20 only SP's unused STANDALONE branch
  read it; the walk flattened gradients to the `wps:style` fillRef colour. A direct gradFill
  suppresses the fillRef fallback (the direct property wins). GUARDED to faithful geometry —
  parsed contours or a plain rect/ellipse preset — because `FillShape` paints an unbuilt
  preset's BOUNDING BOX: the unguarded first attempt drew labels/04's soft hexagon accents as
  saturated gradient boxes (+0.004, visibly worse than absent). Such accents are soft through
  their stops' alpha (`GradientFill.StartAlpha` / `EndAlpha`).
- A gradient along a path (`a:path`) and a pattern (`a:pattFill`) go the same way since
  2026-12-24 (`WordShapeFill`), as do the fills of text boxes and of shapes in
  front of the text, where either kind had drawn nothing. business/04's washes are circles about
  the corner of their shapes and menus/02's fireworks run out from their middles; both had been
  drawn from left to right. Where each stands on its shape is `docs/word-features.md`, Gradients
  and Pattern Fills.
- A shape with an explicit `<a:noFill/>` and no stroke is dropped; stroke-only shapes with real
  path geometry render their contours, honouring `a:prstDash` and `a:custDash` through
  `LineDashPattern` (`LineDashReader`) and the line's join through `LineJoin` (`docs/word-features.md`, Floating Shapes)
  (letters/05's teal dashed rules; labels/03's tear lines are 90°-rotated sysDot connectors).
  A contour with no `a:close` is stroked open (letters/05's dashed teal arc).
- Text-free `wps:txbx` placeholders do not become text boxes — Word's templated artwork stores
  an empty txbx in every decorative shape, and emitting a box would mask same-anchor overlays.
- A SOLID-filled preset beyond rect and ellipse builds its contours through
  `PresetShapeGeometry` in the walk, as image, gradient and stroke-only shapes already did. The
  model's `PresetShape` names only rect and ellipse, so the "solid fills keep the Preset fast
  path" shortcut filled every other preset's bounding box: cards/02's five-point ticket stars
  drew as orange squares and its notched `plaque` tickets as plain rects (cards/02 p1 +0.05,
  cards/13 +0.12, labels/06/10/11 +0.07 to +0.11 from this and the text box rules below).
- A preset painted in several paths (a can's lid, a bracket's open line) carries them as
  `FloatingShapeElement.Layers`, bottom first, beside the outline in `Subpaths`. The layout places
  `FloatingShapeElement.Parts`, one plain shape for each layer the fill or the line shows, at the
  shape's own place in the z-order; the painters and the page's text layer see ordinary shapes. An
  inline shape, whose group has no such step, gets one `GroupShape` a layer from the parser.

## Text boxes

- **Overflow.** A fixed-size Word text box (no `wps:bodyPr/a:spAutoFit`) shows only the text inside its
  text rectangle, and a line that crosses the edge is cut through: `FloatingTextBoxElement.HidesOverflow`,
  for which `Fragmenter` puts the text in a `PlacedClipGroup`. cards/02's code box is 26.4pt tall and
  holds an empty Normal paragraph (18pt at 1.15 lines, 10pt after) and then the code, which starts wholly
  below the box. Word shows no trace of it there, while the ticket table's own copy of the code sits
  centred in the box; Morph drew both. Until 2026-12-24 a line was dropped only when it started past the
  bottom of the box, and one the edge cut stayed whole, unprobed. Word cuts it (`docs/word-features.md`,
  Floating Text Boxes, has the numbers), to the sides too, `lIns` and `rIns` past the text rectangle. Slide
  and sheet text boxes leave the flag off: PowerPoint shows overflow. The HTML export places the box
  absolutely at its declared height (`HtmlExporter.WriteAbsoluteTextBox`) and cuts what is in it with a
  `clip-path` at the same rectangle (`TextBoxCut`, 2026-12-28). A VML text box of a fixed size is cut as
  well (Word 16, 2026-12-28).
- **Size.** A box that fits its text or does not wrap it takes its size from the text, which only the
  layout knows, so the parser keeps the size the file states, what the box is aligned by
  (`AnchorPositioning.AlignedAcross`, `AlignedDown`: the alignment is folded into its offset at that size)
  and how to draw its geometry at another (`TextBoxGeometry`). `TextBoxSize.Of` gives the box as it is
  drawn, and everything that places one or makes room for it asks that: the exclusion the text goes
  round, the box itself, and the line it stands in (`TextBoxSize.Room`).
- **A group with such a box.** Word 16 places the group by the box about all its members at the sizes they
  come to (2026-12-28): that box's corner stands at the offset, that box is aligned, and text goes round it.
  A turned group has it in its own axes and turns about its middle. The parser keeps the members' frames and
  what the group is positioned by (`FloatingGroup`, one for all its members), and `TextBoxSize.Place` gives
  the `GroupPlace` that says how far every member moves.
- **Turned.** The text is laid out level in the box, or in the box turned a quarter for text that runs up or
  down, and placed in a `PlacedRotatedGroup` about the box's middle. Where the text goes round a box, or the
  box is aligned, one turned between 45° and 135° goes by the box as it is seen
  (`FloatingTextBoxElement.Frame`), as every drawing does from mode 14 on (above).
- **Anchor.** A text box records its anchor paragraph (`AnchorParagraph`, stamped with the shapes
  and pictures of the same `ParseParagraph` call) and goes through `EmitBodyFloat` like them, so a
  paragraph-relative offset resolves against the paragraph's pre-spacing top and the box waits for
  that paragraph with its group's shapes. Placed at the cursor instead, cards/02's code box landed
  in the paint order BEFORE its own ticket plaque, which then covered its white fill.
- **The anchor paragraph's mark.** A paragraph that produced only floating art keeps its mark line
  exactly as an empty paragraph would (spacing after 0), and a text box or WordArt counts as
  floating art there. Counting only shapes and pictures dropped cards/02's anchor paragraph, an
  18pt mark at 1.15 lines, carrying both ticket tables 25pt up the page.

## Clipping

- **A group's frame cuts nothing.** Word 16 draws a member that reaches out of its group's extent whole,
  whether a shape, a picture or a text box, alone or beside others (2026-12-28). Until then shapes were cut
  there at parse (`GroupFrameClipper`), on the evidence of labels/07's white page margin and cards/04's stray
  art. That was art the earlier parsers had put in the wrong place, and both read right without it.
- **A group's own turn and flips** (`wpg:grpSpPr/a:xfrm`) turn and mirror its members about the middle of the
  extent. A text box in a mirrored group stands mirrored with its outline, its text upright under a `flipH`
  and turned half round under a `flipV`.
- **A picture in a line of text** is cut to its paragraph, its cell or its text box, line and shadow with it
  (`docs/word-features.md`, Inline Images). A floating one is not.
- **`pic:spPr` geometry crops:** a floating picture whose spPr declares `prstGeom
  prst="ellipse"` or a custGeom is Word's shaped "picture style" (brochures/03's round photos).
  `FloatingImageElement.ClipToEllipse`/`ClipSubpaths` carry it onto the `PlacedImage`. The
  engine painters lost this in the flip — only `PdfPainter` read the two fields, so Skia and
  ImageSharp drew every cut picture as its whole rectangle until 2026-10-11 (newsletters/13's
  arch, newsletters/08's cover). Now Skia clips the canvas to the outline inside the picture's
  own turn and mirror (`SkiaPainter.ImageClip`), PDF clips inside them as well
  (`PdfPainter.CutTo`), and ImageSharp masks the processed bitmap's alpha with the outline and
  then turns it (`ImageSharpRenderContext.GetClippedImage` — its canvas clip rebases coordinates
  on the path's bounds, so the cut is made in the pixels). PDF and ImageSharp had left a turned
  picture whole until 2026-12-24. The line round a cut picture is a shape the layout places under
  it (`Fragmenter.PlacePicture`), not the painters'.
- **A picture-FILLED shape is a cut picture too.** `Fragmenter.ShapeImage` builds its
  `PlacedImage` with the shape's contours (or its ellipse) as the cut and the fill's crop
  (`FloatingShapeElement.ImageCrop`: `a:srcRect` folded with `a:stretch/a:fillRect`, see
  `docs/word-features.md`, Image Cropping). Before 2026-10-11 it passed neither: brochures/04's
  brick-wall triangle painted as the whole photo squeezed into the triangle's box.

## Cell-attached floats

`TableCell.Floats` carries a cell's anchored drawings (z-sorted at parse) plus
`FloatAnchorParagraphOrdinals`; an anchored chart stays in the cell's content, ahead of its
paragraph. The layout places them when it builds the row: behind-text ones go to
`PlacedCell.Floats`, painted under the content and outside its clip, the rest join the content
after the text.

All of them — shapes, pictures, text boxes, floating WordArt and charts — go through
`Fragmenter.ResolveCellFloats`, in the z-order the parser sorted them into (2026-12-17; until then
the engine drew only the shapes, from the cell's top-left corner whatever the anchor, and dropped
the rest). Word-probed on `_probe_cellfloat` in compatibility mode 15: every anchor resolves
against the cell, `layoutInCell="0"` alike. Across, page counts from the cell's box, margin, column
and character from its text inside the padding; down, page and margin from its text top inside the
top border and padding, paragraph and line from the anchor paragraph's top before its spacing
(`LayoutCellFragment` records each one's). The numbers are in `word-features.md`, Floating Images.
Nothing is held inside the cell.

Moving the shapes onto these rules changed two corpus documents. brochures/06's purple bars over
its photo moved onto Word's rows (page 1 SSIM 0.940 → 0.953 Skia, 0.937 → 0.949 ImageSharp,
0.931 → 0.943 PDF). menus/06's orange bar, paragraph-anchored 736pt above its cell's paragraph,
stays off the page, where Word has it. brochures/04 and business/04 and 05, labels/14 did not move.

The deleted renderers (`PageRendererBase.RenderTableCell`, `RenderCellFloats`) re-based anchors to
the cell's outer box and kept `layoutInCell="0"` ones at their page resolution, which the probe
contradicts. Their vertical rules, each evidence-backed at the time:

- Paragraph-relative anchors resolve against their ANCHOR PARAGRAPH's measured top inside the
  cell (`CellFloatY` walks `Measurer` heights), not the cell top.
- ECMA's layoutInCell rule ("the object shall be positioned within the existing table cell")
  clamps ONLY paragraph-relative vertical targets, only at the near edge, only for unrotated
  elements. Margin/page targets render where they say (letters/13's letterhead band at margin
  −735pt regressed under any wider clamp); horizontal is never clamped (brochures/04 bleeds its
  photo −16pt off the cell edge); far edges are never clamped (drawings overflow cell bottoms,
  and sheet-spanning groups anchored in the first cell keep their children in place — an early
  both-edge clamp crushed labels/14's whole sheet into cell (0,0)). The clamp is what lands
  brochures/07's balloons (anchored −260.6pt above an empty cell's paragraph) at the cell's top
  edge, exactly where Word draws them. `ResolveCellFloats` does NOT keep this clamp: brochures/07's
  balloons no longer reach a cell's floats, and with it menus/06's bar (above) was drawn across
  the head of its page, where Word has nothing (page 2 SSIM 0.915 → 0.906).

## Decision log — attempted, measured, reverted

Do not re-attempt these as-is; each needs the recorded blocker resolved first.

1. **Frame-clipping group PICTURES** (+0.99 net, 16 scenarios regressed, e.g.
   agendas-minutes/02 +0.46, cards/18 +0.14): intersecting picture dest rects with the group
   frame and folding the cut into `ImageCrop`. Settled on 2026-12-28: Word cuts no member of a
   group at its frame (Clipping, above), and the cut shapes had until then is gone as well.
2. **`RelativeHeight` on walk solid fills, without document-order interleave** (labels/08 and
   labels/11 white-boxed, +1.4/+1.6 each): for body groups the walk's fills duplicate SP's, the
   dedup misses mis-scaled pairs, and the rh=0 default is what kept those strays buried at the
   bottom of the z-sorted batch. Superseded by the interleave + authority rules above, which
   made the wiring safe.
3. **Blanket walk authority over ALL body groups** (agendas-minutes/02 +0.92, newsletters/12
   +0.97, newsletters/01 +0.78, wedding/11 +0.75): for identity-nested templates SP's flat
   scaling is the correct interpretation. Authority is scoped by nesting identity instead.
4. **Parse-time layoutInCell rebase** (+0.035): horizontal could be approximated
   (column-relative + grid offset) but the VERTICAL half is unknowable at parse — a mid-page
   cell's floats pinned to the table top. Superseded by the render-time cell-attached design.
5. **Suppressing text past an overlong right tab stop** (tab-stop domain, recorded here for
   adjacency): the "drop the following text" rule was calibrated against a fixture whose
   entries have no text after the tab at all. Word CLAMPS a Right/Center/Decimal stop past the
   wrap width to the wrap width; the clamp is what renders TOC page numbers at the cell edge.
6. **Outline-only shape emission** (issue #6) — LANDED on the third attempt (2026-07-19,
   net −0.02; letters/05's orange square, menus/07/09 + inline_group_* board frames,
   labels/09's ticket rules). The first two attempts regressed 10 scenarios against 4; what
   made the third land: (a) skip when the wsp carries a `wps:txbx` — the text-box path
   strokes its own chrome (labels/04's double-draw); (b) stroke only faithfully-strokeable
   geometry — parsed contours or a plain rect/ellipse preset; a custGeom whose contours
   failed to parse (menus/04's arc-path doodles) or a preset outside `PresetShapeGeometry`'s
   coverage (letters/05's triangle) would stroke its bounding box, a frame Word doesn't
   draw; and (c) the document-order interleave, `a:ln` alpha and walk-authority passes had
   already fixed the z-order and rendering defects that sank the earlier attempts
   (cards/02's outline drew under its ticket body; menus/09's frame was pixel-right but the
   scenario net-regressed from OTHER emitted shapes). Emission lives at both `ShapeParser`
   tails (`TryBuildOutlineOnlyShape`) and in the walk's `ParseSolidFillShape` skip rule.
   FOURTH PASS (2026-07-20): `ParseSolidFillShape` returned null on an explicit `<a:noFill/>`
   before its stroke logic ran, so outline-only children of WALK-OWNED groups never rendered
   anywhere — SP's copies are suppressed for those groups and the walk was the only surviving
   parser. It now falls through to stroke-only emission under the same guards (skip txbx
   carriers; explicit noFill also suppresses the `fillRef` fallback — the direct property
   wins), and plumbs `ExtractLineStyle`'s alpha into `LineAlpha` (labels/04's hexagon frames
   are 10%-alpha tx1 — opaque they read as a dark mesh). Landed cards/13's white card
   outlines + labels/02's grey label borders (both noFill rects w/ theme-`lnRef` widths in
   translation-remapped nested groups), menus/04's doodle pattern (its custGeom contours
   flatten fine — the noFill bail, not contour parsing, was the blocker), cards/02's notched
   ticket/frame outlines, letters/05's p1 orange square, cover-letters/06's segment bars.
   Note the per-shape metric often ticks POSITIVE (new-ink offset penalty) — every scenario
   was crop-vetted against Word before promotion.
   FIFTH PASS (2026-07-20): FILLED walk shapes now stroke their `a:ln` exactly like
   ShapeParser's solid branch always has. The walk had deliberately nulled
   `LineColorHex` on solid fills, which left walk-owned filled shapes borderless —
   letters/05's teal "triangle" is a WHITE-filled custGeom whose 4.9pt teal stroke is the
   only visible ink (its p1 anchor carries a non-identity nested sibling group, so the whole
   drawing is walk-owned; p2/p3's identity anchors rendered via SP all along — a useful
   diagnostic pattern: the same art correct on some pages and missing on others usually
   means the pages' anchors differ in nesting identity, not in the art). Also landed:
   resumes/10's page-edge circle now cuts flat at the page edge like Word. Cost accepted:
   a thin filled rect with a same-colour `a:ln` draws one line-width fatter (wedding/04's
   centre divider, +0.001/backend).
7. **Scaling group member stroke widths by the group transform** (landed 2026-07-18 at
   `8da1f624d`, reverted 2026-07-21): `StrokeWidth = LineWidthEmu · sx` in the raster/PDF
   backends, with a geometric mean for boxes and an along-axis factor for lines to dodge the
   degenerate cross-axis of single-line wrapper groups. It is wrong at the premise — see
   "Stroke widths under a group transform" above: `a:ln/@w` is absolute, and `sx` is pixels per
   CHILD unit, which is only pixels-per-EMU when `a:chExt` happens to be EMU. Two things hid it
   for three days. First, its motivating scenario (business-plans/12) is EMU-child-space, so the
   change merely thinned strokes 13pt→7.7pt and the arrow still *assembled* correctly — the
   glyph shape was judged, its stroke weight was not, and the accompanying square-cap fix
   (correct, kept) carried the visible improvement. Second, its worst victim
   (newsletters/06) renders 6 pages against Word's 4, and a page-count mismatch suppresses the
   per-page AE/SSIM diffs entirely, so four pages could go solid navy with no metric moving.
   `BaselineHealthTests` exists because of exactly that gap. The revert is a net improvement on
   every affected scenario: business-plans/12 −0.0006/page across 16 pages in both raster
   backends, resumes/03 −0.0005, all six newsletters/06 pages restored in all three backends
   (which also cleared its "icons render as solid navy squares" finding — the icon art was
   always parsed correctly, the flooded stroke was painting over it), and newsletters/03's
   hexagon outlines back to Word's measured 3px from 1–2px. newsletters/03 p2 posts +0.0009 AE
   for that — a textbook new-ink offset penalty, since the now-correct outline sits ~3px off
   Word's position.
8. **Drawing an inline group further in by its effect extents, for every document** — three
   forms tried and reverted 2026-10-12 before the rule was probed. `inline_shape_arrows` drew
   its arrows 13pt left of and 12pt above Word's, the size of the group's left and top
   `wp:effectExtent` edges, which read as the offset being applied once where Word applies it
   twice. Doubling it in `Fragmenter.MapImages` for every group made brochures/04 worse;
   doubling the parser's padding instead broke rotated groups and business-plans/12; and a
   separate unconditional draw offset regressed business-plans/12 by +0.6 on every one of its
   pages while fixing `inline_shape_arrows`. The two documents hold the SAME arrows and Word
   draws them differently, so the variable was not in the drawing. `_probe_arrowmode15` /
   `14` / `12` isolated it: the compatibility mode. Modes 14 and 15 draw the group at the
   inner box of its frame; mode 12, and a document declaring no mode, draws it the left and
   top edges further in again, on an unchanged frame. LANDED as
   `InlineShapeGroup.DrawOffsetXPoints` / `DrawOffsetYPoints`, set only below mode 14: of the
   whole corpus only `inline_shape_arrows` moves, 3.86 to 0.47. A shape alone in the line moves
   the same in mode 12, and so does a text box but not its text (probed 2026-12-24). See *Inline Shape Groups* in
   `word-features.md` for the measured positions.

## See also

- `word-features.md` — per-feature status, test scenarios and per-row limitations.
- `fidelity-audit.md` — how renders are compared against Word and how a change is judged.
