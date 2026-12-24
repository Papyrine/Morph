"""Draws the marks of w:em into Bullets.ttf: a dot, a comma, a ring and the dot under a letter.

    python tools/add-emphasis-glyphs.py src/Morph/EmbeddedFonts/Bullets.ttf

The shapes are drawn here, to the place and size of the glyphs Word 16 takes for its marks (read off the
fonts it embeds in an XPS, 2026-12-24): they are nobody's outlines. They go in after every glyph the font
has, so no glyph id moves, and into no cmap entry, so no text is ever drawn by them: EmphasisMarks
asks for them by glyph id. Running it on a font that has them draws them again.
"""
import math
import sys

from fontTools.pens.ttGlyphPen import TTGlyphPen
from fontTools.ttLib import TTFont

NAMES = ["emphasis.dot", "emphasis.comma", "emphasis.circle", "emphasis.underdot"]
FIRST = 16


def ellipse(pen, x, y, across, down, clockwise=True):
    """Eight quadratic arcs, a control point where the tangents of an arc's ends meet."""
    steps = 8
    turn = -1 if clockwise else 1
    reach = 1 / math.cos(math.pi / steps)

    def at(part, radius):
        angle = turn * 2 * math.pi * part / steps
        return round(x + across * radius * math.cos(angle)), round(y + down * radius * math.sin(angle))

    pen.moveTo(at(0, 1))
    for step in range(steps):
        pen.qCurveTo(at(step + 0.5, reach), at(step + 1, 1))
    pen.closePath()


def sesame(pen, em):
    """A drop from a point at the top left to a round foot at the bottom right."""
    def at(x, y):
        return round(x * em), round(y * em)

    pen.moveTo(at(0.0888, 0.1328))
    pen.qCurveTo(at(0.205, 0.100), at(0.274, 0.030))
    pen.qCurveTo(at(0.3125, -0.010), at(0.3125, -0.052))
    pen.qCurveTo(at(0.3125, -0.0977), at(0.274, -0.0977))
    pen.qCurveTo(at(0.250, -0.0977), at(0.234, -0.064))
    pen.qCurveTo(at(0.182, 0.055), at(0.0888, 0.1328))
    pen.closePath()


def draw(em):
    dot, comma, circle, under = (TTGlyphPen(None) for _ in NAMES)
    ellipse(dot, 0.1602 * em, 0.0625 * em, 0.0586 * em, 0.0586 * em)
    sesame(comma, em)
    ellipse(circle, 0.1572 * em, 0.6563 * em, 0.0977 * em, 0.0918 * em)
    ellipse(circle, 0.1572 * em, 0.6563 * em, 0.0679 * em, 0.0650 * em, clockwise=False)
    ellipse(under, 0.2003 * em, 0.0762 * em, 0.0657 * em, 0.0645 * em)
    # The room Word gives each mark's glyph in the width of the character it stands over
    widths = [em / 3, em / 3, 0.3125 * em, 0.4 * em]
    return [(pen.glyph(), round(width)) for pen, width in zip((dot, comma, circle, under), widths)]


def main(path):
    font = TTFont(path, recalcTimestamp=False)
    order = [name for name in font.getGlyphOrder() if name not in NAMES][:FIRST]
    if len(order) != FIRST:
        raise SystemExit(f"{path} has {len(order)} glyphs where EmphasisMarks counts on {FIRST}")
    glyphs = font["glyf"]
    for name, (glyph, width) in zip(NAMES, draw(font["head"].unitsPerEm)):
        glyphs.glyphs[name] = glyph
        glyph.recalcBounds(glyphs)
        font["hmtx"].metrics[name] = (width, glyph.xMin)
    font.setGlyphOrder(order + NAMES)
    glyphs.setGlyphOrder(order + NAMES)
    font.save(path)


if __name__ == "__main__":
    main(sys.argv[1])
