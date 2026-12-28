"""Build src/Morph/Fonts/NaturalWidths.txt.gz: the advances Word draws glyphs at.

Word 16 draws each glyph at the hinted width DirectWrite gives in its GDI-natural measuring
(IDWriteFontFace::GetGdiCompatibleGlyphMetrics), not at the font's linear advance rounded to the pixel.
For most faces the two agree; for a face whose hinting moves its advances (Century Gothic, Times New
Roman, Arial, Georgia, Calibri) up to 5% of glyphs differ by a pixel or more. This script asks
DirectWrite for every bundled face, at every ppem from 6 to 100 on Word's 120-dpi grid, and writes only
the widths that differ from the 26.6 scaled advance rounded to the nearest pixel.

Each face is read from the bundled file itself, whatever version of it the machine has installed, and
the table is keyed by that file's head.checkSumAdjustment.

Windows only (ctypes + DirectWrite), needs fontTools. Run from the repository root:

    python scripts/word-natural-widths/build.py

See readme.md beside it for the evidence.
"""
import concurrent.futures
import ctypes
import gzip
import logging
import struct
import sys
import uuid
from ctypes import wintypes
from pathlib import Path

from fontTools.ttLib import TTFont

logging.disable(logging.CRITICAL)
root = Path(__file__).resolve().parents[2]
bundled = root / "src" / "Fonts"
output = root / "src" / "Morph" / "Fonts" / "NaturalWidths.txt.gz"
first_ppem, last_ppem = 6, 100


def covered(code):
    """Latin text: Basic Latin, Latin-1, Latin Extended-A and general punctuation (dashes, quotes,
    bullets, ellipsis), which keeps the table small; other scripts keep the rounding rule."""
    return 0x20 <= code <= 0x17F or 0x2000 <= code <= 0x206F or code in (0x20AC, 0x2122)


class GlyphMetrics(ctypes.Structure):
    """DWRITE_GLYPH_METRICS, in design units"""
    _fields_ = [
        ("left", ctypes.c_int32), ("advance", ctypes.c_uint32), ("right", ctypes.c_int32),
        ("top", ctypes.c_int32), ("advance_height", ctypes.c_uint32), ("bottom", ctypes.c_int32),
        ("origin", ctypes.c_int32)]


def call(instance, slot, types, *arguments):
    """A method of a COM interface, by its place in the vtable"""
    table = ctypes.cast(ctypes.cast(instance, ctypes.POINTER(ctypes.c_void_p))[0], ctypes.POINTER(ctypes.c_void_p))
    result = ctypes.WINFUNCTYPE(ctypes.c_long, ctypes.c_void_p, *types)(table[slot])(instance, *arguments)
    if result < 0:
        raise OSError(f"0x{result & 0xFFFFFFFF:08x}")


def face_of(path, index):
    """DirectWrite's IDWriteFontFace for a face of a file"""
    factory = ctypes.c_void_p()
    interface = (ctypes.c_ubyte * 16).from_buffer_copy(uuid.UUID("b859ee5a-d838-4b5b-a2e8-1adc7d93db48").bytes_le)
    result = ctypes.windll.dwrite.DWriteCreateFactory(0, ctypes.byref(interface), ctypes.byref(factory))
    if result < 0:
        raise OSError(f"0x{result & 0xFFFFFFFF:08x}")
    file = ctypes.c_void_p()
    # IDWriteFactory::CreateFontFileReference
    call(factory, 7, [wintypes.LPCWSTR, ctypes.c_void_p, ctypes.c_void_p], str(path), None, ctypes.byref(file))
    face = ctypes.c_void_p()
    # IDWriteFactory::CreateFontFace: 1 is a TrueType file, 2 a collection of them
    kind = 2 if path.suffix.lower() == ".ttc" else 1
    call(factory, 9, [ctypes.c_int, ctypes.c_uint32, ctypes.c_void_p, ctypes.c_uint32, ctypes.c_int, ctypes.c_void_p],
         kind, 1, ctypes.byref(file), index, 0, ctypes.byref(face))
    return face


def faces(path):
    """How many faces a file holds, read from its header."""
    if path.suffix.lower() != ".ttc":
        return 1
    with path.open("rb") as file:
        return struct.unpack(">4s4sI", file.read(12))[2]


def name(font, number):
    record = font["name"].getName(number, 3, 1, 0x409) or font["name"].getName(number, 3, 1)
    return str(record) if record else None


def measure(entry):
    """The table's lines for one bundled face, or why it has none."""
    path, index = entry
    font = TTFont(str(path), fontNumber=index if path.suffix.lower() == ".ttc" else -1, lazy=True)
    label = path.name if index == 0 else f"{path.name}#{index}"
    if "glyf" not in font:
        return label, None, "no TrueType outlines"
    # Word hints only where the gasp table asks for grid fitting (GRIDFIT 1 or SYMMETRIC_GRIDFIT 4). At
    # another size, and in a face that never asks, it draws the advance rounded up from 30/64 of a pixel
    # (692 of 692 glyphs of 15 faces), whatever DirectWrite says, and so NaturalWidths.Pixels has it for a
    # face that is not in the table. Today's Word draws a face with no gasp table unhinted on a 600-dpi
    # grid (business-plans/05's Baskerville Old Face: a 12.96pt em, advances of 14.6 and 7.6px), but the
    # corpus reference, rendered by an earlier build, lays it out on whole pixels
    if "gasp" not in font:
        return label, None, "no gasp table: drawn unhinted"
    gasp = sorted(font["gasp"].gaspRange.items())

    def gridfits(ppem):
        # the first range whose upper limit reaches the ppem holds its flags
        for limit, flags in gasp:
            if ppem <= limit:
                return bool(flags & 5)
        return bool(gasp[-1][1] & 5)

    fitted = [ppem for ppem in range(first_ppem, last_ppem + 1) if gridfits(ppem)]
    if not fitted:
        return label, None, "never grid fitted: drawn unhinted"
    # as ranges, 8-100: Segoe UI Variable's sizes are two
    starts = [ppem for ppem in fitted if ppem - 1 not in fitted]
    ends = [ppem for ppem in fitted if ppem + 1 not in fitted]
    sizes = ",".join(f"{start}-{end}" for start, end in zip(starts, ends))

    checksum = font["head"].checkSumAdjustment & 0xFFFFFFFF
    weight = font["OS/2"].usWeightClass
    italic = bool(font["head"].macStyle & 2)
    upm = font["head"].unitsPerEm
    cmap = {code: glyph for code, glyph in font.getBestCmap().items() if covered(code)}
    codes = sorted(cmap)
    glyphs = (ctypes.c_uint16 * len(codes))(*[font.getGlyphID(cmap[code]) for code in codes])
    linear = [font["hmtx"][cmap[code]][0] for code in codes]
    face = face_of(path, index)
    rows = []
    for ppem in fitted:
        metrics = (GlyphMetrics * len(codes))()
        # IDWriteFontFace::GetGdiCompatibleGlyphMetrics, by the GDI-natural measuring, a DIP a pixel
        call(face, 17,
             [ctypes.c_float, ctypes.c_float, ctypes.c_void_p, wintypes.BOOL, ctypes.c_void_p, ctypes.c_uint32, ctypes.c_void_p, wintypes.BOOL],
             float(ppem), 1.0, None, True, glyphs, len(codes), metrics, False)
        entries = []
        for code, units, drawn in zip(codes, linear, metrics):
            scaled = int(units * ppem * 64 / upm + 0.5)
            delta = int(drawn.advance * ppem / upm + 0.5) - (scaled + 32) // 64
            if delta:
                # +1 and -1 are written as the bare sign
                entries.append(f"{code:x}{'+' if delta > 0 else '-'}{abs(delta) if abs(delta) > 1 else ''}")
        if entries:
            rows.append(f"{ppem} " + " ".join(entries))
    return label, [f"@ {checksum:08x} {sizes} {name(font, 1)} {weight}{' italic' if italic else ''} ({label})", *rows], f"{len(rows)} ppems differ"


def main():
    entries = []
    for path in sorted(bundled.iterdir()):
        if path.suffix.lower() in (".ttf", ".otf", ".ttc"):
            entries += [(path, index) for index in range(faces(path))]
    # The largest first, so that no one of them is left to run on alone at the end
    order = sorted(range(len(entries)), key=lambda at: -entries[at][0].stat().st_size)
    lines = [
        "# Word's drawn advances where they differ from the linear advance rounded to the nearest pixel:",
        "# DirectWrite's GDI-natural widths. Generated by scripts/word-natural-widths/build.py; do not edit.",
        "# '@ <checkSumAdjustment> <ppems it is grid fitted at> <family>' starts a face; then '<ppem>",
        "# <entry> ...', each entry a codepoint in hex and the pixels to add to the rounded advance (+ and -",
        "# alone are 1).",
    ]
    measured = set()
    with concurrent.futures.ProcessPoolExecutor() as pool:
        results = dict(zip(order, pool.map(measure, [entries[at] for at in order])))
    for at in range(len(entries)):
        label, face, note = results[at]
        print(f"{label}: {note}", file=sys.stderr)
        if face and face[0].split(" ")[1] not in measured:
            measured.add(face[0].split(" ")[1])
            lines.extend(face)
    # gzipped with no timestamp, so the same widths always make the same bytes
    output.write_bytes(gzip.compress(("\n".join(lines) + "\n").encode("utf8"), compresslevel=9, mtime=0))
    print(f"wrote {output} ({output.stat().st_size} bytes)", file=sys.stderr)


if __name__ == "__main__":
    main()
