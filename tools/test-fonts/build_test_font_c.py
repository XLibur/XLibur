"""Build TestFontC-Light.ttf and TestFontC-Regular.ttf, the test fonts for legacy family-name lookup.

The two faces form one typographic family, "TestFontC" (name ID 16). The Light face carries the
legacy family name "TestFontC Light" (name ID 1), as Calibri Light does. A font engine that groups
faces only by typographic family cannot find "TestFontC Light" by name, and measures it with the
fallback font instead (PinataLabs/Typography#322, XLibur#1181).

Each face maps only "A", with an advance width that differs from the other face and from TestFontA,
so a test can tell from a width which face measured the text.

Requires fontTools (pip install fonttools). It writes into src/XLibur.Tests/Resource/Fonts, and the
output is byte-for-byte reproducible:

    python tools/test-fonts/build_test_font_c.py
"""

from pathlib import Path

from fontTools.fontBuilder import FontBuilder
from fontTools.pens.ttGlyphPen import TTGlyphPen

OUT_DIR = Path(__file__).resolve().parents[2] / "src" / "XLibur.Tests" / "Resource" / "Fonts"
NOTDEF = ".notdef"
UNITS_PER_EM = 1000
FIXED_TIMESTAMP = 3786912000  # 2024-01-01, in seconds since 1904-01-01, so a rebuild is byte-identical

FACES = [
    # file style,  name ID 1,          name ID 2, name ID 16,  name ID 17, weight, advance of "A"
    ("Light", "TestFontC Light", "Regular", "TestFontC", "Light", 300, 500),
    ("Regular", "TestFontC", "Regular", None, None, 400, 750),
]


def rectangle(width):
    pen = TTGlyphPen(None)
    pen.moveTo((50, 0))
    pen.lineTo((50, 700))
    pen.lineTo((width - 50, 700))
    pen.lineTo((width - 50, 0))
    pen.closePath()
    return pen.glyph()


def build(style, family, subfamily, typographic_family, typographic_subfamily, weight, advance):
    glyph_order = [NOTDEF, "A"]
    fb = FontBuilder(UNITS_PER_EM, isTTF=True)
    fb.setupGlyphOrder(glyph_order)
    fb.setupCharacterMap({ord("A"): "A"})
    fb.setupGlyf({NOTDEF: rectangle(advance), "A": rectangle(advance)})
    fb.setupHorizontalMetrics({NOTDEF: (advance, 50), "A": (advance, 50)})
    fb.setupHorizontalHeader(ascent=800, descent=-200)
    names = {
        "copyright": "Generated for the XLibur test suite. MIT License.",
        "familyName": family,
        "styleName": subfamily,
        "uniqueFontIdentifier": f"TestFontC-{style}",
        "fullName": f"TestFontC {style}",
        "version": "Version 1.000",
        "psName": f"TestFontC-{style}",
    }
    if typographic_family:
        names["typographicFamily"] = typographic_family
        names["typographicSubfamily"] = typographic_subfamily
    fb.setupNameTable(names, mac=False)
    fb.setupOS2(
        usWeightClass=weight,
        sTypoAscender=800,
        sTypoDescender=-200,
        usWinAscent=800,
        usWinDescent=200,
        fsSelection=0x40,  # REGULAR: name ID 2 is "Regular" for both faces
    )
    fb.setupPost()
    fb.setupHead(created=FIXED_TIMESTAMP, modified=FIXED_TIMESTAMP)
    fb.font.recalcTimestamp = False
    return fb.font


def main():
    for face in FACES:
        path = OUT_DIR / f"TestFontC-{face[0]}.ttf"
        build(*face).save(path)
        print(path)


if __name__ == "__main__":
    main()
