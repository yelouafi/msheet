"""Generate the original, minimal test font used by the row-reflow browser case.
Requires fontTools. The deliberately wide 'i' changes wrapping after async load.
No glyphs or font data are copied from a third-party font.
"""
from pathlib import Path
from fontTools.fontBuilder import FontBuilder
from fontTools.pens.ttGlyphPen import TTGlyphPen

builder = FontBuilder(1000, isTTF=True)
builder.setupGlyphOrder([".notdef", "space", "i"])
builder.setupCharacterMap({32: "space", 105: "i"})
glyphs = {}
for name in [".notdef", "space", "i"]:
    pen = TTGlyphPen(None)
    if name != "space":
        for bottom, top in [(0, 500), (600, 700)]:
            pen.moveTo((240, bottom)); pen.lineTo((360, bottom))
            pen.lineTo((360, top)); pen.lineTo((240, top)); pen.closePath()
    glyphs[name] = pen.glyph()
builder.setupGlyf(glyphs)
builder.setupHorizontalMetrics({name: (600, 0) for name in glyphs})
builder.setupHorizontalHeader(ascent=800, descent=-200)
builder.setupNameTable({"familyName": "ReflowBrowserFixture", "styleName": "Regular",
    "uniqueFontIdentifier": "msheet-original-row-reflow-fixture", "fullName": "ReflowBrowserFixture Regular",
    "psName": "ReflowBrowserFixture-Regular", "version": "Version 1.0"})
builder.setupOS2(sTypoAscender=800, sTypoDescender=-200, usWinAscent=800, usWinDescent=200)
builder.setupPost(); builder.setupMaxp()
builder.font.recalcTimestamp = False
builder.font["head"].created = builder.font["head"].modified = 2082844800
builder.font.flavor = "woff"
builder.save(Path(__file__).with_name("row-reflow.woff"))
