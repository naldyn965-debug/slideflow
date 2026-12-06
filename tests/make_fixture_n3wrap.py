"""Native N3 (wrapped pictures): ground truth for ordering ORIGINAL PICTURES that sit alone in a wrapper group (tests/native-layers-wrapped.mjs).
Run from the repo root:  python3 tests/make_fixture_n3wrap.py   (needs python-pptx; reuses the raw-XML builders of make_fixture_p31.py).

Why: decks exported by design tools (the pattern of the reported deck) put each picture-filled shape (<p:sp> with <a:blipFill>) inside a <p:grpSp> that holds ONLY that shape. Groups cannot be selected on the
slide, so the four arrange buttons act on the picture, and the model rule \"a child never leaves its group\" leaves such a picture with nothing to pass.

n3-wrapped.pptx   13.33 x 7.5 in (960 x 540 pt). Frames in POINTS. Every element is an UNROTATED, OPAQUE rectangle of ONE flat colour (pictures are one-colour PNGs), so a pixel names the element on top.
Document order = z order (first = lowest). Names: pf-* = picture-filled shape (p:sp + blipFill), i-* = picture (p:pic), s-* = shape, W-* / G-* = group.
  Slide 1  the reported pattern:  s-bg (2), W-A (3) = [ pf-a (4) ], s-mid (5), W-B (6) = [ pf-b (7) ], s-top (8), pf-root (9)  (pf-root is a picture-filled shape at the slide's own level: the control that always worked)
  Slide 2  wrappers inside wrappers and a wrapped p:pic:  s-under (10), G-outer (11) = [ G-inner (12) = [ pf-deep (13) ] ], s-over (14), M (15) = [ pf-m1 (16), s-m2 (17) ], W-pic (18) = [ i-sole (19) ], s-last (20)
  Slide 3  a wrapper inside a group that has other children:  s-base (21), G-mix (22) = [ s-x (23), W-in (24) = [ pf-in (25) ], s-y (26) ], s-after (27)
  Slide 4  a wrapper inside alternate content (nothing inside it can be reordered), between shapes:  s-1 (30), AlternateContent [ W-alt (31) = [ pf-alt (32) ] ], s-2 (33)
  Slide 5  a HIDDEN picture alone in a wrapper:  s-h1 (40), W-h (41) = [ pf-h (42, hidden="1") ], s-h2 (43)
  Slide 6  alternate content with ONE branch (a Choice and no Fallback) holding a picture-filled shape, no group:  s-c1 (50), AlternateContent [ pf-c (51) ], s-c2 (52)
"""
import os, sys, tempfile
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from make_fixture_p31 import (X, put, png, sp, grp, SOLID, new_deck, blank, xfrm, OUT)

P = lambda pt: int(round(pt * 12700))
NOLINE = '<a:ln><a:noFill/></a:ln>'
D = tempfile.mkdtemp()


def box(x, y, w, h): return P(x), P(y), P(w), P(h)


def S(id, name, x, y, w, h, color): return sp(id, name, *box(x, y, w, h), fill=SOLID(color), ln=NOLINE)


def G(id, name, x, y, w, h, *kids): return grp(id, name, *box(x, y, w, h), (P(x), P(y), P(w), P(h)), *kids)


def rid_of(slide, rgb):
    f = os.path.join(D, 'c%02x%02x%02x.png' % rgb)
    if not os.path.exists(f): open(f, 'wb').write(png(rgb, 16, 16))
    return slide.part.get_or_add_image_part(f)[1]


def PF(slide, id, name, x, y, w, h, rgb):
    """A picture-filled shape (<p:sp> with <a:blipFill>), the way design-tool exports write a picture."""
    fill = f'<a:blipFill><a:blip r:embed="{rid_of(slide, rgb)}"/><a:stretch><a:fillRect/></a:stretch></a:blipFill>'
    return sp(id, name, *box(x, y, w, h), fill=fill, ln=NOLINE)


def I(slide, id, name, x, y, w, h, rgb):
    return (f'<p:pic><p:nvPicPr><p:cNvPr id="{id}" name="{name}"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="{rid_of(slide, rgb)}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>'
            f'<p:spPr>{xfrm(*box(x, y, w, h))}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>')


def make():
    p = new_deck()
    s1 = blank(p)
    put(s1, S(2, 's-bg', 60, 60, 760, 420, 'C00000'),
        G(3, 'W-A', 150, 110, 400, 260, PF(s1, 4, 'pf-a', 150, 110, 400, 260, (30, 160, 60))),
        S(5, 's-mid', 250, 150, 400, 260, '2E75B6'),
        G(6, 'W-B', 350, 190, 400, 260, PF(s1, 7, 'pf-b', 350, 190, 400, 260, (120, 60, 200))),
        S(8, 's-top', 450, 230, 300, 200, 'ED7D31'),
        PF(s1, 9, 'pf-root', 520, 280, 300, 180, (0, 200, 220)))
    s2 = blank(p)
    put(s2, S(10, 's-under', 60, 60, 700, 400, '2E75B6'),
        G(11, 'G-outer', 120, 110, 500, 300, G(12, 'G-inner', 120, 110, 500, 300, PF(s2, 13, 'pf-deep', 120, 110, 500, 300, (30, 160, 60)))),
        S(14, 's-over', 300, 180, 300, 200, 'ED7D31'),
        G(15, 'M', 400, 220, 400, 250, PF(s2, 16, 'pf-m1', 400, 220, 400, 250, (120, 60, 200)), S(17, 's-m2', 500, 260, 300, 200, 'C00000')),
        G(18, 'W-pic', 450, 120, 300, 200, I(s2, 19, 'i-sole', 450, 120, 300, 200, (255, 0, 160))),
        S(20, 's-last', 560, 150, 260, 200, '1F3864'))
    s3 = blank(p)
    put(s3, S(21, 's-base', 60, 60, 700, 420, '2E75B6'),
        G(22, 'G-mix', 120, 110, 560, 330, S(23, 's-x', 120, 110, 300, 200, 'C00000'), G(24, 'W-in', 200, 150, 400, 250, PF(s3, 25, 'pf-in', 200, 150, 400, 250, (30, 160, 60))), S(26, 's-y', 300, 200, 380, 240, 'ED7D31')),
        S(27, 's-after', 500, 300, 300, 160, '1F3864'))
    s4 = blank(p)
    alt = lambda c, f: '<mc:AlternateContent><mc:Choice Requires="p14">' + c + '</mc:Choice><mc:Fallback>' + f + '</mc:Fallback></mc:AlternateContent>'
    put(s4, S(30, 's-1', 100, 100, 400, 300, '2E75B6'),
        alt(G(31, 'W-alt', 200, 150, 400, 250, PF(s4, 32, 'pf-alt', 200, 150, 400, 250, (30, 160, 60))), G(31, 'W-alt-f', 200, 150, 400, 250, PF(s4, 32, 'pf-alt-f', 200, 150, 400, 250, (90, 90, 90)))),
        S(33, 's-2', 300, 200, 400, 250, 'ED7D31'))
    s5 = blank(p)
    hidden = PF(s5, 42, 'pf-h', 200, 150, 400, 250, (30, 160, 60)).replace('name="pf-h"/>', 'name="pf-h" hidden="1"/>')
    put(s5, S(40, 's-h1', 100, 100, 400, 300, '2E75B6'), G(41, 'W-h', 200, 150, 400, 250, hidden), S(43, 's-h2', 300, 200, 400, 250, 'ED7D31'))
    s6 = blank(p)
    one = lambda c: '<mc:AlternateContent><mc:Choice Requires="p14">' + c + '</mc:Choice></mc:AlternateContent>'
    put(s6, S(50, 's-c1', 100, 100, 400, 300, '2E75B6'), one(PF(s6, 51, 'pf-c', 200, 150, 400, 250, (30, 160, 60))), S(52, 's-c2', 300, 200, 400, 250, 'ED7D31'))
    p.save(OUT + 'n3-wrapped.pptx'); print('wrote n3-wrapped.pptx')


if __name__ == '__main__':
    make()
