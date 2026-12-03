"""Native N3 fixture: ground truth for layers & ordering of ORIGINAL elements (tests/native-layers.mjs).
Run from the repo root:  python3 tests/make_fixture_n3.py   (needs python-pptx; reuses the raw-XML builders of make_fixture_p31.py).

n3-layers.pptx   13.33 x 7.5 in (960 x 540 pt). Frames are in POINTS (1 pt = 1 px at scale 1). Every id is written out; document order = z order (first = lowest).
  Slide 1  flat stack, everything overlaps around (350..450, 200..300):
           f-red (2), f-blue (3, ellipse), f-green (4), f-hidden (5, hidden="1"), f-pic (6, picture), f-text (7, text box), f-line (8, a 1 pt connector across them), f-top (9)
  Slide 2  groups:   g-bg (10)
                     grp-outer (11) = [ o-1 (12), grp-inner (13) = [ i-1 (14), i-2 (15), i-3 (16) ], o-2 (17) ]
                     g-top (18)    grp-single (19) = [ single (20) ]    grp-hid (21) = [ h-1 (22, hidden) ]
                     grp-two (23) = [ two-a (24), two-b (25) ]    grp-scaled (26, child space 150 x 100 on 300 x 200) = [ sc-a (27), sc-b (28) ]
  Slide 3  odd structures:  a1 (30), AlternateContent (Choice alt-c / Fallback alt-f, both id 31), a2 (32),
                     grp-alt (40) = [ x1 (41), AlternateContent (Choice xalt-c / Fallback xalt-f, both id 42), x2 (43) ],
                     a content part with no position (no id), orphan-placeholder (44, a placeholder nothing gives a position to), smartart-synthetic (45, drawn as a labelled box), a3 (46)
  Slide 4  a single element: only (50)
  Slide 5  two elements: two-1 (60), two-2 (61), no overlap
"""
import os, sys, tempfile
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from make_fixture_p31 import (X, put, png, sp, tbox, grp, cxn, para, run, SOLID, LINE, new_deck, blank, xfrm, OUT)

P = lambda pt: int(round(pt * 12700))
NOLINE = '<a:ln><a:noFill/></a:ln>'


def box(x, y, w, h): return P(x), P(y), P(w), P(h)


def S(id, name, x, y, w, h, color, prst='rect', hidden=False):
    s = sp(id, name, *box(x, y, w, h), prst=prst, fill=SOLID(color), ln=NOLINE)
    return s.replace(f'name="{name}"/>', f'name="{name}" hidden="1"/>', 1) if hidden else s


def G(id, name, x, y, w, h, ch, *kids):
    return grp(id, name, *box(x, y, w, h), tuple(P(v) for v in ch), *kids)


def make():
    p = new_deck(); d = tempfile.mkdtemp()

    # ---------------- slide 1: a flat stack ----------------
    s1 = blank(p)
    put(s1, S(2, 'f-red', 100, 100, 300, 200, 'E03C31'), S(3, 'f-blue', 200, 150, 300, 200, '2E75B6', 'ellipse'), S(4, 'f-green', 300, 120, 300, 200, '70AD47'),
        S(5, 'f-hidden', 250, 130, 300, 200, '7F7F7F', hidden=True))
    img = os.path.join(d, 'pic.png'); open(img, 'wb').write(png((120, 60, 200), 80, 60))
    pic = s1.shapes.add_picture(img, *box(350, 180, 200, 150))
    pic._element.nvPicPr.cNvPr.set('id', '6'); pic._element.nvPicPr.cNvPr.set('name', 'f-pic')
    put(s1, tbox(7, 'f-text', *box(150, 250, 350, 60), para(run('Overlap', 24, color='000000'))),
        cxn(8, 'f-line', *box(120, 220, 500, 0)),
        S(9, 'f-top', 450, 160, 250, 180, 'ED7D31'))

    # ---------------- slide 2: groups ----------------
    s2 = blank(p)
    put(s2,
        S(10, 'g-bg', 60, 60, 700, 400, 'D9D9D9'),
        G(11, 'grp-outer', 100, 100, 500, 300, (100, 100, 500, 300),
          S(12, 'o-1', 110, 110, 200, 150, '4472C4'),
          G(13, 'grp-inner', 200, 150, 300, 200, (200, 150, 300, 200),
            S(14, 'i-1', 210, 160, 150, 120, 'FFC000'), S(15, 'i-2', 260, 200, 150, 120, '7030A0', 'ellipse'), S(16, 'i-3', 310, 240, 150, 100, '00B0F0')),
          S(17, 'o-2', 350, 120, 200, 200, 'C00000')),
        S(18, 'g-top', 400, 200, 300, 200, '1F3864'),
        G(19, 'grp-single', 50, 300, 120, 100, (50, 300, 120, 100), S(20, 'single', 50, 300, 120, 100, 'C55A11')),
        G(21, 'grp-hid', 700, 60, 100, 100, (700, 60, 100, 100), S(22, 'h-1', 700, 60, 100, 100, 'A5A5A5', hidden=True)),
        G(23, 'grp-two', 620, 300, 250, 150, (620, 300, 250, 150), S(24, 'two-a', 620, 300, 150, 100, '00B050'), S(25, 'two-b', 700, 350, 170, 100, 'FF0066')),
        G(26, 'grp-scaled', 600, 60, 300, 200, (0, 0, 150, 100), S(27, 'sc-a', 0, 0, 100, 80, '5B9BD5'), S(28, 'sc-b', 50, 20, 100, 80, 'A9D18E')))

    # ---------------- slide 3: odd structures ----------------
    s3 = blank(p)
    alt = lambda cid, fid, c, f: ('<mc:AlternateContent><mc:Choice Requires="p14">' + c + '</mc:Choice><mc:Fallback>' + f + '</mc:Fallback></mc:AlternateContent>')
    put(s3,
        S(30, 'a1', 100, 100, 250, 200, '4472C4'),
        alt(31, 31, S(31, 'alt-c', 150, 150, 250, 200, 'C55A11', 'roundRect'), S(31, 'alt-f', 150, 150, 250, 200, '7F7F7F', 'ellipse')),
        S(32, 'a2', 200, 200, 250, 200, '70AD47'),
        G(40, 'grp-alt', 500, 80, 300, 300, (500, 80, 300, 300),
          S(41, 'x1', 500, 80, 150, 150, 'FFC000'),
          alt(42, 42, S(42, 'xalt-c', 550, 130, 150, 150, 'C00000', 'roundRect'), S(42, 'xalt-f', 550, 130, 150, 150, '7F7F7F', 'ellipse')),
          S(43, 'x2', 600, 180, 150, 150, '00B0F0')),
        '<p:contentPart r:id="rId95"/>',
        '<p:sp><p:nvSpPr><p:cNvPr id="44" name="orphan-placeholder"/><p:cNvSpPr/><p:nvPr><p:ph type="hdr" idx="77"/></p:nvPr></p:nvSpPr><p:spPr/>'
        '<p:txBody><a:bodyPr/><a:p><a:r><a:rPr lang="en-US" sz="1800"/><a:t>Orphan</a:t></a:r></a:p></p:txBody></p:sp>',
        f'<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="45" name="smartart-synthetic"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>{xfrm(*box(100, 350, 200, 120), tag="p:xfrm")}'
        '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/diagram"><dgm:relIds xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram" r:dm="rId90" r:lo="rId91" r:qs="rId92" r:cs="rId93"/></a:graphicData></a:graphic></p:graphicFrame>',
        S(46, 'a3', 250, 320, 200, 120, 'ED7D31'))

    # ---------------- slides 4 and 5 ----------------
    s4 = blank(p); put(s4, S(50, 'only', 300, 200, 300, 150, '4472C4'))
    s5 = blank(p); put(s5, S(60, 'two-1', 100, 200, 250, 150, '4472C4'), S(61, 'two-2', 500, 200, 250, 150, 'ED7D31'))
    p.save(OUT + 'n3-layers.pptx'); print('wrote n3-layers.pptx')


if __name__ == '__main__':
    make()
