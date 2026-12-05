"""Native N3 (images): ground truth for ordering ORIGINAL PICTURES against text, shapes and other pictures (tests/native-layers-images.mjs).
Run from the repo root:  python3 tests/make_fixture_n3img.py   (needs python-pptx; reuses the raw-XML builders of make_fixture_p31.py).

n3-images.pptx   13.33 x 7.5 in (960 x 540 pt). Frames are in POINTS. Every element is an UNROTATED, OPAQUE rectangle of ONE flat colour, so the colour of any pixel names the element drawn there
(pictures are one-colour PNGs). Document order = z order (first = lowest). Names: i-* = picture (p:pic), s-* = shape, t-* = text box (with a solid fill), g-* = group.
  Slide 1  flat stack, all overlapping around (380..560, 240..330):   i-bg (2), s-a (3), i-b (4), t-1 (5), i-c (6), s-d (7), i-e (8)
  Slide 2  groups with pictures:  i-root0 (10), grp-A (11) = [ i-a1 (12), s-a2 (13), grp-in (14) = [ i-n1 (15), s-n2 (16), i-n3 (17) ], i-a3 (18) ], s-top (19), i-root1 (20)
  Slide 3  ids that are not unique: i-dup1 (5), s-dup (5, a shape with the same id), i-dup2 (5), and a picture with NO id attribute (i-noid), then s-last (9)
  Slide 4  a picture placeholder (p:pic with <p:ph type="pic">, position from the layout) between a shape and a picture
  Slide 5  a picture inside mc:AlternateContent between shapes:  s-1 (30), AlternateContent [ i-alt (31) ], s-2 (32), i-after (33)
  Slide 6  pictures moved apart: two pictures with no overlap and a shape (the buttons still go past them: no overlap logic)
"""
import os, sys, tempfile
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from make_fixture_p31 import (X, put, png, sp, tbox, grp, para, run, SOLID, new_deck, blank, xfrm, OUT)

P = lambda pt: int(round(pt * 12700))
NOLINE = '<a:ln><a:noFill/></a:ln>'
D = tempfile.mkdtemp()


def box(x, y, w, h): return P(x), P(y), P(w), P(h)


def S(id, name, x, y, w, h, color): return sp(id, name, *box(x, y, w, h), fill=SOLID(color), ln=NOLINE)


def T(id, name, x, y, w, h, color):  # a text box with a SOLID fill (so its pixels are one colour too); the one letter sits in its top-left corner
    return tbox(id, name, *box(x, y, w, h), para(run('T', 8, color=color)), fill=SOLID(color))


def G(id, name, x, y, w, h, *kids): return grp(id, name, *box(x, y, w, h), (P(x), P(y), P(w), P(h)), *kids)


_rid = {}


def rid_of(slide, rgb):
    """The relationship id of a one-colour PNG on `slide` (one image part per colour)."""
    f = os.path.join(D, 'c%02x%02x%02x.png' % rgb)
    if not os.path.exists(f): open(f, 'wb').write(png(rgb, 16, 16))
    return slide.part.get_or_add_image_part(f)[1]


def I(slide, id, name, x, y, w, h, rgb, id_attr=True):
    r = rid_of(slide, rgb)
    cid = f'id="{id}" ' if id_attr else ''
    return (f'<p:pic><p:nvPicPr><p:cNvPr {cid}name="{name}"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="{r}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>'
            f'<p:spPr>{xfrm(*box(x, y, w, h))}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>')


def make():
    p = new_deck()
    # ---- slide 1: flat ----
    s1 = blank(p)
    put(s1, I(s1, 2, 'i-bg', 100, 100, 700, 340, (200, 30, 30)), S(3, 's-a', 200, 150, 400, 250, '2E75B6'), I(s1, 4, 'i-b', 300, 180, 300, 200, (30, 160, 60)),
        T(5, 't-1', 350, 200, 300, 120, 'FFC000'), I(s1, 6, 'i-c', 380, 220, 300, 180, (120, 60, 200)), S(7, 's-d', 420, 240, 300, 150, 'ED7D31'), I(s1, 8, 'i-e', 460, 260, 200, 200, (0, 200, 220)))
    # ---- slide 2: groups with pictures ----
    s2 = blank(p)
    put(s2, I(s2, 10, 'i-root0', 40, 40, 600, 400, (180, 180, 40)),
        G(11, 'grp-A', 100, 100, 500, 300,
          I(s2, 12, 'i-a1', 110, 110, 220, 160, (30, 30, 200)), S(13, 's-a2', 200, 140, 200, 160, 'C00000'),
          G(14, 'grp-in', 220, 160, 300, 200, I(s2, 15, 'i-n1', 230, 170, 160, 120, (255, 0, 160)), S(16, 's-n2', 280, 200, 160, 120, '00B050'), I(s2, 17, 'i-n3', 330, 230, 160, 110, (90, 90, 90))),
          I(s2, 18, 'i-a3', 300, 120, 200, 200, (0, 120, 120))),
        S(19, 's-top', 380, 200, 300, 160, '1F3864'), I(s2, 20, 'i-root1', 450, 150, 250, 250, (255, 140, 0)))
    # ---- slide 3: duplicate ids and a picture with no id ----
    s3 = blank(p)
    put(s3, I(s3, 5, 'i-dup1', 100, 100, 400, 300, (200, 30, 30)), S(5, 's-dup', 200, 150, 400, 300, '2E75B6'), I(s3, 5, 'i-dup2', 300, 200, 400, 250, (30, 160, 60)),
        I(s3, 0, 'i-noid', 400, 250, 300, 200, (120, 60, 200), id_attr=False), S(9, 's-last', 450, 280, 300, 200, 'ED7D31'))
    # ---- slide 4: a picture placeholder ----
    lay = next((l for l in p.slide_layouts if any(ph.placeholder_format.type is not None and 'PICTURE' in str(ph.placeholder_format.type) for ph in l.placeholders)), None)
    s4 = p.slides.add_slide(lay or p.slide_layouts[6])
    for ph in list(s4.placeholders):
        if 'PICTURE' not in str(ph.placeholder_format.type): ph._element.getparent().remove(ph._element)
    phs = [ph for ph in s4.placeholders if 'PICTURE' in str(ph.placeholder_format.type)]
    if phs:
        f = os.path.join(D, 'ph.png'); open(f, 'wb').write(png((10, 120, 10), 16, 16)); phs[0].insert_picture(f)
    tree = s4.shapes._spTree
    put(s4, S(40, 's-under', 60, 60, 500, 380, '4472C4'))
    tree.insert(2, tree[-1])  # (the shape goes BELOW the placeholder picture: document order = z order)
    put(s4, I(s4, 41, 'i-over', 200, 160, 300, 200, (255, 0, 160)))
    # ---- slide 5: a picture inside alternate content ----
    s5 = blank(p)
    alt = lambda c, f: '<mc:AlternateContent><mc:Choice Requires="p14">' + c + '</mc:Choice><mc:Fallback>' + f + '</mc:Fallback></mc:AlternateContent>'
    put(s5, S(30, 's-1', 100, 100, 400, 300, '2E75B6'), alt(I(s5, 31, 'i-alt', 200, 150, 400, 250, (30, 160, 60)), I(s5, 31, 'i-alt-f', 200, 150, 400, 250, (90, 90, 90))),
        S(32, 's-2', 300, 200, 400, 250, 'ED7D31'), I(s5, 33, 'i-after', 400, 250, 300, 200, (120, 60, 200)))
    # ---- slide 6: pictures with no overlap ----
    s6 = blank(p)
    put(s6, I(s6, 60, 'i-left', 60, 100, 250, 200, (200, 30, 30)), I(s6, 61, 'i-right', 600, 100, 250, 200, (30, 160, 60)), S(62, 's-mid', 330, 300, 250, 150, '2E75B6'))
    p.save(OUT + 'n3-images.pptx'); print('wrote n3-images.pptx')


if __name__ == '__main__':
    make()
