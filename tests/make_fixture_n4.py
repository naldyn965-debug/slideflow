"""Native N4 (duplicating ORIGINAL elements): ground truth for tests/native-duplicate.mjs.  Run from the repo root:  python3 tests/make_fixture_n4.py   (needs python-pptx + lxml; reuses the raw-XML builders of make_fixture_p31.py).

n4-duplicate.pptx   13.33 x 7.5 in (960 x 540 pt). Frames in POINTS. Names say what each element is for.
  Slide 1  flat elements:  t-text (2, rotated, Arabic paragraph, TWO runs sharing one external hyperlink relationship, an a16:creationId), s-rect (3, rotated + flipH), s-ell (4, flipV), pic-a (5, p:pic with a crop, rotated), pf-free (6, FREEFORM with a picture fill),
           cx-ab (7, connector attached to 3 and 4), s-hid (8, hidden), pic-s1 / pic-s2 (9, 10: two pictures that share ONE relationship id), s-line (11, a line with no fill)
  Slide 2  groups:  G-outer (20, scaled child space + rotation) = [ g-text (21), W-pic (22) = [ pf-wrapped (23) ], G-inner (24) = [ g-rect (25), g-pic (26), g-cxn (27: attached to 25 inside, and to 30 OUTSIDE the group) ] ],
           s-after (30), W-top (31) = [ pf-top (32) ] (a wrapped picture at the slide's own level), W-img (33) = [ i-sole (34) ], G-fill (40, solid group fill) = [ gf-child (41, grpFill), gf-other (42) ],
           G-shear (50, uneven scale + rotation) = [ sh-a (51), sh-b (52, rotated: skewed by the group) ], G-flip (65, flipH + rotation 20, scale 0.5) = [ fl-a (66, rot 15 + flipV), fl-b (67, text, rot -20) ], G-two (60) = [ tw-a (61, text), tw-b (62, picture-filled shape) ] (a plain group with two children)
  Slide 3  refused:  tbl (table), cht (chart), alt (mc:AlternateContent with a shape in both branches), pic-miss (picture whose relationship is missing), pic-vid (picture with a video relationship),
           G-tbl (group that holds a table), nogeom (group with no transform)
  Slide 4  placeholders:  Title and Content layout: the title (own position inherited from the layout), the body with two paragraphs
  Slide 5  empty slide (no elements): nothing selectable
"""
import os, sys, tempfile
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from make_fixture_p31 import (X, put, png, sp, grp, cxn, SOLID, LINE, new_deck, blank, xfrm, tbox, para, run, body, OUT)
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.util import Emu
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE

P = lambda pt: int(round(pt * 12700))
NOLINE = '<a:ln><a:noFill/></a:ln>'
D = tempfile.mkdtemp()


def box(x, y, w, h): return P(x), P(y), P(w), P(h)


def S(id, name, x, y, w, h, color, **k): return sp(id, name, *box(x, y, w, h), fill=SOLID(color), ln=NOLINE, **k)


def rid_of(slide, rgb):
    f = os.path.join(D, 'c%02x%02x%02x.png' % rgb)
    if not os.path.exists(f): open(f, 'wb').write(png(rgb, 16, 16))
    return slide.part.get_or_add_image_part(f)[1]


def blip(rid, extra=''): return f'<a:blip r:embed="{rid}"/>{extra}'


def PF(rid, id, name, x, y, w, h, hidden=False, geom=None, rot=0):
    fill = f'<a:blipFill>{blip(rid)}<a:stretch><a:fillRect/></a:stretch></a:blipFill>'
    s = sp(id, name, *box(x, y, w, h), fill=fill, ln=NOLINE, geom=geom, rot=rot)
    return s.replace(f'name="{name}"/>', f'name="{name}" hidden="1"/>') if hidden else s


def PIC(rid, id, name, x, y, w, h, rot=0, crop='', link=False, extra_nv=''):
    a = f' rot="{int(rot * 60000)}"' if rot else ''
    return (f'<p:pic><p:nvPicPr><p:cNvPr id="{id}" name="{name}"/><p:cNvPicPr/><p:nvPr>{extra_nv}</p:nvPr></p:nvPicPr><p:blipFill><a:blip r:embed="{rid}"/>{crop}<a:stretch><a:fillRect/></a:stretch></p:blipFill>'
            f'<p:spPr><a:xfrm{a}><a:off x="{P(x)}" y="{P(y)}"/><a:ext cx="{P(w)}" cy="{P(h)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>')


def G(id, name, x, y, w, h, ch, *kids, rot=0, extra='', fh=False, fv=False):
    g = grp(id, name, *box(x, y, w, h), tuple(P(v) for v in ch), *kids, rot=rot, fh=fh, fv=fv)
    return g.replace('</p:grpSpPr>', extra + '</p:grpSpPr>') if extra else g


FREEFORM = ('<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l="0" t="0" r="r" b="b"/><a:pathLst><a:path w="100" h="100"><a:moveTo><a:pt x="0" y="100"/></a:moveTo>'
            '<a:lnTo><a:pt x="50" y="0"/></a:lnTo><a:lnTo><a:pt x="100" y="100"/></a:lnTo><a:close/></a:path></a:pathLst></a:custGeom>')


def make():
    p = new_deck()
    # ---------------- slide 1
    s1 = blank(p)
    hl = s1.part.relate_to('https://example.com/n4', RT.HYPERLINK, is_external=True)
    shared = rid_of(s1, (30, 160, 60))
    put(s1,
        tbox(2, 't-text', *box(60, 40, 300, 80), para(run('Duplicate me ', sz=20, b=1, color='1F3864'), run('link', sz=20, extra=f'<a:hlinkClick r:id="{hl}"/>'), run(' and again', sz=20, extra=f'<a:hlinkClick r:id="{hl}"/>')),
             para(run('مرحبا بالعالم', sz=18, lang='ar-SA', cs='Arial'), rtl=1, algn='r'), rot=15, fill=SOLID('FFF2CC')).replace('name="t-text"/>', 'name="t-text"><a:extLst><a:ext uri="{FF2B5EF4-FFF2-40B4-BE49-F238E27FC236}"><a16:creationId xmlns:a16="http://schemas.microsoft.com/office/drawing/2014/main" id="{11111111-2222-3333-4444-555555555555}"/></a:ext></a:extLst></p:cNvPr>'),
        S(3, 's-rect', 420, 60, 180, 100, 'C00000', rot=30, fh=True),
        S(4, 's-ell', 660, 60, 160, 120, '2E75B6', prst='ellipse', fv=True),
        PIC(rid_of(s1, (120, 60, 200)), 5, 'pic-a', 60, 200, 200, 130, rot=10, crop='<a:srcRect l="10000" t="5000" r="10000" b="5000"/>'),
        PF(rid_of(s1, (0, 200, 220)), 6, 'pf-free', 300, 200, 200, 160, geom=FREEFORM, rot=20),
        (f'<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="7" name="cx-ab"/><p:cNvCxnSpPr><a:stCxn id="3" idx="2"/><a:endCxn id="4" idx="1"/></p:cNvCxnSpPr><p:nvPr/></p:nvCxnSpPr>'
         f'<p:spPr>{xfrm(*box(600, 110, 60, 10))}<a:prstGeom prst="straightConnector1"><a:avLst/></a:prstGeom>{LINE("C00000", 28575)}</p:spPr></p:cxnSp>'),
        S(8, 's-hid', 600, 300, 100, 60, 'ED7D31').replace('name="s-hid"/>', 'name="s-hid" hidden="1"/>'),
        PIC(shared, 9, 'pic-s1', 560, 380, 160, 100), PIC(shared, 10, 'pic-s2', 740, 380, 160, 100),
        sp(11, 's-line', *box(60, 400, 300, 0), fill='<a:noFill/>', ln=LINE('333333', 38100), prst='line'))
    # ---------------- slide 2
    s2 = blank(p)
    put(s2,
        G(20, 'G-outer', 80, 60, 480, 300, (0, 0, 960, 600),
          tbox(21, 'g-text', *box(0, 0, 400, 120), para(run('Inside a group', sz=24))),
          G(22, 'W-pic', 0, 150, 300, 200, (0, 150, 300, 200), PF(rid_of(s2, (30, 160, 60)), 23, 'pf-wrapped', 0, 150, 300, 200)),
          G(24, 'G-inner', 450, 100, 400, 300, (450, 100, 400, 300),
            S(25, 'g-rect', 450, 100, 200, 120, 'C00000'),
            PIC(rid_of(s2, (255, 0, 160)), 26, 'g-pic', 680, 120, 160, 100),
            (f'<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="27" name="g-cxn"/><p:cNvCxnSpPr><a:stCxn id="25" idx="3"/><a:endCxn id="30" idx="1"/></p:cNvCxnSpPr><p:nvPr/></p:nvCxnSpPr>'
             f'<p:spPr>{xfrm(*box(650, 160, 30, 10))}<a:prstGeom prst="straightConnector1"><a:avLst/></a:prstGeom>{LINE("333333", 19050)}</p:spPr></p:cxnSp>'))
          , rot=10),
        S(30, 's-after', 620, 80, 160, 100, 'ED7D31'),
        G(31, 'W-top', 620, 220, 280, 160, (620, 220, 280, 160), PF(rid_of(s2, (90, 200, 90)), 32, 'pf-top', 620, 220, 280, 160, geom=FREEFORM)),
        G(33, 'W-img', 620, 400, 200, 110, (620, 400, 200, 110), PIC(rid_of(s2, (255, 200, 0)), 34, 'i-sole', 620, 400, 200, 110)),
        G(40, 'G-fill', 60, 400, 240, 110, (60, 400, 240, 110), S(41, 'gf-child', 60, 400, 100, 110, '000000').replace(SOLID('000000'), '<a:grpFill/>'), S(42, 'gf-other', 180, 400, 120, 110, '2E75B6'), extra=SOLID('70AD47')),
        G(50, 'G-shear', 330, 380, 240, 120, (0, 0, 100, 100), S(51, 'sh-a', 0, 0, 60, 60, 'C00000'), S(52, 'sh-b', 40, 40, 60, 60, '2E75B6', rot=20), rot=30),
        G(65, 'G-flip', 700, 180, 200, 120, (0, 0, 400, 240), S(66, 'fl-a', 20, 20, 160, 100, 'C00000', rot=15, fv=True), tbox(67, 'fl-b', *box(200, 100, 160, 100), para(run('flip', sz=14)), rot=-20), rot=20, fh=True),
        G(60, 'G-two', 20, 20, 40, 40, (20, 20, 40, 40), tbox(61, 'tw-a', *box(20, 20, 20, 20), para(run('a', sz=8))), PF(rid_of(s2, (10, 10, 200)), 62, 'tw-b', 40, 40, 20, 20)))
    # ---------------- slide 3 (refused)
    s3 = blank(p)
    cd = CategoryChartData(); cd.categories = ['a', 'b']; cd.add_series('s', (1, 2))
    s3.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Emu(P(500)), Emu(P(40)), Emu(P(300)), Emu(P(200)), cd).name = 'cht'
    s3.shapes.add_table(2, 2, Emu(P(60)), Emu(P(40)), Emu(P(300)), Emu(P(100))).name = 'tbl'
    vid = s3.part.relate_to('file:///movie.mp4', RT.VIDEO, is_external=True)
    alt = lambda c, f: '<mc:AlternateContent><mc:Choice Requires="p14">' + c + '</mc:Choice><mc:Fallback>' + f + '</mc:Fallback></mc:AlternateContent>'
    tx = s3.shapes[1]._element  # (the table's graphic frame, copied into a group below)
    import copy as _copy
    tblcopy = _copy.deepcopy(tx)
    nogeom = '<p:grpSp><p:nvGrpSpPr><p:cNvPr id="90" name="nogeom"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>' + S(91, 'ng-child', 600, 300, 80, 60, '2E75B6') + '</p:grpSp>'
    put(s3,
        alt(S(70, 'alt', 60, 200, 200, 100, '2E75B6'), S(70, 'alt-f', 60, 200, 200, 100, '999999')),
        PIC('rId99', 71, 'pic-miss', 300, 200, 150, 100),
        PIC(rid_of(s3, (200, 0, 0)), 72, 'pic-vid', 480, 260, 150, 100, extra_nv=f'<a:videoFile r:link="{vid}"/>'),
        nogeom)
    g = X(G(80, 'G-tbl', 60, 340, 300, 150, (60, 340, 300, 150), S(81, 'gt-rect', 60, 340, 100, 100, 'C00000')))
    tblcopy.nvGraphicFramePr.cNvPr.set('id', '82'); tblcopy.nvGraphicFramePr.cNvPr.set('name', 'gt-tbl'); g.append(tblcopy)
    s3.shapes._spTree.append(g)
    # ---------------- slide 4 (placeholders)
    s4 = p.slides.add_slide(p.slide_layouts[1])
    s4.shapes.title.text = 'Placeholder title'
    s4.placeholders[1].text_frame.text = 'First point'
    s4.placeholders[1].text_frame.add_paragraph().text = 'Second point'
    # ---------------- slide 5 (empty)
    blank(p)
    p.save(OUT + 'n4-duplicate.pptx')
    print('wrote', OUT + 'n4-duplicate.pptx')


if __name__ == '__main__':
    make()
