"""Native N2 fixture: ground truth for deleting ORIGINAL elements (tests/native-delete.mjs).
Run from the repo root:  python3 tests/make_fixture_n2.py   (needs python-pptx; reuses the raw-XML builders of make_fixture_p31.py).

n2-delete.pptx   13.33 x 7.5 in (960 x 540 pt). Frames are in POINTS (1 pt = 1 px at scale 1). Every id is written out, so the tests know what refers to what.
  Slide 1  box-a (id 2), box-b (3), box-c (4) in a row at y = 60
           conn-ab (5): a:stCxn id 2 idx 3, a:endCxn id 3 idx 1      conn-bc (6): stCxn 3, endCxn 4      conn-free (7): attached to nothing
           conn-a-down (8): stCxn id 2 idx 2 only (a free end)
           grp-outer (10) = outer-a (11), grp-inner (12) = [inner-a (13), inner-b (14)], conn-in-group (15): stCxn 11, endCxn 13      (a group in a group, a connector inside a group)
           grp-single (20) = [single-child (21)]                    deleting its only child leaves the group empty
           pic-shared-1 (30) and pic-shared-2 (31): the SAME image relationship;  pic-own (32): a relationship of its own
           note (40): a text box with a hyperlink run (its own relationship, r:id)
           p:timing: effects on shape 2 and shape 40 (p:spTgt) and a p:bldLst naming both (p:bldP)
  Slide 2  grp-alt (50) = [ mc:AlternateContent (Choice alt-c / Fallback alt-f, both id 51) ]   conn-to-alt (52): endCxn id 51 (outside the group)
           dup-a (60) and dup-b (60, the very same id: the scene calls it #60~2)   conn-dup (61): endCxn id 60
           p:timing: an effect and a build entry on shape id 60 (which two elements share)
           lone (70): referred to only by conn-self (71), a connector attached to it at BOTH ends
"""
import os, sys, tempfile
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from lxml import etree
from make_fixture_p31 import (X, put, png, sp, tbox, grp, cxn, para, run, SOLID, LINE, new_deck, blank, xfrm, OUT)

P = lambda pt: int(round(pt * 12700))
NOLINE = '<a:ln><a:noFill/></a:ln>'
NS_P = 'http://schemas.openxmlformats.org/presentationml/2006/main'
NS_A = 'http://schemas.openxmlformats.org/drawingml/2006/main'
NS_R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'


def box(x, y, w, h): return P(x), P(y), P(w), P(h)


def conn(id, name, x, y, w, h, st=None, end=None, color='C00000'):
    """A straight connector with optional a:stCxn / a:endCxn ((shape id, site index) pairs)."""
    c = (f'<a:stCxn id="{st[0]}" idx="{st[1]}"/>' if st else '') + (f'<a:endCxn id="{end[0]}" idx="{end[1]}"/>' if end else '')
    return (f'<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="{id}" name="{name}"/><p:cNvCxnSpPr>{c}</p:cNvCxnSpPr><p:nvPr/></p:nvCxnSpPr>'
            f'<p:spPr>{xfrm(P(x), P(y), P(w), P(h))}<a:prstGeom prst="straightConnector1"><a:avLst/></a:prstGeom>{LINE(color, 19050)}</p:spPr></p:cxnSp>')


def timing(*spids):
    """A small animation tree: one entrance effect per shape id, and the build list naming the same shapes."""
    effects = ''.join(
        f'<p:par><p:cTn id="{10 + 2 * n}" fill="hold"><p:stCondLst><p:cond delay="indefinite"/></p:stCondLst><p:childTnLst>'
        f'<p:par><p:cTn id="{11 + 2 * n}" presetID="1" presetClass="entr" presetSubtype="0" fill="hold" nodeType="clickEffect"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>'
        f'<p:set><p:cBhvr><p:cTn id="{40 + n}" dur="1" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst></p:cTn><p:tgtEl><p:spTgt spid="{s}"/></p:tgtEl>'
        f'<p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr><p:to><p:strVal val="visible"/></p:to></p:set>'
        f'</p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par>' for n, s in enumerate(spids))
    builds = ''.join(f'<p:bldP spid="{s}" grpId="0"/>' for s in spids)
    return (f'<p:timing xmlns:p="{NS_P}"><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst>'
            f'<p:seq concurrent="1" nextAc="seek"><p:cTn id="2" dur="indefinite" nodeType="mainSeq"><p:childTnLst>{effects}</p:childTnLst></p:cTn>'
            f'<p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst>'
            f'<p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst></p:seq>'
            f'</p:childTnLst></p:cTn></p:par></p:tnLst><p:bldLst>{builds}</p:bldLst></p:timing>')


def make():
    p = new_deck()
    d = tempfile.mkdtemp()

    # ---------------- slide 1 ----------------
    s1 = blank(p)
    put(s1,
        sp(2, 'box-a', *box(60, 60, 160, 80), fill=SOLID('4472C4'), ln=NOLINE),
        sp(3, 'box-b', *box(360, 60, 160, 80), fill=SOLID('ED7D31'), ln=NOLINE),
        sp(4, 'box-c', *box(660, 60, 160, 80), prst='ellipse', fill=SOLID('70AD47'), ln=NOLINE),
        conn(5, 'conn-ab', 220, 100, 140, 0, st=(2, 3), end=(3, 1)),
        conn(6, 'conn-bc', 520, 100, 140, 0, st=(3, 3), end=(4, 1)),
        conn(7, 'conn-free', 60, 200, 200, 0),
        conn(8, 'conn-a-down', 140, 140, 0, 50, st=(2, 2)),
        grp(10, 'grp-outer', *box(60, 260, 400, 220), (P(60), P(260), P(400), P(220)),
            sp(11, 'outer-a', *box(60, 260, 120, 80), fill=SOLID('00B0F0'), ln=NOLINE),
            grp(12, 'grp-inner', *box(200, 300, 200, 160), (P(200), P(300), P(200), P(160)),
                sp(13, 'inner-a', *box(200, 300, 90, 70), fill=SOLID('FFC000'), ln=NOLINE),
                sp(14, 'inner-b', *box(310, 390, 90, 70), prst='ellipse', fill=SOLID('7030A0'), ln=NOLINE)),
            conn(15, 'conn-in-group', 180, 300, 20, 0, st=(11, 3), end=(13, 1), color='1F3864')),
        grp(20, 'grp-single', *box(520, 260, 120, 100), (P(520), P(260), P(120), P(100)),
            sp(21, 'single-child', *box(520, 260, 120, 100), fill=SOLID('C00000'), ln=NOLINE)))
    # three pictures: the first two use the same image part through ONE relationship, the third has its own
    shared = os.path.join(d, 'shared.png'); open(shared, 'wb').write(png((200, 60, 60), 80, 80))
    own = os.path.join(d, 'own.png'); open(own, 'wb').write(png((60, 60, 200), 80, 80))
    for pid, nm, path, x, y in ((30, 'pic-shared-1', shared, 700, 260), (31, 'pic-shared-2', shared, 820, 260), (32, 'pic-own', own, 700, 360)):
        pic = s1.shapes.add_picture(path, *box(x, y, 100, 80))
        pic._element.nvPicPr.cNvPr.set('id', str(pid)); pic._element.nvPicPr.cNvPr.set('name', nm)
    # a text box with a hyperlink run: the hyperlink is a relationship of the slide that only this element uses
    note = tbox(40, 'note', *box(60, 500, 300, 30), para(run('See the site', 14)))
    put(s1, note)
    r = s1.part.relate_to('https://example.com/n2', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink', is_external=True)
    tree = s1.shapes._spTree
    for el in tree.iter(f'{{{NS_A}}}rPr'):
        parent_sp = el.getparent().getparent().getparent().getparent()
        if parent_sp.find(f'{{{NS_P}}}nvSpPr/{{{NS_P}}}cNvPr').get('name') == 'note':
            h = etree.SubElement(el, f'{{{NS_A}}}hlinkClick'); h.set(f'{{{NS_R}}}id', r)
    # animation: effects on shape 2 and shape 40, after clrMapOvr (the order the schema asks for)
    sld = s1._element
    clr = sld.find(f'{{{NS_P}}}clrMapOvr')
    t = etree.fromstring(timing(2, 40))
    if clr is not None: clr.addnext(t)
    else: sld.append(t)

    # ---------------- slide 2 ----------------
    s2 = blank(p)
    alt = ('<mc:AlternateContent><mc:Choice Requires="p14">' + sp(51, 'alt-c', *box(80, 120, 200, 100), prst='roundRect', fill=SOLID('C55A11'), ln=NOLINE) + '</mc:Choice>'
           '<mc:Fallback>' + sp(51, 'alt-f', *box(80, 120, 200, 100), prst='ellipse', fill=SOLID('7F7F7F'), ln=NOLINE) + '</mc:Fallback></mc:AlternateContent>')
    put(s2,
        grp(50, 'grp-alt', *box(60, 100, 300, 200), (P(60), P(100), P(300), P(200)), alt),
        conn(52, 'conn-to-alt', 360, 170, 100, 0, end=(51, 1)),
        sp(60, 'dup-a', *box(500, 100, 160, 80), fill=SOLID('2E75B6'), ln=NOLINE),
        sp(60, 'dup-b', *box(700, 100, 160, 80), fill=SOLID('A5A5A5'), ln=NOLINE),
        conn(61, 'conn-dup', 660, 140, 40, 0, end=(60, 1)),
        sp(70, 'lone', *box(500, 300, 160, 80), fill=SOLID('FFC000'), ln=NOLINE),
        conn(71, 'conn-self', 520, 400, 100, 0, st=(70, 0), end=(70, 2)))
    clr2 = s2._element.find(f'{{{NS_P}}}clrMapOvr')
    t2 = etree.fromstring(timing(60))   # an effect and a build entry that name the id the two dup shapes share
    if clr2 is not None: clr2.addnext(t2)
    else: s2._element.append(t2)
    p.save(OUT + 'n2-delete.pptx'); print('wrote n2-delete.pptx')


if __name__ == '__main__':
    make()
