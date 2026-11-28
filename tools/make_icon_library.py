#!/usr/bin/env python3
"""Generate js/data/icon-library.js (the Element Library's icons, Phase 3.2.7-C) from an installed Font Awesome Free package.

    npm i --no-save @fortawesome/fontawesome-free@7.3.1
    python3 tools/make_icon_library.py --fa node_modules/@fortawesome/fontawesome-free

Needs PyYAML (pip install pyyaml). Only the Solid style is used: one consistent style, one filled path per icon, recoloured with a fill.
The curated lists below pick the icons (names are Font Awesome's own, checked against the package: an unknown name stops the run).
Icons: Font Awesome Free 7.3.1 by Fonticons, Inc., licensed CC BY 4.0 (https://creativecommons.org/licenses/by/4.0/). The licence text is copied to
third_party/font-awesome/LICENSE.txt and the attribution is shown in the Element Library and in docs/PHASE-3.2.7C-ELEMENT-LIBRARY.md.
What this script changes: it keeps a subset of the icons and, per icon, only the path data, the view box, the label and the search terms; the path data is not altered, except that a path with overlapping contours is cut into separate parts (see split_groups; '|' separates the parts of `d`) so that it looks the same under either SVG fill rule.
"""
import argparse, json, math, os, re, shutil, sys
import yaml
from fontTools.pens.recordingPen import RecordingPen
from fontTools.svgLib.path import parse_path

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)

# (id, label, [Font Awesome icon names]). An icon may be listed in more than one category; the first one is its main category.
CATEGORIES = [
  ('symbols', 'Symbols', 'check check-double xmark plus minus circle-check circle-xmark circle-info circle-exclamation circle-question triangle-exclamation question exclamation star heart thumbs-up thumbs-down flag bookmark bell lightbulb bolt fire crown award trophy medal gem shield-halved ban infinity percent hashtag at asterisk certificate puzzle-piece wand-magic-sparkles rocket fingerprint key lock lock-open eye magnifying-glass bullseye flag-checkered quote-left quote-right'),
  ('arrows', 'Arrows', 'arrow-right arrow-left arrow-up arrow-down arrow-right-long arrow-left-long arrow-up-long arrow-down-long arrow-trend-up arrow-trend-down arrows-left-right arrows-up-down arrows-up-down-left-right arrow-rotate-right arrow-rotate-left arrows-rotate repeat shuffle share reply angle-right angle-left angle-up angle-down angles-right angles-left angles-up angles-down chevron-right chevron-left chevron-up chevron-down caret-right caret-left caret-up caret-down circle-arrow-right circle-arrow-left circle-arrow-up circle-arrow-down circle-chevron-right circle-chevron-left circle-chevron-up circle-chevron-down turn-up turn-down up-right-from-square download upload expand compress maximize minimize location-arrow arrow-pointer right-left up-down'),
  ('business', 'Business', 'briefcase building building-columns landmark handshake bullhorn bullseye business-time calendar-days clipboard-check clipboard-list folder folder-open file-lines file-contract id-card address-card signature scale-balanced stamp sitemap diagram-project network-wired ranking-star lightbulb puzzle-piece people-group user-tie timeline bars-progress list-check tags tag store industry warehouse globe earth-africa earth-americas earth-europe earth-asia building-user city'),
  ('charts', 'Charts & data', 'chart-line chart-bar chart-pie chart-column chart-area chart-simple chart-gantt square-poll-vertical square-poll-horizontal table table-columns table-list database hexagon-nodes circle-nodes magnifying-glass-chart arrow-trend-up arrow-trend-down percent ranking-star gauge gauge-high bars calculator sliders filter layer-group cubes cube boxes-stacked diagram-next diagram-predecessor diagram-successor'),
  ('people', 'People', 'user users user-group user-tie user-plus user-check user-gear user-graduate user-doctor user-nurse user-astronaut user-shield people-group people-arrows people-line person person-dress person-walking person-running person-chalkboard children child baby id-badge circle-user hands-holding-child handshake hand hands hand-fist hands-clapping thumbs-up face-smile face-meh face-frown face-laugh face-grin'),
  ('communication', 'Communication', 'envelope envelope-open envelope-open-text paper-plane comment comments comment-dots message phone phone-volume mobile-screen-button at bullhorn microphone microphone-lines video headset inbox share-nodes rss tower-cell quote-left quote-right language voicemail bell address-book podcast wifi satellite-dish tv newspaper blog'),
  ('education', 'Education', 'graduation-cap book book-open book-open-reader school chalkboard chalkboard-user person-chalkboard pencil pen pen-to-square pen-nib highlighter ruler ruler-combined compass-drafting calculator flask microscope atom dna globe earth-africa earth-americas lightbulb brain award medal clipboard-list list-check user-graduate palette music language bookmark book-bookmark laptop-code square-root-variable scroll school-flag apple-whole magnifying-glass puzzle-piece certificate'),
  ('nature', 'Nature & agriculture', 'leaf seedling tree wheat-awn tractor cow horse fish dove bugs bug frog worm paw feather feather-pointed droplet water wind sun cloud cloud-rain cloud-sun moon snowflake mountain mountain-sun volcano fire clover plant-wilt sun-plant-wilt hand-holding-droplet faucet-drip trowel carrot apple-whole lemon pepper-hot egg bottle-water recycle earth-africa globe tent campground binoculars person-hiking rainbow umbrella temperature-high jar-wheat'),
  ('science', 'Science & health', 'flask flask-vial vial vials microscope atom dna magnet bacteria virus biohazard radiation brain heart-pulse heart stethoscope syringe pills capsules tablets thermometer kit-medical briefcase-medical hospital user-doctor lungs bone tooth eye ear-listen hand-holding-medical bandage x-ray mortar-pestle prescription-bottle house-medical truck-medical wheelchair weight-scale staff-snake star-of-life droplet microchip robot satellite rocket meteor user-astronaut'),
  ('technology', 'Technology', 'laptop desktop display tablet-screen-button mobile-screen computer-mouse keyboard microchip server database hard-drive memory cloud cloud-arrow-up cloud-arrow-down wifi code terminal code-branch bug gear gears wrench screwdriver-wrench plug battery-full power-off qrcode barcode robot satellite-dish camera video headphones print floppy-disk sd-card shield-halved lock lock-open key fingerprint ethernet network-wired sitemap window-maximize tower-broadcast globe link share-nodes magnifying-glass bars toggle-on toggle-off sliders wand-magic-sparkles'),
  ('places', 'Places & travel', 'house house-chimney building city hospital school mosque store shop warehouse industry landmark monument tent location-dot location-pin map map-location-dot compass route signs-post car bus train plane ship sailboat truck bicycle motorcycle rocket taxi gas-pump suitcase suitcase-rolling passport hotel bed umbrella-beach mountain earth-africa globe flag-checkered road bridge anchor helicopter tower-observation ticket camera'),
  ('time', 'Time & calendar', 'clock stopwatch hourglass-half hourglass-end hourglass-start calendar calendar-days calendar-check calendar-plus calendar-day calendar-week calendar-minus alarm-clock bell business-time timeline clock-rotate-left arrows-rotate list-check'),
  ('money', 'Money & shopping', 'dollar-sign euro-sign sterling-sign yen-sign coins money-bill money-bill-wave money-bills credit-card wallet piggy-bank sack-dollar hand-holding-dollar chart-line cash-register receipt file-invoice-dollar scale-balanced percent tag tags cart-shopping bag-shopping basket-shopping gift store barcode vault circle-dollar-to-slot money-check-dollar file-invoice'),
  ('weather', 'Weather', 'sun moon cloud cloud-sun cloud-moon cloud-rain cloud-showers-heavy cloud-bolt snowflake wind temperature-high temperature-low umbrella rainbow smog tornado hurricane droplet water fire bolt meteor'),
  ('media', 'Media & music', 'play pause stop forward backward forward-step backward-step forward-fast backward-fast circle-play circle-pause circle-stop volume-high volume-low volume-xmark music microphone camera video film image images photo-film headphones podcast radio tv record-vinyl compact-disc guitar clapperboard ticket masks-theater gamepad palette paintbrush wand-magic-sparkles camera-retro expand compress'),
  ('shapes', 'Shapes', 'circle square diamond heart star hexagon octagon pentagon play certificate burst shapes cloud comment bookmark shield location-pin ticket-simple droplet moon bolt spiral crown caret-up flag circle-half-stroke slash lines-leaning cubes-stacked bars-staggered'),
]
# Icons that cannot be made independent of the fill rule (see split_groups) are left out; tools/check_icon_library.mjs finds them, tests/elements.mjs checks every icon again.
EXCLUDE = set()

def fmt(v):
  t = f'{v:.3f}'.rstrip('0').rstrip('.')
  return '0' if t in ('-0', '') else t

def contours(d):
  """SVG path data -> a list of contours, each a list of pen operations [(op, points)] from a moveTo to its closePath (relative commands and arcs are already resolved by fontTools)."""
  pen = RecordingPen(); parse_path(d, pen)
  out, cur = [], None
  for op, pts in pen.value:
    if op == 'moveTo': cur = [(op, pts)]; out.append(cur)
    elif cur is None: raise ValueError('path does not start with a move')
    elif op in ('lineTo', 'curveTo', 'qCurveTo'): cur.append((op, pts))
    elif op in ('closePath', 'endPath'): cur.append(('closePath', ()))
  return out

def flatten(c):
  """A contour -> a polyline (list of points): curves are sampled, which is plenty for the area and containment tests below."""
  pts, cur = [], None
  for op, p in c:
    if op == 'moveTo': cur = p[0]; pts.append(cur)
    elif op == 'lineTo': cur = p[0]; pts.append(cur)
    elif op == 'curveTo':
      (x0, y0), (x1, y1), (x2, y2), (x3, y3) = cur, *p
      for i in range(1, 17):
        t = i / 16; u = 1 - t
        pts.append((u**3*x0 + 3*u*u*t*x1 + 3*u*t*t*x2 + t**3*x3, u**3*y0 + 3*u*u*t*y1 + 3*u*t*t*y2 + t**3*y3))
      cur = p[2]
    elif op == 'qCurveTo' and len(p) == 2:
      (x0, y0), (x1, y1), (x2, y2) = cur, *p
      for i in range(1, 13):
        t = i / 12; u = 1 - t
        pts.append((u*u*x0 + 2*u*t*x1 + t*t*x2, u*u*y0 + 2*u*t*y1 + t*t*y2))
      cur = p[1]
    elif op == 'qCurveTo': raise ValueError('unsupported TrueType-style curve')
  return pts

def area(poly):
  return sum(poly[i][0]*poly[(i+1) % len(poly)][1] - poly[(i+1) % len(poly)][0]*poly[i][1] for i in range(len(poly))) / 2

def inside(poly, x, y):
  n, hit, j = len(poly), False, len(poly) - 1
  for i in range(n):
    xi, yi, xj, yj = *poly[i], *poly[j]
    if (yi > y) != (yj > y) and x < (xj - xi) * (y - yi) / (yj - yi) + xi: hit = not hit
    j = i
  return hit

def within(inner, outer):
  """Is the contour `inner` inside the polygon `outer`? A vote of several points of it (one point can sit on a shared edge)."""
  k = max(1, len(inner) // 8); pts = inner[::k][:8]
  return sum(1 for x, y in pts if inside(outer, x, y)) * 2 > len(pts)

def split_groups(d):
  """Path data -> a list of groups of contours such that every group is the same under the non-zero and the even-odd fill rule, and the groups drawn one over the other give the same picture as the whole path under non-zero.
  Font Awesome draws with non-zero winding and overlaps contours on purpose (a roof over a wall); PowerPoint (and other DrawingML renderers) may fill one <a:path> with even-odd, which would cut a hole where two contours overlap.
  So each contour is classified by the winding number just outside and just inside it (the sum of the directions of the contours around it): it is a solid part (filled inside, empty outside), a hole (the other way round) or
  redundant (filled on both sides, e.g. a shape inside a bigger one that goes the same way: dropped, it changes nothing). Every solid part is a group of its own (overlaps then simply add up); a hole joins the smallest solid
  part that contains it. Contours that cross each other (not nested) are not handled: tools/check_icon_library.mjs compares every result with the original and such icons are left out."""
  cs = contours(d); polys = [flatten(c) for c in cs]; ar = [area(p) for p in polys]
  if len(cs) < 2: return [cs]
  sg = [1 if a > 0 else -1 for a in ar]
  kind = []
  for i in range(len(cs)):
    w = sum(sg[j] for j in range(len(cs)) if j != i and within(polys[i], polys[j]))
    out_f, in_f = w != 0, (w + sg[i]) != 0
    kind.append('solid' if in_f and not out_f else 'hole' if out_f and not in_f else 'redundant')
  solid = [i for i in range(len(cs)) if kind[i] == 'solid']; groups = {i: [i] for i in solid}
  for h in (i for i in range(len(cs)) if kind[i] == 'hole'):
    owners = [i for i in solid if within(polys[h], polys[i])]
    if owners: groups[min(owners, key=lambda i: abs(ar[i]))].append(h)
  return [[cs[i] for i in groups[g]] for g in solid] or [cs]

def serialize(group, dx=0, dy=0):
  """Contours -> path data, every point moved by (dx, dy)."""
  out = []
  for c in group:
    for op, p in c:
      pts = ' '.join(fmt(x + dx) + ' ' + fmt(y + dy) for x, y in p)
      if op == 'moveTo': out.append('M' + pts)
      elif op == 'lineTo': out.append('L' + pts)
      elif op == 'curveTo': out.append('C' + pts)
      elif op == 'qCurveTo': out.append('Q' + pts)
      else: out.append('Z')
  return ''.join(out)

def frame(d, w, h):
  """Some Font Awesome glyphs reach a little outside their own view box (the star's top point is at y = -32). The selection frame of an inserted icon is the view box, so such a glyph is moved inside it and the
  view box is made big enough: returns (dx, dy, new width, new height); (0, 0, w, h) when the glyph is inside already."""
  pts = [p for c in contours(d) for p in flatten(c)]
  x0, x1, y0, y1 = min(x for x, _ in pts), max(x for x, _ in pts), min(y for _, y in pts), max(y for _, y in pts)
  e = 0.05
  ox0 = x0 - 0.1 if x0 < -e else 0; oy0 = y0 - 0.1 if y0 < -e else 0
  ox1 = x1 + 0.1 if x1 > w + e else w; oy1 = y1 + 0.1 if y1 > h + e else h
  return -ox0, -oy0, int(math.ceil(ox1 - ox0 - 1e-6)), int(math.ceil(oy1 - oy0 - 1e-6))

def main():
  ap = argparse.ArgumentParser()
  ap.add_argument('--fa', required=True, help='path of the @fortawesome/fontawesome-free package')
  ap.add_argument('--exclude-file', help='optional JSON list of icon names to leave out (written by the fill-rule check)')
  a = ap.parse_args()
  fa = a.fa
  meta = yaml.safe_load(open(os.path.join(fa, 'metadata/icons.yml'), encoding='utf-8'))
  pkg = json.load(open(os.path.join(fa, 'package.json'), encoding='utf-8'))
  solid = {f[:-4] for f in os.listdir(os.path.join(fa, 'svgs/solid')) if f.endswith('.svg')}
  excl = set(EXCLUDE)
  if a.exclude_file: excl |= set(json.load(open(a.exclude_file)))
  alias = {}
  for n, m in meta.items():
    for al in (m.get('aliases', {}) or {}).get('names', []) or []: alias[al] = n
  order, cats, missing = [], {}, []
  for cid, label, names in CATEGORIES:
    for n in names.split():
      if n in excl: continue
      n = n if n in solid else alias.get(n, n)
      if n not in solid or n not in meta: missing.append(f'{cid}:{n}'); continue
      if n not in cats: cats[n] = []; order.append(n)
      if cid not in cats[n]: cats[n].append(cid)
  if missing: sys.exit('unknown Font Awesome Solid icon names: ' + ', '.join(missing))
  rows = []
  for n in order:
    svg = open(os.path.join(fa, 'svgs/solid', n + '.svg'), encoding='utf-8').read()
    paths = re.findall(r'<path\b[^>]*\sd="([^"]+)"', svg); vb = re.search(r'viewBox="([^"]+)"', svg).group(1).split()
    if len(paths) != 1 or len(vb) != 4 or vb[0] != '0' or vb[1] != '0': sys.exit(f'{n}: expected one path and a view box starting at 0 0')
    d = paths[0]
    W, H = int(vb[2]), int(vb[3]); dx, dy, W2, H2 = frame(d, W, H)
    groups = split_groups(d)
    if len(groups) > 1 or dx or dy: d = '|'.join(serialize(g, dx, dy) for g in groups) # (one group and no move = the whole path: the original text is kept)
    m = meta[n]; terms = []
    for t in [n.replace('-', ' ')] + list(((m.get('search') or {}).get('terms')) or []) + list(((m.get('aliases') or {}).get('names')) or []):
      t = str(t).lower().replace('-', ' ')
      if t not in terms: terms.append(t)
    rows.append({'id': n, 'label': m.get('label') or n, 'cats': cats[n], 'terms': ' '.join(terms), 'vb': [W2, H2], 'd': d})
  head = f'''// GENERATED by tools/make_icon_library.py - do not edit by hand. Phase 3.2.7-C: the icons of the Element Library.
// Icons: {pkg['name'].replace('@fortawesome/fontawesome-free', 'Font Awesome Free')} {pkg['version']} (Solid style) by Fonticons, Inc. (https://fontawesome.com), licensed CC BY 4.0
// (https://creativecommons.org/licenses/by/4.0/), full text in third_party/font-awesome/LICENSE.txt. Changes: a subset of the icons (a glyph that reached outside its view box is moved inside it and the view box is enlarged), and per icon only the path data, the view box, the
// label and the search terms are kept; the path data keeps its geometry (an icon whose contours overlap is cut into separate parts, '|' in `d`, so that the fill rule does not matter; it is converted to a DrawingML custom geometry when an icon is inserted, js/model/icons.js).
// {len(rows)} icons in {len(CATEGORIES)} categories. Loaded on demand (the library opens it with a dynamic import), not with the app.
'''
  out = head
  out += "export const ICON_SOURCE = " + json.dumps({'name': 'Font Awesome Free', 'version': pkg['version'], 'style': 'Solid', 'license': 'CC BY 4.0', 'licenseUrl': 'https://creativecommons.org/licenses/by/4.0/', 'url': 'https://fontawesome.com', 'copyright': 'Copyright 2026 Fonticons, Inc.'}, ensure_ascii=False) + ";\n"
  out += "export const ICON_CATEGORIES = [\n" + ',\n'.join('  ' + json.dumps({'id': c, 'label': l}, ensure_ascii=False) for c, l, _ in CATEGORIES) + "\n];\n"
  out += "export const ICONS = [\n" + ',\n'.join('  ' + json.dumps(r, ensure_ascii=False, separators=(',', ':')) for r in rows) + "\n];\n"
  os.makedirs(os.path.join(ROOT, 'js/data'), exist_ok=True)
  open(os.path.join(ROOT, 'js/data/icon-library.js'), 'w', encoding='utf-8').write(out)
  os.makedirs(os.path.join(ROOT, 'third_party/font-awesome'), exist_ok=True)
  shutil.copyfile(os.path.join(fa, 'LICENSE.txt'), os.path.join(ROOT, 'third_party/font-awesome/LICENSE.txt'))
  print(f'{len(rows)} icons, {len(out)} bytes, {sum(len(r["d"]) for r in rows)} path characters')

if __name__ == '__main__':
  main()
