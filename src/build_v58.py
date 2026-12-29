# -*- coding: utf-8 -*-
import math, os, json, zipfile, shutil, re, sys
from PIL import Image, ImageEnhance
from pptx import Presentation
from pptx.util import Mm, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.dml import MSO_LINE
from pptx.oxml.ns import qn
from lxml import etree
sys.path.insert(0, os.path.dirname(__file__))
exec(open(os.path.join(os.path.dirname(os.path.abspath(__file__)), 'days_v58.py'), encoding='utf-8').read().replace('__file__', repr(os.path.join(os.path.dirname(os.path.abspath(__file__)), 'days_v58.py'))))

SCR = os.path.dirname(os.path.abspath(__file__))
SHOT = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'maps')
OUT = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'out')
C = lambda h: RGBColor.from_string(h)
NAVY, SEC, ACC, BG, DIV, WHITE, TEAL = C('142B40'), C('64748B'), C('B89B65'), C('F5F7FA'), C('E2E8F0'), C('FFFFFF'), C('3E7C8C')
F_REG, F_MED = 'Noto Sans KR', 'Noto Sans KR Medium'
DAYC = {1: C('3976C5'), 2: C('8962BA'), 3: C('269B83'), 4: C('E39142')}
DC = NAVY
RED = C('D64545')
def isdec(t): return '결정 필요' in t
MEALS = {'저녁 · Uncle Fong': '● 저녁  Uncle Fong', '점심 · 호흥키': '● 점심  호흥키', 'Azure 80': '● 저녁  Azure 80', '아점 · 원딤섬': '● 아점  원딤섬', '파크 안 간단한 저녁': '● 저녁  파크 안 간단히'}
def meal(t):
    if isdec(t): return '● ' + t.split(' · ')[0]
    return MEALS.get(t, t)
def mruns(t, sz=8.5):
    m = meal(t); col = RED if isdec(t) else NAVY
    if not m.startswith('● '): return [(m, sz, NAVY, F_REG)]
    kw, _, rest = m[2:].partition(' ')
    out = [('● ', sz, col, F_REG), (kw, sz, col, 'B')]
    if rest.strip(): out.append(('  ' + rest.strip(), sz, NAVY, 'B'))
    return out
def tint(c, a):
    return RGBColor(*[int(255 - (255 - v) * a) for v in (c[0], c[1], c[2])])
def tone(src, crop, dst):
    im = Image.open(src).convert('RGB').crop(crop)
    im = ImageEnhance.Color(im).enhance(0.55); im = ImageEnhance.Brightness(im).enhance(1.07); im.save(dst)
ROUTES = json.load(open(os.path.join(SCR, 'routes_v58.json')))

prs = Presentation(); prs.slide_width, prs.slide_height = Mm(297), Mm(210)
BL = prs.slide_layouts[6]
s = None

def tw(t, pt):  # 텍스트 폭 추정(mm)
    return sum(1.0 if ord(c) > 0x2E80 else (0.62 if c.isupper() or c.isdigit() else 0.52) for c in t) * pt * 0.3528 * 0.98

def tb(x, y, w, h, runs, size=10, color=NAVY, font=F_REG, align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP, fill=None, link=None, line=None, margin=0.6):
    b = s.shapes.add_textbox(Mm(x), Mm(y), Mm(w), Mm(h)); tf = b.text_frame
    tf.word_wrap = True; tf.vertical_anchor = anchor
    for m in ('margin_left', 'margin_right', 'margin_top', 'margin_bottom'): setattr(tf, m, Mm(margin))
    if fill is not None: b.fill.solid(); b.fill.fore_color.rgb = fill
    if line is not None: b.line.color.rgb = line; b.line.width = Pt(0.5)
    lines = runs if isinstance(runs, list) else [runs]
    for i, ln in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph(); p.alignment = align
        segs = ln if isinstance(ln, list) else [(ln, size, color, font)]
        for seg in segs:
            t, sz, col, fn = (list(seg) + [F_REG])[:4]; ul = seg[4] if len(seg) > 4 else None
            r = p.add_run(); r.text = t; f = r.font; f.size = Pt(sz); f.color.rgb = col; f.name = fn; f.bold = (fn == 'B')
            if fn == 'B': f.name = F_REG
            if link and i == 0: r.hyperlink.address = link
            if ul: r.hyperlink.address = ul; f.color.rgb = RGBColor(0x1A, 0x73, 0xE8); f.underline = True
            if ul:
                hl = r._r.find(qn('a:rPr')).find(qn('a:hlinkClick'))
                hl.append(etree.fromstring('<a:extLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:ext uri="{A12FA001-AC4F-418D-AE19-62706E023703}"><ahyp:hlinkClr xmlns:ahyp="http://schemas.microsoft.com/office/drawing/2018/hyperlinkcolor" val="tx"/></a:ext></a:extLst>'))
    return b

def rect(x, y, w, h, fill=None, line=None, lw=0.5, shape=MSO_SHAPE.RECTANGLE):
    r = s.shapes.add_shape(shape, Mm(x), Mm(y), Mm(w), Mm(h))
    if fill is None: r.fill.background()
    else: r.fill.solid(); r.fill.fore_color.rgb = fill
    if line is None: r.line.fill.background()
    else: r.line.color.rgb = line; r.line.width = Pt(lw)
    r.shadow.inherit = False
    return r

def badge(x, y, d, txt, fill, shape=MSO_SHAPE.OVAL, size=7, col=WHITE, line=WHITE):
    o = rect(x - d / 2, y - d / 2, d, d, fill, line, 0.75 if line else 0, shape)
    if shape == MSO_SHAPE.ROUNDED_RECTANGLE: o.adjustments[0] = 0.25
    tf = o.text_frame
    for m in ('margin_left', 'margin_right', 'margin_top', 'margin_bottom'): setattr(tf, m, 0)
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE; tf.word_wrap = False
    p = tf.paragraphs[0]; p.alignment = PP_ALIGN.CENTER; r = p.add_run(); r.text = txt
    r.font.size = Pt(size); r.font.color.rgb = col; r.font.name = F_MED
    return o

def polyline(pts, color, wpt, dash=None, arrow=False):
    if len(pts) < 2: return
    sc = 36000  # mm → EMU
    fb = s.shapes.build_freeform(int(pts[0][0] * sc), int(pts[0][1] * sc), scale=1.0)
    fb.add_line_segments([(int(x * sc), int(y * sc)) for x, y in pts[1:]], close=False)
    sh = fb.convert_to_shape(); sh.fill.background(); sh.shadow.inherit = False
    sh.line.color.rgb = color; sh.line.width = Pt(wpt)
    if dash: sh.line.dash_style = dash
    ln = sh.line._get_or_add_ln()
    for tag in ('a:round',):
        ln.append(etree.SubElement(ln, qn(tag)))
    ln.set('cap', 'rnd')
    if arrow:
        te = etree.SubElement(ln, qn('a:tailEnd')); te.set('type', 'triangle'); te.set('w', 'med'); te.set('len', 'med')
    return sh

def header(day, date, title, cost, col=ACC):
    if day: tb(12, 8.5, 60, 5, [[(day, 8, col if col != ACC else SEC, F_MED)]])
    rect(12, 15.3, 7, 0.7, col)
    tb(21, 11.2, 190, 11, [[(date + '   ', 22, NAVY, 'B'), (title, 22, NAVY, F_REG)]])
    if cost: tb(200, 12.6, 85, 8, [[('2인 예상  ', 9, SEC, F_REG), (cost, 15, col if col != ACC else NAVY, F_MED)]], align=PP_ALIGN.RIGHT)
    rect(12, 29.3, 273, 0.3, DIV)

def footer(src, page):
    rect(12, 199.6, 273, 0.3, DIV)
    tb(12, 200.6, 240, 6, src, 8, SEC)
    tb(255, 200.6, 30, 6, f'{page} / 10', 8, SEC, align=PP_ALIGN.RIGHT)

# ---------- 지도 투영 ----------
def merc(a): return math.log(math.tan(math.pi / 4 + math.radians(a) / 2))
class Map:
    def __init__(self, m, crop=None):
        self.img = os.path.join(SHOT, m['img']); self.c = m['c']; self.z = m['z']; self.W, self.H, self.sc = m['S']
        self.k = 256 * 2 ** self.z * self.sc; self.crop = crop or m.get('crop')
    def px(self, lat, lng):
        return self.W / 2 + (lng - self.c[1]) / 360 * self.k, self.H / 2 - (merc(lat) - merc(self.c[0])) / (2 * math.pi) * self.k
    def ll(self, x, y):
        lng = self.c[1] + (x - self.W / 2) / self.k * 360; mm = merc(self.c[0]) - (y - self.H / 2) / self.k * 2 * math.pi
        return math.degrees(2 * math.atan(math.exp(mm)) - math.pi / 2), lng
    def place(self, X, Y, Wd):
        cr = self.crop; self.X, self.Y, self.Wd = X, Y, Wd; self.Hd = Wd * (cr[3] - cr[1]) / (cr[2] - cr[0])
    def mm(self, lat, lng):
        x, y = self.px(lat, lng); cr = self.crop
        return self.X + (x - cr[0]) / (cr[2] - cr[0]) * self.Wd, self.Y + (y - cr[1]) / (cr[3] - cr[1]) * self.Hd
    def inside(self, p, pad=0.0):
        return self.X + pad <= p[0] <= self.X + self.Wd - pad and self.Y + pad <= p[1] <= self.Y + self.Hd - pad

def auto_crop(m, latlngs, aspect, pad=80):
    xs, ys = zip(*[m.px(*q) for q in latlngs])
    x0, x1, y0, y1 = min(xs) - pad, max(xs) + pad, min(ys) - pad, max(ys) + pad
    if (x1 - x0) / (y1 - y0) < aspect:
        cx = (x0 + x1) / 2; w = (y1 - y0) * aspect; x0, x1 = cx - w / 2, cx + w / 2
    else:
        cy = (y0 + y1) / 2; h = (x1 - x0) / aspect; y0, y1 = cy - h / 2, cy + h / 2
    VX0, VY0, VX1, VY1 = 8, 78, m.W - 8, m.H - 78
    w, h = x1 - x0, y1 - y0
    if w > VX1 - VX0: w = VX1 - VX0; h = w / aspect
    if h > VY1 - VY0: h = VY1 - VY0; w = h * aspect
    cx, cy = (x0 + x1) / 2, (y0 + y1) / 2
    x0 = min(max(cx - w / 2, VX0), VX1 - w); y0 = min(max(cy - h / 2, VY0), VY1 - h)
    return (round(x0), round(y0), round(x0 + w), round(y0 + h))

# ---------- 라벨 배치 (겹침 방지) ----------
class Layout:
    def __init__(self, frame): self.hard = []; self.soft = []; self.frame = frame
    def ok(self, r):
        fx0, fy0, fx1, fy1 = self.frame
        if r[0] < fx0 + 0.8 or r[1] < fy0 + 0.8 or r[2] > fx1 - 0.8 or r[3] > fy1 - 0.8: return False
        return not any(r[0] < h[2] + 0.5 and r[2] > h[0] - 0.5 and r[1] < h[3] + 0.5 and r[3] > h[1] - 0.5 for h in self.hard)
    def cost(self, r): return sum(1 for (x, y) in self.soft if r[0] <= x <= r[2] and r[1] <= y <= r[3])
    def pick(self, cands):
        best = None
        for i, r in enumerate(cands):
            if not self.ok(r): continue
            sc = self.cost(r) + i * 0.15
            if best is None or sc < best[0]: best = (sc, r)
        return best[1] if best else None

def seg_mode_style(mode):
    return {'walk': (NAVY, 1.4, MSO_LINE.ROUND_DOT), 'rail': (NAVY, 2.0, None), 'car': (ACC, 1.8, None), 'ferry': (TEAL, 1.8, MSO_LINE.DASH)}[mode]

def offset_line(pts, d):
    if not d: return pts
    out = []
    for i, (x, y) in enumerate(pts):
        a = pts[max(i - 1, 0)]; b = pts[min(i + 1, len(pts) - 1)]
        dx, dy = b[0] - a[0], b[1] - a[1]; L = math.hypot(dx, dy) or 1
        out.append((x - dy / L * d, y + dx / L * d))
    return out

def clip_runs(m, pts):
    runs, cur = [], []
    for p in pts:
        if m.inside(p, 0.3): cur.append(p)
        else:
            if len(cur) > 1: runs.append(cur)
            cur = []
    if len(cur) > 1: runs.append(cur)
    return runs

def thin(pts, step=0.6):
    out = [pts[0]]
    for p in pts[1:]:
        if math.hypot(p[0] - out[-1][0], p[1] - out[-1][1]) >= step: out.append(p)
    if out[-1] != pts[-1]: out.append(pts[-1])
    return out

exec(open(os.path.join(SCR, 'overview_v55.py'), encoding='utf-8').read())
# ---------- 2쪽 전체 시간표 ----------
s = prs.slides.add_slide(BL)
header(None, '일별 컨셉 및 일정', '12.29 – 01.02  ·  3박 5일  ·  2인', None)
X0, TW, CW, Y0, HH, RH = 12, 17, 64, 32, 13, 7.0
rect(X0, Y0, TW, HH, NAVY); tb(X0 + 1.5, Y0, TW - 2, HH, [[('TIME', 8, WHITE, F_MED)]], anchor=MSO_ANCHOR.MIDDLE)
for i, d in enumerate(DAYS):
    x = X0 + TW + i * CW
    rect(x + 0.4, Y0, CW - 0.8, HH, DAYC[d['no']])
    tb(x + 2.5, Y0, CW - 5, HH, [[(f"DAY {d['no']:02d}  ", 8, WHITE, F_MED), (f"{d['date']} {d['dow']}", 11, WHITE, F_MED)], [(d['title'], 8.5, WHITE)]], anchor=MSO_ANCHOR.MIDDLE)
CH = 9
rect(X0, Y0 + HH, TW, CH, BG); tb(X0 + 1.5, Y0 + HH, TW - 2, CH, [[('컨셉', 7.5, SEC, F_MED)]], anchor=MSO_ANCHOR.MIDDLE)
for i, d in enumerate(DAYS):
    x = X0 + TW + i * CW
    rect(x + 0.4, Y0 + HH, CW - 0.8, CH, tint(DAYC[d['no']], 0.09))
    tb(x + 1.5, Y0 + HH, CW - 3, CH, [[(d['concept'], 7.2, NAVY)]], anchor=MSO_ANCHOR.MIDDLE, margin=0.3)
Y0 += CH
rect(X0, Y0 + HH, 273, 0.4, NAVY)
def hour_of(t):
    return int(t[:2]) if t[:2].isdigit() else 22
hours = list(range(6, 24))
GLINK = {'구룡공원 · 홍학': 'https://www.google.com/maps/search/?api=1&query=Kowloon+Park+Bird+Lake+Hong+Kong', '저녁 · Uncle Fong': 'https://maps.app.goo.gl/La4Cby6aKpBXSxtk8?g_st=ic', '점심 · 호흥키': 'https://maps.app.goo.gl/fFJR8yrcapu9iWdFA?g_st=com.iwilab.KakaoTalk.Share', '아점 · 원딤섬': 'https://www.google.com/maps/place/%EC%9B%90+%EB%94%A4%EC%84%AC/@22.3254818,114.1691477,17z/data=!4m6!3m5!1s0x340400c98b993365:0x428cda09a5ae60ea!8m2!3d22.3254818!4d114.1691477!16s%2Fg%2F11c2l7w_d8',
         'Azure 80': 'https://www.google.com/maps/search/?api=1&query=Azure+80+Ocean+Terminal+Hong+Kong'}
for k, h in enumerate(hours):
    y = Y0 + HH + 0.5 + k * RH
    if k % 2 == 1: rect(X0, y, 273, RH, BG)
    tb(X0, y, TW, RH, f'{h:02d}:00', 8, SEC, anchor=MSO_ANCHOR.MIDDLE)
    for i, d in enumerate(DAYS):
        evs = [e for e in d['sch'] if hour_of(e[0]) == h and not (d['no'] == 4 and e[0] == '01:20') and e[2] not in ('피크 트램 하부역',)]
        if evs:
            tb(X0 + TW + i * CW + 1.5, y, CW - 3, RH, [[(e[0].replace('경', '') + '  ', 8.5, NAVY, F_MED), ] + mruns(e[2]) + ([('  (', 7.5, SEC), ('Google 링크', 7.5, NAVY, F_REG, GLINK[e[2]]), (')', 7.5, SEC)] if e[2] in GLINK else []) for e in evs], anchor=MSO_ANCHOR.MIDDLE, margin=0.3)
for i in range(1, 4):
    rect(X0 + TW + i * CW, Y0 + 1, 0.2, HH + 0.5 + len(hours) * RH - 1, DIV)
yb = Y0 + HH + 0.5 + len(hours) * RH
rect(X0, yb, 273, 0.3, DIV)
tb(X0 + TW + 3 * CW + 1.5, yb + 0.8, CW - 3, 5.5, [[('01.02 SAT  ', 8.5, SEC, F_MED), ('01:20  UO616 출발', 8.5, NAVY)]])
tb(X0, yb + 7, 273, 6, [[('항공  ', 8.5, SEC, F_MED), ('UO617  인천 T1 06:45 → 홍콩 T1 09:45 (12.29)     UO616  홍콩 T2 01:20 → 인천 T1 05:45 (01.02)     출국 택시 12.29 04:00 목동 → 인천 T1', 8.5, NAVY)]])
footer('현지 시각 · 숙소 Twenty One Whitfield (틴하우) · 이동시간 「약」 = 추정, 출발 전 Google 지도로 확인', 2)

# ---------- 일자별 지도 + 일정 ----------
MX, MY, MW, MH = 12, 32, 188, 160
LEG_H = 6.2

def draw_map_page(d, page):
    global s
    s = prs.slides.add_slide(BL)
    global DC
    DC = DAYC[d['no']]
    header(f"DAY {d['no']:02d}", f"{d['date']} {d['dow']}", d['title'], None, DC)
    main = Map(d['map'])
    keys_main = [p[1] for p in d['pins'] if p[4] == 'main'] + [k for k, _ in d['dots']] + ['H']
    pts = [P[k] for k in keys_main]
    for a, b, mode, lab, rp, where, rev in d['segs']:
        if where != 'main': continue
        pts += [P[a], P[b]]
        if rp: pts += [P[q] for q in rp if q in P]
        elif f'{a}-{b}-{mode}' in ROUTES: pts += ROUTES[f'{a}-{b}-{mode}'][::5]
    main.crop = auto_crop(main, pts, MW / MH)
    main.place(MX, MY, MW)
    crop_img = os.path.join(SCR, f"m{d['no']}_main.png"); tone(main.img, main.crop, crop_img)
    s.shapes.add_picture(crop_img, Mm(MX), Mm(MY), Mm(MW), Mm(main.Hd))
    rect(MX, MY, MW, main.Hd, None, DIV, 0.75)
    maps = {'main': main}
    # 보조도 배치
    insets = []
    for j, ins in enumerate(d['ins']):
        im = Map(ins); IW = ins['w']
        if ins.get('auto'):
            kk = 'ins' if j == 0 else 'ins2'
            im.crop = auto_crop(im, [P[q[1]] for q in d['pins'] if q[4] == kk], ins['auto'], 60)
        IH = IW * (im.crop[3] - im.crop[1]) / (im.crop[2] - im.crop[0])
        cn = ins['corner']; TH = 4.4
        ix = MX + 3 if cn[1] == 'l' else MX + MW - 3 - IW
        iy = MY + 3 + TH if cn[0] == 't' else MY + main.Hd - 3 - LEG_H - 2 - IH
        im.place(ix, iy, IW); insets.append((im, ins)); maps['ins' if j == 0 else 'ins2'] = im
    # 레이어 순서: 지도 → 보조도 위치 표시 → 경로 → 핀 → 라벨
    lay = {k: Layout((m.X, m.Y, m.X + m.Wd, m.Y + m.Hd)) for k, m in maps.items()}
    for im, ins in insets:
        r = (im.X - 1.2, im.Y - 4.4 - 1.2, im.X + im.Wd + 1.2, im.Y + im.Hd + 1.2); lay['main'].hard.append(r)
    lay['main'].hard.append((MX, MY + main.Hd - LEG_H - 2, MX + 160, MY + main.Hd))  # 범례
    lay['main'].hard.append((MX + MW - 42, MY + main.Hd - 5.5, MX + MW, MY + main.Hd))  # 출처
    # 보조도 범위 표시 (확대도만 본도에)
    for im, ins in insets:
        if im.z > main.z:
            a = main.mm(*im.ll(im.crop[0], im.crop[1])); b = main.mm(*im.ll(im.crop[2], im.crop[3]))
            rect(a[0], a[1], b[0] - a[0], b[1] - a[1], None, NAVY, 0.75).line.dash_style = MSO_LINE.DASH
    # 경로
    seglines = []
    for a, b, mode, lab, rp, where, rev in d['segs']:
        m = maps[where]
        if rp: ll = [P[q] for q in rp]
        elif f'{a}-{b}-{mode}' in ROUTES: ll = ROUTES[f'{a}-{b}-{mode}']
        else: ll = [P[a], P[b]]
        mmp = thin([m.mm(*q) for q in ll]); mmp = offset_line(mmp, rev * 1.3)
        runs = clip_runs(m, mmp)
        seglines.append((where, mode, lab, runs))
        for rr in runs:
            for p in rr[::2]: lay[where].soft.append(p)
    for where, mode, lab, runs in seglines:
        col, w, dash = seg_mode_style(mode)
        for rr in runs: polyline(rr, WHITE, w + 1.8)
    for where, mode, lab, runs in seglines:
        col, w, dash = seg_mode_style(mode)
        for i, rr in enumerate(runs): polyline(rr, col, w, dash, arrow=(i == len(runs) - 1))
    # 보조도 그리기 (경로 위, 핀 아래 — 본도 경로가 보조도에 가리지 않도록 보조도는 뒤에서 다시)
    # 핀
    PD = 4.6
    pinpos = {}
    for num, key, t, name, where in d['pins']:
        m = maps[where]; p = m.mm(*P[key])
        if not m.inside(p): print('  !! pin outside', d['no'], num, key); continue
        pinpos[num] = (where, p, t, name)
        lay[where].hard.append((p[0] - PD / 2, p[1] - PD / 2, p[0] + PD / 2, p[1] + PD / 2))
    # 숙소 · 환승점
    hpos = []
    for where, m in maps.items():
        p = m.mm(*P['H'])
        if m.inside(p, 2):
            hpos.append((where, p)); lay[where].hard.append((p[0] - 2.6, p[1] - 2.6, p[0] + 2.6, p[1] + 2.6))
    dotpos = []
    used = {}
    for a, b, mode, lab, rp, where, rev in d['segs']:
        for k in (a, b):
            used.setdefault(where, set()).add(k)
    pinned = {(pp[4], pp[1]) for pp in d['pins']}
    for where, ks in used.items():
        m = maps[where]
        for k in ks:
            if k == 'H' or (where, k) in pinned: continue
            p = m.mm(*P[k])
            if m.inside(p, 1): dotpos.append((where, k, p)); lay[where].hard.append((p[0] - 1.3, p[1] - 1.3, p[0] + 1.3, p[1] + 1.3))
    return s, main, maps, insets, lay, seglines, pinpos, hpos, dotpos

def finish_map_page(d, page, main, maps, insets, lay, seglines, pinpos, hpos, dotpos):
    # 보조도 (본도 위에 얹음) — 보조도 자체 경로/핀은 아래에서 다시 그림
    pass

def build_day(d, page):
    global s
    s, main, maps, insets, lay, seglines, pinpos, hpos, dotpos = draw_map_page(d, page)
    PD = 4.6
    def draw_marks(where):
        for (w, k, p) in dotpos:
            if w == where: rect(p[0] - 1.2, p[1] - 1.2, 2.4, 2.4, WHITE, NAVY, 1.0, MSO_SHAPE.OVAL)
        for num, (w, p, t, name) in pinpos.items():
            if w == where and isdec(name):
                z = rect(p[0] - 7, p[1] - 5.5, 14, 11, RED, RED, 1.25, MSO_SHAPE.OVAL); z.line.dash_style = MSO_LINE.DASH
                from lxml import etree as _e
                for c in z._element.spPr.findall(qn('a:solidFill') + '/' + qn('a:srgbClr')): _e.SubElement(c, qn('a:alpha')).set('val', '14000')
            if w == where: badge(p[0], p[1], PD, num, RED if isdec(name) else DC, size=7)
        for (w, p) in hpos:
            if w == where: badge(p[0], p[1], 5.0, 'H', NAVY, MSO_SHAPE.ROUNDED_RECTANGLE, size=8)
    def draw_labels(where, sz=7.5):
        L = lay[where]
        items = []
        for num, (w, p, t, name) in pinpos.items():
            if w == where: items.append(('pin', p, [(t + '  ', sz, NAVY, F_MED)] if t else [], name, PD / 2))
        for (w, p) in hpos:
            if w == where: items.append(('pin', p, [], '숙소', 2.6))
        dl = dict(d['dots'])
        for (w, k, p) in dotpos:
            if w == where and k in dl: items.append(('dot', p, [], dl[k], 1.3))
        for kind, p, pre, name, r in items:
            text = ''.join(x[0] for x in pre) + name
            fs = sz if kind == 'pin' else sz - 0.5
            w_ = tw(text, fs) + 2.4; h_ = 4.4 if kind == 'pin' else 4.0
            g = r + 0.9; x, y = p
            c = [(x + g, y - h_ / 2), (x - g - w_, y - h_ / 2), (x + g * 0.7, y - g * 0.7 - h_), (x + g * 0.7, y + g * 0.7), (x - g * 0.7 - w_, y - g * 0.7 - h_),
                 (x - g * 0.7 - w_, y + g * 0.7), (x - w_ / 2, y - g - h_), (x - w_ / 2, y + g)]
            c += [(cx + (cx - x + w_ / 2) * 0.9, cy + (cy - y + h_ / 2) * 0.9) for cx, cy in c]
            rr = L.pick([(cx, cy, cx + w_, cy + h_) for cx, cy in c])
            if rr is None: print('  !! label fallback', d['no'], name); rr = (c[0][0], c[0][1], c[0][0] + w_, c[0][1] + h_)
            L.hard.append(rr)
            col = NAVY if kind == 'pin' else SEC
            tb(rr[0], rr[1], w_, h_, [pre + [(name, fs, RED if isdec(name) else col, F_MED if isdec(name) else F_REG)]], anchor=MSO_ANCHOR.MIDDLE, fill=WHITE, margin=0.5, line=RED if isdec(name) else None)
        # 구간 라벨
        for w, mode, lab, runs in seglines:
            if w != where or not lab or not runs: continue
            rr_all = max(runs, key=len)
            seglen = [0]
            for i in range(1, len(rr_all)): seglen.append(seglen[-1] + math.hypot(rr_all[i][0] - rr_all[i - 1][0], rr_all[i][1] - rr_all[i - 1][1]))
            Lt = seglen[-1]; fs = sz - 0.5; w_ = tw(lab, fs) + 2.2; h_ = 3.9
            cands = []
            for f in (0.5, 0.4, 0.6, 0.3, 0.7, 0.2, 0.8, 0.12, 0.88, 0.05, 0.95):
                tgt = f * Lt; i = next((i for i, v in enumerate(seglen) if v >= tgt), len(seglen) - 1)
                x, y = rr_all[i]; a = rr_all[max(i - 1, 0)]; b = rr_all[min(i + 1, len(rr_all) - 1)]
                dx, dy = b[0] - a[0], b[1] - a[1]; Ln = math.hypot(dx, dy) or 1; nx, ny = -dy / Ln, dx / Ln
                for sgn in (1, -1):
                    for dist in (h_ / 2 + 1.0, h_ / 2 + 2.8, h_ / 2 + 4.8, h_ / 2 + 7.0):
                        cx = x + nx * sgn * (dist + abs(nx) * w_ / 2 * 0.0) + (nx * sgn * w_ / 2 if abs(nx) > 0.7 else 0)
                        cy = y + ny * sgn * dist
                        cands.append((cx - w_ / 2, cy - h_ / 2, cx + w_ / 2, cy + h_ / 2))
            rr = L.pick(cands)
            if rr is None and mode == 'ferry':  # v5-5: 페리 라벨 — 양 끝점 직선 중간 부근에서 재시도
                (ax, ay), (bx, by) = rr_all[0], rr_all[-1]
                fb = []
                for f in (0.5, 0.4, 0.6, 0.3, 0.7):
                    cx, cy = ax + (bx - ax) * f, ay + (by - ay) * f
                    for ox in (0, 6, -6, 10, -10, 14, -14):
                        fb.append((cx + ox - w_ / 2, cy - h_ / 2, cx + ox + w_ / 2, cy + h_ / 2))
                rr = L.pick(fb)
            if rr is None: print('  !! seg label skip', d['no'], lab); continue
            L.hard.append(rr)
            col, _, _ = seg_mode_style(mode)
            tb(rr[0], rr[1], w_, h_, [[(lab, fs, col if mode != 'walk' else NAVY, F_MED)]], anchor=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.CENTER, fill=WHITE, line=col, margin=0.3)
    # 본도 표시
    draw_marks('main'); draw_labels('main')
    # 보조도
    for j, (im, ins) in enumerate(insets):
        where = 'ins' if j == 0 else 'ins2'
        ci = os.path.join(SCR, f"m{d['no']}_ins{j}.png"); tone(im.img, im.crop, ci)
        rect(im.X - 1.2, im.Y - 4.4 - 1.2, im.Wd + 2.4, im.Hd + 4.4 + 2.4, WHITE)
        tb(im.X, im.Y - 4.4, im.Wd, 4.4, [[(ins['title'], 7, WHITE, F_MED)]], fill=NAVY, anchor=MSO_ANCHOR.MIDDLE, margin=0.8)
        s.shapes.add_picture(ci, Mm(im.X), Mm(im.Y), Mm(im.Wd), Mm(im.Hd))
        rect(im.X, im.Y, im.Wd, im.Hd, None, NAVY, 0.75)
        if im.z < main.z:  # 광역도에 본도 범위
            a = im.mm(*main.ll(main.crop[0], main.crop[1])); b = im.mm(*main.ll(main.crop[2], main.crop[3]))
            a = (max(a[0], im.X), max(a[1], im.Y)); b = (min(b[0], im.X + im.Wd), min(b[1], im.Y + im.Hd))
            rect(a[0], a[1], b[0] - a[0], b[1] - a[1], None, ACC, 1.0).line.dash_style = MSO_LINE.DASH
        for w, mode, lab, runs in seglines:
            if w != where: continue
            col, lw, dash = seg_mode_style(mode)
            for rr in runs: polyline(rr, WHITE, lw + 1.6)
            for i, rr in enumerate(runs): polyline(rr, col, lw, dash, arrow=(i == len(runs) - 1))
        draw_marks(where); draw_labels(where, 7)
    # 범례
    ly = MY + main.Hd - LEG_H - 2; lx = MX + 2
    rect(lx, ly, 156, LEG_H, WHITE, DIV, 0.5)
    x = lx + 2; yc = ly + LEG_H / 2
    for mode, nm in (('walk', '도보'), ('rail', 'MTR · 철도'), ('car', '택시 · 버스 · 트램'), ('ferry', '페리')):
        col, w, dash = seg_mode_style(mode); polyline([(x, yc), (x + 7, yc)], col, w, dash, arrow=True)
        tb(x + 8, ly, tw(nm, 7) + 2, LEG_H, [[(nm, 7, NAVY)]], anchor=MSO_ANCHOR.MIDDLE, margin=0.2); x += 8 + tw(nm, 7) + 4
    badge(x + 1.8, yc, 3.6, '01', DC, size=5.5); tb(x + 4, ly, 16, LEG_H, [[('방문 순서', 7, NAVY)]], anchor=MSO_ANCHOR.MIDDLE, margin=0.2); x += 4 + tw('방문 순서', 7) + 4
    badge(x + 1.8, yc, 3.6, 'H', NAVY, MSO_SHAPE.ROUNDED_RECTANGLE, size=6); tb(x + 4, ly, 10, LEG_H, [[('숙소', 7, NAVY)]], anchor=MSO_ANCHOR.MIDDLE, margin=0.2); x += 4 + tw('숙소', 7) + 4
    rect(x + 0.6, yc - 1.1, 2.2, 2.2, WHITE, NAVY, 1.0, MSO_SHAPE.OVAL); tb(x + 3.5, ly, 22, LEG_H, [[('환승 · 경유', 7, NAVY)]], anchor=MSO_ANCHOR.MIDDLE, margin=0.2)
    tb(MX + MW - 42, MY + main.Hd - 5, 41, 4.5, [[('지도 데이터 ©2026 Google', 6.5, SEC)]], fill=WHITE, align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.MIDDLE, margin=0.4)

    # 오른쪽 일정
    SX, SW = 205, 80
    tb(SX, MY - 0.5, SW, 5, [[('DAILY SCHEDULE', 8, SEC, F_MED)]])
    tb(SX, MY + 4.5, 30, 4.5, [[('시각', 7, SEC)]]); tb(SX + 18.5, MY + 4.5, SW - 18.5, 4.5, [[(d['concept'], 6.6, SEC)]]) if False else None; 
    rect(SX, MY + 9.5, SW, 0.35, NAVY)
    appx = {a[0]: a for a in d.get('appx', [])}
    y = MY + 11
    NW = SW - 28
    for t, pn, name, act, cost, sub in d['sch']:
        if sub:
            tb(SX + 15.5, y - 0.3, SW - 15.5, 3.6, [[('↓  ' + sub, 6.8, SEC)]], margin=0.2); y += 3.3
        tb(SX, y, 13, 5, [[(t, 8.5, NAVY, F_MED)]], margin=0.3)
        if pn:
            if pn == 'H': badge(SX + 15.5 - 1.8 + 1.8, y + 2.5, 3.8, 'H', NAVY, MSO_SHAPE.ROUNDED_RECTANGLE, size=6.5, line=None)
            else: badge(SX + 15.5, y + 2.5, 3.9, pn, RED if isdec(name) else DC, size=6, line=None)
        link = G + appx[pn][9] if pn in appx and appx[pn][9] else GLINK.get(name)
        nm = [(name, 8.5, RED, F_MED)] if isdec(name) else [(name, 8.5, NAVY)]
        if pn in appx: nm.append(('  p.' + str(page + 1), 6.5, DC, F_MED))
        one = tw(name + '  ' + act, 8) + (5 if pn in appx else 0) < NW
        if act and one: nm.append(('  ' + act, 7.2, SEC)); lines = [nm]; h = 5
        elif act: lines = [nm, [(act, 7.2, SEC)]]; h = 8.6
        else: lines = [nm]; h = 5
        tb(SX + 18.5, y, NW + 2, h, lines, link=link, margin=0.3)
        tb(SX + SW - 12, y, 12, 5, [[(cost, 8.5, NAVY, F_MED if cost != '—' else F_REG)]], align=PP_ALIGN.RIGHT, margin=0.3)
        y += h + 0.3
    yn = MY + main.Hd - 11
    if y > yn: print('  !! schedule overflow', d['no'], round(y, 1), round(yn, 1))
    rect(SX, yn, SW, 0.3, DIV)
    tb(SX, yn + 1, SW, 10, [[('유의  ', 7.5, ACC, F_MED), (d['note'], 7.5, NAVY)]])
    footer('지도 Google 지도 · 경로선 OpenStreetMap 기반 · 이동시간 「약」 = 추정 · 출발 전 Google 지도 길찾기로 확인', page)

# ---------- 부록 ----------
def crop_cover(src, aspect, dst):
    im = Image.open(src).convert('RGB'); W, H = im.size
    if W / H > aspect: nw = H * aspect; box = ((W - nw) / 2, 0, (W + nw) / 2, H)
    else: nh = W / aspect; box = (0, (H - nh) * 0.4, W, (H - nh) * 0.4 + nh)
    im.crop(tuple(int(v) for v in box)).resize((int(aspect * 600), 600), Image.LANCZOS).save(dst, quality=88)

def stars(x, y, r, sz=2.9):
    full = int(r + 0.25)
    for i in range(5):
        st = rect(x + i * (sz + 0.5), y, sz, sz, ACC if i < full else DIV, None, 0, MSO_SHAPE.STAR_5_POINT)

def build_appx(d, page):
    global s
    s = prs.slides.add_slide(BL)
    global DC
    DC = DAYC[d['no']]
    header(f"DAY {d['no']:02d}  APPENDIX", f"{d['date']} {d['dow']}", '장소 안내', None, DC)
    cards = d['appx']; n = len(cards); cols = 3 if n > 4 else 2
    GX = GY = 5; CWc = (273 - GX * (cols - 1)) / cols; CHc = (163 - GY) / 2
    for i, (num, kr, en, kind, ph, menu, rate, cost, when, q) in enumerate(cards):
        x = 12 + (i % cols) * (CWc + GX); y = 32.5 + (i // cols) * (CHc + GY)
        rect(x, y, CWc, CHc, BG)
        px0, pw = x + 3, CWc - 6
        badge(px0 + 2.6, y + 5.4, 5.2, num, DC, size=7.5, line=None)
        tb(px0 + 6.5, y + 2.2, pw - 6.5, 6.5, [[(kr, 13, NAVY, F_MED)]], link=G + q, margin=0.3)
        tb(px0 + 6.5, y + 8.4, pw - 6.5, 4.5, [[(en, 7.5, SEC)]], margin=0.3)
        phw = (pw - 2) / 2; phh = 40 if cols == 3 else 41
        for j, k in enumerate(ph):
            dst = os.path.join(SCR, 'phc', f'{k}_{cols}.jpg'); crop_cover(os.path.join(SCR, 'ph', k + '.jpg'), phw / phh, dst)
            s.shapes.add_picture(dst, Mm(px0 + j * (phw + 2)), Mm(y + 14), Mm(phw), Mm(phh))
        yy = y + 14 + phh + 2
        tb(px0, yy, pw, 5.5, [[(menu, 10, NAVY)]], margin=0.3)
        rect(px0, yy + 7, pw, 0.25, DIV)
        stars(px0 + 0.3, yy + 9.3, float(rate)); tb(px0 + 18.5, yy + 8.2, 20, 5, [[(rate, 9, NAVY, F_MED), ('  Google', 7, SEC)]], margin=0.3, anchor=MSO_ANCHOR.MIDDLE)
        tb(px0 + pw - 40, yy + 8, 40, 5.5, [[('2인  ', 7.5, SEC), (('HK$' + cost) if cost != '—' else '—', 11, DC, F_MED)]], align=PP_ALIGN.RIGHT, margin=0.3, anchor=MSO_ANCHOR.MIDDLE)
        tb(px0, yy + 14.2, pw - 20, 4.5, [[(when, 7.5, SEC)]], margin=0.3, anchor=MSO_ANCHOR.MIDDLE)
        ch = rect(px0 + pw - 15.5, yy + 14.4, 15.5, 4.2, WHITE, DIV, 0.5, MSO_SHAPE.ROUNDED_RECTANGLE); ch.adjustments[0] = 0.5
        tf = ch.text_frame
        for m in ('margin_left', 'margin_right', 'margin_top', 'margin_bottom'): setattr(tf, m, 0)
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE; p = tf.paragraphs[0]; p.alignment = PP_ALIGN.CENTER
        r = p.add_run(); r.text = '확인 대기'; r.font.size = Pt(6.5); r.font.color.rgb = SEC; r.font.name = F_MED
    footer('사진 · 평점 Google 지도 (12.15 기준) · 장소명을 누르면 Google 지도로 연결 · 금액 2인 기준', page)


def photo(k):
    for dd in ('wm', 'ph'):
        f = os.path.join(SCR, dd, k + '.jpg')
        if os.path.exists(f): return f
import urllib.parse
PLQ = {"kowloonflamingos": "Kowloon Park Bird Lake Hong Kong", "unclefong": "https://maps.app.goo.gl/La4Cby6aKpBXSxtk8?g_st=ic", "hhk": "https://maps.app.goo.gl/fFJR8yrcapu9iWdFA?g_st=com.iwilab.KakaoTalk.Share", "bus": None, "HOTEL": "Twenty One Whitfield Hong Kong", "vp": "Victoria Park Hong Kong", "ts": "Times Square Causeway Bay", "ck1": "289 Hennessy Road Wan Chai 糯米糍, Hong Kong", "sf1": "Wan Chai Ferry Pier, Hong Kong", "cc": "Hong Kong Space Museum", "av": "Avenue of Stars Hong Kong", "k11": "K11 MUSEA", "rw": "DarkSide Rosewood Hong Kong", "ods": "https://www.google.com/maps/place/%EC%9B%90+%EB%94%A4%EC%84%AC/@22.3254818,114.1691477,17z/data=!4m6!3m5!1s0x340400c98b993365:0x428cda09a5ae60ea!8m2!3d22.3254818!4d114.1691477!16s%2Fg%2F11c2l7w_d8", "dl1": "Hong Kong Disneyland", "ms": "Main Street USA Hong Kong Disneyland", "fz": "World of Frozen Hong Kong Disneyland", "mm2": "Mystic Manor Hong Kong Disneyland", "cs": "Castle of Magical Dreams Hong Kong Disneyland", "ow": "Hong Kong Observation Wheel", "ptl": "Peak Tram Garden Road Lower Terminus", "pk1": "Victoria Peak Hong Kong", "lug": "Lugard Road Hong Kong", "bs1": "Bakehouse Soho Central, Hong Kong", "tk": "Tai Kwun Hong Kong", "mmt": "Man Mo Temple Hong Kong", "kt": "Kennedy Town Praya Hong Kong", "ot": "Azure 80 Ocean Terminal Hong Kong", "tm1": "Temple Street Night Market, Hong Kong", "yc1": "Yick Cheong Building Quarry Bay", "qb": "Quarry Bay Park Hong Kong", "lg1": "Lee Garden One Causeway Bay", "fm": "Revive Spa Holistic Wellness 3 Matheson Street Causeway Bay", "lm": "Ladies' Market Mong Kok"}
def PLOC(k, nm):
    q = PLQ.get(k, 'x')
    if q is None: q = 'Hong Kong International Airport Terminal 1' if '공항' in nm else 'x'
    if q == 'x': return None
    return q if q.startswith('http') else 'https://www.google.com/maps/search/?api=1&query=' + urllib.parse.quote(q)
def build_places(d, page):
    global s, DC
    s = prs.slides.add_slide(BL); DC = DAYC[d['no']]
    header(f"DAY {d['no']:02d}  ·  주요 장소", f"{d['date']} {d['dow']}", d['title'], None, DC)
    tb(12, 22.5, 200, 5, [[(d['concept'], 8.5, SEC)]], margin=0.3)
    if any(p[4] for p in d['places']):
        rect(229, 23, 4, 3, RED); tb(234, 22, 52, 5, [[('식사 결정 필요 — 표시 구역에서 선택', 7.5, RED, F_MED)]], margin=0.2)
    pl = d['places']; n = len(pl); cols = (n + 1) // 2; G = 7
    CWp = (273 - G * (cols - 1)) / cols; CHp = 76; PH = CHp - 22
    for i, (num, nm, sub, ph, dec) in enumerate(pl):
        r_, c_ = divmod(i, cols); x = 12 + c_ * (CWp + G); y = 33 + r_ * (CHp + 10)
        if dec:
            b = rect(x, y, CWp, CHp, tint(RED, 0.07), RED, 1.25); b.line.dash_style = MSO_LINE.DASH
            tb(x, y + 10, CWp, 8, [[(nm + '  결정 필요', 14, RED, 'B')]], align=PP_ALIGN.CENTER, margin=0.3)
            tb(x + 3, y + 22, CWp - 6, 6, [[('구역', 8, SEC, F_MED)]], align=PP_ALIGN.CENTER, margin=0.3)
            tb(x + 3, y + 28, CWp - 6, 16, [[(sub, 9.5, NAVY, F_MED)]], align=PP_ALIGN.CENTER, margin=0.3)
        else:
            rect(x, y, CWp, CHp, BG)
            f = photo(ph) if ph and ph != 'HOTEL' else None
            if f:
                dst = os.path.join(SCR, 'phc', f'p51_{ph}_{cols}.jpg'); crop_cover(f, CWp / PH, dst)
                s.shapes.add_picture(dst, Mm(x), Mm(y), Mm(CWp), Mm(PH))
            else:
                rect(x, y, CWp, PH, tint(DC, 0.12)); tb(x, y + PH / 2 - 4, CWp, 8, [[('호텔 도착 · 짐 맡기고 출발' if ph == 'HOTEL' else ('사진 없음 · 예약 불가 · 입구 번호표' if '원딤섬' in nm else '사진 없음 · 가게 미정'), 8, SEC)]], align=PP_ALIGN.CENTER, margin=0.3)
        badge(x + 5, y + 5, 6.5, num, RED if dec else DC, size=8.5)
        ty = y + (PH + 2 if not dec else CHp - 19)
        lu = PLOC(ph, nm) if not dec else None
        if not dec:
            wu = sum(1 if ord(ch) > 0x2E80 else 0.55 for ch in nm + ('  (위치)' if lu else ''))
            fs = next((z for z in (11, 10, 9, 8) if wu * z * 0.36 <= CWp - 5), 7.5)
            tb(x + 2, ty, CWp - 4, 7, [[(nm, fs, NAVY, F_MED)] + ([(' (', fs - 1.5, SEC), ('위치', fs - 1.5, NAVY, F_REG, lu), (')', fs - 1.5, SEC)] if lu else [])], margin=0.3)
        if not dec: tb(x + 2, ty + 6.5, CWp - 4, 9, [[(sub, 7.5, SEC)]], margin=0.3)
        if c_ < cols - 1 and i < n - 1:
            polyline([(x + CWp + 1.2, y + CHp / 2), (x + CWp + G - 1.2, y + CHp / 2)], DC, 1.6, arrow=True)
    if n > cols:
        xe = 12 + (cols - 1) * (CWp + G) + CWp; ym = 33 + CHp + 5
        polyline([(xe - CWp / 2, 33 + CHp + 1), (xe - CWp / 2, ym), (12 + CWp / 2, ym), (12 + CWp / 2, 33 + CHp + 9)], DC, 1.6, arrow=True)
    footer('번호 = 이동 순서 (지도 · DAILY SCHEDULE 번호와 동일) · 사진 Wikimedia Commons · Wikipedia · Google 지도' + (' · Lee Gardens · Trip.com' if d['no']==1 else (' · 홍학: cattan2011 / CC BY 2.0 (리사이즈)' if d['no']==2 else '')), page)

page = 3
for d in DAYS:
    print('DAY', d['no']); build_day(d, page); build_places(d, page + 1); page += 2

os.makedirs(OUT, exist_ok=True)
fn = os.path.join(OUT, '홍콩 방문 일정_261229_v5-8.pptx'); prs.save(fn)
tmp = fn + '.tmp'
with zipfile.ZipFile(fn) as zi, zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED) as zo:
    for it in zi.infolist():
        dd = zi.read(it.filename)
        if it.filename.startswith('ppt/theme/'):
            t = dd.decode('utf-8')
            t = re.sub(r'<a:hlink>.*?</a:hlink>', '<a:hlink><a:srgbClr val="142B40"/></a:hlink>', t, flags=re.S)
            t = re.sub(r'<a:folHlink>.*?</a:folHlink>', '<a:folHlink><a:srgbClr val="142B40"/></a:folHlink>', t, flags=re.S)
            t = re.sub(r'<a:effectStyle><a:effectLst>.*?</a:effectLst>', '<a:effectStyle><a:effectLst/>', t, flags=re.S)
            dd = t.encode('utf-8')
        if it.filename.startswith('ppt/slides/slide') and it.filename.endswith('.xml'):
            t = dd.decode('utf-8')
            t = re.sub(r'<a:latin typeface="([^"]+)"/>', lambda m: '<a:latin typeface="%s"/><a:ea typeface="%s"/><a:cs typeface="%s"/>' % ((m.group(1),) * 3), t)
            dd = t.encode('utf-8')
        if it.filename.startswith('ppt/theme/'):
            t = dd.decode('utf-8')
            t = re.sub(r'<a:(latin|ea) typeface="[^"]*"', lambda m: '<a:%s typeface="Noto Sans KR"' % m.group(1), t)
            dd = t.encode('utf-8')
        zo.writestr(it, dd)
shutil.move(tmp, fn); print(fn)
