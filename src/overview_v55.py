# -*- coding: utf-8 -*-
# 1쪽 Hong Kong Visit Overview — build10.py 안에서 exec
s = prs.slides.add_slide(BL)
header(None, 'Hong Kong Visit Overview', '권역 종합도', None)
SA = Image.open(os.path.join(SHOT, 'screenshot-1797317701668-21.jpg')).convert('RGB')
SB = Image.open(os.path.join(SHOT, 'screenshot-1797317701670-22.jpg')).convert('RGB')
KX = 256 * 2 ** 13 * (1213 / 1587) / 360; OFF = round(0.20 * KX)
mos = Image.new('RGB', (OFF + 1213, 980), 'white'); mos.paste(SA, (0, 0))
cut = (OFF + 1213 - OFF) // 2 + OFF // 2  # 겹침 중앙
seam = OFF + 250
mos.paste(SB.crop((seam - OFF, 0, 1213, 980)), (seam, 0))
mosf = os.path.join(SCR, 'ov_mosaic.png'); mos.save(mosf)
OV = Map(dict(img=mosf, c=(22.28, 114.00 + (mos.size[0] / 2 - 1213 / 2) / KX), z=13, S=(mos.size[0], 980, 1213 / 1587)))
x0, _ = OV.px(22.28, 113.885); x1, _ = OV.px(22.28, 114.262)
OV.crop = (round(x0), 50, round(x1), 930)
OW = 273
OV.place(12, 31.5, OW)
ovimg = os.path.join(SCR, 'ov_map.png'); tone(OV.img, OV.crop, ovimg)
s.shapes.add_picture(ovimg, Mm(12), Mm(31.5), Mm(OW), Mm(OV.Hd))
rect(12, 31.5, OW, OV.Hd, None, DIV, 0.75)

def alpha(sh, fa=None, la=None):
    sp = sh._element.spPr
    if fa is not None:
        for c in sp.findall(qn('a:solidFill') + '/' + qn('a:srgbClr')):
            etree.SubElement(c, qn('a:alpha')).set('val', str(int(fa * 1000)))
    if la is not None:
        for c in sp.findall(qn('a:ln') + '/' + qn('a:solidFill') + '/' + qn('a:srgbClr')):
            etree.SubElement(c, qn('a:alpha')).set('val', str(int(la * 1000)))

def hull(pts):
    pts = sorted(set(pts))
    if len(pts) < 3: return pts
    def cr(o, a, b): return (a[0] - o[0]) * (b[1] - o[1]) - (a[1] - o[1]) * (b[0] - o[0])
    lo, up = [], []
    for p in pts:
        while len(lo) >= 2 and cr(lo[-2], lo[-1], p) <= 0: lo.pop()
        lo.append(p)
    for p in reversed(pts):
        while len(up) >= 2 and cr(up[-2], up[-1], p) <= 0: up.pop()
        up.append(p)
    return lo[:-1] + up[:-1]

def chaikin(poly, n=3):
    for _ in range(n):
        out = []
        for i in range(len(poly)):
            a, b = poly[i], poly[(i + 1) % len(poly)]
            out += [(a[0] * .75 + b[0] * .25, a[1] * .75 + b[1] * .25), (a[0] * .25 + b[0] * .75, a[1] * .25 + b[1] * .75)]
        poly = out
    return poly

def zone(keys, col, r=3.2):
    pm = [OV.mm(*P[k]) for k in keys]
    circ = [(x + r * math.cos(a / 12 * 2 * math.pi), y + r * math.sin(a / 12 * 2 * math.pi)) for x, y in pm for a in range(12)]
    poly = chaikin(hull([(round(x, 2), round(y, 2)) for x, y in circ]), 2)
    sc = 36000
    fb = s.shapes.build_freeform(int(poly[0][0] * sc), int(poly[0][1] * sc), scale=1.0)
    fb.add_line_segments([(int(x * sc), int(y * sc)) for x, y in poly[1:]], close=True)
    sh = fb.convert_to_shape(); sh.shadow.inherit = False
    sh.fill.solid(); sh.fill.fore_color.rgb = col; sh.line.color.rgb = col; sh.line.width = Pt(1.5)
    alpha(sh, 22, 80)
    xs, ys = zip(*poly)
    return (min(xs), min(ys), max(xs), max(ys))

def oval(key, col, rx=4.5, ry=3.6):
    x, y = OV.mm(*P[key])
    sh = rect(x - rx, y - ry, 2 * rx, 2 * ry, col, col, 1.5, MSO_SHAPE.OVAL); alpha(sh, 22, 80)
    return (x - rx, y - ry, x + rx, y + ry)

def zlabel(box, col, no, date, area, lx, ly, side):
    # lx, ly = 라벨 좌상단(mm). side = 리더라인을 붙일 도형 쪽 지점
    w = max(tw(area, 7.5), tw(date, 8) + 14) + 4; h = 11
    for sd in (side if isinstance(side, list) else [side]):
        cx = min(max(sd[0], lx), lx + w); cy = min(max(sd[1], ly), ly + h)
        polyline([(cx, cy), sd], col, 0.75)
    rect(lx, ly, w, h, WHITE, col, 0.75)
    rect(lx, ly, 1.2, h, col)
    tb(lx + 2, ly + 0.5, w - 2.5, 5, [[(f'DAY {no:02d}  ', 8, col, 'B'), (date, 8, NAVY, F_MED)]], margin=0.3)
    tb(lx + 2, ly + 5.5, w - 2.5, 5, [[(area, 7.5, NAVY)]], margin=0.3)

# 권역 (실제 방문 장소 기준)
Z = {}
Z['1a'] = zone(['BK', 'VP', 'TS', 'CK', 'WCP'], DAYC[1])
Z['1b'] = zone(['TSP', 'CC', 'K11', 'DS', 'TM'], DAYC[1])
Z['2a'] = oval('CS', DAYC[2], 5.0, 4.0)
Z['2b'] = oval('CHW', DAYC[2], 2.6, 2.2)
Z['2c'] = oval('Z2B', DAYC[2], 2.6, 2.2)
Z['3a'] = zone(['PTL', 'PT', 'LUG', 'TC', 'BS', 'TK', 'MMT', 'KTP'], DAYC[3], 2.6)
Z['3b'] = oval('AZ', DAYC[3], 2.4, 2.0)
Z['4a'] = zone(['CA', 'YC', 'QBP'], DAYC[4], 2.6)
Z['4b'] = zone(['LGD', 'FM', 'HH', 'Z4C'], DAYC[4], 2.2)

# 공통 거점 (네이비)
for key, nm, dx in (('APT', '홍콩공항', 1), ('H', '숙소', 1)):
    x, y = OV.mm(*P[key])
    if key == 'APT': badge(x, y, 5.2, '✈', NAVY, MSO_SHAPE.OVAL, size=7)
    else: badge(x, y, 4.6, 'H', NAVY, MSO_SHAPE.ROUNDED_RECTANGLE, size=7.5)
    tb(x + 3.2 if key == 'APT' else x - 13.5, y - 2.3 - (0 if key == 'APT' else 4.6), 10.5 if key == 'H' else 20, 4.6, [[(nm, 7.5, NAVY, F_MED)]], fill=WHITE, anchor=MSO_ANCHOR.MIDDLE, margin=0.5)

def mid(b, fx=0.5, fy=0.5): return (b[0] + (b[2] - b[0]) * fx, b[1] + (b[3] - b[1]) * fy)
ZL2C = (150, 48)
exec(open(os.path.join(SCR, 'ov_labels_v55.py'), encoding='utf-8').read())

# 하단 범례 4개 (일정표 열 순서)
LGY = 31.5 + OV.Hd + 2; LW = (OW - 3 * 4) / 4
AREAS = {1: 'Causeway Bay · Wan Chai · Tsim Sha Tsui · Jordan', 2: 'Prince Edward · Disneyland · Central', 3: 'Peak · Central · Soho · Kennedy Town · TST', 4: 'Quarry Bay · Causeway Bay'}
for i, d in enumerate(DAYS):
    x = 12 + i * (LW + 4); col = DAYC[d['no']]
    rect(x, LGY, LW, 15, tint(col, 0.06), None)
    rect(x, LGY, LW, 1.2, col)
    tb(x + 2, LGY + 2, LW - 4, 5, [[(f"DAY {d['no']:02d}  ", 8.5, col, 'B'), (f"{d['date']} {d['dow']}", 8.5, NAVY, F_MED)]], margin=0.3)
    tb(x + 2, LGY + 6.4, LW - 4, 4.4, [[(d['title'], 8, NAVY)]], margin=0.3)
    tb(x + 2, LGY + 10.3, LW - 4, 4.4, [[(AREAS[d['no']], 6.8, SEC)]], margin=0.3)
tb(12 + OW - 42, LGY - 7, 41, 4.4, [[('지도 데이터 ©2026 Google', 6.5, SEC)]], fill=WHITE, align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.MIDDLE, margin=0.4)
footer('권역 = 일자별 방문 장소의 분포 · 개별 장소와 이동 경로는 일자별 페이지(3~10쪽) 참조', 1)
