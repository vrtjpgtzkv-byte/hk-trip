# -*- coding: utf-8 -*-
# PDF → 사이트용 index.html (페이지 JPG + 구글지도 링크 <a> 오버레이)
# 사용: python src/make_html.py "src/out/홍콩 방문 일정_YYMMDD_vX-Y.pdf"   → 저장소 루트 index.html 덮어쓰기
import sys, os, base64, html, fitz
src = sys.argv[1]; d = fitz.open(src)
title = os.path.splitext(os.path.basename(src))[0].replace('홍콩 방문 일정_', '').replace('_', ' ')
parts = ['<!DOCTYPE html><html lang="ko"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">'
         f'<title>홍콩 방문 일정 ({title})</title><style>body{{margin:0;background:#e9e9e9}}.pg{{position:relative;max-width:1100px;margin:16px auto;'
         'box-shadow:0 2px 8px #0003;background:#fff}.pg img{width:100%;display:block}.pg a{position:absolute}</style></head><body>']
n = 0
for p in d:
    b = p.get_pixmap(dpi=150).tobytes('jpeg', jpg_quality=80); W, H = p.rect.width, p.rect.height; a = ''
    for l in p.get_links():
        if not l.get('uri'): continue
        r = l['from']; n += 1
        a += '<a href="%s" target="_blank" rel="noopener" style="left:%.2f%%;top:%.2f%%;width:%.2f%%;height:%.2f%%"></a>' % (
            html.escape(l['uri']), r.x0 / W * 100 - 0.3, r.y0 / H * 100 - 0.3, r.width / W * 100 + 0.6, r.height / H * 100 + 0.6)
    parts.append('<div class="pg"><img src="data:image/jpeg;base64,' + base64.b64encode(b).decode() + '">' + a + '</div>')
parts.append('</body></html>')
out = os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', 'index.html')
open(out, 'w', encoding='utf-8').write(''.join(parts)); print('index.html 작성 · 페이지', d.page_count, '· 링크', n)
