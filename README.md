# 홍콩 방문 일정 (2026.12.29 ~ 2027.01.02)

- 사이트: https://vrtjpgtzkv-byte.github.io/hk-trip/ (index.html, 주소 고정)
- 일정 내용(텍스트): [itinerary.md](itinerary.md) — 질문·수정 요청은 이 파일 기준

## 수정 방법
1. `src/days_v53.py` 에서 일정(sch) · 장소(places) · 지도 핀(pins) · 동선(segs)을 고친다
2. `python src/build_v53.py` → `src/out/` 에 PPTX 생성 (필요: python-pptx, Pillow, lxml)
3. LibreOffice 로 PDF 변환 → 페이지를 JPG로 바꿔 index.html 생성 (2쪽 Google 링크는 &lt;a&gt; 오버레이)
4. itinerary.md 도 같은 내용으로 갱신 → index.html 덮어쓰기 → push (주소는 그대로)

## 폴더
- `src/` 빌드 원본 (일정 데이터 · 빌드 스크립트 · 사진 `wm/` `ph/` · 지도 `maps/`)
- 사진: Wikimedia Commons · Wikipedia, 지도: Google 지도 화면
