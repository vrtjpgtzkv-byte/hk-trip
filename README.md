# 홍콩 방문 일정 (2026.12.29 ~ 2027.01.02)

- 사이트: https://vrtjpgtzkv-byte.github.io/hk-trip/ (index.html, 주소 고정)
- 일정 내용(텍스트): [itinerary.md](itinerary.md) — 질문·수정 요청은 이 파일 기준

## 수정 방법 (저장소만으로 가능)
준비: Python (python-pptx · Pillow · lxml · PyMuPDF), LibreOffice, Noto Sans KR 폰트

1. `src/days_v56.py` (최신 버전 파일) 에서 일정(sch) · 장소(places) · 지도 핀(pins) · 동선(segs) 수정
   - 1쪽 권역 종합도는 `src/overview_v55.py` (권역) · `src/ov_labels_v55.py` (라벨)
   - 새 버전은 `days_v56.py` → `days_v57.py`, `build_v56.py` → `build_v57.py` 로 복사 후 파일 안 버전명 변경
   - `src/phc/` · `src/out/` 폴더가 없으면 먼저 만들 것 (gitignore 대상)
2. `python src/build_v56.py` → `src/out/홍콩 방문 일정_YYMMDD_vX-Y.pptx`
3. `soffice --headless --convert-to pdf --outdir src/out "src/out/<pptx>"`
4. `python src/make_html.py "src/out/<pdf>"` → 루트 `index.html` 덮어쓰기 (구글지도 링크 포함)
5. `itinerary.md` 도 같은 내용으로 수정 → commit · push → 1~2분 뒤 같은 주소에 반영

## 폴더
- `src/` 빌드 원본 (일정 데이터 · 빌드 스크립트 · 사진 `wm/` `ph/` · 지도 `maps/`)
- 사진: Wikimedia Commons · Wikipedia, 지도: Google 지도 화면
