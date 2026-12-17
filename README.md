# 샵플링 → CJ대한통운 일괄 배송등록 변환

샵플링 '배송주소' 엑셀을 CJ대한통운 일괄접수 엑셀(A~R 18열, 제목줄 없음)로 바꾸는 도구와 작업 규칙.

- `CLAUDE.md` — 작업 규칙, 열 배치, 주의사항, 알려진 문제 (Claude가 읽는 지침)
- `shopling_to_cj.py` — 변환 스크립트: `pip install openpyxl` 후 `python shopling_to_cj.py 샵플링파일.xlsx`
- `cj_converter.html` — 웹 변환기 페이지 사본. 저장 버튼은 claude.ai 아티팩트 안에서만 작동한다.

주문 엑셀(고객 이름·주소·전화번호)은 `.gitignore`로 막아 두었다. 이 저장소는 비공개(Private)로 유지한다.
