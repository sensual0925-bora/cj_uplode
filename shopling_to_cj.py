# -*- coding: utf-8 -*-
"""
샵플링 배송주소 엑셀 -> CJ대한통운 일괄접수 엑셀(A~R 18열, 제목줄 없음) 변환
사용법:  python shopling_to_cj.py 샵플링파일.xlsx
결과:    CJ_upload_YYYYMMDD.xlsx (같은 폴더)
필요:    pip install openpyxl

샵플링 다운로드 시 필요한 열: 수취인명, 수취인 주소, 수취인우편번호, 수취인휴대폰, 쇼핑몰 상품명, 쇼핑몰 옵션명
있으면 쓰는 열: 주문수량(이름에 '수량'), 배송메세지(배송메세지/배송메시지/배송메모/배송요청/요청사항)
"""
import sys, re, os, datetime
import openpyxl

FREIGHT_CODE = '03'   # 운임구분: 01 선불 / 02 착불 / 03 신용 (계약 조건 확인 후 수정)
PROD_LEN = 15         # 품목명에서 상품명은 앞부분 이 글자 수까지만 쓰고, 옵션은 전부 넣는다
NCOL = 18             # A~R
COL = {'운임구분': 7, '품목명': 10, '받는분성명': 14, '받는분전화번호': 15,
       '받는분우편번호': 16, '받는분주소': 17, '배송메세지1': 18}
OPT_LABEL = re.compile(r'^\s*(색상|컬러|사이즈|옵션|디자인|타입|종류|선택)\s*:\s*')


def clean_item(t):
    t = re.sub(r'[,:/()\[\]]', ' ', t or '')
    return re.sub(r'\s+', ' ', t).strip()


def short_name(p, n=PROD_LEN):
    p = clean_item(p)
    if len(p) <= n:
        return p
    c = p[:n]
    sp = c.rfind(' ')
    if sp >= n // 2:
        c = c[:sp]
    return c.strip() + '..'


def make_item(prod, opt):
    o = clean_item(OPT_LABEL.sub('', str(opt or '')))
    o = re.sub(r'^[^\d\s-]{4,}-', '', o)   # '문어괄사안마기-핑크' -> '핑크' (상품명 반복 제거)
    return [short_name(prod), o]          # [상품명 앞부분, 옵션(+수량)]


def tight(r):
    # '그레이 1개' -> '그레이1개' (옵션이 숫자로 끝나면 '블루3 3개'처럼 띄움 유지)
    m = re.match(r'^(.*\D)\s+(\d+개)$', r)
    return m.group(1) + m.group(2) if m else r


def join_items(items):
    # 같은 상품은 상품명을 한 번만 쓰고 옵션만 이어 붙인다
    m = {}
    for p, r in items:
        m.setdefault(p, [])
        if r.strip():
            m[p].append(r.strip())
    # 송장에는 품목명 앞부분만 찍히므로 옵션·수량을 앞에, 상품명을 뒤에 둔다
    out = []
    for p, rs in m.items():
        rs = [tight(r) for r in rs]
        if rs and all(re.fullmatch(r'\d+개', r) for r in rs):   # 옵션 없는 상품
            out.append(f"{p} {' '.join(rs)}")
        elif rs:
            out.append(f"{' '.join(rs)} {p}")
        else:
            out.append(p)
    return ' 및 '.join(o.strip() for o in out)


def main(src):
    ws = openpyxl.load_workbook(src).active
    H = [str(c.value).strip() if c.value else '' for c in ws[1]]
    need = ['수취인명', '수취인 주소', '수취인우편번호', '수취인휴대폰', '쇼핑몰 상품명', '쇼핑몰 옵션명']
    miss = [n for n in need if n not in H]
    if miss:
        sys.exit(f'샵플링 파일에 필요한 열이 없습니다: {miss}')
    groups, warn, msgs = {}, [], {}
    qcol = next((h for h in H if '수량' in h.replace(' ', '')), None)
    if not qcol:
        warn.append('수량 칸이 없어 상품 개수를 알 수 없음 (샵플링 다운로드 양식에 수량 추가 필요)')
    mcol = next((h for h in H if re.search(r'배송메[세시]지|배송메모|배송요청|요청사항', h.replace(' ', ''))), None)
    if not mcol:
        warn.append('배송메세지 칸이 없어 고객 요청사항이 송장에 안 들어감 (샵플링 다운로드 양식에 배송메세지 추가 필요)')
    for r in ws.iter_rows(min_row=2, values_only=True):
        d = dict(zip(H, r))
        if not d['수취인명']:
            continue
        name = str(d['수취인명']).strip()
        phone = str(d['수취인휴대폰'] or '').strip()
        zipc = re.sub(r'\D', '', str(d['수취인우편번호'] or ''))
        zipc = zipc.zfill(5) if zipc else ''
        addr = re.sub(r'\s+', ' ', str(d['수취인 주소'] or '')).strip()
        if not phone or re.fullmatch(r'0\d{1,2}-?0{3,4}-?0{4}', phone):
            warn.append(f'{name}: 전화번호 확인 필요 ({phone})')
        if not zipc:
            warn.append(f'{name}: 우편번호 없음')
        item = make_item(d['쇼핑몰 상품명'], d['쇼핑몰 옵션명'])
        if qcol:
            q = int(re.sub(r'\D', '', str(d[qcol] or '')) or 1)
            item[1] = (item[1] + f' {q}개').strip()
        key = (name, phone, zipc, addr)
        groups.setdefault(key, []).append(item)   # 동일 수취인 합포장
        m = re.sub(r'\s+', ' ', str(d[mcol] or '')).strip() if mcol else ''
        if m and m not in msgs.setdefault(key, []):
            msgs[key].append(m)

    wb = openpyxl.Workbook(); o = wb.active; o.title = 'Sheet1'
    for key, items in groups.items():
        name, phone, zipc, addr = key
        row = [''] * NCOL
        row[COL['운임구분']-1] = FREIGHT_CODE
        row[COL['품목명']-1] = join_items(items)
        row[COL['받는분성명']-1] = name
        row[COL['받는분전화번호']-1] = phone
        row[COL['받는분우편번호']-1] = zipc
        row[COL['받는분주소']-1] = addr
        msg = ' / '.join(msgs.get(key, []))
        if len(msg) > 100:
            warn.append(f'{name}: 배송메세지 100자 초과 — 뒷부분 잘림')
        row[COL['배송메세지1']-1] = msg[:100]
        o.append(row)
    for row in o.iter_rows():
        for c in row:
            c.number_format = '@'
    out = os.path.join(os.path.dirname(os.path.abspath(src)),
                       f'CJ_upload_{datetime.date.today():%Y%m%d}.xlsx')
    wb.save(out)
    print(f'완료: {out}  (송장 {len(groups)}건)')
    for w in warn:
        print('[확인] ' + w)


if __name__ == '__main__':
    if len(sys.argv) < 2:
        sys.exit('사용법: python shopling_to_cj.py 샵플링파일.xlsx')
    main(sys.argv[1])
