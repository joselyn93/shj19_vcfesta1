from io import BytesIO
from decimal import Decimal
import re
import difflib
from openpyxl import load_workbook, Workbook
from openpyxl.styles import PatternFill, Font
from openpyxl.utils.cell import range_boundaries
from openpyxl.utils import get_column_letter


def read(data):
    return load_workbook(BytesIO(data), data_only=True), load_workbook(BytesIO(data), data_only=False)


def numeric(v):
    return isinstance(v, (int, float, Decimal)) and not isinstance(v, bool)


def label(v):
    return ' '.join(str(v).split()).strip() if v is not None else ''


def normalize_label(v):
    s = label(v)
    s = re.sub(r'\s+', '', s)
    s = re.sub(r'[()\[\],./\\_-]+', '', s)
    return s.lower()


def extract(ws, formulas, area):
    a, b, c, d = range_boundaries(area)
    if c-a < 1 or d-b < 1:
        raise ValueError('첫 행은 열 제목, 첫 열은 행 제목이어야 합니다.')
    if (c-a)*(d-b) > 100000:
        raise ValueError('표 하나당 최대 100,000개 데이터 셀을 지원합니다.')
    rows = [label(ws.cell(r, a).value) for r in range(b+1, d+1)]
    cols = [label(ws.cell(b, k).value) for k in range(a+1, c+1)]
    for names in (rows, cols):
        if any(not x for x in names) or len(set(normalize_label(x) for x in names)) != len(names):
            raise ValueError('행·열 제목이 비어 있거나 고유하지 않습니다. 범위를 확인하세요.')
    out = {}
    for i, r in enumerate(rows, b+1):
        for j, k in enumerate(cols, a+1):
            cell = ws.cell(i, j)
            v = cell.value
            state = ('수식 캐시 없음' if v is None and formulas.cell(i, j).data_type == 'f'
                     else '숫자' if numeric(v)
                     else '빈칸' if v is None else '비숫자')
            out[(r, k)] = (v, state, cell.coordinate)
    return out


def detect_tables(ws, max_tables=30):
    """Conservative discovery of rectangular numeric blocks with title headers."""
    candidates = []
    max_row, max_col = ws.max_row, ws.max_column
    for r1 in range(1, max_row+1):
        for c1 in range(1, max_col+1):
            if not numeric(ws.cell(r1, c1).value):
                continue
            r2, c2 = r1, c1
            while r2 <= max_row and numeric(ws.cell(r2, c1).value):
                r2 += 1
            r2 -= 1
            while c2 <= max_col and numeric(ws.cell(r1, c2).value):
                c2 += 1
            c2 -= 1
            if r2-r1 < 1 or c2-c1 < 1:
                continue
            rect = [[ws.cell(r, c).value for c in range(c1, c2+1)] for r in range(r1, r2+1)]
            if not all(numeric(v) for row in rect for v in row):
                continue
            area = f'{ws.cell(r1, c1).coordinate}:{ws.cell(r2, c2).coordinate}'
            if r1 > 1:
                title = ' / '.join(label(ws.cell(r, c).value) for r in range(1, r1) for c in range(c1, c1+1)
                                   if label(ws.cell(r, c).value))
            else:
                title = ''
            candidates.append({'area': area, 'title': title or ws.title,
                               'row_count': r2-r1+1, 'col_count': c2-c1+1})
    unique = []
    for item in sorted(candidates, key=lambda x: x['row_count']*x['col_count'], reverse=True):
        if not any(item['area'] == x['area'] for x in unique):
            unique.append(item)
        if len(unique) >= max_tables:
            break
    return unique


def extract_unit(ws, area):
    a, b, c, d = range_boundaries(area)
    patterns = [('천원', r'(천\s*원|천원)'), ('원', r'(?<!천)(억원|원)'), ('억원', r'억원'),
                ('명', r'(?<![가-힣])명'), ('건', r'건수|건'), ('%', r'%|퍼센트'), ('㎡', r'㎡|제곱미터')]
    texts = [str(cell.value) for row in ws.iter_rows() for cell in row if cell.value is not None]
    found = []
    for canonical, pattern in patterns:
        if any(re.search(pattern, text) for text in texts):
            found.append(canonical)
    # More specific units take precedence.
    for canonical in ('천원', '억원', '원', '명', '건', '%', '㎡'):
        if canonical in found:
            return canonical
    return '미확인'


def table_title(ws, area):
    a, b, c, d = range_boundaries(area)
    titles = []
    for r in range(1, b+1):
        for k in range(a, c+1):
            v = label(ws.cell(r, k).value)
            if v:
                titles.append(v)
    return ' / '.join(dict.fromkeys(titles)) or ws.title


def compare(old, new, old_to_new=None):
    old_to_new = old_to_new or {}
    result = []
    for r, k in dict.fromkeys([*new, *old]):
        nr, nk = old_to_new.get((r, k), (r, k))
        a, sa, ca = old.get((r, k), (None, '항목 없음', ''))
        b, sb, cb = new.get((nr, nk), (None, '항목 없음', ''))
        diff = rate = None
        if sa == sb == '숫자':
            x, y = Decimal(str(a)), Decimal(str(b))
            diff = float(y-x)
            if x == 0:
                status = '비교 가능' if y == 0 else '0 기준 변동'
                rate = 0.0 if y == 0 else None
            else:
                rate = float((y-x)/abs(x)*100)
                status = '비교 가능'
        elif sa == '항목 없음':
            status = '신규 항목'
        elif sb == '항목 없음':
            status = '누락 항목'
        else:
            status = f'전년: {sa} / 현년: {sb}'
        result.append(dict(zip(
            ['행 항목','열 항목','전년도','현년도','증감액','증감률(%)','상태','전년 셀','현년 셀'],
            [r,k,a,b,diff,rate,status,ca,cb])))
    return result


def suggest_matches(old_labels, new_labels):
    """Return exact and high-confidence fuzzy suggestions only; never silently compare uncertain pairs."""
    suggestions = {}
    for old in old_labels:
        old_norm = normalize_label(old)
        exact = [new for new in new_labels if normalize_label(new) == old_norm]
        if exact:
            suggestions[old] = exact[0]
            continue
        choices = difflib.get_close_matches(old_norm, [normalize_label(x) for x in new_labels], n=1, cutoff=.78)
        if choices:
            original = next(x for x in new_labels if normalize_label(x) == choices[0])
            suggestions[old] = original
    return suggestions


def flagged(row, threshold):
    rate = row['증감률(%)']
    return rate is not None and rate != 0 and abs(rate) >= threshold


def color(row, threshold):
    if flagged(row, threshold):
        return 'FCE4D6' if row['증감률(%)'] < 0 else 'FFF2CC'
    if row['상태'] not in ('비교 가능', '변동 없음'):
        return 'DDEBF7'
    return None


def export(records, threshold, oldname='', newname='', oldarea='', newarea='', flagged_only=False):
    selected = ([r for r in records if flagged(r, threshold) or color(r, threshold)]
                if flagged_only else list(records))
    wb = Workbook()
    ws = wb.active
    ws.title = '전년 대비 비교'
    headers = list(selected[0].keys()) if selected else ['행 항목','열 항목','전년도','현년도','증감액','증감률(%)','상태','전년 셀','현년 셀']
    ws.append(headers + ['검토 대상'])
    for row in selected:
        ws.append([row[h] for h in headers] + ['기준 초과' if flagged(row, threshold)
                   else '별도 검토' if color(row, threshold) else ''])
        fill = color(row, threshold)
        if fill:
            for j in range(3, 8):
                ws.cell(ws.max_row, j).fill = PatternFill('solid', fgColor=fill)
        for j in (3,4,5):
            ws.cell(ws.max_row, j).number_format = '#,##0.########'
        ws.cell(ws.max_row,6).number_format = '0.00"%"'
    for cell in ws[1]:
        cell.fill = PatternFill('solid', fgColor='17365D')
        cell.font = Font(color='FFFFFF', bold=True)
    ws.freeze_panes = 'C2'
    ws.auto_filter.ref = ws.dimensions
    for i, w in enumerate([25,25,19,19,19,18,42,15,15,18], 1):
        ws.column_dimensions[get_column_letter(i)].width = w

    anomaly = wb.create_sheet('이상 증감 항목')
    anomaly.append(headers)
    for row in selected:
        if flagged(row, threshold):
            anomaly.append([row[h] for h in headers])
    for cell in anomaly[1]:
        cell.fill = PatternFill('solid', fgColor='17365D')
        cell.font = Font(color='FFFFFF', bold=True)

    info = wb.create_sheet('검수 설정')
    for item in [('전년 시트',oldname),('현년 시트',newname),('전년 범위',oldarea),('현년 범위',newarea),
                 ('증감률 기준(%)',threshold),('계산식','(현년-전년)/ABS(전년) × 100'),
                 ('0 기준','0→비영 값은 별도 검토'),('매칭','행·열 제목 완전 일치 및 확인된 유사 매칭'),
                 ('주의','다른 단위 표는 비교하지 않습니다.')]:
        info.append(item)
    info.column_dimensions['A'].width = 25
    info.column_dimensions['B'].width = 85
    buf = BytesIO()
    wb.save(buf)
    return buf.getvalue()
