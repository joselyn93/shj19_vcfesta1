from decimal import Decimal, ROUND_HALF_UP, ROUND_FLOOR, ROUND_CEILING
from io import BytesIO
from copy import copy
import re
import numpy as np
from scipy.optimize import milp, Bounds, LinearConstraint
from scipy.sparse import lil_matrix
from openpyxl import load_workbook
from openpyxl.formula import Tokenizer
from openpyxl.utils.cell import range_boundaries, coordinate_from_string, column_index_from_string
from openpyxl.utils import get_column_letter
from openpyxl.styles import PatternFill, Font
from openpyxl.comments import Comment

UNIT_FACTORS = {'원': 1, '천원': 1000, '만원': 10000, '백만원': 1000000, '억원': 100000000, '조원': 1000000000000}
UNIT_FACTORS_BY_CATEGORY = {
    '금액': {unit: dec_factor for unit, dec_factor in UNIT_FACTORS.items()},
    '길이': {
        '밀리미터 (mm)': Decimal('0.001'),
        '센티미터 (cm)': Decimal('0.01'),
        '미터 (m)': Decimal('1'),
        '킬로미터 (km)': Decimal('1000'),
    },
    '넓이': {
        '제곱밀리미터 (mm²)': Decimal('0.000001'),
        '제곱센티미터 (cm²)': Decimal('0.0001'),
        '제곱미터 (m²)': Decimal('1'),
        '평': Decimal(400) / Decimal(121),
        '헥타르 (ha)': Decimal('10000'),
        '제곱킬로미터 (km²)': Decimal('1000000'),
    },
    '무게': {
        '밀리그램 (mg)': Decimal('0.000001'),
        '그램 (g)': Decimal('0.001'),
        '킬로그램 (kg)': Decimal('1'),
        '톤 (t)': Decimal('1000'),
    },
    '부피': {
        '밀리리터 (mL)': Decimal('0.000001'),
        '리터 (L)': Decimal('0.001'),
        '세제곱미터 (m³)': Decimal('1'),
    },
}
UNIT_MARKERS_BY_CATEGORY = {
    '금액': {unit: unit for unit in UNIT_FACTORS},
    '길이': {
        '밀리미터 (mm)': 'mm', '센티미터 (cm)': 'cm',
        '미터 (m)': 'm', '킬로미터 (km)': 'km',
    },
    '넓이': {
        '제곱밀리미터 (mm²)': 'mm²', '제곱센티미터 (cm²)': 'cm²',
        '제곱미터 (m²)': 'm²', '평': '평',
        '헥타르 (ha)': 'ha', '제곱킬로미터 (km²)': 'km²',
    },
    '무게': {
        '밀리그램 (mg)': 'mg', '그램 (g)': 'g',
        '킬로그램 (kg)': 'kg', '톤 (t)': 't',
    },
    '부피': {
        '밀리리터 (mL)': 'mL', '리터 (L)': 'L',
        '세제곱미터 (m³)': 'm³',
    },
}
UNIT_ENGLISH_ALIASES = {
    '금액': {
        '원': ('KRW', 'South Korean won', '₩'),
        '천원': ('thousand won', 'thousand KRW', 'KRW thousand'),
        '만원': ('ten thousand won', '10,000 won', 'ten thousand KRW'),
        '백만원': ('million won', '1,000,000 won', 'million KRW'),
        '억원': ('hundred million won', '100 million won', '100,000,000 won'),
        '조원': ('trillion won', '1 trillion won', 'trillion KRW'),
    },
    '길이': {
        '밀리미터 (mm)': ('millimeter', 'millimeters', 'millimetre', 'millimetres'),
        '센티미터 (cm)': ('centimeter', 'centimeters', 'centimetre', 'centimetres'),
        '미터 (m)': ('meter', 'meters', 'metre', 'metres'),
        '킬로미터 (km)': ('kilometer', 'kilometers', 'kilometre', 'kilometres'),
    },
    '넓이': {
        '제곱밀리미터 (mm²)': (
            'square millimeter', 'square millimeters', 'square millimetre',
            'square millimetres', 'sq mm', 'sq. mm', 'mm2',
        ),
        '제곱센티미터 (cm²)': (
            'square centimeter', 'square centimeters', 'square centimetre',
            'square centimetres', 'sq cm', 'sq. cm', 'cm2',
        ),
        '제곱미터 (m²)': (
            'square meter', 'square meters', 'square metre', 'square metres',
            'sq m', 'sq. m', 'm2',
        ),
        '평': ('pyeong', 'pyung'),
        '헥타르 (ha)': ('hectare', 'hectares'),
        '제곱킬로미터 (km²)': (
            'square kilometer', 'square kilometers', 'square kilometre',
            'square kilometres', 'sq km', 'sq. km', 'km2',
        ),
    },
    '무게': {
        '밀리그램 (mg)': ('milligram', 'milligrams'),
        '그램 (g)': ('gram', 'grams', 'gramme', 'grammes'),
        '킬로그램 (kg)': ('kilogram', 'kilograms', 'kilogramme', 'kilogrammes'),
        '톤 (t)': ('tonne', 'tonnes', 'metric ton', 'metric tons'),
    },
    '부피': {
        '밀리리터 (mL)': ('milliliter', 'milliliters', 'millilitre', 'millilitres'),
        '리터 (L)': ('liter', 'liters', 'litre', 'litres'),
        '세제곱미터 (m³)': (
            'cubic meter', 'cubic meters', 'cubic metre', 'cubic metres', 'm3',
        ),
    },
}


def dec(x): return Decimal(str(x))
def rnd(x): return int(x.to_integral_value(rounding=ROUND_HALF_UP))
def numeric(x): return isinstance(x,(int,float)) and not isinstance(x,bool)
def detectable_value(cell): return numeric(cell.value) or cell.data_type == 'f'
def maximal_ranges(ranges):
    unique=list(dict.fromkeys(ranges))
    bounds={area:range_boundaries(area) for area in unique}
    return [
        area for area in unique
        if not any(
            other != area
            and other_bounds[0] <= bounds[area][0]
            and other_bounds[1] <= bounds[area][1]
            and other_bounds[2] >= bounds[area][2]
            and other_bounds[3] >= bounds[area][3]
            for other,other_bounds in bounds.items()
        )
    ]

def detect(ws):
    # Conservative: explicit total labels and a contiguous numeric/formula rectangle.
    totals={'합계','총계','계','소계','total'}
    norm=lambda v: re.sub(r'\s+','',str(v)).lower()
    out=[]
    for row in ws.iter_rows():
        for c in row:
            if norm(c.value) not in totals: continue
            for rr in range(c.row+1,min(ws.max_row,c.row+300)+1):
                for cc in range(1,c.column):
                    if norm(ws.cell(rr,cc).value) not in totals: continue
                    r0=c.row+1; c0=cc+1
                    if rr<=r0 or c.column<=c0: continue
                    cells=[ws.cell(r,k) for r in range(r0,rr+1) for k in range(c0,c.column+1)]
                    if all(detectable_value(x) for x in cells):
                        out.append(f'{ws.cell(r0,c0).coordinate}:{ws.cell(rr,c.column).coordinate}')
    if out:
        return maximal_ranges(out)

    for r in range(1, ws.max_row+1):
        for c in range(1, ws.max_column+1):
            if not detectable_value(ws.cell(r,c)):
                continue
            rr=r
            while rr<=ws.max_row and detectable_value(ws.cell(rr,c)):
                rr+=1
            cc=c
            while cc<=ws.max_column and detectable_value(ws.cell(r,cc)):
                cc+=1
            rr-=1; cc-=1
            if rr-r>=1 and cc-c>=1:
                rect=[ws.cell(y,x) for y in range(r,rr+1) for x in range(c,cc+1)]
                if all(detectable_value(x) for x in rect):
                    out.append(f'{ws.cell(r,c).coordinate}:{ws.cell(rr,cc).coordinate}')
    return maximal_ranges(out)


def unit_marker_candidates(ws):
    return [
        cell for row in ws.iter_rows() for cell in row
        if isinstance(cell.value, str) and '단위' in cell.value
    ]


def solve(matrix, divisor=100000, digits=0, conversion_factor=None):
    # Last row and column are totals. Strictly verify source consistency.
    m,n=len(matrix),len(matrix[0]); a=[[dec(v) for v in row] for row in matrix]
    if m<2 or n<2: raise ValueError('최소 2행 × 2열 필요 (합계 포함)')
    for i in range(m):
        if sum(a[i][:-1])!=a[i][-1]: raise ValueError(f'원본 가로 합계 불일치: 범위 내 {i+1}행')
    for j in range(n):
        if sum(a[i][j] for i in range(m-1))!=a[-1][j]: raise ValueError(f'원본 세로 합계 불일치: 범위 내 {j+1}열')
    scale=10**digits
    factor = dec(conversion_factor) if conversion_factor is not None else Decimal(1)/dec(divisor)
    x=[v*factor*scale for row in a for v in row]
    lo=[int(v.to_integral_value(rounding=ROUND_FLOOR)) for v in x]; hi=[int(v.to_integral_value(rounding=ROUND_CEILING)) for v in x]; normal=[rnd(v) for v in x]
    # Optimize binary increments above floor to avoid large integer magnitudes.
    A=lil_matrix((m+n+1,m*n)); rhs=[]
    for i in range(m):
        for j in range(n-1): A[i,i*n+j]=1
        A[i,i*n+n-1]=-1
        rhs.append(lo[i*n+n-1]-sum(lo[i*n:i*n+n-1]))
    for j in range(n):
        for i in range(m-1): A[m+j,i*n+j]=1
        A[m+j,(m-1)*n+j]=-1
        rhs.append(lo[(m-1)*n+j]-sum(lo[i*n+j] for i in range(m-1)))
    A[-1,-1]=1; rhs.append(normal[-1]-lo[-1]); rhs=np.array(rhs,float)
    cost=np.array([float(abs(Decimal(l+1)-v)-abs(Decimal(l)-v)) for l,v in zip(lo,x)])
    # Primary objective: total absolute deviation, including margins.
    con=LinearConstraint(A.tocsr(),rhs,rhs); bounds=Bounds(np.zeros(m*n),np.array(hi)-np.array(lo))
    res=milp(cost,integrality=np.ones(m*n),bounds=bounds,constraints=con,options={'time_limit':30})
    if not res.success: raise ValueError('보정 최적해를 확인하지 못했습니다: '+res.message)
    y=[l+int(round(z)) for l,z in zip(lo,res.x)]
    if any(sum(y[i*n:i*n+n-1])!=y[i*n+n-1] for i in range(m)) or any(sum(y[i*n+j] for i in range(m-1))!=y[(m-1)*n+j] for j in range(n)) or y[-1]!=normal[-1] or any(not l<=v<=h for l,v,h in zip(lo,y,hi)): raise ValueError('최종 검증 실패')
    return [(str(v/scale),b/scale,c/scale) for v,b,c in zip(x,normal,y)]

def solve_totals(matrix, total_rows=None, total_cols=None, digits=0, conversion_factor=None):
    total_rows=set(total_rows or []); total_cols=set(total_cols or [])
    m,n=len(matrix),len(matrix[0])
    if m<2 or n<2:
        raise ValueError('최소 2행 × 2열 숫자 표가 필요합니다.')

    a=[[dec(v) for v in row] for row in matrix]
    scale=10**digits
    factor=dec(conversion_factor) if conversion_factor is not None else Decimal(1)
    x=[v*factor*scale for row in a for v in row]
    lo=[int(v.to_integral_value(rounding=ROUND_FLOOR)) for v in x]
    hi=[int(v.to_integral_value(rounding=ROUND_CEILING)) for v in x]
    normal=[rnd(v) for v in x]

    A=lil_matrix((m*n+m+n,m*n)); rhs=[]; constraint_count=0
    for i in range(m):
        for j in range(n):
            if i in total_rows or j in total_cols:
                A[constraint_count,i*n+j]=1
                rhs.append(normal[i*n+j]-lo[i*n+j]); constraint_count+=1

    for i in range(m):
        if i in total_rows:
            continue
        for j in total_cols:
            for k in range(n):
                if k not in total_cols:
                    A[constraint_count,i*n+k]=1
            A[constraint_count,i*n+j]=-1
            rhs.append(lo[i*n+j]-sum(lo[i*n+k] for k in range(n) if k not in total_cols)); constraint_count+=1

    for j in range(n):
        if j in total_cols:
            continue
        for i in total_rows:
            for k in range(m):
                if k not in total_rows:
                    A[constraint_count,k*n+j]=1
            A[constraint_count,i*n+j]=-1
            rhs.append(lo[i*n+j]-sum(lo[k*n+j] for k in range(m) if k not in total_rows)); constraint_count+=1

    if constraint_count==0:
        raise ValueError('세로 합계 행 또는 가로 합계 열을 하나 이상 지정해야 합니다.')

    A=A.tocsr()[:constraint_count]; rhs=np.array(rhs[:constraint_count],float)
    cost=np.array([float(abs(Decimal(l+1)-v)-abs(Decimal(l)-v)) for l,v in zip(lo,x)])
    res=milp(cost,integrality=np.ones(m*n),bounds=Bounds(np.zeros(m*n),np.array(hi)-np.array(lo)),constraints=LinearConstraint(A,rhs,rhs),options={'time_limit':30})
    if not res.success:
        raise ValueError('합계 제약을 만족하는 보정값을 찾지 못했습니다: '+res.message)

    y=[l+int(round(z)) for l,z in zip(lo,res.x)]
    for i in range(m):
        if i not in total_rows:
            for j in total_cols:
                if sum(y[i*n+k] for k in range(n) if k not in total_cols) != y[i*n+j]:
                    raise ValueError('가로 합계 검증에 실패했습니다.')
    for j in range(n):
        if j not in total_cols:
            for i in total_rows:
                if sum(y[k*n+j] for k in range(m) if k not in total_rows) != y[i*n+j]:
                    raise ValueError('세로 합계 검증에 실패했습니다.')

    return [(str(v/scale),b/scale,c/scale) for v,b,c in zip(x,normal,y)]

def unit_divisor(source='천원', target='억원', category='금액'):
    factors = UNIT_FACTORS_BY_CATEGORY.get(category)
    if factors is None or source not in factors or target not in factors:
        raise ValueError('지원하지 않는 원본 또는 변환 단위입니다.')
    if source == target:
        raise ValueError('원본 단위와 변환 단위가 같습니다.')
    return Decimal(factors[source]) / Decimal(factors[target])


def unit_marker_aliases(category, unit):
    marker = UNIT_MARKERS_BY_CATEGORY.get(category, {}).get(unit, unit)
    english_aliases = UNIT_ENGLISH_ALIASES.get(category, {}).get(unit, ())
    return sorted({unit, re.sub(r'\s+', '', unit), marker, *english_aliases},
                  key=len, reverse=True)


def find_unit_marker(text, category, unit):
    for alias in unit_marker_aliases(category, unit):
        alias_pattern = r'\s*'.join(re.escape(part) for part in alias.split())
        if alias.isascii() and re.search(r'[A-Za-z]', alias):
            pattern = rf'(?<![A-Za-z]){alias_pattern}(?![A-Za-z])'
            match = re.search(pattern, text, re.IGNORECASE)
        else:
            match = re.search(alias_pattern, text, re.IGNORECASE if alias.isascii() else 0)
        if match:
            return match
    return None


def replace_unit_marker(text, category, source, target):
    match = find_unit_marker(text, category, source)
    if not match:
        raise ValueError(f'단위 표기 셀에 원본 단위({source})가 없습니다.')
    target_marker = UNIT_MARKERS_BY_CATEGORY.get(category, {}).get(target, target)
    return text[:match.start()] + target_marker + text[match.end():]


def sum_formula_value(ws, coordinate, visiting=None):
    visiting = set() if visiting is None else visiting
    key = (ws.title, coordinate)
    if key in visiting:
        raise ValueError(f'{ws.title} {coordinate}: 순환 참조 수식은 계산할 수 없습니다.')

    cell = ws[coordinate]
    if numeric(cell.value):
        return dec(cell.value)
    if cell.data_type != 'f':
        return None

    visiting.add(key)
    try:
        tokens = Tokenizer(cell.value).items
        if (len(tokens) < 3 or tokens[0].type != 'FUNC' or tokens[0].subtype != 'OPEN'
                or tokens[0].value.upper() != 'SUM(' or tokens[-1].type != 'FUNC'
                or tokens[-1].subtype != 'CLOSE'):
            raise ValueError(f'{ws.title} {coordinate}: SUM 함수 수식만 계산할 수 있습니다.')

        total = Decimal(0)
        for token in tokens[1:-1]:
            if token.type == 'SEP' and token.subtype == 'ARG':
                continue
            if token.type == 'OPERAND' and token.subtype == 'NUMBER':
                total += dec(token.value)
                continue
            if token.type != 'OPERAND' or token.subtype != 'RANGE':
                raise ValueError(f'{ws.title} {coordinate}: 지원하지 않는 SUM 수식 형식입니다.')

            match = re.fullmatch(
                r"(?:(?:'((?:[^']|'')+)'|([^!]+))!)?"
                r'(\$?[A-Z]{1,3}\$?\d+)(?::(\$?[A-Z]{1,3}\$?\d+))?',
                token.value,
                re.IGNORECASE,
            )
            if not match:
                raise ValueError(f'{ws.title} {coordinate}: SUM 참조 범위를 해석할 수 없습니다.')
            sheet_name = (match.group(1).replace("''", "'") if match.group(1)
                          else match.group(2))
            source_ws = ws.parent[sheet_name] if sheet_name else ws
            first = match.group(3).replace('$', '')
            last = (match.group(4) or first).replace('$', '')
            min_col, min_row, max_col, max_row = range_boundaries(f'{first}:{last}')
            for row in source_ws.iter_rows(min_row=min_row, max_row=max_row,
                                           min_col=min_col, max_col=max_col):
                for referenced_cell in row:
                    if numeric(referenced_cell.value):
                        total += dec(referenced_cell.value)
                    elif referenced_cell.data_type == 'f':
                        referenced_value = sum_formula_value(
                            source_ws, referenced_cell.coordinate, visiting
                        )
                        if referenced_value is not None:
                            total += referenced_value
        return total
    finally:
        visiting.remove(key)


def convert(data, specs, digits=0, divisor=None, target='억원', review=True, source='천원', category='금액'):
    wb=load_workbook(BytesIO(data)); records=[]; used=set(); checks=[]
    for spec in specs:
        sheet,area,unit_cell = spec[0],spec[1],spec[2]
        balance_mode = spec[3] if len(spec)>3 else True
        horizontal_input = spec[4] if len(spec)>4 else ''
        vertical_input = spec[5] if len(spec)>5 else ''
        constraint_target = spec[6] if len(spec)>6 else ''
        constraint_sources = spec[7] if len(spec)>7 else ''
        ws=wb[sheet]; c1,r1,c2,r2=range_boundaries(area); cells=[[ws.cell(r,c) for c in range(c1,c2+1)] for r in range(r1,r2+1)]
        flat=[c for row in cells for c in row]
        if any((sheet,c.coordinate) in used for c in flat): raise ValueError('중복 범위')
        original_values=[c.value for c in flat]
        source_values=[]
        for c in flat:
            if numeric(c.value):
                source_values.append(c.value)
            elif c.data_type == 'f':
                value=sum_formula_value(ws,c.coordinate)
                if value is None: raise ValueError(f'{sheet} {area}: 수식 결과가 숫자가 아닙니다 ({c.coordinate})')
                source_values.append(value)
            else:
                raise ValueError(f'{sheet} {area}: 빈칸·문자는 지원하지 않습니다 ({c.coordinate})')
        if unit_cell:
            u=ws[unit_cell]
            if u in flat or not isinstance(u.value,str): raise ValueError('단위 표기 셀을 올바르게 선택하세요.')
            if not find_unit_marker(u.value,category,source):
                raise ValueError(f'단위 표기 셀에 원본 단위({source})가 없습니다.')
        conversion_factor=unit_divisor(source,target,category)
        arbitrary_constraints=parse_constraint_lines(constraint_sources,cells[0][0].coordinate,cells[-1][-1].coordinate)
        source_matrix=[source_values[i:i+len(cells[0])] for i in range(0,len(source_values),len(cells[0]))]
        if arbitrary_constraints:
            result=solve_constraints(source_matrix,cells[0][0].coordinate,arbitrary_constraints,digits=digits,conversion_factor=conversion_factor)
        elif balance_mode:
            total_cols=[]
            for token in str(horizontal_input).replace(' ',',').split(','):
                token=token.strip()
                if not token:
                    continue
                if token.isdigit():
                    excel_col=int(token)
                else:
                    excel_col=0
                    for ch in token.upper():
                        if ch.isalpha(): excel_col=excel_col*26+ord(ch)-64
                        else: raise ValueError('가로 합계 열 형식이 올바르지 않습니다.')
                total_cols.append(excel_col-c1)

            total_rows=[]
            for token in str(vertical_input).replace(' ',',').split(','):
                token=token.strip()
                if token.isdigit():
                    excel_row=int(token)
                    total_rows.append(excel_row-r1)

            if any(j<0 or j>=len(cells[0]) for j in total_cols):
                raise ValueError('가로 합계 열이 선택한 범위 밖에 있습니다.')
            if any(i<0 or i>=len(cells) for i in total_rows):
                raise ValueError('세로 합계 행이 선택한 범위 밖에 있습니다.')

            result=solve_totals(source_matrix,total_rows=total_rows,total_cols=total_cols,digits=digits,conversion_factor=conversion_factor)
        else:
            scale=10**digits
            result=[]
            for source_value in source_values:
                exact=dec(source_value)*conversion_factor
                normal=rnd(exact*scale)/scale
                result.append((str(exact),normal,normal))
        for index,(c,(exact,normal,final)) in enumerate(zip(flat,result)):
            original=original_values[index]; delta=round(final-normal,digits); used.add((sheet,c.coordinate)); records.append([sheet,c.coordinate,original,exact,normal,final,delta,'합계 일치 보정' if delta else '일반 반올림'])
            c.value=final; c.number_format='#,##0'+('.'+'0'*digits if digits else '')
            if review and delta:
                c.fill=PatternFill('solid',fgColor='FFF2CC' if delta>0 else 'FCE4D6'); f=copy(c.font); f.bold=True; c.font=f
                c.comment=Comment(f'원본: {original} {source}\n환산: {exact} {target}\n일반 반올림: {normal}\n최종: {final}\n조정: {delta:+g}','StatConvert')
        if unit_cell:
            ws[unit_cell].value=replace_unit_marker(u.value,category,source,target)
    if review:
        review_headers=['시트','셀',f'원본({source})',f'환산값({target})','일반 반올림',f'최종({target})','조정량','사유']
        for name, rows, headers in [('변환전후비교',records,review_headers),('조정내역',[r for r in records if r[6]],review_headers),('검증결과',checks,['시트','범위','결과'])]:
            w=wb.create_sheet(name); w.append(headers)
            for row in rows: w.append(row)
            for c in w[1]: c.font=Font(bold=True,color='FFFFFF'); c.fill=PatternFill('solid',fgColor='244662')
            w.freeze_panes='A2'; w.auto_filter.ref=w.dimensions
            for col in w.columns: w.column_dimensions[col[0].column_letter].width=22
    out=BytesIO(); wb.save(out); return out.getvalue(),records

def solve_constraints(matrix, top_left_coordinate, constraints, digits=0, conversion_factor=None):
    m,n=len(matrix),len(matrix[0])
    col_text,row_text=coordinate_from_string(top_left_coordinate)
    c1=column_index_from_string(col_text); r1=int(row_text)
    a=[[dec(v) for v in row] for row in matrix]
    scale=10**digits
    factor=dec(conversion_factor) if conversion_factor is not None else Decimal(1)
    x=[v*factor*scale for row in a for v in row]
    lo=[int(v.to_integral_value(rounding=ROUND_FLOOR)) for v in x]
    hi=[int(v.to_integral_value(rounding=ROUND_CEILING)) for v in x]
    normal=[rnd(v) for v in x]

    def index_for_coordinate(coordinate):
        col_text,row_text=coordinate_from_string(coordinate.strip())
        j=column_index_from_string(col_text)-c1
        i=int(row_text)-r1
        if i<0 or i>=m or j<0 or j>=n:
            raise ValueError(f'합계 관계의 셀 {coordinate}이 선택 범위 밖에 있습니다.')
        return i*n+j

    if not constraints:
        raise ValueError('합계 관계를 하나 이상 선택하세요.')

    A=lil_matrix((len(constraints),m*n)); rhs=[]
    for k,(target_coordinate,source_coordinates) in enumerate(constraints):
        target=index_for_coordinate(target_coordinate)
        A[k,target]=-1
        for source in source_coordinates:
            A[k,index_for_coordinate(source)]+=1
        rhs.append(lo[target]-sum(lo[index_for_coordinate(source)] for source in source_coordinates))

    cost=np.array([float(abs(Decimal(l+1)-v)-abs(Decimal(l)-v)) for l,v in zip(lo,x)])
    rhs=np.array(rhs,float)
    res=milp(cost,integrality=np.ones(m*n),bounds=Bounds(np.zeros(m*n),np.array(hi)-np.array(lo)),constraints=LinearConstraint(A.tocsr(),rhs,rhs),options={'time_limit':30})
    if not res.success:
        relationship_text=' / '.join(f'{target}={",".join(sources)}' for target,sources in constraints)
        raise ValueError('합계 관계를 동시에 만족하는 보정값을 찾지 못했습니다. 원본 데이터와 소계 관계가 서로 충돌하거나 변환 범위가 틀렸을 수 있습니다. 관계: '+relationship_text)

    y=[l+int(round(z)) for l,z in zip(lo,res.x)]
    for target_coordinate,source_coordinates in constraints:
        target=y[index_for_coordinate(target_coordinate)]
        source_sum=sum(y[index_for_coordinate(source)] for source in source_coordinates)
        if target!=source_sum:
            raise ValueError(f'{target_coordinate} = 합계({", ".join(source_coordinates)}) 검증에 실패했습니다.')

    return [(str(v/scale),b/scale,c/scale) for v,b,c in zip(x,normal,y)]

def parse_source_ranges(constraint_sources, top_left_coordinate):
    c1,r1=coordinate_from_string(top_left_coordinate)
    c1=column_index_from_string(c1)
    r1=int(r1)
    source_coordinates=[]
    for source_expression in str(constraint_sources).split(','):
        source_expression=source_expression.strip()
        if ':' in source_expression:
            start,end=source_expression.split(':',1)
            sc,sr=coordinate_from_string(start.strip())
            ec,er=coordinate_from_string(end.strip())
            sc=column_index_from_string(sc); ec=column_index_from_string(ec)
            for row in range(int(sr),int(er)+1):
                for col in range(sc,ec+1):
                    source_coordinates.append(get_column_letter(col)+str(row))
        else:
            source_coordinates.append(source_expression)
    return source_coordinates

def parse_constraint_lines(text, top_left_coordinate, bottom_right_coordinate=None):
    constraints=[]

    if bottom_right_coordinate:
        tc,tr=coordinate_from_string(top_left_coordinate)
        bc,br=coordinate_from_string(bottom_right_coordinate)
        c1=column_index_from_string(tc)
        c2=column_index_from_string(bc)
        r1=int(tr)
        r2=int(br)
    else:
        c1,r1=coordinate_from_string(top_left_coordinate)
        c1=column_index_from_string(c1)
        r1=int(r1)
        c2=r1
        r2=r1

    for line in str(text).splitlines():
        line=line.strip()
        if not line:
            continue
        if '=' not in line:
            raise ValueError(f"합계 관계 형식이 올바르지 않습니다: {line}")

        target_text,source_text=line.split('=',1)
        target_text=target_text.strip().upper()
        source_text=source_text.strip().upper()

        # Whole-column form accepts both B열=... and B=...
        column_target=re.fullmatch(r'([A-Z]+)(?:열)?',target_text)
        if column_target:
            target_col=column_index_from_string(column_target.group(1))
            source_cols=[]
            for part in re.split(r'\+|,',source_text):
                part=part.strip()
                column_range=re.fullmatch(r'([A-Z]+)(?:열)?:([A-Z]+)(?:열)?',part)
                if column_range:
                    source_start=column_index_from_string(column_range.group(1))
                    source_end=column_index_from_string(column_range.group(2))
                    if source_start>source_end:
                        raise ValueError(f"열 범위 순서가 올바르지 않습니다: {part}")
                    source_cols.extend(range(source_start,source_end+1))
                else:
                    single_column=re.fullmatch(r'([A-Z]+)(?:열)?',part)
                    if not single_column:
                        raise ValueError(f"열 합계 형식이 올바르지 않습니다: {part}")
                    source_cols.append(column_index_from_string(single_column.group(1)))
            source_cols=list(dict.fromkeys(source_cols))
            for row in range(r1,r2+1):
                sources=[get_column_letter(col)+str(row) for col in source_cols]
                constraints.append((get_column_letter(target_col)+str(row),sources))
            continue

        # Whole-row form accepts both 4행=... and 4=...
        row_target=re.fullmatch(r'(\d+)(?:행)?',target_text)
        if row_target:
            target_row=int(row_target.group(1))
            source_rows=[]
            for part in re.split(r'\+|,',source_text):
                part=part.strip()
                row_range=re.fullmatch(r'(\d+)(?:행)?:(\d+)(?:행)?',part)
                if row_range:
                    source_start,source_end=int(row_range.group(1)),int(row_range.group(2))
                    if source_start>source_end:
                        raise ValueError(f"행 범위 순서가 올바르지 않습니다: {part}")
                    source_rows.extend(range(source_start,source_end+1))
                else:
                    single_row=re.fullmatch(r'(\d+)(?:행)?',part)
                    if not single_row:
                        raise ValueError(f"행 합계 형식이 올바르지 않습니다: {part}")
                    source_rows.append(int(single_row.group(1)))

            source_rows=list(dict.fromkeys(source_rows))
            for col in range(c1,c2+1):
                col_letter=get_column_letter(col)
                sources=[col_letter+str(row) for row in source_rows]
                constraints.append((col_letter+str(target_row),sources))
            continue

        # Existing exact and compact range forms remain supported.
        if ':' in target_text and ':' in source_text:
            tc1,tr1=coordinate_from_string(target_text.split(':',1)[0])
            tc2,tr2=coordinate_from_string(target_text.split(':',1)[1])
            sc1,sr1=coordinate_from_string(source_text.split(':',1)[0])
            sc2,sr2=coordinate_from_string(source_text.split(':',1)[1])
            target_c1=column_index_from_string(tc1); target_c2=column_index_from_string(tc2)
            source_c1=column_index_from_string(sc1); source_c2=column_index_from_string(sc2)

            if int(tr1)==int(tr2):
                target_row=int(tr1)
                for offset,col in enumerate(range(target_c1,target_c2+1)):
                    source_col=source_c1+offset
                    sources=[get_column_letter(source_col)+str(row) for row in range(int(sr1),int(sr2)+1)]
                    constraints.append((get_column_letter(col)+str(target_row),sources))
            elif int(tr1)!=int(tr2) and target_c1==target_c2:
                for row in range(int(tr1),int(tr2)+1):
                    sources=[get_column_letter(col)+str(row) for col in range(source_c1,source_c2+1)]
                    constraints.append((get_column_letter(target_c1)+str(row),sources))
            continue

        source_coordinates=[]
        for expression in source_text.split(','):
            source_coordinates.extend(parse_source_ranges(expression,top_left_coordinate))
        constraints.append((target_text,source_coordinates))
    return constraints

def expand_compact_constraints(text, top_left_coordinate):
    return [line.strip() for line in str(text).splitlines() if line.strip()]
