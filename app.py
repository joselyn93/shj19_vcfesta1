import streamlit as st
from io import BytesIO
from openpyxl import load_workbook
from openpyxl.utils.cell import range_boundaries
from engine import detect, convert
import pandas as pd
import base64
from pathlib import Path

st.set_page_config(page_title='통계딱맞춤', page_icon='🎄', layout='wide')

st.html("""
<style>
  @import url('https://cdn.jsdelivr.net/gh/orioncactus/pretendard@v1.3.9/dist/web/static/pretendard.min.css');
  :root { --pine:#176b4d; --red:#ba3a43; --cream:#fffaf3; --gold:#d5a84b; }
  html, body, [class*="css"] { font-family:'Pretendard', 'Malgun Gothic', sans-serif !important; }
  [data-testid="stAppViewContainer"] {
    background:
      radial-gradient(circle at 12% 12%, rgba(255,255,255,.9) 0 2px, transparent 3px) 0 0/34px 34px,
      linear-gradient(180deg,#f8f4ea 0%,#fffdf8 100%);
  }
  [data-testid="stHeader"] { display:none; }
  [data-testid="stSidebar"] { display:none; }
  [data-testid="stAppViewBlockContainer"] {
    max-width:1120px;
    padding-top:28px;
    padding-bottom:44px;
  }
  [data-testid="stToolbar"] { display:none; }
  .christmas-header {
    display:flex;
    align-items:center;
    justify-content:space-between;
    margin-bottom:18px;
    padding:12px 8px 14px;
    border-bottom:1px solid #eadfc9;
  }
  .brand {
    display:flex; align-items:center; gap:10px;
    color:#315846; font-size:30px; font-weight:800;
  }
  .brand-badge {
    width:42px; height:42px; border-radius:50%;
    display:grid; place-items:center;
    background:#176b4d; color:white; font-size:21px;
    box-shadow:0 5px 14px rgba(23,107,77,.16);
  }
  .season-badge {
    color:#9a4348; background:#fff1ef;
    border:1px solid #efd0cc; border-radius:999px;
    padding:7px 12px; font-size:13px; font-weight:700;
  }
  .hero-card {
    position:relative;
    overflow:hidden;
    min-height:300px;
    border-radius:28px;
    background:linear-gradient(135deg,#1f7454 0%,#2e8b69 58%,#83b79e 100%);
    box-shadow:0 18px 40px rgba(65,94,78,.12);
  }
  .hero-card-inner {
    min-height:300px;
    display:grid;
    grid-template-columns:1.15fr .85fr;
    align-items:center;
  }
  .hero-copy { padding:38px 42px; color:white; }
  .hero-copy h1 { margin:0 0 12px; color:white; font-size:42px; line-height:1.12; }
  .hero-copy p { max-width:520px; margin:0; color:#eef7f1; font-size:17px; line-height:1.7; }
  .hero-snow { position:absolute; inset:0; pointer-events:none; opacity:.75; }
  .hero-snow::before, .hero-snow::after {
    content:"❅  ·  ❄  ·  ❅"; position:absolute; color:white;
    font-size:20px; letter-spacing:30px; white-space:nowrap;
  }
  .hero-snow::before { top:24px; left:28px; }
  .hero-snow::after { right:-40px; bottom:18px; }
  .character-image {
    height:300px; display:flex; align-items:flex-end; justify-content:center;
    background:radial-gradient(circle at 50% 62%,rgba(255,255,255,.27),transparent 58%);
  }
  .character-image img {
    max-width:100%; max-height:290px; object-fit:contain;
    filter:drop-shadow(0 12px 18px rgba(23,78,55,.20));
  }
  [data-testid="stFileUploader"] section {
    background:white; border:2px dashed #bed8cb; border-radius:18px;
  }
  [data-testid="stExpander"] {
    border:2px solid #c7d8cc; border-radius:16px; background:#fffefb;
    box-shadow:0 7px 18px rgba(49,88,70,.07);
  }
  [data-testid="stTextInput"] input,
  [data-testid="stTextArea"] textarea {
    background:#fffef8 !important;
    border:2px solid #b7cbbd !important;
    border-radius:10px !important;
  }
  [data-testid="stTextInput"] input:focus,
  [data-testid="stTextArea"] textarea:focus {
    border-color:#176b4d !important;
    box-shadow:0 0 0 3px rgba(23,107,77,.12) !important;
  }
  [data-baseweb="select"] > div {
    background:#fffef8 !important;
    border:2px solid #b7cbbd !important;
    border-radius:10px !important;
  }
  [data-testid="stNumberInput"] input {
    background:#fffef8 !important;
    border:2px solid #b7cbbd !important;
  }
  .step-heading {
    display:flex; align-items:center; gap:10px;
    color:#315846; margin:22px 0 10px;
  }
  .step-number {
    width:36px; height:36px; border-radius:50%;
    display:inline-grid; place-items:center;
    background:#176b4d; color:white;
    font-size:17px; font-weight:800;
  }
  h2, h3 { color:#315846; }
  .warm-caption { color:#8a7c64; }
  @media (max-width:800px) {
    .brand { font-size:24px; }
    .brand small { font-size:13px !important; }
    .hero-card-inner { grid-template-columns:1fr; }
    .character-image { height:220px; }
    .hero-copy { padding:30px 26px 10px; }
    .hero-copy h1 { font-size:34px; }
  }
  [data-testid="stWidgetLabel"] p {
    color:#315846 !important;
    font-size:15px !important;
    font-weight:800 !important;
  }
  [data-testid="stExpander"] summary {
    background:#edf7f1;
    color:#315846;
    font-weight:800;
  }
  [data-testid="stExpander"] details[open] summary {
    border-bottom:1px solid #c7d8cc;
  }
  [data-testid="stButton"] button[kind="primary"] {
    box-shadow:0 8px 18px rgba(186,58,67,.18);
  }
</style>
<div class="christmas-header">
  <div class="brand"><span class="brand-badge">🎄</span><span>통계딱맞춤 <small style="color:#7a806f;font-size:15px;font-weight:700">(단위 자동 변환! 노가다Zero!)</small></span></div>
  <div style="text-align:right;color:#315846;font-family:'Pretendard','Malgun Gothic',sans-serif;font-size:15px;font-weight:750;line-height:1.45">
    바이브코딩페스타 제출물<br><span style="color:#7a806f;font-size:13px;font-weight:650">행정안전부 서혜정</span>
  </div>
</div>
""")

def character_image_data_uri():
    image_path = Path(__file__).parent / 'assets' / 'characters.jpg'
    image_bytes = image_path.read_bytes()
    return 'data:image/jpeg;base64,' + base64.b64encode(image_bytes).decode('ascii')

st.markdown(f"""
<div class="hero-card">
  <div class="hero-snow"></div>
  <div class="hero-card-inner">
    <div class="hero-copy">
      <h1>단위 변환하면서 반올림,<br>합계 맞추기 어려우셨죠?</h1>
      <p>다행이와 부리부리가 단위 변환과 합계 보정을 도와드려요.<br>원본은 그대로 두고, 제출용 엑셀만 포장해 드립니다.</p>
    </div>
    <div class="character-image"><div style="text-align:center"><div style="font-size:96px;line-height:0.95">🐿️&nbsp;&nbsp;🦉</div><div style="display:flex;justify-content:center;gap:52px;margin-top:-2px;color:white;font-size:16px;font-weight:800"><span>다행이</span><span>부리부리</span></div></div></div>
  </div>
</div>
""", unsafe_allow_html=True)

st.markdown("### 엑셀 파일을 올려주세요")
st.caption('엑셀 파일 1개만 첨부하세요. 천원·억원 변환과 합계 검수를 한 번에 진행합니다.', help='파일은 이 컴퓨터에서만 처리됩니다. 한 번에 여러 파일을 첨부할 수 없습니다.')

upload_col, character_col = st.columns([3.2, 1], vertical_alignment="center")
with upload_col:
    f = st.file_uploader('원본 엑셀 (.xlsx) · 1개 파일', type=['xlsx'], accept_multiple_files=False)
with character_col:
    st.markdown("""
    <div style="text-align:center">
      <div style="font-size:72px;line-height:1.1">🐿️&nbsp;🦉</div>
      <div style="display:flex;justify-content:center;gap:24px;margin-top:6px;color:#315846;font-size:14px;font-weight:800">
        <span>다행이</span><span>부리부리</span>
      </div>
    </div>
    """, unsafe_allow_html=True)

if f:
    data = f.getvalue()
    try:
        wb = load_workbook(BytesIO(data))
    except Exception as e:
        st.error(str(e)); st.stop()

    st.markdown('<div class="step-heading"><span class="step-number">1</span><h3 style="margin:0">단위와 소수점 설정</h3></div>', unsafe_allow_html=True)
    unit_a, unit_b, unit_c = st.columns(3)
    source_unit = unit_a.selectbox(
        '원본 단위',
        ['원', '천원', '만원', '백만원', '억원', '조원'],
        index=1,
        help='엑셀 숫자에 이미 적용된 단위를 선택합니다.',
    )
    target_unit = unit_b.selectbox(
        '변환할 단위',
        ['원', '천원', '만원', '백만원', '억원', '조원'],
        index=4,
        help='엑셀 숫자를 변환하여 저장할 단위를 선택합니다.',
    )
    digits = unit_c.selectbox(
        '소수점 자릿수',
        [0,1,2,3],
        help='결과 단위로 표시할 소수점 자리 수입니다. 천원→억원 변환과는 별개의 설정입니다.',
    )

    if source_unit == target_unit:
        st.warning('원본 단위와 변환할 단위가 같습니다. 다른 변환 단위를 선택해 주세요.')
        st.stop()

    st.markdown('<div class="step-heading"><span class="step-number">2</span><h3 style="margin:0">변환할 데이터 범위 선택</h3></div>', unsafe_allow_html=True)
    st.caption('예: 엑셀에서 변환할 숫자가 B3부터 D6까지라면 범위는 `B3:D6`입니다. 합계 행·열이 없으면 합계 보정을 선택하지 않아도 됩니다.')

    specs = []
    for name in wb.sheetnames:
        ws = wb[name]
        candidates = detect(ws)
        with st.expander(name, expanded=bool(candidates)):
            st.caption('엑셀 시트의 숫자 영역을 아래 범위에서 확인하거나 직접 입력하세요.')
            if candidates:
                st.success(f'자동 탐지된 숫자 영역: {", ".join(candidates)}')
            else:
                st.info('자동 탐지 후보가 없습니다. 예: B3:D6 처럼 시작 셀과 끝 셀을 입력하세요.')

            unit_cells = [
                c.coordinate for row in ws.iter_rows() for c in row
                if isinstance(c.value, str) and (source_unit in c.value or '단위' in c.value)
            ]
            if unit_cells:
                st.caption('단위 표기 후보: ' + ', '.join(unit_cells))

            count = st.number_input('추가 변환 영역 개수', 0, 20,
                                    1, key=name+'count',
                                    help='일반적으로 이 시트의 전체 숫자 표는 범위 1개로 선택합니다. 서로 다른 독립 표가 있을 때만 개수를 늘리세요.')
            for i in range(count):
                a, b = st.columns(2)
                area_label = '기본 변환 범위' if i == 0 else f'추가 변환 범위 {i}'
                area = a.text_input(area_label,
                                    candidates[0] if candidates else '',
                                    key=f'{name}{i}area',
                                    help='시트의 전체 숫자 표를 한 번에 선택합니다. 합계와 소계도 이 범위 안에 포함해 주세요.')
                unit = b.text_input('단위 표기 위치 (선택)', key=f'{name}{i}unit',
                                    help='예: A1 또는 B2. 단위 표기를 함께 변경할 때만 입력하세요.')

                st.markdown('**합계·소계 자연어 입력**')
                a1, b1 = st.columns(2)
                vertical_pattern = a1.text_input(
                    '열 전체 합계 표현', key=f'{name}{i}vpattern',
                    placeholder='B열 = D열+E열+F열',
                    help='선택 범위의 모든 행에서 지정 열의 합계 관계를 적용합니다.',
                )
                horizontal_pattern = b1.text_input(
                    '행 전체 합계 표현', key=f'{name}{i}hpattern',
                    placeholder='9행 = 8행+10행:25행',
                    help='단일 행과 행 범위를 + 또는 ,로 함께 지정할 수 있습니다. 예: 9행 = 8행+10행:25행',
                )
                constraint_lines = st.text_area(
                    '추가 소계 또는 전체 합계 관계',
                    key=f'{name}{i}constraints', height=100,
                    placeholder='B4 = C4:F4\nB5 = C5:F5',
                    help='위 패턴에 포함되지 않는 특별한 소계나 교차 합계를 줄마다 입력합니다.',
                )

                if area:
                    try:
                        c1,r1,c2,r2=range_boundaries(area)
                        preview=[[ws.cell(r,c).value for c in range(c1,c2+1)] for r in range(r1,min(r2,r1+8)+1)]
                        st.caption(f'선택 미리보기: {area} · 최대 8행')
                        st.dataframe(pd.DataFrame(preview), height=180, hide_index=True, alt='선택한 엑셀 범위 미리보기')
                    except Exception:
                        st.error('범위 형식이 올바르지 않습니다. 예: B3:D6')
                    compact_text='\n'.join([x for x in (vertical_pattern,horizontal_pattern,constraint_lines) if x.strip()])
                    specs.append((name, area, unit, bool(compact_text.strip()), '', '', '', compact_text))

    signature = (data, tuple(specs), digits, source_unit, target_unit)
    if st.session_state.get('signature') != signature:
        st.session_state.pop('result', None)
        st.session_state['signature'] = signature

    st.markdown('<div class="step-heading"><span class="step-number">3</span><h3 style="margin:0">변환 실행</h3></div>', unsafe_allow_html=True)
    if st.button('선택한 범위 변환 및 검증', type='primary', disabled=(not specs or source_unit == target_unit), help='범위 미리보기를 확인한 뒤 실행하세요.'):
        try:
            review, records = convert(data, specs, digits, target=target_unit, source=source_unit)
            clean, _ = convert(data, specs, digits, target=target_unit, source=source_unit, review=False)
            st.session_state['result'] = (review, clean, records, source_unit, target_unit)
        except Exception as e:
            st.session_state.pop('result', None)
            st.error(str(e))

    if 'result' in st.session_state:
        review, clean, records, source_unit, target_unit = st.session_state['result']
        df = pd.DataFrame(records, columns=['시트','셀',f'원본({source_unit})',f'환산값({target_unit})','일반 반올림',f'최종({target_unit})','조정량','사유'])
        a, b, c = st.columns(3)
        a.metric('변환 셀', len(df))
        b.metric('추가 조정 셀', int((df['조정량'] != 0).sum()))
        c.metric('합계 오류', 0)

        mode = st.segmented_control('보기', ['전체','조정만','상향','하향'],
                                    selection_mode='single', default='전체')
        d = (df if mode == '전체' else df[df['조정량'] != 0] if mode == '조정만'
             else df[df['조정량'] > 0] if mode == '상향'
             else df[df['조정량'] < 0])

        def style(row):
            color = ('background-color: #fff2cc; color: #704c00' if row['조정량'] > 0
                     else 'background-color: #fce4d6; color: #9c0006' if row['조정량'] < 0 else '')
            return [color if col in [f'최종({target_unit})','조정량'] else '' for col in row.index]

        st.dataframe(d.style.apply(style, axis=1), alt='단위 변환 및 합계 보정 검수 결과')
        base_name = Path(f.name).stem
        st.download_button('검수용 엑셀', review, f'{base_name}_검수용.xlsx')
        st.download_button('제출용 엑셀', clean, f'{base_name}_제출용.xlsx')
