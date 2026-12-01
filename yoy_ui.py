import streamlit as st
import pandas as pd
import json
from io import BytesIO
from openpyxl import load_workbook
from openpyxl.utils.cell import range_boundaries
from yoy import read, extract, compare, flagged, color, export, extract_unit, table_title, detect_tables, suggest_matches


_ORIGINAL_TABLE_COMPONENT = st.components.v2.component(
    "statconvert_original_tables",
    html="""
    <div class="stat-table-root">
      <div class="stat-table-column">
        <div class="stat-table-title" id="old-title"></div>
        <div class="stat-table-scroll" id="old-scroll"><table id="old-table"></table></div>
      </div>
      <div class="stat-table-column">
        <div class="stat-table-title" id="new-title"></div>
        <div class="stat-table-scroll" id="new-scroll"><table id="new-table"></table></div>
      </div>
    </div>
    """,
    css="""
    .stat-table-root { display:grid; grid-template-columns:minmax(0,1fr) minmax(0,1fr); gap:16px; width:100%; }
    .stat-table-column { min-width:0; }
    .stat-table-title { height:28px; font-weight:700; color:#1f2937; padding:4px 2px; }
    .stat-table-scroll { height:420px; overflow:auto; border:1px solid #dbe3ed; background:#fff; }
    table { border-collapse:collapse; min-width:max-content; font-size:13px; }
    th, td { border:1px solid #dde4ec; padding:7px 9px; min-width:82px; white-space:nowrap; }
    th { position:sticky; top:0; z-index:2; background:#eef3f8; color:#1f2937; }
    th.row-head { left:0; z-index:3; }
    td.row-title { position:sticky; left:0; z-index:1; background:#f8fafc; font-weight:600; }
    td.current-cell { cursor:pointer; }
    td.increase { background:#FFF2CC !important; color:#704c00; font-weight:700; }
    td.decrease { background:#FCE4D6 !important; color:#9c0006; font-weight:700; }
    td.special { background:#DDEBF7 !important; color:#1f4e79; }
    """,
    js="""
    export default function(component) {
      const { data, parentElement, setTriggerValue } = component;
      const oldTitle = parentElement.querySelector('#old-title');
      const newTitle = parentElement.querySelector('#new-title');
      const oldScroll = parentElement.querySelector('#old-scroll');
      const newScroll = parentElement.querySelector('#new-scroll');
      const oldTable = parentElement.querySelector('#old-table');
      const newTable = parentElement.querySelector('#new-table');

      oldTitle.textContent = data.oldTitle;
      newTitle.textContent = data.newTitle;

      function escapeText(value) {
        if (value === null || value === undefined) return '';
        const span = document.createElement('span');
        span.textContent = String(value);
        return span.innerHTML;
      }

      function drawTable(table, matrix, highlightMap) {
        table.innerHTML = '';
        (matrix || []).forEach((row, r) => {
          const tr = document.createElement('tr');
          row.forEach((value, c) => {
            const cell = document.createElement(r === 0 || c === 0 ? 'th' : 'td');
            cell.innerHTML = escapeText(value);
            if (r === 0) cell.className = c === 0 ? 'corner-head' : 'column-head';
            if (c === 0) cell.className = r === 0 ? 'corner-head row-head' : 'row-title row-head';
            if (r > 0 && c > 0 && highlightMap && table.id === 'new-table') {
              const detail = highlightMap[r + ':' + c];
              if (detail) {
                cell.classList.add('current-cell', detail.kind);
                cell.dataset.row = r;
                cell.dataset.col = c;
                cell.onclick = () => setTriggerValue('selected', {
                  rowLabel: matrix[r][0],
                  colLabel: matrix[0][c],
                  current: value,
                  old: detail.old,
                  change: detail.change,
                  rate: detail.rate,
                  status: detail.status,
                  kind: detail.kind
                });
              }
            }
            tr.appendChild(cell);
          });
          table.appendChild(tr);
        });
      }

      drawTable(oldTable, data.oldMatrix, null);
      drawTable(newTable, data.newMatrix, data.highlightMap);

      let syncing = false;
      function sync(source, target) {
        if (syncing) return;
        syncing = true;
        target.scrollTop = source.scrollTop;
        target.scrollLeft = source.scrollLeft;
        requestAnimationFrame(() => { syncing = false; });
      }
      oldScroll.onscroll = () => sync(oldScroll, newScroll);
      newScroll.onscroll = () => sync(newScroll, oldScroll);
    }
    """,
)


def _mount_original_tables(old_title, new_title, old_matrix, new_matrix, highlight_map, key):
    result = _ORIGINAL_TABLE_COMPONENT(
        data={
            'oldTitle': old_title,
            'newTitle': new_title,
            'oldMatrix': old_matrix,
            'newMatrix': new_matrix,
            'highlightMap': highlight_map,
        },
        key=key,
        on_selected_change=lambda: None,
    )
    return getattr(result, 'selected', None)


def _pair_sheets(old_names, new_names):
    exact = [n for n in old_names if n in new_names]
    rest_old = [n for n in old_names if n not in exact]
    rest_new = [n for n in new_names if n not in exact]
    pairs = [(n, n) for n in exact]
    for i, old_name in enumerate(rest_old):
        if i < len(rest_new):
            pairs.append((old_name, rest_new[i]))
    pairs.extend((n, '') for n in rest_old[len(rest_new):])
    pairs.extend(('', n) for n in rest_new[max(0, len(rest_old)-len(rest_new)):])
    return pairs


def _styled_comparison(rows, threshold):
    df = pd.DataFrame(rows)
    if df.empty:
        return df
    df = df.where(pd.notna(df), None)

    def style(row):
        fill = color(row.to_dict(), threshold)
        return [f'background-color: #{fill}; color: #1f2937' if fill and col in ('현년도','증감액','증감률(%)','상태') else ''
                for col in row.index]

    return df.style.apply(style, axis=1).format({'증감률(%)': lambda v: '—' if v is None else f'{v:+,.2f}%'})


def render_yoy():
    st.header('전년 대비 비교', icon=':material/compare_arrows:')
    st.caption('시트와 표를 자동 분석하고 행·열 항목을 대조해 증감률을 검수합니다.')

    left, right = st.columns(2)
    old_file = left.file_uploader('전년도 엑셀', type=['xlsx'], key='yoy_old')
    new_file = right.file_uploader('현년도 엑셀', type=['xlsx'], key='yoy_new')

    threshold = st.number_input('증감률 강조 기준 (%)', min_value=0.0, value=20.0, step=1.0,
                                key='yoy_threshold')

    if not (old_file and new_file):
        st.info('전년도와 현년도 엑셀을 모두 업로드해 주세요.')
        return

    try:
        old_raw, old_formula = read(old_file.getvalue())
        new_raw, new_formula = read(new_file.getvalue())
    except Exception as exc:
        st.error(f'엑셀을 읽을 수 없습니다: {exc}')
        return

    st.subheader('시트 및 표 비교 설정')
    all_records = []
    table_pairs = []

    sheet_pairs = _pair_sheets(old_raw.sheetnames, new_raw.sheetnames)
    for pair_index, (old_name, new_name) in enumerate(sheet_pairs):
        with st.expander(f'{old_name or "누락 시트"}  ↔  {new_name or "신규 시트"}', expanded=len(sheet_pairs) == 1):
            if not old_name or not new_name:
                st.warning('한쪽에만 있는 시트는 신규 또는 누락 항목으로 검토할 수 있지만 비교를 시작하지 않습니다.')
                continue

            old_ws, new_ws = old_raw[old_name], new_raw[new_name]
            old_candidates = detect_tables(old_ws)
            new_candidates = detect_tables(new_ws)
            default_old = old_candidates[0]['area'] if old_candidates else old_ws.calculate_dimension()
            default_new = new_candidates[0]['area'] if new_candidates else new_ws.calculate_dimension()

            ca, cb = st.columns(2)
            old_area = ca.text_input('전년도 표 범위', default_old,
                                     key=f'yoy_old_area_{pair_index}_{old_name}')
            new_area = cb.text_input('현년도 표 범위', default_new,
                                     key=f'yoy_new_area_{pair_index}_{new_name}')

            try:
                old_unit = extract_unit(old_ws, old_area)
                new_unit = extract_unit(new_ws, new_area)
            except Exception:
                old_unit = new_unit = '미확인'

            unit_a, unit_b = st.columns(2)
            unit_a.caption(f'전년도 단위: **{old_unit}**')
            unit_b.caption(f'현년도 단위: **{new_unit}**')
            if old_unit != '미확인' and new_unit != '미확인' and old_unit != new_unit:
                st.error(f'단위가 다릅니다. 전년({old_unit})과 현년({new_unit})을 비교할 수 없습니다.')
                continue

            try:
                old_map = extract(old_ws, old_formula[old_name], old_area)
                new_map = extract(new_ws, new_formula[new_name], new_area)
            except Exception as exc:
                st.error(str(exc))
                continue

            old_rows = list(dict.fromkeys(r for r, _ in old_map))
            new_rows = list(dict.fromkeys(r for r, _ in new_map))
            old_cols = list(dict.fromkeys(k for _, k in old_map))
            new_cols = list(dict.fromkeys(k for _, k in new_map))

            st.caption('행·열 항목은 순서와 관계없이 제목으로 매칭됩니다. 불확실한 항목은 아래에서 직접 수정하세요.')
            ma, mb = st.columns(2)
            row_matches = suggest_matches(old_rows, new_rows)
            col_matches = suggest_matches(old_cols, new_cols)

            manual_key = f'{pair_index}_{old_name}_{new_name}'
            with ma.expander('행 항목 매칭', expanded=False):
                for old_label in old_rows:
                    default = row_matches.get(old_label)
                    options = ['매칭 안 함'] + new_rows
                    idx = options.index(default) if default in options else 0
                    value = st.selectbox(old_label, options, index=idx,
                                         key=f'yoy_row_{manual_key}_{old_label}')
                    if value != '매칭 안 함':
                        row_matches[old_label] = value
                    else:
                        row_matches.pop(old_label, None)
            with mb.expander('열 항목 매칭', expanded=False):
                for old_label in old_cols:
                    default = col_matches.get(old_label)
                    options = ['매칭 안 함'] + new_cols
                    idx = options.index(default) if default in options else 0
                    value = st.selectbox(old_label, options, index=idx,
                                         key=f'yoy_col_{manual_key}_{old_label}')
                    if value != '매칭 안 함':
                        col_matches[old_label] = value
                    else:
                        col_matches.pop(old_label, None)

            mapping = {(r, k): (row_matches.get(r, r), col_matches.get(k, k))
                       for r, k in old_map}
            records = compare(old_map, new_map, mapping)

            for record in records:
                record['시트'] = f'{old_name} ↔ {new_name}'
            all_records.extend(records)
            table_pairs.append((old_name, new_name, old_area, new_area, old_ws, new_ws,
                                old_map, new_map, records, mapping))

    if not all_records:
        st.warning('단위가 일치하는 비교 가능한 표가 없습니다.')
        return

    c1, c2, c3, c4, c5 = st.columns(5)
    abnormal = sum(flagged(r, threshold) for r in all_records)
    increase = sum(flagged(r, threshold) and r['증감률(%)'] > 0 for r in all_records)
    decrease = sum(flagged(r, threshold) and r['증감률(%)'] < 0 for r in all_records)
    special = sum(r['상태'] not in ('비교 가능', '변동 없음') for r in all_records)
    c1.metric('전체 항목', len(all_records))
    c2.metric('이상 증감', abnormal)
    c3.metric('이상 증가', increase)
    c4.metric('이상 감소', decrease)
    c5.metric('신규·누락·특수', special)

    mode = st.segmented_control('결과 필터',
                                ['전체 데이터','이상 증감','증가','감소','신규 및 누락 항목'],
                                selection_mode='single', default='전체 데이터', key='yoy_filter')

    sort_large = st.checkbox('증감률 큰 순으로 정렬', value=True, key='yoy_sort')
    filtered = []
    for r in all_records:
        status = r['상태']
        rate = r['증감률(%)']
        include = (
            mode == '전체 데이터'
            or mode == '이상 증감' and flagged(r, threshold)
            or mode == '증가' and flagged(r, threshold) and rate is not None and rate > 0
            or mode == '감소' and flagged(r, threshold) and rate is not None and rate < 0
            or mode == '신규 및 누락 항목' and status in ('신규 항목','누락 항목','0 기준 변동')
        )
        if include:
            filtered.append(r)

    if sort_large:
        filtered.sort(key=lambda r: abs(r['증감률(%)']) if r['증감률(%)'] is not None else -1,
                      reverse=True)

    st.subheader('검수 결과')
    if filtered:
        event = st.dataframe(_styled_comparison(filtered, threshold),
                             on_select='rerun', selection_mode='single-row',
                             key='yoy_result_table', alt='전년도와 현년도 항목 비교 결과')
        selected_rows = event.selection.rows if hasattr(event, 'selection') else []
        if selected_rows:
            row = filtered[selected_rows[0]]
            with st.container(border=True):
                st.markdown(f"**선택 항목:** {row['행 항목']} / {row['열 항목']}")
                a, b, c, d = st.columns(4)
                a.metric('전년도', row['전년도'])
                b.metric('현년도', row['현년도'])
                c.metric('증감액', row['증감액'])
                d.metric('증감률', '—' if row['증감률(%)'] is None else f"{row['증감률(%)']:+.2f}%")
    else:
        st.success('선택한 필터에 해당하는 항목이 없습니다.')

    st.subheader('원본 표 대조')
    selected_pair = st.selectbox('대조할 시트',
                                 [f'{p[0]} ↔ {p[1]}' for p in table_pairs],
                                 key='yoy_pair_view')
    pair = table_pairs[[f'{p[0]} ↔ {p[1]}' for p in table_pairs].index(selected_pair)]
    old_name, new_name, old_area, new_area, old_ws, new_ws, old_map, new_map, records, mapping = pair

    def to_original_matrix(ws, area):
        a, b, c, d = range_boundaries(area)
        return [[ws.cell(r, k).value for k in range(a, c+1)] for r in range(b, d+1)]

    old_matrix = to_original_matrix(old_ws, old_area)
    new_matrix = to_original_matrix(new_ws, new_area)

    highlight_map = {}
    new_row_labels = [str(row[0]) if row and row[0] is not None else '' for row in new_matrix[1:]]
    new_col_labels = [str(v) if v is not None else '' for v in new_matrix[0][1:]]

    for record in records:
        old_row, old_col = record['행 항목'], record['열 항목']
        mapped_row, mapped_col = mapping.get((old_row, old_col), (old_row, old_col))
        if mapped_row not in new_row_labels or mapped_col not in new_col_labels:
            continue

        rr = new_row_labels.index(mapped_row) + 1
        cc = new_col_labels.index(mapped_col) + 1
        if flagged(record, threshold):
            kind = 'increase' if record['증감률(%)'] > 0 else 'decrease'
        elif record['상태'] not in ('비교 가능', '변동 없음'):
            kind = 'special'
        else:
            continue

        highlight_map[f'{rr}:{cc}'] = {
            'kind': kind,
            'old': record['전년도'],
            'change': record['증감액'],
            'rate': record['증감률(%)'],
            'status': record['상태'],
        }

    selected_detail = _mount_original_tables(
        f'전년도 · {old_name} · 원본 형태',
        f'현년도 · {new_name} · 원본 형태',
        old_matrix,
        new_matrix,
        highlight_map,
        key=f'yoy_original_{old_name}_{new_name}',
    )

    if selected_detail:
        rate = selected_detail.get('rate')
        with st.container(border=True):
            st.markdown(f"**선택 원본 셀:** {selected_detail.get('rowLabel')} / {selected_detail.get('colLabel')}")
            a, b, c, d = st.columns(4)
            a.metric('전년도', selected_detail.get('old'))
            b.metric('현년도', selected_detail.get('current'))
            c.metric('증감액', selected_detail.get('change'))
            d.metric('증감률', '—' if rate is None else f'{float(rate):+.2f}%')

    dl1, dl2 = st.columns(2)
    dl1.download_button('전체 비교 엑셀 다운로드', export(all_records, threshold, '여러 시트', '여러 시트'),
                        'StatConvert_전년대비_전체.xlsx', key='yoy_dl_full')
    dl2.download_button('이상 증감 및 별도 검토 엑셀', export(all_records, threshold, '여러 시트', '여러 시트', flagged_only=True),
                        'StatConvert_전년대비_검수.xlsx', key='yoy_dl_anomaly')
