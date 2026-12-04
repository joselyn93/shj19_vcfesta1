import unittest
from decimal import Decimal
from io import BytesIO
from openpyxl import Workbook, load_workbook
from engine import convert, detect, find_unit_marker, unit_marker_candidates, solve, solve_totals, solve_constraints, parse_source_ranges, parse_constraint_lines, unit_divisor, UNIT_ENGLISH_ALIASES


class Test(unittest.TestCase):
    def test_round(self):
        a = [[140000, 240000, 380000], [340000, 440000, 780000], [480000, 680000, 1160000]]
        r = solve(a)
        y = [v[2] for v in r]
        self.assertEqual(y[-1], 12)
        self.assertEqual(y[0] + y[1], y[2])
        self.assertEqual(y[0] + y[3], y[6])
        self.assertTrue(any(v[1] != v[2] for v in r))

    def test_negative(self):
        self.assertEqual(solve([[-150000, -150000], [-150000, -150000]])[-1][2], -2)

    def test_bad(self):
        with self.assertRaises(ValueError):
            solve([[1, 2], [1, 2]])

    def test_unit_conversion(self):
        self.assertEqual(unit_divisor('천원', '억원'), Decimal('0.00001'))
        self.assertEqual(unit_divisor('억원', '천원'), Decimal('100000'))
        self.assertEqual(unit_divisor('원', '만원'), Decimal('0.0001'))
        self.assertEqual(unit_divisor('조원', '억원'), Decimal('10000'))

    def test_same_unit_conversion_rejected(self):
        with self.assertRaises(ValueError):
            unit_divisor('억원', '억원')

    def test_category_unit_conversions(self):
        self.assertEqual(unit_divisor('미터 (m)', '킬로미터 (km)', '길이'), Decimal('0.001'))
        self.assertEqual(unit_divisor('제곱미터 (m²)', '평', '넓이'), Decimal('0.3025'))
        self.assertEqual(unit_divisor('킬로그램 (kg)', '톤 (t)', '무게'), Decimal('0.001'))
        self.assertEqual(unit_divisor('리터 (L)', '세제곱미터 (m³)', '부피'), Decimal('0.001'))

    def test_unknown_category_unit_rejected(self):
        with self.assertRaises(ValueError):
            unit_divisor('미터 (m)', '킬로미터 (km)', '금액')

    def test_sum_formula_is_replaced_with_converted_number(self):
        workbook = Workbook()
        sheet = workbook.active
        sheet.title = 'Data'
        sheet['A1'] = 1000
        sheet['A2'] = 2000
        sheet['A3'] = '=SUM(A1:A2)'
        source = BytesIO()
        workbook.save(source)

        converted, records = convert(
            source.getvalue(), [('Data', 'A1:A3', '', False)],
            source='원', target='천원', digits=0,
        )

        result = load_workbook(BytesIO(converted), data_only=True)
        self.assertEqual(result['Data']['A3'].value, 3)
        self.assertEqual(records[2][2], '=SUM(A1:A2)')

    def test_lowercase_range_and_unit_marker_are_accepted(self):
        workbook = Workbook()
        sheet = workbook.active
        sheet.title = 'Data'
        sheet['A1'] = 2500
        sheet['B1'] = '단위: ml'
        source = BytesIO()
        workbook.save(source)

        converted, _ = convert(
            source.getvalue(), [('Data', 'a1:a1', 'B1', False)],
            source='밀리리터 (mL)', target='리터 (L)', category='부피', digits=2,
        )

        result = load_workbook(BytesIO(converted), data_only=True)
        self.assertEqual(result['Data']['A1'].value, 2.5)
        self.assertEqual(result['Data']['B1'].value, '단위: L')

    def test_detect_includes_formula_cells_in_numeric_region(self):
        workbook = Workbook()
        sheet = workbook.active
        sheet['A1'] = 1
        sheet['B1'] = 2
        sheet['A2'] = 3
        sheet['B2'] = '=SUM(A1:B1)'

        self.assertEqual(detect(sheet), ['A1:B2'])

    def test_detect_returns_only_outer_formula_table_range(self):
        workbook = Workbook()
        sheet = workbook.active
        for row in range(7, 19):
            for col in range(2, 6):
                sheet.cell(row, col, row + col)
        sheet['E18'] = '=SUM(B18:D18)'

        self.assertEqual(detect(sheet), ['B7:E18'])

    def test_unit_marker_candidates_require_unit_label(self):
        workbook = Workbook()
        sheet = workbook.active
        sheet['A1'] = '(단위: 원)'
        sheet['A2'] = '강원특별자치도'
        sheet['A3'] = '수원시'

        self.assertEqual([cell.coordinate for cell in unit_marker_candidates(sheet)], ['A1'])

    def test_unit_marker_accepts_short_and_compact_labels(self):
        for marker in ('단위: mL', '단위: 밀리리터(mL)'):
            with self.subTest(marker=marker):
                workbook = Workbook()
                sheet = workbook.active
                sheet.title = 'Data'
                sheet['A1'] = 2500
                sheet['B1'] = marker
                source = BytesIO()
                workbook.save(source)

                converted, _ = convert(
                    source.getvalue(), [('Data', 'A1:A1', 'B1', False)],
                    source='밀리리터 (mL)', target='리터 (L)',
                    category='부피', digits=2,
                )

                result = load_workbook(BytesIO(converted), data_only=True)
                self.assertEqual(result['Data']['A1'].value, 2.5)
                self.assertEqual(result['Data']['B1'].value, '단위: L')

    def test_all_english_unit_aliases_are_recognized(self):
        for category, unit_aliases in UNIT_ENGLISH_ALIASES.items():
            for unit, aliases in unit_aliases.items():
                for alias in aliases:
                    with self.subTest(category=category, unit=unit, alias=alias):
                        self.assertIsNotNone(
                            find_unit_marker(f'Unit: {alias.upper()}', category, unit)
                        )

    def test_flexible_total_positions_top_left(self):
        matrix = [
            [300, 100, 200],
            [100, 40, 60],
            [200, 60, 140],
        ]
        result = solve_totals(matrix, total_rows={0}, total_cols={0}, digits=0)
        y = [r[2] for r in result]
        self.assertEqual(y[1] + y[2], y[0])
        self.assertEqual(y[3] + y[6], y[0])

    def test_explicit_subtotal_constraints(self):
        matrix = [[100, 40, 60], [40, 20, 20], [60, 20, 40]]
        sources = parse_source_ranges('B3:C3', 'A1')
        self.assertEqual(sources, ['B3', 'C3'])
        result = solve_constraints(matrix, 'A1', [('A3', ['B3', 'C3'])], digits=0)
        y = [r[2] for r in result]
        self.assertEqual(y[6], y[7] + y[8])

    def test_multiple_constraint_lines(self):
        text = 'A3 = B3:C3\nC1 = C2:C3'
        constraints = parse_constraint_lines(text, 'A1')
        self.assertEqual(constraints[0][0], 'A3')
        self.assertEqual(constraints[1][0], 'C1')
        self.assertEqual(len(constraints), 2)

    def test_compact_vertical_and_horizontal_constraints(self):
        vertical = parse_constraint_lines('B4:F4 = B5:F15', 'A1')
        horizontal = parse_constraint_lines('B5:B15 = C5:F15', 'A1')
        self.assertEqual(len(vertical), 5)
        self.assertEqual(len(horizontal), 11)
        self.assertIn('B4', dict(vertical))
        self.assertIn('B5', dict(horizontal))

    def test_natural_column_and_row_expressions(self):
        columns = parse_constraint_lines('B열=D열+E열+F열', 'B4', 'F15')
        rows = parse_constraint_lines('4행=5행:15행', 'B4', 'F15')
        self.assertEqual(len(columns), 12)
        self.assertEqual(len(rows), 5)

    def test_natural_column_sum_accepts_source_range(self):
        columns = parse_constraint_lines('F열=B열:E열', 'B4', 'F15')
        self.assertEqual(len(columns), 12)
        self.assertEqual(columns[0], ('F4', ['B4', 'C4', 'D4', 'E4']))
        self.assertEqual(columns[-1], ('F15', ['B15', 'C15', 'D15', 'E15']))

    def test_mixed_column_sum_expression(self):
        columns = parse_constraint_lines('B열=C열+H열:N열', 'B4', 'N15')
        self.assertEqual(columns[0], ('B4', ['C4', 'H4', 'I4', 'J4', 'K4', 'L4', 'M4', 'N4']))
        self.assertEqual(columns[-1], ('B15', ['C15', 'H15', 'I15', 'J15', 'K15', 'L15', 'M15', 'N15']))

    def test_column_sum_expression_accepts_suffix_free_form(self):
        columns = parse_constraint_lines('B=C+H:N', 'B4', 'N15')
        self.assertEqual(columns[0], ('B4', ['C4', 'H4', 'I4', 'J4', 'K4', 'L4', 'M4', 'N4']))

    def test_lowercase_column_and_row_expressions_are_accepted(self):
        columns = parse_constraint_lines('b=c+d', 'B4', 'F15')
        rows = parse_constraint_lines('9=5+10', 'B4', 'F15')
        self.assertEqual(columns[0], ('B4', ['C4', 'D4']))
        self.assertEqual(rows[0], ('B9', ['B5', 'B10']))

    def test_row_sum_expression_accepts_suffix_free_form(self):
        rows = parse_constraint_lines('9=5+10:15', 'B4', 'F25')
        self.assertEqual(rows[0], ('B9', ['B5', 'B10', 'B11', 'B12', 'B13', 'B14', 'B15']))

    def test_natural_row_sum_is_feasible(self):
        matrix = [[55, 55, 55, 55, 55]] + [[5, 5, 5, 5, 5] for _ in range(11)]
        constraints = parse_constraint_lines('4행=5행:15행', 'B4', 'F15')
        result = solve_constraints(matrix, 'B4', constraints, digits=0)
        y = [r[2] for r in result]
        for col in range(5):
            self.assertEqual(y[col], sum(y[(row * 5) + col] for row in range(1, 12)))

    def test_mixed_row_sum_expression(self):
        rows = parse_constraint_lines('9행=8행+10행:25행', 'B4', 'F25')
        self.assertEqual(len(rows), 5)
        target, sources = rows[0]
        self.assertEqual(target, 'B9')
        self.assertIn('B8', sources)
        self.assertIn('B10', sources)
        self.assertIn('B25', sources)
        self.assertNotIn('B9', sources)

    def test_mixed_row_sum_expression_with_short_range(self):
        rows = parse_constraint_lines('9행=5행+10행:15행', 'B4', 'F25')
        self.assertEqual(rows[0], ('B9', ['B5', 'B10', 'B11', 'B12', 'B13', 'B14', 'B15']))


if __name__ == '__main__':
    unittest.main()
