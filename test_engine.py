import unittest
from decimal import Decimal
from engine import solve, solve_totals, solve_constraints, parse_source_ranges, parse_constraint_lines, unit_divisor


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


if __name__ == '__main__':
    unittest.main()
