import tempfile
import unittest
from decimal import Decimal
from pathlib import Path

from openpyxl import Workbook, load_workbook

from engine import DEFAULT_RULES, Rule, WorksheetAdjustments


class ExcelAdjustmentsTest(unittest.TestCase):
    def setUp(self):
        temporary = tempfile.TemporaryDirectory()
        self.addCleanup(temporary.cleanup)
        self.input = Path(temporary.name) / 'entrada.xlsx'
        self.output = self.input.with_name('saida.xlsx')
        self.book = Workbook()
        self.sheet = self.book.active
        self.sheet.append(['Tipo de operação', 'Operação relacionada', 'Valor', 'Número do movimento'])

    def load(self, rows):
        for row in rows:
            self.sheet.append(row)
        self.book.save(self.input)
        return WorksheetAdjustments(self.input)

    def test_both_rules_and_entire_rows(self):
        first, second = DEFAULT_RULES
        adjustment = self.load([
            (first.source.upper(), first.operation, '-22.88', 'origem1'),
            (first.destination, int(first.operation), '-49.98', 'destino1'),
            (second.source, second.operation, '1.234,56', 'origem2'),
            ('Recebimento', second.operation, 50, 'mantem'),
            (second.destination, second.operation, -1400, 'destino2'),
        ])
        original = self.input.read_bytes()
        results = adjustment.preview(DEFAULT_RULES)
        self.assertEqual([r.change.total for r in results], [Decimal('-72.86'), Decimal('-165.44')])
        adjustment.export(self.output, results)
        self.assertEqual(self.input.read_bytes(), original)
        with self.output.open('rb') as file:
            rows = list(load_workbook(file).active.values)[1:]
        self.assertEqual(rows, [
            (first.destination, int(first.operation), '-72.86', 'destino1'),
            ('Recebimento', second.operation, 50, 'mantem'),
            (second.destination, second.operation, -165.44, 'destino2'),
        ])
        with self.assertRaisesRegex(ValueError, 'existe'):
            adjustment.export(self.output, results)

    def test_missing_or_duplicate_rows(self):
        first, second = DEFAULT_RULES
        adjustment = self.load([
            (first.source, first.operation, '-0.10'),
            (first.source, first.operation, '-0.20'),
            (first.destination, first.operation, '-0.30'),
            (second.source, second.operation, 1),
            (second.destination, '900', 1),
        ])
        results = adjustment.preview(DEFAULT_RULES)
        self.assertTrue(all(result.change is None for result in results))
        self.assertEqual(results[0].status, 'Mais de uma origem ou destino')
        self.assertEqual(results[1].status, 'Linha de destino ausente')
        with self.assertRaisesRegex(ValueError, 'Nenhuma regra'):
            adjustment.export(self.output, results)

    def test_rules_sharing_a_destination_are_flagged(self):
        first = DEFAULT_RULES[0]
        extra = Rule(first.operation, 'Outro custo', first.destination)
        adjustment = self.load([
            (first.source, first.operation, -1),
            (first.destination, first.operation, -2),
            (extra.source, first.operation, -3),
        ])
        results = adjustment.preview([first, extra])
        self.assertEqual([r.status for r in results], ['Conflito entre regras'] * 2)
        self.assertFalse(any(r.change for r in results))

    def test_formula_dependent_on_deleted_row(self):
        first = DEFAULT_RULES[0]
        self.book.create_sheet('Resumo')['A1'] = '=Sheet!C2'
        adjustment = self.load([
            (first.source, first.operation, -1),
            (first.destination, first.operation, -2),
        ])
        with self.assertRaisesRegex(ValueError, 'recursos'):
            adjustment.export(self.output, adjustment.preview([first]))
        self.assertFalse(self.output.exists())

    def test_invalid_value_is_reported(self):
        first = DEFAULT_RULES[0]
        adjustment = self.load([
            (first.source, first.operation, 'erro'),
            (first.destination, first.operation, -2),
        ])
        result = adjustment.preview([first])[0]
        self.assertIsNone(result.change)
        self.assertIn('linha 2', result.status)
