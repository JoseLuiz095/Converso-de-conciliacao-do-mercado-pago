Attempting to perform the InitializeDefaultDrives operation on the 'FileSystem' provider failed.
import tempfile
import unittest
from decimal import Decimal
from pathlib import Path
from unittest.mock import patch
import json

from openpyxl import Workbook, load_workbook

from engine import DEFAULT_RULES, Rule, WorksheetAdjustments
import rule_store


class ExcelAdjustmentsTest(unittest.TestCase):
    def setUp(self):
        temporary = tempfile.TemporaryDirectory()
        self.addCleanup(temporary.cleanup)
        self.input = Path(temporary.name) / 'entrada.xlsx'
        self.output = self.input.with_name('saida.xlsx')
        self.book = Workbook()
        self.sheet = self.book.active
        self.sheet.append(['Tipo de opera��o', 'Opera��o relacionada', 'Valor', 'N�mero do movimento'])

    def load(self, rows):
        for row in rows:
            self.sheet.append(row)
        self.book.save(self.input)
        return WorksheetAdjustments(self.input)

    def test_both_rules_and_entire_rows(self):
        first, second = DEFAULT_RULES
        adjustment = self.load([
            (first.source.upper(), '101', '-22.88', 'origem1'),
            (first.destination, int('101'), '-49.98', 'destino1'),
            (second.source, '202', '1.234,56', 'origem2'),
            ('Recebimento', '202', 50, 'mantem'),
            (second.destination, '202', -1400, 'destino2'),
        ])
        original = self.input.read_bytes()
        results = adjustment.preview(DEFAULT_RULES)
        self.assertEqual([r.change.total for r in results], [Decimal('-72.86'), Decimal('-165.44')])
        adjustment.export(self.output, results)
        self.assertEqual(self.input.read_bytes(), original)
        with self.output.open('rb') as file:
            rows = list(load_workbook(file).active.values)[1:]
        self.assertEqual(rows, [
            (first.destination, int('101'), '-72.86', 'destino1'),
            ('Recebimento', '202', 50, 'mantem'),
            (second.destination, '202', -165.44, 'destino2'),
        ])
        with self.assertRaisesRegex(ValueError, 'existe'):
            adjustment.export(self.output, results)

    def test_missing_or_duplicate_rows(self):
        first, second = DEFAULT_RULES
        adjustment = self.load([
            (first.source, '101', '-0.10'),
            (first.source, '101', '-0.20'),
            (first.destination, '101', '-0.30'),
            (second.source, '202', 1),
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
        extra = Rule('Outro custo', first.destination)
        adjustment = self.load([
            (first.source, '101', -1),
            (first.destination, '101', -2),
            (extra.source, '101', -3),
        ])
        results = adjustment.preview([first, extra])
        self.assertEqual([r.status for r in results], ['Conflito entre regras'] * 2)
        self.assertFalse(any(r.change for r in results))

    def test_formula_dependent_on_deleted_row(self):
        first = DEFAULT_RULES[0]
        self.book.create_sheet('Resumo')['A1'] = '=Sheet!C2'
        adjustment = self.load([
            (first.source, '101', -1),
            (first.destination, '101', -2),
        ])
        with self.assertRaisesRegex(ValueError, 'recursos'):
            adjustment.export(self.output, adjustment.preview([first]))
        self.assertFalse(self.output.exists())

    def test_invalid_value_is_reported(self):
        first = DEFAULT_RULES[0]
        adjustment = self.load([
            (first.source, '101', 'erro'),
            (first.destination, '101', -2),
        ])
        result = adjustment.preview([first])[0]
        self.assertIsNone(result.change)
        self.assertIn('linha 2', result.status)

    def test_one_rule_matches_multiple_operations_independently(self):
        rule = DEFAULT_RULES[0]
        adjustment = self.load([
            (rule.source, '101', -5, 'origem1'),
            (rule.destination, '202', -30, 'destino2'),
            (rule.source, '202', -8, 'origem2'),
            (rule.destination, 101, -20, 'destino1'),
            (rule.source, '303', -7, 'sem destino'),
            (rule.destination, '404', -10, 'sem origem'),
            (rule.source, None, -3, 'sem refer�ncia'),
            (rule.destination, '', -100, 'sem refer�ncia'),
        ])
        results = adjustment.preview([rule])
        self.assertEqual({r.operation: r.change.total for r in results if r.change},
                         {'101': Decimal('-25.00'), '202': Decimal('-38.00')})
        self.assertEqual(next(r for r in results if r.operation == '303').status,
                         'Linha de destino ausente')
        adjustment.export(self.output, results)
        with self.output.open('rb') as file:
            rows = list(load_workbook(file).active.values)[1:]
        self.assertEqual([r[2] for r in rows], [-38, -25, -7, -10, -3, -100])

    def test_legacy_rules_become_generic_and_deduplicate(self):
        config = self.input.with_name('regras.json')
        rule = DEFAULT_RULES[0]
        config.write_text(json.dumps([
            {'operation': '123', 'source': rule.source, 'destination': rule.destination},
            {'operation': '456', 'source': rule.source.upper(), 'destination': rule.destination},
        ]), encoding='utf-8')
        with patch.object(rule_store, 'CONFIG', config):
            self.assertEqual(rule_store.load_rules(), [rule])
            rule_store.save_rules([rule])
            self.assertEqual(rule_store.load_rules(), [rule])
            self.assertNotIn('operation', json.loads(config.read_text(encoding='utf-8'))[0])

