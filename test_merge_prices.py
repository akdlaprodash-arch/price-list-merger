import csv
import tempfile
import unittest
from decimal import Decimal
from pathlib import Path
from unittest.mock import patch

from openpyxl import Workbook, load_workbook
from merge_prices import parse_price, sale_price, run, column_positions, markup_argument


class PriceTests(unittest.TestCase):
    def test_valid_prices(self):
        examples = {'1 250,50 грн': '1250.50', '₴ 1\u202f250.50': '1250.50', '1.250,50': '1250.50', '1,250.50 USD': '1250.50', '1  250': '1250', '1,234,567': '1234567', '12,5': '12.5', 100: '100', 12.5: '12.5'}
        for value, expected in examples.items():
            with self.subTest(value=value):
                self.assertEqual(parse_price(value), Decimal(expected))

    def test_invalid_prices(self):
        for value in ['', '0', '-4', '12x34', '1,2,3', '1 2', 'NaN', 'Inf', None, float('nan'), float('inf'), True, '1,234', '1.234', '1000000000000000']:
            with self.subTest(value=value):
                self.assertIsNone(parse_price(value))

    def test_ambiguous(self):
        self.assertEqual(parse_price('1,234', 'thousands'), Decimal('1234'))
        self.assertEqual(parse_price('1,234', 'decimal'), Decimal('1.234'))

    def test_rounding(self):
        self.assertEqual(sale_price(Decimal('80.4'), Decimal('25')), 101)
        self.assertEqual(sale_price(Decimal('100'), Decimal('0')), 100)
        self.assertEqual(sale_price(Decimal('100'), Decimal('25')), 125)

    def test_columns(self):
        self.assertEqual(column_positions(['Stock', 'SKU', 'Price', 'Name']), [1, 3, 2, 0])
        with self.assertRaises(ValueError):
            column_positions(['SKU', 'Код', 'Stock', 'Price', 'Name'])

    def test_markup(self):
        self.assertEqual(markup_argument('12,5'), Decimal('12.5'))
        for value in ['-1', 'NaN', 'inf', 'abc']:
            with self.assertRaises(Exception):
                markup_argument(value)


class IntegrationTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.root = Path(self.tmp.name)
        self.input = self.root / 'input_prices'
        self.input.mkdir()
        self.output = self.root / 'output_price.xlsx'

    def tearDown(self):
        self.tmp.cleanup()

    def csv(self, name, rows, encoding='utf-8', delimiter=';'):
        with (self.input / name).open('w', encoding=encoding, newline='') as f:
            csv.writer(f, delimiter=delimiter).writerows(rows)

    def test_merge_and_errors(self):
        self.csv('a.csv', [['SKU','Name','Price','Stock'], ['001','=1+1','80,4 грн','5'], ['002','Bad','0','1'], ['','Empty','20','1'], ['003','Bad','abc','1']], 'utf-8-sig')
        self.csv('b.csv', [['Артикул','Название','Цена','Наличие'], ['001','Duplicate','50','0'], ['002','Товар','100','Так']], 'cp1251')
        self.csv('c.csv', [['SKU','Name','Price','Stock'], ['004','C','1 000','yes']], 'utf-16', '\t')
        wb = Workbook(); ws = wb.active
        ws.append(['Код','Назва','Ціна','Залишок']); ws.append(['005','D',200,1]); ws.append(['003','Fixed',200,1]); ws.append(['006','Invalid',-10,0])
        ws2 = wb.create_sheet('Other'); ws2.append(['unrelated']); ws2.append(['data'])
        wb.save(self.input / 'd.xlsx')
        (self.input / 'e.xlsx').write_bytes(b'bad zip')
        (self.input / 'f.csv').write_text('SKU;Name;Price;Stock\n7;missing;10\n', encoding='utf-8')
        status, stats = run(self.input, self.output, Decimal('25'))
        self.assertEqual(status, 2)
        self.assertEqual((stats.rows, stats.duplicates, stats.invalid_price, stats.invalid_article, stats.saved), (10, 1, 3, 1, 5))
        self.assertEqual((stats.failed_files, stats.failed_sheets), (2, 1))
        out = load_workbook(self.output); ws = out.active
        self.assertEqual(ws['A2'].value, '001'); self.assertEqual(ws['B2'].value, '=1+1'); self.assertEqual(ws['B2'].data_type, 's')
        self.assertEqual(ws['C2'].value, 80.4); self.assertEqual(ws['E2'].value, 101)
        self.assertEqual(ws['A3'].value, '002'); self.assertEqual(ws.max_row, 6)
        self.assertEqual(ws.freeze_panes, 'A2'); out.close()

    def test_no_valid_rows_preserves_output(self):
        self.output.write_bytes(b'old')
        self.csv('a.csv', [['SKU','Name','Price','Stock'], ['1','A','0','0']])
        status, _ = run(self.input, self.output, Decimal('25'))
        self.assertEqual(status, 1); self.assertEqual(self.output.read_bytes(), b'old')

    def test_write_failure_preserves_output(self):
        self.output.write_bytes(b'old')
        self.csv('a.csv', [['SKU','Name','Price','Stock'], ['1','A','100','0']])
        with patch('merge_prices.os.replace', side_effect=PermissionError('locked')):
            status, _ = run(self.input, self.output, Decimal('25'))
        self.assertEqual(status, 1); self.assertEqual(self.output.read_bytes(), b'old')
        self.assertFalse(list(self.root.glob('.price-*.xlsx')))

    def test_missing_directory(self):
        status, _ = run(self.root / 'missing', self.output, Decimal('25'))
        self.assertEqual(status, 1)
        self.assertFalse(self.output.exists())


if __name__ == '__main__':
    unittest.main()
