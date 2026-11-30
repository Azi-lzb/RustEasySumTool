from hashlib import sha256
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest
from xml.etree import ElementTree as ET
from zipfile import ZipFile

from openpyxl import Workbook, load_workbook
from openpyxl.comments import Comment
from openpyxl.styles import Font

from summary_tool.configuration import DEFAULT_BINDINGS
from summary_tool.engine import aggregate
from summary_tool.models import AggregationError


class EmptyWeightTests(unittest.TestCase):
    def setUp(self):
        self.temp = TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.root = Path(self.temp.name)
        self.template = self.root / '模板.xlsx'
        self.output = self.root / '结果.xlsx'
        self.config = self.write('config.xlsx', {'函数映射': {
            f'A{i}': alias for i, alias in enumerate(DEFAULT_BINDINGS, 2)
        } | {f'B{i}': name for i, name in enumerate(DEFAULT_BINDINGS.values(), 2)}})

    def write(self, filename, sheets):
        book = Workbook()
        book.remove(book.active)
        for name, values in sheets.items():
            sheet = book.create_sheet(name)
            for address, value in values.items():
                sheet[address] = value
        path = self.root / filename
        book.save(path)
        book.close()
        return path

    def run_batch(self, sources):
        return aggregate(self.template, sources, self.output, config_path=self.config)

    def test_full_template_keeps_normal_results_and_annotates_a_true_blank(self):
        self.write('模板.xlsx', {'明细': {'C5': 'SUM()', 'D5': 'WAVG(,C5)',
                                      'C6': 'SUM()', 'D6': 'FUN_2(,C6)', 'E5': '固定指标'}})
        template = load_workbook(self.template)
        cell = template['明细']['D5']
        cell.number_format = '0.0000%'
        cell.font = Font(bold=True)
        cell.comment = Comment('原有业务说明', '原作者')
        template.save(self.template)
        template.close()
        first = self.write('机构甲.xlsx', {'明细': {'C5': 0, 'D5': 0, 'C6': 100, 'D6': .02}})
        second = self.write('机构乙.xlsx', {'明细': {'C5': None, 'D5': None, 'C6': 300, 'D6': .04}})
        before = {p: sha256(p.read_bytes()).hexdigest() for p in (self.template, first, second)}
        result = self.run_batch([first, second])
        book = load_workbook(self.output)
        try:
            sheet = book['明细']
            self.assertEqual(sheet['C5'].value, 0)
            self.assertIsNone(sheet['D5'].value)
            self.assertEqual(sheet['C6'].value, 400)
            self.assertAlmostEqual(sheet['D6'].value, .035)
            self.assertEqual(sheet['E5'].value, '固定指标')
            self.assertEqual(sheet['D5'].number_format, '0.0000%')
            self.assertTrue(sheet['D5'].font.bold)
            self.assertEqual(sheet['D5'].comment.author, '原作者')
            self.assertTrue(sheet['D5'].comment.text.startswith('原有业务说明'))
            self.assertIn('正常无业务', sheet['D5'].comment.text)
            log = '\n'.join(str(c.value) for row in book['运行日志'] for c in row if c.value is not None)
            self.assertIn('权重均为0或空白', log)
            self.assertIn('结果留空', log)
        finally:
            book.close()
        self.assertEqual(result.warning_count, 0)
        self.assertFalse(any(i.severity == 'error' for i in result.issues))
        self.assertEqual(before, {p: sha256(p.read_bytes()).hexdigest() for p in before})
        with ZipFile(self.output) as archive:
            root = ET.fromstring(archive.read('xl/worksheets/sheet1.xml'))
            ns = {'m': 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}
            cell = root.find(".//m:c[@r='D5']", ns)
            # A numeric zero or an empty-string formula is not a genuinely empty result.
            if cell is not None:
                self.assertIsNone(cell.find('m:v', ns))
                self.assertIsNone(cell.find('m:f', ns))
                self.assertIsNone(cell.find('m:is', ns))

    def test_direct_new_and_legacy_aliases_share_the_empty_region_policy(self):
        self.write('模板.xlsx', {'结果': {'K4': "WAVG('源数据'!A1:A2,'源数据'!B1:B2)",
                                       'K5': "fun_2('源数据'!A1:A2,'源数据'!B1:B2)",
                                       'K6': "F2_1('源数据'!A1:A2,'源数据'!B1:B2)"}})
        sources = [self.write('甲.xlsx', {'源数据': {'A1': 0, 'B1': 0}}),
                   self.write('乙.xlsx', {'源数据': {'A2': None, 'B2': None}})]
        result = self.run_batch(sources)
        book = load_workbook(self.output)
        for address in ('K4', 'K5', 'K6'):
            self.assertIsNone(book['结果'][address].value)
            self.assertIn('权重均为0或空白', book['结果'][address].comment.text)
        book.close()
        self.assertEqual(sum(i.code == 'no_weight_data' for i in result.issues), 3)

    def test_nonzero_rate_without_any_weight_is_blank_with_a_data_warning(self):
        self.write('模板.xlsx', {'表': {'C5': 'SUM(A5)', 'D5': 'WAVG(B5,A5)'}})
        source = self.write('源.xlsx', {'表': {'A5': 0, 'B5': '3%'}})
        result = self.run_batch([source])
        issue = next(i for i in result.issues if i.code == 'no_weight_data')
        self.assertEqual(issue.severity, 'warning')
        book = load_workbook(self.output)
        self.assertIsNone(book['表']['D5'].value)
        self.assertIn('存在非0数值', book['表']['D5'].comment.text)
        book.close()

    def test_positive_weight_with_a_zero_rate_is_a_numeric_zero(self):
        self.write('模板.xlsx', {'表': {'D5': 'WAVG(B5,A5)'}})
        source = self.write('源.xlsx', {'表': {'A5': 100, 'B5': 0}})
        result = self.run_batch([source])
        book = load_workbook(self.output)
        self.assertEqual(book['表']['D5'].value, 0)
        self.assertIsNone(book['表']['D5'].comment)
        book.close()
        self.assertFalse(any(i.code == 'no_weight_data' for i in result.issues))

    def test_positive_and_negative_weights_cannot_be_mistaken_for_no_business(self):
        self.write('模板.xlsx', {'表': {'D5': 'WAVG(B5,A5)'}})
        first = self.write('甲.xlsx', {'表': {'A5': 100, 'B5': 0}})
        second = self.write('乙.xlsx', {'表': {'A5': -100, 'B5': 0}})
        result = self.run_batch([first, second])
        self.assertTrue(any(i.code == 'zero_weight' and i.severity == 'warning' for i in result.issues))
        book = load_workbook(self.output)
        self.assertIsNone(book['表']['D5'].value)
        self.assertIn('正负权重相互抵消', book['表']['D5'].comment.text)
        book.close()

    def test_invalid_rate_is_not_hidden_by_an_empty_weight(self):
        self.write('模板.xlsx', {'表': {'D5': 'WAVG(B5,A5)'}})
        for invalid, code in ((True, 'invalid_number'),
                              ('#DIV/0!', 'excel_error'), ('=1+2', 'formula_cache_missing')):
            with self.subTest(value=invalid):
                source = self.write('源.xlsx', {'表': {'A5': 0, 'B5': invalid}})
                with self.assertRaises(AggregationError) as caught:
                    self.run_batch([source])
                self.assertFalse(self.output.exists())
                self.assertTrue(any(i.code == code and i.source_cell == 'B5' for i in caught.exception.issues))


if __name__ == '__main__':
    unittest.main()
