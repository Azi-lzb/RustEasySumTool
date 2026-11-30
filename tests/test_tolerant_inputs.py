from contextlib import redirect_stdout
from io import StringIO
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest
from xml.etree import ElementTree as ET
from zipfile import ZipFile

from openpyxl import Workbook, load_workbook
from openpyxl.comments import Comment

from app import main
from summary_tool.configuration import DEFAULT_BINDINGS
from summary_tool.engine import aggregate
from summary_tool.models import AggregationError


class TolerantInputTests(unittest.TestCase):
    def setUp(self):
        self.temporary = TemporaryDirectory()
        self.addCleanup(self.temporary.cleanup)
        self.root = Path(self.temporary.name)
        self.template, self.output = self.root / '模板.xlsx', self.root / '结果.xlsx'
        self.config = self.write('config.xlsx', {'函数映射': {
            **{f'A{i}': alias for i, alias in enumerate(DEFAULT_BINDINGS, 2)},
            **{f'B{i}': target for i, target in enumerate(DEFAULT_BINDINGS.values(), 2)},
        }})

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

    def test_zero_zero_ratio_and_cancelled_wavg_are_blank_and_other_rules_continue(self):
        self.write('模板.xlsx', {'表': {'D1': 'RATIO(A1,B1)', 'D2': 'FUN_8(A2,B2)',
                                     'D3': 'WAVG(A3,B3)', 'D4': 'SUM(A4)', 'D5': 'RATIO(A5,B5)'}})
        first = self.write('甲.xlsx', {'表': {'A1': 0, 'B1': 0, 'A3': .03, 'B3': 100, 'A4': 7, 'A5': 0, 'B5': 10}})
        second = self.write('乙.xlsx', {'表': {'A1': 0, 'B1': 0, 'A3': .05, 'B3': -100, 'A4': 8, 'A5': 0, 'B5': 20}})
        result = self.run_batch([first, second])
        book = load_workbook(self.output)
        try:
            for address in ('D1', 'D2', 'D3'):
                self.assertIsNone(book['表'][address].value)
                self.assertIn('结果留空', book['表'][address].comment.text)
            self.assertIn('正负权重相互抵消', book['表']['D3'].comment.text)
            self.assertEqual(book['表']['D4'].value, 15)
            self.assertEqual(book['表']['D5'].value, 0)
        finally:
            book.close()
        self.assertEqual(sum(i.code == 'empty_ratio' for i in result.issues), 2)
        self.assertTrue(any(i.code == 'zero_weight' and i.severity == 'warning' for i in result.issues))
        self.assertFalse(any(i.severity == 'error' for i in result.issues))

    def test_text_is_blank_zero_but_never_a_real_count_or_extreme(self):
        self.write('模板.xlsx', {'表': {'D1': 'SUM(A1:A3,A1)', 'D2': 'AVG(A1)', 'D3': 'MAX(A2)',
                                     'D4': 'MIN(A3)', 'D5': 'COUNT(A1)', 'D6': 'COUNT(A2)',
                                     'D7': 'WAVG(A1,B1)', 'D8': 'SUMPRODUCT(A2,B1)', 'D9': 'RATIO(A1,B1)'}})
        first = self.write('甲.xlsx', {'表': {'A1': '-', 'A2': -5, 'A3': 7, 'B1': 100}})
        second = self.write('乙.xlsx', {'表': {'A1': '无', 'A2': '不适用', 'A3': '1,2', 'B1': 300}})
        result = self.run_batch([first, second])
        book = load_workbook(self.output)
        try:
            self.assertEqual(tuple(book['表'][f'D{i}'].value for i in range(1, 10)), (2, 0, -5, 7, 0, 1, 0, -500, 0))
            log = '\n'.join(str(c.value) for row in book['运行日志'] for c in row if c.value is not None)
            self.assertIn('COUNT不计数', log)
        finally:
            book.close()
        coerced = [i for i in result.issues if i.code == 'text_as_zero']
        self.assertEqual(len(coerced), 4)  # repeated reads and repeated references do not duplicate the notice
        self.assertEqual({(Path(i.source_file).name, i.source_cell) for i in coerced},
                         {('甲.xlsx', 'A1'), ('乙.xlsx', 'A1'), ('乙.xlsx', 'A2'), ('乙.xlsx', 'A3')})

    def test_unreferenced_source_formulas_and_errors_do_not_block_zero_data(self):
        self.write('模板.xlsx', {'表': {
            'A1': 'SUM(A1)', 'B1': 'WAVG(B1,A1)', 'A2': 'RATIO(A2,B2)',
            'B2': '=A2/B2', 'C9': '=1/0',
        }})
        sources = [self.write(filename, {'表': {
            'A1': 0, 'B1': 0, 'A2': 0, 'B2': 0,
            'C1': '#DIV/0!', 'C2': '=1/0', 'C3': '#REF!',
        }}) for filename in ('甲.xlsx', '乙.xlsx')]
        result = self.run_batch(sources)
        book = load_workbook(self.output)
        try:
            sheet = book['表']
            self.assertEqual(sheet['A1'].value, 0)
            for address in ('B1', 'A2'):
                self.assertIsNone(sheet[address].value)
                self.assertIn('结果留空', sheet[address].comment.text)
            self.assertEqual(sheet['B2'].value, '=A2/B2')
            self.assertEqual(sheet['C9'].value, '=1/0')
        finally:
            book.close()
        self.assertFalse(any(issue.severity == 'error' for issue in result.issues))
        self.assertTrue(any(issue.code == 'no_weight_data' for issue in result.issues))
        self.assertTrue(any(issue.code == 'empty_ratio' for issue in result.issues))

    def test_template_formulas_are_preserved_and_stale_caches_invalidated(self):
        self.write('模板.xlsx', {'表': {'A1': 'SUM(A1)', 'B1': '=A1*2', 'C1': '=1/0'}, '运行日志': {'A1': '=1+1'}})
        ns = {'m': 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}
        with ZipFile(self.template) as z:
            parts = {name: z.read(name) for name in z.namelist()}
        sheet = ET.fromstring(parts['xl/worksheets/sheet1.xml'])
        sheet.find(".//m:c[@r='B1']/m:v", ns).text = '999'
        parts['xl/worksheets/sheet1.xml'] = ET.tostring(sheet, encoding='utf-8')
        with ZipFile(self.template, 'w') as z:
            for name, data in parts.items():
                z.writestr(name, data)
        first = self.write('甲.xlsx', {'表': {'A1': 100}})
        second = self.write('乙.xlsx', {'表': {'A1': 20}})
        result = self.run_batch([first, second])
        book = load_workbook(self.output)
        try:
            self.assertEqual(book['表']['A1'].value, 120)
            self.assertEqual(book['表']['B1'].value, '=A1*2')
            self.assertEqual(book['表']['C1'].value, '=1/0')
            self.assertEqual(book['运行日志']['A1'].value, '=1+1')
            self.assertTrue(book.calculation.fullCalcOnLoad)
            self.assertTrue(book.calculation.forceFullCalc)
        finally:
            book.close()
        with ZipFile(self.output) as z:
            sheet = ET.fromstring(z.read('xl/worksheets/sheet1.xml'))
            cached = sheet.find(".//m:c[@r='B1']/m:v", ns)
            self.assertTrue(cached is None or cached.text is None)
        self.assertEqual(sum(i.code == 'template_formula_ignored' for i in result.issues), 3)

    def test_cli_reports_every_error_file_sheet_and_cell_without_publishing(self):
        self.write('模板.xlsx', {'表': {'D1': 'SUM(A1)', 'D2': 'SUM(B2)', 'D3': 'SUM(C3)'}})
        first = self.write('错误甲.xlsx', {'表': {'A1': '#DIV/0!', 'B2': '#REF!', 'C3': 1}})
        second = self.write('错误乙.xlsx', {'表': {'A1': 1, 'B2': 2, 'C3': '=1+2'}})
        with self.assertRaises(AggregationError) as caught:
            self.run_batch([first, second])
        self.assertEqual({(Path(i.source_file).name, i.source_cell) for i in caught.exception.issues if i.severity == 'error'},
                         {('错误甲.xlsx', 'A1'), ('错误甲.xlsx', 'B2'), ('错误乙.xlsx', 'C3')})
        buffer = StringIO()
        with redirect_stdout(buffer):
            code = main(['--template', str(self.template), '--sources', str(first), str(second), '--output', str(self.output), '--config', str(self.config)])
        self.assertNotEqual(code, 0)
        for label in ('错误甲.xlsx', '错误乙.xlsx', '表!A1', '表!B2', '表!C3', '#DIV/0!', '#REF!'):
            self.assertIn(label, buffer.getvalue())
        self.assertFalse(self.output.exists())

    def test_nonzero_ratio_over_zero_still_fails_at_its_template_cell(self):
        self.write('模板.xlsx', {'表': {'D1': 'RATIO(A1,B1)'}})
        source = self.write('源.xlsx', {'表': {'A1': 100, 'B1': 0}})
        with self.assertRaises(AggregationError) as caught:
            self.run_batch([source])
        self.assertTrue(any(i.code == 'zero_denominator' and i.template_cell == 'D1' for i in caught.exception.issues))
        self.assertFalse(self.output.exists())


if __name__ == '__main__':
    unittest.main()
