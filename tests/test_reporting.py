from contextlib import redirect_stdout
from io import StringIO
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest

from openpyxl import Workbook, load_workbook

from summary_tool.cli import ProgressReporter, print_result
from summary_tool.engine import aggregate


class ProgressReporterTests(unittest.TestCase):
    def test_tty_refreshes_one_line_with_statistics_and_finishes_cleanly(self):
        class Tty(StringIO):
            def isatty(self):
                return True

        stream = Tty()
        reporter = ProgressReporter(stream, width=120)
        reporter(0, 3, "已识别 1 个汇总指令，开始读取 2 份源文件。")
        reporter(1, 3, "已检查 甲机构_2025年1月.xlsx（1/2）。")
        reporter(2, 3, "计算完成，正在生成结果文件……")
        reporter(3, 3, "汇总完成：结果.xlsx")
        output = stream.getvalue()
        self.assertIn("\r读取进度 1/3（33%）", output)
        self.assertIn("份/秒", output)
        self.assertIn("剩余约", output)
        self.assertIn("甲机构_2025年1月.xlsx", output)
        self.assertIn("\r读取进度 2/3（66%）", output)
        self.assertTrue(output.endswith("汇总完成：结果.xlsx\n"))
        self.assertNotIn("已检查 甲机构_2025年1月.xlsx（1/2）。\n", output)

    def test_non_tty_prints_plain_lines(self):
        stream = StringIO()
        reporter = ProgressReporter(stream)
        reporter(0, 3, "开始")
        reporter(1, 3, "已检查 甲.xlsx（1/2）。")
        self.assertEqual(stream.getvalue(), "开始\n已检查 甲.xlsx（1/2）。\n")


class SourceAccountingTests(unittest.TestCase):
    def test_duplicates_are_warned_and_kept_while_locks_are_skipped(self):
        with TemporaryDirectory() as directory:
            root = Path(directory)
            template, output = root / "模板.xlsx", root / "结果.xlsx"
            book = Workbook()
            book.active["A1"] = "SUM(B1)"
            book.save(template)
            book.close()
            sources = []
            for name, value in (("甲.xlsx", 2), ("乙.xlsx", 3)):
                source = root / name
                book = Workbook()
                book.active["B1"] = value
                book.save(source)
                book.close()
                sources.append(source)
            lock = root / "~$甲.xlsx"
            lock.write_bytes(b"excel lock placeholder")
            result = aggregate(template, [sources[0], sources[0], sources[1], lock], output)
            self.assertEqual(result.selected_source_count, 4)
            self.assertEqual(result.source_count, 3)
            duplicates = [issue for issue in result.issues if issue.code == "duplicate_source"]
            self.assertEqual(len(duplicates), 1)
            self.assertEqual(duplicates[0].severity, "warning")
            self.assertIn(str(sources[0]), duplicates[0].message)
            self.assertEqual(sum(issue.code == "lock_file" for issue in result.issues), 1)

            book = load_workbook(output)
            try:
                log = book["运行日志"]
                details = [
                    row[2].value for row in log.iter_rows(min_col=4, max_col=6)
                    if len(row) >= 3 and row[0].value == "来源对账"
                ]
                self.assertEqual(len(details), 1)
                self.assertIn("已选择 4 份", details[0])
                self.assertIn("参与汇总 3 份", details[0])
                self.assertIn("跳过 1 份", details[0])
                self.assertIn("~$临时锁文件 1 份", details[0])
                self.assertIn("发现 1 份重复来源", details[0])
                self.assertIn("默认未自动去重", details[0])
                # 2 + 2 + 3：重复项仍被计入。
                self.assertEqual(book["Sheet"]["A1"].value, 7)
            finally:
                book.close()

            buffer = StringIO()
            with redirect_stdout(buffer):
                print_result(result)
            summary = buffer.getvalue()
            self.assertIn("来源对账：已选择 4 份，参与汇总 3 份，跳过 1 份", summary)
            self.assertIn("已跳过（Excel 临时锁文件，未参与计算）", summary)
            self.assertIn("~$甲.xlsx", summary)
            self.assertIn("检测到 1 份重复来源", summary)
            self.assertIn("默认未自动去重", summary)
            self.assertIn(f"重复来源：{sources[0]}", summary)


if __name__ == "__main__":
    unittest.main()
