"""Run from the project root with python -m unittest discover -s tests -v."""

import csv
import io
import json
import shutil
import subprocess
import tempfile
import unittest
from collections import Counter
from contextlib import redirect_stderr, redirect_stdout
from pathlib import Path

from zenithtools import compare, parse, text_rows
from zenithtools.__main__ import load, main
from zenithtools.core import COLUMNS, MAX_LINES, safe_cell

try:
    import openpyxl
except ImportError:
    openpyxl = None

ROOT = Path(__file__).resolve().parents[1]
CLASS = ROOT / "examples" / "class.csv"
SIGNUP = ROOT / "examples" / "signup.csv"


def check(a, b, by="name"):
    return compare(parse(text_rows(a), by), parse(text_rows(b), by), by)


class ComparisonTests(unittest.TestCase):
    def test_demo_by_id(self):
        findings = compare(load(CLASS, "id"), load(SIGNUP, "id"), "id")
        self.assertEqual(Counter(x.kind for x in findings),
                         dict(missing=2, extra=1, duplicates=1, conflicts=1, matched=5))
        self.assertEqual([x.left[0].sid for x in findings[:2]], ["002", "007"])
        self.assertEqual(findings[3].cells()[-1], "5、6")
        self.assertEqual(findings[4].cells()[1:3], ("叶青", "叶清"))

    def test_bom_spaces_blank_rows_and_preserved_display(self):
        rows = check("\ufeff姓名\r\n\r\n林　青 \r\nAＢ", "林\u200b青\nAB")
        self.assertEqual([x.kind for x in rows], ["matched", "matched"])
        self.assertEqual(rows[0].left[0].line, 3)
        self.assertEqual(rows[0].left[0].name, "林　青")

    def test_leading_zeros_and_case_are_significant(self):
        report = check("001\nAb", "1\nab", "id")
        self.assertEqual([r.kind for r in report], ["missing", "missing", "extra", "extra"])

    def test_duplicates_on_both_sides(self):
        dup, match = check("方可\n方可", "方可\n\n方可")
        self.assertEqual((dup.kind, match.kind), ("duplicates", "matched"))
        self.assertEqual(dup.cells()[-2:], ("1、2", "1、3"))

    def test_conflict_is_not_matched(self):
        rows = check("姓名,学号\n甲,03\n乙,03", "学号,姓名\n03,乙", "id")
        self.assertEqual([r.kind for r in rows], ["duplicates", "conflicts"])

    def test_same_name_two_ids(self):
        rows = check("姓名\t学号\n许晨\t006\n许晨\t007", "006", "id")
        self.assertEqual([r.kind for r in rows], ["missing", "matched"])
        self.assertEqual(rows[0].left[0].sid, "007")

    def test_quoted_csv_and_reordered_fields(self):
        left = '姓名,班级,学号\n"Lee, ""Jo""",一班,012'
        right = 'Student ID,Name\n012,"Lee, ""Jo"""'
        self.assertEqual(check(left, right, "id")[0].kind, "matched")

    def test_reject_ambiguous_missing_or_invalid_data(self):
        for text, by, reason in [
            (" \n\n", "name", "有效记录"), ("学号\n01", "name", "缺少"),
            ("姓名\n", "name", "有效记录"), ("001,张三", "id", "多列"),
            ("姓名,学号\n张三,", "id", "第 2 行"), ('"赵\n钱"', "name", "引号"),
            ("Name,姓名\n赵,钱", "name", "重复"), ("a\x00b", "name", "无效"),
            ("\n" * MAX_LINES + "名", "name", "20000"),
        ]:
            with self.subTest(text=text[:25]), self.assertRaisesRegex(ValueError, reason):
                parse(text_rows(text), by)

    def test_formula_prefixes_are_literal(self):
        for text in ("=SUM(A1)", "-3", "+001", "@abc", "＝1", " \t+2"):
            self.assertEqual(safe_cell(text), "'" + text)
        self.assertEqual(safe_cell("001"), "001")


class FileTests(unittest.TestCase):
    def setUp(self):
        folder = tempfile.TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        self.root = Path(folder.name)

    def test_gbk_chinese(self):
        path = self.root / "gbk.txt"
        path.write_bytes("姓名\n陈晓".encode("gbk"))
        self.assertEqual(load(path, "name")[0].name, "陈晓")

    def test_export_and_no_overwrite(self):
        report = self.root / "report.csv"
        opts = [str(CLASS), str(SIGNUP), "--by", "id", "-o", str(report)]
        with redirect_stdout(io.StringIO()), redirect_stderr(io.StringIO()):
            self.assertEqual(main(opts), 0)
            original = report.read_bytes()
            self.assertTrue(original.startswith(b"\xef\xbb\xbf"))
            rows = list(csv.reader(io.StringIO(original.decode("utf-8-sig"))))
            self.assertEqual(rows[0], list(COLUMNS))
            self.assertEqual(len(rows), 11)
            self.assertEqual(rows[1][3], "002")
            with self.assertRaises(SystemExit):
                main(opts)
            self.assertEqual(original, report.read_bytes())

    def test_wrong_format_and_size(self):
        path = self.root / "table.xls"
        path.write_bytes(b"excel")
        with self.assertRaisesRegex(ValueError, "TXT"):
            load(path, "id")
        path = self.root / "huge.csv"
        path.write_bytes(b"a" * (2 * 1024 * 1024 + 1))
        with self.assertRaisesRegex(ValueError, "MiB"):
            load(path, "name")

    @unittest.skipUnless(openpyxl, "Excel tests require openpyxl")
    def test_first_sheet_id_and_formula_handling(self):
        path = self.root / "roster.xlsx"
        book = openpyxl.Workbook()
        sheet = book.active
        sheet.append(["姓名", "学号"])
        sheet.append(["陈晓", "001"])
        book.create_sheet().append(["另一个工作表"])
        book.save(path)
        self.assertEqual(load(path, "id")[0].sid, "001")
        sheet["A3"] = "=1+1"
        book.save(path)
        with self.assertRaisesRegex(ValueError, "第 3 行"):
            load(path, "id")
        book.close()

    @unittest.skipUnless(openpyxl, "Excel tests require openpyxl")
    def test_invalid_workbook(self):
        path = self.root / "invalid.xlsx"
        path.write_bytes(b"invalid")
        with self.assertRaisesRegex(ValueError, "无法读取"):
            load(path, "id")


@unittest.skipUnless(shutil.which("node"), "Browser core parity checks require Node.js")
class BrowserParityTests(unittest.TestCase):
    def test_identical_exported_cells(self):
        examples = (CLASS.read_text(encoding="utf8"), SIGNUP.read_text(encoding="utf8"))
        cases = [
            (*examples, "name"), (*examples, "id"),
            ("甲\n乙\n丙\n乙", "乙\n丙\n丁", "name"),
            ("\ufeff００７\n008\n9\nAb", "007\n8\n9\nab", "id"),
            ("张 三\n李四\n", "\n张三\n李四\n李四", "name"),
            ('"Smith, Pat"\n"Lee ""Jo"""', '"Smith, Pat"', "name"),
            ("学号\t姓名\n01\t甲", "姓名\t学号\n乙\t01", "id"),
            ("=123\n@user\n＋1", "＝123", "name"),
        ]
        expected = []
        for a, b, by in cases:
            rows = [[safe_cell(s) for s in item.cells()] for item in check(a, b, by)]
            expected.append([list(COLUMNS), *rows])
        result = subprocess.run(
            ["node", "tests/check_engine.js"], cwd=ROOT, capture_output=True,
            input=json.dumps(cases).encode(), check=True,
        )
        reports = json.loads(result.stdout)
        actual = [list(csv.reader(io.StringIO(text.removeprefix("\ufeff")))) for text in reports]
        self.assertEqual(actual, expected)


if __name__ == "__main__":
    unittest.main()
