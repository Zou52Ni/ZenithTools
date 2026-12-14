"""Run with python -m zenithtools CLASS_FILE SIGNUP_FILE [--by id]."""

from __future__ import annotations

import argparse
import csv
from collections import Counter
from pathlib import Path
from xml.etree.ElementTree import ParseError
from zipfile import BadZipFile, ZipFile

from .core import COLUMNS, LABELS, MAX_LINES, Entry, compare, parse, safe_cell, text_rows

MAX_BYTES = 2 * 1024 * 1024


def read_excel(path: Path, by: str) -> list[Entry]:
    try:
        from openpyxl import load_workbook
        from openpyxl.utils.exceptions import InvalidFileException
    except ImportError as exc:
        raise ValueError("读取 Excel 需要先执行 python -m pip install openpyxl") from exc

    def rows(sheet):
        if (sheet.max_column or 0) > 256 or (sheet.max_row or 0) > MAX_LINES:
            raise ValueError("请将 Excel 的第一个工作表精简到 256 列、20000 行以内。")
        for number, row in enumerate(sheet.iter_rows(), 1):
            if any(c.data_type == "f" for c in row):
                raise ValueError(f"第 {number} 行包含公式，请复制并粘贴为值后再核对。")
            if any(c.data_type == "e" for c in row):
                raise ValueError(f"第 {number} 行存在无效值。")
            values = [str(c.value) if c.value is not None else "" for c in row]
            if any(ch in value for value in values for ch in "\t\r\n"):
                raise ValueError(f"第 {number} 行单元格含换行或制表符，请清理后重试。")
            yield values

    try:
        with ZipFile(path) as zipped:
            if sum(info.file_size for info in zipped.infolist()) > 32 * 1024 * 1024:
                raise ValueError("工作簿内容过大，请只保留要核对的工作表。")
        workbook = load_workbook(path, read_only=True, keep_links=False)
        try:
            return parse(rows(workbook.worksheets[0]), by)
        finally:
            workbook.close()
    except (BadZipFile, KeyError, IndexError, ParseError, InvalidFileException) as exc:
        raise ValueError("无法读取工作簿，请另存为标准 .xlsx 或 CSV。") from exc


def load(path: Path, by: str) -> list[Entry]:
    if path.stat().st_size > MAX_BYTES:
        raise ValueError("单个文件不能超过 2 MiB。")
    ext = path.suffix.lower()
    if ext == ".xlsx":
        return read_excel(path, by)
    if ext not in (".csv", ".txt", ".tsv"):
        raise ValueError("支持 TXT、CSV、TSV 和 XLSX 文件。")
    data = path.read_bytes()
    try:
        text = data.decode("utf-8-sig")
    except UnicodeDecodeError:
        try:
            text = data.decode("gb18030")
        except UnicodeDecodeError as exc:
            raise ValueError("无法识别文件编码，请另存为 UTF-8。") from exc
    return parse(text_rows(text), by)


def main(argv=None) -> int:
    parser = argparse.ArgumentParser(description="ZenithTools · 在本机核对班级名单和报名名单")
    parser.add_argument("roster", type=Path, help="班级名单")
    parser.add_argument("signup", type=Path, help="报名名单")
    parser.add_argument("--by", choices=("name", "id"), default="name", help="按姓名或学号核对")
    parser.add_argument("-o", "--output", type=Path, help="新建 CSV 报告，已有文件不会被覆盖")
    args = parser.parse_args(argv)
    lists = []
    for source in (args.roster, args.signup):
        try:
            lists.append(load(source, args.by))
        except (OSError, ValueError) as exc:
            parser.error(f"{source} · {exc}")
    report = compare(*lists, by=args.by)
    counts = Counter(item.kind for item in report)
    print("  ".join(f"{label} {counts[key]}" for key, label in LABELS.items()))
    if counts["duplicates"]:
        print("重复项按核对字段分组，也计入其他分类。存在同名时请优先按学号核对。")
    if args.output:
        if args.output.suffix.lower() != ".csv":
            parser.error("输出文件名应以 .csv 结尾。")
        try:
            with args.output.open("x", encoding="utf-8-sig", newline="") as output:
                writer = csv.writer(output)
                writer.writerow(COLUMNS)
                writer.writerows([safe_cell(s) for s in item.cells()] for item in report)
        except FileExistsError:
            parser.error(f"{args.output} 已存在，请换一个文件名。")
        except OSError as exc:
            parser.error(f"无法写入报告 · {exc}")
        print(f"报告已保存至 {args.output}")
    else:
        for item in report:
            if item.kind != "matched":
                status, a, b, a_id, b_id, left, right = item.cells()
                label = " / ".join(dict.fromkeys(s for s in (a, b, a_id, b_id) if s))
                locations = []
                if left:
                    locations.append(f"班级第 {left} 行")
                if right:
                    locations.append(f"报名第 {right} 行")
                print("  ".join([status, label, *locations]))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
