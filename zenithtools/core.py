"""Compare rosters in source order, preserving row numbers for review."""

from __future__ import annotations

import csv
import unicodedata
from collections import defaultdict
from dataclasses import dataclass
from typing import Iterable, Sequence

HEADERS = {
    "name": {"姓名", "名字", "学生姓名", "真实姓名", "name", "fullname"},
    "id": {"学号", "学生学号", "编号", "id", "studentid", "student_id"},
}
LABELS = {
    "missing": "未报名",
    "extra": "名单外",
    "duplicates": "重复项",
    "conflicts": "姓名不符",
    "matched": "已匹配",
}
COLUMNS = ("类别", "班级姓名", "报名姓名", "班级学号", "报名学号", "班级行号", "报名行号")
MAX_LINES = 20_000


def clean(value: str) -> str:
    return value.replace("\ufeff", "").replace("\u200b", "").strip()


def normalize(value: str) -> str:
    """Keep case and leading zeros. Ignore whitespace and full-width variants."""
    return "".join(unicodedata.normalize("NFKC", clean(value)).split())


@dataclass(frozen=True)
class Entry:
    line: int
    name: str
    sid: str


@dataclass(frozen=True)
class Finding:
    kind: str
    left: tuple[Entry, ...]
    right: tuple[Entry, ...]

    def cells(self) -> tuple[str, ...]:
        def values(group: tuple[Entry, ...], attr: str) -> str:
            items = (str(getattr(item, attr)) for item in group)
            return "、".join(dict.fromkeys(s for s in items if s))

        return (LABELS[self.kind],) + tuple(
            values(group, attr)
            for attr in ("name", "sid", "line")
            for group in (self.left, self.right)
        )


def text_rows(text: str) -> Iterable[list[str]]:
    """Accept one physical line per row, including blank lines for line numbers."""
    text = text.removeprefix("\ufeff").replace("\r\n", "\n").replace("\r", "\n")
    if "\x00" in text:
        raise ValueError("含有无效字符，请另存为 UTF-8 文本。")
    delimiter = "\t" if "\t" in text else ","
    for number, line in enumerate(text.split("\n"), 1):
        try:
            yield next(csv.reader([line], delimiter=delimiter, strict=True))
        except csv.Error as exc:
            raise ValueError(f"第 {number} 行引号错误，单元格不能跨行。") from exc


def parse(rows: Iterable[Sequence[str]], by: str = "name") -> list[Entry]:
    """Map recognized headers, or accept a single column in the selected mode."""
    if by not in HEADERS:
        raise ValueError("请选择按姓名或按学号核对。")
    label = "姓名" if by == "name" else "学号"
    result = []
    columns: dict[str, int] = {}
    single = False
    for number, raw in enumerate(rows, 1):
        cells = [clean(s) for s in raw]
        if not any(cells):
            continue
        if number > MAX_LINES:
            raise ValueError(f"请将每份名单控制在 {MAX_LINES} 行以内。")
        if not columns:
            for i, field in enumerate(cells):
                for key, aliases in HEADERS.items():
                    if normalize(field).lower() in aliases:
                        if key in columns:
                            raise ValueError(f"第 {number} 行有重复的列名，请只保留一列{field}。")
                        columns[key] = i
            if columns:
                if by not in columns:
                    raise ValueError(f"表头中缺少“{label}”列，请切换核对方式或补齐表头。")
                continue
            columns = {by: 0}
            single = True
        if single and any(cells[1:]):
            raise ValueError(f"第 {number} 行有多列，请在首行添加“学号,姓名”等对应表头。")
        if columns[by] >= len(cells) or not cells[columns[by]]:
            raise ValueError(f"第 {number} 行缺少{label}，请补齐后再核对。")
        fields = {key: cells[i] if i < len(cells) else "" for key, i in columns.items()}
        result.append(Entry(number, fields.get("name", ""), fields.get("id", "")))
    if not result:
        raise ValueError("请至少填写一条有效记录。")
    return result


def compare(left: Sequence[Entry], right: Sequence[Entry], by: str = "name") -> list[Finding]:
    """Primary statuses are exclusive. Duplicate flags can overlap any status."""
    if by not in HEADERS:
        raise ValueError("未知的核对方式。")

    def group(entries: Sequence[Entry]) -> dict[str, list[Entry]]:
        groups = defaultdict(list)
        for entry in entries:
            key = normalize(entry.sid if by == "id" else entry.name)
            if not key:
                raise ValueError(f"第 {entry.line} 行缺少核对字段。")
            groups[key].append(entry)
        return groups

    a, b = group(left), group(right)
    buckets: dict[str, list[Finding]] = {kind: [] for kind in LABELS}
    for key in dict.fromkeys((*a, *b)):
        x, y = tuple(a.get(key, ())), tuple(b.get(key, ()))
        if not y:
            kind = "missing"
        elif not x:
            kind = "extra"
        elif by == "id" and len({normalize(e.name) for e in x + y if e.name}) > 1:
            kind = "conflicts"
        else:
            kind = "matched"
        buckets[kind].append(Finding(kind, x, y))
        if len(x) > 1 or len(y) > 1:
            buckets["duplicates"].append(Finding("duplicates", x, y))
    return [item for bucket in buckets.values() for item in bucket]


def safe_cell(value: str) -> str:
    """Treat spreadsheet formula prefixes as text, including full-width variants."""
    return "'" + value if normalize(value).startswith(("=", "+", "-", "@")) else value
