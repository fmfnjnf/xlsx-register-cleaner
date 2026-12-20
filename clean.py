"""Validate the first sheet of a trusted local XLSX register."""

import argparse
from pathlib import Path
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter
from collections import Counter
import re

headers = ["Артикул", "Наименование", "Количество"]


def write(sheet, values):
    sheet.append(values)
    for cell in sheet[sheet.max_row]:
        if cell.data_type == "f":
            cell.data_type = "s"


def clean(source, target):
    if Path(target).exists():
        raise FileExistsError(target)
    book = load_workbook(source, read_only=True)
    records = book.worksheets[0].iter_rows(values_only=True)
    if list(next(records, ())) != headers:
        raise ValueError("Ожидаются колонки " + str(headers))
    out = Workbook()
    ok = out.active
    ok.title = "Принято"
    bad = out.create_sheet("Проверить")
    write(ok, headers)
    write(bad, ["Строка", *headers, "Причина"])
    seen = set()
    counts = Counter()
    for i, raw in enumerate(records, 2):
        sku, name, qty = [
            " ".join(str(v).split()) if v is not None else "" for v in raw
        ]
        sku = sku.upper()
        reasons = []
        if not re.fullmatch("[A-ZА-ЯЁ0-9][A-ZА-ЯЁ0-9_-]{0,39}", sku):
            reasons.append("артикул")
        if not name:
            reasons.append("название")
        if not re.fullmatch("[0-9]{1,9}", qty):
            reasons.append("количество")
        if sku in seen:
            reasons.append("повтор")
        if any(str(v).lstrip().startswith("=") for v in raw):
            reasons.append("формула")
        if reasons:
            counts.update(reasons)
            write(bad, [i, *raw, ", ".join(reasons)])
        else:
            write(ok, [sku, name, int(qty)])
            seen.add(sku)
    book.close()
    stats = out.create_sheet("Сводка")
    for row in [
        ("Показатель", "Число"),
        ("Принято", ok.max_row - 1),
        ("Проверить", bad.max_row - 1),
        *counts.items(),
    ]:
        write(stats, row)
    for sheet in out:
        sheet.freeze_panes = "A2"
        sheet.auto_filter.ref = sheet.dimensions
        for c in sheet[1]:
            c.font = Font(color="FFFFFF", bold=True)
            c.fill = PatternFill("solid", fgColor="125275")
            sheet.column_dimensions[get_column_letter(c.column)].width = 32
    with open(target, "xb") as f:
        out.save(f)
    return ok.max_row - 1, bad.max_row - 1


def demo(path):
    b = Workbook()
    for r in [
        headers,
        [" a-01 ", " Кабель   USB ", 5],
        ["A-01", "Кабель", 7],
        ["B2", "Чехол", -1],
        ["B2", "Чехол", 0],
        ["C3", None, 4],
        ["D4", "=1+1", 1],
        ["E5", "Зарядка", 3],
    ]:
        b.active.append(r)
    with open(path, "xb") as f:
        b.save(f)


if __name__ == "__main__":
    p = argparse.ArgumentParser()
    p.add_argument("source")
    p.add_argument("target")
    p.add_argument("--demo", action="store_true")
    a = p.parse_args()
    if a.demo:
        demo(a.source)
    print(clean(a.source, a.target))
