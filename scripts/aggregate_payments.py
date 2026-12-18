#!/usr/bin/env python3
"""Агрегация перечислений по артикулам продавца из отчёта поставщика WB.

Читает лист .xlsx напрямую из XML (файлы отчётов иногда содержат
некорректный атрибут dimension="A1", из-за чего openpyxl/pandas видят
только одну строку), группирует строки по колонке «Артикул продавца»
и суммирует:
  - «К перечислению за товар, руб.» → сумма перечислений;
  - «Выкупили, шт.»               → количество проданного.

Результат записывается в новый .xlsx с тремя колонками.

Пример:
    python scripts/aggregate_payments.py \
        data/supplier-goods-230156-2026-12-01-2026-12-18-hcecmcwon.XLSX \
        data/payments-by-article.xlsx
"""

from __future__ import annotations

import argparse
import zipfile
from collections import OrderedDict
from decimal import Decimal
from pathlib import Path
from xml.etree import ElementTree as ET

from openpyxl import Workbook
from openpyxl.styles import Font

NS = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}

ARTICLE_HEADER = "Артикул продавца"
QTY_HEADER = "Выкупили, шт."
PAYOUT_HEADER = "К перечислению за товар, руб."

OUT_ARTICLE = "Артикул продавца"
OUT_QTY = "Количество проданного, шт."
OUT_PAYOUT = "Сумма перечислений, руб."


def _col_letter(ref: str) -> str:
    return "".join(ch for ch in ref if ch.isalpha())


def _shared_strings(zf: zipfile.ZipFile) -> list[str]:
    if "xl/sharedStrings.xml" not in zf.namelist():
        return []
    root = ET.fromstring(zf.read("xl/sharedStrings.xml"))
    return ["".join(si.itertext()) for si in root.findall("m:si", NS)]


def read_sheet_rows(path: str | Path) -> list[dict[str, str | None]]:
    """Прочитать первый лист книги в список словарей {буква_колонки: значение}."""
    with zipfile.ZipFile(path) as zf:
        names = zf.namelist()
        sheet_name = next((n for n in names if n.startswith("xl/worksheets/sheet")), None)
        if sheet_name is None:
            raise ValueError(f"В файле {path} не найден лист Excel")
        shared = _shared_strings(zf)
        root = ET.fromstring(zf.read(sheet_name))

    rows: list[dict[str, str | None]] = []
    sheet_data = root.find("m:sheetData", NS)
    if sheet_data is None:
        return rows

    for row in sheet_data:
        values: dict[str, str | None] = {}
        for cell in row:
            col = _col_letter(cell.get("r", ""))
            cell_type = cell.get("t")
            if cell_type == "inlineStr":
                node = cell.find("m:is", NS)
                value = "".join(node.itertext()) if node is not None else None
            else:
                node = cell.find("m:v", NS)
                value = node.text if node is not None else None
                if cell_type == "s" and value is not None:
                    value = shared[int(value)]
            values[col] = value
        rows.append(values)
    return rows


def _to_decimal(value: str | None) -> Decimal:
    if value is None or str(value).strip() == "":
        return Decimal(0)
    return Decimal(str(value).replace(",", "."))


def aggregate(path: str | Path) -> "OrderedDict[str, list[Decimal]]":
    """Вернуть {артикул: [сумма перечислений, количество проданного]}."""
    rows = read_sheet_rows(path)

    # Ищем строку заголовков (может быть не первой: сверху бывает шапка отчёта).
    header_idx = None
    for i, row in enumerate(rows):
        if any((v or "").strip() == ARTICLE_HEADER for v in row.values()):
            header_idx = i
            break
    if header_idx is None:
        raise ValueError(f"Не найдена колонка «{ARTICLE_HEADER}»")

    col_by_header = {
        (v or "").strip(): col for col, v in rows[header_idx].items() if (v or "").strip()
    }
    for header in (ARTICLE_HEADER, QTY_HEADER, PAYOUT_HEADER):
        if header not in col_by_header:
            raise ValueError(f"Не найдена колонка «{header}»")

    art_col = col_by_header[ARTICLE_HEADER]
    qty_col = col_by_header[QTY_HEADER]
    payout_col = col_by_header[PAYOUT_HEADER]

    result: "OrderedDict[str, list[Decimal]]" = OrderedDict()
    for row in rows[header_idx + 1 :]:
        article = (row.get(art_col) or "").strip()
        if not article:
            continue
        if article not in result:
            result[article] = [Decimal(0), Decimal(0)]
        result[article][0] += _to_decimal(row.get(payout_col))
        result[article][1] += _to_decimal(row.get(qty_col))
    return result


def write_result(
    data: "OrderedDict[str, list[Decimal]]",
    out_path: str | Path,
    sheet: str = "Перечисления по артикулам",
) -> Path:
    out_path = Path(out_path)
    out_path.parent.mkdir(parents=True, exist_ok=True)

    wb = Workbook()
    ws = wb.active
    ws.title = sheet
    ws.append([OUT_ARTICLE, OUT_QTY, OUT_PAYOUT])
    for cell in ws[1]:
        cell.font = Font(bold=True)

    for article in sorted(data):
        payout, qty = data[article]
        qty_value: int | float = int(qty) if qty == qty.to_integral() else float(qty)
        ws.append([article, qty_value, float(payout)])

    for row in ws.iter_rows(min_row=2):
        row[1].number_format = "0"
        row[2].number_format = "#,##0.00"

    ws.column_dimensions["A"].width = 24
    ws.column_dimensions["B"].width = 26
    ws.column_dimensions["C"].width = 28

    wb.save(out_path)
    return out_path


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        description="Сумма перечислений и количество проданного по артикулам продавца"
    )
    parser.add_argument("source", type=Path, help="Исходный отчёт поставщика (.xlsx)")
    parser.add_argument(
        "output",
        type=Path,
        nargs="?",
        default=Path("data/payments-by-article.xlsx"),
        help="Куда сохранить результат (по умолчанию data/payments-by-article.xlsx)",
    )
    args = parser.parse_args(argv)

    data = aggregate(args.source)
    out = write_result(data, args.output)

    total_payout = sum(v[0] for v in data.values())
    total_qty = sum(v[1] for v in data.values())
    print(f"Артикулов: {len(data)}")
    print(f"Итого: {total_qty} шт., {total_payout:.2f} руб.")
    print(f"Сохранено → {out}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
