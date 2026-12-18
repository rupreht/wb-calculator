"""Основные операции с Excel-файлами."""

from __future__ import annotations

from pathlib import Path
from typing import Any

import pandas as pd
from openpyxl import load_workbook


def list_sheets(path: str | Path) -> list[str]:
    """Вернуть имена листов книги."""
    wb = load_workbook(Path(path), read_only=True)
    try:
        return list(wb.sheetnames)
    finally:
        wb.close()


def workbook_info(path: str | Path) -> dict[str, Any]:
    """Вернуть сводку по книге: листы, размеры, заголовки колонок."""
    wb = load_workbook(Path(path), read_only=True, data_only=True)
    try:
        sheets = []
        for name in wb.sheetnames:
            ws = wb[name]
            rows = ws.max_row or 0
            cols = ws.max_column or 0
            first_row = next(ws.iter_rows(min_row=1, max_row=1, values_only=True), ())
            sheets.append(
                {
                    "name": name,
                    "rows": rows,
                    "columns": cols,
                    "header": [c for c in first_row if c is not None],
                }
            )
        return {"path": str(path), "sheets": sheets}
    finally:
        wb.close()


def read_sheet(
    path: str | Path,
    sheet: str | int = 0,
    header: bool | int = 0,
    nrows: int | None = None,
) -> pd.DataFrame:
    """Прочитать лист в DataFrame.

    sheet: имя листа или индекс (0 — первый лист).
    header: строка с заголовками (0 — первая), или None, если заголовков нет.
    nrows: ограничить число читаемых строк.
    """
    kwargs: dict[str, Any] = {"sheet_name": sheet, "header": header}
    if nrows is not None:
        kwargs["nrows"] = nrows
    df = pd.read_excel(path, engine="openpyxl", **kwargs)
    if isinstance(df, dict):  # если передан None/list — берём первый лист
        df = next(iter(df.values()))
    return df


def write_sheet(
    df: pd.DataFrame,
    path: str | Path,
    sheet: str = "Sheet1",
    append: bool = False,
) -> Path:
    """Записать DataFrame в .xlsx.

    append=False — перезаписывает файл.
    append=True — добавляет лист в существующую книгу (или создаёт файл).
    """
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)

    if append and path.exists():
        with pd.ExcelWriter(path, engine="openpyxl", mode="a", if_sheet_exists="replace") as writer:
            df.to_excel(writer, sheet_name=sheet, index=False)
    else:
        df.to_excel(path, sheet_name=sheet, index=False, engine="openpyxl")
    return path


def read_csv_or_json(path: str | Path) -> pd.DataFrame:
    """Загрузить таблицу из .csv или .json для последующей записи в Excel."""
    path = Path(path)
    suffix = path.suffix.lower()
    if suffix == ".csv":
        return pd.read_csv(path)
    if suffix == ".json":
        return pd.read_json(path)
    if suffix in {".xlsx", ".xlsm"}:
        return read_sheet(path)
    raise ValueError(f"Неподдерживаемый формат: {suffix}")
