"""CLI: excel info | read | write."""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

from .core import read_csv_or_json, read_sheet, workbook_info, write_sheet


def cmd_info(args: argparse.Namespace) -> int:
    info = workbook_info(args.file)
    if args.json:
        print(json.dumps(info, ensure_ascii=False, indent=2))
        return 0
    print(f"Файл: {info['path']}")
    for s in info["sheets"]:
        print(f"\nЛист «{s['name']}»: {s['rows']} строк, {s['columns']} колонок")
        if s["header"]:
            print("  Колонки: " + ", ".join(map(str, s["header"])))
    return 0


def cmd_read(args: argparse.Namespace) -> int:
    df = read_sheet(args.file, sheet=args.sheet, nrows=args.limit)
    if args.json:
        print(df.to_json(orient="records", force_ascii=False, indent=2))
    else:
        print(df.to_string(index=False))
    return 0


def cmd_write(args: argparse.Namespace) -> int:
    df = read_csv_or_json(args.source)
    out = write_sheet(df, args.file, sheet=args.sheet, append=args.append)
    print(f"Записано {len(df)} строк → {out} (лист «{args.sheet}»)")
    return 0


def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(prog="excel", description="Утилита для работы с Excel-файлами")
    sub = p.add_subparsers(dest="command", required=True)

    pi = sub.add_parser("info", help="Показать листы, размеры и колонки книги")
    pi.add_argument("file", type=Path)
    pi.add_argument("--json", action="store_true", help="Вывод в JSON")
    pi.set_defaults(func=cmd_info)

    pr = sub.add_parser("read", help="Прочитать лист и вывести в консоль")
    pr.add_argument("file", type=Path)
    pr.add_argument("--sheet", default=0, help="Имя листа или индекс (по умолчанию 0)")
    pr.add_argument("--limit", type=int, default=None, help="Сколько строк прочитать")
    pr.add_argument("--json", action="store_true", help="Вывод в JSON")
    pr.set_defaults(func=cmd_read)

    pw = sub.add_parser("write", help="Записать CSV/JSON/XLSX в лист Excel-файла")
    pw.add_argument("source", type=Path, help="Исходный файл (.csv, .json, .xlsx)")
    pw.add_argument("file", type=Path, help="Куда сохранить .xlsx")
    pw.add_argument("--sheet", default="Sheet1", help="Имя листа")
    pw.add_argument("--append", action="store_true", help="Добавить лист в существующую книгу")
    pw.set_defaults(func=cmd_write)

    return p


def main(argv: list[str] | None = None) -> int:
    args = build_parser().parse_args(argv)
    try:
        return args.func(args)
    except Exception as exc:  # noqa: BLE001
        print(f"Ошибка: {exc}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
