# -*- coding: utf-8 -*-
"""
svod_iz_faylov.py — собирает много однотипных XLSX-файлов в один сводный.
К каждой строке добавляются столбцы «Файл» и «Лист» — сразу видно источник.

Запуск:
    pip install openpyxl
    python svod_iz_faylov.py папка_источник [--out свод.xlsx] [--list Лист] [--filecol]

— если структура (заголовки) у файлов разная, столбцы объединяются по именам,
  отсутствующие значения остаются пустыми;
— пустые строки пропускаются.
Автор: Илья Реунов — https://reunov-dev.github.io
"""
import argparse
import os
import sys
import glob

try:
    from openpyxl import Workbook, load_workbook
except ImportError:
    sys.exit("Не найден openpyxl. Установите: pip install openpyxl")


def read_sheet(path, sheet_name=None):
    wb = load_workbook(path, read_only=True, data_only=True)
    if sheet_name and sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
    else:
        ws = wb.active
    rows = [r for r in ws.iter_rows(values_only=True)]
    wb.close()
    used = ws.title if sheet_name is None else sheet_name
    if not rows:
        return [], [], used
    headers = [str(h) if h is not None else f"Столбец{i+1}" for i, h in enumerate(rows[0])]
    data = []
    for r in rows[1:]:
        if all(v is None or str(v).strip() == "" for v in r):
            continue
        data.append([v for v in r])
    return headers, data, used


def main():
    p = argparse.ArgumentParser(description="Сводная таблица из многих XLSX-файлов")
    p.add_argument("src", help="папка с XLSX-файлами (или один файл)")
    p.add_argument("--out", default="свод.xlsx", help="имя итогового файла")
    p.add_argument("--list", dest="sheet", default=None, help="имя листа (по умолчанию — первый)")
    p.add_argument("--filecol", action="store_true", default=False,
                   help="не добавлять служебные столбцы Файл/Лист")
    args = p.parse_args()

    if os.path.isfile(args.src):
        files = [args.src]
    else:
        files = sorted(glob.glob(os.path.join(args.src, "*.xlsx"))) + \
                sorted(glob.glob(os.path.join(args.src, "*.xlsm")))
        files = [f for f in files if not os.path.basename(f).startswith("~$")]

    if not files:
        sys.exit(f"В папке \"{args.src}\" нет XLSX-файлов.")

    all_headers = []      # общий порядок столбцов
    seen = set()
    records = []          # (имя файла, лист, {заголовок: значение})

    for path in files:
        try:
            headers, data, used = read_sheet(path, args.sheet)
        except Exception as e:
            print(f"ОШИБКА {os.path.basename(path)}: {e}")
            continue
        for h in headers:
            if h not in seen:
                seen.add(h)
                all_headers.append(h)
        for r in data:
            d = {}
            for i, h in enumerate(headers):
                d[h] = r[i] if i < len(r) else None
            records.append((os.path.basename(path), used, d))
        print(f"OK   {os.path.basename(path)}: строк {len(data)}, лист: {used}")

    if not records:
        sys.exit("Не удалось прочитать ни одного файла.")

    wb = Workbook()
    ws = wb.active
    ws.title = "Свод"

    head = ([] if args.filecol else ["Файл", "Лист"]) + all_headers
    ws.append(head)

    for fname, sheet, d in records:
        row = ([] if args.filecol else [fname, sheet]) + [d.get(h) for h in all_headers]
        ws.append(row)

    wb.save(args.out)
    print(f"Свод: {args.out} | файлов: {len(files)} | строк: {len(records)} | столбцов: {len(all_headers)}")


if __name__ == "__main__":
    main()
