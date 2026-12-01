# -*- coding: utf-8 -*-
"""
xlsx2csv.py — пакетная конвертация всех XLSX-файлов из папки в CSV.
Удобно перед загрузкой данных в 1С или в другие системы.

Запуск:
    pip install openpyxl
    python xlsx2csv.py папка_источник [папка_результат] [--list Лист] [--delim ";"]

— если папку результата не указать, CSV создаются рядом с исходниками;
— если лист не указан, берётся первый лист каждой книги;
— кодировка результата: UTF-8 с BOM (Excel открывает без танцев).
Автор: Илья Реунов — https://reunov-dev.github.io
"""
import argparse
import csv
import os
import sys
import glob

try:
    from openpyxl import load_workbook
except ImportError:
    sys.exit("Не найден openpyxl. Установите: pip install openpyxl")


def convert_file(xlsx_path, csv_path, sheet_name=None, delim=";"):
    wb = load_workbook(xlsx_path, read_only=True, data_only=True)
    if sheet_name and sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
    else:
        ws = wb.active
        sheet_name = ws.title
    with open(csv_path, "w", encoding="utf-8-sig", newline="") as f:
        writer = csv.writer(f, delimiter=delim)
        for row in ws.iter_rows(values_only=True):
            if all(v is None or str(v).strip() == "" for v in row):
                continue
            writer.writerow(["" if v is None else v for v in row])
    wb.close()
    return sheet_name


def main():
    p = argparse.ArgumentParser(description="Пакетная конвертация XLSX в CSV")
    p.add_argument("src", help="папка с XLSX-файлами (или один файл)")
    p.add_argument("dst", nargs="?", default=None, help="папка для CSV (по умолчанию — рядом)")
    p.add_argument("--list", dest="sheet", default=None, help="имя листа (если не указан — первый)")
    p.add_argument("--delim", default=";", help="разделитель CSV (по умолчанию ;)")
    args = p.parse_args()

    src = args.src
    if os.path.isfile(src):
        files = [src]
        out_dir = args.dst or os.path.dirname(os.path.abspath(src))
    else:
        files = sorted(glob.glob(os.path.join(src, "*.xlsx"))) + \
                sorted(glob.glob(os.path.join(src, "*.xlsm")))
        files = [f for f in files if not os.path.basename(f).startswith("~$")]
        out_dir = args.dst or src

    if not files:
        sys.exit(f"В папке \"{src}\" нет XLSX-файлов.")

    os.makedirs(out_dir, exist_ok=True)

    ok, fail = 0, 0
    for path in files:
        base = os.path.splitext(os.path.basename(path))[0]
        csv_path = os.path.join(out_dir, base + ".csv")
        try:
            used = convert_file(path, csv_path, args.sheet, args.delim)
            print(f"OK   {os.path.basename(path)} -> {os.path.basename(csv_path)} (лист: {used})")
            ok += 1
        except Exception as e:
            print(f"ОШИБКА {os.path.basename(path)}: {e}")
            fail += 1

    print(f"Готово: конвертировано {ok}, ошибок {fail}. Результат в: {out_dir}")


if __name__ == "__main__":
    main()
