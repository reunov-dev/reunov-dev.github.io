# -*- coding: utf-8 -*-
"""
xlsx_compare.py — сверка двух Excel-файлов по ключевому столбцу.
Показывает: что добавилось, что пропало, что изменилось.
Результат сохраняется в XLSX с тремя листами.

Запуск:
    pip install openpyxl
    python xlsx_compare.py старый.xlsx новый.xlsx КлючСтолбец [--out отчёт.xlsx]

Столбец можно указать номером (например 1) или заголовком (например "Артикул").
По умолчанию сравниваются все столбцы; ключ — первый столбец.
Автор: Илья Реунов — https://reunov-dev.github.io
"""
import argparse
import sys

try:
    from openpyxl import Workbook, load_workbook
except ImportError:
    sys.exit("Не найден openpyxl. Установите: pip install openpyxl")


def read_table(path):
    """Читает первый лист: первая строка — заголовки. Возвращает (headers, rows, sheet_name)."""
    wb = load_workbook(path, read_only=True, data_only=True)
    ws = wb.active
    rows = list(ws.iter_rows(values_only=True))
    wb.close()
    if not rows:
        sys.exit(f"Файл пуст: {path}")
    headers = [str(h) if h is not None else f"Столбец{i+1}" for i, h in enumerate(rows[0])]
    data = []
    for r in rows[1:]:
        if all(v is None or str(v).strip() == "" for v in r):
            continue  # пропускаем полностью пустые строки
        data.append([v for v in r])
    return headers, data, ws.title


def resolve_col(headers, spec):
    """Номер столбца (с 1) или имя заголовка -> индекс (с 0)."""
    if spec is None:
        return 0
    s = str(spec).strip()
    if s.isdigit():
        n = int(s)
        if 1 <= n <= len(headers):
            return n - 1
        sys.exit(f"Столбца с номером {n} нет (всего столбцов: {len(headers)}).")
    for i, h in enumerate(headers):
        if h.strip().lower() == s.lower():
            return i
    sys.exit(f"Столбец \"{spec}\" не найден. Есть: {headers}")


def to_str(v):
    if v is None:
        return ""
    if isinstance(v, float) and v == int(v):
        return str(int(v))  # 15.0 -> "15"
    return str(v).strip()


def main():
    p = argparse.ArgumentParser(description="Сверка двух XLSX по ключевому столбцу")
    p.add_argument("old_file", help="старый файл (эталон)")
    p.add_argument("new_file", help="новый файл (с которым сравниваем)")
    p.add_argument("key", nargs="?", default=None,
                   help="ключевой столбец: номер (с 1) или заголовок, напр. Артикул")
    p.add_argument("--out", default="сверка_отчёт.xlsx", help="имя файла отчёта")
    args = p.parse_args()

    h_old, d_old, s_old = read_table(args.old_file)
    h_new, d_new, s_new = read_table(args.new_file)

    key_old = resolve_col(h_old, args.key or h_old[0])
    key_new = resolve_col(h_new, args.key or h_new[0])

    def build(rows, headers, key_idx):
        d = {}
        for r in rows:
            k = to_str(r[key_idx]) if key_idx < len(r) else ""
            if k == "":
                continue
            d[k] = r
        return d

    m_old = build(d_old, h_old, key_old)
    m_new = build(d_new, h_new, key_new)

    added, removed, changed = [], [], []

    for k, row_new in m_new.items():
        if k not in m_old:
            added.append([k, row_new])
        else:
            row_old = m_old[k]
            diffs = []
            for i, h in enumerate(h_new):
                if i == key_new:
                    continue
                v_old = to_str(row_old[i]) if i < len(row_old) else ""
                v_new = to_str(row_new[i]) if i < len(row_new) else ""
                if v_old != v_new:
                    diffs.append((h, v_old, v_new))
            if diffs:
                changed.append([k, diffs])

    for k, row_old in m_old.items():
        if k not in m_new:
            removed.append([k, row_old])

    wb = Workbook()

    ws = wb.active
    ws.title = "Изменённые"
    ws.append(["Ключ", "Что изменилось"])
    for k, diffs in changed:
        ws.append([k, "; ".join(f"{h}: {o} -> {n}" for h, o, n in diffs)])

    ws2 = wb.create_sheet("Добавленные")
    ws2.append(["Ключ"] + h_new)
    for k, row in added:
        ws2.append([k] + list(row)[:len(h_new)])

    ws3 = wb.create_sheet("Пропавшие")
    ws3.append(["Ключ"] + h_old)
    for k, row in removed:
        ws3.append([k] + list(row)[:len(h_old)])

    wb.save(args.out)
    print(f"Сверка завершена: {args.old_file} ({s_old}) vs {args.new_file} ({s_new})")
    print(f"  Изменённых строк: {len(changed)}")
    print(f"  Добавленных:      {len(added)}")
    print(f"  Пропавших:        {len(removed)}")
    print(f"Отчёт: {args.out}")


if __name__ == "__main__":
    main()
