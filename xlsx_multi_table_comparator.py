# -*- coding: utf-8 -*-
"""
Готовый к использованию CLI-скрипт сравнения калькуляций в XLSX c поддержкой нескольких таблиц.
Поиск таблиц по заголовку:
  "Тип затрат, статья калькуляции, затрата | Количество | Цена | Сумма "
Завершение таблицы — строка с "Итого, EUR:" (поддерживаются варианты "Итого EUR", "Итого:").

Выход: XLSX, по одной вкладке на каждую найденную таблицу с шапкой:
  | Тип затрат, статья калькуляции, затрата | Количество | Цена OLD | Цена NEW | Сумма OLD | Сумма NEW | разница |

Также добавляется блок "ЗАКЛЮЧЕНИЕ" из 3 пунктов и строка "Основные факторы роста себестоимости:".

Запуск:
    python xlsx_multi_table_comparator_cli.py --old OLD.xlsx --new NEW.xlsx -o comparison.xlsx

Если аргументы не указаны, скрипт попытается найти файлы по подстрокам "OLD" и "NEW" в текущей директории.
"""
import os
import re
import sys
import glob
import argparse
from typing import List, Dict, Any, Tuple
from decimal import Decimal, InvalidOperation

import openpyxl
from openpyxl import Workbook
from openpyxl.utils import get_column_letter
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side

# ---------------------------- утилиты ----------------------------

def norm(s: Any) -> str:
    if s is None:
        return ""
    return str(s).strip()

def to_decimal(x) -> Decimal:
    if x is None:
        return Decimal("0")
    s = str(x).strip().replace(" ", "")
    s = s.replace("\\u00A0", "").replace(",", ".")
    s = re.sub(r"(?<=\\d)[\\u202F’']", "", s)
    m = re.search(r"-?\\d+(?:\\.\\d+)?", s)
    if not m:
        return Decimal("0")
    try:
        return Decimal(m.group(0))
    except InvalidOperation:
        return Decimal("0")

def row_has_all_titles(cells: List[str]) -> bool:
    titles = ["тип затрат, статья калькуляции, затрата", "количество", "цена", "сумма"]
    cells_low = [norm(c).lower() for c in cells if norm(c) != ""]
    idxes = [next((i for i, c in enumerate(cells_low[:8]) if t in c), -1) for t in titles]
    return all(i >= 0 for i in idxes)

def is_total_row(cells: List[str]) -> bool:
    joined = " ".join([norm(c).lower() for c in cells])
    return ("итого" in joined) and ("eur" in joined or "евро" in joined or ":" in joined)

def extract_table_title(sheet, header_row_idx: int) -> str:
    for r in range(header_row_idx - 1, max(0, header_row_idx - 8), -1):
        values = [norm(c.value) for c in sheet[r+1]]
        text = " ".join([v for v in values[:3] if v]).strip()
        if text:
            if not row_has_all_titles(values) and not is_total_row(values):
                return text[:80]
    return f"Таблица_{header_row_idx+1}"

def parse_tables_from_sheet(ws) -> List[Dict[str, Any]]:
    tables = []
    in_table = False
    current_rows: List[Dict[str, Any]] = []
    header_row_idx = -1
    col_map = None

    for i, row in enumerate(ws.iter_rows(values_only=True)):
        values = [norm(c) for c in row]
        if not in_table:
            if row_has_all_titles(values):
                in_table = True
                header_row_idx = i
                cells_low = [v.lower() for v in values]
                def find_col(needle):
                    for idx, cell in enumerate(cells_low[:12]):
                        if needle in cell:
                            return idx
                    return -1
                col_map = {
                    "name": find_col("тип затрат"),
                    "qty": find_col("количе"),
                    "price": find_col("цена"),
                    "sum": find_col("сумм"),
                }
                continue
        else:
            if any(values):
                if is_total_row(values):
                    title = extract_table_title(ws, header_row_idx)
                    total_val = Decimal("0")
                    for v in values[::-1]:
                        d = to_decimal(v)
                        if d != 0:
                            total_val = d
                            break
                    tables.append({
                        "title": title,
                        "rows": current_rows,
                        "total": total_val
                    })
                    in_table = False
                    current_rows = []
                    header_row_idx = -1
                    col_map = None
                else:
                    if col_map is None:
                        continue
                    def safe(vs, idx):
                        return vs[idx] if 0 <= idx < len(vs) else ""
                    name = safe(values, col_map["name"])
                    qty = safe(values, col_map["qty"])
                    price = safe(values, col_map["price"])
                    summ = safe(values, col_map["sum"])
                    if not name and not qty and not price and not summ:
                        continue
                    current_rows.append({
                        "name": name,
                        "qty": to_decimal(qty),
                        "qty_raw": qty,
                        "price": to_decimal(price),
                        "sum": to_decimal(summ),
                        "raw": values
                    })
            else:
                continue
    return tables

def parse_workbook(path: str) -> List[Dict[str, Any]]:
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    all_tables = []
    for ws in wb.worksheets:
        all_tables.extend(parse_tables_from_sheet(ws))
    return all_tables

def index_rows(rows: List[Dict[str, Any]]) -> Dict[str, Dict[str, Any]]:
    idx = {}
    for r in rows:
        key = re.sub(r"\\s+", " ", r["name"]).strip().lower()
        if not key:
            continue
        if key in idx:
            a = idx[key]
            a["sum"] += r["sum"]
            if a["price"] == 0 and r["price"] != 0:
                a["price"] = r["price"]
            if a["qty"] == 0 and r["qty"] != 0:
                a["qty"] = r["qty"]
        else:
            idx[key] = {
                "name": r["name"],
                "qty": r["qty"],
                "price": r["price"],
                "sum": r["sum"]
            }
    return idx

def compare_tables(old_tbl: Dict[str, Any], new_tbl: Dict[str, Any]) -> Dict[str, Any]:
    old_idx = index_rows(old_tbl["rows"])
    new_idx = index_rows(new_tbl["rows"])

    all_keys = sorted(set(old_idx.keys()) | set(new_idx.keys()))
    lines = []
    mat_old = mat_new = Decimal("0")
    lab_old = lab_new = Decimal("0")

    for k in all_keys:
        o = old_idx.get(k, {"name": k, "qty": Decimal("0"), "price": Decimal("0"), "sum": Decimal("0")})
        n = new_idx.get(k, {"name": k, "qty": Decimal("0"), "price": Decimal("0"), "sum": Decimal("0")})
        lines.append({
            "name": o.get("name") if o.get("name") else n.get("name"),
            "qty": n["qty"] if n["qty"] != 0 else o["qty"],
            "old_price": o["price"],
            "new_price": n["price"],
            "old_sum": o["sum"],
            "new_sum": n["sum"],
            "diff": n["sum"] - o["sum"]
        })

        name_low = (o.get("name") or n.get("name") or "").lower()
        if "материал" in name_low:
            mat_old += o["sum"]
            mat_new += n["sum"]
        if "оплата" in name_low or "труд" in name_low or "зарп" in name_low:
            lab_old += o["sum"]
            lab_new += n["sum"]

    total_old = old_tbl.get("total", sum(r["old_sum"] for r in lines))
    total_new = new_tbl.get("total", sum(r["new_sum"] for r in lines))
    return {
        "title": new_tbl["title"] or old_tbl["title"],
        "lines": lines,
        "total_old": total_old,
        "total_new": total_new,
        "materials_old": mat_old,
        "materials_new": mat_new,
        "labor_old": lab_old,
        "labor_new": lab_new
    }

def match_tables(old_tables: List[Dict[str, Any]], new_tables: List[Dict[str, Any]]) -> List[Tuple[Dict[str, Any], Dict[str, Any]]]:
    matched = []
    used_new = set()
    def title_key(t: str) -> str:
        return re.sub(r"\\s+", " ", (t or "").lower())
    for o in old_tables:
        ok = title_key(o["title"])
        j = next((j for j, n in enumerate(new_tables) if j not in used_new and title_key(n["title"]) == ok), None)
        if j is None:
            j = next((j for j, n in enumerate(new_tables) if j not in used_new and (ok in title_key(n["title"]) or title_key(n["title"]) in ok)), None)
        if j is None:
            for jj in range(len(new_tables)):
                if jj not in used_new:
                    j = jj
                    break
        if j is not None:
            matched.append((o, new_tables[j]))
            used_new.add(j)
    return matched

def write_comparison_xlsx(results: List[Dict[str, Any]], path: str) -> None:
    wb = Workbook()
    wb.remove(wb.active)

    header = ["Тип затрат, статья калькуляции, затрата", "Количество", "Цена OLD", "Цена NEW", "Сумма OLD", "Сумма NEW", "разница"]
    bold = Font(bold=True)
    center = Alignment(horizontal="center")
    money = "# ##0.00"
    border = Border(left=Side(style="thin"), right=Side(style="thin"), top=Side(style="thin"), bottom=Side(style="thin"))
    fill_hdr = PatternFill(start_color="FFEFEFEF", end_color="FFEFEFEF", fill_type="solid")

    for res in results:
        title = (res["title"] or "Сравнение").strip()[:31] or "Сравнение"
        base = title
        idx = 2
        while title in wb.sheetnames:
            title = f"{base[:28]}_{idx}"
            idx += 1

        ws = wb.create_sheet(title)
        ws.append(header)
        for c in range(1, len(header)+1):
            cell = ws.cell(row=1, column=c)
            cell.font = bold
            cell.alignment = center
            cell.fill = fill_hdr
            cell.border = border

        for row in res["lines"]:
            ws.append([
                row["name"],
                float(row["qty"]),
                float(row["old_price"]),
                float(row["new_price"]),
                float(row["old_sum"]),
                float(row["new_sum"]),
                float(row["diff"]),
            ])

        for r in range(2, ws.max_row+1):
            for c in range(2, 8):
                ws.cell(row=r, column=c).number_format = money
            for c in range(1, 8):
                ws.cell(row=r, column=c).border = border

        last = ws.max_row + 2
        ws.cell(row=last, column=1, value="Итого, EUR:").font = bold
        ws.cell(row=last, column=5, value=float(res["total_old"])).number_format = money
        ws.cell(row=last, column=6, value=float(res["total_new"])).number_format = money
        ws.cell(row=last, column=7, value=float(res["total_new"] - res["total_old"])).number_format = money

        last += 2
        ws.cell(row=last, column=1, value="ЗАКЛЮЧЕНИЕ").font = bold
        last += 1
        delta_total = res["total_new"] - res["total_old"]
        delta_mat = res["materials_new"] - res["materials_old"]
        delta_lab = res["labor_new"] - res["labor_old"]
        concl = [
            "Общий анализ изменений:",
            f"1. Общая себестоимость {'снизилась' if delta_total < 0 else 'выросла' if delta_total > 0 else 'осталась без изменений'} на {float(delta_total):.2f} EUR",
            f"2. Материальные затраты {'снизились' if delta_mat < 0 else 'выросли' if delta_mat > 0 else 'остались без изменений'} на {float(delta_mat):.2f} EUR",
            f"3. Оплата труда {'снизилась' if delta_lab < 0 else 'выросла' if delta_lab > 0 else 'осталась без изменений'} на {float(delta_lab):.2f} EUR",
            "Основные факторы роста себестоимости:"
        ]
        for line in concl:
            ws.cell(row=last, column=1, value=line)
            last += 1

        widths = [58, 12, 14, 14, 14, 14, 14]
        for i, w in enumerate(widths, start=1):
            ws.column_dimensions[get_column_letter(i)].width = w

    wb.save(path)

# ---------------------------- CLI ----------------------------

def find_default_files() -> Tuple[str, str]:
    files = glob.glob("*.xlsx")
    old_candidates = [f for f in files if "old" in f.lower()]
    new_candidates = [f for f in files if "new" in f.lower()]
    if old_candidates and new_candidates:
        return old_candidates[0], new_candidates[0]
    # Fallback: по времени изменения — предпоследний = OLD, последний = NEW
    files.sort(key=lambda p: os.path.getmtime(p))
    if len(files) >= 2:
        return files[-2], files[-1]
    raise FileNotFoundError("Не удалось автоматически найти файлы OLD/NEW. Укажите пути явно.")

def main():
    ap = argparse.ArgumentParser(description="Сравнение калькуляций из XLSX (множество таблиц в одной книге).")
    ap.add_argument("--old", dest="old_path", type=str, help="Путь к файлу OLD.xlsx")
    ap.add_argument("--new", dest="new_path", type=str, help="Путь к файлу NEW.xlsx")
    ap.add_argument("-o", "--out", dest="out_path", type=str, default="comparison.xlsx", help="Путь для результата XLSX")
    args = ap.parse_args()

    old_path = args.old_path
    new_path = args.new_path

    if not old_path or not new_path:
        try:
            auto_old, auto_new = find_default_files()
            old_path = old_path or auto_old
            new_path = new_path or auto_new
            print(f"[i] Файлы не заданы. Использую: OLD={old_path}  NEW={new_path}")
        except Exception as e:
            print(f"[!] {e}")
            sys.exit(2)

    # подстраховка: если перепутали местами — смотрим подстроки OLD/NEW в именах
    a, b = os.path.basename(old_path).lower(), os.path.basename(new_path).lower()
    if "old" not in a and "old" in b:
        old_path, new_path = new_path, old_path

    if not os.path.exists(old_path) or not os.path.exists(new_path):
        print("[!] Файл не найден. Проверьте пути:")
        print(f"    OLD: {old_path}")
        print(f"    NEW: {new_path}")
        sys.exit(2)

    print(f"[i] Чтение книг:")
    print(f"    OLD: {old_path}")
    print(f"    NEW: {new_path}")
    old_tables = parse_workbook(old_path)
    new_tables = parse_workbook(new_path)

    if not old_tables or not new_tables:
        print("[!] В одной из книг не найдены таблицы по заданному шаблону.")
        sys.exit(3)

    pairs = match_tables(old_tables, new_tables)
    if not pairs:
        print("[!] Не удалось сопоставить таблицы между OLD и NEW.")
        sys.exit(4)

    results = [compare_tables(o, n) for o, n in pairs]
    write_comparison_xlsx(results, args.out_path)

    print(f"[✓] Готово. Результат: {args.out_path}")
    for r in results:
        delta = float(r["total_new"] - r["total_old"])
        print(f"    — {r['title'][:60]} ... Δ = {delta:.2f} EUR")

if __name__ == "__main__":
    main()
