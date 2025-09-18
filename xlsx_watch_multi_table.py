# -*- coding: utf-8 -*-
import os
import re
import time
import glob
import argparse
from typing import List, Dict, Any, Tuple, Optional, Set
from decimal import Decimal, InvalidOperation
from dataclasses import dataclass

import openpyxl
from openpyxl import Workbook
from openpyxl.utils import get_column_letter
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side

try:
    from watchdog.observers import Observer
    from watchdog.events import FileSystemEventHandler
    WATCHDOG_AVAILABLE = True
except Exception:
    WATCHDOG_AVAILABLE = False
    FileSystemEventHandler = object
    Observer = None

# ------------------------- utils -------------------------

def norm(s: any) -> str:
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
    idxes = [next((i for i, c in enumerate(cells_low[:12]) if t in c), -1) for t in titles]
    return all(i >= 0 for i in idxes)

def is_total_row(cells: List[str]) -> bool:
    joined = " ".join([norm(c).lower() for c in cells])
    return ("итого" in joined) and ("eur" in joined or "евро" in joined or ":" in joined)

def extract_table_title(sheet, header_row_idx: int) -> str:
    # look upward for a short title
    for r in range(header_row_idx - 1, max(0, header_row_idx - 8), -1):
        values = [norm(c.value) for c in sheet[r+1]]
        text = " ".join([v for v in values[:3] if v]).strip()
        if text and not row_has_all_titles(values) and not is_total_row(values):
            return text[:80]
    return f"Таблица_{header_row_idx+1}"

def parse_tables_from_sheet(ws) -> List[Dict[str, any]]:
    tables = []
    in_table = False
    current_rows: List[Dict[str, any]] = []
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

def parse_workbook(path: str) -> List[Dict[str, any]]:
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    all_tables = []
    for ws in wb.worksheets:
        all_tables.extend(parse_tables_from_sheet(ws))
    return all_tables

def index_rows(rows: List[Dict[str, any]]) -> Dict[str, Dict[str, any]]:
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

def compare_tables(old_tbl: Dict[str, any], new_tbl: Dict[str, any]) -> Dict[str, any]:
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

def match_tables(old_tables: List[Dict[str, any]], new_tables: List[Dict[str, any]]) -> List[Tuple[Dict[str, any], Dict[str, any]]]:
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

def write_comparison_xlsx(results: List[Dict[str, any]], path: str) -> None:
    wb = Workbook()
    wb.remove(wb.active)

    header = ["Тип затрат, статья калькуляции, затрата", "Количество", "Цена OLD", "Цена New", "Сумма OLD", "Сумма NEW", "разница"]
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

# ------------------------- pairing -------------------------

def canonical_key(path: str) -> str:
    """Remove OLD/NEW tokens and normalize to pair files with the same device."""
    name = os.path.basename(path)
    name = os.path.splitext(name)[0].lower()
    # remove 'old'/'new' tokens and separators around
    name = re.sub(r"\\bold\\b|\\bnew\\b", "", name)
    # compress separators
    name = re.sub(r"[^a-z0-9а-яё]+", " ", name, flags=re.IGNORECASE)
    return re.sub(r"\\s+", " ", name).strip()

def is_old(path: str) -> bool:
    return "old" in os.path.basename(path).lower()

def is_new(path: str) -> bool:
    return "new" in os.path.basename(path).lower()

def is_xlsx(path: str) -> bool:
    base = os.path.basename(path)
    if base.startswith("~$"):
        return False
    return base.lower().endswith(".xlsx")

def wait_stable(path: str, attempts: int = 10, delay: float = 0.5) -> bool:
    prev = -1
    for _ in range(attempts):
        try:
            cur = os.path.getsize(path)
        except OSError:
            time.sleep(delay)
            continue
        if cur == prev:
            return True
        prev = cur
        time.sleep(delay)
    return os.path.exists(path)

@dataclass(frozen=True)
class Pair:
    base_key: str
    old_path: str
    new_path: str

# ------------------------- core compare -------------------------

def build_results(old_path: str, new_path: str) -> List[Dict[str, any]]:
    old_tables = parse_workbook(old_path)
    new_tables = parse_workbook(new_path)
    pairs = match_tables(old_tables, new_tables)
    return [compare_tables(o, n) for o, n in pairs]

def write_results(old_path: str, new_path: str, out_dir: str) -> str:
    os.makedirs(out_dir, exist_ok=True)
    bk = canonical_key(old_path) or "comparison"
    ts = time.strftime("%Y%m%d_%H%M%S")
    out_path = os.path.join(out_dir, f"{bk}_comparison_{ts}.xlsx")
    results = build_results(old_path, new_path)
    write_comparison_xlsx(results, out_path)
    return out_path

# ------------------------- scanning & watcher -------------------------

def find_pairs_in_dir(directory: str) -> List[Pair]:
    files = [os.path.join(directory, f) for f in os.listdir(directory) if is_xlsx(os.path.join(directory, f))]
    by_key = {}
    for f in files:
        key = canonical_key(f)
        if not key:
            continue
        by_key.setdefault(key, {"old": None, "new": None})
        if is_old(f):
            by_key[key]["old"] = f
        if is_new(f):
            by_key[key]["new"] = f
    pairs = []
    for key, d in by_key.items():
        if d["old"] and d["new"]:
            pairs.append(Pair(key, d["old"], d["new"]))
    return pairs

class XLSXEventHandler(FileSystemEventHandler):
    def __init__(self, watch_dir: str, out_dir: str):
        self.watch_dir = watch_dir
        self.out_dir = out_dir
        self.processed: Set[Tuple[str, str]] = set()  # (old_mtime,new_mtime) per pair file paths
        super().__init__()

    def _handle_path(self, path: str):
        if not is_xlsx(path):
            return
        if not wait_stable(path):
            return
        self.process_available_pairs()

    def on_created(self, event):
        if getattr(event, "is_directory", False):
            return
        self._handle_path(event.src_path)

    def on_moved(self, event):
        if getattr(event, "is_directory", False):
            return
        self._handle_path(event.dest_path)

    def on_modified(self, event):
        if getattr(event, "is_directory", False):
            return
        self._handle_path(event.src_path)

    def process_available_pairs(self):
        for p in find_pairs_in_dir(self.watch_dir):
            try:
                if not (wait_stable(p.old_path) and wait_stable(p.new_path)):
                    continue
                key = (str(os.path.getmtime(p.old_path)), str(os.path.getmtime(p.new_path)))
                if key in self.processed:
                    continue
                out_path = write_results(p.old_path, p.new_path, self.out_dir)
                print(f"[✓] Готово: {out_path}")
                self.processed.add(key)
            except Exception as e:
                print(f"[!] Ошибка обработки пары ({p.old_path} vs {p.new_path}): {e}")

def initial_scan(watch_dir: str, out_dir: str):
    h = XLSXEventHandler(watch_dir, out_dir)
    h.process_available_pairs()
    return h

def run_watcher(watch_dir: str, out_dir: str):
    handler = initial_scan(watch_dir, out_dir)
    if not WATCHDOG_AVAILABLE:
        print("[i] watchdog недоступен. Выполнил только разовый проход. Установите пакет 'watchdog' для мониторинга.")
        return
    observer = Observer()
    observer.schedule(handler, watch_dir, recursive=False)
    observer.start()
    print(f"[i] Мониторинг папки: {watch_dir}. Нажмите Ctrl+C для остановки.")
    try:
        while True:
            time.sleep(1.0)
    except KeyboardInterrupt:
        observer.stop()
    observer.join()

# ------------------------- CLI -------------------------

def main():
    ap = argparse.ArgumentParser(description="Сравнение XLSX (несколько таблиц в файле) с мониторингом директории.")
    ap.add_argument("--watch", dest="watch_dir", type=str, default="watch", help="Каталог с файлами OLD/NEW (по умолчанию: watch)")
    ap.add_argument("--out", dest="out_dir", type=str, default="output", help="Каталог для результатов (по умолчанию: output)")
    ap.add_argument("--old", dest="old_path", type=str, help="(Необязательно) Прямое сравнение: путь к OLD.xlsx")
    ap.add_argument("--new", dest="new_path", type=str, help="(Необязательно) Прямое сравнение: путь к NEW.xlsx")
    args = ap.parse_args()

    os.makedirs(args.watch_dir, exist_ok=True)
    os.makedirs(args.out_dir, exist_ok=True)

    if args.old_path and args.new_path:
        if "old" not in os.path.basename(args.old_path).lower() and "old" in os.path.basename(args.new_path).lower():
            args.old_path, args.new_path = args.new_path, args.old_path
        out_path = write_results(args.old_path, args.new_path, args.out_dir)
        print(f"[✓] Готово: {out_path}")
        return

    run_watcher(args.watch_dir, args.out_dir)

if __name__ == "__main__":
    main()
