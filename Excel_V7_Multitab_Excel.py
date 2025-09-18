# -*- coding: utf-8 -*-
import os
import time
import re
from watchdog.observers import Observer
from watchdog.events import FileSystemEventHandler
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4, landscape
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer, PageBreak
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.lib.units import cm
from datetime import datetime
import logging

# NEW: XLSX parsing
import pandas as pd

# ======================== CONFIG ========================
# Табличные данные начинаются с этой строки (1-based, как в Excel).
# В примерах это строка 14 (заголовок), сами позиции идут ниже.
START_ROW_1BASED = int(os.getenv("START_ROW_1BASED", "14"))
# Имя листа (если None — берём первый лист).
SHEET_NAME = "TDSheet"

# Сохранять строгий порядок строк: сначала как в OLD, затем отсутствующие в OLD — в порядке NEW
PRESERVE_OLD_ORDER = os.getenv("PRESERVE_OLD_ORDER", "1") == "1"

# Максимум строк, показываемых в одном блоке детализации
MAX_DETAIL_ROWS = int(os.getenv("MAX_DETAIL_ROWS", "200"))
# ========================================================

# Настройка логирования (лаконичнее — INFO; для расследований поднимайте до DEBUG)
logging.basicConfig(level=logging.INFO, format='%(asctime)s  %(levelname)s  %(message)s')
logger = logging.getLogger(__name__)


class XLSXParser:
    """Парсер калькуляций из XLSX (робастный, без жёсткой привязки к столбцам)."""
    def __init__(self, start_row_1based: int = START_ROW_1BASED, sheet_name: str | None = SHEET_NAME):
        self.start_row_1based = start_row_1based
        self.sheet_name = sheet_name
        self.data = {}

    @staticmethod
    def _read_xlsx(path: str, sheet_name: str | None):
        # header=None — читаем "как есть", чтобы не терять шапку над таблицей
        try:
            df = pd.read_excel(path, sheet_name=sheet_name, header=None, engine="openpyxl")
            return df
        except Exception as e:
            logger.error(f"Не удалось прочитать XLSX '{path}': {e}")
            return None

    @staticmethod
    def _row_text(row: pd.Series) -> str:
        vals = [str(x) for x in row.tolist() if pd.notna(x) and str(x).strip().lower() != 'nan']
        return " ".join(vals).strip().lower()

    @staticmethod
    def _to_text_from_block(df: pd.DataFrame, r0: int, r1: int) -> str:
        """Собирает текст из диапазона строк [r0, r1) — для извлечения заголовка/итогов."""
        parts = []
        r1 = min(r1, len(df))
        for i in range(max(0, r0), max(0, r1)):
            row = df.iloc[i].astype(str).tolist()
            row = [x for x in row if x and x != "nan"]
            if row:
                parts.append(" ".join(row))
        return "\n".join(parts)

    def extract_header_info(self, df: pd.DataFrame, header_row_idx: int) -> dict:
        """Ищем № документа, дату, организацию и пр. в строках до первого заголовка таблицы."""
        info_text = self._to_text_from_block(df, 0, header_row_idx)
        info = {}
        if not info_text:
            return info

        # № 145 от 01.02.2025
        m = re.search(r'№\s*([0-9]+)\s*от\s*([\d\w\s\.\-]+)', info_text, flags=re.IGNORECASE)
        if m:
            info['doc_number'] = m.group(1).strip()
            info['doc_date'] = m.group(2).strip()

        m = re.search(r'Организация:\s*([^\n]+)', info_text, flags=re.IGNORECASE)
        if m:
            info['organization'] = m.group(1).strip()

        m = re.search(r'Спецификация:\s*([^\n]+)', info_text, flags=re.IGNORECASE)
        if m:
            info['specification'] = m.group(1).strip()

        m = re.search(r'Продукция:\s*([^\n]+)', info_text, flags=re.IGNORECASE)
        if m:
            info['product'] = m.group(1).strip()

        m = re.search(r'Характеристика:\s*([^\n]+)', info_text, flags=re.IGNORECASE)
        if m:
            info['characteristic'] = m.group(1).strip()

        m = re.search(r'Количество:\s*([^\n]+)', info_text, flags=re.IGNORECASE)
        if m:
            info['quantity'] = m.group(1).strip()

        return info

    @staticmethod
    def _find_header_columns(df: pd.DataFrame, header_row_idx: int) -> dict:
        """Определяем ключевые столбцы по тексту заголовка строки."""
        header_map = {}
        row = df.iloc[header_row_idx].tolist() if 0 <= header_row_idx < len(df) else []
        for idx, val in enumerate(row):
            if isinstance(val, str):
                key = val.strip().lower()
                if key:
                    header_map[key] = idx

        # Нормализованные ключи -> искомые имена
        cols = {
            'name_col': header_map.get('тип затрат, статья калькуляции, затрата', 1),
            'qty_col': header_map.get('количество', 26),
            'price_col': header_map.get('цена', 33),
            'sum_col': header_map.get('сумма', 37),
        }
        return cols

    @staticmethod
    def _guess_unit(row: pd.Series, qty_col: int) -> str:
        """Пробует найти единицу измерения рядом с количеством (вправо до +6 столбцов)."""
        for c in range(qty_col + 1, min(qty_col + 7, len(row))):
            val = row.iloc[c]
            if isinstance(val, str):
                s = val.strip().lower()
                if s in ('gab', 'шт', 'pcs', 'ks', 'm'):
                    return val.strip()
        return ""

    @staticmethod
    def _to_float(x):
        try:
            if pd.isna(x):
                return None
            if isinstance(x, (int, float)):
                return float(x)
            s = str(x).replace('\xa0', '').replace(' ', '').replace(',', '.')
            return float(s)
        except Exception:
            return None

    # ---------- NEW: обнаружение нескольких таблиц на листе ----------
    def _detect_table_headers(self, df: pd.DataFrame) -> list[int]:
        """Возвращает индексы строк, где, вероятно, начинается таблица (строка заголовка)."""
        starts = []
        for i in range(len(df)):
            t = self._row_text(df.iloc[i])
            if not t:
                continue
            if ('тип затрат' in t) and ('количество' in t) and ('цена' in t) and ('сум' in t):
                starts.append(i)
        # Если явных заголовков нет — используем конфигурируемую стартовую строку
        if not starts and len(df) > 0:
            starts = [max(0, self.start_row_1based - 1)]
        return starts

    def _detect_table_end(self, df: pd.DataFrame, start_row_idx: int, name_col: int) -> int:
        """Определяет последнюю строку таблицы (экскл.), до 'Итого' или до конца/следующего заголовка."""
        end_idx = len(df)
        for i in range(start_row_idx + 1, len(df)):
            row = df.iloc[i]
            # Стоп по строке 'Итого'
            name_val = row.iloc[name_col] if name_col < len(row) else None
            if isinstance(name_val, str) and 'итого' in name_val.strip().lower():
                end_idx = i  # не включаем 'Итого'
                break
            # Если вдруг встретился повтор заголовка — оборвём здесь
            t = self._row_text(row)
            if ('тип затрат' in t) and ('количество' in t) and ('цена' in t) and ('сум' in t):
                end_idx = i
                break
        return end_idx

    def parse_single_table_block(self, df: pd.DataFrame, header_row_idx: int) -> dict:
        """Читает одну таблицу, начиная с её заголовка."""
        cols = self._find_header_columns(df, header_row_idx)
        name_col, qty_col, price_col, sum_col = cols['name_col'], cols['qty_col'], cols['price_col'], cols['sum_col']
        end_row = self._detect_table_end(df, header_row_idx, name_col)

        items = []
        for i in range(header_row_idx + 1, end_row):
            row = df.iloc[i]
            name = row.iloc[name_col] if name_col < len(row) else None
            if not isinstance(name, str):
                continue
            name = name.strip()
            if not name or name.lower() in ('материальные', 'материалы'):
                continue

            qty = self._to_float(row.iloc[qty_col] if qty_col < len(row) else None)
            price = self._to_float(row.iloc[price_col] if price_col < len(row) else None)
            ssum = self._to_float(row.iloc[sum_col] if sum_col < len(row) else None)

            # Если нет ни цены, ни суммы — служебная строка/подзаголовок
            if price is None and ssum is None:
                continue

            unit = self._guess_unit(row, qty_col)
            qty_str = None
            if qty is not None:
                qty_str = f"{int(qty) if float(qty).is_integer() else qty:g} {unit}".strip()

            if ssum is None and qty is not None and price is not None:
                ssum = qty * price
            if ssum is None:
                ssum = 0.0
            if price is None:
                price = 0.0
            if qty is None:
                qty = 0.0

            items.append({
                'name': name,
                'quantity': float(qty),
                'quantity_str': qty_str or '',
                'price': float(price),
                'sum': float(ssum),
            })

        return {
            'header_row_idx': header_row_idx,
            'end_row_idx': end_row,
            'cols': cols,
            'items': items
        }
    # ---------- /NEW ----------

    def extract_totals(self, df: pd.DataFrame) -> dict:
        """Находит итоги по всему листу, ищет знакомые ключевые слова и числа."""
        text = self._to_text_from_block(df, 0, len(df))
        totals = {}

        patterns = {
            'total': r'Итого[,:\s]*EUR[:\s]*([0-9\s]+[,\.]\d+)',
            'materials': r'в т\.ч\.\s*материальные[:\s]*([0-9\s]+[,\.]\d+)',
            'labor': r'(?:оплата труда|в т\.ч\.\s*оплата труда)[:\s]*([0-9\s]+[,\.]\d+)',
        }
        for key, pat in patterns.items():
            m = re.search(pat, text, flags=re.IGNORECASE)
            if m:
                try:
                    totals[key] = float(m.group(1).replace('\xa0','').replace(' ', '').replace(',', '.'))
                except Exception:
                    pass

        # Фоллбек: если "материальные"/"оплата труда" встречаются в одиночных строках с числом
        if 'materials' not in totals:
            m = re.search(r'материальные[,:\s]*([0-9\s]+[,\.]\d+)', text, flags=re.IGNORECASE)
            if m:
                try:
                    totals['materials'] = float(m.group(1).replace('\xa0','').replace(' ', '').replace(',', '.'))
                except Exception:
                    pass
        if 'labor' not in totals:
            m = re.search(r'оплата труда[,:\s]*([0-9\s]+[,\.]\d+)', text, flags=re.IGNORECASE)
            if m:
                try:
                    totals['labor'] = float(m.group(1).replace('\xa0','').replace(' ', '').replace(',', '.'))
                except Exception:
                    pass

        return totals

    def parse_xlsx(self, xlsx_path: str):
        """Главная точка входа парсера XLSX: поддержка нескольких таблиц."""
        df = self._read_xlsx(xlsx_path, self.sheet_name)
        if df is None or not isinstance(df, pd.DataFrame) or df.empty:
            return None

        # Найдём все заголовки таблиц
        table_headers = self._detect_table_headers(df)
        first_header = table_headers[0] if table_headers else max(0, self.start_row_1based - 1)
        header_info = self.extract_header_info(df, first_header)
        totals = self.extract_totals(df)

        tables = []
        for th in table_headers:
            block = self.parse_single_table_block(df, th)
            # Название таблицы пытаемся взять из 1-3 строк выше заголовка
            # Ищем заголовок именно по строке "Спецификация:" в окне выше шапки
            context_text = self._to_text_from_block(df, max(0, th - 10), th)
            spec_title = None
            m = re.search(r'Спецификация:\s*([^\n]+)', context_text, flags=re.IGNORECASE)
            if m:
                spec_title = f"Спецификация: {m.group(1).strip()}"

            if spec_title:
                title = spec_title
            else:
                # Фоллбек: прежнее поведение, но не берём строки, начинающиеся с "Количество:"
                title_guess = self._to_text_from_block(df, max(0, th - 3), th).strip()
                if title_guess:
                    # берём последнюю осмысленную строку, не "Количество:"
                    candidates = [ln.strip() for ln in title_guess.split('\n') if ln.strip()]
                    candidates = [ln for ln in candidates if not ln.lower().startswith('количество')]
                    title = (candidates[-1] if candidates else None) or f"Таблица {len(tables) + 1}"
                else:
                    title = f"Таблица {len(tables) + 1}"

            tables.append({
                'title': title,
                'items': block['items'],
                'header_row_idx': block['header_row_idx'],
                'end_row_idx': block['end_row_idx'],
                'cols': block['cols'],
            })

        # Фоллбек: если детект не нашёл заголовков — читаем одним куском как раньше
        if not tables:
            one = self.parse_single_table_block(df, first_header)
            tables = [{
                'title': "Таблица 1",
                'items': one['items'],
                'header_row_idx': one['header_row_idx'],
                'end_row_idx': one['end_row_idx'],
                'cols': one['cols'],
            }]

        # Ранее возвращались плоские items — сохраним совместимость:
        flat_items = []
        for t in tables:
            flat_items.extend(t['items'])

        return {
            'header': header_info,
            'tables': tables,        # NEW: список таблиц по порядку
            'items': flat_items,     # старое поле на случай существующей логики
            'totals': totals,
            'raw_text': None
        }


class XLSXComparator:
    """Сравнение двух калькуляций XLSX (несколько таблиц)."""
    def __init__(self):
        self.parser = XLSXParser()

        # LV month names (местн./именит. падежи)
        MONTHS_LV = {
            'janvārī': 1, 'februārī': 2, 'martā': 3, 'aprīlī': 4, 'maijā': 5,
            'jūnijā': 6, 'jūlijā': 7, 'augustā': 8, 'septembrī': 9, 'oktobrī': 10, 'novembrī': 11, 'decembrī': 12,
            'janvāris': 1, 'februāris': 2, 'marts': 3, 'aprīlis': 4, 'maijs': 5, 'jūnijs': 6, 'jūlijs': 7, 'augusts': 8,
            'septembris': 9, 'oktobris': 10, 'novembris': 11, 'decembris': 12
        }

        @staticmethod
        def _parse_doc_date(text: str):
            from datetime import datetime
            if not text:
                return None
            t = str(text).strip().lower()

            # 2025. gada 17. septembrī
            m = re.search(r'(\d{4})\s*\.\s*gada\s*(\d{1,2})\s*\.\s*([\w\-]+)', t, flags=re.IGNORECASE)
            if m:
                y = int(m.group(1)); d = int(m.group(2)); mon_name = m.group(3)
                # mon по локальному dict; блок оставлен без изменений
                mon = MONTHS_LV.get(mon_name)
                if mon:
                    try:
                        return datetime(y, mon, d)
                    except Exception:
                        pass

            # dd.mm.yyyy
            m = re.search(r'(\d{1,2})\.(\d{1,2})\.(\d{4})', t)
            if m:
                d = int(m.group(1)); mon = int(m.group(2)); y = int(m.group(3))
                try:
                    return datetime(y, mon, d)
                except Exception:
                    return None

            # yyyy-mm-dd / yyyy/mm/dd
            m = re.search(r'(\d{4})[-/](\d{1,2})[-/](\d{1,2})', t)
            if m:
                y = int(m.group(1)); mon = int(m.group(2)); d = int(m.group(3))
                try:
                    return datetime(y, mon, d)
                except Exception:
                    return None

            return None

    def compare_files(self, old_file: str, new_file: str):
        old_data = self.parser.parse_xlsx(old_file)
        new_data = self.parser.parse_xlsx(new_file)
        if not old_data or not new_data:
            return None

        # --- NEW: сравнение ПО ТАБЛИЦАМ ---
        old_tables = old_data.get('tables', []) or []
        new_tables = new_data.get('tables', []) or []

        max_tables = max(len(old_tables), len(new_tables))
        table_pairs = []
        for ti in range(max_tables):
            ot = old_tables[ti] if ti < len(old_tables) else {'items': [], 'title': f'Таблица {ti+1} (OLD=нет)'}
            nt = new_tables[ti] if ti < len(new_tables) else {'items': [], 'title': f'Таблица {ti+1} (NEW=нет)'}
            # Заголовок таблицы — берём из NEW, иначе из OLD
            title = nt.get('title') or ot.get('title') or f"Таблица {ti+1}"
            compared_items = self.compare_items(ot.get('items', []), nt.get('items', []))
            table_pairs.append({
                'index': ti + 1,
                'title': title,
                'items': compared_items
            })
        # --- /NEW ---

        return {
            'old_header': old_data['header'],
            'new_header': new_data['header'],
            'tables': table_pairs,  # NEW: список таблиц с уже сравнёнными строками
            'items': self.compare_items(old_data['items'], new_data['items']),  # для сводного вывода (как раньше)
            'totals': self.compare_totals(old_data['totals'], new_data['totals'])
        }

    @staticmethod
    def compare_items(old_items, new_items):
        old_dict = {i['name']: i for i in old_items}
        new_dict = {i['name']: i for i in new_items}

        # --- сохранение строгой очередности ---
        if PRESERVE_OLD_ORDER:
            seen = set()
            all_names = []
            for it in old_items:
                name = it.get('name')
                if isinstance(name, str) and name not in seen:
                    all_names.append(name); seen.add(name)
            for it in new_items:
                name = it.get('name')
                if isinstance(name, str) and name not in seen:
                    all_names.append(name); seen.add(name)
        else:
            all_names = sorted(set(old_dict) | set(new_dict))
        # --- /очередность ---

        compared = []
        for name in all_names:
            o = old_dict.get(name, {})
            n = new_dict.get(name, {})
            old_price = float(o.get('price', 0.0) or 0.0)
            new_price = float(n.get('price', 0.0) or 0.0)
            old_sum = float(o.get('sum', 0.0) or 0.0)
            new_sum = float(n.get('sum', 0.0) or 0.0)

            qty_human = o.get('quantity_str') or n.get('quantity_str') or ''
            qty_num = o.get('quantity') if o.get('quantity') is not None else n.get('quantity')

            compared.append({
                'name': name,
                'quantity': qty_num if qty_num is not None else qty_human,
                'quantity_str': qty_human,
                'old_price': old_price,
                'new_price': new_price,
                'old_sum': old_sum,
                'new_sum': new_sum,
                'price_diff': new_price - old_price,
                'sum_diff': new_sum - old_sum,
            })
        return compared

    @staticmethod
    def compare_totals(old_totals, new_totals):
        keys = set(old_totals) | set(new_totals)
        out = {}
        for k in keys:
            o = float(old_totals.get(k, 0.0) or 0.0)
            n = float(new_totals.get(k, 0.0) or 0.0)
            diff = n - o
            percent = (diff / o * 100.0) if o != 0 else 0.0
            out[k] = {'old': o, 'new': n, 'diff': diff, 'percent': percent}
        return out

class ExcelReportGenerator:
    """Экспорт отчёта в XLSX: общий SUMMARY + по таблице: локальная сводная и детальная таблица."""
    def __init__(self):
        pass

    @staticmethod
    def _sheet_name_from_title(index: int, title: str) -> str:
        # Безопасное имя листа (<=31 символ, без []:*?/\\)
        base = title or f"Таблица {index}"
        bad = '[]:*?/\\'
        safe = ''.join(ch for ch in base if ch not in bad)
        if len(safe) > 31:
            safe = safe[:31]
        if not safe.strip():
            safe = f"Table {index}"
        return f"{index:02d} {safe}"[:31]

    @staticmethod
    def _summary_for_items(items):
        tot_old = sum(float(i.get('old_sum', 0.0) or 0.0) for i in items)
        tot_new = sum(float(i.get('new_sum', 0.0) or 0.0) for i in items)
        diff = tot_new - tot_old
        pct = (diff / tot_old * 100.0) if tot_old else 0.0

        def is_labor(row):
            n = row.get('name')
            return isinstance(n, str) and ('оплата труда' in n.lower())

        labor_old = sum(float(i.get('old_sum', 0.0) or 0.0) for i in items if is_labor(i))
        labor_new = sum(float(i.get('new_sum', 0.0) or 0.0) for i in items if is_labor(i))
        labor_diff = labor_new - labor_old
        labor_pct = (labor_diff / labor_old * 100.0) if labor_old else 0.0

        materials_old = tot_old - labor_old
        materials_new = tot_new - labor_new
        materials_diff = materials_new - materials_old
        materials_pct = (materials_diff / materials_old * 100.0) if materials_old else 0.0

        rows = [
            {"Показатель": "TOTAL",     "Старое": tot_old,     "Новое": tot_new,     "Разница": diff,         "% изм.": pct},
            {"Показатель": "MATERIALS", "Старое": materials_old,"Новое": materials_new,"Разница": materials_diff,"% изм.": materials_pct},
            {"Показатель": "LABOR",     "Старое": labor_old,   "Новое": labor_new,   "Разница": labor_diff,   "% изм.": labor_pct},
        ]
        import pandas as pd
        return pd.DataFrame(rows, columns=["Показатель","Старое","Новое","Разница","% изм."])

    @staticmethod
    def _items_to_df(items):
        import pandas as pd
        rows = []
        for it in items:
            qty = it.get('quantity', '')
            if isinstance(qty, (int, float)):
                qty_num = f"{int(qty) if float(qty).is_integer() else qty:g}"
            else:
                qty_num = ''
            qty_human = it.get('quantity_str', '') or qty_num
            rows.append({
                "Тип затрат, статья калькуляции, затрата": it.get('name', ''),
                "Количество": qty_human,
                "Цена OLD": float(it.get('old_price', 0.0) or 0.0),
                "Цена NEW": float(it.get('new_price', 0.0) or 0.0),
                "Сумма OLD": float(it.get('old_sum', 0.0) or 0.0),
                "Сумма NEW": float(it.get('new_sum', 0.0) or 0.0),
                "Разница":   float(it.get('sum_diff', 0.0) or 0.0),
            })
        return pd.DataFrame(rows, columns=[
            "Тип затрат, статья калькуляции, затрата","Количество",
            "Цена OLD","Цена NEW","Сумма OLD","Сумма NEW","Разница"
        ])

    def generate_excel_report(self, comparison_data: dict, output_path_xlsx: str) -> bool:
        try:
            import pandas as pd
            with pd.ExcelWriter(output_path_xlsx, engine="openpyxl") as writer:
                # --- Лист SUMMARY (общий по документу) ---
                header = comparison_data.get('old_header', {}) or {}
                totals = comparison_data.get('totals', {}) or {}
                # Шапка/метаданные
                meta_rows = [
                    ["Организация", header.get('organization', '')],
                    ["Спецификация", header.get('specification', '')],
                    ["Продукция", header.get('product', '')],
                    ["Характеристика", header.get('characteristic', '')],
                    ["Количество", header.get('quantity', '')],
                    ["Документ OLD", f"№ {header.get('doc_number','N/A')} ({header.get('doc_date','N/A')})"],
                    ["Документ NEW", f"№ {comparison_data.get('new_header',{}).get('doc_number','N/A')} "
                                     f"({comparison_data.get('new_header',{}).get('doc_date','N/A')})"],
                ]
                pd.DataFrame(meta_rows, columns=["Параметр","Значение"]).to_excel(
                    writer, index=False, sheet_name="SUMMARY", startrow=0
                )

                # Общая сводная
                sum_rows = [["Показатель","Старое","Новое","Разница","% изм."]]
                for key in ("total","materials","labor"):
                    d = totals.get(key)
                    if d:
                        sum_rows.append([key.upper(), d['old'], d['new'], d['diff'], d['percent']])
                pd.DataFrame(sum_rows[1:], columns=sum_rows[0]).to_excel(
                    writer, index=False, sheet_name="SUMMARY", startrow=len(meta_rows)+2
                )

                ws = writer.sheets["SUMMARY"]
                ws.column_dimensions["A"].width = 28
                ws.column_dimensions["B"].width = 80

                # --- По таблицам: лист на каждую таблицу ---
                tables = comparison_data.get('tables', []) or []
                for idx, tp in enumerate(tables, start=1):
                    title = tp.get('title') or f"Таблица {idx}"
                    sheet_name = self._sheet_name_from_title(idx, title)
                    items = tp.get('items', []) or []

                    # локальная сводная
                    df_sum = self._summary_for_items(items)
                    df_sum.to_excel(writer, index=False, sheet_name=sheet_name, startrow=0)
                    # детальная таблица (ниже сводной)
                    df_items = self._items_to_df(items)
                    startrow = len(df_sum) + 2
                    df_items.to_excel(writer, index=False, sheet_name=sheet_name, startrow=startrow)

                    wsi = writer.sheets[sheet_name]
                    # Ширины колонок детальной таблицы
                    wsi.column_dimensions["A"].width = 70
                    wsi.column_dimensions["B"].width = 14
                    for col in ("C","D","E","F","G"):
                        wsi.column_dimensions[col].width = 12

                    # Заморозка панелей: зафиксировать заголовки детальной
                    wsi.freeze_panes = wsi.cell(row=startrow+2, column=1)  # строка под заголовком детальной

            logging.info(f"XLSX отчёт создан: {output_path_xlsx}")
            return True
        except Exception as e:
            logging.error(f"Ошибка при создании XLSX отчёта: {e}")
            return False


class PDFReportGenerator:
    """Генерация PDF отчёта (с безопасными шрифтами и стилями)."""
    def __init__(self):
        self.font_name = self.setup_fonts()

    @staticmethod
    def setup_fonts() -> str:
        """Пробуем зарегистрировать Arial (кириллица). Если нет — уходим на Helvetica."""
        candidates = [
            r'C:\Windows\Fonts\arial.ttf',                   # Windows
            r'/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf',  # Linux
            r'/System/Library/Fonts/Supplemental/Arial.ttf',     # macOS (иногда)
        ]
        for path in candidates:
            if os.path.exists(path):
                try:
                    pdfmetrics.registerFont(TTFont('AppBase', path))
                    logger.info(f'Шрифт зарегистрирован: {path}')
                    return 'AppBase'
                except Exception as e:
                    logger.warning(f'Не удалось зарегистрировать {path}: {e}')
        logger.warning('Кириллический шрифт не найден. Использую Helvetica (может не отобразить кириллицу).')
        return 'Helvetica'  # всегда есть

    def create_styles(self):
        styles = getSampleStyleSheet()

        # НЕ затираем встроенные имена — создаём свои
        styles.add(ParagraphStyle(
            name='TitleRu',
            parent=styles['Heading1'],
            fontSize=16,
            spaceAfter=16,
            alignment=1,
            fontName=self.font_name,
        ))
        styles.add(ParagraphStyle(
            name='SubtitleRu',
            parent=styles['Normal'],
            fontSize=11,
            spaceAfter=10,
            alignment=1,
            fontName=self.font_name,
        ))
        styles.add(ParagraphStyle(
            name='HeadingRu',
            parent=styles['Heading2'],
            fontSize=13,
            spaceAfter=8,
            fontName=self.font_name,
        ))
        styles.add(ParagraphStyle(
            name='TableTitleRu',
            parent=styles['Heading2'],
            fontSize=12,
            spaceAfter=6,
            fontName=self.font_name,
        ))

        # нормальный текст
        styles['Normal'].fontName = self.font_name
        styles['Normal'].fontSize = 9
        return styles

    def _make_items_table(self, items, styles):
        items_data = [['Тип затрат, статья калькуляции, затрата', 'Количество',
                       'Цена OLD', 'Цена NEW', 'Сумма OLD', 'Сумма NEW', 'Разница']]
        for item in items[:MAX_DETAIL_ROWS]:
            name = item['name']

            qty = item.get('quantity', '')
            if isinstance(qty, (int, float)):
                qty_num = f"{int(qty) if float(qty).is_integer() else qty:g}"
            else:
                qty_num = ''

            qty_human = item.get('quantity_str', '') or qty_num

            price_old = item.get('old_price', 0.0)
            price_new = item.get('new_price', 0.0)
            sum_old = item.get('old_sum', 0.0)
            sum_new = item.get('new_sum', 0.0)
            diff = item.get('sum_diff', 0.0)

            items_data.append([
                name,
                qty_human,
                f"{price_old:.2f}",
                f"{price_new:.2f}",
                f"{sum_old:.2f}",
                f"{sum_new:.2f}",
                f"{diff:+.2f}",
            ])

        items_table = Table(
            items_data,
            colWidths=[15.5 * cm, 2.2 * cm, 1.7 * cm, 1.7 * cm, 1.7 * cm, 1.7 * cm, 1.5 * cm],
            repeatRows=1,
            hAlign='LEFT'
        )
        items_table.setStyle(TableStyle([
            ('BACKGROUND', (0, 0), (-1, 0), colors.grey),
            ('TEXTCOLOR', (0, 0), (-1, 0), colors.whitesmoke),
            ('ALIGN', (1, 1), (-1, -1), 'CENTER'),
            ('ALIGN', (0, 0), (0, -1), 'LEFT'),
            ('FONTNAME', (0, 0), (-1, -1), self.font_name),
            ('FONTSIZE', (0, 0), (-1, -1), 7),
            ('BOTTOMPADDING', (0, 0), (-1, 0), 8),
            ('GRID', (0, 0), (-1, -1), 0.5, colors.black),
            ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
        ]))
        return items_table

    def _make_summary_table_for_items(self, items):
        # Итоги по таблице
        tot_old = sum(float(i.get('old_sum', 0.0) or 0.0) for i in items)
        tot_new = sum(float(i.get('new_sum', 0.0) or 0.0) for i in items)
        diff = tot_new - tot_old
        pct = (diff / tot_old * 100.0) if tot_old else 0.0

        # Оплата труда: ищем строки с "оплата труда"
        def is_labor(row):
            n = row.get('name')
            return isinstance(n, str) and ('оплата труда' in n.lower())

        labor_old = sum(float(i.get('old_sum', 0.0) or 0.0) for i in items if is_labor(i))
        labor_new = sum(float(i.get('new_sum', 0.0) or 0.0) for i in items if is_labor(i))
        labor_diff = labor_new - labor_old
        labor_pct = (labor_diff / labor_old * 100.0) if labor_old else 0.0

        materials_old = tot_old - labor_old
        materials_new = tot_new - labor_new
        materials_diff = materials_new - materials_old
        materials_pct = (materials_diff / materials_old * 100.0) if materials_old else 0.0

        data = [
            ['Показатель', 'Старое', 'Новое', 'Разница', '% изм.'],
            ['TOTAL', f'{tot_old:.2f}', f'{tot_new:.2f}', f'{diff:+.2f}', f'{pct:.2f}%'],
            ['MATERIALS', f'{materials_old:.2f}', f'{materials_new:.2f}', f'{materials_diff:+.2f}',
             f'{materials_pct:.2f}%'],
            ['LABOR', f'{labor_old:.2f}', f'{labor_new:.2f}', f'{labor_diff:+.2f}', f'{labor_pct:.2f}%'],
        ]

        tbl = Table(data, hAlign='LEFT')
        tbl.setStyle(TableStyle([
            ('BACKGROUND', (0, 0), (-1, 0), colors.grey),
            ('TEXTCOLOR', (0, 0), (-1, 0), colors.whitesmoke),
            ('ALIGN', (0, 0), (-1, 0), 'CENTER'),
            ('FONTNAME', (0, 0), (-1, -1), self.font_name),
            ('FONTSIZE', (0, 0), (-1, -1), 8),
            ('BOTTOMPADDING', (0, 0), (-1, 0), 10),
            ('GRID', (0, 0), (-1, -1), 0.5, colors.black),
        ]))
        return tbl

    def _make_conclusion_blocks_for_items(self, items, styles, topn: int = 10):
        # 1) Общий анализ по таблице
        tot_old = sum(float(i.get('old_sum', 0.0) or 0.0) for i in items)
        tot_new = sum(float(i.get('new_sum', 0.0) or 0.0) for i in items)
        diff = tot_new - tot_old
        pct = (diff / tot_old * 100.0) if tot_old else 0.0

        def is_labor(row):
            n = row.get('name')
            return isinstance(n, str) and ('оплата труда' in n.lower())

        labor_old = sum(float(i.get('old_sum', 0.0) or 0.0) for i in items if is_labor(i))
        labor_new = sum(float(i.get('new_sum', 0.0) or 0.0) for i in items if is_labor(i))
        labor_diff = labor_new - labor_old
        labor_pct = (labor_diff / labor_old * 100.0) if labor_old else 0.0

        materials_old = tot_old - labor_old
        materials_new = tot_new - labor_new
        materials_diff = materials_new - materials_old
        materials_pct = (materials_diff / materials_old * 100.0) if materials_old else 0.0

        lines = ["<b>Общий анализ изменений (по таблице):</b><br/>"]
        if abs(diff) < 0.005:
            lines.append("1. <b>Общая себестоимость</b> осталась без изменений")
        else:
            sign = "увеличилась" if diff > 0 else "снизилась"
            lines.append(f"1. <b>Общая себестоимость</b> {sign} на <b>{diff:+.2f} EUR</b> ({pct:+.2f}%)")

        if abs(materials_diff) < 0.005:
            lines.append("2. <b>Материальные затраты</b> остались без изменений")
        else:
            sign = "увеличились" if materials_diff > 0 else "снизились"
            lines.append(
                f"2. <b>Материальные затраты</b> {sign} на <b>{materials_diff:+.2f} EUR</b> ({materials_pct:+.2f}%)")

        if abs(labor_diff) < 0.005:
            lines.append("3. <b>Оплата труда</b> осталась без изменений")
        else:
            sign = "увеличилась" if labor_diff > 0 else "снизилась"
            lines.append(f"3. <b>Оплата труда</b> {sign} на <b>{labor_diff:+.2f} EUR</b> ({labor_pct:+.2f}%)")

        # 2) Топ-10 факторов роста/снижения по этой таблице
        inc_items, dec_items = [], []
        for it in items:
            try:
                sd = float(it.get('sum_diff', 0.0))
                osum = float(it.get('old_sum', 0.0))
            except Exception:
                continue
            if abs(sd) < 0.0005:
                continue
            pct_item = (sd / osum * 100.0) if osum else 100.0
            name = it.get('name', '')
            (inc_items if sd > 0 else dec_items).append((name, sd, pct_item))

        inc_items.sort(key=lambda x: x[1], reverse=True)
        dec_items.sort(key=lambda x: x[1])  # самые отрицательные вперёд

        def _fmt(rec):
            n, sd, p = rec
            return f"- {n}: {sd:+.2f} EUR ({p:+.1f}%)"

        blocks = []
        blocks.append(Paragraph("ЗАКЛЮЧЕНИЕ ПО ТАБЛИЦЕ", styles['HeadingRu']))
        blocks.append(Spacer(1, 0.2 * cm))
        blocks.append(Paragraph("<br/>".join(lines), styles['Normal']))
        blocks.append(Spacer(1, 0.2 * cm))

        if inc_items:
            blocks.append(Paragraph("<b>Основные факторы роста себестоимости (таблица):</b>", styles['Normal']))
            blocks.append(Paragraph("<br/>".join(_fmt(r) for r in inc_items[:topn]), styles['Normal']))
            blocks.append(Spacer(1, 0.2 * cm))

        if dec_items:
            blocks.append(Paragraph("<b>Снижение стоимости по позициям (таблица):</b>", styles['Normal']))
            blocks.append(Paragraph("<br/>".join(_fmt(r) for r in dec_items[:topn]), styles['Normal']))
            blocks.append(Spacer(1, 0.2 * cm))

        return blocks

    def generate_comparison_report(self, comparison_data: dict, output_path: str) -> bool:
        try:
            doc = SimpleDocTemplate(
                output_path,
                pagesize=landscape(A4),
                rightMargin=1 * cm, leftMargin=1 * cm,
                topMargin=1 * cm, bottomMargin=1 * cm
            )

            styles = self.create_styles()
            story = []

            story.append(Paragraph("СРАВНИТЕЛЬНАЯ КАЛЬКУЛЯЦИЯ ПРОДУКЦИИ", styles['TitleRu']))
            story.append(Spacer(1, 0.25 * cm))

            old_header = comparison_data.get('old_header', {}) or {}
            new_header = comparison_data.get('new_header', {}) or {}
            doc_info = (
                f"Документ сравнения № {old_header.get('doc_number', 'N/A')} "
                f"({old_header.get('doc_date', 'N/A')}) и № {new_header.get('doc_number', 'N/A')} "
                f"({new_header.get('doc_date', 'N/A')})"
            )
            story.append(Paragraph(doc_info, styles['SubtitleRu']))
            story.append(Spacer(1, 0.15 * cm))

            if old_header:
                info_text = (
                    f"<b>Организация:</b> {old_header.get('organization', 'N/A')}<br/>"
                    f"<b>Спецификация:</b> {old_header.get('specification', 'N/A')}<br/>"
                    f"<b>Продукция:</b> {old_header.get('product', 'N/A')}<br/>"
                    f"<b>Характеристика:</b> {old_header.get('characteristic', 'N/A')}<br/>"
                    f"<b>Количество:</b> {old_header.get('quantity', 'N/A')}"
                )
                story.append(Paragraph(info_text, styles['Normal']))
                story.append(Spacer(1, 0.25 * cm))

            # Сводные итоги (по документу)
            story.append(Paragraph("СВОДНАЯ ТАБЛИЦА СРАВНЕНИЯ", styles['HeadingRu']))
            story.append(Spacer(1, 0.1 * cm))

            totals = comparison_data.get('totals', {}) or {}
            summary_data = [['Показатель', 'Старое', 'Новое', 'Разница', '% изм.']]
            for key in ('total', 'materials', 'labor'):
                data = totals.get(key)
                if not data:
                    continue
                diff = data['diff']
                pct = data['percent']
                summary_data.append([
                    key.upper(),
                    f"{data['old']:.2f}",
                    f"{data['new']:.2f}",
                    f"{diff:+.2f}",
                    f"{pct:.2f}%"
                ])
            if len(summary_data) == 1:
                summary_data.append(['Данных нет', '-', '-', '-', '-'])

            summary_table = Table(summary_data, hAlign='LEFT')
            summary_table.setStyle(TableStyle([
                ('BACKGROUND', (0, 0), (-1, 0), colors.grey),
                ('TEXTCOLOR', (0, 0), (-1, 0), colors.whitesmoke),
                ('ALIGN', (0, 0), (-1, 0), 'CENTER'),
                ('FONTNAME', (0, 0), (-1, -1), self.font_name),
                ('FONTSIZE', (0, 0), (-1, -1), 8),
                ('BOTTOMPADDING', (0, 0), (-1, 0), 10),
                ('GRID', (0, 0), (-1, -1), 0.5, colors.black),
            ]))
            story.append(summary_table)
            story.append(Spacer(1, 0.35 * cm))

            # -------- NEW: секции по таблицам --------
            table_pairs = comparison_data.get('tables', []) or []
            for idx, tp in enumerate(table_pairs, start=1):
                title = tp.get('title') or f"Таблица {idx}"
                story.append(Paragraph(f"{idx}. {title}", styles['TableTitleRu']))
                story.append(Spacer(1, 0.1 * cm))

                items = tp.get('items', []) or []
                story.append(Paragraph("СВОДНАЯ ТАБЛИЦА СРАВНЕНИЯ", styles['HeadingRu']))
                story.append(Spacer(1, 0.1 * cm))
                story.append(self._make_summary_table_for_items(items))
                story.append(Spacer(1, 0.25 * cm))
                story.append(self._make_items_table(items, styles))
                story.append(Spacer(1, 0.25 * cm))

                # --- Новое: заключение по КОНКРЕТНОЙ таблице ---
                story.extend(self._make_conclusion_blocks_for_items(items, styles, topn=10))

                if idx < len(table_pairs):
                    story.append(PageBreak())

                # Небольшой разрыв между большими таблицами
                if idx < len(table_pairs):
                    story.append(Spacer(1, 0.2 * cm))
            # -------- /NEW --------

            # --- ANALYTICAL CONCLUSION (TOP-10 by absolute 'Разница') ---
            story.append(Spacer(1, 0.3 * cm))
            story.append(Paragraph("ЗАКЛЮЧЕНИЕ", styles['HeadingRu']))
            story.append(Spacer(1, 0.2 * cm))

            items_all = comparison_data.get('items', []) or []

            # 1) Общий анализ изменений
            lines = ["<b>Общий анализ изменений:</b><br/>"]
            if 'total' in totals:
                diff = totals['total']['diff']
                pct = totals['total']['percent']
                if abs(diff) < 0.005:
                    lines.append("1. <b>Общая себестоимость</b> осталась без изменений")
                else:
                    sign = "увеличилась" if diff > 0 else "снизилась"
                    lines.append(f"1. <b>Общая себестоимость</b> {sign} на <b>{diff:+.2f} EUR</b> ({pct:+.2f}%)")
            if 'materials' in totals:
                diff = totals['materials']['diff']
                pct = totals['materials']['percent']
                if abs(diff) < 0.005:
                    lines.append("2. <b>Материальные затраты</b> остались без изменений")
                else:
                    sign = "увеличились" if diff > 0 else "снизились"
                    lines.append(f"2. <b>Материальные затраты</b> {sign} на <b>{diff:+.2f} EUR</b> ({pct:+.2f}%)")
            if 'labor' in totals:
                diff = totals['labor']['diff']
                pct = totals['labor']['percent']
                if abs(diff) < 0.005:
                    lines.append("3. <b>Оплата труда</b> осталась без изменений")
                else:
                    sign = "увеличилась" if diff > 0 else "снизилась"
                    lines.append(f"3. <b>Оплата труда</b> {sign} на <b>{diff:+.2f} EUR</b> ({pct:+.2f}%)")

            story.append(Paragraph("<br/>".join(lines), styles['Normal']))
            story.append(Spacer(1, 0.25 * cm))

            # 2) Топ-10 факторов роста/снижения на основе столбца 'Разница' (sum_diff)
            TOPN = 10
            inc_items, dec_items = [], []
            for it in items_all:
                try:
                    sd = float(it.get('sum_diff', 0.0))
                    osum = float(it.get('old_sum', 0.0))
                except Exception:
                    continue
                if abs(sd) < 0.0005:
                    continue
                pct = (sd / osum * 100.0) if osum else 100.0
                name = it.get('name', '')
                if sd > 0:
                    inc_items.append((name, sd, pct))
                else:
                    dec_items.append((name, sd, pct))

            inc_items.sort(key=lambda x: x[1], reverse=True)
            dec_items.sort(key=lambda x: x[1])  # самые отрицательные вперёд

            def _fmt(rec):
                n, sd, pct = rec
                return f"- {n}: {sd:+.2f} EUR ({pct:+.1f}%)"

            if inc_items:
                story.append(Paragraph("<b>Основные факторы роста себестоимости:</b>", styles['Normal']))
                story.append(Paragraph("<br/>".join(_fmt(r) for r in inc_items[:TOPN]), styles['Normal']))
                story.append(Spacer(1, 0.2 * cm))

            if dec_items:
                story.append(Paragraph("<b>Снижение стоимости некоторых материалов:</b>", styles['Normal']))
                story.append(Paragraph("<br/>".join(_fmt(r) for r in dec_items[:TOPN]), styles['Normal']))
                story.append(Spacer(1, 0.2 * cm))
            # --- END ANALYTICAL CONCLUSION ---

            doc.build(story)
            logger.info(f"PDF отчёт создан: {output_path}")
            return True
        except Exception as e:
            logger.error(f"Ошибка при создании PDF отчёта: {e}")
            return False


class FileWatcher(FileSystemEventHandler):
    """Мониторинг директории с XLSX и автосравнение двух последних файлов."""
    def __init__(self, watch_directory: str, output_directory: str):
        self.watch_directory = watch_directory
        self.output_directory = output_directory
        self.comparator = XLSXComparator()
        self.xlsx_report_generator = ExcelReportGenerator()
        self.report_generator = PDFReportGenerator()
        self.processed_files = set()

    def on_created(self, event):
        try:
            if event.is_directory:
                return
            path = event.src_path
            if not isinstance(path, str):
                return
            if path.lower().endswith('.xlsx'):
                logger.info(f"Обнаружен новый XLSX: {path}")
                # дождёмся закрытия файла писателем
                time.sleep(3.0)
                self.process_new_file(path)
        except Exception as e:
            logger.error(f"Ошибка в обработчике on_created: {e}")

    def process_new_file(self, file_path: str):
        if file_path in self.processed_files:
            return
        self.processed_files.add(file_path)

        xlsx_files = [
            os.path.join(self.watch_directory, f)
            for f in os.listdir(self.watch_directory)
            if f.lower().endswith('.xlsx')
        ]
        if len(xlsx_files) < 2:
            logger.warning("Недостаточно файлов для сравнения (нужно ≥ 2).")
            return

        xlsx_files.sort(key=lambda p: os.path.getctime(p))
        old_file, new_file = xlsx_files[-2], xlsx_files[-1]
        logger.info(f"Сравниваем: {old_file}  VS  {new_file}")

        comparison = self.comparator.compare_files(old_file, new_file)
        if not comparison:
            logger.error("Сравнение не удалось — нет данных.")
            return

        os.makedirs(self.output_directory, exist_ok=True)
        ts = datetime.now().strftime("%Y%m%d_%H%M%S")
        output_pdf = os.path.join(self.output_directory, f"comparison_report_{ts}.pdf")
        output_xlsx = os.path.join(self.output_directory, f"comparison_report_{ts}.xlsx")

        ok_pdf = self.report_generator.generate_comparison_report(comparison, output_pdf)
        if ok_pdf:
            logger.info(f"Отчёт PDF готов: {output_pdf}")
        else:
            logger.error("Ошибка при генерации PDF отчёта.")

        ok_xlsx = self.xlsx_report_generator.generate_excel_report(comparison, output_xlsx)
        if ok_xlsx:
            logger.info(f"Отчёт XLSX готов: {output_xlsx}")
        else:
            logger.error("Ошибка при генерации XLSX отчёта.")


def main():
    watch_dir = "watch"
    output_dir = "output"
    os.makedirs(watch_dir, exist_ok=True)
    os.makedirs(output_dir, exist_ok=True)

    logger.info(f"Мониторинг каталога: {watch_dir}")
    logger.info(f"Отчёты → {output_dir}")
    logger.info(f"Стартовая строка таблицы (1-based): {START_ROW_1BASED}; лист: {SHEET_NAME or 'первый'}")
    logger.info(f"PRESERVE_OLD_ORDER: {PRESERVE_OLD_ORDER}")

    handler = FileWatcher(watch_dir, output_dir)
    observer = Observer()
    observer.schedule(handler, watch_dir, recursive=False)
    observer.start()

    try:
        logger.info("Мониторинг запущен. Нажмите Ctrl+C для остановки.")
        while True:
            time.sleep(1)
    except KeyboardInterrupt:
        logger.info("Остановка...")
        observer.stop()
    observer.join()


if __name__ == "__main__":
    main()
