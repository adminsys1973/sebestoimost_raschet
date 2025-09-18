# -*- coding: utf-8 -*-
import os
import time
import re
from watchdog.observers import Observer
from watchdog.events import FileSystemEventHandler
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4, landscape
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer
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
        """Ищем № документа, дату, организацию и пр. в строках до заголовка таблицы."""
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

    def parse_table_data(self, df: pd.DataFrame, header_row_idx: int) -> list[dict]:
        """Читает строки таблицы от заголовка до конца листа; пропускает пустые/служебные."""
        cols = self._find_header_columns(df, header_row_idx)
        name_col = cols['name_col']
        qty_col = cols['qty_col']
        price_col = cols['price_col']
        sum_col = cols['sum_col']

        items = []
        # Данные начинаются со строки ниже заголовка
        for i in range(header_row_idx + 1, len(df)):
            row = df.iloc[i]
            name = row.iloc[name_col]
            if not isinstance(name, str):
                continue
            name = name.strip()
            if not name or name.lower() in ('материальные', 'материалы'):
                continue

            qty = self._to_float(row.iloc[qty_col])
            price = self._to_float(row.iloc[price_col])
            ssum = self._to_float(row.iloc[sum_col])

            # Если нет ни цены, ни суммы — служебная строка/подзаголовок
            if price is None and ssum is None:
                continue

            unit = self._guess_unit(row, qty_col)
            qty_str = None
            if qty is not None:
                qty_str = f"{int(qty) if float(qty).is_integer() else qty:g} {unit}".strip()

            # Пересчитаем сумму, если не дана, из qty*price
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
        return items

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
        """Главная точка входа парсера XLSX."""
        df = self._read_xlsx(xlsx_path, self.sheet_name)
        if df is None or not isinstance(df, pd.DataFrame) or df.empty:
            return None

        # Строка заголовка таблицы — обычно это START_ROW_1BASED-1.
        header_row_idx = max(0, self.start_row_1based - 1)
        if header_row_idx >= len(df):
            header_row_idx = 0  # защитимся

        header_info = self.extract_header_info(df, header_row_idx)
        table_data = self.parse_table_data(df, header_row_idx)
        totals = self.extract_totals(df)

        return {
            'header': header_info,
            'items': table_data,
            'totals': totals,
            'raw_text': None  # для XLSX не актуально
        }


class XLSXComparator:
    """Сравнение двух калькуляций XLSX."""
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
                # Примечание: MONTHS_LV как локальная переменная — этот блок оставлен без изменений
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

        return {
            'old_header': old_data['header'],
            'new_header': new_data['header'],
            'items': self.compare_items(old_data['items'], new_data['items']),
            'totals': self.compare_totals(old_data['totals'], new_data['totals'])
        }

    @staticmethod
    def compare_items(old_items, new_items):
        old_dict = {i['name']: i for i in old_items}
        new_dict = {i['name']: i for i in new_items}

        # --- NEW: формируем объединённый список имён, сохраняя строгую очередность ---
        if PRESERVE_OLD_ORDER:
            seen = set()
            all_names = []

            # 1) все позиции в точной очередности из OLD
            for it in old_items:
                name = it.get('name')
                if isinstance(name, str) and name not in seen:
                    all_names.append(name)
                    seen.add(name)

            # 2) затем позиции, которых не было в OLD, в их очередности из NEW
            for it in new_items:
                name = it.get('name')
                if isinstance(name, str) and name not in seen:
                    all_names.append(name)
                    seen.add(name)
        else:
            # старый способ (лексикографическая сортировка) — на случай отладки
            all_names = sorted(set(old_dict) | set(new_dict))
        # --- /NEW ---

        compared = []
        for name in all_names:
            o = old_dict.get(name, {})
            n = new_dict.get(name, {})
            old_price = float(o.get('price', 0.0) or 0.0)
            new_price = float(n.get('price', 0.0) or 0.0)
            old_sum = float(o.get('sum', 0.0) or 0.0)
            new_sum = float(n.get('sum', 0.0) or 0.0)

            # quantity_str берём из любого источника (для человека)
            qty_human = o.get('quantity_str') or n.get('quantity_str') or ''
            # числовое количество (если пригодится где-то дальше)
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

        # нормальный текст
        styles['Normal'].fontName = self.font_name
        styles['Normal'].fontSize = 9
        return styles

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

            # Сводные итоги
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

            # Деталка
            story.append(Paragraph("ДЕТАЛЬНОЕ СРАВНЕНИЕ МАТЕРИАЛЬНЫХ ЗАТРАТ", styles['HeadingRu']))
            story.append(Spacer(1, 0.1 * cm))

            items = comparison_data.get('items', []) or []
            items_data = [['Тип затрат, статья калькуляции, затрата', 'Количество',
                           'Цена OLD', 'Цена NEW', 'Сумма OLD', 'Сумма NEW', 'Разница']]

            # Покажем до 200 строк; при необходимости параметризуйте
            for item in items[:200]:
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
            story.append(items_table)
            story.append(Spacer(1, 0.25 * cm))

            # --- ANALYTICAL CONCLUSION (TOP-10 by absolute 'Разница') ---
            story.append(Spacer(1, 0.3 * cm))
            story.append(Paragraph("ЗАКЛЮЧЕНИЕ", styles['HeadingRu']))
            story.append(Spacer(1, 0.2 * cm))

            totals = comparison_data.get('totals', {}) or {}
            items = comparison_data.get('items', []) or []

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
            for it in items:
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

            # Сортировка строго по числовой "Разница"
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
        output_path = os.path.join(self.output_directory, f"comparison_report_{ts}.pdf")

        ok = self.report_generator.generate_comparison_report(comparison, output_path)
        if ok:
            logger.info(f"Отчёт готов: {output_path}")
        else:
            logger.error("Ошибка при генерации отчёта.")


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
