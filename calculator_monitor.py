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
import pdfplumber
from datetime import datetime
import logging

# Настройка логирования (лаконичнее — INFO; для расследований поднимайте до DEBUG)
logging.basicConfig(level=logging.INFO, format='%(asctime)s  %(levelname)s  %(message)s')
logger = logging.getLogger(__name__)


class PDFParser:
    """Парсинг PDF калькуляций (робастность > идеальная точность).
       Примечание: парсер строк упрощён и может требовать подстройки под конкретный формат PDF.
    """
    def __init__(self):
        self.data = {}

    def extract_header_info(self, text: str) -> dict:
        """Извлекает информацию из заголовка документа (best effort)."""
        info = {}
        if not text:
            return info

        # № 145 от 01.02.2025
        m = re.search(r'№\s*(\d+)\s*от\s*([\d\w\s\.\-]+)', text, flags=re.IGNORECASE)
        if m:
            info['doc_number'] = m.group(1)
            info['doc_date'] = m.group(2).strip()

        m = re.search(r'Организация:\s*([^\n]+)', text, flags=re.IGNORECASE)
        if m:
            info['organization'] = m.group(1).strip()

        m = re.search(r'Спецификация:\s*([^\n]+)', text, flags=re.IGNORECASE)
        if m:
            info['specification'] = m.group(1).strip()

        m = re.search(r'Продукция:\s*([^\n]+)', text, flags=re.IGNORECASE)
        if m:
            info['product'] = m.group(1).strip()

        m = re.search(r'Характеристика:\s*([^\n]+)', text, flags=re.IGNORECASE)
        if m:
            info['characteristic'] = m.group(1).strip()

        m = re.search(r'Количество:\s*([^\n]+)', text, flags=re.IGNORECASE)
        if m:
            info['quantity'] = m.group(1).strip()

        return info

    def parse_table_data(self, text: str):
        """Грубый парсер табличных строк. Не падает на странных строках."""
        if not text:
            return []
        lines = text.splitlines()
        items = []

        for raw in lines:
            line = raw.strip()
            if not line:
                continue
            if line.lower().startswith(('тип затрат', 'материальные', 'итого')):
                continue

            parts = line.split()
            if len(parts) < 3:
                continue

            try:
                # Предположим, что последний числовой токен — цена/сумма.
                # Попробуем сначала как цену.
                price = None
                # и попробуем найти количество формата "... 1,000 gab"
                quantity = 1.0
                quantity_str = None

                # Найдём единицы ('gab','m' и т.п.), возьмём число перед ними как количество
                for i, p in enumerate(parts):
                    pl = p.lower()
                    if pl in ('gab', 'm', 'pcs', 'шт', 'ks'):
                        if i > 0:
                            q_str = parts[i - 1].replace('\xa0','').replace(' ', '').replace(',', '.')
                            try:
                                quantity = float(q_str)
                                quantity_str = f'{parts[i - 1]} {parts[i]}'
                            except ValueError:
                                pass
                        break

                # Цена: возьмём последний токен, который парсится как float
                for p in reversed(parts):
                    try:
                        price = float(p.replace('\xa0','').replace(' ', '').replace(',', '.'))
                        break
                    except ValueError:
                        continue

                # Имя — всё до первой числовой «стены»
                name_parts = []
                for p in parts:
                    test = p.replace('.', '').replace(',', '')
                    if test.isdigit():
                        break
                    name_parts.append(p)
                name = ' '.join(name_parts).strip()
                if not name:
                    # fallback — отрежем последний числовой хвост
                    name = ' '.join(parts[:-1]).strip()

                if price is not None and name:
                    items.append({
                        'name': name,
                        'quantity': quantity,
                        'quantity_str': quantity_str or '1 gab',
                        'price': price,
                        'sum': quantity * price
                    })
            except Exception:
                # не шумим в логах на каждом косом ряду
                continue

        return items

    def extract_totals(self, text: str) -> dict:
        """Итоги (Итого, материальные, оплата труда). Кейсы разного регистра учтены."""
        totals = {}
        if not text:
            return totals

        patterns = {
            'total': r'Итого[,:\s]*EUR[:\s]*([0-9\s]+[,\.]\d+)',
            'materials': r'материальные[,:\s]*([0-9\s]+[,\.]\d+)',
            'labor': r'оплата труда[,:\s]*([0-9\s]+[,\.]\d+)',
        }
        for key, pat in patterns.items():
            m = re.search(pat, text, flags=re.IGNORECASE)
            if m:
                totals[key] = float(m.group(1).replace('\xa0','').replace(' ', '').replace(',', '.'))
        return totals

    def parse_pdf(self, pdf_path: str):
        """Читает все страницы, не падает на None."""
        try:
            with pdfplumber.open(pdf_path) as pdf:
                full_text_parts = []
                for page in pdf.pages:
                    t = page.extract_text()  # может быть None
                    if t:
                        full_text_parts.append(t)
                full_text = '\n'.join(full_text_parts)

            header_info = self.extract_header_info(full_text)
            table_data = self.parse_table_data(full_text)
            totals = self.extract_totals(full_text)

            return {
                'header': header_info,
                'items': table_data,
                'totals': totals,
                'raw_text': full_text
            }
        except Exception as e:
            logger.error(f"Ошибка при парсинге {pdf_path}: {e}")
            return None


class PDFComparator:
    """Сравнение двух калькуляций."""
    def __init__(self):
        self.parser = PDFParser()

    def compare_files(self, old_file: str, new_file: str):
        old_data = self.parser.parse_pdf(old_file)
        new_data = self.parser.parse_pdf(new_file)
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
        all_names = sorted(set(old_dict) | set(new_dict))

        compared = []
        for name in all_names:
            o = old_dict.get(name, {})
            n = new_dict.get(name, {})
            old_price = o.get('price', 0.0)
            new_price = n.get('price', 0.0)
            old_sum = o.get('sum', 0.0)
            new_sum = n.get('sum', 0.0)
            qty = o.get('quantity_str') or n.get('quantity_str') or ''

            compared.append({
                'name': name,
                'quantity': qty,
                'old_price': float(old_price),
                'new_price': float(new_price),
                'old_sum': float(old_sum),
                'new_sum': float(new_sum),
                'price_diff': float(new_price - old_price),
                'sum_diff': float(new_sum - old_sum),
            })
        return compared

    @staticmethod
    def compare_totals(old_totals, new_totals):
        keys = set(old_totals) | set(new_totals)
        out = {}
        for k in keys:
            o = float(old_totals.get(k, 0.0))
            n = float(new_totals.get(k, 0.0))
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
                price_old = item.get('old_price', 0.0)
                price_new = item.get('new_price', 0.0)
                sum_old = item.get('old_sum', 0.0)
                sum_new = item.get('new_sum', 0.0)
                diff = item.get('sum_diff', 0.0)

                # Не обрезаем кириллицу — ReportLab сам переносит; для узких колонок всё равно будет wrap
                items_data.append([
                    name,
                    qty,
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
    """Мониторинг директории с PDF и автосравнение двух последних файлов."""
    def __init__(self, watch_directory: str, output_directory: str):
        self.watch_directory = watch_directory
        self.output_directory = output_directory
        self.comparator = PDFComparator()
        self.report_generator = PDFReportGenerator()
        self.processed_files = set()

    def on_created(self, event):
        try:
            if event.is_directory:
                return
            path = event.src_path
            if not isinstance(path, str):
                return
            if path.lower().endswith('.pdf'):
                logger.info(f"Обнаружен новый PDF: {path}")
                # дождёмся закрытия файла писателем
                time.sleep(1.5)
                self.process_new_file(path)
        except Exception as e:
            logger.error(f"Ошибка в обработчике on_created: {e}")

    def process_new_file(self, file_path: str):
        if file_path in self.processed_files:
            return
        self.processed_files.add(file_path)

        pdf_files = [
            os.path.join(self.watch_directory, f)
            for f in os.listdir(self.watch_directory)
            if f.lower().endswith('.pdf')
        ]
        if len(pdf_files) < 2:
            logger.warning("Недостаточно файлов для сравнения (нужно ≥ 2).")
            return

        pdf_files.sort(key=lambda p: os.path.getctime(p))
        old_file, new_file = pdf_files[-2], pdf_files[-1]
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
