"""
Главный модуль форматирования документов по СТО 7.5.04–2019.
Выполняет полный цикл приведения неформатированного DOCX к стандарту:
1. Настройка геометрии страниц А4 (поля 25/15/20/20) и нижнего колонтитула на 12 pt
2. Модификация стандартных встроенных стилей Word (Normal, Heading 1..3, Footer)
3. Зональный анализ и ВАЛИДАЦИЯ исходного документа до мутаций
4. Форматирование таблиц (полная сетка + двойная линия под шапкой по п. 7.6.6 + заглавные буквы шапки без точек по п. 7.6.8)
5. Удаление паразитных пустых абзацев
6. Позиционирование формул (как текстовых, так и OMML) с номером у правого края через табуляцию (п. 7.5.1, 7.5.2)
7. Оформление всех строк пояснений к формуле со слова 'где' без отступа и без двоеточия (п. 7.5.5)
8. Выделение латиницы курсивом (п. 7.1.5) с авто-детекцией аббревиатур, защитой индексов и гиперссылок
"""
import os
import sys
import re
import copy
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.style import WD_STYLE_TYPE
from docx.shared import Mm, Pt, RGBColor

try:
    from . import config as cfg
    from .xml_helpers import (
        set_run_fonts,
        add_page_number_to_footer,
        suppress_hyphens,
        add_right_tab_stop,
        set_table_borders_and_styling,
        set_table_width,
        remove_paragraph,
        has_drawing,
        has_omath,
        safe_xpath,
        clear_paragraph_borders,
        clear_style_borders,
        set_style_outline_level,
        enable_update_fields_on_open
    )
    from .classifier import analyze_document_zones, DocumentZone, ParagraphType
    from .typography import process_paragraph_typography, apply_latin_italics
    from .validator import validate_document
except ImportError:
    from sto import config as cfg
    from sto.xml_helpers import (
        set_run_fonts,
        add_page_number_to_footer,
        suppress_hyphens,
        add_right_tab_stop,
        set_table_borders_and_styling,
        set_table_width,
        remove_paragraph,
        has_drawing,
        has_omath,
        safe_xpath,
        clear_paragraph_borders,
        clear_style_borders,
        set_style_outline_level,
        enable_update_fields_on_open
    )
    from sto.classifier import analyze_document_zones, DocumentZone, ParagraphType
    from sto.typography import process_paragraph_typography, apply_latin_italics
    from sto.validator import validate_document


STYLE_ALIASES = {
    'Normal': ['Normal', 'Обычный', 'normal'],
    'Heading 1': ['Heading 1', 'Заголовок 1', 'heading 1', 'heading1', 'Heading1'],
    'Heading 2': ['Heading 2', 'Заголовок 2', 'heading 2', 'heading2', 'Heading2'],
    'Heading 3': ['Heading 3', 'Заголовок 3', 'heading 3', 'heading3', 'Heading3'],
    'Footer': ['Footer', 'Нижний колонтитул', 'footer'],
    'Header': ['Header', 'Верхний колонтитул', 'header'],
}


def get_or_create_style(doc: Document, style_name: str, style_type=WD_STYLE_TYPE.PARAGRAPH):
    """
    Получает стиль из документа или создает его, поддерживая локализованные имена
    (например, 'Heading 1' и 'Заголовок 1'), и задает корректный w:outlineLvl.
    """
    styles = doc.styles
    aliases = STYLE_ALIASES.get(style_name, [style_name])

    # 1. Поиск по прямому имени или алиасам
    for alias in aliases:
        try:
            return styles[alias]
        except KeyError:
            pass

    # 2. Нечувствительный к регистру поиск по всем стилям документа
    target_names = {a.lower() for a in aliases}
    for s in styles:
        s_name = (getattr(s, 'name', '') or '').lower()
        s_id = (getattr(s, 'style_id', '') or '').lower()
        if s_name in target_names or s_id in target_names:
            return s

    # 3. Если не найден, создаем новый стиль
    try:
        new_style = styles.add_style(style_name, style_type)
        return new_style
    except Exception:
        try:
            return styles[style_name]
        except Exception:
            return styles['Normal']


def configure_document_styles(doc: Document):
    """
    Настраивает стандартные встроенные стили Word (Normal, Heading 1..3, Footer),
    чтобы автоматически работали Оглавление (TOC), Навигация и нумерация страниц.
    Прописывает w:outlineLvl и очищает любые артефактные границы стилей (w:pBdr).
    """
    # Включаем автоматическое обновление полей при открытии
    enable_update_fields_on_open(doc)

    # 1. Основной стиль Normal (гарнитура Liberation Serif по умолчанию)
    style_normal = get_or_create_style(doc, 'Normal')
    clear_style_borders(style_normal)
    style_normal.font.name = cfg.PRIMARY_FONT
    style_normal.font.size = Pt(cfg.FONT_SIZE_MAIN)
    style_normal.font.color.rgb = RGBColor(0, 0, 0)
    pf_norm = style_normal.paragraph_format
    pf_norm.line_spacing = 1.0
    pf_norm.space_before = Pt(0)
    pf_norm.space_after = Pt(0)
    pf_norm.first_line_indent = Mm(cfg.FIRST_LINE_INDENT_MM)
    pf_norm.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

    # 2. Стиль Footer (строго 12 pt Liberation Serif)
    s_footer = get_or_create_style(doc, 'Footer')
    clear_style_borders(s_footer)
    s_footer.font.name = cfg.PRIMARY_FONT
    s_footer.font.size = Pt(cfg.FONT_SIZE_FOOTER)
    s_footer.font.color.rgb = RGBColor(0, 0, 0)

    s_header = get_or_create_style(doc, 'Header')
    clear_style_borders(s_header)
    s_header.font.name = cfg.PRIMARY_FONT
    s_header.font.size = Pt(cfg.FONT_SIZE_FOOTER)
    s_header.font.color.rgb = RGBColor(0, 0, 0)

    # 3. Heading 1 (Разделы / Главы, п. 7.4.4, 7.4.6, outlineLvl=0)
    s_h1 = get_or_create_style(doc, 'Heading 1')
    clear_style_borders(s_h1)
    set_style_outline_level(s_h1, 0)
    s_h1.font.name = cfg.PRIMARY_FONT
    s_h1.font.size = Pt(cfg.FONT_SIZE_MAIN)
    s_h1.font.bold = True
    s_h1.font.color.rgb = RGBColor(0, 0, 0)
    pf1 = s_h1.paragraph_format
    pf1.line_spacing = 1.0
    pf1.space_before = Pt(24)  # 2 интервала перед
    pf1.space_after = Pt(12)   # 1 интервал после
    pf1.first_line_indent = Mm(cfg.FIRST_LINE_INDENT_MM)
    pf1.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    pf1.keep_with_next = True
    pf1.page_break_before = True

    # 4. Heading 2 (Подразделы, п. 7.4.7, 7.4.9, outlineLvl=1)
    s_h2 = get_or_create_style(doc, 'Heading 2')
    clear_style_borders(s_h2)
    set_style_outline_level(s_h2, 1)
    s_h2.font.name = cfg.PRIMARY_FONT
    s_h2.font.size = Pt(cfg.FONT_SIZE_MAIN)
    s_h2.font.bold = True
    s_h2.font.color.rgb = RGBColor(0, 0, 0)
    pf2 = s_h2.paragraph_format
    pf2.line_spacing = 1.0
    pf2.space_before = Pt(12)  # 1 интервал перед
    pf2.space_after = Pt(12)   # 1 интервал после
    pf2.first_line_indent = Mm(cfg.FIRST_LINE_INDENT_MM)
    pf2.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    pf2.keep_with_next = True

    # 5. Heading 3 (Пункты, п. 6.1: обычное начертание 14 pt, НЕ ЖИРНЫЙ, outlineLvl=2)
    s_h3 = get_or_create_style(doc, 'Heading 3')
    clear_style_borders(s_h3)
    set_style_outline_level(s_h3, 2)
    s_h3.font.name = cfg.PRIMARY_FONT
    s_h3.font.size = Pt(cfg.FONT_SIZE_MAIN)
    s_h3.font.bold = False
    s_h3.font.color.rgb = RGBColor(0, 0, 0)
    pf3 = s_h3.paragraph_format
    pf3.line_spacing = 1.0
    pf3.space_before = Pt(0)
    pf3.space_after = Pt(0)
    pf3.first_line_indent = Mm(cfg.FIRST_LINE_INDENT_MM)
    pf3.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    pf3.keep_with_next = True


def setup_page_geometry_and_footers(doc: Document):
    """
    Устанавливает размеры листа A4, поля по СТО (25/15/20/20 мм)
    и нижний колонтитул со сквозным номером страницы 12 pt (скрыт на 1-й странице).
    """
    for section in doc.sections:
        section.page_width = Mm(cfg.PAGE_WIDTH_MM)
        section.page_height = Mm(cfg.PAGE_HEIGHT_MM)
        section.left_margin = Mm(cfg.MARGIN_LEFT_MM)
        section.right_margin = Mm(cfg.MARGIN_RIGHT_MM)
        section.top_margin = Mm(cfg.MARGIN_TOP_MM)
        section.bottom_margin = Mm(cfg.MARGIN_BOTTOM_MM)

        # Титульный лист входит в нумерацию, но номер на нем не ставится (п. 7.2.2)
        section.different_first_page_header_footer = True
        section.footer_distance = Mm(12.0)

        # Обычный колонтитул (со 2-й страницы) - строго 12 pt Liberation Serif
        add_page_number_to_footer(section.footer, cfg.PRIMARY_FONT, cfg.FONT_SIZE_FOOTER)

        # Колонтитул первой страницы чист
        first_footer = section.first_page_footer
        if first_footer.paragraphs:
            first_footer.paragraphs[0].text = ""


def format_tables(doc: Document, shrink_tables: bool = False, keep_table_header_bold: bool = False):
    """
    Приводит все таблицы в документе к требованиям п. 7.6 СТО и Рисунка 1:
    - Удаляет пустые разделительные таблицы
    - Замкнутая контурная рамка + внутренняя сетка + двойная линия под шапкой (п. 7.6.6)
    - Заголовки граф без точек на конце и с прописной буквы (п. 7.6.8)
    - Ширина 170 мм
    - Кегль: 12 пт (по умолчанию) или 10 пт при shrink_tables / количестве столбцов >= 6
    - Строгий контроль жирного начертания (по умолчанию без bold)
    - w:cantSplit и w:tblHeader
    """
    tables_to_remove = []
    for table in doc.tables:
        try:
            # 1. Проверяем, не является ли таблица пустой / разделителем
            all_cells_text = "".join(cell.text.strip() for row in table.rows for cell in row.cells)
            if not all_cells_text:
                tables_to_remove.append(table)
                continue

            table.alignment = WD_TABLE_ALIGNMENT.CENTER
            set_table_width(table, cfg.CONTENT_WIDTH_MM)
            set_table_borders_and_styling(table)

            num_cols = len(table.columns) if table.columns else (len(table.rows[0].cells) if table.rows else 0)
            cell_size = cfg.FONT_SIZE_TABLE_MIN if (shrink_tables or num_cols >= 6) else cfg.FONT_SIZE_TABLE_CONTENT

            for row_idx, row in enumerate(table.rows):
                is_header = (row_idx == 0)
                for cell in row.cells:
                    for p in cell.paragraphs:
                        clear_paragraph_borders(p)
                        p.paragraph_format.line_spacing = 1.0
                        p.paragraph_format.space_before = Pt(0)
                        p.paragraph_format.space_after = Pt(0)
                        p.paragraph_format.first_line_indent = Mm(0)

                        if is_header:
                            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                            # Очистка точки в конце и обеспечение первой заглавной буквы (п. 7.6.8 СТО)
                            c_text = p.text.strip().rstrip('.')
                            if c_text:
                                p.text = c_text[0].upper() + c_text[1:]

                        cell_bold = True if (is_header and keep_table_header_bold) else False
                        for run in p.runs:
                            set_run_fonts(
                                run,
                                font_name=cfg.PRIMARY_FONT,
                                size_pt=cell_size,
                                bold=cell_bold,
                                color_hex='000000'
                            )
        except Exception as t_err:
            print(f"[!] Предупреждение при форматировании таблицы: {t_err}")

    for t in tables_to_remove:
        try:
            t_elm = t._element
            if t_elm.getparent() is not None:
                t_elm.getparent().remove(t_elm)
        except Exception:
            pass


def format_paragraphs(doc: Document, classified_items: list):
    """
    Применяет зональное форматирование ко всем абзацам документа,
    удаляя паразитные пустые строки с защитой нумерации списков в Word.
    """
    for idx, (p, zone, p_type, meta) in enumerate(classified_items):
        try:
            # Очистка артефактных границ абзацев (w:pBdr)
            clear_paragraph_borders(p)

            # УДАЛЕНИЕ ПУСТЫХ АБЗАЦЕВ (кроме зоны титульного листа)
            if p_type == ParagraphType.EMPTY and zone != DocumentZone.TITLE_ASSIGNMENT:
                is_list_p = bool(safe_xpath(p, './/w:numPr'))
                prev_is_list = (idx > 0 and bool(safe_xpath(classified_items[idx - 1][0], './/w:numPr')))
                next_is_list = (idx + 1 < len(classified_items) and bool(safe_xpath(classified_items[idx + 1][0], './/w:numPr')))

                if is_list_p or (prev_is_list and next_is_list):
                    # Схлопываем параграф в нулевой интервал для защиты списка Word
                    p.paragraph_format.space_before = Pt(0)
                    p.paragraph_format.space_after = Pt(0)
                    p.paragraph_format.line_spacing = Pt(0.1)
                    for r in p.runs:
                        r.text = ""
                else:
                    remove_paragraph(p)
                continue

            # Рисунок с подписью в одном абзаце (Shift+Enter)
            if p_type == ParagraphType.DRAWING_WITH_CAPTION:
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                p.paragraph_format.first_line_indent = Mm(0)
                p.paragraph_format.space_before = Pt(12)
                p.paragraph_format.space_after = Pt(12)
                for run in p.runs:
                    if not safe_xpath(run, './/w:drawing | .//w:pict') and run.text:
                        m_c = re.search(r'^(?:Рисунок|Рис\.)\s*([\d\.]+|[А-ЯA-Z]\.\d+)\s*[-—–\.:]?\s*(.*)$', run.text.strip(), flags=re.IGNORECASE)
                        if m_c:
                            c_num = m_c.group(1)
                            c_title = m_c.group(2).strip().rstrip('.')
                            c_title = re.sub(r'^(?:(?:Рисунок|Рис\.)\s*(?:\d+(?:\.\d+)?|[А-ЯA-Z]\.\d+)?\s*[-—–\.:]?\s*)+', '', c_title, flags=re.IGNORECASE).strip()
                            run.text = f"Рисунок {c_num} – {c_title}"
                    set_run_fonts(run, font_name=cfg.PRIMARY_FONT, size_pt=cfg.FONT_SIZE_FIGURE_TITLE, bold=False)
                continue

            # Рисунки (абзацы только с изображением)
            if has_drawing(p):
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                p.paragraph_format.first_line_indent = Mm(0)
                p.paragraph_format.space_before = Pt(12)
                p.paragraph_format.space_after = Pt(6)
                continue

            # ЗОНА 1: ТИТУЛЬНЫЙ ЛИСТ И ЗАДАНИЕ
            if zone == DocumentZone.TITLE_ASSIGNMENT:
                for run in p.runs:
                    cur_size = run.font.size.pt if (run.font and run.font.size) else cfg.FONT_SIZE_MAIN
                    cur_bold = run.font.bold if run.font else None
                    set_run_fonts(run, font_name=cfg.PRIMARY_FONT, size_pt=cur_size, bold=cur_bold)
                continue

            # ЛИСТИНГИ КОДА (п. 2.1: 10 пт Consolas, 0 отступ)
            if p_type == ParagraphType.CODE_BLOCK:
                p.paragraph_format.first_line_indent = Mm(0)
                p.paragraph_format.line_spacing = 1.0
                p.paragraph_format.space_before = Pt(2)
                p.paragraph_format.space_after = Pt(2)
                p.alignment = WD_ALIGN_PARAGRAPH.LEFT
                for run in p.runs:
                    set_run_fonts(run, font_name='Consolas', size_pt=10.0, bold=False, italic=False)
                continue

            # СТРУКТУРНЫЕ ЗАГОЛОВКИ (ВВЕДЕНИЕ, ЗАКЛЮЧЕНИЕ, АННОТАЦИЯ...)
            if p_type == ParagraphType.STRUCTURAL_HEADING:
                clean_text = meta.get('title', p.text.strip()).upper()
                p.text = clean_text
                p.style = get_or_create_style(doc, 'Heading 1')
                suppress_hyphens(p)
                p.paragraph_format.line_spacing = 1.0
                p.paragraph_format.space_before = Pt(24)
                p.paragraph_format.space_after = Pt(12)
                p.paragraph_format.keep_with_next = True
                p.paragraph_format.page_break_before = True

                if clean_text in ('АННОТАЦИЯ', 'ABSTRACT'):
                    # СТО п. 6.3: АННОТАЦИЯ строго по центру, без абзацного отступа
                    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    p.paragraph_format.first_line_indent = Mm(0)
                else:
                    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
                    p.paragraph_format.first_line_indent = Mm(cfg.FIRST_LINE_INDENT_MM)

                for run in p.runs:
                    set_run_fonts(run, font_name=cfg.PRIMARY_FONT, size_pt=cfg.FONT_SIZE_MAIN, bold=True)
                continue

            # ЗАГОЛОВОК 1 УРОВНЯ (1 НАИМЕНОВАНИЕ)
            if p_type == ParagraphType.HEADING_1:
                clean_text = meta.get('clean_title', p.text.strip()).upper()
                p.text = clean_text
                p.style = get_or_create_style(doc, 'Heading 1')
                suppress_hyphens(p)
                p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
                p.paragraph_format.first_line_indent = Mm(cfg.FIRST_LINE_INDENT_MM)
                p.paragraph_format.space_before = Pt(24)
                p.paragraph_format.space_after = Pt(12)
                p.paragraph_format.keep_with_next = True
                p.paragraph_format.page_break_before = True
                for run in p.runs:
                    set_run_fonts(run, font_name=cfg.PRIMARY_FONT, size_pt=cfg.FONT_SIZE_MAIN, bold=True)
                continue

            # ЗАГОЛОВОК 2 УРОВНЯ (1.1 Наименование или А.1)
            if p_type == ParagraphType.HEADING_2:
                clean_text = meta.get('clean_title', p.text.strip())
                p.text = clean_text
                p.style = get_or_create_style(doc, 'Heading 2')
                suppress_hyphens(p)
                p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
                p.paragraph_format.first_line_indent = Mm(cfg.FIRST_LINE_INDENT_MM)
                p.paragraph_format.space_before = Pt(12)
                p.paragraph_format.space_after = Pt(12)
                p.paragraph_format.keep_with_next = True
                for run in p.runs:
                    set_run_fonts(run, font_name=cfg.PRIMARY_FONT, size_pt=cfg.FONT_SIZE_MAIN, bold=True)
                continue

            # ЗАГОЛОВОК 3 УРОВНЯ (1.1.1 Наименование или А.1.1, п. 6.1: обычное начертание, НЕ ЖИРНЫЙ)
            if p_type == ParagraphType.HEADING_3:
                clean_text = meta.get('clean_title', p.text.strip())
                p.text = clean_text
                p.style = get_or_create_style(doc, 'Heading 3')
                suppress_hyphens(p)
                p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
                p.paragraph_format.first_line_indent = Mm(cfg.FIRST_LINE_INDENT_MM)
                p.paragraph_format.space_before = Pt(0)
                p.paragraph_format.space_after = Pt(0)
                p.paragraph_format.keep_with_next = True
                for run in p.runs:
                    set_run_fonts(run, font_name=cfg.PRIMARY_FONT, size_pt=cfg.FONT_SIZE_MAIN, bold=False)
                continue

            # ПРИЛОЖЕНИЕ (п. 7.10.2, 7.10.3)
            if p_type == ParagraphType.APPENDIX_HEADING:
                letter = meta.get('letter', 'А')
                app_text = f"ПРИЛОЖЕНИЕ {letter}"
                if meta.get('title'):
                    app_text += f"\n{meta['title']}"
                p.text = app_text
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                p.paragraph_format.first_line_indent = Mm(0)
                p.paragraph_format.space_before = Pt(24)
                p.paragraph_format.space_after = Pt(12)
                p.paragraph_format.page_break_before = True
                p.paragraph_format.keep_with_next = True
                for run in p.runs:
                    set_run_fonts(run, font_name=cfg.PRIMARY_FONT, size_pt=cfg.FONT_SIZE_MAIN, bold=True)
                continue

            # ПОДПИСЬ ТАБЛИЦЫ (п. 1.4, 7.6.3: 12 pt, 0 cm отступ, 0 pt до/после, по ширине, keep_with_next=True, bold=False)
            if p_type == ParagraphType.TABLE_CAPTION:
                prefix = meta.get('prefix', 'Таблица')
                title = meta.get('title', '').strip().rstrip('.')
                # Очистка title от дублирования префиксов (Таблица 1.1 - Таблица 1.1 Название)
                title = re.sub(r'^(?:Таблица\s*(?:\d+(?:\.\d+)?|[А-ЯA-Z]\.\d+)?\s*[-—–\.:]?\s*)+', '', title, flags=re.IGNORECASE).strip()
                p.text = f"{prefix} – {title}"
                p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
                p.paragraph_format.first_line_indent = Mm(0)
                p.paragraph_format.line_spacing = 1.0
                p.paragraph_format.space_before = Pt(0)
                p.paragraph_format.space_after = Pt(0)
                p.paragraph_format.keep_with_next = True

                # Обеспечиваем отступ от предшествующего текста (14 пт по СТО)
                if idx > 0:
                    prev_p = classified_items[idx - 1][0]
                    prev_type = classified_items[idx - 1][2]
                    if prev_type not in (
                        ParagraphType.TABLE_CAPTION,
                        ParagraphType.HEADING_1,
                        ParagraphType.HEADING_2,
                        ParagraphType.HEADING_3,
                        ParagraphType.STRUCTURAL_HEADING,
                        ParagraphType.APPENDIX_HEADING
                    ):
                        prev_p.paragraph_format.space_after = Pt(14)

                for run in p.runs:
                    set_run_fonts(run, font_name=cfg.PRIMARY_FONT, size_pt=cfg.FONT_SIZE_TABLE_TITLE, bold=False)
                continue

            # ПОДПИСЬ РИСУНКА (п. 7.7.3: по центру, 12 пт, без точки, не жирный)
            if p_type == ParagraphType.FIGURE_CAPTION:
                number = meta.get('number', '1')
                title = meta.get('title', '').strip().rstrip('.')
                # Очистка title от дублирования префиксов (Рисунок 1 – Рисунок 1 – Название)
                title = re.sub(r'^(?:(?:Рисунок|Рис\.)\s*(?:\d+(?:\.\d+)?|[А-ЯA-Z]\.\d+)?\s*[-—–\.:]?\s*)+', '', title, flags=re.IGNORECASE).strip()
                p.text = f"Рисунок {number} – {title}"
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                p.paragraph_format.first_line_indent = Mm(0)
                p.paragraph_format.line_spacing = 1.0
                p.paragraph_format.space_before = Pt(6)
                p.paragraph_format.space_after = Pt(12)
                for run in p.runs:
                    set_run_fonts(run, font_name=cfg.PRIMARY_FONT, size_pt=cfg.FONT_SIZE_FIGURE_TITLE, bold=False)
                continue

            # ФОРМУЛА (п. 7.5.1, 7.5.2)
            # Формула с абзацного отступа, номер строго у правого поля через знак табуляции (\t)
            if p_type == ParagraphType.FORMULA:
                if not has_omath(p):
                    # Текстовая формула: ищем номер в скобках в конце и заменяем пробелы на \t
                    m_num = re.search(r'\s*(\((?:\d+(?:\.\d+)?|[А-ЯA-Z]\.\d+)\))\s*$', p.text)
                    if m_num:
                        num_str = m_num.group(1)
                        body_text = p.text[:m_num.start()].rstrip()
                        p.text = f"{body_text}\t{num_str}"
                elif p.runs:
                    # Если формула набрана в OMML, а в последнем run указан её номер через пробелы
                    last_run = p.runs[-1]
                    if last_run.text and re.search(r'\(\s*(?:\d+(?:\.\d+)?|[А-Я]\.\d+)\s*\)\s*$', last_run.text):
                        last_run.text = re.sub(
                            r'\s*(\(\s*(?:\d+(?:\.\d+)?|[А-Я]\.\d+)\s*\))\s*$',
                            r'\t\1',
                            last_run.text
                        )

                p.paragraph_format.first_line_indent = Mm(cfg.FIRST_LINE_INDENT_MM)
                p.paragraph_format.line_spacing = 1.0
                p.paragraph_format.space_before = Pt(12)
                p.paragraph_format.space_after = Pt(12)
                p.alignment = WD_ALIGN_PARAGRAPH.LEFT
                add_right_tab_stop(p, cfg.CONTENT_WIDTH_MM)

                for run in p.runs:
                    set_run_fonts(run, font_name=cfg.PRIMARY_FONT, size_pt=cfg.FONT_SIZE_MAIN, bold=False)
                continue

            # ПОЯСНЕНИЕ К ФОРМУЛЕ (п. 7.5.5: со слова 'где' без отступа и без двоеточия)
            if p_type == ParagraphType.FORMULA_EXPLANATION:
                p.paragraph_format.line_spacing = 1.0
                p.paragraph_format.space_before = Pt(0)
                p.paragraph_format.space_after = Pt(0)
                p.paragraph_format.first_line_indent = Mm(0)
                p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

                for run in p.runs:
                    if run.text:
                        # Удаление запрещенного двоеточия после 'где:' (п. 7.5.5 СТО)
                        run.text = re.sub(r'^(где)\s*:\s*', r'\1 ', run.text, flags=re.IGNORECASE)
                    set_run_fonts(run, font_name=cfg.PRIMARY_FONT, size_pt=cfg.FONT_SIZE_MAIN, bold=False)
                continue

            # ЗОНА СОКРАЩЕНИЙ (п. 7.3.3: столбец без отступа слева)
            if zone == DocumentZone.TOC_ABBR and (' – ' in p.text or ' - ' in p.text):
                p.paragraph_format.first_line_indent = Mm(0)
                p.paragraph_format.line_spacing = 1.0
                p.paragraph_format.space_before = Pt(0)
                p.paragraph_format.space_after = Pt(0)
                p.alignment = WD_ALIGN_PARAGRAPH.LEFT
                for run in p.runs:
                    set_run_fonts(run, font_name=cfg.PRIMARY_FONT, size_pt=cfg.FONT_SIZE_MAIN, bold=False)
                continue

            # ЗОНА ЛИТЕРАТУРЫ (п. 7.9.2: абзацный отступ 1.25 см)
            if zone == DocumentZone.REFERENCES:
                process_paragraph_typography(p, is_code=False, is_references=True)
                p.paragraph_format.line_spacing = 1.0
                p.paragraph_format.space_before = Pt(0)
                p.paragraph_format.space_after = Pt(0)
                if safe_xpath(p, './/w:numPr'):
                    p.paragraph_format.left_indent = Mm(0)
                p.paragraph_format.first_line_indent = Mm(cfg.FIRST_LINE_INDENT_MM)
                p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

                for run in p.runs:
                    set_run_fonts(run, font_name=cfg.PRIMARY_FONT, size_pt=cfg.FONT_SIZE_MAIN, bold=False)
                continue

            # СТАНДАРТНЫЙ ТЕКСТ (в зоне BODY и APPENDIX)
            # СТО п. 6.1: строгий запрет полужирного начертания в основном тексте
            process_paragraph_typography(p, is_code=False)
            p.paragraph_format.line_spacing = 1.0
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.first_line_indent = Mm(cfg.FIRST_LINE_INDENT_MM)
            p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

            for run in p.runs:
                set_run_fonts(run, font_name=cfg.PRIMARY_FONT, size_pt=cfg.FONT_SIZE_MAIN, bold=False)

            # Выделение латиницы курсивом (вызывается последним, с защитой гиперссылок и индексов)
            apply_latin_italics(p)

        except Exception as err:
            print(f"[!] Предупреждение: абзац {idx} пропущен из-за ошибки: {err}")


def replace_title_page(doc: Document, template_type: str):
    """
    Заменяет титульный лист в doc на эталонный из папки templates/ по типу работы.
    """
    base_dir = getattr(sys, '_MEIPASS', os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
    template_path = os.path.join(base_dir, "templates", f"{template_type}_title.docx")
    if not os.path.exists(template_path):
        exe_dir = os.path.dirname(sys.executable)
        alt_path = os.path.join(exe_dir, "templates", f"{template_type}_title.docx")
        if os.path.exists(alt_path):
            template_path = alt_path
    if not os.path.exists(template_path):
        try:
            from .templates_generator import build_title_page_doc, TITLE_DEFINITIONS
            if template_type in TITLE_DEFINITIONS:
                os.makedirs(os.path.dirname(template_path), exist_ok=True)
                t_doc = build_title_page_doc(template_type, TITLE_DEFINITIONS[template_type])
                t_doc.save(template_path)
        except Exception:
            pass

    if not os.path.exists(template_path):
        return

    tpl_doc = Document(template_path)
    if not tpl_doc.paragraphs:
        return

    # Находим индекс первого структурного элемента основного текста
    body_idx = 0
    for i, p in enumerate(doc.paragraphs):
        text = p.text.strip().upper()
        if any(h in text for h in ['ВВЕДЕНИЕ', 'СОДЕРЖАНИЕ', 'ОГЛАВЛЕНИЕ', 'АННОТАЦИЯ', 'ABSTRACT']) or \
           re.match(r'^(?:Глава\s*)?[1-9]\.?\s+[А-ЯЁ]', text):
            body_idx = i
            break

    if body_idx == 0:
        body_idx = min(12, len(doc.paragraphs))

    target_anchor = doc.paragraphs[0]._element if doc.paragraphs else None

    # Вставляем параграфы шаблона перед target_anchor
    for tpl_p in tpl_doc.paragraphs:
        new_p_elm = copy.deepcopy(tpl_p._element)
        if target_anchor is not None:
            target_anchor.addprevious(new_p_elm)
        else:
            doc._body._element.append(new_p_elm)

    # Удаляем старые параграфы титульного листа
    old_paragraphs = doc.paragraphs[len(tpl_doc.paragraphs):len(tpl_doc.paragraphs) + body_idx]
    for old_p in old_paragraphs:
        remove_paragraph(old_p)

    # Убеждаемся, что первый абзац после титульного листа начинается с новой страницы
    if len(doc.paragraphs) > len(tpl_doc.paragraphs):
        doc.paragraphs[len(tpl_doc.paragraphs)].paragraph_format.page_break_before = True


def update_document_via_word_com(docx_path: str) -> bool:
    """
    Открывает документ в фоновом режиме через MS Word COM на Windows,
    обновляет оглавление (TOC) и все поля (нумерацию страниц, сноски, ссылки),
    настраивает многостраничные таблицы (повтор шапки и запрет разрыва строк) и сохраняет документ.
    """
    import platform
    if platform.system() != 'Windows':
        return False

    try:
        import win32com.client as win32
        import pythoncom
        pythoncom.CoInitialize()
        word = win32.Dispatch('Word.Application')
        word.Visible = False
        word.DisplayAlerts = False
        abs_path = os.path.abspath(docx_path)
        doc_com = word.Documents.Open(abs_path)

        # 1. Обновление полей и оглавления
        doc_com.Fields.Update()
        for toc in doc_com.TablesOfContents:
            toc.Update()

        # 2. Многостраничные таблицы (СТО п. 7.6.4: повторение шапки на каждой странице)
        for tbl in doc_com.Tables:
            try:
                tbl.Rows(1).HeadingFormat = -1
                tbl.Rows.AllowBreakAcrossPages = 0
            except Exception:
                pass

        doc_com.Save()
        doc_com.Close()
        word.Quit()
        pythoncom.CoUninitialize()
        return True
    except Exception:
        try:
            word.Quit()
            pythoncom.CoUninitialize()
        except Exception:
            pass
        return False


def process_docx_document(
    input_path: str,
    output_path: str,
    work_type: str = None,
    update_word: bool = True,
    shrink_tables: bool = False,
    keep_table_header_bold: bool = False,
    replace_title: str = None
) -> object:
    """
    Основная точка входа: выполняет валидацию ДО мутаций и форматирует документ.
    - work_type: тип работы по Таблице 5.1 СТО (bachelor, master, kp, kr, report, referat, esse)
    - update_word: автоматическое обновление полей и TOC через Word COM
    - shrink_tables: сжатие шрифта таблиц до 10 пт
    - keep_table_header_bold: сохранение полужирного начертания шапки таблицы
    - replace_title: замена титульного листа на эталонный шаблон
    """
    doc = Document(input_path)

    # 1. Замена титульного листа на эталонный (при запросе)
    if replace_title:
        replace_title_page(doc, replace_title)

    # 2. Настройка геометрии полей и нижнего колонтитула (12 pt)
    setup_page_geometry_and_footers(doc)

    # 3. Настройка встроенных стилей Word (Liberation Serif)
    configure_document_styles(doc)

    # 4. Анализ структуры и зон документа
    classified_items = analyze_document_zones(doc)

    # 5. Валидация ИСХОДНОГО состояния документа (до того, как formatter перезаписал p.text!)
    report = validate_document(doc, classified_items, work_type=work_type)

    # 6. Форматирование таблиц (полная сетка + двойная линия под шапкой)
    format_tables(doc, shrink_tables=shrink_tables, keep_table_header_bold=keep_table_header_bold)

    # 7. Форматирование абзацев по зонам + удаление паразитных пустых строк
    format_paragraphs(doc, classified_items)

    # 8. Сохранение результата
    doc.save(output_path)

    # 9. Автоматическое обновление оглавления и полей через MS Word COM (на Windows)
    if update_word:
        updated = update_document_via_word_com(output_path)
        if updated:
            print("[+] Поля, оглавление и таблицы успешно обновлены через движок MS Word.")

    return report
