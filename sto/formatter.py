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
from sto.colors import debug, debug_exception
from sto.captions import figure_caption_text, write_figure_caption
from .safe_text import replace_text, visible_text
from .page_layout import content_width_mm
import os
import sys
import re
import copy
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.section import WD_ORIENT
from docx.shared import Mm, Pt, RGBColor
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph

try:
    from . import config as cfg
    from .xml_helpers import (
        is_list_paragraph,
        set_run_fonts,
        add_page_number_to_footer,
        clear_footer,
        suppress_hyphens,
        add_right_tab_stop,
        set_table_borders_and_styling,
        detect_header_row_count,
        set_table_width,
        remove_paragraph,
        has_drawing,
        has_omath,
        safe_xpath,
        clear_paragraph_borders,
        clear_style_borders,
        set_style_outline_level,
        enable_update_fields_on_open,
        strip_leading_tabs_and_spaces,
        set_paragraph_text_preserve_bookmarks,
        normalize_numbering_bullet_markers,
        format_footnotes_xml,
        clamp_drawing_width,
        split_paragraph_by_soft_breaks,
        expand_word_auto_numbered_headings
    )
    from .classifier import analyze_document_zones, DocumentZone, ParagraphType, looks_like_code_line, is_sql_script
    from .typography import process_paragraph_typography, apply_latin_italics, clean_run_text, normalize_unit_spacing, correct_homoglyphs
    from .validator import validate_document
except ImportError:
    debug_exception()
    from sto import config as cfg
    from sto.xml_helpers import (
        is_list_paragraph,
        set_run_fonts,
        add_page_number_to_footer,
        clear_footer,
        suppress_hyphens,
        add_right_tab_stop,
        set_table_borders_and_styling,
        detect_header_row_count,
        set_table_width,
        remove_paragraph,
        has_drawing,
        has_omath,
        safe_xpath,
        clear_paragraph_borders,
        clear_style_borders,
        set_style_outline_level,
        enable_update_fields_on_open,
        strip_leading_tabs_and_spaces,
        set_paragraph_text_preserve_bookmarks,
        normalize_numbering_bullet_markers,
        format_footnotes_xml,
        clamp_drawing_width,
        split_paragraph_by_soft_breaks,
        expand_word_auto_numbered_headings
    )
    from sto.classifier import analyze_document_zones, DocumentZone, ParagraphType, looks_like_code_line, is_sql_script
    from sto.typography import process_paragraph_typography, apply_latin_italics, clean_run_text, normalize_unit_spacing, correct_homoglyphs
    from sto.validator import validate_document


STYLE_ALIASES = {
    'Normal': ['Normal', 'Обычный', 'normal'],
    'Heading 1': ['Heading 1', 'Заголовок 1', 'heading 1', 'heading1', 'Heading1'],
    'Heading 2': ['Heading 2', 'Заголовок 2', 'heading 2', 'heading2', 'Heading2'],
    'Heading 3': ['Heading 3', 'Заголовок 3', 'heading 3', 'heading3', 'Heading3'],
    'Footer': ['Footer', 'Нижний колонтитул', 'footer'],
    'Header': ['Header', 'Верхний колонтитул', 'header'],
    'TOC 1': ['TOC 1', 'Оглавление 1', 'toc 1', 'TOC1', 'toc1'],
    'TOC 2': ['TOC 2', 'Оглавление 2', 'toc 2', 'TOC2', 'toc2'],
    'TOC 3': ['TOC 3', 'Оглавление 3', 'toc 3', 'TOC3', 'toc3'],
    'Footnote Text': ['Footnote Text', 'Текст сноски', 'footnote text', 'FootnoteText'],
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
            if alias in styles:
                return styles[alias]
        except Exception:
            debug_exception()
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
        debug_exception()
        try:
            return styles[style_name]
        except Exception:
            debug_exception()
            return styles['Normal']


def configure_document_styles(doc: Document):
    """
    Настраивает стандартные встроенные стили Word (Normal, Heading 1..3, Footer),
    чтобы автоматически работали Оглавление (TOC), Навигация и нумерация страниц.
    Прописывает w:outlineLvl и очищает любые артефактные границы стилей (w:pBdr).
    """

    # Очищаем updateFields из settings.xml, чтобы Word не задавал вопросов при открытии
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
    pf_norm.first_line_indent = Mm(0)
    pf_norm.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    pf_norm.widow_control = True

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
    s_h1.font.all_caps = True
    s_h1.font.color.rgb = RGBColor(0, 0, 0)
    pf1 = s_h1.paragraph_format
    pf1.line_spacing = 1.0
    pf1.space_before = Pt(cfg.SPACING_HEADING_1_BEFORE)  # 2 интервала перед (32 pt)
    pf1.space_after = Pt(cfg.SPACING_HEADING_1_AFTER)    # 1 интервал после (16 pt)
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
    pf2.space_before = Pt(cfg.SPACING_HEADING_2_BEFORE)  # 1 интервал перед (16 pt)
    pf2.space_after = Pt(cfg.SPACING_HEADING_2_AFTER)    # 1 интервал после (16 pt)
    pf2.first_line_indent = Mm(cfg.FIRST_LINE_INDENT_MM)
    pf2.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    pf2.keep_with_next = True

    # 5. Heading 3 (Пункты 1.1.1, 2.1.1: полужирное начертание 14 pt по СТО 7.5.04–2019, outlineLvl=2)
    s_h3 = get_or_create_style(doc, 'Heading 3')
    clear_style_borders(s_h3)
    set_style_outline_level(s_h3, 2)
    s_h3.font.name = cfg.PRIMARY_FONT
    s_h3.font.size = Pt(cfg.FONT_SIZE_MAIN)
    s_h3.font.bold = True
    s_h3.font.color.rgb = RGBColor(0, 0, 0)
    pf3 = s_h3.paragraph_format
    pf3.line_spacing = 1.0
    pf3.space_before = Pt(getattr(cfg, 'SPACING_HEADING_3_BEFORE', 16.0))
    pf3.space_after = Pt(getattr(cfg, 'SPACING_HEADING_3_AFTER', 0.0))
    pf3.first_line_indent = Mm(cfg.FIRST_LINE_INDENT_MM)
    pf3.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    pf3.keep_with_next = True

    # 5b. Heading 4 (Заголовки пунктов 4-го уровня, п. 7.4.11 СТО: 14 pt, курсив, НЕ жирный, без outlineLvl, не входит в TOC)
    s_h4 = get_or_create_style(doc, 'Heading 4')
    clear_style_borders(s_h4)
    set_style_outline_level(s_h4, None)
    s_h4.font.name = cfg.PRIMARY_FONT
    s_h4.font.size = Pt(cfg.FONT_SIZE_MAIN)
    s_h4.font.bold = False
    s_h4.font.italic = True
    s_h4.font.color.rgb = RGBColor(0, 0, 0)
    pf4 = s_h4.paragraph_format
    pf4.line_spacing = 1.0
    pf4.space_before = Pt(0)
    pf4.space_after = Pt(0)
    pf4.first_line_indent = Mm(cfg.FIRST_LINE_INDENT_MM)
    pf4.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    pf4.keep_with_next = True

    # 6. Стили Оглавления TOC 1, TOC 2, TOC 3 (п. 6.4.1, 6.4.3 СТО, Приложение С)
    # Шрифт Liberation Serif 14 pt, одинарный интервал, без отступов до/после, правый табстоп с отточием на 170 мм
    from docx.enum.text import WD_TAB_ALIGNMENT, WD_TAB_LEADER
    for toc_name, left_ind_mm in [('TOC 1', 0), ('TOC 2', 5.0), ('TOC 3', 10.0)]:
        try:
            s_toc = get_or_create_style(doc, toc_name)
            clear_style_borders(s_toc)
            s_toc.font.name = cfg.PRIMARY_FONT
            s_toc.font.size = Pt(cfg.FONT_SIZE_MAIN)
            s_toc.font.color.rgb = RGBColor(0, 0, 0)
            pf_toc = s_toc.paragraph_format
            pf_toc.line_spacing = 1.0
            pf_toc.space_before = Pt(0)
            pf_toc.space_after = Pt(0)
            pf_toc.left_indent = Mm(left_ind_mm)
            pf_toc.first_line_indent = Mm(0)
            pf_toc.tab_stops.add_tab_stop(Mm(content_width_mm(doc)), WD_TAB_ALIGNMENT.RIGHT, WD_TAB_LEADER.DOTS)
        except Exception:
            debug_exception()
            pass

    # 7. Стиль сносок Footnote Text (п. 7.8.3 СТО: 10 pt, одинарный интервал)
    try:
        s_fn = get_or_create_style(doc, 'Footnote Text')
        clear_style_borders(s_fn)
        s_fn.font.name = cfg.PRIMARY_FONT
        s_fn.font.size = Pt(10.0)
        s_fn.font.color.rgb = RGBColor(0, 0, 0)
        pf_fn = s_fn.paragraph_format
        pf_fn.line_spacing = 1.0
        pf_fn.space_before = Pt(0)
        pf_fn.space_after = Pt(0)
        pf_fn.first_line_indent = Mm(cfg.FIRST_LINE_INDENT_MM)
        pf_fn.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    except Exception:
        debug_exception()
        pass


def setup_page_geometry_and_footers(doc: Document):
    """
    Устанавливает размеры листа A4, поля по СТО (25/15/20/20 мм)
    и нижний колонтитул со сквозным номером страницы 12 pt (скрыт на 1-й странице).
    Бережно сохраняет альбомную ориентацию и листы формата А3 (п. 7.1.1 СТО).
    """
    from .page_layout import section_zones, large_page_status
    contexts = section_zones(doc, analyze_document_zones(doc))
    # Односторонние листы с полями 25/15 мм не используют зеркальные поля.
    for mirror in list(doc.settings.element.findall(qn('w:mirrorMargins'))):
        doc.settings.element.remove(mirror)
    for s_idx, section in enumerate(doc.sections):
        # Старые результаты без прохода Word могли содержать неполный sectPr.
        if section.page_width is None:
            section.page_width = Mm(cfg.PAGE_WIDTH_MM)
        if section.page_height is None:
            section.page_height = Mm(cfg.PAGE_HEIGHT_MM)
        is_landscape = (section.orientation == WD_ORIENT.LANDSCAPE) or (section.page_width > section.page_height)
        dims = sorted((section.page_width.mm, section.page_height.mm))
        is_large_standard = any(all(abs(value - expected) < 2 for value, expected in zip(dims, size))
                                for size in ((297, 420), (420, 594), (594, 841)))
        is_a3 = (section.page_width.mm > 350.0 or section.page_height.mm > 350.0)

        large_status = large_page_status(section, contexts)
        if large_status == 'body':
            section.orientation = WD_ORIENT.LANDSCAPE if is_landscape else WD_ORIENT.PORTRAIT
            section.page_width = Mm(297 if is_landscape else 210)
            section.page_height = Mm(210 if is_landscape else 297)
        elif large_status == 'mixed':
            doc.part._layout_warnings = getattr(doc.part, '_layout_warnings', []) + [
                f'Секция {s_idx + 1}: A2/A1 содержит основной текст и приложение; отделите приложение отдельной секцией (СТО п. 7.1.1, 7.10.4). Формат сохранён, чтобы не обрезать приложение']
        elif is_large_standard:
            pass  # А3 (п. 7.1.1), А2/А1 для приложений (п. 7.10.4).
        elif is_a3:
            if is_landscape:
                section.page_width = Mm(420.0)
                section.page_height = Mm(297.0)
            else:
                section.page_width = Mm(297.0)
                section.page_height = Mm(420.0)
        elif is_landscape:
            section.page_width = Mm(297.0)
            section.page_height = Mm(210.0)
        else:
            section.page_width = Mm(cfg.PAGE_WIDTH_MM)
            section.page_height = Mm(cfg.PAGE_HEIGHT_MM)

        section.left_margin = Mm(cfg.MARGIN_LEFT_MM)
        section.right_margin = Mm(cfg.MARGIN_RIGHT_MM)
        section.top_margin = Mm(cfg.MARGIN_TOP_MM)
        section.bottom_margin = Mm(cfg.MARGIN_BOTTOM_MM)
        section.gutter = Mm(0)

        # Титульный лист входит в нумерацию, но номер на нем не ставится (п. 7.2.2)
        # Применяется ТОЛЬКО к первой секции документа, чтобы на остальных секциях номера не пропадали
        is_first_section = (s_idx == 0)
        section.different_first_page_header_footer = is_first_section
        section.footer_distance = Mm(12.0)

        # PAGE сам по себе не отменяет перезапуск нумерации в секции.
        for numbering in section._sectPr.findall(qn('w:pgNumType')):
            numbering.attrib.pop(qn('w:start'), None)
            numbering.set(qn('w:fmt'), 'decimal')

        # Обычный колонтитул - строго 12 pt Liberation Serif
        add_page_number_to_footer(section.footer, cfg.PRIMARY_FONT, cfg.FONT_SIZE_FOOTER)
        if doc.settings.odd_and_even_pages_header_footer:
            add_page_number_to_footer(section.even_page_footer, cfg.PRIMARY_FONT, cfg.FONT_SIZE_FOOTER)

        # Колонтитул первой страницы чист только для титульного листа (п. 7.2.2)
        if is_first_section:
            clear_footer(section.first_page_footer)

        # Вертикальное выравнивание по умолчанию строго по верхнему краю (top)
        sectPr = section._sectPr
        vAlign = sectPr.find(qn('w:vAlign'))
        if vAlign is not None:
            vAlign.set(qn('w:val'), 'top')
        else:
            vAlign = OxmlElement('w:vAlign')
            vAlign.set(qn('w:val'), 'top')
            sectPr.append(vAlign)

    # Принудительно устанавливаем вертикальное выравнивание top для всех секционных свойств документа
    for sectPr in doc._body._element.xpath('.//w:sectPr'):
        vAlign = sectPr.find(qn('w:vAlign'))
        if vAlign is not None:
            vAlign.set(qn('w:val'), 'top')
        else:
            vAlign = OxmlElement('w:vAlign')
            vAlign.set(qn('w:val'), 'top')
            sectPr.append(vAlign)



RE_TABLE_CONTINUATION = re.compile(
    r'^\s*(?:Продолжение|Окончание)\s+(?:таблицы|табл\.?|приложения|прил\.?)(?:\s+(?:\d+(?:\.\d+)?|[А-ЯA-Z](?:\.\d+)?))?\s*$',
    re.IGNORECASE
)

from .title_data import RE_CITY_YEAR


def merge_split_tables(doc: Document):
    """
    Находит соседние таблицы, ранее разбитые автором (или Word) с надписью
    «Продолжение/Окончание таблицы N», удаляет промежуточные надписи и дублирующиеся
    строки шапки во второй части, сшивает строки в единую таблицу.
    """
    body_elm = getattr(doc._body, '_element', None)
    if body_elm is None:
        return

    merged_any = True
    while merged_any:
        merged_any = False
        children = list(body_elm)
        i = 0
        while i < len(children):
            child = children[i]
            if not child.tag.endswith('tbl'):
                i += 1
                continue

            tbl1_elm = child
            intermediate_p_elms = []
            has_continuation_label = False
            tbl2_elm = None

            # Ищем следующую таблицу через пустые строки и/или «Продолжение/Окончание таблицы»
            j = i + 1
            while j < len(children):
                cand = children[j]
                if cand.tag.endswith('p'):
                    # «Нет w:t» не означает пустой абзац: здесь могут быть
                    # рисунок, поле, закладка, сноска или граница секции.
                    if cand.xpath('.//w:drawing | .//w:pict | .//w:object | .//m:oMath | '
                                  './/w:fldSimple | .//w:fldChar | .//w:instrText | '
                                  './/w:bookmarkStart | .//w:bookmarkEnd | .//w:sectPr | '
                                  './/w:footnoteReference | .//w:endnoteReference | '
                                  './/w:commentReference | .//w:sdt | .//w:hyperlink | '
                                  './/w:ins | .//w:del | .//w:moveFrom | .//w:moveTo'):
                        break
                    p_txt = "".join(cand.xpath('.//w:t/text()')).strip()
                    if not p_txt:
                        intermediate_p_elms.append(cand)
                        j += 1
                    elif RE_TABLE_CONTINUATION.match(p_txt):
                        has_continuation_label = True
                        intermediate_p_elms.append(cand)
                        j += 1
                    else:
                        break
                elif cand.tag.endswith('tbl'):
                    tbl2_elm = cand
                    break
                else:
                    break

            if tbl2_elm is not None:
                from docx.table import Table
                t1 = Table(tbl1_elm, doc)
                t2 = Table(tbl2_elm, doc)
                # Совпадение шапки бывает у самостоятельных таблиц. Только
                # явная метка продолжения разрешает их объединение.
                grid1 = tbl1_elm.find(qn('w:tblGrid'))
                grid2 = tbl2_elm.find(qn('w:tblGrid'))
                cols1 = len(grid1.findall(qn('w:gridCol'))) if grid1 is not None else len(t1.columns)
                cols2 = len(grid2.findall(qn('w:gridCol'))) if grid2 is not None else len(t2.columns)
                same_cols = (cols1 == cols2)
                if has_continuation_label and not same_cols:
                    doc.part._layout_warnings = getattr(doc.part, '_layout_warnings', []) + [
                        'Части таблицы с разным числом столбцов не сшиты автоматически; проверьте продолжение вручную']
                    i += 1
                    continue
                if not has_continuation_label:
                    i += 1
                    continue

                from .table_text import table_caption_context
                original_caption, _ = table_caption_context(tbl1_elm, doc)
                if original_caption is not None:
                    old_caption = cfg.RE_TABLE_CAPTION.match(visible_text(original_caption).strip())
                    old_number = old_caption.group(2) if old_caption else None
                    label_numbers = [re.search(r'(\d+(?:\.\d+)?|[А-ЯA-Z](?:\.\d+)?)\s*$',
                                               ''.join(p.xpath('.//w:t/text()')).strip())
                                     for p in intermediate_p_elms]
                    if old_number and any(m and m.group(1) != old_number for m in label_numbers):
                        doc.part._layout_warnings = getattr(doc.part, '_layout_warnings', []) + [
                            'Номер продолжения не совпадает с номером таблицы; части сохранены раздельно']
                        i += 1
                        continue

                header_rows_to_skip = 0
                if len(t1.rows) > 0 and len(t2.rows) > 0:
                    r1_0 = [c.text.strip() for c in t1.rows[0].cells]
                    r2_0 = [c.text.strip() for c in t2.rows[0].cells]
                    if r1_0 == r2_0:
                        header_rows_to_skip = 1
                        if detect_header_row_count(t1) > 1 and detect_header_row_count(t2) > 1:
                            r1_1 = [c.text.strip() for c in t1.rows[1].cells]
                            r2_1 = [c.text.strip() for c in t2.rows[1].cells]
                            if r1_1 == r2_1:
                                header_rows_to_skip = 2

                # Повторная шапка с одинаковым текстом может содержать другие
                # изображения, поля или метки диапазонов. Не удаляем её вслепую.
                if any(row._tr.xpath('.//w:drawing | .//w:pict | .//w:object | .//m:oMath | '
                                     './/w:fldSimple | .//w:fldChar | .//w:bookmarkStart | '
                                     './/w:bookmarkEnd | .//w:hyperlink | .//w:sdt | '
                                     './/w:ins | .//w:del | .//w:footnoteReference | .//w:commentReference')
                       for row in t2.rows[:header_rows_to_skip]):
                    doc.part._layout_warnings = getattr(doc.part, '_layout_warnings', []) + [
                        'Повторная шапка содержит объекты/поля/закладки; части таблицы сохранены раздельно']
                    i += 1
                    continue

                t2_tr_elms = tbl2_elm.findall(qn('w:tr'))
                for tr_elm in t2_tr_elms[header_rows_to_skip:]:
                    tbl1_elm.append(tr_elm)

                for p_elm in intermediate_p_elms:
                    if p_elm.getparent() is body_elm:
                        body_elm.remove(p_elm)

                if tbl2_elm.getparent() is body_elm:
                    body_elm.remove(tbl2_elm)

                merged_any = True
                debug(f'Сшиты таблицы: столбцы {cols1}/{cols2}, '
                      f'метка продолжения={has_continuation_label}, пропущено строк шапки={header_rows_to_skip}')
                break
            else:
                i += 1


def protect_title_assignment_paragraphs(doc: Document, work_type: str = None):
    """
    Защищает абзацы и ячейки таблиц титульного листа и бланка задания от
    наследования стиля Normal (выравнивание по ширине JUSTIFY и абзацный отступ 1.25 см),
    фиксируя для них явное выравнивание (LEFT/CENTER/RIGHT) и отступ 0 мм.
    """
    first_body_elm = None
    try:
        from .classifier import structural_title
    except ImportError:
        debug_exception()
        from sto.classifier import structural_title

    for p in doc.paragraphs:
        t_upper = p.text.strip().upper()
        st = structural_title(p, work_type=work_type)
        if st in ('ВВЕДЕНИЕ', 'СОДЕРЖАНИЕ', 'ОГЛАВЛЕНИЕ', 'АННОТАЦИЯ', 'ABSTRACT') or \
           (work_type in ('lab', 'prac') and st in getattr(cfg, 'LAB_HEADINGS_NAMES', set())) or \
           re.match(r'^(?:Глава|Раздел)?\s*[1-9]\d*\.?\s+[А-ЯЁ]', t_upper):
            first_body_elm = p._element
            break

    body_elm = getattr(doc._body, '_element', None)
    if body_elm is None:
        return

    first_body_idx = None
    if first_body_elm is not None and first_body_elm in body_elm:
        first_body_idx = body_elm.index(first_body_elm)

    from .title_layout import frontmatter_end_index
    inferred_start = frontmatter_end_index(doc)
    if inferred_start is not None:
        first_body_idx = min(first_body_idx, inferred_start) if first_body_idx is not None else inferred_start

    # 1. Защита и оформление шапки титульного листа и бланка задания (п. 7.1.2 СТО)
    for p in doc.paragraphs:
        if first_body_idx is not None and p._element in body_elm:
            if body_elm.index(p._element) >= first_body_idx:
                break

        p_txt = p.text.strip()
        # Шапка титульного листа пользователя по СТО п. 7.1.2:
        # 1) Министерство: 11 пт, полужирный, ПРОПИСНЫМИ БУКВАМИ, по центру
        if re.search(r'министерство', p_txt, re.IGNORECASE):
            replace_text(p, p_txt.upper())
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.first_line_indent = Mm(0)
            for run in p.runs:
                set_run_fonts(run, font_name=cfg.PRIMARY_FONT, size_pt=11.0, bold=True, all_caps=True)
            continue

        # 2) Организационно-правовая форма: 12 пт, обычный (не полужирный), строчными, по центру
        if re.search(r'образовательное\s+учреждение', p_txt, re.IGNORECASE):
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.first_line_indent = Mm(0)
            for run in p.runs:
                set_run_fonts(run, font_name=cfg.PRIMARY_FONT, size_pt=12.0, bold=False)
            continue

        # 3) Университет: 14 пт, полужирный, в кавычках «...», по центру
        if re.search(r'сибирский\s+государственный\s+университет', p_txt, re.IGNORECASE):
            c_name = p_txt.strip('«»" \t')
            replace_text(p, f"«{c_name}»")
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.first_line_indent = Mm(0)
            for run in p.runs:
                set_run_fonts(run, font_name=cfg.PRIMARY_FONT, size_pt=14.0, bold=True)
            continue

        if p.alignment is None:
            st_align = getattr(getattr(p.style, 'paragraph_format', None), 'alignment', None)
            p.alignment = st_align if st_align is not None else WD_ALIGN_PARAGRAPH.LEFT

        if p.paragraph_format.first_line_indent is None:
            p.paragraph_format.first_line_indent = Mm(0)
        if p.paragraph_format.left_indent is None:
            p.paragraph_format.left_indent = Mm(0)
        if p.paragraph_format.right_indent is None:
            p.paragraph_format.right_indent = Mm(0)

    # 2. Защита таблиц титульного листа и задания
    for table in doc.tables:
        if first_body_idx is not None and table._element in body_elm:
            if body_elm.index(table._element) >= first_body_idx:
                continue

        for row in table.rows:
            for cell in row.cells:
                for cp in cell.paragraphs:
                    if cp.alignment is None:
                        cp_align = getattr(getattr(cp.style, 'paragraph_format', None), 'alignment', None)
                        cp.alignment = cp_align if cp_align is not None else WD_ALIGN_PARAGRAPH.LEFT
                    if cp.paragraph_format.first_line_indent is None:
                        cp.paragraph_format.first_line_indent = Mm(0)
                    if cp.paragraph_format.left_indent is None:
                        cp.paragraph_format.left_indent = Mm(0)
                    if cp.paragraph_format.right_indent is None:
                        cp.paragraph_format.right_indent = Mm(0)


def split_paragraphs_on_code_soft_breaks(doc: Document, work_type: str = None):
    """
    На этапе препроцессинга разделяет абзацы, содержащие мягкие переносы <w:br/>
    перед кодовыми конструкциями (SQL, Python, C), на отдельные параграфы <w:p>.
    """
    first_body_elm = None
    try:
        from .classifier import structural_title
    except ImportError:
        debug_exception()
        from sto.classifier import structural_title

    for p in doc.paragraphs:
        t_upper = p.text.strip().upper()
        st = structural_title(p, work_type=work_type)
        if st in ('ВВЕДЕНИЕ', 'СОДЕРЖАНИЕ', 'РЕФЕРАТ', 'АННОТАЦИЯ', 'ABSTRACT') or \
           (work_type in ('lab', 'prac') and st in getattr(cfg, 'LAB_HEADINGS_NAMES', set())) or \
           re.match(r'^(?:РАЗДЕЛ|ГЛАВА)?\s*[1-9]\d*\.?\s+[А-ЯЁ]', t_upper):
            first_body_elm = p._element
            break

    body_elm = getattr(doc._body, '_element', None)
    first_body_idx = None
    if body_elm is not None and first_body_elm is not None and first_body_elm in body_elm:
        first_body_idx = body_elm.index(first_body_elm)

    for p in list(doc.paragraphs):
        p_elm = p._p
        if first_body_idx is None and not any(looks_like_code_line(line) for line in p.text.splitlines()):
            # У отдельного титула нет начала основной части: мягкие переносы
            # юридического наименования и университета остаются внутри строк.
            continue
        if body_elm is not None and first_body_idx is not None and p_elm in body_elm:
            if body_elm.index(p_elm) < first_body_idx:
                continue
        if has_drawing(p) or has_omath(p) or safe_xpath(p_elm, './/w:sectPr') or is_sql_script(p.text):
            continue
        from .classifier import classify_paragraph
        if classify_paragraph(p, DocumentZone.BODY)[0] in (ParagraphType.FORMULA, ParagraphType.APPENDIX_HEADING):
            continue
        brs = p_elm.xpath('.//w:br[not(@w:type) or @w:type="textWrapping"]')
        if not brs:
            continue
        parent = p_elm.getparent()
        if parent is None:
            continue
        try:
            p_idx = parent.index(p_elm)
            split_ps = split_paragraph_by_soft_breaks(p_elm)
            if len(split_ps) > 1:
                parent.remove(p_elm)
                for offset, new_p in enumerate(split_ps):
                    parent.insert(p_idx + offset, new_p)
        except Exception:
            debug_exception()
            pass


def ensure_captions_for_tables_and_figures(doc: Document, work_type: str = None) -> tuple:
    """
    Автоматически обнаруживает неподписанные таблицы и рисунки вне титульного листа
    и бланка задания и присваивает им номера N+1 (с учетом зональности приложений А.1):
    - Для таблиц: вставляет абзац 'Таблица {N+1}' перед таблицей (12 pt, 0 indent, keep_with_next)
    - Для рисунков: вставляет абзац 'Рисунок {M+1}' под рисунком (12 pt, по центру)
    Возвращает (uncaptioned_tables, uncaptioned_figures).
    """
    uncaptioned_tables = []
    uncaptioned_figures = []

    first_body_elm = None
    try:
        from .classifier import structural_title, RE_APPENDIX, LATIN_TO_CYRILLIC_LOOKALIKES
    except ImportError:
        debug_exception()
        from sto.classifier import structural_title, RE_APPENDIX, LATIN_TO_CYRILLIC_LOOKALIKES

    for p in doc.paragraphs:
        t_upper = p.text.strip().upper()
        st = structural_title(p, work_type=work_type)
        if st in ('ВВЕДЕНИЕ', 'СОДЕРЖАНИЕ', 'ОГЛАВЛЕНИЕ', 'АННОТАЦИЯ', 'ABSTRACT') or \
           (work_type in ('lab', 'prac') and st in getattr(cfg, 'LAB_HEADINGS_NAMES', set())) or \
           re.match(r'^(?:Глава|Раздел)?\s*[1-9]\d*\.?\s+[А-ЯЁ]', t_upper):
            first_body_elm = p._element
            break

    body_elm = getattr(doc._body, '_element', None)
    if body_elm is None:
        return uncaptioned_tables, uncaptioned_figures

    if first_body_elm is not None and first_body_elm in body_elm:
        first_body_idx = body_elm.index(first_body_elm)
    else:
        from .title_layout import framed_title_end_index
        first_body_idx = framed_title_end_index(doc) or 0
    from .title_layout import frontmatter_end_index
    inferred_start = frontmatter_end_index(doc)
    if inferred_start is not None:
        first_body_idx = min(first_body_idx, inferred_start) if first_body_elm is not None else inferred_start

    from .figures import unlabelled_figure_caption, figure_caption_chain
    # Восстанавливаем подпись из уже имеющегося названия, не добавляя пустой дубль.
    pending_titles = {}
    for elem in list(body_elm)[first_body_idx:]:
        if elem.tag != qn('w:p'):
            continue
        picture = Paragraph(elem, doc)
        if not has_drawing(picture) or cfg.RE_FIGURE_CAPTION.match(figure_caption_text(picture)):
            continue
        target = picture
        candidate = unlabelled_figure_caption(target)
        if candidate is None and not figure_caption_text(picture).strip():
            following = elem.getnext()
            while following is not None and following.tag == qn('w:p'):
                other = Paragraph(following, doc)
                if figure_caption_text(other).strip() or has_drawing(other) or other._p.xpath('.//w:sectPr'):
                    target, candidate = other, unlabelled_figure_caption(other)
                    break
                following = following.getnext()
        if candidate is None:
            continue
        number, title = candidate
        if number is None:
            pending_titles[elem] = (target, title)
        else:
            write_figure_caption(target, number, title)
            if cfg.RE_FIGURE_CAPTION.match(figure_caption_text(target)):
                doc.part._caption_recoveries = getattr(doc.part, '_caption_recoveries', []) + [
                    f'Рисунок {number}: подпись восстановлена из существующего названия «{title}»']

    from .object_numbering import caption_numberings
    classified = analyze_document_zones(doc, work_type=work_type)
    table_numbering, figure_numbering = caption_numberings(doc, classified)
    metadata = {p._p: (kind, meta) for p, _, kind, meta in classified}
    current_section = None

    elements = list(body_elm)
    positions = {node: index for index, node in enumerate(elements)}
    existing_captions = {'Таблица': [], 'Рисунок': []}
    for node in elements:
        if node.tag != qn('w:p'):
            continue
        value = figure_caption_text(Paragraph(node, doc))
        for name, pattern in (('Таблица', cfg.RE_TABLE_CAPTION), ('Рисунок', cfg.RE_FIGURE_CAPTION)):
            match = pattern.match(value)
            if match:
                existing_captions[name].append((positions[node], match.group(2)))
        from .embedded_captions import embedded_captions
        existing_captions['Рисунок'].extend((positions[node], match.group(2))
                                           for _, match in embedded_captions(Paragraph(node, doc)))

    def next_number(numbering, kind, node):
        try:
            following = [number for position, number in existing_captions[kind] if position > positions[node]]
            return numbering.next(current_section, current_appendix_letter if current_zone_is_appendix else None,
                                  following=following)
        except ValueError as error:
            debug_exception()
            doc.part._layout_warnings = getattr(doc.part, '_layout_warnings', []) + [
                f'{kind}: автоподпись пропущена — {error}; согласуйте нумерацию вручную']
            return None

    # Второй проход: обнаружение неподписанных и вставка
    current_zone_is_appendix = False
    current_appendix_letter = None

    for elem in list(body_elm):
        if elem.tag.endswith('}p'):
            p_obj = Paragraph(elem, doc)
            txt = figure_caption_text(p_obj)
            p_kind, p_meta = metadata.get(elem, (None, {}))
            if p_kind == ParagraphType.HEADING_1:
                current_section = p_meta.get('number')

            m_app = RE_APPENDIX.match(txt)
            if m_app:
                current_zone_is_appendix = True
                raw_l = m_app.group(2).upper()
                current_appendix_letter = LATIN_TO_CYRILLIC_LOOKALIKES.get(raw_l, raw_l)

            # Проверяем рисунки вне титула
            if body_elm.index(elem) >= first_body_idx:
                if has_drawing(p_obj):
                    from .embedded_captions import embedded_captions
                    has_caption = (bool(cfg.RE_FIGURE_CAPTION.search(txt)) or any(embedded_captions(p_obj))
                                   or bool(figure_caption_chain(p_obj, doc)))
                    if not has_caption:
                        next_sib = elem.getnext()
                        while next_sib is not None:
                            if next_sib.tag.endswith('}p'):
                                next_p = Paragraph(next_sib, doc)
                                if figure_caption_text(next_p):
                                    if cfg.RE_FIGURE_CAPTION.match(figure_caption_text(next_p)):
                                        has_caption = True
                                    break
                            next_sib = next_sib.getnext()

                    if not has_caption:
                        fig_num_str = next_number(figure_numbering, 'Рисунок', elem)
                        if fig_num_str is None:
                            continue

                        if elem in pending_titles:
                            target, title = pending_titles[elem]
                            write_figure_caption(target, fig_num_str, title)
                            if cfg.RE_FIGURE_CAPTION.match(figure_caption_text(target)):
                                doc.part._caption_recoveries = getattr(doc.part, '_caption_recoveries', []) + [
                                    f'Рисунок {fig_num_str}: подпись восстановлена из существующего названия «{title}»']
                                continue

                        new_fig_p = doc.add_paragraph(f"Рисунок {fig_num_str} – ")
                        new_fig_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                        new_fig_p.paragraph_format.first_line_indent = Mm(0)
                        new_fig_p.paragraph_format.space_before = Pt(6)
                        new_fig_p.paragraph_format.space_after = Pt(12)
                        for r in new_fig_p.runs:
                            set_run_fonts(r, font_name=cfg.PRIMARY_FONT, size_pt=cfg.FONT_SIZE_FIGURE_TITLE, bold=False, italic=False)

                        elem.addnext(new_fig_p._p)
                        uncaptioned_figures.append(fig_num_str)

        elif elem.tag.endswith('}tbl'):
            if body_elm.index(elem) >= first_body_idx:
                from docx.table import Table
                tbl_obj = Table(elem, doc)
                full_tbl_text = "".join(c.text.strip() for r in tbl_obj.rows for c in r.cells)
                if not full_tbl_text:
                    continue

                from .table_text import table_caption_context
                prev_p, _ = table_caption_context(elem, doc)
                has_tbl_caption = prev_p is not None

                if not has_tbl_caption:
                    tbl_num_str = next_number(table_numbering, 'Таблица', elem)
                    if tbl_num_str is None:
                        continue

                    new_tbl_p = doc.add_paragraph(f"Таблица {tbl_num_str} – ")
                    new_tbl_p.alignment = WD_ALIGN_PARAGRAPH.LEFT
                    new_tbl_p.paragraph_format.first_line_indent = Mm(0)
                    new_tbl_p.paragraph_format.left_indent = Mm(0)
                    new_tbl_p.paragraph_format.space_before = Pt(0)
                    new_tbl_p.paragraph_format.space_after = Pt(0)
                    new_tbl_p.paragraph_format.keep_with_next = True
                    for r in new_tbl_p.runs:
                        set_run_fonts(r, font_name=cfg.PRIMARY_FONT, size_pt=cfg.FONT_SIZE_TABLE_TITLE, bold=False, italic=False)

                    elem.addprevious(new_tbl_p._p)
                    uncaptioned_tables.append(tbl_num_str)

    debug(f'Автоподписи N+1: таблицы={uncaptioned_tables}, рисунки={uncaptioned_figures}')
    return uncaptioned_tables, uncaptioned_figures



def format_tables(doc: Document, shrink_tables: bool = False, keep_table_header_bold: bool = False, work_type: str = None):
    merge_split_tables(doc)
    """
    Приводит все таблицы в документе к требованиям п. 7.6 СТО и Рисунка 1:
    - Удаляет пустые разделительные таблицы
    - Замкнутая контурная рамка + внутренняя сетка + двойная линия под шапкой (п. 7.6.6)
    - Заголовки граф без точек на конце и с прописной буквы (п. 7.6.8)
    - Ширина рабочей области секции; вложенные таблицы — в пределах ячейки
    - Кегль: 12 пт по умолчанию или 10 пт при shrink_tables
    - Строгий контроль жирного начертания (по умолчанию без bold)
    - w:cantSplit и w:tblHeader
    """
    # Находим первый структурный заголовок основного текста
    first_body_elm = None
    try:
        from .classifier import structural_title
    except ImportError:
        debug_exception()
        from sto.classifier import structural_title

    for p in doc.paragraphs:
        t_upper = p.text.strip().upper()
        st = structural_title(p, work_type=work_type)
        if st in ('ВВЕДЕНИЕ', 'СОДЕРЖАНИЕ', 'ОГЛАВЛЕНИЕ', 'АННОТАЦИЯ', 'ABSTRACT') or \
           (work_type in ('lab', 'prac') and st in getattr(cfg, 'LAB_HEADINGS_NAMES', set())) or \
           re.match(r'^(?:Глава|Раздел)?\s*[1-9]\d*\.?\s+[А-ЯЁ]', t_upper):
            first_body_elm = p._element
            break

    body_elm = doc._body._element
    first_body_idx = None
    if first_body_elm is not None and first_body_elm in body_elm:
        first_body_idx = body_elm.index(first_body_elm)

    if first_body_idx is None:
        from .title_layout import framed_title_end_index
        first_body_idx = framed_title_end_index(doc)
    from .title_layout import frontmatter_end_index
    inferred_start = frontmatter_end_index(doc)
    if inferred_start is not None:
        first_body_idx = min(first_body_idx, inferred_start) if first_body_idx is not None else inferred_start

    tables_to_remove = []
    from .tables import document_tables, body_block, available_table_width, fit_numeric_cell_padding
    for table in list(document_tables(doc)):
        try:
            # Пропускаем таблицы на титульном листе и бланке задания (п. 5.9, 7.1 СТО)
            if first_body_idx is not None and body_block(table._element) in body_elm:
                if body_elm.index(body_block(table._element)) < first_body_idx:
                    for row in table.rows:
                        for cell in row.cells:
                            for p in cell.paragraphs:
                                p.paragraph_format.first_line_indent = Mm(0)
                    continue

            # 1. Проверяем, не является ли таблица пустой / разделителем
            all_cells_text = "".join(cell.text.strip() for row in table.rows for cell in row.cells)
            has_objects = bool(table._element.xpath(
                './/m:oMath | .//w:drawing | .//w:pict | .//w:object | '
                './/w:fldSimple | .//w:fldChar | .//w:sdt | .//w:tbl'))
            if not all_cells_text and not has_objects:
                tables_to_remove.append(table)
                continue

            table.alignment = WD_TABLE_ALIGNMENT.CENTER
            set_table_width(table, available_table_width(doc, table))
            header_rows_count = detect_header_row_count(table)
            set_table_borders_and_styling(table, header_rows_count=header_rows_count)

            num_cols = len(table.columns) if table.columns else (len(table.rows[0].cells) if table.rows else 0)
            cell_size = cfg.FONT_SIZE_TABLE_MIN if shrink_tables else cfg.FONT_SIZE_TABLE_CONTENT

            seen_tcs = set()
            for row_idx, row in enumerate(table.rows):
                is_header = (row_idx < header_rows_count)
                for cell in row.cells:
                    if cell._tc in seen_tcs:
                        continue
                    seen_tcs.add(cell._tc)
                    fit_numeric_cell_padding(cell, cell_size)
                    for p in cell.paragraphs:
                        clear_paragraph_borders(p)
                        if not looks_like_code_line(p.text):
                            replace_text(p, normalize_unit_spacing(visible_text(p)))
                        p.paragraph_format.line_spacing = 1.0
                        p.paragraph_format.space_before = Pt(0)
                        p.paragraph_format.space_after = Pt(0)
                        p.paragraph_format.first_line_indent = Mm(0)

                        if is_header:
                            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                            # Очистка точки в конце заголовков/подзаголовков граф (п. 7.6.8 СТО)
                            # Меняем только текстовые узлы: p.text стирает формулы,
                            # рисунки, поля и гиперссылки вместе с форматированием.
                            from .table_text import column_heading_text
                            c_text = column_heading_text(p, row_idx)
                            # Сохраняем расположение объектов и границы runs.
                            replace_text(p, c_text)

                        cell_bold = True if (is_header and keep_table_header_bold) else False
                        for run in p.runs:
                            set_run_fonts(
                                run,
                                font_name=cfg.PRIMARY_FONT,
                                size_pt=cell_size,
                                bold=cell_bold,
                                color_hex='000000'
                            )
                        # Курсив для латинских обозначений внутри ячеек таблиц (п. 7.6.11 СТО)
                        if not looks_like_code_line(p.text):
                            correct_homoglyphs(p)
                        apply_latin_italics(p)
                        if is_header:
                            from .table_text import italicize_parameter_symbol
                            italicize_parameter_symbol(p)
        except Exception as t_err:
            debug_exception()
            print(f"[!] Предупреждение при форматировании таблицы: {t_err}")

    for t in tables_to_remove:
        try:
            t_elm = t._element
            if t_elm.getparent() is not None:
                t_elm.getparent().remove(t_elm)
        except Exception:
            debug_exception()
            pass


def create_empty_spacer(p, position: str = 'after', doc: Document = None):
    """
    Создает и настраивает пустой абзац-разделитель (0/0 pt, 1.0 интервал, 0 отступ, стиль Normal / 14 pt)
    до или после целевого абзаца по стандарту СТО 7.5.04–2019.
    """
    if position == 'before':
        spacer = p.insert_paragraph_before("")
    else:
        new_elm = OxmlElement('w:p')
        p._p.addnext(new_elm)
        spacer = Paragraph(new_elm, p._parent)

    if doc is not None:
        try:
            spacer.style = get_or_create_style(doc, 'Normal')
        except Exception:
            debug_exception()
            pass

    spacer.paragraph_format.space_before = Pt(0)
    spacer.paragraph_format.space_after = Pt(0)
    spacer.paragraph_format.line_spacing = 1.0
    spacer.paragraph_format.first_line_indent = Mm(0)

    # Принудительно выставляем кегль 14 пт (28 half-points) в rPr абзаца,
    # чтобы пустая строка гарантированно имела высоту 14 пт вне зависимости от контекста
    pPr = spacer._p.get_or_add_pPr()
    rPr = pPr.find(qn('w:rPr'))
    if rPr is None:
        rPr = OxmlElement('w:rPr')
        pPr.append(rPr)
    sz = rPr.find(qn('w:sz'))
    if sz is None:
        sz = OxmlElement('w:sz')
        rPr.append(sz)
    sz.set(qn('w:val'), '28')

    return spacer


def format_paragraphs(doc: Document, classified_items: list, work_type: str = None):
    """
    Применяет зональное форматирование ко всем абзацам документа,
    удаляя паразитные пустые строки с защитой нумерации списков в Word,
    обеспечивая изоляцию рисунков и таблиц ровно одним пустым абзацем (Enter) по п. 7.6, 7.7 СТО.
    """
    from .figures import figure_caption_chain, figure_height_limit
    from .table_text import table_caption_context
    title_boundary = getattr(doc.part, '_title_page_boundary', None)
    if title_boundary is None:
        from .title_layout import frontmatter_end_index
        first_content = next((p for p, zone, kind, _ in classified_items
                              if zone != DocumentZone.TITLE_ASSIGNMENT and kind != ParagraphType.EMPTY), None)
        if first_content is not None and frontmatter_end_index(doc) not in (None, 0):
            title_boundary = first_content._p
    paragraph_indices = {p._p: index for index, (p, _, _, _) in enumerate(classified_items)}
    table_unit_nodes = {unit._p for table in doc.tables
                        for _, unit in [table_caption_context(table._tbl, doc)] if unit is not None}
    # 1. Поиск блоков «Рисунок + подпись» вне титульного листа
    # Каждый блок: (start_idx, end_idx)
    figure_blocks = []
    i = 0
    n = len(classified_items)
    while i < n:
        p, zone, p_type, meta = classified_items[i]
        if zone == DocumentZone.TITLE_ASSIGNMENT:
            i += 1
            continue

        if p_type == ParagraphType.DRAWING_WITH_CAPTION:
            figure_blocks.append((i, i))
            i += 1
        elif has_drawing(p):
            chain = figure_caption_chain(p, doc)
            if chain and chain[-1]._p in paragraph_indices:
                end_idx = paragraph_indices[chain[-1]._p]
                figure_blocks.append((i, end_idx))
                i = end_idx + 1
                continue
            start_idx = i
            end_idx = i
            curr = i
            while curr + 1 < n:
                next_p, next_zone, next_pt, _ = classified_items[curr + 1]
                if next_zone == DocumentZone.TITLE_ASSIGNMENT:
                    break
                if next_pt == ParagraphType.EMPTY:
                    probe = curr + 1
                    while probe < n and classified_items[probe][2] == ParagraphType.EMPTY:
                        probe += 1
                    if probe < n and (has_drawing(classified_items[probe][0]) or classified_items[probe][2] == ParagraphType.FIGURE_CAPTION):
                        curr = probe
                        end_idx = probe
                        if classified_items[probe][2] == ParagraphType.FIGURE_CAPTION:
                            break
                    else:
                        break
                elif has_drawing(next_p):
                    curr += 1
                    end_idx = curr
                elif next_pt == ParagraphType.FIGURE_CAPTION:
                    curr += 1
                    end_idx = curr
                    break
                else:
                    break
            figure_blocks.append((start_idx, end_idx))
            i = end_idx + 1
        elif p_type == ParagraphType.FIGURE_CAPTION:
            figure_blocks.append((i, i))
            i += 1
        else:
            i += 1

    preserved_empty_spacers = set()
    insert_empty_before = set()
    insert_empty_after = set()

    prev_block_end = None
    for start_idx, end_idx in figure_blocks:
        if start_idx > 0 and classified_items[start_idx - 1][1] == DocumentZone.TITLE_ASSIGNMENT:
            pass
        elif prev_block_end is not None and start_idx == prev_block_end + 1:
            pass
        elif start_idx > 0 and classified_items[start_idx - 1][2] == ParagraphType.EMPTY:
            preserved_empty_spacers.add(start_idx - 1)
        else:
            insert_empty_before.add(start_idx)

        # Проверяем, не следует ли сразу за рисунком заголовок
        next_non_empty_pt = None
        probe_i = end_idx + 1
        while probe_i < n:
            pt = classified_items[probe_i][2]
            if pt != ParagraphType.EMPTY:
                next_non_empty_pt = pt
                break
            probe_i += 1

        is_next_heading = next_non_empty_pt in (
            ParagraphType.HEADING_1,
            ParagraphType.HEADING_2,
            ParagraphType.HEADING_3,
            ParagraphType.HEADING_4,
            ParagraphType.STRUCTURAL_HEADING,
            ParagraphType.APPENDIX_HEADING
        )

        if not is_next_heading:
            if end_idx + 1 < n and classified_items[end_idx + 1][2] == ParagraphType.EMPTY:
                preserved_empty_spacers.add(end_idx + 1)
            else:
                insert_empty_after.add(end_idx)

        prev_block_end = end_idx

    # 2. Изоляция таблиц и подписей таблиц (п. 7.6 СТО)
    body_elm = doc._body._element
    first_body_p = next((item[0] for item in classified_items if item[1] != DocumentZone.TITLE_ASSIGNMENT), None)
    first_body_idx = body_elm.index(first_body_p._element) if (first_body_p is not None and first_body_p._element in body_elm) else None
    p_to_idx = {item[0]._element: idx for idx, item in enumerate(classified_items)}

    # 2a. Изоляция подписей к таблицам (1 Enter перед подписью таблицы, если не сразу за заголовком)
    for cap_idx, (cap_p, cap_zone, cap_pt, _) in enumerate(classified_items):
        if cap_pt == ParagraphType.TABLE_CAPTION and cap_zone != DocumentZone.TITLE_ASSIGNMENT:
            is_after_h = False
            for prev_i in range(cap_idx - 1, -1, -1):
                pt = classified_items[prev_i][2]
                if pt == ParagraphType.EMPTY:
                    continue
                if pt in (
                    ParagraphType.HEADING_1,
                    ParagraphType.HEADING_2,
                    ParagraphType.HEADING_3,
                    ParagraphType.HEADING_4,
                    ParagraphType.STRUCTURAL_HEADING,
                    ParagraphType.APPENDIX_HEADING
                ):
                    is_after_h = True
                break

            if not is_after_h:
                if cap_idx > 0 and (cap_idx - 1) in preserved_empty_spacers:
                    pass
                elif cap_idx > 0 and (cap_idx - 1) in insert_empty_after:
                    pass
                elif cap_idx > 0 and classified_items[cap_idx - 1][2] == ParagraphType.EMPTY:
                    preserved_empty_spacers.add(cap_idx - 1)
                else:
                    insert_empty_before.add(cap_idx)

    # 2b. Изоляция таблиц снизу: ровно 1 пустой абзац (Enter) после таблицы перед следующим текстом (п. 7.6 СТО)
    # Если за таблицей сразу следует заголовок, пустой Enter не вставляется (отделение дает space_before заголовка)
    for table in doc.tables:
        tbl_elm = table._element
        if tbl_elm.getparent() is not body_elm:
            continue
        if first_body_idx is not None and body_elm.index(tbl_elm) < first_body_idx:
            continue

        # Ищем первый непустой абзац после таблицы
        cand_elm = tbl_elm.getnext()
        next_non_empty_pt = None
        while cand_elm is not None:
            if cand_elm in p_to_idx:
                pt = classified_items[p_to_idx[cand_elm]][2]
                if pt != ParagraphType.EMPTY:
                    next_non_empty_pt = pt
                    break
            elif cand_elm.tag.endswith('tbl') or cand_elm.tag.endswith('sectPr'):
                break
            cand_elm = cand_elm.getnext()

        is_next_heading = next_non_empty_pt in (
            ParagraphType.HEADING_1,
            ParagraphType.HEADING_2,
            ParagraphType.HEADING_3,
            ParagraphType.HEADING_4,
            ParagraphType.STRUCTURAL_HEADING,
            ParagraphType.APPENDIX_HEADING
        )

        if not is_next_heading:
            next_elm = tbl_elm.getnext()
            if next_elm is not None and next_elm in p_to_idx:
                next_idx = p_to_idx[next_elm]
                if classified_items[next_idx][2] == ParagraphType.EMPTY:
                    preserved_empty_spacers.add(next_idx)
                else:
                    insert_empty_before.add(next_idx)
            elif next_elm is None or next_elm.tag.endswith('sectPr') or next_elm.tag.endswith('tbl'):
                # Последняя таблица в секции/документе или две таблицы подряд
                new_p_elm = OxmlElement('w:p')
                tbl_elm.addnext(new_p_elm)
                spacer = Paragraph(new_p_elm, doc)
                try:
                    spacer.style = get_or_create_style(doc, 'Normal')
                except Exception:
                    debug_exception()
                    pass
                spacer.paragraph_format.space_before = Pt(0)
                spacer.paragraph_format.space_after = Pt(0)
                spacer.paragraph_format.line_spacing = 1.0
                spacer.paragraph_format.first_line_indent = Mm(0)
                pPr = spacer._p.get_or_add_pPr()
                rPr = pPr.find(qn('w:rPr'))
                if rPr is None:
                    rPr = OxmlElement('w:rPr')
                    pPr.append(rPr)
                sz = rPr.find(qn('w:sz'))
                if sz is None:
                    sz = OxmlElement('w:sz')
                    rPr.append(sz)
                sz.set(qn('w:val'), '28')

    current_structural_name = ""
    for idx, (p, zone, p_type, meta) in enumerate(classified_items):
        try:
            if getattr(p, '_element', None) is None or p._element.getparent() is None:
                continue
            current_width = content_width_mm(doc, p)
            if zone != DocumentZone.TOC_ABBR:
                current_structural_name = ""
            if p_type == ParagraphType.STRUCTURAL_HEADING:
                current_structural_name = meta.get('title', p.text.strip()).upper()

            # Очистка артефактных границ абзацев (w:pBdr)
            clear_paragraph_borders(p)

            # УДАЛЕНИЕ ПУСТЫХ АБЗАЦЕВ (кроме зоны титульного листа)
            if p_type == ParagraphType.EMPTY and zone != DocumentZone.TITLE_ASSIGNMENT:
                if idx in preserved_empty_spacers:
                    # Сохраняем одиночный пустой абзац как разделитель для рисунка (п. 7.7 СТО)
                    try:
                        p.style = get_or_create_style(doc, 'Normal')
                    except Exception:
                        debug_exception()
                        pass
                    replace_text(p, "")
                    for r in p.runs:
                        replace_text(r, "")
                    p.paragraph_format.space_before = Pt(0)
                    p.paragraph_format.space_after = Pt(0)
                    p.paragraph_format.line_spacing = 1.0
                    p.paragraph_format.first_line_indent = Mm(0)

                    # Принудительно выставляем кегль 14 пт (28 half-points) в rPr абзаца
                    pPr = p._p.get_or_add_pPr()
                    rPr = pPr.find(qn('w:rPr'))
                    if rPr is None:
                        rPr = OxmlElement('w:rPr')
                        pPr.append(rPr)
                    sz = rPr.find(qn('w:sz'))
                    if sz is None:
                        sz = OxmlElement('w:sz')
                        rPr.append(sz)
                    sz.set(qn('w:val'), '28')
                    continue

                is_list_p = bool(safe_xpath(p, './/w:numPr'))
                prev_is_list = (idx > 0 and bool(safe_xpath(classified_items[idx - 1][0], './/w:numPr')))
                next_is_list = (idx + 1 < len(classified_items) and bool(safe_xpath(classified_items[idx + 1][0], './/w:numPr')))

                if is_list_p or (prev_is_list and next_is_list):
                    # Схлопываем параграф в нулевой интервал для защиты списка Word
                    p.paragraph_format.space_before = Pt(0)
                    p.paragraph_format.space_after = Pt(0)
                    p.paragraph_format.line_spacing = Pt(0.1)
                    for r in p.runs:
                        replace_text(r, "")
                else:
                    remove_paragraph(p)
                continue

            # ЗОНА 1: ТИТУЛЬНЫЙ ЛИСТ И ЗАДАНИЕ
            if zone == DocumentZone.TITLE_ASSIGNMENT:
                p.paragraph_format.first_line_indent = Mm(0)
                # Город и год завершают титульный лист и всегда по центру (п. 6.2.2, формы приложений Б–М), в т.ч. без Word COM
                from .validation_helpers import read_visible_text
                if RE_CITY_YEAR.fullmatch(read_visible_text(p).strip()):
                    from .page_layout import section_for_block
                    from .title_layout import pin_title_city_year, ensure_title_anchor
                    pin_title_city_year(p, section_for_block(doc, p))
                    ensure_title_anchor(p)
                for run in p.runs:
                    cur_size = run.font.size.pt if (run.font and run.font.size) else None
                    cur_bold = run.font.bold if run.font else None
                    set_run_fonts(run, font_name=cfg.PRIMARY_FONT, size_pt=cur_size, bold=cur_bold)
                continue

            # Удаление паразитных начальных табуляций (\t, <w:tab/>) и ведущих пробелов во всех абзацах основного текста
            if p_type not in (ParagraphType.CODE_BLOCK, ParagraphType.FORMULA):
                strip_leading_tabs_and_spaces(p)

            # Вставка пустого абзаца-разделителя (Enter) перед элементом
            if idx in insert_empty_before:
                create_empty_spacer(p, 'before', doc)

            if p._p in table_unit_nodes:
                p.style = get_or_create_style(doc, 'Normal')
                p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
                pf = p.paragraph_format
                pf.first_line_indent = pf.left_indent = pf.right_indent = Mm(0)
                pf.space_before = pf.space_after = Pt(0)
                pf.line_spacing = 1.0
                pf.keep_with_next = True
                for run in p.runs:
                    set_run_fonts(run, font_name=cfg.PRIMARY_FONT, size_pt=cfg.FONT_SIZE_TABLE_TITLE, bold=False)
                continue

            # Рисунок с подписью в одном абзаце (Shift+Enter)
            if p_type == ParagraphType.DRAWING_WITH_CAPTION:
                clamp_drawing_width(p, current_width, max_height_mm=figure_height_limit(doc, p))

                write_figure_caption(p, meta.get('number', '1'), meta.get('title', ''), meta.get('sheet'))
                p.style = get_or_create_style(doc, 'Normal')
                for tag in ('w:numPr', 'w:outlineLvl'):
                    node = p._p.get_or_add_pPr().find(qn(tag))
                    if node is not None:
                        node.getparent().remove(node)

                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                p.paragraph_format.first_line_indent = Mm(0)
                p.paragraph_format.space_before = Pt(0)
                p.paragraph_format.space_after = Pt(0)
                p.paragraph_format.line_spacing = 1.0
                p.paragraph_format.keep_together = True
                p.paragraph_format.keep_with_next = False
                if idx in insert_empty_after:
                    create_empty_spacer(p, 'after', doc)
                continue

            # Рисунки (абзацы только с изображением)
            if has_drawing(p):
                clamp_drawing_width(p, current_width, max_height_mm=figure_height_limit(doc, p))

                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                p.paragraph_format.first_line_indent = Mm(0)
                p.paragraph_format.space_before = Pt(0)
                p.paragraph_format.space_after = Pt(0)
                p.paragraph_format.line_spacing = 1.0
                p.paragraph_format.keep_with_next = True

                if idx in insert_empty_after:
                    create_empty_spacer(p, 'after', doc)
                continue

            # ЛИСТИНГИ КОДА (п. 2.1: 10 пт Consolas, 0 отступ)
            if p_type == ParagraphType.CODE_BLOCK:
                p.paragraph_format.first_line_indent = Mm(0)
                p.paragraph_format.left_indent = Mm(0)
                p.paragraph_format.line_spacing = 1.0
                p.paragraph_format.space_before = Pt(0)
                p.paragraph_format.space_after = Pt(0)
                p.alignment = WD_ALIGN_PARAGRAPH.LEFT
                for tab_elm in p._element.xpath('.//w:r/w:tab'):
                    try:
                        parent_r = tab_elm.getparent()
                        t_space = OxmlElement('w:t')
                        t_space.set(qn('xml:space'), 'preserve')
                        t_space.text = '    '
                        parent_r.insert(parent_r.index(tab_elm), t_space)
                        parent_r.remove(tab_elm)
                    except Exception:
                        debug_exception()
                        pass
                for run in p.runs:
                    set_run_fonts(run, font_name=cfg.PRIMARY_FONT, size_pt=cfg.FONT_SIZE_MAIN, bold=run.bold, italic=run.italic)
                apply_latin_italics(p, units_upright=False)
                continue

            # Структурные заголовки (ВВЕДЕНИЕ, ЗАКЛЮЧЕНИЕ, СПИСОК...)
            if p_type == ParagraphType.STRUCTURAL_HEADING:
                clean_text = clean_run_text(meta.get('title', p.text.strip())).upper().rstrip(' \\/.:;')
                current_structural_name = clean_text
                set_paragraph_text_preserve_bookmarks(p, clean_text)
                p.style = get_or_create_style(doc, 'Heading 1')
                suppress_hyphens(p)
                p.paragraph_format.line_spacing = 1.0
                p.paragraph_format.space_before = Pt(cfg.SPACING_HEADING_1_BEFORE)
                p.paragraph_format.space_after = Pt(cfg.SPACING_HEADING_1_AFTER)
                p.paragraph_format.keep_with_next = True

                # Правило 3 строк (п. 7.4.10 СТО): защита от отрыва заголовка
                for next_j in range(idx + 1, len(classified_items)):
                    nxt_p, _, nxt_pt, _ = classified_items[next_j]
                    if nxt_pt != ParagraphType.EMPTY and nxt_p.text.strip():
                        nxt_p.paragraph_format.widow_control = True
                        if len(nxt_p.text.strip()) < 300:
                            nxt_p.paragraph_format.keep_together = True
                        break

                is_lab_sec = (clean_text in getattr(cfg, 'LAB_HEADINGS_NAMES', set()) or (work_type and work_type in ('lab', 'prac')))
                p.paragraph_format.page_break_before = p._p is title_boundary or not is_lab_sec

                p.paragraph_format.left_indent = Mm(0)
                p.paragraph_format.right_indent = Mm(0)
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
                raw_h1_title = clean_run_text(meta.get('clean_title', p.text.strip())).rstrip(' \\/.:;')
                # СТО п. 6.4.1: заголовок 1 в оглавлении строчными с первой прописной, а в тексте - ПРОПИСНЫМИ через w:caps
                m_h1_text = re.match(r'^(\d+)\s+(.*)$', raw_h1_title)
                if m_h1_text:
                    h_num = m_h1_text.group(1)
                    h_body = m_h1_text.group(2).strip()
                    if h_body.isupper():
                        from .typography import sentence_case_title
                        h_body = sentence_case_title(h_body)
                    stored_title = f"{h_num} {h_body}"
                else:
                    stored_title = raw_h1_title.capitalize() if raw_h1_title.isupper() else raw_h1_title

                set_paragraph_text_preserve_bookmarks(p, stored_title)
                p.style = get_or_create_style(doc, 'Heading 1')
                suppress_hyphens(p)
                p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
                p.paragraph_format.left_indent = Mm(0)
                p.paragraph_format.right_indent = Mm(0)
                p.paragraph_format.first_line_indent = Mm(cfg.FIRST_LINE_INDENT_MM)
                p.paragraph_format.space_before = Pt(cfg.SPACING_HEADING_1_BEFORE)
                p.paragraph_format.space_after = Pt(cfg.SPACING_HEADING_1_AFTER)
                p.paragraph_format.keep_with_next = True

                # Правило 3 строк (п. 7.4.10 СТО): защита от отрыва заголовка
                for next_j in range(idx + 1, len(classified_items)):
                    nxt_p, _, nxt_pt, _ = classified_items[next_j]
                    if nxt_pt != ParagraphType.EMPTY and nxt_p.text.strip():
                        nxt_p.paragraph_format.widow_control = True
                        if len(nxt_p.text.strip()) < 300:
                            nxt_p.paragraph_format.keep_together = True
                        break

                p.paragraph_format.page_break_before = p._p is title_boundary or not (work_type and work_type in ('lab', 'prac'))
                for run in p.runs:
                    set_run_fonts(run, font_name=cfg.PRIMARY_FONT, size_pt=cfg.FONT_SIZE_MAIN, bold=True, all_caps=True)
                continue

            # ЗАГОЛОВОК 2 УРОВНЯ (1.1 Наименование или А.1)
            if p_type == ParagraphType.HEADING_2:
                clean_text = clean_run_text(meta.get('clean_title', p.text.strip()))
                set_paragraph_text_preserve_bookmarks(p, clean_text)
                p.style = get_or_create_style(doc, 'Heading 2')
                suppress_hyphens(p)
                p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
                p.paragraph_format.left_indent = Mm(0)
                p.paragraph_format.right_indent = Mm(0)
                p.paragraph_format.first_line_indent = Mm(cfg.FIRST_LINE_INDENT_MM)
                p.paragraph_format.space_before = Pt(cfg.SPACING_HEADING_2_BEFORE)
                p.paragraph_format.space_after = Pt(cfg.SPACING_HEADING_2_AFTER)
                p.paragraph_format.keep_with_next = True

                # Правило 3 строк (п. 7.4.10 СТО): защита от отрыва заголовка
                for next_j in range(idx + 1, len(classified_items)):
                    nxt_p, _, nxt_pt, _ = classified_items[next_j]
                    if nxt_pt != ParagraphType.EMPTY and nxt_p.text.strip():
                        nxt_p.paragraph_format.widow_control = True
                        if len(nxt_p.text.strip()) < 300:
                            nxt_p.paragraph_format.keep_together = True
                        break

                for run in p.runs:
                    set_run_fonts(run, font_name=cfg.PRIMARY_FONT, size_pt=cfg.FONT_SIZE_MAIN, bold=True)
                continue

            # ЗАГОЛОВОК 3 УРОВНЯ (1.1.1 Наименование или А.1.1)
            if p_type == ParagraphType.HEADING_3:
                clean_text = clean_run_text(meta.get('clean_title', p.text.strip()))
                set_paragraph_text_preserve_bookmarks(p, clean_text)
                p.style = get_or_create_style(doc, 'Heading 3')
                suppress_hyphens(p)
                p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
                p.paragraph_format.left_indent = Mm(0)
                p.paragraph_format.right_indent = Mm(0)
                p.paragraph_format.first_line_indent = Mm(cfg.FIRST_LINE_INDENT_MM)
                p.paragraph_format.space_before = Pt(getattr(cfg, 'SPACING_HEADING_3_BEFORE', cfg.SPACING_HEADING_2_BEFORE))
                p.paragraph_format.space_after = Pt(getattr(cfg, 'SPACING_HEADING_3_AFTER', cfg.SPACING_HEADING_2_AFTER))
                p.paragraph_format.keep_with_next = True

                # Правило 3 строк (п. 7.4.10 СТО)
                for next_j in range(idx + 1, len(classified_items)):
                    nxt_p, _, nxt_pt, _ = classified_items[next_j]
                    if nxt_pt != ParagraphType.EMPTY and nxt_p.text.strip():
                        nxt_p.paragraph_format.widow_control = True
                        if len(nxt_p.text.strip()) < 300:
                            nxt_p.paragraph_format.keep_together = True
                        break

                for run in p.runs:
                    set_run_fonts(run, font_name=cfg.PRIMARY_FONT, size_pt=cfg.FONT_SIZE_MAIN, bold=True)
                continue

            # ЗАГОЛОВОК 4 УРОВНЯ / ПУНКТА (1.1.1.1 Наименование, п. 7.4.11 СТО: курсив, НЕ жирный, абзацный отступ, без точки)
            if p_type == ParagraphType.HEADING_4:
                clean_text = clean_run_text(meta.get('clean_title', p.text.strip()))
                set_paragraph_text_preserve_bookmarks(p, clean_text)
                p.style = get_or_create_style(doc, 'Heading 4')
                suppress_hyphens(p)
                p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
                p.paragraph_format.left_indent = Mm(0)
                p.paragraph_format.right_indent = Mm(0)
                p.paragraph_format.first_line_indent = Mm(cfg.FIRST_LINE_INDENT_MM)
                p.paragraph_format.space_before = Pt(0)
                p.paragraph_format.space_after = Pt(0)
                p.paragraph_format.keep_with_next = True

                # Правило 3 строк (п. 7.4.10 СТО)
                for next_j in range(idx + 1, len(classified_items)):
                    nxt_p, _, nxt_pt, _ = classified_items[next_j]
                    if nxt_pt != ParagraphType.EMPTY and nxt_p.text.strip():
                        nxt_p.paragraph_format.widow_control = True
                        if len(nxt_p.text.strip()) < 300:
                            nxt_p.paragraph_format.keep_together = True
                        break
                p_pPr = getattr(p._p, 'pPr', None)
                if p_pPr is not None:
                    ol = p_pPr.find(qn('w:outlineLvl'))
                    if ol is not None:
                        p_pPr.remove(ol)
                for run in p.runs:
                    set_run_fonts(run, font_name=cfg.PRIMARY_FONT, size_pt=cfg.FONT_SIZE_MAIN, bold=False, italic=True)
                continue

            # ЛИСТ-РАЗДЕЛИТЕЛЬ «ПРИЛОЖЕНИЯ» (п. 7.10.8 СТО)
            if p_type == ParagraphType.APPENDIX_SEPARATOR:
                from .page_layout import section_for_block
                section_template = copy.deepcopy(section_for_block(doc, p)._sectPr)
                set_paragraph_text_preserve_bookmarks(p, "ПРИЛОЖЕНИЯ")
                p.style = get_or_create_style(doc, 'Normal')
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                p.paragraph_format.first_line_indent = Mm(0)
                p.paragraph_format.left_indent = Mm(0)
                p.paragraph_format.right_indent = Mm(0)
                p.paragraph_format.space_before = Pt(0)
                p.paragraph_format.space_after = Pt(0)
                p.paragraph_format.line_spacing = 1.0
                p.paragraph_format.page_break_before = True

                # Изолируем предшествующую секцию документа: закрываем ее с vAlign="top",
                # чтобы вертикальное центрирование действовало строго на один лист «ПРИЛОЖЕНИЯ»
                prev_elm = p._p.getprevious()
                while prev_elm is not None and not prev_elm.tag.endswith('}p'):
                    prev_elm = prev_elm.getprevious()
                if prev_elm is not None:
                    prev_pPr = prev_elm.get_or_add_pPr()
                    prev_sectPr = prev_pPr.find(qn('w:sectPr'))
                    if prev_sectPr is None:
                        prev_sectPr = copy.deepcopy(section_template)
                        prev_pPr.append(prev_sectPr)
                    prev_type = prev_sectPr.find(qn('w:type'))
                    if prev_type is None:
                        prev_type = OxmlElement('w:type')
                        prev_sectPr.append(prev_type)
                    prev_type.set(qn('w:val'), 'nextPage')
                    prev_vAlign = prev_sectPr.find(qn('w:vAlign'))
                    if prev_vAlign is None:
                        prev_vAlign = OxmlElement('w:vAlign')
                        prev_sectPr.append(prev_vAlign)
                    prev_vAlign.set(qn('w:val'), 'top')

                # Оформляем отдельную секцию с вертикальным центрированием w:vAlign="center"
                pPr = p._p.get_or_add_pPr()
                sectPr = pPr.find(qn('w:sectPr'))
                if sectPr is None:
                    sectPr = copy.deepcopy(section_template)
                    pPr.append(sectPr)
                vAlign = sectPr.find(qn('w:vAlign'))
                if vAlign is None:
                    vAlign = OxmlElement('w:vAlign')
                    sectPr.append(vAlign)
                vAlign.set(qn('w:val'), 'center')
                type_elm = sectPr.find(qn('w:type'))
                if type_elm is None:
                    type_elm = OxmlElement('w:type')
                    sectPr.append(type_elm)
                type_elm.set(qn('w:val'), 'nextPage')

                # Пункт 7.10.8 требует именно A4 для листа-разделителя.
                # Соседние секции сохраняют свою геометрию из section_template.
                size = sectPr.find(qn('w:pgSz'))
                if size is None:
                    size = OxmlElement('w:pgSz')
                    sectPr.append(size)
                size.set(qn('w:w'), str(Mm(210).twips))
                size.set(qn('w:h'), str(Mm(297).twips))
                size.set(qn('w:orient'), 'portrait')

                # Скрываем колонтитул на листе разделителя
                titlePg = sectPr.find(qn('w:titlePg'))
                if titlePg is None:
                    titlePg = OxmlElement('w:titlePg')
                    sectPr.append(titlePg)

                for run in p.runs:
                    set_run_fonts(run, font_name=cfg.PRIMARY_FONT, size_pt=cfg.FONT_SIZE_MAIN, bold=True, all_caps=True)
                continue

            # ПРИЛОЖЕНИЕ (п. 7.10.2, 7.10.3)
            if p_type == ParagraphType.APPENDIX_HEADING:
                letter = meta.get('letter')
                status = meta.get('status', '')
                is_title = meta.get('is_appendix_title', False)
                title = clean_run_text(meta.get('title', p.text.strip()) if is_title else meta.get('title', ''))
                title = re.sub(r'[А-Яа-яЁёA-Za-z]', lambda match: match.group().upper(), title, count=1)

                if letter:
                    app_text = f"ПРИЛОЖЕНИЕ {letter}"
                    if status:
                        app_text += f"\n{clean_run_text(status)}"
                    if title:
                        app_text += f"\n{title}"
                    set_paragraph_text_preserve_bookmarks(p, app_text)
                    p.paragraph_format.page_break_before = True
                    p.paragraph_format.space_before = Pt(cfg.SPACING_HEADING_1_BEFORE)
                    p.paragraph_format.space_after = Pt(cfg.SPACING_HEADING_1_AFTER)
                    bold_flag = True
                    # Назначаем уровень структуры 1 (outlineLvl=0) по п. 6.4.1, 6.4.4 СТО для включения в TOC
                    pPr = p._p.get_or_add_pPr()
                    ol = pPr.find(qn('w:outlineLvl'))
                    if ol is None:
                        ol = OxmlElement('w:outlineLvl')
                        pPr.append(ol)
                    ol.set(qn('w:val'), '0')
                elif status:
                    set_paragraph_text_preserve_bookmarks(p, clean_run_text(status))
                    p.style = get_or_create_style(doc, 'Normal')
                    p.paragraph_format.page_break_before = False
                    p.paragraph_format.space_before = Pt(0)
                    p.paragraph_format.space_after = Pt(cfg.SPACING_HEADING_2_AFTER)
                    bold_flag = True  # СТО п. 7.10.3: статус приложения печатается полужирным шрифтом
                elif is_title:
                    set_paragraph_text_preserve_bookmarks(p, title)
                    p.style = get_or_create_style(doc, 'Normal')
                    p.paragraph_format.page_break_before = False
                    p.paragraph_format.space_before = Pt(0)
                    p.paragraph_format.space_after = Pt(cfg.SPACING_HEADING_2_AFTER)
                    bold_flag = True
                else:
                    p.paragraph_format.space_before = Pt(cfg.SPACING_HEADING_1_BEFORE)
                    p.paragraph_format.space_after = Pt(cfg.SPACING_HEADING_1_AFTER)
                    bold_flag = True

                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                p.paragraph_format.left_indent = p.paragraph_format.right_indent = Mm(0)
                p.paragraph_format.first_line_indent = Mm(0)
                p.paragraph_format.line_spacing = 1.0
                p.paragraph_format.keep_with_next = True
                for run in p.runs:
                    set_run_fonts(run, font_name=cfg.PRIMARY_FONT, size_pt=cfg.FONT_SIZE_MAIN, bold=bold_flag, all_caps=False)
                continue

            # ПОДПИСЬ ТАБЛИЦЫ (п. 1.4, 7.6.3: 12 pt, 0 cm отступ, 0 pt до/после, по ширине, keep_with_next=True, bold=False)
            if p_type == ParagraphType.TABLE_CAPTION:
                prefix = meta.get('prefix', 'Таблица')
                title = (meta.get('title') or '').strip().rstrip('.')
                # Очистка title от дублирования префиксов (Таблица 1.1 - Таблица 1.1 Название)
                title = re.sub(r'^(?:Таблица\s*(?:\d+(?:\.\d+)?|[А-ЯA-Z]\.\d+)?\s*[-—–\.:]?\s*)+', '', title, flags=re.IGNORECASE).strip()
                title = clean_run_text(title)
                caption_text = clean_run_text(f"{prefix} – {title}") if title else f"{prefix} – "
                set_paragraph_text_preserve_bookmarks(p, caption_text)
                p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
                p.style = get_or_create_style(doc, 'Normal')
                for old in list(p._p.get_or_add_pPr()):
                    if old.tag in (qn('w:numPr'), qn('w:outlineLvl')):
                        p._p.pPr.remove(old)
                p.paragraph_format.left_indent = Mm(0)
                p.paragraph_format.right_indent = Mm(0)
                p.paragraph_format.first_line_indent = Mm(0)
                p.paragraph_format.line_spacing = 1.0
                p.paragraph_format.space_before = Pt(0)
                p.paragraph_format.space_after = Pt(0)
                p.paragraph_format.keep_with_next = True

                for run in p.runs:
                    set_run_fonts(run, font_name=cfg.PRIMARY_FONT, size_pt=cfg.FONT_SIZE_TABLE_TITLE, bold=False)
                continue

            # ПОДПИСЬ РИСУНКА (п. 7.7.3: по центру, 12 пт, без точки, не жирный, 0/0 pt)
            if p_type == ParagraphType.FIGURE_CAPTION:
                number = meta.get('number', '1')
                write_figure_caption(p, number, meta.get('title') or '', meta.get('sheet'))
                p.style = get_or_create_style(doc, 'Normal')
                for tag in ('w:numPr', 'w:outlineLvl'):
                    node = p._p.get_or_add_pPr().find(qn(tag))
                    if node is not None:
                        node.getparent().remove(node)
                p.paragraph_format.page_break_before = False
                p.paragraph_format.keep_with_next = False
                p.paragraph_format.keep_together = True
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                p.paragraph_format.first_line_indent = Mm(0)
                p.paragraph_format.line_spacing = 1.0
                p.paragraph_format.space_before = Pt(0)
                p.paragraph_format.space_after = Pt(0)
                for run in p.runs:
                    set_run_fonts(run, font_name=cfg.PRIMARY_FONT, size_pt=cfg.FONT_SIZE_FIGURE_TITLE, bold=False)

                if idx in insert_empty_after:
                    create_empty_spacer(p, 'after', doc)
                continue

            # ФОРМУЛА (п. 7.5.1, 7.5.2)
            # Формула с абзацного отступа, номер строго у правого поля через знак табуляции (\t)
            if p_type == ParagraphType.FORMULA:
                # Проверка: если следующая строка - тоже формула, разделяем запятой (п. 7.5.8 СТО)
                next_is_formula = False
                for next_i in range(idx + 1, len(classified_items)):
                    cand_p, _, cand_pt, _ = classified_items[next_i]
                    if cand_pt != ParagraphType.EMPTY:
                        if cand_pt == ParagraphType.FORMULA:
                            next_is_formula = True
                        break

                if not has_omath(p):
                    # Текстовая формула: ищем номер в скобках в конце и заменяем пробелы на \t
                    m_num = re.search(r'\s*(\((?:\d+(?:\.\d+)?|[А-ЯA-Z]\.\d+)\))\s*$', p.text)
                    if m_num:
                        num_str = m_num.group(1)
                        body_text = p.text[:m_num.start()].rstrip()
                        if next_is_formula and not body_text.endswith(','):
                            body_text = body_text.rstrip(';.') + ','
                        replace_text(p, f"{body_text}\t{num_str}")
                    else:
                        if next_is_formula and not p.text.rstrip().endswith(','):
                            replace_text(p, p.text.rstrip().rstrip(';.') + ',')
                elif p.runs:
                    # Если формула набрана в OMML, а в последнем run указан её номер через пробелы
                    last_run = p.runs[-1]
                    if last_run.text and re.search(r'\(\s*(?:\d+(?:\.\d+)?|[А-Я]\.\d+)\s*\)\s*$', last_run.text):
                        replace_text(last_run, re.sub(
                            r'\s*(\(\s*(?:\d+(?:\.\d+)?|[А-Я]\.\d+)\s*\))\s*$',
                            r'\t\1',
                            last_run.text
                        ))

                p.paragraph_format.first_line_indent = Mm(cfg.FIRST_LINE_INDENT_MM)
                p.paragraph_format.line_spacing = 1.0
                p.paragraph_format.space_before = Pt(cfg.SPACING_FORMULA_BEFORE)
                p.paragraph_format.space_after = Pt(cfg.SPACING_FORMULA_AFTER)
                p.paragraph_format.left_indent = p.paragraph_format.right_indent = Mm(0)
                spacing = p._p.get_or_add_pPr().find(qn('w:spacing'))
                for attribute in ('w:beforeAutospacing', 'w:afterAutospacing', 'w:beforeLines', 'w:afterLines'):
                    spacing.attrib.pop(qn(attribute), None)
                contextual = p._p.get_or_add_pPr().find(qn('w:contextualSpacing'))
                if contextual is not None:
                    contextual.getparent().remove(contextual)
                p.alignment = WD_ALIGN_PARAGRAPH.LEFT
                add_right_tab_stop(p, current_width)

                for run in p.runs:
                    set_run_fonts(run, font_name=cfg.PRIMARY_FONT, size_pt=cfg.FONT_SIZE_MAIN, bold=run.bold, italic=run.italic)
                continue

            # ПОЯСНЕНИЕ К ФОРМУЛЕ (п. 7.5.5: со слова 'где' без отступа и без двоеточия)
            if p_type == ParagraphType.FORMULA_EXPLANATION:
                if meta.get('missing_where'):
                    replace_text(p, 'где ' + p.text.lstrip())
                p.paragraph_format.line_spacing = 1.0
                p.paragraph_format.space_before = Pt(0)
                p.paragraph_format.space_after = Pt(0)
                p.paragraph_format.first_line_indent = Mm(0)
                p.alignment = WD_ALIGN_PARAGRAPH.LEFT

                for run in p.runs:
                    if run.text:
                        # Удаление запрещенного двоеточия после 'где:' (п. 7.5.5 СТО)
                        replace_text(run, re.sub(r'^(где)\s*:\s*', r'\1 ', run.text, flags=re.IGNORECASE))
                    set_run_fonts(run, font_name=cfg.PRIMARY_FONT, size_pt=cfg.FONT_SIZE_MAIN, bold=run.bold, italic=run.italic)
                continue

            # ЗОНА СОКРАЩЕНИЙ И АННОТАЦИИ В TOC_ABBR
            if zone == DocumentZone.TOC_ABBR:
                if any(k in current_structural_name for k in ['СОКРАЩЕНИЙ', 'ОБОЗНАЧЕНИЙ']) and (' – ' in p.text or ' - ' in p.text or '\t' in p.text):
                    # Перечень сокращений (п. 7.3.3: столбец без отступа слева и без знаков препинания в конце строки)
                    t_clean = p.text.rstrip(' .;')
                    if t_clean != p.text:
                        set_paragraph_text_preserve_bookmarks(p, t_clean)
                    p.paragraph_format.first_line_indent = Mm(0)
                    p.paragraph_format.line_spacing = 1.0
                    p.paragraph_format.space_before = Pt(0)
                    p.paragraph_format.space_after = Pt(0)
                    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
                    for run in p.runs:
                        set_run_fonts(run, font_name=cfg.PRIMARY_FONT, size_pt=cfg.FONT_SIZE_MAIN, bold=False)
                    continue

                if current_structural_name in ('АННОТАЦИЯ', 'ABSTRACT'):
                    t_str = p.text.strip()
                    t_lower = t_str.lower()
                    # Шапка аннотации (п. 6.3.2): строки вида «...к выпускной...», тема в кавычках, ФИО автора
                    is_fio = bool(re.match(r'^[А-ЯЁ][а-яё]+(?:\s+[А-ЯЁ][а-яё]+){1,2}$', t_str)) or \
                             bool(re.match(r'^[А-ЯЁ][а-яё]+\s+[А-ЯЁ]\.\s*[А-ЯЁ]\.?$', t_str))
                    is_header_meta = any(k in t_lower for k in ['к выпускной', 'к бакалаврской', 'к магистерской', 'к дипломн', 'к курсов', 'к научно', 'автор', 'студент', 'выполнил', 'обучающ']) or \
                                     (t_str.startswith(('«', '"', '“')) and t_str.endswith(('»', '"', '”')) and len(t_str) < 150) or \
                                     is_fio or \
                                     (p.runs and all(r.bold for r in p.runs if r.text.strip()) and len(t_str) < 100)

                    if is_header_meta:
                        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                        p.paragraph_format.first_line_indent = Mm(0)
                        p.paragraph_format.line_spacing = 1.0
                        p.paragraph_format.space_before = Pt(0)
                        p.paragraph_format.space_after = Pt(6)
                        for run in p.runs:
                            cur_b = run.bold if run.bold is not None else False
                            set_run_fonts(run, font_name=cfg.PRIMARY_FONT, size_pt=cfg.FONT_SIZE_MAIN, bold=cur_b)
                        continue

                # Раздел СОДЕРЖАНИЕ / ОГЛАВЛЕНИЕ и поля TOC (п. 6.4 СТО: сохраняем иерархию отступов)
                is_toc_section = any(k in current_structural_name for k in ['СОДЕРЖАНИЕ', 'ОГЛАВЛЕНИЕ']) or \
                                 'toc' in (getattr(p.style, 'name', '') or '').lower() or \
                                 bool(safe_xpath(p, './/w:fldSimple[contains(@w:instr, "TOC")] | .//w:instrText[contains(., "TOC")]'))
                if is_toc_section:
                    from .toc_checks import normalize_manual_toc_entry
                    if normalize_manual_toc_entry(p, doc, current_width):
                        continue
                    add_right_tab_stop(p, current_width, leader='dot')
                    p.paragraph_format.line_spacing = 1.0
                    p.paragraph_format.space_before = Pt(0)
                    p.paragraph_format.space_after = Pt(0)
                    for run in p.runs:
                        set_run_fonts(run, font_name=cfg.PRIMARY_FONT, size_pt=cfg.FONT_SIZE_MAIN, bold=run.bold)
                    continue

            # ЗОНА ЛИТЕРАТУРЫ (п. 7.9.2: абзацный отступ 1.25 см)
            if zone == DocumentZone.REFERENCES:
                process_paragraph_typography(p, is_code=False, is_references=True)
                p.paragraph_format.line_spacing = 1.0
                p.paragraph_format.space_before = Pt(0)
                p.paragraph_format.space_after = Pt(0)
                p.paragraph_format.left_indent = Mm(0)
                p.paragraph_format.right_indent = Mm(0)
                p.paragraph_format.first_line_indent = Mm(cfg.FIRST_LINE_INDENT_MM)
                p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

                for run in p.runs:
                    set_run_fonts(run, font_name=cfg.PRIMARY_FONT, size_pt=cfg.FONT_SIZE_MAIN, bold=run.bold, italic=run.italic)
                continue

            # СТАНДАРТНЫЙ ТЕКСТ (в зоне BODY и APPENDIX)
            # СТО п. 7.1.2: полужирное и курсивное начертание допускается для определений и выводов
            process_paragraph_typography(p, is_code=False)
            p.paragraph_format.line_spacing = 1.0
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            is_list_p = is_list_paragraph(p)
            if not is_list_p:
                # У пунктов списка отступы задаёт нумерация: left=0 при сохранившемся hanging
                # вынес бы первую строку левее поля.
                p.paragraph_format.left_indent = Mm(0)
                p.paragraph_format.right_indent = Mm(0)

            # СТО п. 7.4.12: нормализация перечислений (– ...)
            # Заменяем ^[-–—•*][	\s]+ на '– ', сбрасываем <w:numPr>,
            # выставляем first_line_indent = 1.25 см и left_indent = 0
            m_dash_list = re.match(r'^\s*[-–—•*][\t\s\u00A0]+(.*)$', p.text, re.DOTALL)
            if m_dash_list:
                rest_text = m_dash_list.group(1).lstrip('\t ')
                pPr = getattr(p._p, 'pPr', None)
                if pPr is not None:
                    numPr = pPr.find(qn('w:numPr'))
                    if numPr is not None:
                        pPr.remove(numPr)
                for ch in list(p._p):
                    if ch.tag.endswith('tab'):
                        p._p.remove(ch)
                for r in p.runs:
                    for ch in list(r._r):
                        if ch.tag.endswith('tab'):
                            r._r.remove(ch)
                set_paragraph_text_preserve_bookmarks(p, f"–\u00A0{rest_text}")
                p.paragraph_format.first_line_indent = Mm(cfg.FIRST_LINE_INDENT_MM)
                p.paragraph_format.left_indent = Mm(0)
                p.paragraph_format.right_indent = Mm(0)
                p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
                for run in p.runs:
                    set_run_fonts(run, font_name=cfg.PRIMARY_FONT, size_pt=cfg.FONT_SIZE_MAIN, bold=run.bold, italic=run.italic)
                apply_latin_italics(p)
                continue

            # СТО п. 7.4.12: набранные перечисления а) и вложенные 1)
            m_alpha_list = re.match(r'^\s*([а-яё]\))\s*(.*)$', p.text, re.DOTALL)
            m_num_list = re.match(r'^\s*(\d+[\.\)])[\s\t\u00A0]+(.*)$', p.text, re.DOTALL)
            if m_alpha_list or m_num_list:
                # Удаляем паразитные внутренние теги <w:tab/> после скобки (СТО п. 7.4.12)
                for tab_elm in p._p.xpath('.//w:r/w:tab'):
                    try:
                        tab_elm.getparent().remove(tab_elm)
                    except Exception:
                        debug_exception()
                        pass

                marker = m_alpha_list.group(1) if m_alpha_list else m_num_list.group(1)
                # Заменяем пробельные символы / табы между а) / 1) и текстом на один неразрывный пробел \u00A0
                marker_found = False
                for r in p.runs:
                    if not marker_found and marker in r.text:
                        replace_text(r, re.sub(rf'^\s*{re.escape(marker)}[\s\t\u00A0]*', f'{marker}\u00A0', r.text))
                        marker_found = True
                    elif marker_found:
                        replace_text(r, r.text.lstrip(' \t\u00A0'))
                        break

                if m_alpha_list or (m_num_list and m_num_list.group(1).endswith('.')):
                    p.paragraph_format.first_line_indent = Mm(cfg.FIRST_LINE_INDENT_MM)
                    p.paragraph_format.left_indent = Mm(0)
                    p.paragraph_format.right_indent = Mm(0)
                    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
                    for run in p.runs:
                        set_run_fonts(run, font_name=cfg.PRIMARY_FONT, size_pt=cfg.FONT_SIZE_MAIN, bold=run.bold, italic=run.italic)
                    apply_latin_italics(p)
                    continue
                else:
                    # Вложенные 1) смещаются на 3–4 знака вправо (~8 мм)
                    p.paragraph_format.first_line_indent = Mm(cfg.FIRST_LINE_INDENT_MM)
                    p.paragraph_format.left_indent = Mm(8.0)
                    p.paragraph_format.right_indent = Mm(0)
                    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
                    for run in p.runs:
                        set_run_fonts(run, font_name=cfg.PRIMARY_FONT, size_pt=cfg.FONT_SIZE_MAIN, bold=run.bold, italic=run.italic)
                    apply_latin_italics(p)
                    continue


            # Для списков Word (прямых numPr и стилевых) удаляем паразитные <w:tab/> и сохраняем висячий отступ
            if is_list_p:
                for tab_elm in p._p.xpath('.//w:r/w:tab'):
                    try:
                        tab_elm.getparent().remove(tab_elm)
                    except Exception:
                        debug_exception()
                        pass
            else:
                p.paragraph_format.first_line_indent = Mm(cfg.FIRST_LINE_INDENT_MM)
                p.paragraph_format.left_indent = p.paragraph_format.right_indent = Mm(0)
            p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

            for run in p.runs:
                set_run_fonts(run, font_name=cfg.PRIMARY_FONT, size_pt=cfg.FONT_SIZE_MAIN, bold=run.bold, italic=run.italic)

            # Выделение латиницы курсивом (вызывается последним, с защитой гиперссылок и индексов)
            apply_latin_italics(p)

        except Exception as err:
            debug_exception()
            print(f"[!] Предупреждение: абзац {idx} пропущен из-за ошибки: {err}")

    if title_boundary is not None and title_boundary.getparent() is not None:
        Paragraph(title_boundary, doc._body).paragraph_format.page_break_before = True


def replace_title_page(doc: Document, template_type: str, report=None, title_info=None):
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
            debug_exception()
            pass

    if not os.path.exists(template_path):
        return

    tpl_doc = Document(template_path)
    if not tpl_doc.paragraphs:
        return

    # Ищем границу титульного листа:
    # 1. Сначала ищем строку года в нижней части титульного листа (СТО п. 6.2.2 и формы приложений Б–М: город и год завершают титул)
    # 2. Если год найден, титул заканчивается на строке года, а первый сохраняемый абзац — следующий непустой.
    # 3. Если года нет, ищем границу по разрывам секции/страницы и маркерам структуры.
    first_kept_p = None
    first_kept_elm = None
    body_elm = doc._body._element
    try:
        from .classifier import structural_title
    except ImportError:
        debug_exception()
        from sto.classifier import structural_title

    year_idx = -1
    for i, p in enumerate(doc.paragraphs):
        from .validation_helpers import read_visible_text
        t = read_visible_text(p).strip()
        t_upper = t.upper()
        if (re.match(r'^(?:(?:ИНДИВИДУАЛЬНОЕ|ТЕХНИЧЕСКОЕ)\s+)?ЗАДАНИЕ(?:\s|$)', t_upper)
                or structural_title(p) is not None):
            break
        # Город и год внизу титульного листа (например "Красноярск 2024", "г. Красноярск, 2026 г.", "Красноярск – 20__")
        if RE_CITY_YEAR.fullmatch(t) and i >= 2:
            year_idx = i
            break

    if year_idx != -1:
        city_node = doc.paragraphs[year_idx]._p
        for node in list(body_elm)[body_elm.index(city_node) + 1:]:
            if node.tag == qn('w:sectPr'):
                continue
            if node.tag == qn('w:p'):
                cand = Paragraph(node, doc._body)
                # Примечание бланка ВКР закреплено ниже города и относится к титулу.
                if (node.xpath('./w:pPr/w:framePr')
                        and cand.text.startswith('* Указываются')):
                    continue
                if not cand.text.strip() and not node.xpath('.//w:drawing | .//w:pict | .//w:object'):
                    continue
                first_kept_p = cand
            first_kept_elm = node
            if first_kept_elm is not None:
                break
    else:
        for i, p in enumerate(doc.paragraphs):
            t = p.text.strip().upper()

            # 1. Проверяем разрыв секции (w:sectPr) на уровне абзаца
            if safe_xpath(p, './/w:sectPr') and i >= 2:
                if i + 1 < len(doc.paragraphs):
                    first_kept_p = doc.paragraphs[i + 1]
                    break

            # 2. Проверяем явный разрыв страницы в абзаце
            if safe_xpath(p, './/w:br[@w:type="page"]') and i >= 2:
                if i + 1 < len(doc.paragraphs):
                    first_kept_p = doc.paragraphs[i + 1]
                    break

            # 3. Абзац с page_break_before (начало новой страницы)
            if p.paragraph_format.page_break_before and i >= 2:
                first_kept_p = p
                break

            # 4. Бланк задания (СТО п. 5.7: подшивается после титульного листа)
            if re.search(r'\bЗАДАНИЕ\b', t) and any(w in t for w in ['КВАЛИФИКАЦИОННУЮ', 'ВКР', 'РАБОТУ', 'ПРОЕКТ', 'ДИПЛОМН', 'ТЕМА']):
                first_kept_p = p
                break

            # 5. Первый структурный заголовок (АННОТАЦИЯ, СОДЕРЖАНИЕ, ВВЕДЕНИЕ...)
            st = structural_title(p)
            if st is not None:
                first_kept_p = p
                break

            # 6. Первый нумерованный раздел (Глава 1 / 1 НАИМЕНОВАНИЕ)
            if re.match(r'^(?:Глава|Раздел)?\s*[1-9]\d*\.?\s+[А-ЯЁ]', t):
                first_kept_p = p
                break

    if first_kept_p is not None:
        first_kept_elm = first_kept_p._p
    if first_kept_elm is None and year_idx == -1:
        if title_info is not None:
            raise ValueError('Не удалось определить границу титула для заполнения из JSON')
        return

    if template_type in ('lab', 'prac'):
        from .title_data import transfer_lab_title_details
        filled = transfer_lab_title_details(doc, tpl_doc, first_kept_elm)
        if filled and report is not None:
            report.add_auto_fixed('При замене титула перенесены исходные реквизиты: ' + ', '.join(filled))

    if title_info is not None:
        from .title_info import fill_title_info
        filled = fill_title_info(tpl_doc, title_info, template_type)
        if filled and report is not None:
            report.add_auto_fixed('Титул заполнен из JSON: ' + ', '.join(filled))
        if report is not None:
            supplied = {f'{key}.{name}' if isinstance(value, dict) else key
                        for key, value in title_info.items()
                        for name in (value if isinstance(value, dict) else ('',))}
            unused = sorted(supplied - set(filled))
            if unused:
                report.add_warning('Поля JSON не использованы в выбранном титуле: ' + ', '.join(unused))

    # Таблица может быть первым блоком основной части: сохраняем её целиком
    # и даём ей отдельную страницу без добавления видимого заголовка.
    if first_kept_elm is not None and first_kept_p is None:
        node = OxmlElement('w:p')
        first_kept_elm.addprevious(node)
        first_kept_p = Paragraph(node, doc._body)
        pf = first_kept_p.paragraph_format
        pf.space_before = pf.space_after = Pt(0)
        pf.line_spacing = Pt(1)
        pf.keep_with_next = True
        set_run_fonts(first_kept_p.add_run(), cfg.PRIMARY_FONT, 1)
        first_kept_elm = node

    # Удаляем параграфы (<w:p>) и таблицы (<w:tbl>) ТОЛЬКО титульного листа (до границы)
    if first_kept_elm is not None and first_kept_elm in body_elm:
        for child in list(body_elm):
            if child == first_kept_elm:
                break
            if child.tag.endswith('p') or child.tag.endswith('tbl'):
                body_elm.remove(child)
    else:
        for child in list(body_elm):
            if child.tag.endswith('sectPr'):
                continue
            body_elm.remove(child)

    # Закладки нового бланка не должны повторять ID закладок основной части.
    used_ids = [int(node.get(qn('w:id'))) for node in body_elm.xpath('.//w:bookmarkStart')
                if (node.get(qn('w:id')) or '').isdigit()]
    next_id = max(used_ids, default=-1) + 1
    bookmark_ids = {}
    for node in tpl_doc._element.xpath('.//w:bookmarkStart'):
        old_id = node.get(qn('w:id'))
        bookmark_ids[old_id] = str(next_id)
        node.set(qn('w:id'), str(next_id))
        next_id += 1
    for node in tpl_doc._element.xpath('.//w:bookmarkEnd'):
        if node.get(qn('w:id')) in bookmark_ids:
            node.set(qn('w:id'), bookmark_ids[node.get(qn('w:id'))])

    # Вставляем элементы шаблона перед первым сохраненным элементом
    for tpl_child in tpl_doc._body._element:
        if tpl_child.tag.endswith('sectPr'):
            continue
        new_child = copy.deepcopy(tpl_child)
        if first_kept_elm is not None and first_kept_elm in body_elm:
            first_kept_elm.addprevious(new_child)
        elif body_elm.sectPr is not None:
            body_elm.sectPr.addprevious(new_child)
        else:
            body_elm.append(new_child)

    # Первый абзац после титульного листа начинается с новой страницы (п. 7.2 СТО)
    if first_kept_p is not None:
        first_kept_p.paragraph_format.page_break_before = True
        doc.part._title_page_boundary = first_kept_p._p
    doc.part._standalone_title = first_kept_elm is None


def update_document_via_word_com(docx_path: str, report=None, *, complex_tables=False, fit_title=False) -> bool:
    """
    Открывает документ в фоновом режиме через MS Word COM на Windows,
    обновляет оглавление (TOC) и все поля (нумерацию страниц, сноски, ссылки),
    настраивает многостраничные таблицы (повтор шапки, запрет разрыва строк и вставка
    «Продолжение таблицы N» / «Окончание таблицы N» по п. 7.6.10 СТО) и сохраняет документ.
    """
    import platform
    if platform.system() != 'Windows':
        return False

    word, doc_com, pythoncom = None, None, None
    initialized = False
    try:
        import win32com.client as win32
        import pythoncom
        pythoncom.CoInitialize()
        initialized = True
        word = win32.DispatchEx('Word.Application')
        from .word_layout import configure_word_automation
        configure_word_automation(word)
        abs_path = os.path.abspath(docx_path)
        doc_com = word.Documents.Open(abs_path)
        # В Web/Draft скрытое окно Word может отдавать одну страницу в Range.Information.
        doc_com.ActiveWindow.View.Type = 3  # wdPrintView
        doc_com.Repaginate()
        debug(f'Word {word.Version}: включена разметка страницы, выполнена переразбивка')

        # 1. Обновление полей и оглавления
        from .word_layout import update_word_fields
        update_word_fields(doc_com)
        for toc in doc_com.TablesOfContents:
            toc.Update()

        if fit_title:
            from .title_fit import fit_title_via_word
            fit_title_via_word(doc_com, report)

        # 1b. Контроль нижней строки титула без изменения его абзацев и таблиц.
        try:
            from .title_layout import normalize_title_city_via_word
            normalize_title_city_via_word(doc_com, report)
        except Exception:
            debug_exception()
            pass

        # Разрезание через XML сохраняет всю шапку и отношения пакета.
        from .word_layout import paginate_tables, update_page_statistics
        if report is not None:
            from .word_checks import compact_project_first_section
            compact_project_first_section(doc_com, report)
        pagination_options = {'complex_tables': True} if complex_tables else {}
        for warning in paginate_tables(doc_com, **pagination_options):
            if report is not None:
                report.add_warning(warning)
        wdActiveEndPageNumber = 3

        # 3. Лист-разделитель ПРИЛОЖЕНИЯ (п. 7.10.8): центрирование, удаление колонтитула и коррекция нумерации
        try:
            for s_i in range(1, doc_com.Sections.Count + 1):
                sec = doc_com.Sections(s_i)
                sec_txt = sec.Range.Text.strip()
                if (sec_txt == "ПРИЛОЖЕНИЯ" or sec_txt.startswith("ПРИЛОЖЕНИЯ\r")) and sec.Range.Paragraphs.Count <= 3:
                    sec.PageSetup.VerticalAlignment = 1  # Вертикальное выравнивание по центру страницы
                    sec.Headers(1).LinkToPrevious = False
                    sec.Footers(1).LinkToPrevious = False
                    sec.Footers(1).Range.Text = ""
                    if s_i < doc_com.Sections.Count:
                        next_sec = doc_com.Sections(s_i + 1)
                        try:
                            p_num = sec.Range.Information(wdActiveEndPageNumber)
                            next_sec.Headers(1).PageNumbers.RestartNumberingAtSection = True
                            next_sec.Headers(1).PageNumbers.StartingNumber = p_num
                        except Exception:
                            debug_exception()
                            pass
        except Exception:
            debug_exception()
            pass

        if report is not None:
            update_page_statistics(doc_com, report)
            try:
                from .word_checks import check_word_layout
                check_word_layout(doc_com, report, report.work_type)
            except Exception as layout_error:
                debug_exception()
                report.stats['layout_checked'] = False
                report.add_warning(f'Не удалось завершить проверку фактической вёрстки Word ({type(layout_error).__name__}: {layout_error}); проверьте итоговые страницы вручную')
        doc_com.Save()
        return True
    except Exception:
        debug_exception()
        if report is not None:
            report.stats['pages_count'] = None
            report.stats['layout_checked'] = False
            report.auto_fixed = [msg for msg in report.auto_fixed if not msg.startswith('КП/ДП: резерв 60 мм')]
        return False
    finally:
        if doc_com is not None:
            try:
                doc_com.Close(SaveChanges=0)
            except Exception:
                debug_exception()
        if word is not None:
            try:
                word.Quit()
            except Exception:
                debug_exception()
        if initialized:
            pythoncom.CoUninitialize()


def process_docx_document(
    input_path: str,
    output_path: str,
    work_type: str = None,
    update_word: bool = True,
    shrink_tables: bool = False,
    keep_table_header_bold: bool = False,
    replace_title: str = None,
    project_info: dict = None,
    inline_figures: bool = False,
    project_frame: str = 'standard',
    project_standard: str = 'eskd',
    bib_reorder: str = None,
    title_info: dict = None,
    complex_tables: bool = False,
    fit_title: bool = False,
    renumber_appendices: bool = False,
    figure_layout: dict = None,
    auto_layout: bool = True
) -> object:
    """
    Основная точка входа: выполняет валидацию ДО мутаций и форматирует документ.
    - work_type: тип работы по Таблице 5.1 СТО (bachelor, master, kp, kr, report, referat, esse)
    - update_word: автоматическое обновление полей и TOC через Word COM
    - auto_layout: автоматически включать подгонку размеченного титула и перенос вложенных таблиц
    - shrink_tables: сжатие шрифта таблиц до 10 пт
    - keep_table_header_bold: сохранение полужирного начертания шапки таблицы
    - replace_title: замена титульного листа на эталонный шаблон
    - project_info: реквизиты основных надписей ЕСКД для kp/dp (dict строк)
    - project_frame: standard или uploaded (обезличенный встроенный образец, A4)
    - project_standard: eskd (формы 1/3) или spds (формы 2/4)
    - bib_reorder: явная согласованная перестановка источников и текстовых отсылок
    - title_info: реквизиты титульного листа; применяется с replace_title
    """
    if title_info is not None:
        if not replace_title:
            raise ValueError('title_info применяется только с replace_title')
        from .title_info import validate_title_info
        title_info = validate_title_info(title_info)
    if project_frame not in ('standard', 'uploaded'):
        raise ValueError('project_frame: ожидается standard или uploaded')
    if project_standard not in ('eskd', 'spds'):
        raise ValueError('project_standard: ожидается eskd или spds')
    if project_standard == 'spds' and (work_type not in ('kp', 'dp') or project_frame != 'standard'):
        raise ValueError('СПДС требует --type kp/dp и встроенную рамку standard')
    if project_frame != 'standard' and work_type not in ('kp', 'dp'):
        raise ValueError('project_frame uploaded применяется только к КП/ДП')
    doc = Document(input_path)
    from .decorations import decoration_nodes
    decorations_before = sum(1 for _ in decoration_nodes(doc))
    debug(f'Обработка DOCX: {input_path} -> {output_path}; тип={work_type}, Word COM={update_word}')

    # Классификатор разворачивает автонумерацию; проверяем отдельную копию,
    # чтобы отчет отражал оригинал до замены титула, стилей, полей и таблиц.
    original = copy.deepcopy(doc)
    report = validate_document(original, analyze_document_zones(original, work_type=work_type), work_type=work_type)
    report.project_standard = project_standard
    original_scopes = dict(zip(original._element.iter(qn('w:p')), doc._element.iter(qn('w:p'))))
    original_scopes.update(zip((s._sectPr for s in original.sections), (s._sectPr for s in doc.sections)))
    report._proposals = [(rule, original_scopes.get(scope, scope), msg) for rule, scope, msg in report._proposals]
    initial_warning_count = len(report.warnings)
    from .project_layout import PROJECT_TYPES, INFO_FIELDS, apply_project_layout

    # 1. Замена титульного листа на эталонный (при запросе)
    if replace_title:
        replace_title_page(doc, replace_title, report=report, title_info=title_info)

    from .text_layout import preserve_code_roles
    preserve_code_roles(doc, analyze_document_zones(doc, work_type=work_type))

    if renumber_appendices:
        from .appendix_reorder import renumber_appendices as reorder_appendices
        reorder_appendices(doc, report)

    if figure_layout is not None:
        from .figure_layout import apply_figure_layout
        apply_figure_layout(doc, figure_layout, report)

    # 2. Настройка геометрии полей и нижнего колонтитула (12 pt)
    setup_page_geometry_and_footers(doc)

    # 2b. Сшивание ранее разорванных таблиц
    merge_split_tables(doc)

    # 2c. Защита параметров абзацев и таблиц титульного листа и задания от Normal
    protect_title_assignment_paragraphs(doc, work_type=work_type)

    # 2d. Разделение абзацев с мягкими переносами <w:br/> перед кодовыми конструкциями
    split_paragraphs_on_code_soft_breaks(doc, work_type=work_type)

    from .figures import separate_picture_from_text
    separate_picture_from_text(doc, analyze_document_zones(doc, work_type=work_type), inline_figures, report)
    from .embedded_captions import normalize_embedded_captions
    normalize_embedded_captions(doc, analyze_document_zones(doc, work_type=work_type), report)

    # 2e. Автоматическое обнаружение и подписание неподписанных таблиц и рисунков (N + 1)
    uncaptioned_tables, uncaptioned_figures = ensure_captions_for_tables_and_figures(doc, work_type=work_type)
    doc._uncaptioned_tables = uncaptioned_tables
    doc._uncaptioned_figures = uncaptioned_figures
    for recovery in getattr(doc.part, '_caption_recoveries', []):
        report.add_auto_fixed(recovery)
    for kind, numbers in (('Таблица', uncaptioned_tables), ('Рисунок', uncaptioned_figures)):
        for number in numbers:
            report.add_warning(f'{kind} {number}: автоматически добавлена подпись без наименования; заполните ее по содержанию объекта')
            report.add_auto_fixed(f'Автоматически вставлена подпись «{kind} {number}»')

    # 2f. Распознавание заголовков 1, 1.1, 1.1.1, созданных через автонумерацию Word (<w:numPr>)
    expand_word_auto_numbered_headings(doc)

    # 3. Анализ исходных стилей до их изменения и настройка шрифта.
    from .text_layout import preserve_frontmatter_spacing, normalize_configured_styles
    classified_items = analyze_document_zones(doc, work_type=work_type)
    preserve_frontmatter_spacing(doc, classified_items)
    configure_document_styles(doc)
    normalize_configured_styles(doc)

    # 4. Согласованная перестановка источников и повторный анализ при изменении.
    if bib_reorder:
        from .bib_reorder import reorder_bibliography
        if reorder_bibliography(doc, classified_items, bib_reorder, report):
            classified_items = analyze_document_zones(doc, work_type=work_type)

    from .reference_lists import normalize_reference_lists
    from .figures import normalize_floating_figures
    normalize_reference_lists(doc, classified_items, report)
    normalize_floating_figures(classified_items, inline_figures, report)
    project_first = None
    if work_type in PROJECT_TYPES and not getattr(doc.part, '_standalone_title', False):
        project_first = apply_project_layout(doc, classified_items, project_info, frame=project_frame, standard=project_standard)

    # Исходное состояние уже проверено до любых преобразований.

    # 6. Форматирование таблиц (полная сетка + двойная линия под шапкой)
    format_tables(doc, shrink_tables=shrink_tables, keep_table_header_bold=keep_table_header_bold, work_type=work_type)

    from .formula_layout import ensure_formula_numbers, normalize_formula_breaks, normalize_math_separators
    if ensure_formula_numbers(doc, classified_items, report):
        classified_items = analyze_document_zones(doc, work_type=work_type)
    normalize_formula_breaks(classified_items, report)
    normalize_math_separators(classified_items, report)

    # 7. Форматирование абзацев по зонам + удаление паразитных пустых строк
    format_paragraphs(doc, classified_items, work_type=work_type)
    from .formulas import finalize_formula_blocks
    finalize_formula_blocks(doc, classified_items)
    from .figures import keep_figure_captions_together
    keep_figure_captions_together(doc, [p for p, zone, _, _ in classified_items
                                      if zone in (DocumentZone.BODY, DocumentZone.APPENDIX)
                                      and p._p is not None and p._p.getparent() is not None])
    for p, zone, kind, _ in classified_items:
        if zone in (DocumentZone.BODY, DocumentZone.APPENDIX) and p._element is not None and p._element.getparent() is not None:
            if kind not in (ParagraphType.CODE_BLOCK, ParagraphType.FORMULA):
                correct_homoglyphs(p)
            apply_latin_italics(p, units_upright=kind != ParagraphType.CODE_BLOCK)

    # 8. Нормализация списков (короткое тире –) и сносок (10 pt) по п. 7.4.12, 7.8.3 СТО
    from .abbreviations import normalize_abbreviations
    normalize_abbreviations(doc, classified_items, report)
    from .annotations import normalize_annotations
    normalize_annotations(doc, classified_items, report)
    from .table_checks import normalize_table_footnotes
    normalize_table_footnotes(doc, classified_items, report)
    from .text_layout import normalize_text_overrides
    normalize_text_overrides(doc, classified_items, shrink_tables, keep_table_header_bold)
    from .decorations import clear_decorations
    cleared = clear_decorations(doc)
    if cleared or decorations_before:
        report.add_auto_fixed(f'Нормализованы фон, маркер, цвет и посторонние эффекты оформления; исходных элементов: {decorations_before}, дополнительно очищено: {cleared}. Допустимые полужирный и курсив сохранены')
    normalize_numbering_bullet_markers(doc)
    for warning in format_footnotes_xml(doc):
        report.add_warning(warning)

    if project_first is not None:
        project_first.paragraph_format.page_break_before = False
        if project_frame == 'uploaded':
            report.add_warning('КП/ДП: использован обезличенный пользовательский образец рамки; проверьте первый и последующие листы в Word перед печатью')
        missing = [key for key in INFO_FIELDS[:6] if not (project_info or {}).get(key)]
        if project_standard == 'spds' and not (project_info or {}).get('stage'):
            missing.append('stage')
        if missing:
            report.add_warning('Основная надпись: заполните реквизиты через --project-info: ' + ', '.join(missing))
        forms = '2/4 СПДС' if project_standard == 'spds' else '1/3 ЕСКД'
        report.add_warning(f'КП/ДП: созданы формы {forms}. Проверьте подписи, реквизиты и итоговую верстку в Word. Первый лист резервирует 60 мм, последующие листы после отделения первой секции — 35 мм.')

    for warning in dict.fromkeys(getattr(doc.part, '_text_change_warnings', [])):
        report.add_warning(warning)
    for warning in dict.fromkeys(getattr(doc.part, '_layout_warnings', [])):
        report.add_warning(warning)

    from .document_stats import collect_output_stats
    report.stats.update(collect_output_stats(doc, work_type=work_type))

    # 9. Сохранение результата
    out_dir = os.path.dirname(os.path.abspath(output_path))
    if out_dir:
        os.makedirs(out_dir, exist_ok=True)
    doc.save(output_path)
    debug(f'DOCX сохранен: {output_path}')

    # 9. Автоматическое обновление оглавления и полей через MS Word COM (на Windows)
    updated = False
    if update_word:
        from .word_layout import automatic_word_options
        com_options = automatic_word_options(doc, classified_items) if auto_layout else {}
        complex_tables = bool(complex_tables or com_options.get('complex_tables'))
        fit_title = bool(fit_title or com_options.get('fit_title'))
        if complex_tables:
            com_options['complex_tables'] = True
        if fit_title:
            com_options['fit_title'] = True
        updated = update_document_via_word_com(output_path, report=report, **com_options)
        if updated:
            if report.stats.get('pages_count') is not None:
                try:
                    from .field_cache import sync_total_page_caches
                    fixed_caches = sync_total_page_caches(output_path, report.stats['pages_count'])
                    debug(f'Word: синхронизированы cached-результаты NUMPAGES: {fixed_caches}')
                except Exception as cache_error:
                    debug_exception()
                    report.add_warning(f'Не удалось синхронизировать отображаемое число листов в полях NUMPAGES: {cache_error}')
            print("[+] Поля и оглавление обновлены через движок MS Word; замечания по таблицам указаны в отчете.")
        else:
            report.add_warning('Word COM недоступен или обновление не завершено: пагинация, оглавление и продолжения таблиц требуют ручной проверки')

    if (fit_title or complex_tables) and not updated:
        requested = ', '.join(name for name, enabled in (('Подгонка титула', fit_title),
                                                        ('Сложные таблицы', complex_tables)) if enabled)
        report.set_check(requested, 'not_checked', 'Для выполнения требуется успешное обновление в установленном Microsoft Word')
        report.add_warning(requested + ': оформление через Word не выполнено')

    # Повторно открываем именно сохранённый результат, в том числе после Word.
    result = Document(output_path)
    scope_map = dict(zip(doc._element.iter(qn('w:p')), result._element.iter(qn('w:p'))))
    scope_map.update(zip((s._sectPr for s in doc.sections), (s._sectPr for s in result.sections)))
    result_items = analyze_document_zones(result, work_type=work_type)
    checked = validate_document(result, result_items, work_type=work_type,
                                pages_count=report.stats.get('pages_count'))
    report.reconcile_fixes(checked, scope_map, conservative=updated)
    runtime_warnings = report.warnings[initial_warning_count:]
    report.warnings = list(dict.fromkeys(checked.warnings + runtime_warnings))
    report.errors = checked.errors
    report.stats.update(collect_output_stats(result, work_type=work_type))
    report.checks.update({rule: check for rule, check in checked.checks.items() if rule != 'Фактическая вёрстка Word'})
    if (cleared or decorations_before) and checked.checks['Оформление выделений']['status'] == 'checked':
        report.set_check('Оформление выделений', 'fixed', f'Исходных элементов: {decorations_before}, дополнительно очищено: {cleared}; допустимые полужирный и курсив сохранены.')
    if not updated:
        report.add_warning('Не проверено без Microsoft Word: фактическое число строк около заголовков, страницы ссылок и объектов, объём разделов в страницах')
    report.prepare_review_context(result, result_items)
    return report
