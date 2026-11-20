"""Рамка и основные надписи: ЕСКД 1/3 и СПДС 2/4 приложения Р.

Подписи и реквизиты не угадываются. Произвольные чертежи этим модулем
не оформляются. Колонтитулы закреплены относительно страницы, размеры в мм.
"""
import copy
import json

from lxml import etree
from docx.enum.table import WD_ROW_HEIGHT_RULE, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Mm, Pt

from .xml_helpers import clear_footer

PROJECT_TYPES = ('kp', 'dp')
INFO_FIELDS = ('designation', 'title', 'author', 'supervisor', 'norm_control', 'group', 'stage', 'organization')


def validate_project_info(info):
    if not isinstance(info, dict) or any(key not in INFO_FIELDS or not isinstance(value, str)
                                         for key, value in info.items()):
        raise ValueError('нужен объект со строковыми полями: ' + ', '.join(INFO_FIELDS))
    return info


def load_project_info(path):
    with open(path, encoding='utf-8-sig') as stream:
        return validate_project_info(json.load(stream))


def _field(paragraph, instruction):
    field = OxmlElement('w:fldSimple')
    field.set(qn('w:instr'), instruction)
    r = OxmlElement('w:r')
    text = OxmlElement('w:t')
    text.text = '1'
    r.append(text)
    field.append(r)
    paragraph._p.append(field)


def _stamp(footer, first, info, page_width, page_height, standard='eskd'):
    clear_footer(footer)
    widths = [7, 10, 23, 15, 10, 70, 5, 5, 5, 15, 20] if first else [7, 10, 23, 15, 10, 110, 10]
    if standard == 'spds':
        widths = [10, 10, 10, 10, 15, 10, 70, 15, 15, 20] if first else [10, 10, 10, 10, 15, 10, 110, 10]
    table = footer.add_table(rows=8 if first else 3, cols=len(widths), width=Mm(185))
    table.autofit = False
    table.alignment = WD_TABLE_ALIGNMENT.LEFT
    for col, width in zip(table.columns, widths):
        col.width = Mm(width)
    for row in table.rows:
        row.height = Mm(5)
        row.height_rule = WD_ROW_HEIGHT_RULE.EXACTLY
        for cell, width in zip(row.cells, widths):
            cell.width = Mm(width)
    pr = table._tbl.tblPr
    position = OxmlElement('w:tblpPr')
    for key, val in dict(horzAnchor='page', vertAnchor='page',
                         tblpX=str(Mm(page_width - 190).twips),
                         tblpY=str(Mm(page_height - (45 if first else 20)).twips),
                         leftFromText='0', rightFromText='0', topFromText='0', bottomFromText='0').items():
        position.set(qn('w:' + key), val)
    pr.insert(0, position)
    borders = OxmlElement('w:tblBorders')
    for side in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV'):
        border = OxmlElement('w:' + side)
        for key, val in dict(val='single', sz='4' if side.startswith('inside') else '12', color='000000').items():
            border.set(qn('w:' + key), val)
        borders.append(border)
    pr.append(borders)
    margins = OxmlElement('w:tblCellMar')
    for side in ('top', 'left', 'bottom', 'right'):
        margin = OxmlElement('w:' + side)
        margin.set(qn('w:w'), '0')
        margin.set(qn('w:type'), 'dxa')
        margins.append(margin)
    pr.append(margins)

    def box(r1, c1, r2, c2, text=''):
        cell = table.cell(r1, c1)
        if (r1, c1) != (r2, c2):
            cell = cell.merge(table.cell(r2, c2))
        cell.text = text
        return cell.paragraphs[0]

    if standard == 'spds':
        for c, label in enumerate(('Изм.', 'Кол.уч.', 'Лист', '№ док.', 'Подп.', 'Дата')):
            box(0, c, 1, c)
            box(2, c, 2, c, label)
        if first:
            for r, label, person in ((3, 'Разраб.', 'author'), (4, 'Пров.', 'supervisor'),
                                     (5, '', None), (6, 'Н. контр.', 'norm_control'), (7, '', None)):
                box(r, 0, r, 1, label)
                box(r, 2, r, 3, info.get(person, '') if person else '')
            box(0, 6, 2, 9, info.get('designation', ''))
            box(3, 6, 7, 6, info.get('title', ''))
            for c, label in ((7, 'Стадия'), (8, 'Лист'), (9, 'Листов')):
                box(3, c, 3, c, label)
            box(4, 7, 4, 7, info.get('stage', ''))
            _field(box(4, 8, 4, 8), 'PAGE')
            _field(box(4, 9, 4, 9), 'NUMPAGES')
            box(5, 7, 7, 9, info.get('organization') or info.get('group', ''))
        else:
            box(0, 6, 2, 6, info.get('designation', ''))
            box(0, 7, 0, 7, 'Лист')
            _field(box(1, 7, 2, 7), 'PAGE')
    elif first:
        for c in range(5):
            box(0, c, 1, c)
        for c, label in enumerate(('Изм.', 'Лист', '№ докум.', 'Подп.', 'Дата')):
            box(2, c, 2, c, label)
        for r, label, person in ((3, 'Разраб.', 'author'), (4, 'Пров.', 'supervisor'),
                                 (5, 'Т. контр.', None), (6, '', None), (7, 'Н. контр.', 'norm_control')):
            box(r, 0, r, 1, label)
            box(r, 2, r, 2, info.get(person, '') if person else '')
        box(0, 5, 2, 10, info.get('designation', ''))
        box(3, 5, 7, 5, info.get('title', ''))
        box(3, 6, 3, 8, 'Лит.')
        box(3, 9, 3, 9, 'Лист')
        box(3, 10, 3, 10, 'Листов')
        _field(box(4, 9, 4, 9), 'PAGE')
        _field(box(4, 10, 4, 10), 'NUMPAGES')
        box(5, 6, 7, 10, info.get('group', ''))
    else:
        for c, label in enumerate(('Изм.', 'Лист', '№ докум.', 'Подп.', 'Дата')):
            box(0, c, 1, c)
            box(2, c, 2, c, label)
        box(0, 5, 2, 5, info.get('designation', ''))
        box(0, 6, 0, 6, 'Лист')
        _field(box(1, 6, 2, 6), 'PAGE')

    for row in table.rows:
        for cell in row.cells:
            for p in cell.paragraphs:
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                pf = p.paragraph_format
                pf.space_before = pf.space_after = Pt(0)
                pf.first_line_indent = Mm(0)
                pf.line_spacing = 1.0
                for run in p.runs:
                    run.font.name = 'Liberation Serif'
                    run.font.size = Pt(8)
    # Концевой абзац колонтитула не должен создавать лишнюю высоту.
    for p in footer.paragraphs:
        p.paragraph_format.space_before = p.paragraph_format.space_after = Pt(0)
        p.paragraph_format.line_spacing = Pt(1)
        for run in p.runs:
            run.font.size = Pt(1)


def _frame(header, page_width, page_height):
    # VML поддерживается Word в колонтитулах; координаты привязаны к странице.
    ns = 'urn:schemas-microsoft-com:vml'
    p = header.paragraphs[0]
    for node in list(header._element.iter('{' + ns + '}rect')):
        if node.get('id') == 'sto-project-frame':
            node.getparent().remove(node)
    pict = OxmlElement('w:pict')
    rect = etree.SubElement(pict, '{' + ns + '}rect', nsmap={'v': ns})
    rect.set('id', 'sto-project-frame')
    rect.set('style', 'position:absolute;margin-left:20mm;margin-top:5mm;'
             f'width:{page_width - 25:g}mm;height:{page_height - 10:g}mm;z-index:-1;'
             'mso-position-horizontal-relative:page;mso-position-vertical-relative:page')
    rect.set('filled', 'f')
    rect.set('strokecolor', '#000000')
    rect.set('strokeweight', '1.5pt')
    p.add_run()._r.append(pict)


def apply_project_layout(doc, classified_items, info=None, frame='standard', standard='eskd'):
    """Отделяем титул/задание; первый лист текста — первая распознанная структура.

    Нижнее поле 60 мм резервирует место под форму 1 без зависимости от
    наличия Word для переразбивки. Для последующих секций достаточно 35 мм.
    """
    info = info or {}
    if standard not in ('eskd', 'spds') or (standard == 'spds' and frame != 'standard'):
        raise ValueError('СПДС поддерживает только встроенные формы 2/4 (--project-frame standard)')
    if frame not in ('standard', 'uploaded'):
        raise ValueError('project_frame: ожидается standard или uploaded')
    validate_project_info(info)
    first = next((p for p, zone, pt, _ in classified_items
                  if zone.value != 'TITLE_ASSIGNMENT' and pt.value != 'EMPTY'), None)
    if first is None:
        raise ValueError('Для оформления КП/ДП нужен распознаваемый заголовок начала текста (например, СОДЕРЖАНИЕ или ВВЕДЕНИЕ)')

    # Повторный запуск не добавляет еще одну секцию.
    previous = first._p.getprevious()
    if previous is not None and previous.tag == qn('w:p') and previous.find('./' + qn('w:pPr') + '/' + qn('w:sectPr')) is not None:
        pass
    elif any(element.tag == qn('w:tbl') or any((node.text or '').strip() for node in element.iter(qn('w:t')))
             or any(node.tag in (qn('w:drawing'), qn('w:pict')) for node in element.iter())
             for element in list(doc._body._element)[:doc._body._element.index(first._p)]):
        # Секция, свойства которой хранятся после first, должна остаться секцией текста.
        following = first._p.xpath('following::w:sectPr')[0]
        before = OxmlElement('w:p')
        pr = OxmlElement('w:pPr')
        before.append(pr)
        pr.append(copy.deepcopy(following))
        first._p.addprevious(before)
        # Отдельный ручной разрыв после титула теперь заменен разрывом секции.
        # Иначе сочетание двух разрывов может создать пустую страницу.
        prior = before.getprevious()
        if prior is not None and prior.tag == qn('w:p') and not ''.join(prior.xpath('.//w:t/text()')).strip():
            for br in list(prior.xpath('.//w:br[@w:type="page"]')):
                br.getparent().remove(br)
        section_type = following.find(qn('w:type'))
        if section_type is None:
            section_type = OxmlElement('w:type')
            following.insert(0, section_type)
        section_type.set(qn('w:val'), 'nextPage')

    root = doc._body._element
    first_index = root.index(first._p)
    text_sections = [s for s in doc.sections if s._sectPr.getparent() is root
                     or root.index(s._sectPr.getparent().getparent()) >= first_index]
    # Не наследуем колонтитулы текста на титул и наоборот.
    for idx, section in enumerate(text_sections):
        # При вставке разрыва sectPr клонируется вместе с r:id колонтитулов.
        # Отцепляем ссылки, иначе изменение штампа изменит и титульный лист.
        for tag in ('headerReference', 'footerReference'):
            for reference in list(section._sectPr.findall(qn('w:' + tag))):
                section._sectPr.remove(reference)
        section.header.is_linked_to_previous = False
        section.first_page_header.is_linked_to_previous = False
        section.even_page_header.is_linked_to_previous = False
        section.footer.is_linked_to_previous = False
        section.first_page_footer.is_linked_to_previous = False
        section.even_page_footer.is_linked_to_previous = False
        section.different_first_page_header_footer = idx == 0
        section.left_margin, section.right_margin = Mm(25), Mm(10)
        section.top_margin = Mm(20)
        section.bottom_margin = Mm(60 if idx == 0 else 35)
        section.header_distance = section.footer_distance = Mm(5)
        width, height = section.page_width.mm, section.page_height.mm
        _frame(section.header, width, height)
        _stamp(section.footer, False, info, width, height, standard)
        if doc.settings.odd_and_even_pages_header_footer:
            _frame(section.even_page_header, width, height)
            _stamp(section.even_page_footer, False, info, width, height, standard)
        if idx == 0:
            _frame(section.first_page_header, width, height)
            _stamp(section.first_page_footer, True, info, width, height, standard)
        if frame == 'uploaded':
            if abs(width - 210) < 1 and abs(height - 297) < 1:
                from .project_frame import apply_reference_header
                apply_reference_header(section.header, False, info)
                clear_footer(section.footer)
                if doc.settings.odd_and_even_pages_header_footer:
                    apply_reference_header(section.even_page_header, False, info)
                    clear_footer(section.even_page_footer)
                if idx == 0:
                    apply_reference_header(section.first_page_header, True, info)
                    clear_footer(section.first_page_footer)
            else:
                doc.part._layout_warnings = getattr(doc.part, '_layout_warnings', []) + [
                    'Образец uploaded поддерживает портретный A4; для другой геометрии сохранена стандартная рамка']
    first.paragraph_format.page_break_before = False
    return first
