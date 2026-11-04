"""
Генератор одностраничных титульных листов по формам Приложений Б–М
СТО 7.5.04–2019 (СибГУ им. М.Ф. Решетнева).
"""
import sys
import os

BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if BASE_DIR not in sys.path:
    sys.path.insert(0, BASE_DIR)

from sto.colors import debug_exception
from sto.title_info import mark_title_field

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT, WD_TAB_LEADER
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Mm, Pt, RGBColor

try:
    from . import config as cfg
    from .xml_helpers import set_run_fonts
except ImportError:
    debug_exception()
    from sto import config as cfg
    from sto.xml_helpers import set_run_fonts

TEMPLATES_DIR = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "templates")

TITLE_DEFINITIONS = {
    # Приложение Е (лист 58-59): Бакалаврская работа
    'bachelor': {
        'layout': 'vkr',
        'org_lines': [
            "Институт (факультет) __________________________________________________",
            "Направление ___________________________________________________________",
            "Направленность (профиль) ______________________________________________",
            "Кафедра _______________________________________________________________"
        ],
        'title': "ВЫПУСКНАЯ КВАЛИФИКАЦИОННАЯ РАБОТА",
        'subtitle': "Вид ВКР: бакалаврская работа",
        'work_label': "НАИМЕНОВАНИЕ ТЕМЫ ВКР"
    },
    # Приложение В (лист 50-51): Магистерская диссертация
    'master': {
        'layout': 'vkr',
        'org_lines': [
            "Институт (факультет) __________________________________________________",
            "Направление ___________________________________________________________",
            "Магистерская программа ________________________________________________",
            "Кафедра _______________________________________________________________"
        ],
        'title': "ВЫПУСКНАЯ КВАЛИФИКАЦИОННАЯ РАБОТА",
        'subtitle': "Вид ВКР: магистерская диссертация",
        'work_label': "НАИМЕНОВАНИЕ ТЕМЫ ВКР"
    },
    # Приложение Г / Д (лист 52-56): Дипломный проект / Дипломная работа (ВО)
    'specialist': {
        'layout': 'vkr',
        'org_lines': [
            "Институт (факультет) __________________________________________________",
            "Специальность _________________________________________________________",
            "Специализация _________________________________________________________",
            "Кафедра _______________________________________________________________"
        ],
        'title': "ВЫПУСКНАЯ КВАЛИФИКАЦИОННАЯ РАБОТА",
        'subtitle': "Вид ВКР: дипломная работа",
        'work_label': "НАИМЕНОВАНИЕ ТЕМЫ ВКР"
    },
    # Приложение Г: ВКР СПО (дипломный проект)
    'spo_project': {
        'layout': 'vkr',
        'org_lines': [
            "Аэрокосмический колледж _______________________________________________",
            "Специальность _________________________________________________________",
            "Цикловая комиссия ______________________________________________________"
        ],
        'title': "ВЫПУСКНАЯ КВАЛИФИКАЦИОННАЯ РАБОТА",
        'subtitle': "Вид ВКР: дипломный проект",
        'work_label': "НАИМЕНОВАНИЕ ТЕМЫ ВКР"
    },
    # Приложение Д: ВКР СПО (дипломная работа)
    'spo_work': {
        'layout': 'vkr',
        'org_lines': [
            "Аэрокосмический колледж _______________________________________________",
            "Специальность _________________________________________________________",
            "Цикловая комиссия ______________________________________________________"
        ],
        'title': "ВЫПУСКНАЯ КВАЛИФИКАЦИОННАЯ РАБОТА",
        'subtitle': "Вид ВКР: дипломная работа",
        'work_label': "НАИМЕНОВАНИЕ ТЕМЫ ВКР"
    },
    'spo': {
        'layout': 'vkr',
        'org_lines': [
            "Аэрокосмический колледж _______________________________________________",
            "Специальность _________________________________________________________",
            "Цикловая комиссия ______________________________________________________"
        ],
        'title': "ВЫПУСКНАЯ КВАЛИФИКАЦИОННАЯ РАБОТА",
        'subtitle': "Вид ВКР: дипломная работа (дипломный проект)",
        'work_label': "НАИМЕНОВАНИЕ ТЕМЫ ВКР"
    },
    # Приложение Б (листы 48–49): НКР аспиранта (диссертация).
    'nkr_dissertation': {
        'layout': 'vkr',
        'org_lines': [
            "Институт (факультет) __________________________________________________",
            "Направление ___________________________________________________________",
            "Направленность (профиль) ______________________________________________",
            "Кафедра _______________________________________________________________"
        ],
        'title': "НАУЧНО-КВАЛИФИКАЦИОННАЯ РАБОТА АСПИРАНТА",
        'subtitle': "",
        'work_label': "НАИМЕНОВАНИЕ ТЕМЫ ВКР",
        'consultants_note': "* Указываются названия разделов НКР и ФИО консультантов по этим разделам"
    },
    # Научный доклад об основных результатах НКР аспиранта.
    'nkr': {
        'layout': 'vkr',
        'is_nkr': True,
        'org_lines': [
            "Институт (факультет) __________________________________________________",
            "Направление подготовки _________________________________________________",
            "Направленность (профиль) ______________________________________________",
            "Кафедра _______________________________________________________________"
        ],
        'title': "НАУЧНЫЙ ДОКЛАД",
        'subtitle': "об основных результатах научно-квалификационной работы (диссертации)",
        'work_label': "ТЕМА НАУЧНОГО ДОКЛАДА"
    },
    # Приложение Ж (лист 60): Курсовой проект
    'kp': {
        'layout': 'standard',
        'title': "КУРСОВОЙ ПРОЕКТ",
        'work_label': "[тема проекта]",
        'leader_role': "Руководитель"
    },
    # Приложение Ж (лист 60): Курсовая работа
    'kr': {
        'layout': 'standard',
        'title': "КУРСОВАЯ РАБОТА",
        'work_label': "[тема работы]",
        'leader_role': "Руководитель"
    },
    # Приложение Л (лист 63): Отчет по лабораторной работе
    'lab': {
        'layout': 'standard',
        'title': "ОТЧЕТ ПО ЛАБОРАТОРНОЙ РАБОТЕ",
        'work_label': "[тема]",
        'leader_role': "Преподаватель"
    },
    # Приложение Л (лист 63): Отчет о практической работе
    'prac': {
        'layout': 'standard',
        'title': "ОТЧЕТ О ПРАКТИЧЕСКОЙ РАБОТЕ",
        'work_label': "[тема]",
        'leader_role': "Преподаватель"
    },
    # Приложение И (лист 61): Дневник-отчет прохождения практики обучающимся
    'practice': {
        'layout': 'practice',
        'title': "ДНЕВНИК-ОТЧЕТ\nПРОХОЖДЕНИЯ ПРАКТИКИ ОБУЧАЮЩИМСЯ"
    },
    'report': {
        'layout': 'practice',
        'title': "ДНЕВНИК-ОТЧЕТ\nПРОХОЖДЕНИЯ ПРАКТИКИ ОБУЧАЮЩИМСЯ"
    },
    # Приложение К (лист 62): Отчет о научно-исследовательской работе
    'nir': {
        'layout': 'nir',
        'title': "ОТЧЕТ О НАУЧНО-ИССЛЕДОВАТЕЛЬСКОЙ РАБОТЕ",
        'program_label': "[код и наименование магистерской / аспирантской программы]",
        'work_label': "[тема]",
        'leader_role': "Руководитель"
    },
    # Приложение М (лист 64): Реферат
    'referat': {
        'layout': 'discipline',
        'title': "РЕФЕРАТ",
        'discipline_label': "по _____________________________________________________",
        'work_label': "[тема (вариант)]",
        'leader_role': "Преподаватель"
    },
    # Приложение М (лист 64): Контрольная работа
    'control': {
        'layout': 'discipline',
        'title': "КОНТРОЛЬНАЯ РАБОТА",
        'discipline_label': "по _____________________________________________________",
        'work_label': "[тема (вариант)]",
        'leader_role': "Преподаватель"
    },
    # Приложение М (лист 64): Расчетно-графическое задание (работа)
    'rgr': {
        'layout': 'discipline',
        'title': "РАСЧЕТНО-ГРАФИЧЕСКОЕ ЗАДАНИЕ (РАБОТА)",
        'discipline_label': "по _____________________________________________________",
        'work_label': "[тема (вариант)]",
        'leader_role': "Преподаватель"
    },
    # Приложение М (лист 64): Эссе
    'esse': {
        'layout': 'discipline',
        'title': "ЭССЕ",
        'discipline_label': "по _____________________________________________________",
        'work_label': "[тема (вариант)]",
        'leader_role': "Преподаватель"
    }
}

TITLE_DEFINITIONS['dp'] = {
    **TITLE_DEFINITIONS['specialist'],
    'subtitle': 'Вид ВКР: дипломный проект',
}

# Расстояния между самостоятельными блоками бланка в пунктах. У простых
# отчётов оставляем больше воздуха; у ВКР место резервируется под реквизиты.
TITLE_SPACING = {
    'standard': dict(title_before=60, title_after=48, theme_before=14,
                     theme_after=36, signature_before=24, student_before=12),
    'discipline': dict(title_before=48, title_after=36, theme_before=14,
                      theme_after=32, signature_before=24, student_before=10),
    'nir': dict(title_before=30, title_after=24, theme_before=10,
               theme_after=24, signature_before=18, student_before=8),
}


def _paragraph(parent, text='', size=14, bold=False, alignment=WD_ALIGN_PARAGRAPH.LEFT,
               before=0, after=0):
    p = parent.add_paragraph() if hasattr(parent, 'add_paragraph') else parent
    pf = p.paragraph_format
    p.alignment = alignment
    pf.left_indent = pf.right_indent = pf.first_line_indent = Mm(0)
    pf.space_before, pf.space_after = Pt(before), Pt(after)
    pf.line_spacing = 1.0
    pf.keep_together = True
    pf.keep_with_next = pf.page_break_before = False
    if text:
        set_run_fonts(p.add_run(text), cfg.PRIMARY_FONT, size, bold=bold, color_hex='000000')
    # В том числе пустая ячейка получает свой кегль, а не docDefaults 11 pt.
    props = p._p.get_or_add_pPr()
    rp = props.find(qn('w:rPr'))
    if rp is None:
        rp = OxmlElement('w:rPr')
        props.append(rp)
    for name in ('sz', 'szCs'):
        node = rp.find(qn('w:' + name))
        if node is None:
            node = OxmlElement('w:' + name)
            rp.append(node)
        node.set(qn('w:val'), str(round(size * 2)))
    from sto.xml_helpers import sort_ppr_elements, sort_rpr_elements
    sort_rpr_elements(rp)
    sort_ppr_elements(props)
    return p


def _fill_line(p, label='', width_mm=170, size=14):
    """Линия до фиксированного табулятора не зависит от числа подчёркиваний."""
    if label:
        set_run_fonts(p.add_run(label.rstrip() + ' '), cfg.PRIMARY_FONT, size, color_hex='000000')
    stops = p.paragraph_format.tab_stops
    stops.clear_all()
    stops.add_tab_stop(Mm(width_mm - 1), WD_TAB_ALIGNMENT.RIGHT, WD_TAB_LEADER.LINES)
    set_run_fonts(p.add_run('\t'), cfg.PRIMARY_FONT, size, color_hex='000000')
    return p


def _field(doc, label='', before=0, after=0):
    return _fill_line(_paragraph(doc, before=before, after=after), label)


def _hint(doc, label, after=0):
    return _paragraph(doc, label, size=9, alignment=WD_ALIGN_PARAGRAPH.CENTER, after=after)


def _cell_field(paragraph, width_mm, label=''):
    # Word/Writer по-разному рисуют табулятор с линией внутри пустой ячейки.
    # У табличного поля длина линии вычисляется из ширины фиксированной графы.
    # У Liberation Serif 14 пт ширина '_' равна 7 пт; оставляем запас 4 мм.
    count = 12 if label else max(1, int((width_mm - 4) * 72 / 25.4 / 7))
    value = (label + ' ' if label else '') + '_' * count
    set_run_fonts(paragraph.add_run(value), cfg.PRIMARY_FONT, 14, color_hex='000000')


def _table(doc, widths=(75, 40, 55)):
    table = doc.add_table(rows=0, cols=3)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    props = table._tbl.tblPr
    width = props.find(qn('w:tblW'))
    width.set(qn('w:type'), 'dxa')
    width.set(qn('w:w'), str(Mm(sum(widths)).twips))
    borders = OxmlElement('w:tblBorders')
    for side in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV'):
        edge = OxmlElement('w:' + side)
        edge.set(qn('w:val'), 'nil')
        borders.append(edge)
    props.insert_element_before(borders, 'w:shd', 'w:tblLayout', 'w:tblCellMar', 'w:tblLook',
                                'w:tblCaption', 'w:tblDescription', 'w:tblPrChange')
    margins = OxmlElement('w:tblCellMar')
    for side in ('top', 'bottom', 'left', 'right'):
        edge = OxmlElement('w:' + side)
        edge.set(qn('w:w'), '0')
        edge.set(qn('w:type'), 'dxa')
        margins.append(edge)
    props.insert_element_before(margins, 'w:tblLook', 'w:tblCaption', 'w:tblDescription', 'w:tblPrChange')
    for column, mm in zip(table.columns, widths):
        column.width = Mm(mm)
    return table


def _row(table, widths, size=14, before=0, after=0):
    row = table.add_row()
    props = row._tr.get_or_add_trPr()
    props.append(OxmlElement('w:cantSplit'))
    for cell, width in zip(row.cells, widths):
        cell.width = Mm(width)
        # add_table создаёт по одному обязательному пустому абзацу в ячейке.
        _paragraph(cell.paragraphs[0], size=size, before=before, after=after)
    return row


def _signature(table, widths, label, *, first_field=False, first_hint='',
               signature_hint='подпись', name_hint='инициалы и фамилия', before=4, role=None):
    row = _row(table, widths, before=before)
    p = row.cells[0].paragraphs[0]
    if first_field:
        _cell_field(p, widths[0], label)
    else:
        set_run_fonts(p.add_run(label), cfg.PRIMARY_FONT, 14, color_hex='000000')
    for cell, width in zip(row.cells[1:], widths[1:]):
        _cell_field(cell.paragraphs[0], width)
    if role:
        mark_title_field(row.cells[-1].paragraphs[0], role + '_name')
        if role in ('consultant1', 'consultant2'):
            mark_title_field(row.cells[0].paragraphs[0], role + '_section')
        if role == 'student' and first_hint:
            mark_title_field(row.cells[0].paragraphs[0], 'student_details')
    sub = _row(table, widths, size=9, after=2)
    for cell, text in zip(sub.cells, (first_hint, signature_hint, name_hint)):
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        if text:
            set_run_fonts(p.add_run(text), cfg.PRIMARY_FONT, 9, color_hex='000000')


def _standard_signatures(doc, leader_role, before=24, student_before=12):
    widths = (75, 40, 55)
    table = _table(doc, widths)
    _signature(table, widths, leader_role, signature_hint='подпись, дата',
               name_hint='инициалы, фамилия', before=before,
               role='teacher' if leader_role == 'Преподаватель' else 'supervisor')
    _signature(table, widths, 'Обучающийся', first_field=True,
               first_hint='номер группы, зачетной книжки', signature_hint='подпись, дата',
               name_hint='инициалы, фамилия', before=student_before, role='student')
    return table


def _org_header(doc, labels=('институт/ факультет/ подразделение', 'кафедра/ цикловая комиссия')):
    for key, label in zip(('unit', 'department'), labels):
        mark_title_field(_field(doc, before=6), key)
        _hint(doc, label, after=6)


def _theme(doc, hint, *, lines=2, before=8, after=12):
    for index in range(lines):
        p = _field(doc, before=before if index == 0 else 2)
        mark_title_field(p, 'topic' if index == 0 else 'topic_extra_' + str(index))
        if index == 0:
            _hint(doc, hint, after=0)
    # Отступ после блока задаётся последнему абзацу, а не пустым Enter.
    doc.paragraphs[-1].paragraph_format.space_after = Pt(after)


def _header(doc):
    for text, size, bold in (
        ('МИНИСТЕРСТВО НАУКИ И ВЫСШЕГО ОБРАЗОВАНИЯ РОССИЙСКОЙ ФЕДЕРАЦИИ', 11, True),
        ('Федеральное государственное бюджетное образовательное учреждение\nвысшего образования', 12, False),
        ('«Сибирский государственный университет науки и технологий\nимени академика М.Ф. Решетнева»', 14, True),
    ):
        _paragraph(doc, text, size=size, bold=bold, alignment=WD_ALIGN_PARAGRAPH.CENTER)
    doc.paragraphs[-1].paragraph_format.space_after = Pt(10)


def build_title_page_doc(work_type, defn):
    """Одностраничный A4-бланк с независимой от заполнителей нижней строкой."""
    from sto.title_layout import pin_title_city_year, pin_title_line, ensure_title_anchor

    doc = Document()
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Mm(210), Mm(297)
    sec.left_margin, sec.right_margin = Mm(25), Mm(15)
    sec.top_margin = sec.bottom_margin = Mm(20)
    sec.gutter = Mm(0)
    sec.different_first_page_header_footer = True
    normal = doc.styles['Normal']
    normal.font.name, normal.font.size = cfg.PRIMARY_FONT, Pt(14)
    normal.font.color.rgb = RGBColor(0, 0, 0)
    normal.paragraph_format.line_spacing = 1.0
    normal.paragraph_format.space_before = normal.paragraph_format.space_after = Pt(0)
    normal.paragraph_format.first_line_indent = Mm(0)
    normal.paragraph_format.left_indent = normal.paragraph_format.right_indent = Mm(0)
    # Удаляем относительные/автоматические значения базового DOCX, включая
    # spacing docDefaults, чтобы пустые ячейки не раздвигали строки таблицы.
    for spacing in doc.styles.element.xpath('./w:docDefaults/w:pPrDefault/w:pPr/w:spacing'):
        spacing.attrib.clear()
        for name, value in (('before', '0'), ('after', '0'), ('line', '240'), ('lineRule', 'auto')):
            spacing.set(qn('w:' + name), value)
    _header(doc)
    layout = defn.get('layout', 'standard')
    has_note = layout == 'vkr' and not work_type.startswith('spo')

    if layout == 'vkr':
        if work_type.startswith('spo'):
            _paragraph(doc, 'АЭРОКОСМИЧЕСКИЙ КОЛЛЕДЖ', bold=True,
                       alignment=WD_ALIGN_PARAGRAPH.CENTER, after=4)
        for line in defn.get('org_lines', []):
            if work_type.startswith('spo') and line.startswith('Аэрокосмический колледж'):
                continue
            label = line.split('_', 1)[0].strip()
            key = ('unit' if label.startswith('Институт') else 'direction' if label.startswith('Направление')
                   else 'profile' if label.startswith('Направленность') else 'program' if label.startswith('Магистерская')
                   else 'specialty' if label.startswith('Специальность') else 'specialization' if label.startswith('Специализация')
                   else 'department')
            mark_title_field(_field(doc, label, after=2), key)
        _paragraph(doc, defn['title'], bold=True, alignment=WD_ALIGN_PARAGRAPH.CENTER, before=24, after=3)
        if defn.get('subtitle'):
            _paragraph(doc, defn['subtitle'], alignment=WD_ALIGN_PARAGRAPH.CENTER, after=8)
        _theme(doc, 'наименование темы ВКР заполняется заглавными буквами полужирным шрифтом',
               lines=3, before=4, after=10)
        widths = (80, 35, 55)
        table = _table(doc, widths)
        _signature(table, widths, 'Обучающийся', role='student')
        _signature(table, widths, 'Научный руководитель' if defn.get('is_nkr') else 'Руководитель', role='supervisor')
        if defn.get('is_nkr'):
            _signature(table, widths, 'Рецензенты: а)', role='reviewer')
            _signature(table, widths, 'б)', role='reviewer2')
        else:
            _signature(table, widths, 'Рецензент', role='reviewer')
        if work_type.startswith('spo'):
            _signature(table, widths, 'Консультант по экономической части', role='economic_consultant')
        else:
            _signature(table, widths, 'Консультанты*: а)', first_field=True, role='consultant1')
            _signature(table, widths, 'б)', first_field=True, role='consultant2')
        _signature(table, widths, 'Ответственный за нормоконтроль', role='norm_controller')
        _paragraph(doc, 'Допускается к представлению в ГЭК' if defn.get('is_nkr') else 'Допускается к защите',
                   before=12, after=2)
        admission = _table(doc, widths)
        _signature(admission, widths, 'Председатель цикловой комиссии' if work_type.startswith('spo')
                   else 'Заведующий кафедрой', before=0, role='department_head')
        mark_title_field(_paragraph(doc, '«___» ______________ 2026 г.', before=2), 'admission_date')
        if has_note:
            note = _paragraph(doc, defn.get('consultants_note',
                '* Указываются названия разделов ВКР и ФИО консультантов по этим разделам'), size=9)
            pin_title_line(note, sec, sec.page_height - sec.bottom_margin - Pt(12),
                           alignment=WD_ALIGN_PARAGRAPH.LEFT, height_pt=12)
            frame = note._p.find('./' + qn('w:pPr') + '/' + qn('w:framePr'))
            frame.attrib.pop(qn('w:xAlign'), None)
            frame.set(qn('w:x'), str(sec.left_margin.twips))

    elif layout == 'practice':
        _org_header(doc, ('институт/ подразделение', 'кафедра/ цикловая комиссия'))
        _paragraph(doc, defn['title'], bold=True, alignment=WD_ALIGN_PARAGRAPH.CENTER, before=42, after=24)
        for key, hint in (('student_surname', 'фамилия'), ('student_given_names', 'имя, отчество')):
            mark_title_field(_field(doc, before=4), key)
            _hint(doc, hint, after=6)
        for key, label in (('practice_direction', 'Направление / специальность'), ('student_group', 'Группа'),
                           ('practice_kind', 'Вид практики'), ('practice_type', 'Тип практики')):
            mark_title_field(_field(doc, label, before=6, after=2), key)
        _paragraph(doc, 'Сроки прохождения практики', before=6)
        mark_title_field(_paragraph(doc, 'с «___» __________ 2026 г. по «___» __________ 2026 г.', after=4), 'practice_dates')
        mark_title_field(_field(doc, 'Оценка кафедры по результатам прохождения практики', before=6, after=12), 'practice_grade')
        widths = (75, 40, 55)
        table = _table(doc, widths)
        _signature(table, widths, 'Руководитель практики', signature_hint='подпись, дата',
                   name_hint='инициалы, фамилия', before=12, role='supervisor')

    else:
        spacing = TITLE_SPACING[layout]
        _org_header(doc, ('институт/ факультет', 'кафедра') if layout == 'nir'
                    else ('институт/ факультет/ подразделение', 'кафедра/ цикловая комиссия'))
        if layout == 'nir':
            _paragraph(doc, 'УТВЕРЖДАЮ', alignment=WD_ALIGN_PARAGRAPH.RIGHT, before=8)
            _paragraph(doc, 'Руководитель программы', alignment=WD_ALIGN_PARAGRAPH.RIGHT, after=2)
            widths = (85, 30, 55)
            approval = _table(doc, widths)
            _signature(approval, widths, '', before=0, signature_hint='подпись, дата', name_hint='инициалы, фамилия', role='program_head')
            mark_title_field(_paragraph(doc, '«___» ____________ 2026 г.', alignment=WD_ALIGN_PARAGRAPH.RIGHT, after=8), 'approval_date')
        _paragraph(doc, defn['title'], bold=True, alignment=WD_ALIGN_PARAGRAPH.CENTER,
                   before=spacing['title_before'], after=spacing['title_after'])
        if layout == 'discipline':
            mark_title_field(_field(doc, 'по', before=4), 'discipline')
            _hint(doc, 'наименование дисциплины', after=8)
        if layout == 'nir':
            mark_title_field(_field(doc, before=6), 'program')
            _hint(doc, 'код и наименование магистерской/ аспирантской программы', after=8)
        _theme(doc, defn.get('work_label', 'тема').strip('[]'),
               before=spacing['theme_before'], after=spacing['theme_after'])
        _standard_signatures(doc, defn.get('leader_role', 'Преподаватель'),
                             before=spacing['signature_before'], student_before=spacing['student_before'])

    city = _paragraph(doc, 'Красноярск 2026', alignment=WD_ALIGN_PARAGRAPH.CENTER)
    mark_title_field(city, 'city_year')
    title = next(p for p in doc.paragraphs if p.text == defn['title'])
    mark_title_field(title, 'work_title')
    pin_title_city_year(city, sec, reserve_pt=22 if has_note else 0)
    ensure_title_anchor(city)
    return doc


def generate_all_title_templates():
    os.makedirs(TEMPLATES_DIR, exist_ok=True)
    generated = []
    for work_type, definition in TITLE_DEFINITIONS.items():
        target = os.path.join(TEMPLATES_DIR, f'{work_type}_title.docx')
        build_title_page_doc(work_type, definition).save(target)
        generated.append(target)
    return generated


if __name__ == '__main__':
    files = generate_all_title_templates()
    print(f'Сгенерировано {len(files)} титульных листов в: {TEMPLATES_DIR}')
    for filename in files:
        print(f'  * {os.path.basename(filename)}')
