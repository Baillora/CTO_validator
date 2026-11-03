"""
Генератор эталонных титульных листов строго по Приложениям В–М стандарта СТО 7.5.04–2019
(СибГУ им. М.Ф. Решетнева, листы 50–64).
"""
import sys
import os

BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if BASE_DIR not in sys.path:
    sys.path.insert(0, BASE_DIR)

from sto.colors import debug_exception

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import parse_xml
from docx.shared import Mm, Pt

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
        'subtitle': "Вид ВКР: дипломный проект (дипломная работа)",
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


def _create_borderless_table(doc: Document, cols: int):
    table = doc.add_table(rows=0, cols=cols)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    tblPr = table._tbl.tblPr
    tblBorders = parse_xml(
        '<w:tblBorders xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
        '<w:top w:val="none"/><w:left w:val="none"/><w:bottom w:val="none"/><w:right w:val="none"/>'
        '<w:insideH w:val="none"/><w:insideV w:val="none"/>'
        '</w:tblBorders>'
    )
    tblPr.append(tblBorders)
    return table


def _add_sub_Lines_org_header(doc: Document):
    """Добавляет стандартные строки института и кафедры с подстрочниками (Приложения Ж, Л, М)."""
    for label in ["институт/ факультет/ подразделение", "кафедра/ цикловая комиссия"]:
        p_line = doc.add_paragraph()
        p_line.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_line.paragraph_format.line_spacing = 1.0
        p_line.paragraph_format.space_before = Pt(6)
        p_line.paragraph_format.space_after = Pt(0)
        p_line.paragraph_format.first_line_indent = Mm(0)
        r_l = p_line.add_run("______________________________________________________________________")
        set_run_fonts(r_l, font_name=cfg.PRIMARY_FONT, size_pt=12.0, bold=False)

        p_sub = doc.add_paragraph()
        p_sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_sub.paragraph_format.line_spacing = 1.0
        p_sub.paragraph_format.space_before = Pt(0)
        p_sub.paragraph_format.space_after = Pt(6)
        p_sub.paragraph_format.first_line_indent = Mm(0)
        r_s = p_sub.add_run(label)
        set_run_fonts(r_s, font_name=cfg.PRIMARY_FONT, size_pt=9.0, bold=False)


def _add_standard_signatures(doc: Document, leader_role: str):
    """
    Добавляет таблицу подписей по Приложениям Ж, К, Л, М (листы 60, 62, 63, 64):
    Руководитель/Преподаватель | ___________ | И.О. Фамилия
    Обучающийся [группа, зачетка] | ___________ | И.О. Фамилия
    """
    table = _create_borderless_table(doc, cols=3)
    col_widths = [Mm(65.0), Mm(50.0), Mm(55.0)]

    # 1. Руководитель / Преподаватель
    r1 = table.add_row()
    for i, w in enumerate(col_widths):
        r1.cells[i].width = w
    p1_1 = r1.cells[0].paragraphs[0]
    p1_1.paragraph_format.first_line_indent = Mm(0)
    p1_1.paragraph_format.space_before = Pt(12)
    p1_1.paragraph_format.space_after = Pt(0)
    set_run_fonts(p1_1.add_run(leader_role), font_name=cfg.PRIMARY_FONT, size_pt=14.0)

    p1_2 = r1.cells[1].paragraphs[0]
    p1_2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p1_2.paragraph_format.first_line_indent = Mm(0)
    p1_2.paragraph_format.space_before = Pt(12)
    p1_2.paragraph_format.space_after = Pt(0)
    set_run_fonts(p1_2.add_run("__________________"), font_name=cfg.PRIMARY_FONT, size_pt=14.0)

    p1_3 = r1.cells[2].paragraphs[0]
    p1_3.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p1_3.paragraph_format.first_line_indent = Mm(0)
    p1_3.paragraph_format.space_before = Pt(12)
    p1_3.paragraph_format.space_after = Pt(0)
    set_run_fonts(p1_3.add_run("____________________"), font_name=cfg.PRIMARY_FONT, size_pt=14.0)

    # Подстрочник для Руководителя
    r1_sub = table.add_row()
    for i, w in enumerate(col_widths):
        r1_sub.cells[i].width = w
    ps1_2 = r1_sub.cells[1].paragraphs[0]
    ps1_2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    ps1_2.paragraph_format.first_line_indent = Mm(0)
    ps1_2.paragraph_format.space_after = Pt(6)
    set_run_fonts(ps1_2.add_run("подпись, дата"), font_name=cfg.PRIMARY_FONT, size_pt=9.0)

    ps1_3 = r1_sub.cells[2].paragraphs[0]
    ps1_3.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    ps1_3.paragraph_format.first_line_indent = Mm(0)
    ps1_3.paragraph_format.space_after = Pt(6)
    set_run_fonts(ps1_3.add_run("инициалы, фамилия"), font_name=cfg.PRIMARY_FONT, size_pt=9.0)

    # 2. Обучающийся
    r2 = table.add_row()
    for i, w in enumerate(col_widths):
        r2.cells[i].width = w
    p2_1 = r2.cells[0].paragraphs[0]
    p2_1.paragraph_format.first_line_indent = Mm(0)
    p2_1.paragraph_format.space_before = Pt(6)
    p2_1.paragraph_format.space_after = Pt(0)
    set_run_fonts(p2_1.add_run("Обучающийся ____________"), font_name=cfg.PRIMARY_FONT, size_pt=14.0)

    p2_2 = r2.cells[1].paragraphs[0]
    p2_2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p2_2.paragraph_format.first_line_indent = Mm(0)
    p2_2.paragraph_format.space_before = Pt(6)
    p2_2.paragraph_format.space_after = Pt(0)
    set_run_fonts(p2_2.add_run("__________________"), font_name=cfg.PRIMARY_FONT, size_pt=14.0)

    p2_3 = r2.cells[2].paragraphs[0]
    p2_3.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p2_3.paragraph_format.first_line_indent = Mm(0)
    p2_3.paragraph_format.space_before = Pt(6)
    p2_3.paragraph_format.space_after = Pt(0)
    set_run_fonts(p2_3.add_run("____________________"), font_name=cfg.PRIMARY_FONT, size_pt=14.0)

    # Подстрочник для Обучающегося
    r2_sub = table.add_row()
    for i, w in enumerate(col_widths):
        r2_sub.cells[i].width = w
    ps2_1 = r2_sub.cells[0].paragraphs[0]
    ps2_1.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    ps2_1.paragraph_format.first_line_indent = Mm(0)
    ps2_1.paragraph_format.space_after = Pt(6)
    set_run_fonts(ps2_1.add_run("номер группы, зачетной книжки"), font_name=cfg.PRIMARY_FONT, size_pt=9.0)

    ps2_2 = r2_sub.cells[1].paragraphs[0]
    ps2_2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    ps2_2.paragraph_format.first_line_indent = Mm(0)
    ps2_2.paragraph_format.space_after = Pt(6)
    set_run_fonts(ps2_2.add_run("подпись, дата"), font_name=cfg.PRIMARY_FONT, size_pt=9.0)

    ps2_3 = r2_sub.cells[2].paragraphs[0]
    ps2_3.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    ps2_3.paragraph_format.first_line_indent = Mm(0)
    ps2_3.paragraph_format.space_after = Pt(6)
    set_run_fonts(ps2_3.add_run("инициалы, фамилия"), font_name=cfg.PRIMARY_FONT, size_pt=9.0)


def build_title_page_doc(work_type: str, defn: dict) -> Document:
    """
    Формирует отдельный документ DOCX с версткой титульного листа
    строго по бланкам Приложений В–М СТО 7.5.04–2019 (листы 50–64).
    """
    doc = Document()
    sec = doc.sections[0]
    sec.page_width = Mm(cfg.PAGE_WIDTH_MM)
    sec.page_height = Mm(cfg.PAGE_HEIGHT_MM)
    sec.left_margin = Mm(cfg.MARGIN_LEFT_MM)
    sec.right_margin = Mm(cfg.MARGIN_RIGHT_MM)
    sec.top_margin = Mm(cfg.MARGIN_TOP_MM)
    sec.bottom_margin = Mm(cfg.MARGIN_BOTTOM_MM)
    sec.different_first_page_header_footer = True

    # 1. Шапка учредителя и университета строго по п. 7.1.2 СТО (стр. 21-22)
    p_header = doc.paragraphs[0] if doc.paragraphs else doc.add_paragraph()
    p_header.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_header.paragraph_format.line_spacing = 1.0
    p_header.paragraph_format.space_before = Pt(0)
    p_header.paragraph_format.space_after = Pt(12)
    p_header.paragraph_format.first_line_indent = Mm(0)

    r1 = p_header.add_run("МИНИСТЕРСТВО НАУКИ И ВЫСШЕГО ОБРАЗОВАНИЯ РОССИЙСКОЙ ФЕДЕРАЦИИ\n")
    set_run_fonts(r1, font_name=cfg.PRIMARY_FONT, size_pt=11.0, bold=True)

    r2 = p_header.add_run("Федеральное государственное бюджетное образовательное учреждение\nвысшего образования\n")
    set_run_fonts(r2, font_name=cfg.PRIMARY_FONT, size_pt=12.0, bold=False)

    r3 = p_header.add_run("«Сибирский государственный университет науки и технологий\nимени академика М.Ф. Решетнева»")
    set_run_fonts(r3, font_name=cfg.PRIMARY_FONT, size_pt=14.0, bold=True)

    layout = defn.get('layout', 'standard')

    # ================= ВАРИАНТ 1: ВКР (Приложения В, Г, Д, Е — листы 50–59) =================
    if layout == 'vkr':
        for line in defn.get('org_lines', []):
            p_org = doc.add_paragraph()
            p_org.alignment = WD_ALIGN_PARAGRAPH.LEFT
            p_org.paragraph_format.line_spacing = 1.15
            p_org.paragraph_format.space_before = Pt(2)
            p_org.paragraph_format.space_after = Pt(2)
            p_org.paragraph_format.first_line_indent = Mm(0)
            set_run_fonts(p_org.add_run(line), font_name=cfg.PRIMARY_FONT, size_pt=14.0, bold=False)

        p_title = doc.add_paragraph()
        p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_title.paragraph_format.space_before = Pt(18)
        p_title.paragraph_format.space_after = Pt(4)
        p_title.paragraph_format.first_line_indent = Mm(0)
        set_run_fonts(p_title.add_run(defn['title']), font_name=cfg.PRIMARY_FONT, size_pt=14.0, bold=True)

        p_sub = doc.add_paragraph()
        p_sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_sub.paragraph_format.space_before = Pt(0)
        p_sub.paragraph_format.space_after = Pt(12)
        p_sub.paragraph_format.first_line_indent = Mm(0)
        set_run_fonts(p_sub.add_run(defn['subtitle']), font_name=cfg.PRIMARY_FONT, size_pt=14.0, bold=False)

        p_theme = doc.add_paragraph()
        p_theme.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_theme.paragraph_format.space_before = Pt(6)
        p_theme.paragraph_format.space_after = Pt(18)
        p_theme.paragraph_format.first_line_indent = Mm(0)
        set_run_fonts(p_theme.add_run(defn['work_label']), font_name=cfg.PRIMARY_FONT, size_pt=14.0, bold=True)

        # Таблица подписей ВКР (Обучающийся, Руководитель, Рецензент, Консультанты, Нормоконтроль)
        table = _create_borderless_table(doc, cols=3)
        col_widths = [Mm(65.0), Mm(50.0), Mm(55.0)]
        if defn.get('is_nkr'):
            vkr_roles = [
                "Обучающийся",
                "Научный руководитель",
                "Рецензенты:\nа) ______________________",
                "б) ______________________",
                "Консультанты*:\nа) ______________________",
                "б) ______________________",
                "Ответственный за нормоконтроль"
            ]
            adm_text = (
                "Допускается к представлению в ГЭК\n"
                "Заведующий кафедрой   _______________   _______________________\n"
                "«____» ______________ 2026 г."
            )
        else:
            vkr_roles = [
                "Обучающийся",
                "Руководитель",
                "Рецензент",
                "Консультанты*:\nа) ______________________",
                "б) ______________________",
                "Ответственный за нормоконтроль"
            ]
            adm_text = (
                "Допускается к защите\n"
                "Заведующий кафедрой   _______________   _______________________\n"
                "«____» ______________ 2026 г."
            )
        for r_name in vkr_roles:
            row = table.add_row()
            for i, w in enumerate(col_widths):
                row.cells[i].width = w
            p_c1 = row.cells[0].paragraphs[0]
            p_c1.paragraph_format.first_line_indent = Mm(0)
            p_c1.paragraph_format.space_before = Pt(4)
            p_c1.paragraph_format.space_after = Pt(0)
            set_run_fonts(p_c1.add_run(r_name), font_name=cfg.PRIMARY_FONT, size_pt=14.0)

            p_c2 = row.cells[1].paragraphs[0]
            p_c2.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_c2.paragraph_format.first_line_indent = Mm(0)
            p_c2.paragraph_format.space_before = Pt(4)
            p_c2.paragraph_format.space_after = Pt(0)
            set_run_fonts(p_c2.add_run("_______________"), font_name=cfg.PRIMARY_FONT, size_pt=14.0)

            p_c3 = row.cells[2].paragraphs[0]
            p_c3.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            p_c3.paragraph_format.first_line_indent = Mm(0)
            p_c3.paragraph_format.space_before = Pt(4)
            p_c3.paragraph_format.space_after = Pt(0)
            set_run_fonts(p_c3.add_run("___________________"), font_name=cfg.PRIMARY_FONT, size_pt=14.0)

            sub_row = table.add_row()
            for i, w in enumerate(col_widths):
                sub_row.cells[i].width = w
            ps_2 = sub_row.cells[1].paragraphs[0]
            ps_2.alignment = WD_ALIGN_PARAGRAPH.CENTER
            ps_2.paragraph_format.first_line_indent = Mm(0)
            ps_2.paragraph_format.space_after = Pt(4)
            set_run_fonts(ps_2.add_run("подпись"), font_name=cfg.PRIMARY_FONT, size_pt=9.0)

            ps_3 = sub_row.cells[2].paragraphs[0]
            ps_3.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            ps_3.paragraph_format.first_line_indent = Mm(0)
            ps_3.paragraph_format.space_after = Pt(4)
            set_run_fonts(ps_3.add_run("инициалы и фамилия"), font_name=cfg.PRIMARY_FONT, size_pt=9.0)

        # Виза «Допускается к защите» ВНИЗУ листа (листы 51, 53, 56, 59)
        p_adm = doc.add_paragraph()
        p_adm.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p_adm.paragraph_format.line_spacing = 1.15
        p_adm.paragraph_format.space_before = Pt(12)
        p_adm.paragraph_format.space_after = Pt(6)
        p_adm.paragraph_format.first_line_indent = Mm(0)
        r_adm = p_adm.add_run(adm_text)
        set_run_fonts(r_adm, font_name=cfg.PRIMARY_FONT, size_pt=14.0, bold=False)

        # Сноска по консультантам (Приложения В–Е СТО 7.5.04–2019)
        p_fn = doc.add_paragraph()
        p_fn.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p_fn.paragraph_format.line_spacing = 1.0
        p_fn.paragraph_format.space_before = Pt(4)
        p_fn.paragraph_format.space_after = Pt(4)
        p_fn.paragraph_format.first_line_indent = Mm(0)
        r_fn = p_fn.add_run(defn.get('consultants_note', "* Указываются наименования разделов (подразделов) выпускной квалификационной работы, по которым назначены консультанты."))
        set_run_fonts(r_fn, font_name=cfg.PRIMARY_FONT, size_pt=9.0, bold=False)

    # ================= ВАРИАНТ 2: ДНЕВНИК ПРАКТИКИ (Приложение И — лист 61) =================
    elif layout == 'practice':
        _add_sub_Lines_org_header(doc)

        p_title = doc.add_paragraph()
        p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_title.paragraph_format.space_before = Pt(18)
        p_title.paragraph_format.space_after = Pt(12)
        p_title.paragraph_format.first_line_indent = Mm(0)
        set_run_fonts(p_title.add_run(defn['title']), font_name=cfg.PRIMARY_FONT, size_pt=14.0, bold=True)

        for fio_hint in ["(фамилия)", "(имя, отчество)"]:
            p_f = doc.add_paragraph()
            p_f.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_f.paragraph_format.space_before = Pt(4)
            p_f.paragraph_format.space_after = Pt(0)
            p_f.paragraph_format.first_line_indent = Mm(0)
            set_run_fonts(p_f.add_run("______________________________________________________"), font_name=cfg.PRIMARY_FONT, size_pt=14.0)
            p_fs = doc.add_paragraph()
            p_fs.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_fs.paragraph_format.space_before = Pt(0)
            p_fs.paragraph_format.space_after = Pt(6)
            p_fs.paragraph_format.first_line_indent = Mm(0)
            set_run_fonts(p_fs.add_run(fio_hint), font_name=cfg.PRIMARY_FONT, size_pt=9.0)

        practice_fields = [
            "Направление / специальность ___________________________________________",
            "Группа ________________________________________________________________",
            "Вид практики __________________________________________________________",
            "Тип практики __________________________________________________________",
            "Сроки прохождения практики с «___» ________ 2026 г. по «___» ________ 2026 г.",
            "Оценка кафедры по результатам прохождения практики ____________________"
        ]
        for pf_line in practice_fields:
            p_pf = doc.add_paragraph()
            p_pf.alignment = WD_ALIGN_PARAGRAPH.LEFT
            p_pf.paragraph_format.space_before = Pt(6)
            p_pf.paragraph_format.space_after = Pt(4)
            p_pf.paragraph_format.first_line_indent = Mm(0)
            set_run_fonts(p_pf.add_run(pf_line), font_name=cfg.PRIMARY_FONT, size_pt=14.0)

        p_pr_lead = doc.add_paragraph()
        p_pr_lead.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p_pr_lead.paragraph_format.space_before = Pt(18)
        p_pr_lead.paragraph_format.space_after = Pt(24)
        p_pr_lead.paragraph_format.first_line_indent = Mm(0)
        set_run_fonts(
            p_pr_lead.add_run("Руководитель практики   __________________   ______________________"),
            font_name=cfg.PRIMARY_FONT,
            size_pt=14.0
        )

    # ================= ВАРИАНТ 3: ОТЧЕТ О НИР (Приложение К — лист 62) =================
    elif layout == 'nir':
        _add_sub_Lines_org_header(doc)

        p_appr = doc.add_paragraph()
        p_appr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        p_appr.paragraph_format.space_before = Pt(12)
        p_appr.paragraph_format.space_after = Pt(18)
        p_appr.paragraph_format.first_line_indent = Mm(0)
        set_run_fonts(
            p_appr.add_run("УТВЕРЖДАЮ\nРуководитель программы\n_________ _______________\n«___» ____________ 2026 г."),
            font_name=cfg.PRIMARY_FONT,
            size_pt=14.0
        )

        p_title = doc.add_paragraph()
        p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_title.paragraph_format.space_before = Pt(18)
        p_title.paragraph_format.space_after = Pt(12)
        p_title.paragraph_format.first_line_indent = Mm(0)
        set_run_fonts(p_title.add_run(defn['title']), font_name=cfg.PRIMARY_FONT, size_pt=14.0, bold=True)

        for hint in ["код и наименование магистерской/ аспирантской программы", "тема"]:
            p_l = doc.add_paragraph()
            p_l.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_l.paragraph_format.space_before = Pt(6)
            p_l.paragraph_format.space_after = Pt(0)
            p_l.paragraph_format.first_line_indent = Mm(0)
            set_run_fonts(p_l.add_run("______________________________________________________________________"), font_name=cfg.PRIMARY_FONT, size_pt=14.0)
            p_s = doc.add_paragraph()
            p_s.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_s.paragraph_format.space_before = Pt(0)
            p_s.paragraph_format.space_after = Pt(12)
            p_s.paragraph_format.first_line_indent = Mm(0)
            set_run_fonts(p_s.add_run(hint), font_name=cfg.PRIMARY_FONT, size_pt=9.0)

        _add_standard_signatures(doc, defn.get('leader_role', 'Руководитель'))

    # ================= ВАРИАНТ 4: КП/КР, ЛАБОРАТОРНЫЕ, РЕФЕРАТЫ, РГР, ЭССЕ (Прил. Ж, Л, М — листы 60, 63, 64) =================
    else:
        _add_sub_Lines_org_header(doc)

        p_title = doc.add_paragraph()
        p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_title.paragraph_format.space_before = Pt(18)
        p_title.paragraph_format.space_after = Pt(12)
        p_title.paragraph_format.first_line_indent = Mm(0)
        set_run_fonts(p_title.add_run(defn['title']), font_name=cfg.PRIMARY_FONT, size_pt=14.0, bold=True)

        # Строка «по дисциплине» только для Приложения М (реферат, РГР, контрольная, эссе)
        if layout == 'discipline':
            p_disc = doc.add_paragraph()
            p_disc.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_disc.paragraph_format.space_before = Pt(6)
            p_disc.paragraph_format.space_after = Pt(0)
            p_disc.paragraph_format.first_line_indent = Mm(0)
            set_run_fonts(p_disc.add_run(defn['discipline_label']), font_name=cfg.PRIMARY_FONT, size_pt=14.0)

            p_dsub = doc.add_paragraph()
            p_dsub.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_dsub.paragraph_format.space_before = Pt(0)
            p_dsub.paragraph_format.space_after = Pt(12)
            p_dsub.paragraph_format.first_line_indent = Mm(0)
            set_run_fonts(p_dsub.add_run("наименование дисциплины"), font_name=cfg.PRIMARY_FONT, size_pt=9.0)

        # Поле темы работы
        p_theme = doc.add_paragraph()
        p_theme.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_theme.paragraph_format.space_before = Pt(12)
        p_theme.paragraph_format.space_after = Pt(0)
        p_theme.paragraph_format.first_line_indent = Mm(0)
        set_run_fonts(p_theme.add_run("______________________________________________________________________"), font_name=cfg.PRIMARY_FONT, size_pt=14.0)

        p_tsub = doc.add_paragraph()
        p_tsub.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_tsub.paragraph_format.space_before = Pt(0)
        p_tsub.paragraph_format.space_after = Pt(24)
        p_tsub.paragraph_format.first_line_indent = Mm(0)
        set_run_fonts(p_tsub.add_run(defn.get('work_label', 'тема').strip('[]')), font_name=cfg.PRIMARY_FONT, size_pt=9.0)

        _add_standard_signatures(doc, defn.get('leader_role', 'Преподаватель'))

    # Город и год внизу страницы (14 pt regular по п. 7.1.2 СТО)
    p_bottom = doc.add_paragraph()
    p_bottom.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_bottom.paragraph_format.line_spacing = 1.0
    p_bottom.paragraph_format.space_before = Pt(18)
    p_bottom.paragraph_format.space_after = Pt(0)
    p_bottom.paragraph_format.first_line_indent = Mm(0)
    r_b = p_bottom.add_run("Красноярск 2026")
    set_run_fonts(r_b, font_name=cfg.PRIMARY_FONT, size_pt=14.0, bold=False)

    return doc


def generate_all_title_templates():
    """
    Генерирует все эталонные файлы титульных листов в папке templates/.
    """
    os.makedirs(TEMPLATES_DIR, exist_ok=True)
    generated = []
    for w_type, defn in TITLE_DEFINITIONS.items():
        doc = build_title_page_doc(w_type, defn)
        target_path = os.path.join(TEMPLATES_DIR, f"{w_type}_title.docx")
        doc.save(target_path)
        generated.append(target_path)
    return generated


if __name__ == "__main__":
    files = generate_all_title_templates()
    print(f"Сгенерировано {len(files)} эталонных титульных листов в: {TEMPLATES_DIR}")
    for f in files:
        print(f"  * {os.path.basename(f)}")
