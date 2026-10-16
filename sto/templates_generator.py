"""
Генератор типовых титульных листов по стандарту СТО 7.5.04–2019
(СибГУ им. М.Ф. Решетнева, Приложения Б–М).
Создает эталонные файлы .docx в папке templates/ для замены неформатированных титульных листов.
"""
import sys
import os

BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if BASE_DIR not in sys.path:
    sys.path.insert(0, BASE_DIR)

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import parse_xml
from docx.shared import Mm, Pt, RGBColor

try:
    from . import config as cfg
    from .xml_helpers import set_run_fonts
except ImportError:
    from sto import config as cfg
    from sto.xml_helpers import set_run_fonts


TEMPLATES_DIR = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "templates")

TITLE_DEFINITIONS = {
    'bachelor': {
        'is_vkr': True,
        'title': "ВЫПУСКНАЯ КВАЛИФИКАЦИОННАЯ РАБОТА",
        'subtitle': "Вид ВКР: бакалаврская работа",
        'work_label': "[НАИМЕНОВАНИЕ ТЕМЫ ВКР ЗАПОЛНЯЕТСЯ ЗАГЛАВНЫМИ БУКВАМИ ПОЛУЖИРНЫМ ШРИФТОМ]",
        'field_info': "Направление подготовки: 09.03.02 Информационные системы и технологии\nНаправленность (профиль): Безопасность автоматизированных систем",
        'roles': [
            ("Руководитель ВКР", "[ученая степень, должность]", "[И. О. Фамилия]"),
            ("Консультант", "[должность]", "[И. О. Фамилия]"),
            ("Ответственный за нормоконтроль", "[должность]", "[И. О. Фамилия]"),
            ("Рецензент", "[должность, место работы]", "[И. О. Фамилия]"),
            ("Обучающийся", "гр. [Номер группы]", "[И. О. Фамилия]")
        ]
    },
    'master': {
        'is_vkr': True,
        'title': "ВЫПУСКНАЯ КВАЛИФИКАЦИОННАЯ РАБОТА",
        'subtitle': "Вид ВКР: магистерская диссертация",
        'work_label': "[НАИМЕНОВАНИЕ ТЕМЫ ДИССЕРТАЦИИ ЗАПОЛНЯЕТСЯ ЗАГЛАВНЫМИ БУКВАМИ ПОЛУЖИРНЫМ ШРИФТОМ]",
        'field_info': "Направление подготовки: 09.04.02 Информационные системы и технологии\nМагистерская программа: Интеллектуальные информационные системы",
        'roles': [
            ("Научный руководитель", "[ученая степень, звание]", "[И. О. Фамилия]"),
            ("Консультант", "[должность]", "[И. О. Фамилия]"),
            ("Ответственный за нормоконтроль", "[должность]", "[И. О. Фамилия]"),
            ("Рецензент", "[должность, место работы]", "[И. О. Фамилия]"),
            ("Обучающийся", "гр. [Номер группы]", "[И. О. Фамилия]")
        ]
    },
    'specialist': {
        'is_vkr': True,
        'title': "ВЫПУСКНАЯ КВАЛИФИКАЦИОННАЯ РАБОТА",
        'subtitle': "Вид ВКР: дипломный проект",
        'work_label': "[НАИМЕНОВАНИЕ ТЕМЫ ПРОЕКТА ЗАПОЛНЯЕТСЯ ЗАГЛАВНЫМИ БУКВАМИ ПОЛУЖИРНЫМ ШРИФТОМ]",
        'field_info': "Специальность: 10.05.03 Информационная безопасность автоматизированных систем\nСпециализация: Безопасность автоматизированных систем",
        'roles': [
            ("Руководитель проекта", "[ученая степень, должность]", "[И. О. Фамилия]"),
            ("Консультант", "[должность]", "[И. О. Фамилия]"),
            ("Ответственный за нормоконтроль", "[должность]", "[И. О. Фамилия]"),
            ("Рецензент", "[должность, место работы]", "[И. О. Фамилия]"),
            ("Обучающийся", "гр. [Номер группы]", "[И. О. Фамилия]")
        ]
    },
    'kp': {
        'is_vkr': False,
        'title': "КУРСОВОЙ ПРОЕКТ",
        'subtitle': "по дисциплине [Наименование дисциплины]",
        'work_label': "[Тема курсового проекта]",
        'field_info': "Направление подготовки: [Код и наименование направления]",
        'roles': [
            ("Руководитель", "[должность, звание]", "[И. О. Фамилия]"),
            ("Обучающийся", "гр. [Номер группы]", "[И. О. Фамилия]")
        ]
    },
    'kr': {
        'is_vkr': False,
        'title': "КУРСОВАЯ РАБОТА",
        'subtitle': "по дисциплине [Наименование дисциплины]",
        'work_label': "[Тема курсовой работы]",
        'field_info': "Направление подготовки: [Код и наименование направления]",
        'roles': [
            ("Руководитель", "[должность, звание]", "[И. О. Фамилия]"),
            ("Обучающийся", "гр. [Номер группы]", "[И. О. Фамилия]")
        ]
    },
    'lab': {
        'is_vkr': False,
        'title': "ОТЧЕТ ПО ЛАБОРАТОРНОЙ РАБОТЕ",
        'subtitle': "по дисциплине [Наименование дисциплины]",
        'work_label': "[Тема лабораторной работы]",
        'field_info': "Институт информатики и телекоммуникаций",
        'roles': [
            ("Преподаватель", "[должность]", "[И. О. Фамилия]"),
            ("Обучающийся", "гр. [Номер группы]", "[И. О. Фамилия]")
        ]
    },
    'prac': {
        'is_vkr': False,
        'title': "ОТЧЕТ ПО ПРАКТИЧЕСКОЙ РАБОТЕ",
        'subtitle': "по дисциплине [Наименование дисциплины]",
        'work_label': "[Тема практической работы]",
        'field_info': "Институт информатики и телекоммуникаций",
        'roles': [
            ("Преподаватель", "[должность]", "[И. О. Фамилия]"),
            ("Обучающийся", "гр. [Номер группы]", "[И. О. Фамилия]")
        ]
    },
    'practice': {
        'is_vkr': False,
        'title': "ОТЧЕТ ПО ПРАКТИКЕ",
        'subtitle': "[производственной / преддипломной] практики",
        'work_label': "Место практики: [Наименование профильной организации / предприятия]",
        'field_info': "Направление подготовки: [Код и профиль подготовки]",
        'roles': [
            ("Руководитель от кафедры", "[должность, звание]", "[И. О. Фамилия]"),
            ("Руководитель от профильной организации", "[должность]", "[И. О. Фамилия]"),
            ("Обучающийся", "гр. [Номер группы]", "[И. О. Фамилия]")
        ]
    },
    'report': {
        'is_vkr': False,
        'title': "ОТЧЕТ ПО ПРАКТИКЕ",
        'subtitle': "[производственной / преддипломной] практики",
        'work_label': "Место практики: [Наименование профильной организации / предприятия]",
        'field_info': "Направление подготовки: [Код и профиль подготовки]",
        'roles': [
            ("Руководитель от кафедры", "[должность, звание]", "[И. О. Фамилия]"),
            ("Руководитель от профильной организации", "[должность]", "[И. О. Фамилия]"),
            ("Обучающийся", "гр. [Номер группы]", "[И. О. Фамилия]")
        ]
    },
    'nir': {
        'is_vkr': False,
        'title': "ОТЧЕТ О НАУЧНО-ИССЛЕДОВАТЕЛЬСКОЙ РАБОТЕ",
        'subtitle': "научно-исследовательская работа обучающегося",
        'work_label': "[Наименование темы научно-исследовательской работы]",
        'field_info': "Институт информатики и телекоммуникаций",
        'roles': [
            ("Руководитель НИР", "[ученая степень, звание]", "[И. О. Фамилия]"),
            ("Обучающийся", "гр. [Номер группы]", "[И. О. Фамилия]")
        ]
    },
    'referat': {
        'is_vkr': False,
        'title': "РЕФЕРАТ",
        'subtitle': "по дисциплине [Наименование дисциплины]",
        'work_label': "[Тема реферата]",
        'field_info': "Институт информатики и телекоммуникаций",
        'roles': [
            ("Преподаватель", "[должность, звание]", "[И. О. Фамилия]"),
            ("Обучающийся", "гр. [Номер группы]", "[И. О. Фамилия]")
        ]
    },
    'control': {
        'is_vkr': False,
        'title': "КОНТРОЛЬНАЯ РАБОТА",
        'subtitle': "по дисциплине [Наименование дисциплины]",
        'work_label': "[Тема (вариант) работы]",
        'field_info': "Институт информатики и телекоммуникаций",
        'roles': [
            ("Преподаватель", "[должность, звание]", "[И. О. Фамилия]"),
            ("Обучающийся", "гр. [Номер группы]", "[И. О. Фамилия]")
        ]
    },
    'rgr': {
        'is_vkr': False,
        'title': "РАСЧЕТНО-ГРАФИЧЕСКАЯ РАБОТА",
        'subtitle': "по дисциплине [Наименование дисциплины]",
        'work_label': "[Тема (вариант) задания]",
        'field_info': "Институт информатики и телекоммуникаций",
        'roles': [
            ("Преподаватель", "[должность, звание]", "[И. О. Фамилия]"),
            ("Обучающийся", "гр. [Номер группы]", "[И. О. Фамилия]")
        ]
    },
    'esse': {
        'is_vkr': False,
        'title': "ЭССЕ",
        'subtitle': "по дисциплине [Наименование дисциплины]",
        'work_label': "[Тема эссе]",
        'field_info': "Институт информатики и телекоммуникаций",
        'roles': [
            ("Преподаватель", "[должность, звание]", "[И. О. Фамилия]"),
            ("Обучающийся", "гр. [Номер группы]", "[И. О. Фамилия]")
        ]
    }
}


def build_title_page_doc(work_type: str, defn: dict) -> Document:
    """
    Формирует отдельный документ DOCX с безупречной версткой титульного листа
    строго по требованиям СТО 7.5.04–2019 (Приложения Б–М).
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

    # 1. Шапка университета строго по п. 7.1.2 СТО (стр. 21-22):
    p_header = doc.paragraphs[0] if doc.paragraphs else doc.add_paragraph()
    p_header.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_header.paragraph_format.line_spacing = 1.0
    p_header.paragraph_format.space_before = Pt(0)
    p_header.paragraph_format.space_after = Pt(18)
    p_header.paragraph_format.first_line_indent = Mm(0)

    # 1.1 МИНИСТЕРСТВО... — 11 пт, полужирный, прописными буквами, в одну строку
    r1 = p_header.add_run("МИНИСТЕРСТВО НАУКИ И ВЫСШЕГО ОБРАЗОВАНИЯ РОССИЙСКОЙ ФЕДЕРАЦИИ\n")
    set_run_fonts(r1, font_name=cfg.PRIMARY_FONT, size_pt=11.0, bold=True)

    # 1.2 Федеральное... — 12 пт, обычный, строчными с первой прописной, в две строки, без кавычек
    r2 = p_header.add_run("Федеральное государственное бюджетное образовательное учреждение\nвысшего образования\n")
    set_run_fonts(r2, font_name=cfg.PRIMARY_FONT, size_pt=12.0, bold=False)

    # 1.3 «Сибирский...» — 14 пт, полужирный, строчными с первой прописной, в кавычках, в две строки
    r3 = p_header.add_run("«Сибирский государственный университет науки и технологий\nимени академика М.Ф. Решетнева»\n\n")
    set_run_fonts(r3, font_name=cfg.PRIMARY_FONT, size_pt=14.0, bold=True)

    # 1.4 Институт и кафедра — 12 пт, обычный, строчными с первой прописной
    r4 = p_header.add_run("Институт информатики и телекоммуникаций\nКафедра безопасности информационных технологий")
    set_run_fonts(r4, font_name=cfg.PRIMARY_FONT, size_pt=12.0, bold=False)

    # 2. Блок визы «ДОПУСКАЕТСЯ К ЗАЩИТЕ» для ВКР (Приложения В, Г, Д, Е)
    if defn.get('is_vkr'):
        p_appr = doc.add_paragraph()
        p_appr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        p_appr.paragraph_format.line_spacing = 1.0
        p_appr.paragraph_format.space_before = Pt(12)
        p_appr.paragraph_format.space_after = Pt(12)
        p_appr.paragraph_format.first_line_indent = Mm(0)
        r_a1 = p_appr.add_run("ДОПУСКАЕТСЯ К ЗАЩИТЕ\n")
        set_run_fonts(r_a1, font_name=cfg.PRIMARY_FONT, size_pt=12.0, bold=True)
        r_a2 = p_appr.add_run("Руководитель ООП / Заведующий кафедрой\n___________  [И. О. Фамилия]\n«___» ____________ 2026 г.")
        set_run_fonts(r_a2, font_name=cfg.PRIMARY_FONT, size_pt=12.0, bold=False)

    # 3. Название вида работы (14 pt, полужирный, все прописные по п. 7.1.2)
    p_title = doc.add_paragraph()
    p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_title.paragraph_format.line_spacing = 1.0
    p_title.paragraph_format.space_before = Pt(18 if not defn.get('is_vkr') else 6)
    p_title.paragraph_format.space_after = Pt(6)
    p_title.paragraph_format.first_line_indent = Mm(0)
    r_t = p_title.add_run(defn['title'])
    set_run_fonts(r_t, font_name=cfg.PRIMARY_FONT, size_pt=14.0, bold=True)

    # 4. Подзаголовок (14 pt, обычный, по центру)
    if defn.get('subtitle'):
        p_sub = doc.add_paragraph()
        p_sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_sub.paragraph_format.line_spacing = 1.0
        p_sub.paragraph_format.space_before = Pt(0)
        p_sub.paragraph_format.space_after = Pt(12)
        p_sub.paragraph_format.first_line_indent = Mm(0)
        r_s = p_sub.add_run(defn['subtitle'])
        set_run_fonts(r_s, font_name=cfg.PRIMARY_FONT, size_pt=14.0, bold=False)

    # 5. Тема работы (14 pt, полужирный, без слов «на тему:» и без кавычек)
    p_theme = doc.add_paragraph()
    p_theme.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_theme.paragraph_format.line_spacing = 1.0
    p_theme.paragraph_format.space_before = Pt(6)
    p_theme.paragraph_format.space_after = Pt(12)
    p_theme.paragraph_format.first_line_indent = Mm(0)
    r_th = p_theme.add_run(defn['work_label'])
    set_run_fonts(r_th, font_name=cfg.PRIMARY_FONT, size_pt=14.0, bold=True)

    # 6. Сведения о направлении подготовки / специальности (12 pt, обычный)
    if defn.get('field_info'):
        p_fi = doc.add_paragraph()
        p_fi.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_fi.paragraph_format.line_spacing = 1.0
        p_fi.paragraph_format.space_before = Pt(0)
        p_fi.paragraph_format.space_after = Pt(18)
        p_fi.paragraph_format.first_line_indent = Mm(0)
        r_fi = p_fi.add_run(defn['field_info'])
        set_run_fonts(r_fi, font_name=cfg.PRIMARY_FONT, size_pt=12.0, bold=False)

    # 7. Блок подписей (Приложения Б–М СТО):
    # Должность/роль слева, линия подписи по центру, фамилия справа в одну строку
    roles = defn.get('roles', [])
    if roles:
        table = doc.add_table(rows=0, cols=3)
        table.alignment = WD_TABLE_ALIGNMENT.CENTER
        tblPr = table._tbl.tblPr
        tblBorders = parse_xml(
            '<w:tblBorders xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
            '<w:top w:val="none"/><w:left w:val="none"/><w:bottom w:val="none"/><w:right w:val="none"/>'
            '<w:insideH w:val="none"/><w:insideV w:val="none"/>'
            '</w:tblBorders>'
        )
        tblPr.append(tblBorders)

        col_widths = [Mm(65.0), Mm(45.0), Mm(60.0)]

        for role_name, pos_or_group, person_name in roles:
            # Основная строка: Роль | ____________ | И.О. Фамилия
            row = table.add_row()
            c1, c2, c3 = row.cells
            c1.width = col_widths[0]
            c2.width = col_widths[1]
            c3.width = col_widths[2]

            p1 = c1.paragraphs[0]
            p1.paragraph_format.line_spacing = 1.0
            p1.paragraph_format.space_before = Pt(2)
            p1.paragraph_format.space_after = Pt(0)
            p1.paragraph_format.first_line_indent = Mm(0)
            p1.alignment = WD_ALIGN_PARAGRAPH.LEFT
            r_r = p1.add_run(role_name)
            set_run_fonts(r_r, font_name=cfg.PRIMARY_FONT, size_pt=12.0, bold=False)

            p2 = c2.paragraphs[0]
            p2.paragraph_format.line_spacing = 1.0
            p2.paragraph_format.space_before = Pt(2)
            p2.paragraph_format.space_after = Pt(0)
            p2.paragraph_format.first_line_indent = Mm(0)
            p2.alignment = WD_ALIGN_PARAGRAPH.CENTER
            r_s = p2.add_run("_________________")
            set_run_fonts(r_s, font_name=cfg.PRIMARY_FONT, size_pt=12.0, bold=False)

            p3 = c3.paragraphs[0]
            p3.paragraph_format.line_spacing = 1.0
            p3.paragraph_format.space_before = Pt(2)
            p3.paragraph_format.space_after = Pt(0)
            p3.paragraph_format.first_line_indent = Mm(0)
            p3.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            r_n = p3.add_run(person_name)
            set_run_fonts(r_n, font_name=cfg.PRIMARY_FONT, size_pt=12.0, bold=False)

            # Подстрочная поясняющая подпись: [должность/группа] | (подпись, дата) | пусто
            sub_row = table.add_row()
            sc1, sc2, sc3 = sub_row.cells
            sc1.width = col_widths[0]
            sc2.width = col_widths[1]
            sc3.width = col_widths[2]

            sp1 = sc1.paragraphs[0]
            sp1.paragraph_format.line_spacing = 1.0
            sp1.paragraph_format.space_before = Pt(0)
            sp1.paragraph_format.space_after = Pt(4)
            sp1.paragraph_format.first_line_indent = Mm(0)
            sp1.alignment = WD_ALIGN_PARAGRAPH.LEFT
            if pos_or_group:
                sr1 = sp1.add_run(pos_or_group)
                set_run_fonts(sr1, font_name=cfg.PRIMARY_FONT, size_pt=9.0, bold=False)

            sp2 = sc2.paragraphs[0]
            sp2.paragraph_format.line_spacing = 1.0
            sp2.paragraph_format.space_before = Pt(0)
            sp2.paragraph_format.space_after = Pt(4)
            sp2.paragraph_format.first_line_indent = Mm(0)
            sp2.alignment = WD_ALIGN_PARAGRAPH.CENTER
            sr2 = sp2.add_run("(подпись, дата)")
            set_run_fonts(sr2, font_name=cfg.PRIMARY_FONT, size_pt=9.0, bold=False)

            sp3 = sc3.paragraphs[0]
            sp3.paragraph_format.line_spacing = 1.0
            sp3.paragraph_format.space_before = Pt(0)
            sp3.paragraph_format.space_after = Pt(4)
            sp3.paragraph_format.first_line_indent = Mm(0)

    # 8. Город и год строго 14 pt regular по п. 7.1.2 СТО
    p_bottom = doc.add_paragraph()
    p_bottom.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_bottom.paragraph_format.line_spacing = 1.0
    p_bottom.paragraph_format.space_before = Pt(24)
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
