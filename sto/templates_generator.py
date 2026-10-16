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
        'title': "ВЫПУСКНАЯ КВАЛИФИКАЦИОННАЯ РАБОТА",
        'subtitle': "БАКАЛАВРСКАЯ РАБОТА",
        'work_label': "на тему: «[НАИМЕНОВАНИЕ ТЕМЫ РАБОТЫ]»",
        'field_info': "Направление подготовки: 09.03.02 Информационные системы и технологии\nНаправленность (профиль): Безопасность автоматизированных систем",
        'roles': [("Руководитель ВКР", "[ученая степень, должность]", "[Инициалы, Фамилия]"),
                  ("Обучающийся", "гр. [Номер группы]", "[Инициалы, Фамилия]")]
    },
    'master': {
        'title': "МАГИСТЕРСКАЯ ДИССЕРТАЦИЯ",
        'subtitle': "ВЫПУСКНАЯ КВАЛИФИКАЦИОННАЯ РАБОТА МАГИСТРА",
        'work_label': "на тему: «[НАИМЕНОВАНИЕ ТЕМЫ ДИССЕРТАЦИИ]»",
        'field_info': "Направление подготовки: 09.04.02 Информационные системы и технологии\nПрограмма: Интеллектуальные информационные системы",
        'roles': [("Научный руководитель", "[ученая степень, звание]", "[Инициалы, Фамилия]"),
                  ("Магистрант", "гр. [Номер группы]", "[Инициалы, Фамилия]")]
    },
    'specialist': {
        'title': "ДИПЛОМНЫЙ ПРОЕКТ (РАБОТА)",
        'subtitle': "ВЫПУСКНАЯ КВАЛИФИКАЦИОННАЯ РАБОТА СПЕЦИАЛИСТА",
        'work_label': "на тему: «[НАИМЕНОВАНИЕ ТЕМЫ ПРОЕКТА]»",
        'field_info': "Специальность: 10.05.03 Информационная безопасность автоматизированных систем",
        'roles': [("Руководитель проекта", "[ученая степень, должность]", "[Инициалы, Фамилия]"),
                  ("Студент-дипломник", "гр. [Номер группы]", "[Инициалы, Фамилия]")]
    },
    'kp': {
        'title': "ПОЯСНИТЕЛЬНАЯ ЗАПИСКА",
        'subtitle': "к курсовому проекту",
        'work_label': "по дисциплине: «[НАИМЕНОВАНИЕ ДИСЦИПЛИНЫ]»\nна тему: «[НАИМЕНОВАНИЕ ТЕМЫ КУРСОВОГО ПРОЕКТА]»",
        'field_info': "Направление: [Код и наименование направления подготовки]",
        'roles': [("Руководитель КП", "[должность, звание]", "[Инициалы, Фамилия]"),
                  ("Обучающийся", "гр. [Номер группы]", "[Инициалы, Фамилия]")]
    },
    'kr': {
        'title': "КУРСОВАЯ РАБОТА",
        'subtitle': "по дисциплине: «[НАИМЕНОВАНИЕ ДИСЦИПЛИНЫ]»",
        'work_label': "на тему: «[НАИМЕНОВАНИЕ ТЕМЫ КУРСОВОЙ РАБОТЫ]»",
        'field_info': "Направление: [Код и наименование направления подготовки]",
        'roles': [("Руководитель КР", "[должность, звание]", "[Инициалы, Фамилия]"),
                  ("Обучающийся", "гр. [Номер группы]", "[Инициалы, Фамилия]")]
    },
    'lab': {
        'title': "ОТЧЕТ ПО ЛАБОРАТОРНОЙ РАБОТЕ № [НОМЕР]",
        'subtitle': "по дисциплине: «[НАИМЕНОВАНИЕ ДИСЦИПЛИНЫ]»",
        'work_label': "на тему: «[НАИМЕНОВАНИЕ ТЕМЫ РАБОТЫ]»",
        'field_info': "Институт информатики и телекоммуникаций",
        'roles': [("Преподаватель", "[должность]", "[Инициалы, Фамилия]"),
                  ("Обучающийся", "гр. [Номер группы]", "[Инициалы, Фамилия]")]
    },
    'prac': {
        'title': "ОТЧЕТ ПО ПРАКТИЧЕСКОЙ РАБОТЕ",
        'subtitle': "по дисциплине: «[НАИМЕНОВАНИЕ ДИСЦИПЛИНЫ]»",
        'work_label': "на тему: «[НАИМЕНОВАНИЕ ТЕМЫ РАБОТЫ]»",
        'field_info': "Институт информатики и телекоммуникаций",
        'roles': [("Преподаватель", "[должность]", "[Инициалы, Фамилия]"),
                  ("Обучающийся", "гр. [Номер группы]", "[Инициалы, Фамилия]")]
    },
    'practice': {
        'title': "ОТЧЕТ ПО ПРАКТИКЕ",
        'subtitle': "о прохождении [производственной / преддипломной] практики",
        'work_label': "Место практики: [Наименование профильной организации / предприятия]",
        'field_info': "Направление подготовки: [Код и профиль]",
        'roles': [("Руководитель от кафедры", "[должность, звание]", "[Инициалы, Фамилия]"),
                  ("Руководитель от профильной организации", "[должность]", "[Инициалы, Фамилия]"),
                  ("Обучающийся", "гр. [Номер группы]", "[Инициалы, Фамилия]")]
    },
    'nir': {
        'title': "ОТЧЕТ О НАУЧНО-ИССЛЕДОВАТЕЛЬСКОЙ РАБОТЕ",
        'subtitle': "по теме:",
        'work_label': "«[НАИМЕНОВАНИЕ ТЕМЫ НАУЧНО-ИССЛЕДОВАТЕЛЬСКОЙ РАБОТЫ]»",
        'field_info': "Институт информатики и телекоммуникаций\nКафедра безопасности информационных технологий",
        'roles': [("Руководитель НИР", "[ученая степень, звание]", "[Инициалы, Фамилия]"),
                  ("Исполнитель", "гр. [Номер группы]", "[Инициалы, Фамилия]")]
    },
    'referat': {
        'title': "РЕФЕРАТ",
        'subtitle': "по дисциплине: «[НАИМЕНОВАНИЕ ДИСЦИПЛИНЫ]»",
        'work_label': "на тему: «[НАИМЕНОВАНИЕ ТЕМЫ РЕФЕРАТА]»",
        'field_info': "Институт информатики и телекоммуникаций",
        'roles': [("Преподаватель", "[должность, звание]", "[Инициалы, Фамилия]"),
                  ("Обучающийся", "гр. [Номер группы]", "[Инициалы, Фамилия]")]
    },
    'esse': {
        'title': "ЭССЕ",
        'subtitle': "по дисциплине: «[НАИМЕНОВАНИЕ ДИСЦИПЛИНЫ]»",
        'work_label': "на тему: «[НАИМЕНОВАНИЕ ТЕМЫ ЭССЕ]»",
        'field_info': "Институт информатики и телекоммуникаций",
        'roles': [("Преподаватель", "[должность, звание]", "[Инициалы, Фамилия]"),
                  ("Обучающийся", "гр. [Номер группы]", "[Инициалы, Фамилия]")]
    }
}


def build_title_page_doc(work_type: str, defn: dict) -> Document:
    """
    Формирует отдельный документ DOCX с безупречной версткой титульного листа
    строго по требованиям СТО 7.5.04–2019 (без лишних пустых строк, с интервалами в pt).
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
    p_header.paragraph_format.space_after = Pt(36)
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

    # 2. Название документа (16 pt, полужирный, все прописные)
    p_title = doc.add_paragraph()
    p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_title.paragraph_format.line_spacing = 1.0
    p_title.paragraph_format.space_before = Pt(24)
    p_title.paragraph_format.space_after = Pt(12)
    p_title.paragraph_format.first_line_indent = Mm(0)
    r_t = p_title.add_run(defn['title'])
    set_run_fonts(r_t, font_name=cfg.PRIMARY_FONT, size_pt=16.0, bold=True)

    if defn.get('subtitle'):
        p_sub = doc.add_paragraph()
        p_sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_sub.paragraph_format.line_spacing = 1.0
        p_sub.paragraph_format.space_before = Pt(0)
        p_sub.paragraph_format.space_after = Pt(18)
        p_sub.paragraph_format.first_line_indent = Mm(0)
        r_s = p_sub.add_run(defn['subtitle'])
        set_run_fonts(r_s, font_name=cfg.PRIMARY_FONT, size_pt=14.0, bold=False)

    # 3. Тема и профиль
    p_theme = doc.add_paragraph()
    p_theme.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_theme.paragraph_format.line_spacing = 1.0
    p_theme.paragraph_format.space_before = Pt(12)
    p_theme.paragraph_format.space_after = Pt(18)
    p_theme.paragraph_format.first_line_indent = Mm(0)
    r_th = p_theme.add_run(defn['work_label'])
    set_run_fonts(r_th, font_name=cfg.PRIMARY_FONT, size_pt=14.0, bold=True)

    if defn.get('field_info'):
        p_fi = doc.add_paragraph()
        p_fi.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_fi.paragraph_format.line_spacing = 1.0
        p_fi.paragraph_format.space_before = Pt(6)
        p_fi.paragraph_format.space_after = Pt(36)
        p_fi.paragraph_format.first_line_indent = Mm(0)
        r_fi = p_fi.add_run(defn['field_info'])
        set_run_fonts(r_fi, font_name=cfg.PRIMARY_FONT, size_pt=12.0, bold=False)

    # 4. Блок подписей (выровнен вправо или отступ слева 90 мм)
    p_sign = doc.add_paragraph()
    p_sign.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p_sign.paragraph_format.line_spacing = 1.15
    p_sign.paragraph_format.space_before = Pt(24)
    p_sign.paragraph_format.space_after = Pt(48)
    p_sign.paragraph_format.left_indent = Mm(90.0)
    p_sign.paragraph_format.first_line_indent = Mm(0)

    sign_lines = []
    for role_name, pos, name in defn.get('roles', []):
        sign_lines.append(f"{role_name}:")
        sign_lines.append(f"{pos}")
        sign_lines.append(f"___________ {name}")
        sign_lines.append("")

    for i, s_line in enumerate(sign_lines):
        if i > 0:
            p_sign.add_run("\n")
        r_sig = p_sign.add_run(s_line)
        set_run_fonts(r_sig, font_name=cfg.PRIMARY_FONT, size_pt=12.0)

    # 5. Город и год внизу страницы
    p_bottom = doc.add_paragraph()
    p_bottom.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_bottom.paragraph_format.line_spacing = 1.0
    p_bottom.paragraph_format.space_before = Pt(36)
    p_bottom.paragraph_format.space_after = Pt(0)
    p_bottom.paragraph_format.first_line_indent = Mm(0)
    r_b = p_bottom.add_run("Красноярск 2026")
    set_run_fonts(r_b, font_name=cfg.PRIMARY_FONT, size_pt=12.0, bold=False)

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
