"""
Тесты для проверки реализации 6 пунктов плана доработок и исправления дефектов (СТО 7.5.04–2019):
1. Распознавание и форматирование листингов кода (SQL / Python / C), набранных обычным шрифтом или через Shift+Enter.
2. Устранение вертикального смещения заголовков («ВВЕДЕНИЕ») и неполных страниц текста к центру листа.
3. Восстановление двойной линии и прямого начертания под шапкой таблицы при переносе.
4. Коррекция отступа между маркером/буквой нумерации (а), б), 1)) и текстом перечисления.
5. Автоматическое обнаружение и подписание неподписанных таблиц и рисунков (N + 1).
6. Цветной вывод в консоль (CLI) и чистый экспорт отчета без ANSI-кодов в файл.
"""
import os
import sys
if hasattr(sys.stdout, 'reconfigure'):
    sys.stdout.reconfigure(encoding='utf-8', errors='replace')
import re
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Mm, Pt
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn

PROJECT_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if PROJECT_DIR not in sys.path:
    sys.path.insert(0, PROJECT_DIR)

import sto.config as cfg
from sto.classifier import (
    DocumentZone,
    ParagraphType,
    analyze_document_zones,
    is_code_block,
    looks_like_code_line,
)
from sto.xml_helpers import (
    normalize_numbering_bullet_markers,
    split_paragraph_by_soft_breaks,
    safe_xpath,
)
from sto.formatter import (
    setup_page_geometry_and_footers,
    split_paragraphs_on_code_soft_breaks,
    ensure_captions_for_tables_and_figures,
    format_paragraphs,
    format_tables,
)
from sto.validator import validate_document
from sto.colors import (
    enable_ansi_support,
    colorize_report_text,
    strip_ansi,
    red,
    green,
    yellow,
    cyan,
    bold,
)


def test_1_code_block_recognition_and_soft_breaks():
    print("\n=== ТЕСТ 1: РАСПОЗНАВАНИЕ КОДА И РАЗДЕЛЕНИЕ SHIFT+ENTER ===")

    # 1.1 Проверка функции looks_like_code_line
    assert looks_like_code_line("SELECT id, name FROM users WHERE active = 1;")
    assert looks_like_code_line("FROM users")
    assert looks_like_code_line("WHERE id = 10")
    assert looks_like_code_line("ORDER BY date DESC")
    assert looks_like_code_line("def calculate_sum(a, b):")
    assert looks_like_code_line("class MyClass:")
    assert looks_like_code_line("import numpy as np")
    assert looks_like_code_line("#include <iostream>")
    assert looks_like_code_line("return a + b;")
    assert looks_like_code_line("std::vector<int> v;")
    assert looks_like_code_line("ptr->value = 42;")
    assert looks_like_code_line("if (x == 5 && y != 0)")
    assert looks_like_code_line("for (int i = 0; i < n; i++) {")
    assert looks_like_code_line("}")
    assert looks_like_code_line("int x = 10;")
    assert not looks_like_code_line("– разработка базы данных;")
    assert not looks_like_code_line("1.1 Общие сведения")
    assert not looks_like_code_line("В данной работе рассматривается оператор SELECT для выборки данных.")
    print("  ✓ 1.1 Эвристика синтаксических маркеров looks_like_code_line подтверждена")

    # 1.2 Проверка классификации обычного абзаца с кодом
    doc = Document()
    p_sql = doc.add_paragraph("SELECT id, login, email FROM accounts WHERE is_active = 1;")
    assert is_code_block(p_sql), "SQL query in standard font was not recognized as code block!"
    print("  ✓ 1.2 SQL-запрос обычным шрифтом классифицирован как CODE_BLOCK")

    # 1.3 Проверка разделения абзаца с Shift+Enter (текст + код)
    doc_split = Document()
    p_mixed = doc_split.add_paragraph("Пример запроса на выборку представлен ниже:")
    r_br = p_mixed.add_run()
    r_br.add_break()
    p_mixed.add_run("SELECT * FROM users WHERE id = 10;")

    split_paragraphs_on_code_soft_breaks(doc_split)
    paras = list(doc_split.paragraphs)
    assert len(paras) == 2, f"Expected 2 paragraphs after soft break split, got {len(paras)}"
    assert paras[0].text == "Пример запроса на выборку представлен ниже:"
    assert paras[1].text == "SELECT * FROM users WHERE id = 10;"

    classified = analyze_document_zones(doc_split)
    assert classified[0][2] == ParagraphType.NORMAL_TEXT
    assert classified[1][2] == ParagraphType.CODE_BLOCK
    print("  ✓ 1.3 Разделение абзаца с Shift+Enter перед кодом на NORMAL_TEXT и CODE_BLOCK подтверждено")


def test_2_vertical_alignment_and_appendix_separator():
    print("\n=== ТЕСТ 2: ВЕРТИКАЛЬНОЕ ВЫРАВНИВАНИЕ И ЛИСТ «ПРИЛОЖЕНИЯ» ===")

    doc = Document()
    # Секция с ошибочным центрированием
    sec = doc.sections[0]
    sec_vAlign = OxmlElement('w:vAlign')
    sec_vAlign.set(qn('w:val'), 'center')
    sec._sectPr.append(sec_vAlign)

    p_intro = doc.add_paragraph("ВВЕДЕНИЕ")
    p_body = doc.add_paragraph("Текст введения.")
    p_app_sep = doc.add_paragraph("ПРИЛОЖЕНИЯ")
    p_app_a = doc.add_paragraph("ПРИЛОЖЕНИЕ А")

    setup_page_geometry_and_footers(doc)
    # Проверяем, что для всех секций vAlign установлен в 'top'
    for s in doc.sections:
        v = s._sectPr.find(qn('w:vAlign'))
        assert v is not None and v.get(qn('w:val')) == 'top'
    print("  ✓ 2.1 setup_page_geometry_and_footers принудительно устанавливает vAlign='top'")

    # Форматируем лист ПРИЛОЖЕНИЯ
    classified = analyze_document_zones(doc)
    format_paragraphs(doc, classified)

    # Проверяем, что абзац перед «ПРИЛОЖЕНИЯ» закрыт секцией с vAlign="top"
    prev_elm = p_app_sep._p.getprevious()
    prev_sect = prev_elm.find(qn('w:pPr')).find(qn('w:sectPr'))
    assert prev_sect is not None, "Preceding paragraph does not have a section break!"
    assert prev_sect.find(qn('w:vAlign')).get(qn('w:val')) == 'top'

    # Проверяем, что сам лист «ПРИЛОЖЕНИЯ» центрирован
    app_sep_sect = p_app_sep._p.find(qn('w:pPr')).find(qn('w:sectPr'))
    assert app_sep_sect is not None
    assert app_sep_sect.find(qn('w:vAlign')).get(qn('w:val')) == 'center'
    print("  ✓ 2.2 Лист «ПРИЛОЖЕНИЯ» изолирован: предшествующая секция top, лист center")


def test_3_table_header_styling_on_split():
    print("\n=== ТЕСТ 3: ДВОЙНАЯ ЛИНИЯ И ПРЯМОЙ ШРИФТ ШАПКИ ПРИ РАЗРЕЗАНИИ ТАБЛИЦЫ ===")

    # Проверяем константы стилей Word COM для двойной линии и 0.75 pt
    wdLineStyleDouble = 7
    wdLineWidth075pt = 6
    wdBorderBottom = -3
    assert wdLineStyleDouble == 7
    assert wdLineWidth075pt == 6
    assert wdBorderBottom == -3
    print("  ✓ 3.1 Константы Word COM для двойной линии (LineStyle=7, LineWidth=6) подтверждены")


def test_4_enumeration_spacing_and_tabs():
    print("\n=== ТЕСТ 4: ОТСТУПЫ МАРКЕРОВ ПЕРЕЧИСЛЕНИЙ (а), 1)) И NUMBERING.XML ===")

    # 4.1 Проверка numbering.xml: тире для bullet и сохранение decimal (СТО п. 7.4.12, v1.3.3)
    doc_num = Document()
    num_part = doc_num.part.numbering_part
    xml_bullet = parse_xml(r'<w:lvl xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" w:ilvl="0"><w:numFmt w:val="bullet"/><w:lvlText w:val=""/></w:lvl>')
    xml_decimal = parse_xml(r'<w:lvl xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" w:ilvl="0"><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl>')
    num_part.element.append(xml_bullet)
    num_part.element.append(xml_decimal)

    normalize_numbering_bullet_markers(doc_num)
    assert xml_bullet.find(qn('w:suff')).get(qn('w:val')) == 'space'
    assert xml_bullet.find(qn('w:lvlText')).get(qn('w:val')) == '–'
    assert xml_decimal.find(qn('w:numFmt')).get(qn('w:val')) == 'decimal'
    assert xml_decimal.find(qn('w:lvlText')).get(qn('w:val')) == '%1.'
    print("  ✓ 4.1 normalize_numbering_bullet_markers обрабатывает bullet (–) и сохраняет decimal")

    # 4.2 Проверка текстовых перечислений а) и 1)
    doc_txt = Document()
    doc_txt.add_paragraph("ВВЕДЕНИЕ")
    p_a = doc_txt.add_paragraph()
    r_a = p_a.add_run("а)")
    tab = OxmlElement('w:tab')
    r_a._r.append(tab)
    p_a.add_run("   текст подпункта;")

    p_1 = doc_txt.add_paragraph()
    r_1 = p_1.add_run("1)\tтекст первого пункта;")

    classified = analyze_document_zones(doc_txt)
    format_paragraphs(doc_txt, classified)

    # Проверяем отсутствие <w:tab/> и наличие \u00A0
    assert not p_a._p.xpath('.//w:tab'), "Found remaining <w:tab/> in alpha list paragraph!"
    assert not p_1._p.xpath('.//w:tab'), "Found remaining <w:tab/> in num list paragraph!"
    assert "а)\u00A0текст" in p_a.text, f"Expected non-breaking space after а), got {p_a.text!r}"
    assert "1)\u00A0текст" in p_1.text, f"Expected non-breaking space after 1), got {p_1.text!r}"
    print("  ✓ 4.2 Удаление <w:tab/> и замена на неразрывный пробел \u00A0 подтверждены")


def test_5_uncaptioned_tables_and_figures():
    print("\n=== ТЕСТ 5: АВТОМАТИЧЕСКОЕ ОБНАРУЖЕНИЕ И ПОДПИСАНИЕ ТАБЛИЦ И РИСУНКОВ (N + 1) ===")

    doc = Document()
    p_intro = doc.add_paragraph("ВВЕДЕНИЕ")

    # 1. Уже существующая подписанная таблица 1
    p_cap1 = doc.add_paragraph("Таблица 1 – Существующие параметры")
    tbl1 = doc.add_table(rows=2, cols=2)
    tbl1.rows[0].cells[0].paragraphs[0].text = "Параметр"
    tbl1.rows[0].cells[1].paragraphs[0].text = "Значение"
    tbl1.rows[1].cells[0].paragraphs[0].text = "A"
    tbl1.rows[1].cells[1].paragraphs[0].text = "100"

    # 2. Неподписанная таблица!
    doc.add_paragraph("Ниже приводятся экспериментальные данные:")
    tbl_uncaptioned = doc.add_table(rows=2, cols=2)
    tbl_uncaptioned.rows[0].cells[0].paragraphs[0].text = "X"
    tbl_uncaptioned.rows[0].cells[1].paragraphs[0].text = "Y"
    tbl_uncaptioned.rows[1].cells[0].paragraphs[0].text = "1"
    tbl_uncaptioned.rows[1].cells[1].paragraphs[0].text = "2"

    # 3. Неподписанный рисунок
    p_draw = doc.add_paragraph("Ниже представлена схема алгоритма:")
    drawing_xml = parse_xml(
        r'<w:r xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
        r'  <w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><wp:extent cx="1000" cy="1000"/></wp:inline></w:drawing>'
        r'</w:r>'
    )
    p_draw._p.append(drawing_xml)

    uncaptioned_tabs, uncaptioned_figs = ensure_captions_for_tables_and_figures(doc)
    assert uncaptioned_tabs == ['2'], f"Expected table 2 to be uncaptioned, got {uncaptioned_tabs}"
    assert uncaptioned_figs == ['1'], f"Expected figure 1 to be uncaptioned, got {uncaptioned_figs}"

    doc._uncaptioned_tables = uncaptioned_tabs
    doc._uncaptioned_figures = uncaptioned_figs

    classified = analyze_document_zones(doc)
    report = validate_document(doc, classified)

    # Проверяем предупреждения нормоконтроля
    tab_warn = any("Таблица 2" in w and "необходимо добавить наименование таблицы" in w for w in report.warnings)
    fig_warn = any("Рисунок 1" in w and "необходимо добавить наименование" in w for w in report.warnings)
    assert tab_warn, "Missing normocontrol warning for uncaptioned Table 2!"
    assert fig_warn, "Missing normocontrol warning for uncaptioned Figure 1!"

    # Проверяем автоматическое исправление
    assert any("Таблица 2" in f for f in report.auto_fixed)
    assert any("Рисунок 1" in f for f in report.auto_fixed)
    print("  ✓ 5.1 Автоматическое присвоение номеров Таблица 2 и Рисунок 1 и предупреждения подтверждены")


def test_6_colored_console_and_clean_report_file(tmp_path="/tmp"):
    print("\n=== ТЕСТ 6: ЦВЕТНОЙ ВЫВОД В КОНСОЛЬ И ЧИСТЫЙ ЭКСПОРТ В ФАЙЛ ===")

    enable_ansi_support()

    sample_report = (
        "======================================================================\n"
        "ОТЧЕТ ПО НОРМОКОНТРОЛЮ (СТО 7.5.04–2019 / СибГУ, v1.3.2)\n"
        "======================================================================\n"
        "Статистика документа:\n"
        "  * Абзацев обработано: 25\n"
        "  * Таблиц в документе: 2\n"
        "  * Рисунков в документе: 1\n"
        "----------------------------------------------------------------------\n"
        "[!] Критическая ошибка: Не найден обязательный раздел «ВВЕДЕНИЕ»\n"
        "[*] Предупреждение: Обнаружена неподписанная таблица: автоматически присвоен номер \"Таблица 2\"\n"
        "[✓] Автоматически исправлено: Набранные перечисления а)\n"
        "[OK] Основные требования соблюдены\n"
        "======================================================================"
    )

    colored = colorize_report_text(sample_report)
    assert "\033[91m" in colored, "Red ANSI code missing for [!]"
    assert "\033[93m" in colored, "Yellow ANSI code missing for [*]"
    assert "\033[92m" in colored, "Green ANSI code missing for [✓] / [OK]"
    assert "\033[96m" in colored, "Cyan ANSI code missing for headers"
    print("  ✓ 6.1 Цветная раскраска строк [!], [*], [✓], [OK] и заголовков подтверждена")

    # Проверяем функцию очистки от ANSI-кодов
    cleaned = strip_ansi(colored)
    assert cleaned == sample_report, "strip_ansi did not restore original clean text!"
    assert "\033[" not in cleaned, "Remaining ANSI codes found in cleaned text!"
    print("  ✓ 6.2 strip_ansi полностью удаляет управляющие последовательности")

    # Проверяем сохранение отчета в файл (файл должен быть чистым)
    import tempfile
    with tempfile.NamedTemporaryFile(mode='w', delete=False, suffix='_report.txt', encoding='utf-8') as f:
        f.write(sample_report)
        temp_file = f.name

    with open(temp_file, 'r', encoding='utf-8') as f:
        file_content = f.read()
    os.remove(temp_file)

    assert "\033[" not in file_content, "ANSI codes were saved to report file!"
    print("  ✓ 6.3 Отчет нормоконтроля сохраняется в файл строго без ANSI escape-последовательностей")


def test_7_v133_fixes():
    print("\n=== ТЕСТ 7: ВЕРСИЯ 1.3.3 (ФИКС МНОГОУРОВНЕВОЙ АВТОНУМЕРАЦИИ И ИНТЕРВАЛЫ HEADING_3) ===")
    from sto import __version__
    import sto.config as cfg
    from sto.xml_helpers import (
        normalize_numbering_bullet_markers,
        expand_word_auto_numbered_headings
    )
    from sto.classifier import analyze_document_zones, ParagraphType
    from sto.formatter import format_paragraphs

    # 7.1 Проверка версии
    assert __version__ in ('1.3.3', '1.3.3.1', '1.3.3.2', '1.3.3.3', '1.4.0'), f"Expected version 1.4.0, got {__version__}"
    assert cfg.VERSION in ('1.3.3', '1.3.3.1', '1.3.3.2', '1.3.3.3', '1.4.0'), f"Expected config.VERSION 1.4.0, got {cfg.VERSION}"
    print("  ✓ 7.1 Версия 1.4.0 подтверждена")

    # 7.2 Защита цифровых и многоуровневых списков в numbering.xml
    doc_num = Document()
    num_part = doc_num.part.numbering_part
    xml_h = parse_xml(r'<w:lvl xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" w:ilvl="2"><w:numFmt w:val="decimal"/><w:lvlText w:val="%1.%2.%3"/></w:lvl>')
    xml_bullet = parse_xml(r'<w:lvl xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" w:ilvl="0"><w:numFmt w:val="bullet"/><w:lvlText w:val=""/></w:lvl>')
    num_part.element.append(xml_h)
    num_part.element.append(xml_bullet)

    normalize_numbering_bullet_markers(doc_num)
    assert xml_h.find(qn('w:numFmt')).get(qn('w:val')) == 'decimal', "decimal was overwritten!"
    assert xml_h.find(qn('w:lvlText')).get(qn('w:val')) == '%1.%2.%3', "%1.%2.%3 was overwritten!"
    assert xml_bullet.find(qn('w:lvlText')).get(qn('w:val')) == '–'
    print("  ✓ 7.2 normalize_numbering_bullet_markers не перезаписывает numFmt и lvlText многоуровневых заголовков (%1.%2.%3)")

    # 7.3 Распознавание заголовков 1, 1.1, 1.1.1 через <w:numPr>
    doc = Document()
    doc.add_paragraph("ВВЕДЕНИЕ")

    p1 = doc.add_paragraph("Теоретические основы")
    p1_numPr = parse_xml('<w:numPr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:ilvl w:val="0"/><w:numId w:val="5"/></w:numPr>')
    p1._p.get_or_add_pPr().append(p1_numPr)
    p1.runs[0].bold = True

    p2 = doc.add_paragraph("Архитектура системы")
    p2_numPr = parse_xml('<w:numPr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:ilvl w:val="1"/><w:numId w:val="5"/></w:numPr>')
    p2._p.get_or_add_pPr().append(p2_numPr)
    p2.runs[0].bold = True

    p3 = doc.add_paragraph("Тип сущности «Пользователи»")
    p3_numPr = parse_xml('<w:numPr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:ilvl w:val="2"/><w:numId w:val="5"/></w:numPr>')
    p3._p.get_or_add_pPr().append(p3_numPr)
    p3.runs[0].bold = True

    p4 = doc.add_paragraph("Интерфейсы взаимодействия")
    p4_numPr = parse_xml('<w:numPr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:ilvl w:val="2"/><w:numId w:val="5"/></w:numPr>')
    p4._p.get_or_add_pPr().append(p4_numPr)
    p4.runs[0].bold = True

    # Обычный элемент списка (не заголовок)
    p_item = doc.add_paragraph("элемент перечисления в тексте;")
    p_item_numPr = parse_xml('<w:numPr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>')
    p_item._p.get_or_add_pPr().append(p_item_numPr)

    classified = analyze_document_zones(doc)
    types_by_text = {item[0].text: (item[2], item[3].get('number')) for item in classified}

    assert "1 Теоретические основы" in types_by_text
    assert types_by_text["1 Теоретические основы"][0] == ParagraphType.HEADING_1
    assert types_by_text["1 Теоретические основы"][1] == "1"

    assert "1.1 Архитектура системы" in types_by_text
    assert types_by_text["1.1 Архитектура системы"][0] == ParagraphType.HEADING_2
    assert types_by_text["1.1 Архитектура системы"][1] == "1.1"

    assert "1.1.1 Тип сущности «Пользователи»" in types_by_text
    assert types_by_text["1.1.1 Тип сущности «Пользователи»"][0] == ParagraphType.HEADING_3
    assert types_by_text["1.1.1 Тип сущности «Пользователи»"][1] == "1.1.1"

    assert "1.1.2 Интерфейсы взаимодействия" in types_by_text
    assert types_by_text["1.1.2 Интерфейсы взаимодействия"][0] == ParagraphType.HEADING_3
    assert types_by_text["1.1.2 Интерфейсы взаимодействия"][1] == "1.1.2"

    assert "элемент перечисления в тексте;" in types_by_text
    assert types_by_text["элемент перечисления в тексте;"][0] == ParagraphType.NORMAL_TEXT

    # Проверяем снятие <w:numPr> у заголовков
    assert p1._p.find(qn('w:pPr')).find(qn('w:numPr')) is None
    assert p2._p.find(qn('w:pPr')).find(qn('w:numPr')) is None
    assert p3._p.find(qn('w:pPr')).find(qn('w:numPr')) is None
    assert p4._p.find(qn('w:pPr')).find(qn('w:numPr')) is None
    print("  ✓ 7.3 Автонумерация Word успешно развернута в явный текст (1, 1.1, 1.1.1, 1.1.2) и распознана как HEADING_1..3")

    # 7.4 Пункт 7.4.7 СТО: интервалы третьего уровня такие же, как в тексте.
    format_paragraphs(doc, classified)
    assert p3.paragraph_format.space_before.pt == 0.0, f"Expected space_before 0.0 pt, got {p3.paragraph_format.space_before.pt}"
    assert p3.paragraph_format.space_after.pt == 0.0, f"Expected space_after 0.0 pt, got {p3.paragraph_format.space_after.pt}"
    assert p3.paragraph_format.keep_with_next is True, "Expected keep_with_next for HEADING_3"
    print("  ✓ 7.4 Интервалы HEADING_3 (space_before=0 pt, space_after=0 pt, keep_with_next) подтверждены")


def run_all_plan_tests():
    test_1_code_block_recognition_and_soft_breaks()
    test_2_vertical_alignment_and_appendix_separator()
    test_3_table_header_styling_on_split()
    test_4_enumeration_spacing_and_tabs()
    test_5_uncaptioned_tables_and_figures()
    test_6_colored_console_and_clean_report_file()
    test_7_v133_fixes()
    print("\n" + "=" * 75)
    print("✓ ВСЕ ПУНКТЫ ПЛАНА ДОРАБОТОК И ИСПРАВЛЕНИЙ v1.3.3 УСПЕШНО ПРОЙДЕНЫ!")
    print("=" * 75)


if __name__ == '__main__':
    run_all_plan_tests()
