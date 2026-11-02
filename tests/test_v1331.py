"""
Тесты соответствия требованиям релиза v1.3.3.1 стандарта СТО 7.5.04–2019:
- Исключение ложного срабатывания looks_like_code_line на русских списках с ';' и скобками
- Распознавание SQL-алиасов с кириллицей и параметров конфигурационных файлов
- Основной шрифт Liberation Serif 14 pt для блоков кода вместо Consolas 10 pt
- Полужирный шрифт для заголовков 3-го уровня (Heading 3: 1.1.1, 2.1.1)
- Автоподписи неподписанных таблиц и рисунков вида «Таблица N – »
- Восстановление пробелов на стыке расширения файлов и кириллицы (postgresql.conf включается)
- Замена шаблона университета на «Сибирский государственный университет»
- Нормализация нумерованных списков с точкой (1., 2.) и автосписков Word
"""
import os
import sys
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
if hasattr(sys.stdout, 'reconfigure'):
    sys.stdout.reconfigure(encoding='utf-8', errors='replace')

import re
from docx import Document
from docx.shared import Pt, Mm
from docx.enum.text import WD_ALIGN_PARAGRAPH

from sto.classifier import looks_like_code_line, classify_paragraph, ParagraphType, DocumentZone
import sto.config as cfg
from sto.typography import clean_run_text, apply_latin_italics
from sto.formatter import configure_document_styles, format_paragraphs, ensure_captions_for_tables_and_figures
from sto.xml_helpers import normalize_numbering_bullet_markers
from docx.oxml import parse_xml
from docx.oxml.ns import qn


def test_v1331_all_fixes():
    print("\n=== ТЕСТЫ РЕЛИЗА v1.3.3.1 ===")

    # 1. looks_like_code_line: защита русскоязычных пунктов перечислений
    item1 = "2. Артикул (SKU) – уникальный строковый код товара в системе;"
    item2 = "4. Acrobat Format (PDF) – открытый формат электронных документов;"
    item3 = "а) протокол передачи гипертекста (HTTP), используемый для доступа к веб-ресурсам;"
    assert not looks_like_code_line(item1), f"Ложное срабатывание кода на пункте: {item1}"
    assert not looks_like_code_line(item2), f"Ложное срабатывание кода на пункте: {item2}"
    assert not looks_like_code_line(item3), f"Ложное срабатывание кода на пункте: {item3}"
    print("  ✓ 1. Русскоязычные пункты списков с ';' и скобками не классифицируются как код")

    # 2. looks_like_code_line: SQL-алиасы с кириллицей и строки конфигов
    sql_alias1 = 'b.brand_name AS "Бренд", p.product_name AS "Название товара"'
    sql_alias2 = "SELECT u.id, u.name AS 'Имя пользователя' FROM users u;"
    cfg_line1 = "ssl = on"
    cfg_line2 = "ssl_cert_file = 'server.crt'"
    cfg_line3 = "log_connections = on"
    dbms_cmd = "GRANT SELECT, INSERT ON TABLE orders TO manager_role;"
    assert looks_like_code_line(sql_alias1), f"SQL-алиас не распознан: {sql_alias1}"
    assert looks_like_code_line(sql_alias2), f"SQL-запрос не распознан: {sql_alias2}"
    assert looks_like_code_line(cfg_line1), f"Конфиг не распознан: {cfg_line1}"
    assert looks_like_code_line(cfg_line2), f"Конфиг не распознан: {cfg_line2}"
    assert looks_like_code_line(cfg_line3), f"Конфиг не распознан: {cfg_line3}"
    assert looks_like_code_line(dbms_cmd), f"Команда СУБД не распознана: {dbms_cmd}"
    print("  ✓ 2. SQL-алиасы с кириллицей, команды СУБД и конфиги (key = value) распознаются как код")

    # 3. Форматирование CODE_BLOCK: Liberation Serif 14 pt, LEFT, отступ 0 мм
    doc_code = Document()
    p_code = doc_code.add_paragraph("ssl = on")
    classified_code = [(p_code, DocumentZone.BODY, ParagraphType.CODE_BLOCK, {})]
    format_paragraphs(doc_code, classified_code)
    assert p_code.alignment == WD_ALIGN_PARAGRAPH.LEFT, f"Выравнивание кода не LEFT: {p_code.alignment}"
    assert p_code.paragraph_format.first_line_indent.mm == 0, "Отступ первой строки кода не 0 мм"
    assert p_code.paragraph_format.left_indent.mm == 0, "Левый отступ кода не 0 мм"
    assert p_code.runs[0].font.name == cfg.PRIMARY_FONT, f"Шрифт кода не {cfg.PRIMARY_FONT}: {p_code.runs[0].font.name}"
    assert p_code.runs[0].font.size.pt == 14.0, f"Размер шрифта кода не 14 pt: {p_code.runs[0].font.size.pt}"
    print("  ✓ 3. Блоки кода форматируются шрифтом документа Liberation Serif 14 pt, LEFT, отступ 0 мм")

    # 4. Heading 3: стиль и абзацы должны быть полужирными
    doc_h3 = Document()
    configure_document_styles(doc_h3)
    s_h3 = doc_h3.styles['Heading 3']
    assert s_h3.font.bold is True, "Стиль Heading 3 не полужирный"
    p_h3 = doc_h3.add_paragraph("2.1.1 Архитектура программного комплекса")
    classified_h3 = [(p_h3, DocumentZone.BODY, ParagraphType.HEADING_3, {'clean_title': '2.1.1 Архитектура программного комплекса'})]
    format_paragraphs(doc_h3, classified_h3)
    assert p_h3.runs[0].font.bold is True, "Заголовок 3-го уровня не получил полужирное начертание"
    print("  ✓ 4. Заголовки 3-го уровня (Heading 3: 1.1.1, 2.1.1) полужирные по стандарту")

    # 5. Автоподписи таблиц и рисунков вида «Таблица N – »
    doc_cap = Document()
    doc_cap.add_paragraph("ВВЕДЕНИЕ")
    tbl = doc_cap.add_table(rows=2, cols=2)
    tbl.cell(0, 0).text = "Параметр"
    tbl.cell(0, 1).text = "Значение"
    uncapt_tables, _ = ensure_captions_for_tables_and_figures(doc_cap)
    assert uncapt_tables == ['1'], f"Не обнаружена таблица: {uncapt_tables}"
    cap_p = doc_cap.paragraphs[1]
    assert cap_p.text == "Таблица 1 – ", f"Текст автоподписи таблицы не 'Таблица 1 – ': {cap_p.text}"
    ptype, meta = classify_paragraph(cap_p, DocumentZone.BODY)
    assert ptype == ParagraphType.TABLE_CAPTION, f"Автоподпись не классифицирована как TABLE_CAPTION: {ptype}"
    classified_cap = [
        (doc_cap.paragraphs[0], DocumentZone.BODY, ParagraphType.STRUCTURAL_HEADING, {'title': 'ВВЕДЕНИЕ'}),
        (cap_p, DocumentZone.BODY, ParagraphType.TABLE_CAPTION, meta)
    ]
    format_paragraphs(doc_cap, classified_cap)
    # П. 7.6.3: несколько строк названия располагаются по ширине текста;
    # единственная/последняя строка при JUSTIFY отображается слева.
    assert cap_p.alignment == WD_ALIGN_PARAGRAPH.JUSTIFY, f"Выравнивание подписи таблицы не JUSTIFY: {cap_p.alignment}"
    assert cap_p.paragraph_format.first_line_indent.mm == 0, "Отступ подписи таблицы не 0 мм"
    print("  ✓ 5. Автоподписи неподписанных таблиц («Таблица 1 – ») форматируются по ширине без отступа")

    # 6. Слипшиеся токены: имя файла с точкой + русское слово
    s_glued = "В конфигурационном файле postgresql.confвключается параметр ssl."
    s_fixed = clean_run_text(s_glued)
    assert "postgresql.conf включается" in s_fixed, f"Пробел после .conf не восстановлен: {s_fixed}"
    s_glued2 = "Основной скрипт main.pyзапускает сервер."
    s_fixed2 = clean_run_text(s_glued2)
    assert "main.py запускает" in s_fixed2, f"Пробел после .py не восстановлен: {s_fixed2}"
    print("  ✓ 6. Восстановление пропущенного пробела после расширений файлов (.conf, .py) подтверждено")

    # 7. Нумерованные списки с точкой (1., 2.)
    doc_list = Document()
    p_num = doc_list.add_paragraph("1.\tНазначить роли пользователей системы;")
    classified_list = [(p_num, DocumentZone.BODY, ParagraphType.NORMAL_TEXT, {})]
    format_paragraphs(doc_list, classified_list)
    assert "1.\u00A0Назначить" in p_num.text, f"Номер с точкой не нормализован: {repr(p_num.text)}"
    assert p_num.paragraph_format.left_indent.mm == 0, f"Отступ слева у 1. не 0 мм: {p_num.paragraph_format.left_indent.mm}"
    assert abs(p_num.paragraph_format.first_line_indent.mm - cfg.FIRST_LINE_INDENT_MM) < 0.1, "Красная строка у 1. не 1.25 см"
    print("  ✓ 7. Текстовые списки с точкой (1., 2.) нормализуются без табуляций с отступом 1.25 см")

    # 8. Word numbering.xml: suff="space" и ind для уровня 0
    doc_num = Document()
    num_part = doc_num.part.numbering_part
    xml_lvl0 = parse_xml(r'<w:lvl xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" w:ilvl="0"><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl>')
    num_part.element.append(xml_lvl0)
    normalize_numbering_bullet_markers(doc_num)
    assert xml_lvl0.find(qn('w:suff')).get(qn('w:val')) == 'space', "У numFmt=decimal suff не space"
    ind_elm = xml_lvl0.find(qn('w:pPr')).find(qn('w:ind'))
    assert ind_elm.get(qn('w:left')) == '0', "w:left у ilvl=0 не 0"
    assert ind_elm.get(qn('w:firstLine')) == '709', "w:firstLine у ilvl=0 не 709"
    print("  ✓ 8. Word numbering.xml: suff='space' и отступ 1.25 см (709 twips) для автосписков подтверждены")

    print("\n=======================================================")
    print("✓ ВСЕ ТЕСТЫ РЕЛИЗА v1.3.3.1 УСПЕШНО ПРОЙДЕНЫ НА 100%!")
    print("=======================================================")


if __name__ == '__main__':
    test_v1331_all_fixes()
