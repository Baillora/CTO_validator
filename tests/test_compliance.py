import os
import sys
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Mm, Pt

PROJECT_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if PROJECT_DIR not in sys.path:
    sys.path.insert(0, PROJECT_DIR)

if hasattr(sys.stdout, 'reconfigure'):
    try:
        sys.stdout.reconfigure(encoding='utf-8', errors='replace')
    except Exception:
        pass

import sto.config as cfg
from sto.classifier import DocumentZone, ParagraphType, classify_document, RE_APPENDIX_SEPARATOR
from sto.typography import clean_run_text, apply_latin_italics
from sto.formatter import (
    process_docx_document,
    format_paragraphs,
    format_tables,
    protect_title_assignment_paragraphs,
    RE_TABLE_CONTINUATION
)
from sto.validator import validate_document


def test_sto_full_compliance():
    print("\n=== ТЕСТ: ПОЛНОЕ СООТВЕТСТВИЕ СТО 7.5.04–2019 (10 НОВЫХ ТРЕБОВАНИЙ) ===")

    # 1. Запасной шрифт (п. 7.1.2 СТО)
    assert cfg.FALLBACK_FONT == 'Astra Serif', f"FALLBACK_FONT is '{cfg.FALLBACK_FONT}', expected 'Astra Serif'!"
    print("  ✓ 1. Название запасного шрифта: 'Astra Serif' подтверждено")

    # 2. Интервалы по СТО (п. 7.4.7, 7.5.1: два пробела 32 пт, один пробел 16 пт)
    assert cfg.LINE_SPACING_PT == 16.0
    assert cfg.SPACING_HEADING_1_BEFORE == 32.0
    assert cfg.SPACING_HEADING_1_AFTER == 16.0
    assert cfg.SPACING_HEADING_2_BEFORE == 16.0
    assert cfg.SPACING_HEADING_2_AFTER == 16.0
    assert cfg.SPACING_FORMULA_BEFORE == 16.0
    assert cfg.SPACING_FORMULA_AFTER == 16.0
    print("  ✓ 2. Абзацные интервалы LINE=16 pt (заголовок 1: 32/16 пт, заголовок 2: 16/16 пт, формулы: 16/16 пт) подтверждены")

    # 3. Сохранение полужирного и курсива в тексте (п. 7.1.2) и защита авторского курсива аббревиатур
    doc_bold = Document()
    p_body = doc_bold.add_paragraph()
    r1 = p_body.add_run("В данной работе рассматривается ")
    r2 = p_body.add_run("база данных")
    r2.bold = True
    r3 = p_body.add_run(", а также протокол ")
    r4 = p_body.add_run("HTTP")
    r4.italic = True
    r5 = p_body.add_run(" и сервер DNS.")

    classified_bold = [(p_body, DocumentZone.BODY, ParagraphType.NORMAL_TEXT, {})]
    format_paragraphs(doc_bold, classified_bold)
    assert any(r.bold is True and "база данных" in r.text for r in p_body.runs), "Полужирный термин был срезан!"
    assert any(r.italic is True and "HTTP" in r.text for r in p_body.runs), "Авторский курсив аббревиатуры HTTP был снят!"
    assert any(r.italic and "DNS" in r.text for r in p_body.runs), "Латинская аббревиатура DNS должна быть выделена курсивом"
    print("  ✓ 3. Сохранение авторского полужирного и курсива (включая аббревиатуры) по п. 7.1.2 подтверждено")

    # 4. Перечисления по п. 7.4.12 СТО (набранные а) и вложенные 1))
    doc_lists = Document()
    p_a = doc_lists.add_paragraph("а) первый уровень перечисления;")
    p_1 = doc_lists.add_paragraph("1) второй уровень перечисления детализации;")
    classified_lists = [
        (p_a, DocumentZone.BODY, ParagraphType.NORMAL_TEXT, {}),
        (p_1, DocumentZone.BODY, ParagraphType.NORMAL_TEXT, {})
    ]
    format_paragraphs(doc_lists, classified_lists)
    assert round(p_a.paragraph_format.first_line_indent.mm, 1) == 12.5
    assert round(p_a.paragraph_format.left_indent.mm, 1) == 0.0
    assert round(p_1.paragraph_format.first_line_indent.mm, 1) == 12.5
    assert round(p_1.paragraph_format.left_indent.mm, 1) == 8.0, f"Left indent for 1) is {p_1.paragraph_format.left_indent.mm}, expected 8.0 mm!"
    print("  ✓ 4. Набранные перечисления а) (отступ 12.5 мм) и вложенные 1) (смещение вправо 8 мм) подтверждены")

    # 5. Лист-разделитель «ПРИЛОЖЕНИЯ» (п. 7.10.8) и проверка нумерации источников (п. 7.9.2)
    doc_sep = Document()
    doc_sep.add_paragraph("СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ")
    doc_sep.add_paragraph("1 Иванов И.И. Теория баз данных. – М.: Наука, 2020. – 150 с.")
    doc_sep.add_paragraph("Петров П.П. Практика программирования. – СПб.: БХВ, 2021. – 200 с.")
    p_sep = doc_sep.add_paragraph("ПРИЛОЖЕНИЯ")
    doc_sep.add_paragraph("ПРИЛОЖЕНИЕ А (обязательное) – Листинг")

    classified_sep = classify_document(doc_sep)
    sep_item = next((item for item in classified_sep if item[0]._p is p_sep._p), None)
    assert sep_item is not None, "Лист-разделитель не найден!"
    assert sep_item[2] == ParagraphType.APPENDIX_SEPARATOR, f"p_type is {sep_item[2]}, expected APPENDIX_SEPARATOR!"

    rep_sep = validate_document(doc_sep, classified_sep)
    assert rep_sep.stats['sources_count'] == 2, f"sources_count is {rep_sep.stats['sources_count']}, expected 2!"
    assert any("не пронумерована" in w for w in rep_sep.warnings), "Предупреждение о непронумерованном источнике не сработало!"

    format_paragraphs(doc_sep, classified_sep)
    assert p_sep.alignment == WD_ALIGN_PARAGRAPH.CENTER
    assert p_sep.paragraph_format.first_line_indent.mm == 0.0
    assert p_sep.runs[0].font.bold is True
    print("  ✓ 5. Лист «ПРИЛОЖЕНИЯ» (APPENDIX_SEPARATOR, центрирование, исключение из источников) и нумерация записей подтверждены")

    # 6. Правило 3 строк для заголовков (п. 7.4.10 СТО)
    doc_h = Document()
    p_head = doc_h.add_paragraph("1 ОСНОВНАЯ ЧАСТЬ")
    p_short = doc_h.add_paragraph("Короткий первый абзац после заголовка.")
    classified_h = [
        (p_head, DocumentZone.BODY, ParagraphType.HEADING_1, {'clean_title': '1 ОСНОВНАЯ ЧАСТЬ'}),
        (p_short, DocumentZone.BODY, ParagraphType.NORMAL_TEXT, {})
    ]
    format_paragraphs(doc_h, classified_h)
    assert p_head.paragraph_format.keep_with_next is True
    assert p_short.paragraph_format.widow_control is True
    assert p_short.paragraph_format.keep_together is True, "keep_together не выставлен для короткого абзаца после заголовка!"
    print("  ✓ 6. Защита заголовка от отрыва (keep_with_next, widow_control, keep_together) подтверждена")

    # 7. Подзаголовки граф таблицы (п. 7.6.8 СТО)
    from docx.oxml import OxmlElement
    doc_tbl = Document()
    t = doc_tbl.add_table(rows=3, cols=2)
    t.rows[1]._tr.get_or_add_trPr().append(OxmlElement('w:tblHeader'))
    t.rows[0].cells[0].text = "Наименование показателя."
    t.rows[0].cells[1].text = "Значение"
    t.rows[1].cells[0].text = "В том числе НДС"
    t.rows[1].cells[1].text = "Количество штук"
    t.rows[2].cells[0].text = "Данные 1"
    t.rows[2].cells[1].text = "100"
    format_tables(doc_tbl)
    assert t.rows[0].cells[0].paragraphs[0].text == "Наименование показателя"
    assert t.rows[1].cells[0].paragraphs[0].text.startswith("в том числе"), f"Подзаголовок графы не строчный: {t.rows[1].cells[0].paragraphs[0].text}"
    assert t.rows[1].cells[1].paragraphs[0].text.startswith("Количество"), f"Самостоятельный подзаголовок не прописной: {t.rows[1].cells[1].paragraphs[0].text}"
    print("  ✓ 7. Подзаголовки граф таблицы (строчные для «в том числе» и прописные для самостоятельных) подтверждены")

    # 8. Метки переноса для приложений-таблиц (п. 7.10.5 СТО)
    assert RE_TABLE_CONTINUATION.match("Продолжение приложения А") is not None
    assert RE_TABLE_CONTINUATION.match("Окончание приложения Б") is not None
    print("  ✓ 8. Регулярное выражение «Продолжение/Окончание приложения» (п. 7.10.5) подтверждено")

    # 9. Шапка титульного листа пользователя (п. 7.1.2 СТО: 11/12/14 пт)
    doc_user_t = Document()
    doc_user_t.add_paragraph("министерство науки и высшего образования российской федерации")
    doc_user_t.add_paragraph("Федеральное государственное автономное образовательное учреждение высшего образования")
    doc_user_t.add_paragraph("Сибирский государственный университет науки и технологий")
    doc_user_t.add_paragraph("ВВЕДЕНИЕ")

    classified_user_t = classify_document(doc_user_t)
    rep_user_t = validate_document(doc_user_t, classified_user_t)
    assert any("наименование министерства должно быть напечатано прописными буквами" in w for w in rep_user_t.warnings)
    assert any("наименование университета должно быть заключено в кавычки" in w for w in rep_user_t.warnings)

    protect_title_assignment_paragraphs(doc_user_t)
    assert doc_user_t.paragraphs[0].text == "МИНИСТЕРСТВО НАУКИ И ВЫСШЕГО ОБРАЗОВАНИЯ РОССИЙСКОЙ ФЕДЕРАЦИИ"
    assert doc_user_t.paragraphs[0].runs[0].font.size.pt == 11.0
    assert doc_user_t.paragraphs[0].runs[0].font.bold is True
    assert doc_user_t.paragraphs[1].runs[0].font.size.pt == 12.0
    assert not doc_user_t.paragraphs[1].runs[0].font.bold
    assert doc_user_t.paragraphs[2].text == "«Сибирский государственный университет науки и технологий»"
    assert doc_user_t.paragraphs[2].runs[0].font.size.pt == 14.0
    assert doc_user_t.paragraphs[2].runs[0].font.bold is True
    print("  ✓ 9. Валидация и автоформатирование шапки титульного листа (11/12/14 пт) подтверждены")

    # 10. Физические величины по ГОСТ 8.417 и п. 7.3.5 СТО
    sample_text = "Время отклика составило 15 сек, площадь 20 кв.м, объем 5 куб.м, погрешность 5 % при массе 10 кг."
    doc_units = Document()
    doc_units.add_paragraph("ВВЕДЕНИЕ")
    p_u = doc_units.add_paragraph(sample_text)
    classified_u = classify_document(doc_units)
    rep_u = validate_document(doc_units, classified_u)
    assert any("устаревшее обозначение единицы времени «15 сек»" in w for w in rep_u.warnings)
    assert any("устаревшее обозначение единицы площади/объема" in w for w in rep_u.warnings)
    assert not any("перед знаком процента «%» обнаружен лишний пробел" in w for w in rep_u.warnings)

    cleaned = clean_run_text(sample_text)
    assert "15\u00A0с" in cleaned
    assert "20\u00A0м²" in cleaned
    assert "5\u00A0м³" in cleaned
    assert "5\u00a0%" in cleaned
    assert "10\u00A0кг" in cleaned
    print("  ✓ 10. Валидация и автоисправление единиц измерения по ГОСТ 8.417 (с, м², м³, %, неразрывные пробелы) подтверждены")

    # 11. Списки Word в numbering.xml (п. 7.4.12 СТО, v1.3.3)
    from sto.xml_helpers import normalize_numbering_bullet_markers
    from docx.oxml import parse_xml
    from docx.oxml.ns import qn
    doc_num = Document()
    num_part = doc_num.part.numbering_part
    xml_bullet = parse_xml(r'<w:lvl xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" w:ilvl="0"><w:numFmt w:val="bullet"/><w:lvlText w:val=""/></w:lvl>')
    xml_lvl0 = parse_xml(r'<w:lvl xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" w:ilvl="0"><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl>')
    xml_lvl1 = parse_xml(r'<w:lvl xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" w:ilvl="1"><w:numFmt w:val="decimal"/><w:lvlText w:val="%1.%2"/></w:lvl>')
    num_part.element.append(xml_bullet)
    num_part.element.append(xml_lvl0)
    num_part.element.append(xml_lvl1)

    normalize_numbering_bullet_markers(doc_num)
    # Маркированные списки получают тире и шрифт Liberation Serif
    assert xml_bullet.find(qn('w:lvlText')).get(qn('w:val')) == '–'
    assert xml_bullet.find(qn('w:suff')).get(qn('w:val')) == 'space'
    # Цифровые и многоуровневые списки (decimal) категорически сохраняются без искажения
    assert xml_lvl0.find(qn('w:numFmt')).get(qn('w:val')) == 'decimal'
    assert xml_lvl0.find(qn('w:lvlText')).get(qn('w:val')) == '%1.'
    assert xml_lvl1.find(qn('w:numFmt')).get(qn('w:val')) == 'decimal'
    assert xml_lvl1.find(qn('w:lvlText')).get(qn('w:val')) == '%1.%2'
    print("  ✓ 11. Word numbering.xml (тире для bullet, сохранение decimal и %1.%2 для заголовков) подтверждены")

    print("\n=======================================================")
    print("✓ ВСЕ 10 ТРЕБОВАНИЙ СТО 7.5.04–2019 УСПЕШНО ПРОЙДЕНЫ!")
    print("=======================================================")


if __name__ == '__main__':
    test_sto_full_compliance()
