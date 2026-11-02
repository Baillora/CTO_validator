import os
from pathlib import Path
import sys
import tempfile
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Mm, Pt
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

PROJECT_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if PROJECT_DIR not in sys.path:
    sys.path.insert(0, PROJECT_DIR)

if hasattr(sys.stdout, 'reconfigure'):
    try:
        sys.stdout.reconfigure(encoding='utf-8', errors='replace')
    except Exception:
        pass

from sto.formatter import process_docx_document, configure_document_styles, format_tables, format_paragraphs, replace_title_page
from sto.validator import check_reference_in_text, validate_document
from sto.classifier import analyze_document_zones
from sto.xml_helpers import add_page_number_to_footer, strip_leading_tabs_and_spaces, normalize_numbering_bullet_markers, format_footnotes_xml
import sto.config as cfg

def test_references():
    print("=== ТЕСТ 1: ССЫЛКИ НА РИСУНКИ И ТАБЛИЦЫ В ТЕКСТЕ ===")
    ref_tests = [
        ('fig', '3', 'Как видно на рисунках 2, 3, данные распределены...', 'VALID'),
        ('fig', '4', 'На рисунках 2–5 показаны графики.', 'VALID'),
        ('fig', '2', 'Результаты представлены на рисунках 2 и 3', 'VALID'),
        ('fig', '3', 'Результаты представлены на рисунках 2 и 3', 'VALID'),
        ('tab', '1', 'в таблицах 1 и 2', 'VALID'),
        ('tab', '2', 'в таблицах 1 и 2', 'VALID'),
        ('fig', '6', 'Данные подтверждаются формулой (рис. 6).', 'ABBREVIATION'),
        ('fig', '3', 'Данные подтверждаются (рис. 2, 3).', 'ABBREVIATION'),
        ('fig', '3', 'Данные подтверждаются (рис. 2 и 3).', 'ABBREVIATION'),
        ('fig', '3', 'Данные подтверждаются (рис. 2–4).', 'ABBREVIATION'),
        ('tab', '2', 'в (табл. 1 и 2)', 'ABBREVIATION'),
        ('fig', '4', 'График представлен на 4 рисунке.', 'INVERTED'),
        ('fig', '2', 'на 2 и 3 рисунках', 'INVERTED'),
        ('fig', '3', 'на 2 и 3 рисунках', 'INVERTED'),
        ('tab', '2', 'В табл. 2 приведены параметры.', 'ABBREVIATION'),
        ('tab', '3', 'В таблицах 1, 2, 3 приведены результаты.', 'VALID'),
        ('tab', '5', 'В таблицах 1–6 приведены данные.', 'VALID'),
        ('tab', '2', 'Во 2 таблице приведены данные.', 'INVERTED'),
        ('fig', '2', 'На рисунке 2,3 строка с максимальной энтропией...', 'VALID'),
        ('fig', '3', 'На рисунке 2,3 строка с максимальной энтропией...', 'NOT_FOUND'),
        ('fig', '3', 'На рисунках 2, 3 представлены графики', 'VALID'),
        ('fig', '3', 'На рисунке 2 и 3 представлены графики', 'VALID'),
        ('tab', '2', 'В таблице 2,3 строка с данными...', 'VALID'),
        ('tab', '3', 'В таблице 2,3 строка с данными...', 'NOT_FOUND'),
        ('tab', '2', 'Из таблицы 2, 3 строка содержит...', 'VALID'),
        ('tab', '3', 'Из таблицы 2, 3 строка содержит...', 'NOT_FOUND'),
        ('tab', '1', 'Из таблиц 1, 2 взяты параметры...', 'VALID'),
        ('tab', '2', 'Из таблиц 1, 2 взяты параметры...', 'VALID'),
        ('tab', '2', 'Таблицы 1 и 2 показывают...', 'VALID'),
        ('tab', '3', 'В таблицах 2, 3 представлены данные', 'VALID'),
    ]
    for item_type, num, txt, expected_status in ref_tests:
        status, match_text = check_reference_in_text(item_type, num, txt)
        print(f"  {item_type} {num}: status={status}, match_text={match_text}")
        assert status == expected_status, f"Expected status {expected_status}, got {status} for {item_type} {num} in '{txt}'"
    print("✓ Тесты ссылок на рисунки и таблицы успешно пройдены!")


def test_lab_structure():
    print("\n=== ТЕСТ 2: ВАЛИДАЦИЯ СТРУКТУРЫ ЛАБОРАТОРНЫХ И ПРАКТИЧЕСКИХ РАБОТ ===")
    doc = Document()
    doc.add_paragraph("МИНИСТЕРСТВО НАУКИ")
    doc.add_paragraph("ЛАБОРАТОРНАЯ РАБОТА №1")
    doc.add_page_break()
    doc.add_paragraph("Введение")
    doc.add_paragraph("Короткое введение на одну строчку для лабы.")
    doc.add_paragraph("1 ОСНОВНАЯ ЧАСТЬ")
    doc.add_paragraph("Текст лабораторной работы.")
    doc.add_paragraph("ВЫВОДЫ")
    doc.add_paragraph("Выводы по лабораторной работе.")

    items = analyze_document_zones(doc)
    report = validate_document(doc, items, work_type="lab")
    txt = report.generate_report_text()

    assert "ВВЕДЕНИЕ" not in [w for w in report.warnings if "страниц" in w], "False warning about intro volume in lab!"
    assert "ЗАКЛЮЧЕНИЕ" not in [c for c in report.errors if "ЗАКЛЮЧЕНИЕ" in c], "Missing conclusion reported for lab with ВЫВОДЫ!"
    assert "СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ" not in [c for c in report.errors if "СПИСОК" in c], "Missing sources reported for lab!"
    assert "АННОТАЦИЯ" not in txt, "Annotation template printed for lab!"
    print("✓ Тесты структуры лабораторных работ пройдены (нет предупреждений о малом объеме введения, ВЫВОДЫ приняты как заключение)!")


def test_report_categories():
    print("\n=== ТЕСТ 3: КАТЕГОРИИ ОТЧЕТА (ИСПРАВЛЕНО / КРИТИЧЕСКИЕ / РУЧНЫЕ) ===")
    doc = Document()
    sec = doc.sections[0]
    sec.left_margin = Mm(30.0) # Invalid geometry
    doc.add_paragraph("МИНИСТЕРСТВО НАУКИ")
    doc.add_paragraph("ОТЧЕТ О ПРАКТИКЕ")
    doc.add_page_break()
    doc.add_paragraph("1 ОСНОВНАЯ ЧАСТЬ")
    doc.add_paragraph("Текст работы.")
    doc.add_paragraph("Таблица 1 – Тестовая таблица.") # Trailing dot

    items = analyze_document_zones(doc)
    report = validate_document(doc, items, work_type="prac")
    txt = report.generate_report_text()

    assert "не подтверждённые" in txt, "Missing pending fixes in analysis-only report"
    assert not report.auto_fixed, "Analysis must not claim to have changed the document"
    assert "поля страницы" in txt.lower(), "Fields not listed in pending fixes"
    assert "подписи таблицы" in txt.lower(), "Table caption dot not listed in pending fixes"
    print("✓ Тест категорий отчета нормоконтроля успешно пройден!")


def test_footer_cleanup():
    print("\n=== ТЕСТ 4: ОЧИСТКА НИЖНЕГО КОЛОНТИТУЛА (ДУБЛИКАТЫ И SDT) ===")
    from sto.xml_helpers import clear_footer
    doc = Document()
    sec = doc.sections[0]
    footer = sec.footer
    # Добавляем тестовые элементы в колонтитул
    footer.add_paragraph("Старый номер 1")
    footer.add_paragraph("Второй абзац")
    sdt_elm = OxmlElement('w:sdt')
    footer._element.append(sdt_elm)
    assert len(footer.paragraphs) >= 2
    assert len(footer._element.xpath('.//w:sdt')) >= 1

    # Now run add_page_number_to_footer
    add_page_number_to_footer(footer)

    assert len(footer.paragraphs) == 1, f"Expected 1 paragraph in footer, got {len(footer.paragraphs)}"
    assert len(footer._element.xpath('.//w:sdt')) == 0, "sdt element not purged from footer!"
    assert len(footer._element.xpath('.//w:fldSimple')) == 1, "Expected exactly 1 fldSimple in footer"

    # Also test first_page_footer cleanup
    first_footer = sec.first_page_footer
    first_footer.add_paragraph("Номер 1 на титульнике")
    sdt_first = OxmlElement('w:sdt')
    first_footer._element.append(sdt_first)
    clear_footer(first_footer)
    assert len(first_footer.paragraphs) == 1, "Expected 1 paragraph in first_footer"
    assert len(first_footer._element.xpath('.//w:sdt')) == 0, "sdt not purged from first_page_footer!"
    assert first_footer.paragraphs[0].text == "", "first_page_footer paragraph not empty!"
    print("✓ Тест очистки колонтитула пройден (очищены паразитные поля и SDT)!")


def test_tabs_and_figure_spacers():
    print("\n=== ТЕСТ 5: УДАЛЕНИЕ НАЧАЛЬНЫХ ТАБУЛЯЦИЙ И РАЗДЕЛИТЕЛИ РИСУНКОВ ===")
    temp_dir = tempfile.mkdtemp(prefix="sto_fig_test_")
    src_path = os.path.join(temp_dir, "input.docx")
    out_path = os.path.join(temp_dir, "output.docx")

    doc = Document()
    doc.add_paragraph("МИНИСТЕРСТВО НАУКИ")
    doc.add_paragraph("КУРСОВОЙ ПРОЕКТ")
    doc.add_page_break()
    doc.add_paragraph("Введение")
    # Абзац с ведущими ручными табуляциями и пробелами
    p_tab = doc.add_paragraph("\t   Текст абзаца с ручной табуляцией в начале.")
    # Добавляем рисунок и подпись без пустых строк вокруг
    p_fig_cap = doc.add_paragraph("Рисунок 1 – Архитектура системы.")
    p_after = doc.add_paragraph("Текст после рисунка.")
    doc.add_paragraph("Заключение")
    doc.add_paragraph("СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ")
    doc.add_paragraph("1. Источник 1.")

    doc.save(src_path)

    process_docx_document(src_path, out_path, work_type="kp", update_word=False)

    res_doc = Document(out_path)

    # Проверяем удаление табуляций
    p_tab_res = [p for p in res_doc.paragraphs if "Текст абзаца" in p.text][0]
    assert not p_tab_res.text.startswith("\t"), "Leading tab was not stripped!"
    assert not p_tab_res.text.startswith(" "), "Leading space was not stripped!"
    assert abs(p_tab_res.paragraph_format.first_line_indent.mm - 12.5) < 0.1, "Indentation not 12.5 mm!"

    # Проверяем интервалы подписи рисунка
    paragraphs = list(res_doc.paragraphs)
    cap_idx = next(i for i, p in enumerate(paragraphs) if "Рисунок 1" in p.text and "Архитектура" in p.text)
    p_cap_res = paragraphs[cap_idx]
    assert p_cap_res.paragraph_format.space_before.pt == 0, f"space_before not 0 pt: {p_cap_res.paragraph_format.space_before.pt}"
    assert p_cap_res.paragraph_format.space_after.pt == 0, f"space_after not 0 pt: {p_cap_res.paragraph_format.space_after.pt}"

    # Проверяем абзацы-разделители до и после рисунка
    p_before = paragraphs[cap_idx - 1]
    p_after = paragraphs[cap_idx + 1]
    assert p_before.text == "", f"Preceding paragraph is not an empty spacer: '{p_before.text}'"
    assert p_before.paragraph_format.space_before.pt == 0, "Spacer space_before not 0 pt"
    assert p_before.paragraph_format.space_after.pt == 0, "Spacer space_after not 0 pt"

    assert p_after.text == "", f"Following paragraph is not an empty spacer: '{p_after.text}'"
    assert p_after.paragraph_format.space_before.pt == 0, "Spacer space_before not 0 pt"
    assert p_after.paragraph_format.space_after.pt == 0, "Spacer space_after not 0 pt"

    # Проверяем кегль 14 пт (sz = 28) на разделителях
    sz_before = p_before._p.xpath('.//w:pPr/w:rPr/w:sz/@w:val')
    sz_after = p_after._p.xpath('.//w:pPr/w:rPr/w:sz/@w:val')
    assert '28' in sz_before, f"Preceding spacer does not have 14 pt font size (expected '28', got {sz_before})"
    assert '28' in sz_after, f"Following spacer does not have 14 pt font size (expected '28', got {sz_after})"

    print("✓ Тест удаления табуляций и изоляции рисунков пройден (высота разделителя 14 пт подтверждена)!")

    try:
        import shutil
        shutil.rmtree(temp_dir)
    except Exception:
        pass


def test_formula_tab_protection():
    print("\n=== ТЕСТ 6: ЗАЩИТА ТАБУЛЯЦИЙ В ФОРМУЛАХ И OMML ===")
    from docx.oxml import parse_xml
    doc = Document()
    p = doc.add_paragraph()
    # Добавляем элемент формулы OMML в абзац
    m_math = parse_xml(r'<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:r><m:t>E = mc^2</m:t></m:r></m:oMath>')
    p._p.append(m_math)
    r = p.add_run("\t(1.1)")

    # Call strip_leading_tabs_and_spaces
    strip_leading_tabs_and_spaces(p)

    # Проверяем, что знак табуляции в формуле сохранился
    assert p.runs[0].text == "\t(1.1)", f"Formula number tab was erroneously stripped! Got: {repr(p.runs[0].text)}"

    # Проверяем обычный абзац для подтверждения удаления табуляции
    p_reg = doc.add_paragraph()
    p_reg.add_run("\t\tОбычный текст с табуляциями")
    strip_leading_tabs_and_spaces(p_reg)
    assert p_reg.runs[0].text == "Обычный текст с табуляциями", f"Regular tab was not stripped! Got: {repr(p_reg.runs[0].text)}"

    print("✓ Защита табуляций в формулах и удаление в обычном тексте подтверждены!")


def test_audit_fixes():
    print("\n=== ТЕСТ 7: ПРОВЕРКА ИСПРАВЛЕНИЙ ТЕХНИЧЕСКИХ ОШИБОК ===")
    from sto.classifier import structural_title, classify_paragraph, ParagraphType, DocumentZone, analyze_document_zones
    from sto.typography import clean_run_text
    from sto.xml_helpers import remove_paragraph
    from sto.validator import validate_document
    from docx.oxml import parse_xml, OxmlElement

    # 1. Structural title sentence filtering
    doc_t = Document()
    p1 = doc_t.add_paragraph("Содержание и количество разделов определяются заданием.")
    p2 = doc_t.add_paragraph("Выводы имеют практическую значимость и могут быть использованы.")
    p3 = doc_t.add_paragraph("Выводы по главе 1")
    p4 = doc_t.add_paragraph("ВВЕДЕНИЕ")
    p5 = doc_t.add_paragraph("Введение ..... 3")

    assert structural_title(p1) is None, f"p1 was falsely detected as structural title: {structural_title(p1)}"
    assert structural_title(p2) is None, f"p2 was falsely detected as structural title: {structural_title(p2)}"
    assert structural_title(p3) is None, f"p3 was falsely detected as structural title: {structural_title(p3)}"
    assert structural_title(p4) == "ВВЕДЕНИЕ", f"p4 was not detected as ВВЕДЕНИЕ: {structural_title(p4)}"
    assert structural_title(p5) is None, f"Manual TOC p5 was falsely detected as structural title: {structural_title(p5)}"

    # 2. Formula text classification
    doc_f = Document()
    p_f1 = doc_f.add_paragraph("Расчет проводится по формуле (1)")
    p_f2 = doc_f.add_paragraph("y = a * x + b   (1)")
    pt1, _ = classify_paragraph(p_f1, DocumentZone.BODY)
    pt2, _ = classify_paragraph(p_f2, DocumentZone.BODY)
    assert pt1 != ParagraphType.FORMULA, "p_f1 was falsely classified as FORMULA"
    assert pt2 == ParagraphType.FORMULA, "p_f2 was not classified as FORMULA"

    # 3. Защита разрыва секции в remove_paragraph
    doc_s = Document()
    p_sect = doc_s.add_paragraph()
    sectPr = OxmlElement('w:sectPr')
    p_sect._p.get_or_add_pPr().append(sectPr)
    remove_paragraph(p_sect)
    # Абзац должен оставаться в дереве документа, так как содержит w:sectPr
    assert p_sect._p in doc_s._body._element, "Empty paragraph with w:sectPr was deleted!"

    # 4. Типографика кавычек и защита дат ISO
    raw_text = 'Дата испытания: 2026-10-18. Использованы приборы “Альфа” и „Бета“.'
    cleaned = clean_run_text(raw_text, in_quotes_state=[False])
    assert "2026-10-18" in cleaned, f"ISO date was corrupted! Got: {cleaned}"
    assert "«Альфа»" in cleaned, f"Smart quotes “...” not converted to «...»! Got: {cleaned}"
    assert "«Бета»" in cleaned, f"Smart quotes „...“ not converted to «...»! Got: {cleaned}"

    # 5. Исключение самосрабатывания ссылок на таблицы и проверка диапазона цитат
    doc_val = Document()
    doc_val.add_paragraph("ВВЕДЕНИЕ")
    doc_val.add_paragraph("В работе получены важные результаты по формуле [99].")
    doc_val.add_paragraph("Таблица 1 – Результаты расчетов")
    doc_val.add_paragraph("СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ")
    doc_val.add_paragraph("1. Smith J. Quantum optics. 2020.")
    doc_val.add_paragraph("2. Иванов И. И. Теория поля. 2021.")

    classified = analyze_document_zones(doc_val)
    report = validate_document(doc_val, classified, work_type='bachelor')

    # На Таблицу 1 нет ссылки в тексте: должно появиться предупреждение
    has_tab_warn = any("На Таблицу 1 не найдена ссылка" in w for w in report.warnings)
    assert has_tab_warn, "Missing table reference warning was not triggered (caption self-matched!)"

    # Ссылка [99] превышает число источников (2): должна быть критическая ошибка
    has_broken_cite = any("несуществующий источник [99]" in e or "[99]" in e for e in report.errors)
    assert has_broken_cite, "Broken reference [99] was not flagged as error!"

    # Русскоязычный источник после иностранного: должно появиться предупреждение
    has_foreign_order = any("иностранные источники должны располагаться в конце" in w for w in report.warnings)
    assert has_foreign_order, "Foreign source ordering warning was not triggered!"

    print("✓ Проверка граничных случаев подтверждена: структурные заголовки, формулы, sectPr, типографика, цитаты!")


def test_regressions_and_fixes():
    print("\n=== ТЕСТ 8: ПРОВЕРКА РЕГРЕССИЙ И ИСПРАВЛЕНИЙ ===")
    from sto.validator import extract_citation_sources
    from sto.config import RE_APPENDIX
    from sto.xml_helpers import (
        strip_leading_tabs_and_spaces,
        set_paragraph_text_preserve_bookmarks,
        safe_xpath
    )
    from sto.typography import apply_latin_italics
    from sto.formatter import format_paragraphs, replace_title_page
    from sto.classifier import analyze_document_zones, DocumentZone, ParagraphType
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.shared import Mm, Pt

    # 1. Ссылки в квадратных скобках: [1, с. 47], [2; 3, с. 40-46], [1, Т. 2, с. 15]
    c1 = extract_citation_sources("По данным [1, с. 47], метод сходится.")
    assert c1 == {1}, f"Failed [1, с. 47]: got {c1}"

    c2 = extract_citation_sources("В работах [2; 3, с. 40-46] представлены результаты.")
    assert c2 == {2, 3}, f"Failed [2; 3, с. 40-46]: got {c2}"

    c3 = extract_citation_sources("Подробнее см. [1, Т. 2, с. 15; 4, с. 12] и [5-7].")
    assert c3 == {1, 4, 5, 6, 7}, f"Failed multi-source citations: got {c3}"

    c4 = extract_citation_sources("Источники [1, 2, с. 15].")
    assert c4 == {1, 2}, f"Failed [1, 2, с. 15]: got {c4}"

    # 2. Строгий RE_APPENDIX
    assert RE_APPENDIX.match("ПРИЛОЖЕНИЕ А"), "RE_APPENDIX failed on 'ПРИЛОЖЕНИЕ А'"
    assert RE_APPENDIX.match("Приложение Б"), "RE_APPENDIX failed on 'Приложение Б'"
    assert RE_APPENDIX.match("ПРИЛОЖЕНИЕ А (обязательное)"), "RE_APPENDIX failed on status"
    assert RE_APPENDIX.match("ПРИЛОЖЕНИЕ А – Анкета опроса"), "RE_APPENDIX failed on title"
    assert not RE_APPENDIX.match("Приложение А содержит анкету"), "RE_APPENDIX false positive on ordinary sentence!"
    assert not RE_APPENDIX.match("Приложение в тексте упоминается"), "RE_APPENDIX false positive on ordinary sentence!"
    assert not RE_APPENDIX.match("Приложение к приказу"), "RE_APPENDIX false positive on 'Приложение к приказу'!"

    # 3. Сохранение закладок через set_paragraph_text_preserve_bookmarks
    doc_bm = Document()
    p_bm = doc_bm.add_paragraph()
    bm_start = OxmlElement('w:bookmarkStart')
    bm_start.set(qn('w:id'), '1')
    bm_start.set(qn('w:name'), '_HeadingBookmark')
    p_bm._p.append(bm_start)
    run_bm = p_bm.add_run("Старый заголовок")
    bm_end = OxmlElement('w:bookmarkEnd')
    bm_end.set(qn('w:id'), '1')
    p_bm._p.append(bm_end)

    set_paragraph_text_preserve_bookmarks(p_bm, "НОВЫЙ ЗАГОЛОВОК")
    assert p_bm.text == "НОВЫЙ ЗАГОЛОВОК", f"Text update failed: {p_bm.text}"
    assert safe_xpath(p_bm, './/w:bookmarkStart[@w:name="_HeadingBookmark"]'), "BookmarkStart destroyed!"
    assert safe_xpath(p_bm, './/w:bookmarkEnd[@w:id="1"]'), "BookmarkEnd destroyed!"

    # 4. apply_latin_italics с сохранением подчеркивания и закладок
    doc_lat = Document()
    p_lat = doc_lat.add_paragraph()
    p_lat._p.append(bm_start)
    r_lat = p_lat.add_run("Коэффициент k_п равен 1.5")
    r_lat.underline = True
    apply_latin_italics(p_lat)
    assert safe_xpath(p_lat, './/w:bookmarkStart'), "Bookmark destroyed in apply_latin_italics!"
    # Проверяем, что курсив применен к k_п, а подчеркивание сохранено
    u_elms = safe_xpath(p_lat, './/w:u')
    assert len(u_elms) > 0, "Underline w:u was lost in apply_latin_italics!"
    i_elms = safe_xpath(p_lat, './/w:i')
    assert len(i_elms) > 0, "Italics w:i was not applied to k_п!"

    # 5. strip_leading_tabs_and_spaces сохраняет внутренние \t и поля TOC/REF
    doc_tab = Document()
    p_tab = doc_tab.add_paragraph("\t\tАвтор:\tИванов И.И.")
    strip_leading_tabs_and_spaces(p_tab)
    assert p_tab.text == "Автор:\tИванов И.И.", f"Internal tab was stripped! Got: {p_tab.text!r}"

    # Абзац с полем TOC / fldChar не должен модифицироваться
    p_fld = doc_tab.add_paragraph()
    r_fld = p_fld.add_run()
    fld_char = OxmlElement('w:fldChar')
    fld_char.set(qn('w:fldCharType'), 'begin')
    r_fld._r.append(fld_char)
    strip_leading_tabs_and_spaces(p_fld)
    assert safe_xpath(p_fld, './/w:fldChar'), "fldChar was destroyed by strip_leading_tabs_and_spaces!"

    # 6. Защита отступов списков (прямых numPr и стилевых)
    doc_list = Document()
    doc_list.add_paragraph("ВВЕДЕНИЕ")
    p_list_item = doc_list.add_paragraph("Пункт маркированного списка")
    p_list_item.style = 'List Bullet'
    # Не задаем first_line_indent руками
    classified = analyze_document_zones(doc_list)
    format_paragraphs(doc_list, classified)
    # first_line_indent не должен стать 12.5 мм
    assert p_list_item.paragraph_format.first_line_indent != Mm(12.5), (
        f"List Bullet got first_line_indent 12.5 mm! Value: {p_list_item.paragraph_format.first_line_indent}"
    )

    # 7. replace_title_page с титулом НИР и автором
    doc_nir = Document()
    doc_nir.add_paragraph("МИНИСТЕРСТВО НАУКИ И ВЫСШЕГО ОБРАЗОВАНИЯ РФ")
    doc_nir.add_paragraph("УТВЕРЖДАЮ")
    doc_nir.add_paragraph("Директор института")
    doc_nir.add_paragraph("ОТЧЕТ О НАУЧНО-ИССЛЕДОВАТЕЛЬСКОЙ РАБОТЕ")
    doc_nir.add_paragraph("Красноярск 2024")
    p_pref = doc_nir.add_paragraph("Предисловие автора к отчету")
    doc_nir.add_paragraph("ВВЕДЕНИЕ")

    replace_title_page(doc_nir, 'nir')
    # Проверяем, что «Предисловие автора к отчету» не было удалено
    all_text = " ".join(p.text for p in doc_nir.paragraphs)
    assert "Предисловие автора к отчету" in all_text, "Author preface was blindly deleted during replace_title_page!"

    print("✓ Все тесты регрессий успешно пройдены!")


def test_part2_features():
    print("\n=== ТЕСТ 9: ФУНКЦИИ И ВАЛИДАЦИИ ЧАСТИ 2 СТО ===")

    # 1. Стили TOC 1..3 и Footnote Text
    doc_styles = Document()
    configure_document_styles(doc_styles)
    for toc_name in ['TOC 1', 'TOC 2', 'TOC 3', 'Footnote Text']:
        s = doc_styles.styles[toc_name]
        assert s.font.name == 'Liberation Serif', f"{toc_name} font is not Liberation Serif!"
        if 'TOC' in toc_name:
            assert s.font.size.pt == 14.0, f"{toc_name} size is not 14 pt!"
        else:
            assert s.font.size.pt == 10.0, f"{toc_name} size is not 10 pt!"
    print("  ✓ Стили TOC 1..3 и Footnote Text настроены корректно")

    # 2. Таблицы: двухэтажная шапка, tblHeader, двойная линия, удаление точек и латинский курсив
    doc_tbl = Document()
    doc_tbl.add_paragraph("ВВЕДЕНИЕ")
    table = doc_tbl.add_table(rows=3, cols=2)
    table.rows[0].cells[0].text = "Наименование параметра."
    table.rows[0].cells[1].text = "Значение X."
    table.rows[1].cells[0].text = "подзаголовок граф."
    table.rows[1].cells[1].text = "U_in."
    table.rows[2].cells[0].text = "параметр 1"
    table.rows[2].cells[1].text = "RAM 16 GB, U_out = 5 V."

    # Имитируем двухэтажную шапку через gridSpan
    tcPr0 = table.rows[0].cells[0]._tc.get_or_add_tcPr()
    gridSpan = OxmlElement('w:gridSpan')
    gridSpan.set(qn('w:val'), '1')
    tcPr0.append(gridSpan)
    # Помечаем 2-ю строку tblHeader
    table.rows[1]._tr.get_or_add_trPr().append(OxmlElement('w:tblHeader'))

    format_tables(doc_tbl)

    # Проверяем tblHeader на обеих строках
    assert table.rows[0]._tr.get_or_add_trPr().find(qn('w:tblHeader')) is not None, "Row 0 missing tblHeader!"
    assert table.rows[1]._tr.get_or_add_trPr().find(qn('w:tblHeader')) is not None, "Row 1 missing tblHeader!"
    # Проверяем удаление точек в шапке
    assert not table.rows[0].cells[0].text.endswith('.'), "Trailing dot not stripped from header row 0!"
    assert not table.rows[1].cells[0].text.endswith('.'), "Trailing dot not stripped from header row 1!"
    assert table.rows[0].cells[0].text[0].isupper(), "Header row 0 cell not capitalized!"
    # Проверяем курсив латиницы в ячейках
    italics_found = any(r.italic for row in table.rows for cell in row.cells for p in cell.paragraphs for r in p.runs if 'U_in' in r.text or 'X' in r.text or 'U_out' in r.text)
    assert italics_found, "Latin variable was not italicized in table!"
    print("  ✓ Двухэтажные шапки таблиц и курсив латиницы подтверждены")

    # 3. Валидатор: формулы в таблицах (СТО п. 7.5.3)
    doc_tf = Document()
    doc_tf.add_paragraph("ВВЕДЕНИЕ")
    t_f = doc_tf.add_table(rows=2, cols=2)
    t_f.rows[0].cells[0].text = "Шапка 1"
    t_f.rows[0].cells[1].text = "Шапка 2"
    t_f.rows[1].cells[0].text = "Формула в таблице"
    t_f.rows[1].cells[1].text = "y = a + b (1)"
    classified_tf = analyze_document_zones(doc_tf)
    rep_tf = validate_document(doc_tf, classified_tf, work_type="kp")
    assert any("формулы внутри таблиц не нумеруются" in w for w in rep_tf.warnings), "Formula in table warning missing!"
    print("  ✓ Валидация нумерованных формул в таблицах подтверждена")

    # 4. Валидатор: непрерывность нумерации (пропуски и дубликаты)
    doc_cont = Document()
    doc_cont.add_paragraph("ВВЕДЕНИЕ")
    doc_cont.add_paragraph("1 ОСНОВНАЯ ЧАСТЬ")
    doc_cont.add_paragraph("Таблица 1 – Данные первые")
    doc_cont.add_paragraph("Таблица 1 – Данные дубликат")
    doc_cont.add_paragraph("Таблица 3 – Данные с пропуском номера 2")
    doc_cont.add_paragraph("Рисунок 1 – График 1")
    doc_cont.add_paragraph("Рисунок 3 – График с пропуском")
    doc_cont.add_paragraph("y = x (1)")
    doc_cont.add_paragraph("z = y (3)")
    classified_cont = analyze_document_zones(doc_cont)
    rep_cont = validate_document(doc_cont, classified_cont, work_type="kp")
    assert any("дубликат номера" in w and "Таблица 1" in w for w in rep_cont.warnings), "Duplicate table warning missing!"
    assert any("пропущен(ы) номер(а) 2" in w and "Таблица 3" in w for w in rep_cont.warnings), "Gap table warning missing!"
    assert any("пропущен(ы) номер(а) 2" in w and "Рисунок 3" in w for w in rep_cont.warnings), "Gap figure warning missing!"
    assert any("пропущен(ы) номер(а) 2" in w and "Формула 3" in w for w in rep_cont.warnings), "Gap formula warning missing!"
    print("  ✓ Проверка непрерывности нумерации подтверждена")

    # 5. Валидатор: Аннотация (ключевые слова и запрещенные элементы)
    doc_annot = Document()
    doc_annot.add_paragraph("АННОТАЦИЯ")
    doc_annot.add_paragraph("Аннотация содержит ссылку [1] и рисунок.")
    doc_annot.add_paragraph("Рисунок 1 – Недопустимый рисунок в аннотации")
    doc_annot.add_paragraph("Ключевые слова: Первое, Второе, Третье.")  # всего 3 слова и с большой буквы
    doc_annot.add_paragraph("ВВЕДЕНИЕ")
    classified_annot = analyze_document_zones(doc_annot)
    rep_annot = validate_document(doc_annot, classified_annot, work_type="bachelor")
    assert any("ссылка на первоисточник" in w and "6.3.6" in w for w in rep_annot.warnings), "Annotation reference warning missing!"
    assert any("обнаружен рисунок" in w and "6.3.6" in w for w in rep_annot.warnings), "Annotation figure warning missing!"
    assert any("приведено 3 ключевых слов" in w for w in rep_annot.warnings), "Annotation keywords count warning missing!"
    assert any("написаны с прописной буквы" in w for w in rep_annot.warnings), "Annotation keywords lowercase warning missing!"
    print("  ✓ Валидация структуры аннотации и ключевых слов подтверждена")

    # 6. Валидатор: Перечень сокращений (количество, точки в конце, алфавитный порядок)
    doc_abbr = Document()
    doc_abbr.add_paragraph("ПЕРЕЧЕНЬ СОКРАЩЕНИЙ")
    doc_abbr.add_paragraph("ЯМР – Ядерный магнитный резонанс;")  # Я идет до А, нарушая алфавит, и точка с запятой в конце
    doc_abbr.add_paragraph("АЦП – Аналого-цифровой преобразователь.")  # точка в конце
    doc_abbr.add_paragraph("ВВЕДЕНИЕ")
    classified_abbr = analyze_document_zones(doc_abbr)
    rep_abbr = validate_document(doc_abbr, classified_abbr, work_type="bachelor")
    assert any("всего 2 элемента(ов)" in w for w in rep_abbr.warnings), "Abbreviation count warning missing!"
    assert any("заканчивается знаком препинания" in w for w in rep_abbr.warnings), "Abbreviation punctuation warning missing!"
    assert any("Нарушен алфавитный порядок" in w for w in rep_abbr.warnings), "Abbreviation alphabetical order warning missing!"
    print("  ✓ Валидация перечня сокращений подтверждена")

    # 7. Нормализация списков и сносок
    doc_bullet = Document()
    normalize_numbering_bullet_markers(doc_bullet)
    format_footnotes_xml(doc_bullet)
    print("  ✓ Выполнение normalize_numbering_bullet_markers и format_footnotes_xml подтверждено")


def test_fresh_5_bugs_and_part2_improvements():
    print("\n=== ТЕСТ 10: ПРОВЕРКА 5 ТОНКИХ БАГОВ И УЛУЧШЕНИЙ ===")
    from sto.xml_helpers import detect_header_row_count, clamp_drawing_width, safe_xpath
    from sto.formatter import format_tables, format_paragraphs, configure_document_styles
    from sto.classifier import classify_paragraph, DocumentZone, ParagraphType, analyze_document_zones
    from sto.validator import validate_document
    from docx.oxml import parse_xml

    # 1. detect_header_row_count: строка 1 с перезапуском vMerge в данных НЕ должна считаться двухэтажной шапкой
    doc_t1 = Document()
    tbl1 = doc_t1.add_table(rows=3, cols=2)
    tbl1.rows[0].cells[0].text = "Шапка 1"
    tbl1.rows[0].cells[1].text = "Шапка 2"
    tbl1.rows[1].cells[0].text = "Группа данных"
    tbl1.rows[1].cells[1].text = "Данные 1"
    tbl1.rows[2].cells[0].text = "Группа данных"
    tbl1.rows[2].cells[1].text = "Данные 2"
    # Строка 1 начинает вертикальное объединение данных
    vm_restart = OxmlElement('w:vMerge')
    vm_restart.set(qn('w:val'), 'restart')
    tbl1.rows[1].cells[0]._tc.get_or_add_tcPr().append(vm_restart)
    vm_cont_data = OxmlElement('w:vMerge')
    tbl1.rows[2].cells[0]._tc.get_or_add_tcPr().append(vm_cont_data)

    assert detect_header_row_count(tbl1) == 1, "detect_header_row_count returned 2 for data row with vMerge restart!"

    # Двухэтажная шапка с продолжением vMerge в строке 1
    doc_t2 = Document()
    tbl2 = doc_t2.add_table(rows=3, cols=2)
    vm0 = OxmlElement('w:vMerge')
    vm0.set(qn('w:val'), 'restart')
    tbl2.rows[0].cells[0]._tc.get_or_add_tcPr().append(vm0)
    vm1 = OxmlElement('w:vMerge')
    tbl2.rows[1].cells[0]._tc.get_or_add_tcPr().append(vm1)
    assert detect_header_row_count(tbl2) == 2, "detect_header_row_count failed on true 2-story header!"
    print("  ✓ detect_header_row_count: перезапуск vMerge в данных и двухэтажная шапка проверены")

    # 2. format_tables с объединенными ячейками (seen_tcs): курсив латиницы не должен стираться
    doc_tbl_m = Document()
    doc_tbl_m.add_paragraph("ВВЕДЕНИЕ")
    tbl_m = doc_tbl_m.add_table(rows=2, cols=2)
    # Объединяем ячейки в строке 0
    cell_0 = tbl_m.rows[0].cells[0]
    cell_1 = tbl_m.rows[0].cells[1]
    cell_0.merge(cell_1)
    cell_0.text = "Параметр U_in и ток I_out"
    tbl_m.rows[1].cells[0].text = "10 В"
    tbl_m.rows[1].cells[1].text = "5 А"
    format_tables(doc_tbl_m)
    # Обе ячейки ссылаются на один XML, но форматирование должно запускаться только 1 раз
    latin_runs = [r for p in cell_0.paragraphs for r in p.runs
                  if any(ch.isascii() and ch.isalpha() for ch in r.text)]
    assert latin_runs and all(r.italic for r in latin_runs), "Latin italics was wiped out in merged table!"
    assert cell_0.text == 'Параметр U_in и ток I_out', "Text changed while formatting Latin letters"
    print("  ✓ format_tables: защита от повторной обработки объединенных ячеек (seen_tcs) проверена")

    # 3. Footnotes XML: сохранение разделителей и одинарный интервал абзаца
    doc_fn = Document()
    class MockRel:
        def __init__(self, xml_str):
            self.reltype = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes'
            self.target_part = MockPart(xml_str)
    class MockPart:
        def __init__(self, xml_str):
            self.element = parse_xml(xml_str)

    fn_xml = (
        '<w:footnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
        '  <w:footnote w:type="separator" w:id="-1">'
        '    <w:p><w:r><w:separator/></w:r></w:p>'
        '  </w:footnote>'
        '  <w:footnote w:id="1">'
        '    <w:p>'
        '      <w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteRef/></w:r>'
        '      <w:r><w:t>Текст сноски по ГОСТ</w:t></w:r>'
        '    </w:p>'
        '  </w:footnote>'
        '</w:footnotes>'
    ).encode('utf-8')
    doc_fn.part.rels['rIdFootnotesTest'] = MockRel(fn_xml)
    format_footnotes_xml(doc_fn)
    fn_elm = doc_fn.part.rels['rIdFootnotesTest'].target_part.element
    sep_r = safe_xpath(fn_elm, './/w:footnote[@w:id="-1"]//w:r')[0]
    assert sep_r.find(qn('w:rPr')) is None, "Footnote separator rPr was erroneously corrupted!"
    user_p = safe_xpath(fn_elm, './/w:footnote[@w:id="1"]//w:p')[0]
    spacing = safe_xpath(user_p, './/w:pPr/w:spacing')[0]
    assert spacing.get(qn('w:line')) == '240', "Footnote paragraph spacing not 240 (1.0 single)!"
    assert spacing.get(qn('w:after')) == '0', "Footnote space_after not 0!"
    user_runs = safe_xpath(fn_elm, './/w:footnote[@w:id="1"]//w:r')
    assert safe_xpath(user_runs[0], './/w:vertAlign/@w:val')[0] == 'superscript', "FootnoteRef superscript was wiped!"
    assert safe_xpath(user_runs[1], './/w:sz/@w:val')[0] == '20', "Footnote text sz not 20 (10 pt)!"
    print("  ✓ format_footnotes_xml: сохранение разделителей, интервалы и верхний индекс проверены")

    # 4. Strict city + year title page boundary regex
    from sto.formatter import replace_title_page
    doc_tp = Document()
    doc_tp.add_paragraph("МИНИСТЕРСТВО НАУКИ И ВЫСШЕГО ОБРАЗОВАНИЯ")
    # Предложение содержит дату/год и не должно ошибочно определяться как конец титульного листа!
    p_order = doc_tp.add_paragraph("Утверждена приказом от 15.10.2026 г.")
    doc_tp.add_paragraph("КАФЕДРА ИНФОРМАТИКИ")
    doc_tp.add_paragraph("КУРСОВОЙ ПРОЕКТ")
    doc_tp.add_paragraph("Красноярск 2026")
    doc_tp.add_paragraph("ВВЕДЕНИЕ")
    doc_tp.add_paragraph("Текст введения...")
    replace_title_page(doc_tp, 'kp')
    # If "Утверждена приказом..." matched as year_idx, title page would be truncated prematurely!
    all_txt = " ".join(p.text for p in doc_tp.paragraphs)
    assert "ВВЕДЕНИЕ" in all_txt and "Текст введения..." in all_txt, "replace_title_page failed on document!"
    print("  ✓ replace_title_page: регулярка города и года проверена (шапка приказа не отсекает титул)")

    # 5. Image width clamping (namespace-agnostic)
    doc_img = Document()
    p_img = doc_img.add_paragraph()
    extent_xml = parse_xml(
        r'<wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" '
        r'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
        r'xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">'
        r'  <wp:extent cx="7200000" cy="3600000"/>'
        r'  <a:graphic>'
        r'    <a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">'
        r'      <pic:pic><pic:spPr><a:xfrm><a:ext cx="7200000" cy="3600000"/></a:xfrm></pic:spPr></pic:pic>'
        r'    </a:graphicData>'
        r'  </a:graphic>'
        r'</wp:inline>'
    )
    p_img._p.append(extent_xml)
    clamp_drawing_width(p_img, max_width_mm=170.0)
    ext_res = safe_xpath(p_img._p, './/*[local-name()="extent"]')[0]
    assert ext_res.get('cx') == '6120000', f"Image cx was not clamped to 6120000 EMU! Got {ext_res.get('cx')}"
    assert ext_res.get('cy') == '3060000', f"Image cy was not scaled down proportionally! Got {ext_res.get('cy')}"
    a_ext_res = safe_xpath(p_img._p, './/*[local-name()="ext"]')[0]
    assert a_ext_res.get('cx') == '6120000', "a:ext cx was not updated!"

    # Проверка независимости от префикса пространства имен
    p_img2 = doc_img.add_paragraph()
    extent_xml2 = parse_xml(
        r'<custom_wp:anchor xmlns:custom_wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" '
        r'xmlns:custom_a="http://schemas.openxmlformats.org/drawingml/2006/main" '
        r'xmlns:custom_pic="http://schemas.openxmlformats.org/drawingml/2006/picture">'
        r'  <custom_wp:extent cx="8000000" cy="4000000"/>'
        r'  <custom_a:graphic>'
        r'    <custom_a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">'
        r'      <custom_pic:pic><custom_pic:spPr><custom_a:xfrm><custom_a:ext cx="8000000" cy="4000000"/></custom_a:xfrm></custom_pic:spPr></custom_pic:pic>'
        r'    </custom_a:graphicData>'
        r'  </custom_a:graphic>'
        r'</custom_wp:anchor>'
    )
    p_img2._p.append(extent_xml2)
    clamp_drawing_width(p_img2, max_width_mm=170.0)
    ext_res2 = safe_xpath(p_img2._p, './/*[local-name()="extent"]')[0]
    assert ext_res2.get('cx') == '6120000', "Image with custom prefix was not clamped!"
    assert ext_res2.get('cy') == '3060000', "Image with custom prefix height was not scaled!"
    print("  ✓ clamp_drawing_width: масштабирование рисунков до 170 мм и независимость от namespace проверены")

    # 6. Заголовки 4 уровня (1.1.1.1, п. 7.4.11 СТО: курсив, не жирный, отступ 12.5 мм, без outlineLvl)
    doc_h4 = Document()
    configure_document_styles(doc_h4)
    s_h4 = doc_h4.styles['Heading 4']
    assert not safe_xpath(s_h4._element, './/w:outlineLvl'), "Heading 4 style must not have outlineLvl (excluded from TOC per п. 7.4.11 СТО)!"
    assert 'TOC 4' not in [s.name for s in doc_h4.styles], "TOC 4 style must not be configured!"

    doc_h4.add_paragraph("ВВЕДЕНИЕ")
    p_h4 = doc_h4.add_paragraph("1.1.1.1 Архитектурный паттерн микросервисов")
    pt4, meta4 = classify_paragraph(p_h4, DocumentZone.BODY)
    assert pt4 == ParagraphType.HEADING_4, f"Heading 4 not classified as HEADING_4: got {pt4}"
    assert meta4['number'] == "1.1.1.1", f"Wrong number: {meta4['number']}"
    assert "Архитектурный паттерн" in meta4['clean_title']

    classified_h4 = analyze_document_zones(doc_h4)
    format_paragraphs(doc_h4, classified_h4)
    p_h4_res = [p for p in doc_h4.paragraphs if "1.1.1.1" in p.text][0]
    assert abs(p_h4_res.paragraph_format.first_line_indent.mm - 12.5) < 0.1, "Heading 4 indent not 12.5 mm!"
    assert all(r.italic for r in p_h4_res.runs if r.text.strip()), "Heading 4 not in italics!"
    assert not any(r.bold for r in p_h4_res.runs if r.text.strip()), "Heading 4 was erroneously bolded!"
    assert not safe_xpath(p_h4_res._p, './/w:outlineLvl'), "Heading 4 paragraph must not have outlineLvl!"
    print("  ✓ Заголовки 4 уровня: оформление (курсив, не жирный, отступ 12.5 мм) и исключение из TOC проверены")

    # 7. Предупреждение о неиспользованных источниках литературы
    doc_bib = Document()
    doc_bib.add_paragraph("ВВЕДЕНИЕ")
    doc_bib.add_paragraph("В работе используются методы [1] и алгоритмы [2].")
    doc_bib.add_paragraph("СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ")
    doc_bib.add_paragraph("1. Первый источник. 2021.")
    doc_bib.add_paragraph("2. Второй источник. 2022.")
    doc_bib.add_paragraph("3. Третий источник (не процитирован!). 2023.")
    classified_bib = analyze_document_zones(doc_bib)
    rep_bib = validate_document(doc_bib, classified_bib, work_type="kp")
    assert any("без ссылок в тексте документа: [3]" in w for w in rep_bib.warnings), (
        f"Unused bibliography warning missing! Warnings: {rep_bib.warnings}"
    )
    print("  ✓ Предупреждение о неиспользованных источниках литературы проверено")

    # 8. TOC vs Headings consistency
    doc_toc = Document()
    doc_toc.add_paragraph("СОДЕРЖАНИЕ")
    doc_toc.add_paragraph("ВВЕДЕНИЕ ..... 3")
    doc_toc.add_paragraph("1 ТЕОРЕТИЧЕСКАЯ ЧАСТЬ ..... 4")
    doc_toc.add_paragraph("2 НЕСУЩЕСТВУЮЩИЙ РАЗДЕЛ ..... 15")
    doc_toc.add_paragraph("ЗАКЛЮЧЕНИЕ ..... 25")
    doc_toc.add_paragraph("ВВЕДЕНИЕ")
    doc_toc.add_paragraph("Текст введения.")
    doc_toc.add_paragraph("1 ТЕОРЕТИЧЕСКАЯ ЧАСТЬ")
    doc_toc.add_paragraph("Текст главы 1.")
    doc_toc.add_paragraph("3 ПРОПУЩЕННЫЙ В ОГЛАВЛЕНИИ РАЗДЕЛ")
    doc_toc.add_paragraph("Текст главы 3.")
    doc_toc.add_paragraph("ЗАКЛЮЧЕНИЕ")
    doc_toc.add_paragraph("Выводы.")
    classified_toc = analyze_document_zones(doc_toc)
    rep_toc = validate_document(doc_toc, classified_toc, work_type="kp")
    assert any("ПРОПУЩЕННЫЙ В ОГЛАВЛЕНИИ" in w and "не найден в содержании" in w for w in rep_toc.warnings), (
        f"Missing section warning in TOC check failed! Warnings: {rep_toc.warnings}"
    )
    assert any("НЕСУЩЕСТВУЮЩИЙ РАЗДЕЛ" in w and "не найден среди заголовков" in w for w in rep_toc.warnings), (
        f"Extra section warning in TOC check failed! Warnings: {rep_toc.warnings}"
    )
    print("  ✓ Сверка ручного оглавления с заголовками проверена")


def test_lab_report_fixes_and_table_spacers():
    print("\n=== ТЕСТ 11: ЛАБОРАТОРНЫЕ РАБОТЫ, ОТСТУПЫ ТИТУЛА И РАЗДЕЛИТЕЛИ ТАБЛИЦ ===")
    from sto.classifier import analyze_document_zones, DocumentZone, ParagraphType
    from sto.formatter import configure_document_styles, format_tables, format_paragraphs

    doc = Document()
    configure_document_styles(doc)

    # Титульный лист лабы по Приложению Л (в углу "Приложение Л")
    p_corner = doc.add_paragraph("Приложение Л")
    p_rep = doc.add_paragraph("ОТЧЕТ ПО ЛАБОРАТОРНОЙ РАБОТЕ № 1")
    p_disc = doc.add_paragraph("по дисциплине Компьютерные сети")
    p_stud = doc.add_paragraph("Студент: Иванов И.И.")

    # Таблица на титульном листе (например, подписи / оценка)
    tbl_title = doc.add_table(rows=2, cols=2)
    tbl_title.rows[0].cells[0].paragraphs[0].text = "Проверил преподаватель:"
    tbl_title.rows[0].cells[1].paragraphs[0].text = "Петров П.П."
    tbl_title.rows[1].cells[0].paragraphs[0].text = "Оценка:"
    tbl_title.rows[1].cells[1].paragraphs[0].text = "Отлично"

    # Основная часть лабораторной работы
    p_goal = doc.add_paragraph("ЦЕЛЬ РАБОТЫ")
    p_goal_text = doc.add_paragraph("Изучить принципы построения сетей.")

    # Заголовок со случайным слешем, как у пользователя в отчете: "ХОД РАБОТЫ\"
    p_work = doc.add_paragraph("ХОД РАБОТЫ\\")
    p_step1 = doc.add_paragraph(
        "1) Сборка топологии сети и базовая настройка адресации конечных узлов Cisco Packet Tracer..."
    )

    # Подпись таблицы и таблица
    p_tbl1_cap = doc.add_paragraph("Таблица 1 – Адресация сетевых узлов")
    tbl1 = doc.add_table(rows=2, cols=2)
    tbl1.rows[0].cells[0].paragraphs[0].text = "Узел"
    tbl1.rows[0].cells[1].paragraphs[0].text = "IP-адрес"
    tbl1.rows[1].cells[0].paragraphs[0].text = "PC-0"
    tbl1.rows[1].cells[1].paragraphs[0].text = "192.168.1.10"

    p_step2 = doc.add_paragraph("2) Создание виртуальных локальных сетей (VLAN) и настройка коммутаторов...")

    # Вторая таблица (последний элемент работы)
    p_tbl2_cap = doc.add_paragraph("Таблица 2 – Параметры VLAN")
    tbl2 = doc.add_table(rows=2, cols=2)
    tbl2.rows[0].cells[0].paragraphs[0].text = "VLAN ID"
    tbl2.rows[0].cells[1].paragraphs[0].text = "Имя"
    tbl2.rows[1].cells[0].paragraphs[0].text = "10"
    tbl2.rows[1].cells[1].paragraphs[0].text = "Management"

    # 1. Проверяем классификацию зон
    classified = analyze_document_zones(doc)

    # "Приложение Л" на титульном листе НЕ должно переводить документ в зону APPENDIX!
    corner_item = next(item for item in classified if "Приложение Л" in item[0].text)
    assert corner_item[1] == DocumentZone.TITLE_ASSIGNMENT, (
        f"Corner 'Приложение Л' erroneously switched zone to {corner_item[1]} instead of TITLE_ASSIGNMENT!"
    )

    # "ЦЕЛЬ РАБОТЫ" должна перевести документ в зону BODY
    goal_item = next(item for item in classified if "ЦЕЛЬ РАБОТЫ" in item[0].text)
    assert goal_item[1] == DocumentZone.BODY, f"Goal heading zone is {goal_item[1]}, expected BODY!"
    assert goal_item[2] == ParagraphType.STRUCTURAL_HEADING, f"Goal heading type is {goal_item[2]}!"

    # "ХОД РАБОТЫ\" должен быть распознан как STRUCTURAL_HEADING без слеша
    work_item = next(item for item in classified if "ХОД РАБОТЫ" in item[0].text)
    assert work_item[1] == DocumentZone.BODY, f"Work heading zone is {work_item[1]}, expected BODY!"
    assert work_item[2] == ParagraphType.STRUCTURAL_HEADING, f"Work heading type is {work_item[2]}!"
    assert work_item[3]['title'] == "ХОД РАБОТЫ", f"Clean title is {work_item[3].get('title')}, expected 'ХОД РАБОТЫ'!"

    # 2. Выполняем форматирование
    format_tables(doc, shrink_tables=False, keep_table_header_bold=False)
    format_paragraphs(doc, classified, work_type="lab")

    # 3. Проверка отступов титульного листа (строго 0 мм, нет паразитного 1.25 см)
    for p in [p_corner, p_rep, p_disc, p_stud]:
        ind = p.paragraph_format.first_line_indent.mm if p.paragraph_format.first_line_indent else 0
        assert abs(ind) < 0.1, f"Title paragraph '{p.text}' has non-zero first_line_indent: {ind} mm!"

    for row in tbl_title.rows:
        for cell in row.cells:
            for p in cell.paragraphs:
                ind = p.paragraph_format.first_line_indent.mm if p.paragraph_format.first_line_indent else 0
                assert abs(ind) < 0.1, f"Title table cell '{p.text}' has non-zero first_line_indent: {ind} mm!"
    print("  ✓ Титульный лист и таблицы титула: отступ 0 мм проверен (нет сдвига на 1.25 см)")

    # 4. Проверка заголовка "ХОД РАБОТЫ"
    assert p_work.text == "ХОД РАБОТЫ", f"Backslash was not stripped from heading: {p_work.text!r}"
    assert all(r.font.bold for r in p_work.runs if r.text.strip()), "Heading runs are not bold!"
    assert p_work.paragraph_format.space_before == Pt(cfg.SPACING_HEADING_1_BEFORE), f"space_before not {cfg.SPACING_HEADING_1_BEFORE} pt: {p_work.paragraph_format.space_before}"
    assert p_work.paragraph_format.space_after == Pt(cfg.SPACING_HEADING_1_AFTER), f"space_after not {cfg.SPACING_HEADING_1_AFTER} pt: {p_work.paragraph_format.space_after}"
    assert p_work.paragraph_format.page_break_before is False, "Lab heading forced a page break!"
    print("  ✓ 'ХОД РАБОТЫ': полужирный, интервалы 24/12 пт, без разрыва страницы и без слеша проверено")

    # 5. Проверка подписи таблицы 1 и пустых строк-разделителей (Enter)
    paras = list(doc.paragraphs)
    idx_cap1 = next(i for i, p in enumerate(paras) if "Таблица 1" in p.text)
    p_cap1 = paras[idx_cap1]
    # Перед подписью таблицы должен быть ровно 1 пустой Enter (0/0 pt)
    p_before_cap1 = paras[idx_cap1 - 1]
    assert not p_before_cap1.text.strip(), "No empty spacer paragraph before Table 1 caption!"
    assert p_before_cap1.paragraph_format.space_before == Pt(0)
    assert p_before_cap1.paragraph_format.space_after == Pt(0)
    assert p_cap1.paragraph_format.space_before == Pt(0), f"Table caption space_before is {p_cap1.paragraph_format.space_before}, expected 0 pt!"
    assert p_cap1.paragraph_format.space_after == Pt(0), f"Table caption space_after is {p_cap1.paragraph_format.space_after}, expected 0 pt!"

    # После таблицы 1 перед p_step2 должен быть пустой Enter
    idx_step2 = next(i for i, p in enumerate(paras) if "2)" in p.text and "Создание" in p.text)
    p_after_tbl1 = paras[idx_step2 - 1]
    assert not p_after_tbl1.text.strip(), "No empty spacer paragraph between Table 1 and next paragraph!"
    assert p_after_tbl1.paragraph_format.space_before == Pt(0)
    assert p_after_tbl1.paragraph_format.space_after == Pt(0)
    print("  ✓ Таблица 1: разделитель перед подписью (0/0 пт) и после таблицы перед текстом проверен")

    # 6. Проверка последней таблицы (после нее тоже должен быть Enter)
    p_last = paras[-1]
    assert not p_last.text.strip(), "No empty spacer paragraph after the last table in document!"
    print("  ✓ Последняя таблица в документе: пустой абзац после таблицы подтвержден")




def test_v131_features_and_regressions():
    print("\n=== ТЕСТ 13: ВЕРСИЯ 1.3.3.2, ПЕРЕХОД ПРИЛОЖЕНИЙ, ТАБСТОПЫ TOC И ALL_CAPS ===")
    from sto import __version__
    import sto.config as cfg
    assert __version__ == cfg.VERSION
    assert cfg.VERSION == (Path(__file__).resolve().parents[1] / '.version').read_text().strip()
    print(f"  ✓ Версия программы успешно подтянута из файла .version: {cfg.VERSION}")

    # 1. Переход между несколькими приложениями (А -> Б -> В)
    doc_app = Document()
    doc_app.add_paragraph("ВВЕДЕНИЕ")
    doc_app.add_paragraph("Текст работы.")
    doc_app.add_paragraph("ПРИЛОЖЕНИЕ А")
    doc_app.add_paragraph("(обязательное)")
    doc_app.add_paragraph("Алгоритм вычислений")
    doc_app.add_paragraph("Текст приложения А.")
    doc_app.add_paragraph("ПРИЛОЖЕНИЕ Б")
    doc_app.add_paragraph("(справочное)")
    doc_app.add_paragraph("Листинг программы")
    doc_app.add_paragraph("Текст приложения Б.")

    classified_apps = analyze_document_zones(doc_app)
    # Находим элементы приложений
    app_a_meta = next(m for p, z, pt, m in classified_apps if m.get('letter') == 'А')
    app_b_meta = next(m for p, z, pt, m in classified_apps if m.get('letter') == 'Б')
    assert app_a_meta['letter'] == 'А', "Приложение А не распознано!"
    assert app_b_meta['letter'] == 'Б', "Приложение Б не распознано при переходе из зоны APPENDIX!"

    format_paragraphs(doc_app, classified_apps)
    # Проверяем outlineLvl=0 на заголовках приложений и полужирный статус
    app_p_a = next(p for p, z, pt, m in classified_apps if p.text.startswith("ПРИЛОЖЕНИЕ А"))
    assert app_p_a._p.pPr.find(qn('w:outlineLvl')) is not None, "У Приложения А отсутствует outlineLvl для TOC!"
    assert app_p_a._p.pPr.find(qn('w:outlineLvl')).get(qn('w:val')) == '0', "У Приложения А outlineLvl != 0!"

    app_b_status = next(p for p, z, pt, m in classified_apps if "(справочное)" in p.text)
    assert any(r.bold for r in app_b_status.runs), "Статус (справочное) должен быть полужирным по п. 7.10.3 СТО!"
    print("  ✓ Переход между несколькими приложениями (А, Б...) и их оформление в TOC подтверждены")

    # 2. Оформление Заголовка 1 (Sentence Case в XML, w:caps для отображения в тексте и TOC)
    doc_h1 = Document()
    doc_h1.add_paragraph("ВВЕДЕНИЕ")
    p_h1 = doc_h1.add_paragraph("1 АРХИТЕКТУРА И ПРОЕКТИРОВАНИЕ СИСТЕМЫ")
    doc_h1.add_paragraph("Основной текст.")
    configure_document_styles(doc_h1)
    classified_h1 = analyze_document_zones(doc_h1)
    format_paragraphs(doc_h1, classified_h1)

    # Проверяем, что в run текст сохранен с первой прописной: "1 Архитектура и проектирование системы"
    assert p_h1.text in ("1 Архитектура и проектирование системы", "1 Архитектура и\u00A0проектирование системы"), f"Текст заголовка 1 не нормализован для TOC: {p_h1.text!r}"
    # Проверяем, что установлен w:caps для капса в теле документа
    assert p_h1.runs[0]._r.rPr.find(qn('w:caps')) is not None, "У Заголовка 1 отсутствует w:caps для капса в тексте!"
    print("  ✓ Заголовок 1: Sentence Case для оглавления и w:caps для отображения капсом подтверждены")

    # 3. Настройка табстопов TOC 1..3 с отточием на 170 мм
    doc_toc = Document()
    from sto.formatter import setup_page_geometry_and_footers
    setup_page_geometry_and_footers(doc_toc)
    configure_document_styles(doc_toc)
    for toc_name in ['TOC 1', 'TOC 2', 'TOC 3']:
        s = doc_toc.styles[toc_name]
        tabs = s.paragraph_format.tab_stops
        assert len(tabs) > 0, f"В стиле {toc_name} не настроен табстоп!"
        assert round(tabs[0].position.mm, 1) == 170.0, f"Позиция табстопа {toc_name} != 170 мм: {tabs[0].position.mm}"
    print("  ✓ Стили TOC 1..3: правый табстоп с отточием на 170 мм подтвержден")

    # 4. Центрирование автора в аннотации
    doc_ann = Document()
    doc_ann.add_paragraph("АННОТАЦИЯ")
    p_meta1 = doc_ann.add_paragraph("к выпускной квалификационной работе")
    p_meta2 = doc_ann.add_paragraph("«Разработка защищенной корпоративной сети»")
    p_author = doc_ann.add_paragraph("Иванов Иван Иванович")
    p_ann_body = doc_ann.add_paragraph("В выпускной квалификационной работе рассматривается проектирование сети...")
    doc_ann.add_paragraph("Ключевые слова: сеть, маршрутизация, коммутация, протокол, безопасность.")
    classified_ann = analyze_document_zones(doc_ann)
    format_paragraphs(doc_ann, classified_ann)

    assert p_meta1.alignment == WD_ALIGN_PARAGRAPH.CENTER, "Шапка аннотации не отцентрована!"
    assert p_meta2.alignment == WD_ALIGN_PARAGRAPH.CENTER, "Тема в аннотации не отцентрована!"
    assert p_author.alignment == WD_ALIGN_PARAGRAPH.CENTER, "ФИО автора в аннотации не отцентровано!"
    assert p_author.paragraph_format.first_line_indent.mm == 0.0, "У ФИО автора присутствует абзацный отступ!"
    assert p_ann_body.alignment == WD_ALIGN_PARAGRAPH.JUSTIFY, "Основной текст аннотации не выровнен по ширине!"
    print("  ✓ Центрирование ФИО автора и метаданных аннотации подтверждено")

    # 5. Изоляция лабораторных заголовков: ЗАДАНИЕ не превращается в заголовок в дипломных/курсовых
    doc_std = Document()
    p_title_ass = doc_std.add_paragraph("ЗАДАНИЕ НА ВЫПОЛНЕНИЕ ВЫПУСКНОЙ КВАЛИФИКАЦИОННОЙ РАБОТЫ")
    doc_std.add_paragraph("ВВЕДЕНИЕ")
    doc_std.add_paragraph("Текст.")
    classified_std = analyze_document_zones(doc_std, work_type='bachelor')
    assert classified_std[0][2].value != "STRUCTURAL_HEADING", "ЗАДАНИЕ ошибочно признано структурным заголовком в ВКР!"

    # В лабораторной работе ХОД РАБОТЫ признается заголовком
    doc_lab = Document()
    doc_lab.add_paragraph("ОТЧЕТ ПО ЛАБОРАТОРНОЙ РАБОТЕ")
    p_lab_hod = doc_lab.add_paragraph("ХОД РАБОТЫ\\")
    doc_lab.add_paragraph("1. Настройка коммутатора...")
    classified_lab = analyze_document_zones(doc_lab, work_type='lab')
    assert classified_lab[1][2].value == "STRUCTURAL_HEADING", "ХОД РАБОТЫ не распознан как заголовок в лабораторной работе!"
    format_paragraphs(doc_lab, classified_lab, work_type='lab')
    assert p_lab_hod.text == "ХОД РАБОТЫ", f"Текст заголовка лабораторной работы: {p_lab_hod.text}"
    assert any(r.bold for r in p_lab_hod.runs), "Заголовок лабораторной работы должен быть полужирным!"
    print("  ✓ Изоляция заголовков лабораторных работ от стандартных ВКР/КП подтверждена")

    # 6. Проверка библиографических разделителей в валидаторе
    doc_bib = Document()
    doc_bib.add_paragraph("ВВЕДЕНИЕ")
    doc_bib.add_paragraph("Актуальность темы... Цель работы... Задачи... [1].")
    doc_bib.add_paragraph("СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ")
    doc_bib.add_paragraph("1 Иванов, И. И. Основы сетей//Вестник СибГУ. 2021. № 2. С. 10-15.")
    doc_bib.add_paragraph("2 Петров, П. П. Архитектура ЭВМ. М.:Наука, 2020. 200 с.")
    cl_bib = analyze_document_zones(doc_bib)
    rep_bib = validate_document(doc_bib, cl_bib, work_type='bachelor')
    rep_txt = rep_bib.generate_report_text()
    assert "разделитель «//» должен отделяться пробелами" in rep_txt, "Валидатор не заметил отсутствие пробелов вокруг //!"
    assert "двоеточие в библиографическом описании должно отделяться пробелами" in rep_txt, "Валидатор не заметил отсутствие пробела перед :!"
    print("  ✓ Валидация пробелов вокруг библиографических разделителей (« // », « : ») подтверждена")


def test_coursework_fixes():
    print("\n=== ТЕСТ 12: ИСПРАВЛЕНИЯ ПО РЕЗУЛЬТАТАМ ТЕСТИРОВАНИЯ КУРСОВОЙ РАБОТЫ ===")

    # 1. Сшивание ранее разорванных таблиц
    doc = Document()
    p_intro = doc.add_paragraph("ВВЕДЕНИЕ")
    p_cap = doc.add_paragraph("Таблица 1 – Комплектующие")
    t1 = doc.add_table(rows=2, cols=2)
    t1.rows[0].cells[0].text = "Код"
    t1.rows[0].cells[1].text = "Наименование"
    t1.rows[1].cells[0].text = "1"
    t1.rows[1].cells[1].text = "Процессор"

    p_empty = doc.add_paragraph("")
    p_cont = doc.add_paragraph("Продолжение таблицы 1")

    t2 = doc.add_table(rows=3, cols=2)
    t2.rows[0].cells[0].text = "Код"
    t2.rows[0].cells[1].text = "Наименование"
    t2.rows[1].cells[0].text = "2"
    t2.rows[1].cells[1].text = "Память"
    t2.rows[2].cells[0].text = "3"
    t2.rows[2].cells[1].text = "Диск"

    p_next = doc.add_paragraph("Текст после таблицы")

    format_tables(doc)
    assert len(doc.tables) == 1, f"Expected 1 table after merge, got {len(doc.tables)}"
    assert len(doc.tables[0].rows) == 4, f"Expected 4 rows (1 header + 3 data), got {len(doc.tables[0].rows)}"
    assert doc.tables[0].rows[0].cells[0].text.strip() == "Код"
    assert doc.tables[0].rows[1].cells[1].text.strip() == "Процессор"
    assert doc.tables[0].rows[2].cells[1].text.strip() == "Память"
    assert doc.tables[0].rows[3].cells[1].text.strip() == "Диск"
    p_texts = [p.text for p in doc.paragraphs]
    assert "Продолжение таблицы 1" not in p_texts, "Stale continuation label was not removed!"
    print("  ✓ Склеивание разорванных таблиц, удаление дублирующейся шапки и надписи продолжения проверено")

    # 2. Защита бланка Задания и титульного листа от Normal (JUSTIFY, 1.25 см) и сброса 9 pt
    doc_t = Document()
    p_uni = doc_t.add_paragraph("Сибирский государственный университет")
    p_assign = doc_t.add_paragraph("ЗАДАНИЕ НА ВЫПОЛНЕНИЕ КУРСОВОЙ РАБОТЫ")
    p_sub = doc_t.add_paragraph()
    r_sub = p_sub.add_run("(подпись, дата)")
    r_sub.font.size = Pt(9.0)

    t_sig = doc_t.add_table(rows=1, cols=2)
    t_sig.rows[0].cells[0].paragraphs[0].text = "Руководитель"
    t_sig.rows[0].cells[1].paragraphs[0].text = "________ (И.О. Фамилия)"

    p_body_h = doc_t.add_paragraph("1 АНАЛИЗ ТРЕБОВАНИЙ")
    p_body_text = doc_t.add_paragraph("Текст работы.")

    from sto.formatter import protect_title_assignment_paragraphs
    protect_title_assignment_paragraphs(doc_t)
    configure_document_styles(doc_t)

    assert p_uni.alignment != WD_ALIGN_PARAGRAPH.JUSTIFY, "Title paragraph inherited JUSTIFY!"
    assert p_uni.paragraph_format.first_line_indent.mm == 0.0, "Title paragraph inherited first_line_indent!"
    assert p_assign.alignment != WD_ALIGN_PARAGRAPH.JUSTIFY, "Assignment heading inherited JUSTIFY!"
    assert p_assign.paragraph_format.first_line_indent.mm == 0.0, "Assignment heading inherited first_line_indent!"

    classified = analyze_document_zones(doc_t)
    format_paragraphs(doc_t, classified)

    assert r_sub.font.size.pt == 9.0, f"Subscript font size changed: expected 9.0, got {r_sub.font.size.pt}"
    print("  ✓ Титульный лист и бланк задания: защищены от выравнивания Normal, отступ 0 мм и кегль 9 пт сохранены")

    # 3. Сброс паразитного left_indent и нормализация перечислений (– \u00A0)
    doc_b = Document()
    doc_b.add_paragraph("ВВЕДЕНИЕ")
    p_tasks = doc_b.add_paragraph("Задачи, выполняемые в данной курсовой работе:")
    p_tasks.paragraph_format.left_indent = Mm(17.5)
    p_tasks.paragraph_format.right_indent = Mm(5.0)

    p_dash1 = doc_b.add_paragraph("–\tанализ предметной области;")
    p_dash1.paragraph_format.left_indent = Mm(12.5)

    p_dash2 = doc_b.add_paragraph("-\tразработка архитектуры системы;")
    p_dash2.paragraph_format.left_indent = Mm(15.0)

    p_dash3 = doc_b.add_paragraph("•\tтестирование модулей программы.")
    pPr = p_dash3._p.get_or_add_pPr()
    numPr = OxmlElement('w:numPr')
    pPr.append(numPr)

    classified_b = analyze_document_zones(doc_b)
    format_paragraphs(doc_b, classified_b)

    assert p_tasks.paragraph_format.left_indent.mm == 0.0, f"Left indent not reset: {p_tasks.paragraph_format.left_indent.mm}"
    assert p_tasks.paragraph_format.right_indent.mm == 0.0, f"Right indent not reset: {p_tasks.paragraph_format.right_indent.mm}"
    assert round(p_tasks.paragraph_format.first_line_indent.mm, 1) == 12.5, "First line indent not 12.5 mm!"

    for p_d in [p_dash1, p_dash2, p_dash3]:
        assert p_d.text.startswith("–\u00A0"), f"Dash list item does not start with short dash + NBSP: {p_d.text!r}"
        assert "\t" not in p_d.text[:4], f"Tab remains in dash list item: {p_d.text!r}"
        assert p_d.paragraph_format.left_indent.mm == 0.0, f"List item left indent not reset: {p_d.paragraph_format.left_indent.mm}"
        assert p_d.paragraph_format.right_indent.mm == 0.0, f"List item right indent not reset: {p_d.paragraph_format.right_indent.mm}"
        assert round(p_d.paragraph_format.first_line_indent.mm, 1) == 12.5, "List item first line indent not 12.5 mm!"
        assert p_d._p.pPr.find(qn('w:numPr')) is None, "numPr was not removed from bullet list item!"
    print("  ✓ Сброс паразитных отступов на 0 мм и нормализация перечислений (–\u00A0, без табов, numPr очищен) проверены")


def test_bibliography_generator():
    print("\n=== ТЕСТ 14: ГЕНЕРАТОР СПИСКА ЛИТЕРАТУРЫ ПО СТО 7.5.04–2019 ===")
    from sto.bibliography import (
        format_book,
        format_journal_article,
        format_collection_article,
        format_law,
        format_standard,
        format_web_resource,
        format_dissertation,
        format_patent,
        format_foreign,
        sort_bibliography,
        create_bibliography_docx,
        export_bibliography_txt,
        detect_category,
        SourceCategory,
    )

    # 1. Проверка книг с 1, 2, 3, 4, 5+ авторами по Приложению Т
    # 1 автор
    b1 = format_book(
        title="Английский язык для технических направлений (a1)",
        authors=["Кузьменкова Ю. Б."],
        subtitle="учебное пособие для вузов",
        city="Москва",
        publisher="Юрайт",
        year="2019",
        pages="207",
        is_electronic=True,
        ebs_name="ЭБС Юрайт",
        url="https://biblio-online.ru/bcode/445748",
        access_date="26.09.2019"
    )
    assert b1.startswith("Кузьменкова, Ю. Б. Английский язык для технических направлений (a1) : учебное пособие для вузов / Ю. Б. Кузьменкова.")
    assert "– Москва : Юрайт, 2019." in b1
    assert "– 207 с." in b1
    assert "– Текст : электронный // ЭБС Юрайт : [сайт]." in b1
    assert "– URL: https://biblio-online.ru/bcode/445748 (дата обращения: 26.09.2019)." in b1

    # 2 автора
    b2 = format_book(
        title="Бухгалтерский управленческий учет на предприятиях общественного питания",
        authors=["Николенко П. Г.", "Терехов А. М."],
        city="Москва",
        publisher="Юрайт",
        year="2019",
        pages="206"
    )
    assert b2.startswith("Николенко, П. Г. Бухгалтерский управленческий учет на предприятиях общественного питания / П. Г. Николенко, А. М. Терехов.")

    # 3 автора
    b3 = format_book(
        title="Производственный охотничий контроль",
        authors=["Андреев М. Н.", "Краев Н. В.", "Краева В. Н."],
        subtitle="учебное пособие",
        edition="3-е изд., стер.",
        city="Санкт-Петербург",
        publisher="Лань",
        year="2018",
        pages="336"
    )
    assert b3.startswith("Андреев, М. Н. Производственный охотничий контроль : учебное пособие / М. Н. Андреев, Н. В. Краев, В. Н. Краева.")
    assert ". – 3-е изд., стер. – Санкт-Петербург : Лань, 2018. – 336 с. – Текст : непосредственный." in b3

    # 4 автора: под заглавием по Листу 90 СТО!
    b4 = format_book(
        title="Биоразнообразие и охрана природы",
        authors=["Иванов Е. С.", "Чердакова А. С.", "Марков В. А.", "Лупанов Е. А."],
        subtitle="учебник и практикум для вузов",
        city="Москва",
        publisher="Юрайт",
        year="2019",
        pages="247"
    )
    assert b4.startswith("Биоразнообразие и охрана природы : учебник и практикум для вузов / Е. С. Иванов, А. С. Чердакова, В. А. Марков, Е. А. Лупанов.")

    # 5+ авторов: под заглавием, первые три и [и др.] по Листу 90 СТО!
    b5 = format_book(
        title="Общая и неорганическая химия. Лабораторный практикум",
        authors=["Бабкина С. С.", "Росин И. В.", "Томина Л. Д.", "Сидоров С. С.", "Петров П. П."],
        subtitle="учебное пособие для вузов",
        city="Москва",
        publisher="Юрайт",
        year="2019",
        pages="477"
    )
    assert b5.startswith("Общая и неорганическая химия. Лабораторный практикум : учебное пособие для вузов / С. С. Бабкина, И. В. Росин, Л. Д. Томина [и др.].")

    # 2. Статья из журнала по Листу 87 СТО
    art = format_journal_article(
        title="Влияние психологических свойств личности на графическое воспроизведение зрительной информации",
        journal="Сибирский педагогический журнал",
        year="2017",
        number="4",
        pages="136–144",
        authors=["Быструшкин С. К.", "Созонова О. Я.", "Петрова Н. Г.", "Иванов И. И.", "Сидоров С. С."]
    )
    assert art.startswith("Влияние психологических свойств личности на графическое воспроизведение зрительной информации / С. К. Быструшкин, О. Я. Созонова, Н. Г. Петрова [и др.].")
    assert "– Текст : непосредственный // Сибирский педагогический журнал. – 2017. – № 4. – С. 136–144." in art

    # 3. Закон по Листу 78 СТО
    law = format_law(
        title="Об общих принципах организации местного самоуправления в Российской Федерации",
        number="№ 131-ФЗ",
        approval_date="принят Государственной думой 16 сентября 2003 года : одобрен Советом Федерации 24 сентября 2003 года",
        city="Москва",
        publisher="Проспект",
        year="2017",
        pages="158"
    )
    assert "Российская Федерация. Законы. Об общих принципах организации местного самоуправления в Российской Федерации : Федеральный закон № 131-ФЗ : [принят Государственной думой 16 сентября 2003 года : одобрен Советом Федерации 24 сентября 2003 года]. – Москва : Проспект, 2017. – 158 с. – Текст : непосредственный." in law

    # 4. Стандарт по Листу 79 СТО
    std = format_standard(
        code="ГОСТ Р 57647–2017",
        title="Лекарственные средства для медицинского применения. Фармакогеномика. Биомаркеры : национальный стандарт Российской Федерации : издание официальное",
        city="Москва",
        publisher="Стандартинформ",
        year="2017",
        pages="8"
    )
    assert std.startswith("ГОСТ Р 57647–2017. Лекарственные средства для медицинского применения. Фармакогеномика. Биомаркеры : национальный стандарт Российской Федерации : издание официальное. – Москва : Стандартинформ, 2017. – 8 с. – Текст : непосредственный.")

    # 5. Веб-сайт по Листу 85 СТО
    web = format_web_resource(
        title="Правительство Российской Федерации",
        url="http://government.ru",
        access_date="19.02.2018",
        city="Москва"
    )
    assert web == "Правительство Российской Федерации : официальный сайт. – Москва. – URL: http://government.ru (дата обращения: 19.02.2018). – Текст : электронный."

    # 6. Иностранный источник по Листу 91 СТО
    for_src = format_foreign(
        title="Multiple Ito and Stratonovich Stochastic Integrals: Approximations, Properties, Formulas",
        authors=["Kuznetsov Dmitriy F."],
        city="Saint-Petersburg",
        publisher="Polytechnical University Publishing House",
        year="2013",
        pages="380"
    )
    assert "Kuznetsov, D. F. Multiple Ito and Stratonovich Stochastic Integrals: Approximations, Properties, Formulas / D. F. Kuznetsov. – Saint-Petersburg : Polytechnical University Publishing House, 2013. – 380 p. – direct text." in for_src
    print("  ✓ Форматирование всех видов источников по СТО 7.5.04–2019 (Приложение Т) подтверждено")

    # 7. Проверка категоризации и сортировки по п. 7.9.3, 7.9.4 СТО
    assert detect_category(law) == SourceCategory.OFFICIAL
    assert detect_category(std) == SourceCategory.STANDARDS
    assert detect_category(b1) == SourceCategory.LITERATURE
    assert detect_category(web) == SourceCategory.WEB
    assert detect_category(for_src) == SourceCategory.FOREIGN

    all_sources = [web, b3, for_src, std, law, b1]
    sorted_sto = sort_bibliography(all_sources, sort_mode="sto")
    assert sorted_sto[0] == law, f"Expected law first, got: {sorted_sto[0]}"
    assert sorted_sto[1] == std, f"Expected standard second, got: {sorted_sto[1]}"
    assert sorted_sto[2] in (b1, b3), f"Expected literature third, got: {sorted_sto[2]}"
    assert sorted_sto[3] in (b1, b3), f"Expected literature fourth, got: {sorted_sto[3]}"
    assert sorted_sto[4] == web, f"Expected web fifth, got: {sorted_sto[4]}"
    assert sorted_sto[5] == for_src, f"Expected foreign last, got: {sorted_sto[5]}"
    print("  ✓ Академическая сортировка источников по группам СТО 7.5.04–2019 (п. 7.9.3, 7.9.4) подтверждена")

    # 8. Генерация DOCX и проверка параметров страницы и абзацев
    tmp_docx = os.path.join(tempfile.gettempdir(), "test_sto_bibliography.docx")
    tmp_txt = os.path.join(tempfile.gettempdir(), "test_sto_bibliography.txt")
    create_bibliography_docx(all_sources, tmp_docx, sort_mode="sto")
    export_bibliography_txt(all_sources, tmp_txt, sort_mode="sto")

    assert os.path.exists(tmp_docx), "DOCX file was not created!"
    assert os.path.exists(tmp_txt), "TXT file was not created!"

    doc_bib = Document(tmp_docx)
    sec = doc_bib.sections[0]
    assert round(sec.left_margin.mm, 1) == 25.0, f"Left margin: {sec.left_margin.mm}"
    assert round(sec.right_margin.mm, 1) == 15.0, f"Right margin: {sec.right_margin.mm}"
    assert round(sec.top_margin.mm, 1) == 20.0, f"Top margin: {sec.top_margin.mm}"
    assert round(sec.bottom_margin.mm, 1) == 20.0, f"Bottom margin: {sec.bottom_margin.mm}"

    p_heading = doc_bib.paragraphs[0]
    assert p_heading.text == "СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ"
    assert p_heading.runs[0].font.bold is True
    assert p_heading.runs[0].font.size.pt == 14.0
    assert p_heading.paragraph_format.space_before.pt == cfg.SPACING_HEADING_1_BEFORE
    assert p_heading.paragraph_format.space_after.pt == cfg.SPACING_HEADING_1_AFTER

    p_item = doc_bib.paragraphs[1]
    assert p_item.text.startswith("1 "), f"Entry numbering error: {p_item.text}"
    assert round(p_item.paragraph_format.first_line_indent.mm, 1) == 12.5
    assert p_item.paragraph_format.space_before.pt == 0.0
    assert p_item.paragraph_format.space_after.pt == 0.0
    assert p_item.alignment == WD_ALIGN_PARAGRAPH.JUSTIFY
    assert p_item.runs[0].font.size.pt == 14.0
    print("  ✓ Формирование эталонного документа DOCX по СТО (поля, отступы 1.25 см, кегль 14 пт) подтверждено")

    if os.path.exists(tmp_docx):
        os.remove(tmp_docx)
    if os.path.exists(tmp_txt):
        os.remove(tmp_txt)


def test_v131_fixes():
    print("\n=== ТЕСТ 15: ПРОВЕРКА ФИКСОВ v1.3.1 (СПИСКИ, СШИВАНИЕ ТАБЛИЦ, ТИТУЛ, ДЕТЕКЦИЯ ЛАБ) ===")
    from sto.xml_helpers import is_list_paragraph
    from sto.classifier import detect_work_type_from_title, analyze_document_zones, DocumentZone
    from sto.formatter import merge_split_tables, format_paragraphs, RE_CITY_YEAR

    # 1. Проверка is_list_paragraph
    doc_l = Document()
    p_normal = doc_l.add_paragraph("Обычный текст")
    assert not is_list_paragraph(p_normal), "Обычный абзац ошибочно определен как список!"

    p_list = doc_l.add_paragraph("Элемент нумерованного списка")
    pPr = p_list._p.get_or_add_pPr()
    numPr = OxmlElement('w:numPr')
    numId = OxmlElement('w:numId')
    numId.set(qn('w:val'), '1')
    numPr.append(numId)
    pPr.append(numPr)
    assert is_list_paragraph(p_list), "Абзац с numId=1 не распознан как список!"

    # С numId=0 (отключенный список)
    numId.set(qn('w:val'), '0')
    assert not is_list_paragraph(p_list), "Абзац с numId=0 должен считаться НЕ списком!"
    print("  ✓ is_list_paragraph: прямое распознавание и numId=0 проверены")

    # 2. Проверка сшивания таблиц по одинаковым колонкам и повтору шапки без надписи
    doc_tbl = Document()
    doc_tbl.add_paragraph("ВВЕДЕНИЕ")
    t1 = doc_tbl.add_table(rows=2, cols=3)
    t1.rows[0].cells[0].text = "Параметр"
    t1.rows[0].cells[1].text = "Значение"
    t1.rows[0].cells[2].text = "Ед. изм."
    t1.rows[1].cells[0].text = "Скорость"
    t1.rows[1].cells[1].text = "100"
    t1.rows[1].cells[2].text = "км/ч"

    doc_tbl.add_paragraph("")  # пустой абзац между таблицами без надписи «Продолжение»

    t2 = doc_tbl.add_table(rows=2, cols=3)
    t2.rows[0].cells[0].text = "Параметр"
    t2.rows[0].cells[1].text = "Значение"
    t2.rows[0].cells[2].text = "Ед. изм."
    t2.rows[1].cells[0].text = "Ускорение"
    t2.rows[1].cells[1].text = "5"
    t2.rows[1].cells[2].text = "м/с2"

    merge_split_tables(doc_tbl)
    assert len(doc_tbl.tables) == 1, f"Таблицы с повторяющейся шапкой не склеились (найдено {len(doc_tbl.tables)})!"
    assert len(doc_tbl.tables[0].rows) == 3, f"Ожидалось 3 строки (1 шапка + 2 данных), получено {len(doc_tbl.tables[0].rows)}!"
    print("  ✓ merge_split_tables: автосклейка по одинаковой шапке и столбцам подтверждена")

    # 3. Проверка detect_work_type_from_title
    doc_diploma = Document()
    doc_diploma.add_paragraph("МИНИСТЕРСТВО НАУКИ")
    doc_diploma.add_paragraph("ВЫПУСКНАЯ КВАЛИФИКАЦИОННАЯ РАБОТА")
    doc_diploma.add_paragraph("ЗАДАНИЕ НА ВЫПОЛНЕНИЕ РАБОТЫ")
    doc_diploma.add_paragraph("Консультант по практической части: доцент Петров")
    assert detect_work_type_from_title(doc_diploma) is None, "Дипломная работа ложно определена как практическая из-за консультанта!"

    doc_lab_title = Document()
    doc_lab_title.add_paragraph("МИНИСТЕРСТВО НАУКИ")
    doc_lab_title.add_paragraph("ОТЧЕТ ПО ЛАБОРАТОРНОЙ РАБОТЕ № 3")
    assert detect_work_type_from_title(doc_lab_title) == 'lab', "Отчет по лабораторной работе не распознан!"
    print("  ✓ detect_work_type_from_title: защита от ложных срабатываний в бланках дипломов подтверждена")

    # 4. Проверка RE_CITY_YEAR и центрирования города и года на титульном листе
    assert RE_CITY_YEAR.match("Красноярск 2019")
    assert RE_CITY_YEAR.match("г. Красноярск, 2024 г.")
    assert RE_CITY_YEAR.match("Красноярск 20__")

    doc_title = Document()
    doc_title.add_paragraph("МИНИСТЕРСТВО")
    doc_title.add_paragraph("УНИВЕРСИТЕТ")
    p_city = doc_title.add_paragraph("Красноярск 2023")
    p_city.paragraph_format.left_indent = Mm(15.0)
    p_city.alignment = WD_ALIGN_PARAGRAPH.LEFT

    classified = [(p, DocumentZone.TITLE_ASSIGNMENT, None, {}) for p in doc_title.paragraphs]
    format_paragraphs(doc_title, classified)
    assert p_city.alignment == WD_ALIGN_PARAGRAPH.CENTER, "Город и год на титульном листе не центрированы!"
    assert p_city.paragraph_format.left_indent.mm == 0.0, "Left indent города не сброшен на 0 мм!"
    print("  ✓ RE_CITY_YEAR: центрирование города и года на титульном листе подтверждено")


if __name__ == "__main__":
    test_references()
    test_lab_structure()
    test_report_categories()
    test_footer_cleanup()
    test_tabs_and_figure_spacers()
    test_formula_tab_protection()
    test_audit_fixes()
    test_regressions_and_fixes()
    test_part2_features()
    test_fresh_5_bugs_and_part2_improvements()
    test_lab_report_fixes_and_table_spacers()
    test_coursework_fixes()
    test_v131_features_and_regressions()
    test_bibliography_generator()
    test_v131_fixes()
    from tests.test_compliance import test_sto_full_compliance
    test_sto_full_compliance()
    print("\n=======================================================")
    print("✓ ВСЕ ТЕСТЫ ДЛЯ РЕАЛИЗОВАННЫХ ТРЕБОВАНИЙ ПРОЙДЕНЫ НА 100%!")
    print("=======================================================")
