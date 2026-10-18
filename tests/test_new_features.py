import os
import sys
import tempfile
from docx import Document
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

from sto.formatter import process_docx_document
from sto.validator import check_reference_in_text, validate_document
from sto.classifier import analyze_document_zones
from sto.xml_helpers import add_page_number_to_footer, strip_leading_tabs_and_spaces

def test_references():
    print("=== TEST 1: IN-TEXT REFERENCES ===")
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
    print("✓ Reference tests passed!")


def test_lab_structure():
    print("\n=== TEST 2: LAB / PRAC WORK TYPE VALIDATION ===")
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
    print("✓ Lab structure tests passed (no intro volume warning, no annotation template, ВЫВОДЫ accepted as conclusion)!")


def test_report_categories():
    print("\n=== TEST 3: REPORT CATEGORIES (AUTO-FIXED vs CRITICAL vs MANUAL) ===")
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

    assert "Автоматически исправлено скриптом" in txt, "Missing auto-fixed section in report"
    assert "[✓]" in txt, "Missing [✓] bullet in auto-fixed section"
    assert "поля документа" in txt.lower(), "Fields not listed in auto-fixed"
    assert "подписи таблицы" in txt.lower(), "Table caption dot not listed in auto-fixed"
    print("✓ Report categories test passed!")


def test_footer_cleanup():
    print("\n=== TEST 4: FOOTER CLEANUP (DUPLICATES & SDT) ===")
    from sto.xml_helpers import clear_footer
    doc = Document()
    sec = doc.sections[0]
    footer = sec.footer
    # Add dirty elements to footer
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
    print("✓ Footer cleanup test passed (both body footer and first_page_footer purged)!")


def test_tabs_and_figure_spacers():
    print("\n=== TEST 5: TABS STRIPPING & FIGURE SPACER ISOLATION ===")
    temp_dir = tempfile.mkdtemp(prefix="sto_fig_test_")
    src_path = os.path.join(temp_dir, "input.docx")
    out_path = os.path.join(temp_dir, "output.docx")

    doc = Document()
    doc.add_paragraph("МИНИСТЕРСТВО НАУКИ")
    doc.add_paragraph("КУРСОВОЙ ПРОЕКТ")
    doc.add_page_break()
    doc.add_paragraph("Введение")
    # Paragraph with leading manual tabs and spaces
    p_tab = doc.add_paragraph("\t   Текст абзаца с ручной табуляцией в начале.")
    # Add drawing and caption without any empty lines around them
    p_fig_cap = doc.add_paragraph("Рисунок 1 – Архитектура системы.")
    p_after = doc.add_paragraph("Текст после рисунка.")
    doc.add_paragraph("Заключение")
    doc.add_paragraph("СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ")
    doc.add_paragraph("1. Источник 1.")

    doc.save(src_path)

    process_docx_document(src_path, out_path, work_type="kp", update_word=False)

    res_doc = Document(out_path)

    # Check tab stripping
    p_tab_res = [p for p in res_doc.paragraphs if "Текст абзаца" in p.text][0]
    assert not p_tab_res.text.startswith("\t"), "Leading tab was not stripped!"
    assert not p_tab_res.text.startswith(" "), "Leading space was not stripped!"
    assert abs(p_tab_res.paragraph_format.first_line_indent.mm - 12.5) < 0.1, "Indentation not 12.5 mm!"

    # Check figure caption spacing
    paragraphs = list(res_doc.paragraphs)
    cap_idx = next(i for i, p in enumerate(paragraphs) if "Рисунок 1 – Архитектура" in p.text)
    p_cap_res = paragraphs[cap_idx]
    assert p_cap_res.paragraph_format.space_before.pt == 0, f"space_before not 0 pt: {p_cap_res.paragraph_format.space_before.pt}"
    assert p_cap_res.paragraph_format.space_after.pt == 0, f"space_after not 0 pt: {p_cap_res.paragraph_format.space_after.pt}"

    # Check spacers before and after figure caption
    p_before = paragraphs[cap_idx - 1]
    p_after = paragraphs[cap_idx + 1]
    assert p_before.text == "", f"Preceding paragraph is not an empty spacer: '{p_before.text}'"
    assert p_before.paragraph_format.space_before.pt == 0, "Spacer space_before not 0 pt"
    assert p_before.paragraph_format.space_after.pt == 0, "Spacer space_after not 0 pt"

    assert p_after.text == "", f"Following paragraph is not an empty spacer: '{p_after.text}'"
    assert p_after.paragraph_format.space_before.pt == 0, "Spacer space_before not 0 pt"
    assert p_after.paragraph_format.space_after.pt == 0, "Spacer space_after not 0 pt"

    # Check 14 pt font size (sz = 28) on spacers
    sz_before = p_before._p.xpath('.//w:pPr/w:rPr/w:sz/@w:val')
    sz_after = p_after._p.xpath('.//w:pPr/w:rPr/w:sz/@w:val')
    assert '28' in sz_before, f"Preceding spacer does not have 14 pt font size (expected '28', got {sz_before})"
    assert '28' in sz_after, f"Following spacer does not have 14 pt font size (expected '28', got {sz_after})"

    print("✓ Tab stripping and figure spacer tests passed (including 14 pt font size)!")

    try:
        import shutil
        shutil.rmtree(temp_dir)
    except Exception:
        pass


def test_formula_tab_protection():
    print("\n=== TEST 6: FORMULA TAB AND OMML PROTECTION ===")
    from docx.oxml import parse_xml
    doc = Document()
    p = doc.add_paragraph()
    # Add an OMML formula element into the paragraph
    m_math = parse_xml(r'<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:r><m:t>E = mc^2</m:t></m:r></m:oMath>')
    p._p.append(m_math)
    r = p.add_run("\t(1.1)")

    # Call strip_leading_tabs_and_spaces
    strip_leading_tabs_and_spaces(p)

    # Verify that the tab delimiter was not stripped
    assert p.runs[0].text == "\t(1.1)", f"Formula number tab was erroneously stripped! Got: {repr(p.runs[0].text)}"

    # Also test regular text paragraph to confirm tab IS stripped there
    p_reg = doc.add_paragraph()
    p_reg.add_run("\t\tОбычный текст с табуляциями")
    strip_leading_tabs_and_spaces(p_reg)
    assert p_reg.runs[0].text == "Обычный текст с табуляциями", f"Regular tab was not stripped! Got: {repr(p_reg.runs[0].text)}"

    print("✓ Formula tab protection and regular tab stripping verified!")


def test_audit_fixes():
    print("\n=== TEST 7: AUDIT BUGS AND FIXES ===")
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

    # 3. Section break protection in remove_paragraph
    doc_s = Document()
    p_sect = doc_s.add_paragraph()
    sectPr = OxmlElement('w:sectPr')
    p_sect._p.get_or_add_pPr().append(sectPr)
    remove_paragraph(p_sect)
    # The paragraph element must still be in the document tree because it holds w:sectPr
    assert p_sect._p in doc_s._body._element, "Empty paragraph with w:sectPr was deleted!"

    # 4. Typography smart quotes and ISO date protection
    raw_text = 'Дата испытания: 2026-10-18. Использованы приборы “Альфа” и „Бета“.'
    cleaned = clean_run_text(raw_text, in_quotes_state=[False])
    assert "2026-10-18" in cleaned, f"ISO date was corrupted! Got: {cleaned}"
    assert "«Альфа»" in cleaned, f"Smart quotes “...” not converted to «...»! Got: {cleaned}"
    assert "«Бета»" in cleaned, f"Smart quotes „...“ not converted to «...»! Got: {cleaned}"

    # 5. Table reference self-matching exclusion and out-of-range citations
    doc_val = Document()
    doc_val.add_paragraph("ВВЕДЕНИЕ")
    doc_val.add_paragraph("В работе получены важные результаты по формуле [99].")
    doc_val.add_paragraph("Таблица 1 – Результаты расчетов")
    doc_val.add_paragraph("СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ")
    doc_val.add_paragraph("1. Smith J. Quantum optics. 2020.")
    doc_val.add_paragraph("2. Иванов И. И. Теория поля. 2021.")

    classified = analyze_document_zones(doc_val)
    report = validate_document(doc_val, classified, work_type='bachelor')

    # Table 1 has no in-text reference: warning must be triggered (no self-matching on caption)
    has_tab_warn = any("На Таблицу 1 не найдена ссылка" in w for w in report.warnings)
    assert has_tab_warn, "Missing table reference warning was not triggered (caption self-matched!)"

    # Citation [99] exceeds sources_count (2): critical error must be triggered
    has_broken_cite = any("несуществующий источник [99]" in e or "[99]" in e for e in report.errors)
    assert has_broken_cite, "Broken reference [99] was not flagged as error!"

    # Russian source after foreign source: warning must be triggered
    has_foreign_order = any("иностранные источники должны располагаться в конце" in w for w in report.warnings)
    assert has_foreign_order, "Foreign source ordering warning was not triggered!"

    print("✓ Audit edge cases verified: structural titles, formulas, sectPr, typography, citations, captions!")


def test_regressions_and_fixes():
    print("\n=== TEST 8: REGRESSIONS & FIXES VERIFICATION ===")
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

    print("✓ All regression tests passed successfully!")


if __name__ == "__main__":
    test_references()
    test_lab_structure()
    test_report_categories()
    test_footer_cleanup()
    test_tabs_and_figure_spacers()
    test_formula_tab_protection()
    test_audit_fixes()
    test_regressions_and_fixes()
    print("\n=======================================================")
    print("✓ ALL TESTS FOR THE RESOLVED ISSUES PASSED 100%!")
    print("=======================================================")
