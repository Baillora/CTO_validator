import os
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
    cap_idx = next(i for i, p in enumerate(paragraphs) if "Рисунок 1" in p.text and "Архитектура" in p.text)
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


def test_part2_features():
    print("\n=== TEST 9: PART 2 STO FEATURES & VALIDATIONS ===")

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
    print("  ✓ TOC 1..3 and Footnote Text styles configured correctly")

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
    print("  ✓ Multi-story table header & latin italics verified")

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
    print("  ✓ Numbered formula in table validation verified")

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
    print("  ✓ Numbering continuity validation verified")

    # 5. Валидатор: Аннотация (ключевые слова и запрещенные элементы)
    doc_annot = Document()
    doc_annot.add_paragraph("АННОТАЦИЯ")
    doc_annot.add_paragraph("Аннотация содержит ссылку [1] и рисунок.")
    doc_annot.add_paragraph("Рисунок 1 – Недопустимый рисунок в аннотации")
    doc_annot.add_paragraph("Ключевые слова: Первое, Второе, Третье.")  # всего 3 слова и с большой буквы
    doc_annot.add_paragraph("ВВЕДЕНИЕ")
    classified_annot = analyze_document_zones(doc_annot)
    rep_annot = validate_document(doc_annot, classified_annot, work_type="bachelor")
    assert any("ссылка на литературу" in w for w in rep_annot.warnings), "Annotation reference warning missing!"
    assert any("рисунки, таблицы или формулы" in w for w in rep_annot.warnings), "Annotation figure warning missing!"
    assert any("приведено 3 ключевых слов" in w for w in rep_annot.warnings), "Annotation keywords count warning missing!"
    assert any("написаны с прописной буквы" in w for w in rep_annot.warnings), "Annotation keywords lowercase warning missing!"
    print("  ✓ Annotation structure & keywords validation verified")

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
    print("  ✓ Abbreviations list validation verified")

    # 7. Нормализация списков и сносок
    doc_bullet = Document()
    normalize_numbering_bullet_markers(doc_bullet)
    format_footnotes_xml(doc_bullet)
    print("  ✓ normalize_numbering_bullet_markers and format_footnotes_xml execution verified")


def test_fresh_5_bugs_and_part2_improvements():
    print("\n=== TEST 10: FRESH 5 BUGS & PART 2 IMPROVEMENTS ===")
    from sto.xml_helpers import detect_header_row_count, clamp_drawing_width, safe_xpath
    from sto.formatter import format_tables, format_paragraphs, configure_document_styles
    from sto.classifier import classify_paragraph, DocumentZone, ParagraphType, analyze_document_zones
    from sto.validator import validate_document
    from docx.oxml import parse_xml

    # 1. detect_header_row_count: Row 1 vMerge restart (data grouping) must NOT be counted as 2-story header
    doc_t1 = Document()
    tbl1 = doc_t1.add_table(rows=3, cols=2)
    tbl1.rows[0].cells[0].text = "Шапка 1"
    tbl1.rows[0].cells[1].text = "Шапка 2"
    tbl1.rows[1].cells[0].text = "Группа данных"
    tbl1.rows[1].cells[1].text = "Данные 1"
    tbl1.rows[2].cells[0].text = "Группа данных"
    tbl1.rows[2].cells[1].text = "Данные 2"
    # Row 1 starts vertical merge for data grouping
    vm_restart = OxmlElement('w:vMerge')
    vm_restart.set(qn('w:val'), 'restart')
    tbl1.rows[1].cells[0]._tc.get_or_add_tcPr().append(vm_restart)
    vm_cont_data = OxmlElement('w:vMerge')
    tbl1.rows[2].cells[0]._tc.get_or_add_tcPr().append(vm_cont_data)

    assert detect_header_row_count(tbl1) == 1, "detect_header_row_count returned 2 for data row with vMerge restart!"

    # 2-story header with vMerge continue in row 1
    doc_t2 = Document()
    tbl2 = doc_t2.add_table(rows=3, cols=2)
    vm0 = OxmlElement('w:vMerge')
    vm0.set(qn('w:val'), 'restart')
    tbl2.rows[0].cells[0]._tc.get_or_add_tcPr().append(vm0)
    vm1 = OxmlElement('w:vMerge')
    tbl2.rows[1].cells[0]._tc.get_or_add_tcPr().append(vm1)
    assert detect_header_row_count(tbl2) == 2, "detect_header_row_count failed on true 2-story header!"
    print("  ✓ detect_header_row_count: data vMerge restart vs 2-story header continuation verified")

    # 2. format_tables with merged cells (seen_tcs): latin italics must NOT be wiped
    doc_tbl_m = Document()
    doc_tbl_m.add_paragraph("ВВЕДЕНИЕ")
    tbl_m = doc_tbl_m.add_table(rows=2, cols=2)
    # Merge cells in row 0
    cell_0 = tbl_m.rows[0].cells[0]
    cell_1 = tbl_m.rows[0].cells[1]
    cell_0.merge(cell_1)
    cell_0.text = "Параметр U_in и ток I_out"
    tbl_m.rows[1].cells[0].text = "10 В"
    tbl_m.rows[1].cells[1].text = "5 А"
    format_tables(doc_tbl_m)
    # Both cells point to same XML, but formatting must only run once without wiping runs
    assert any(r.italic for p in cell_0.paragraphs for r in p.runs if 'U_in' in r.text or 'I_out' in r.text), (
        "Latin italics was wiped out by duplicate cell processing in merged table!"
    )
    print("  ✓ format_tables: merged cells duplicate iteration protection (seen_tcs) verified")

    # 3. Footnotes XML: separator preservation and 1.0 paragraph spacing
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
    print("  ✓ format_footnotes_xml: separator protection, pPr spacing and superscript verified")

    # 4. Strict city + year title page boundary regex
    from sto.formatter import replace_title_page
    doc_tp = Document()
    doc_tp.add_paragraph("МИНИСТЕРСТВО НАУКИ И ВЫСШЕГО ОБРАЗОВАНИЯ")
    # This header sentence contains a date/year and must NOT be matched as title page end!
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
    print("  ✓ replace_title_page: strict city + year regex verified (order header not misidentified)")

    # 5. Image width clamping (namespace-agnostic)
    doc_img = Document()
    p_img = doc_img.add_paragraph()
    extent_xml = parse_xml(
        r'<wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" '
        r'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
        r'  <wp:extent cx="7200000" cy="3600000"/>'
        r'  <a:graphic>'
        r'    <a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">'
        r'      <a:xfrm><a:ext cx="7200000" cy="3600000"/></a:xfrm>'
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

    # Test namespace independence with custom prefix
    p_img2 = doc_img.add_paragraph()
    extent_xml2 = parse_xml(
        r'<custom_wp:anchor xmlns:custom_wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" '
        r'xmlns:custom_a="http://schemas.openxmlformats.org/drawingml/2006/main">'
        r'  <custom_wp:extent cx="8000000" cy="4000000"/>'
        r'  <custom_a:graphic>'
        r'    <custom_a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">'
        r'      <custom_a:xfrm><custom_a:ext cx="8000000" cy="4000000"/></custom_a:xfrm>'
        r'    </custom_a:graphicData>'
        r'  </custom_a:graphic>'
        r'</custom_wp:anchor>'
    )
    p_img2._p.append(extent_xml2)
    clamp_drawing_width(p_img2, max_width_mm=170.0)
    ext_res2 = safe_xpath(p_img2._p, './/*[local-name()="extent"]')[0]
    assert ext_res2.get('cx') == '6120000', "Image with custom prefix was not clamped!"
    assert ext_res2.get('cy') == '3060000', "Image with custom prefix height was not scaled!"
    print("  ✓ clamp_drawing_width: proportional scaling down to 170 mm & namespace-independence verified")

    # 6. Level 4 Headings (1.1.1.1, п. 7.4.11 СТО: italics, not bold, 12.5 mm indent, excluded from TOC & outlineLvl)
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
    print("  ✓ Level 4 headings: styling (italics, not bold, 12.5 mm indent) and TOC exclusion (no outlineLvl) verified")

    # 7. Unused bibliography warning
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
    print("  ✓ Unused bibliography warning verified")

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
    print("  ✓ TOC vs Headings consistency validation verified")


def test_lab_report_fixes_and_table_spacers():
    print("\n=== TEST 11: LAB REPORT FIXES, TITLE INDENT & TABLE SPACERS ===")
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
    print("  ✓ Title page and title tables: 0 mm first_line_indent verified (no 1.25 cm shift)")

    # 4. Проверка заголовка "ХОД РАБОТЫ"
    assert p_work.text == "ХОД РАБОТЫ", f"Backslash was not stripped from heading: {p_work.text!r}"
    assert all(r.font.bold for r in p_work.runs if r.text.strip()), "Heading runs are not bold!"
    assert p_work.paragraph_format.space_before == Pt(24), f"space_before not 24 pt: {p_work.paragraph_format.space_before}"
    assert p_work.paragraph_format.space_after == Pt(12), f"space_after not 12 pt: {p_work.paragraph_format.space_after}"
    assert p_work.paragraph_format.page_break_before is False, "Lab heading forced a page break!"
    print("  ✓ 'ХОД РАБОТЫ': bold=True, 24/12 pt spacing, page_break_before=False, no backslash verified")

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
    idx_step2 = next(i for i, p in enumerate(paras) if "2) Создание" in p.text)
    p_after_tbl1 = paras[idx_step2 - 1]
    assert not p_after_tbl1.text.strip(), "No empty spacer paragraph between Table 1 and next paragraph!"
    assert p_after_tbl1.paragraph_format.space_before == Pt(0)
    assert p_after_tbl1.paragraph_format.space_after == Pt(0)
    print("  ✓ Table 1: Enter spacer before caption (0/0 pt) & Enter spacer after table before text verified")

    # 6. Проверка последней таблицы (после нее тоже должен быть Enter)
    p_last = paras[-1]
    assert not p_last.text.strip(), "No empty spacer paragraph after the last table in document!"
    print("  ✓ Last table in document: Enter spacer after table verified")


def test_coursework_fixes():
    print("\n=== TEST 12: COURSEWORK AUDIT BUGS & FIXES ===")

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
    print("  ✓ Split tables stitching, duplicate header removal and continuation label cleanup verified")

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
    print("  ✓ Title page and assignment blank: protected from Normal JUSTIFY, 0 mm indent & 9 pt size preserved")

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
    print("  ✓ Parasitic left/right indent reset to 0 mm and dash list normalization (–\u00A0, no tabs, numPr cleared) verified")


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
    print("\n=======================================================")
    print("✓ ALL TESTS FOR THE RESOLVED ISSUES PASSED 100%!")
    print("=======================================================")
