import sys
import os
import tempfile
from docx import Document
from docx.shared import Mm, Pt
from docx.oxml.ns import qn

# Добавляем корневую директорию проекта в sys.path
TESTS_DIR = os.path.dirname(os.path.abspath(__file__))
PROJECT_DIR = os.path.dirname(TESTS_DIR)
if PROJECT_DIR not in sys.path:
    sys.path.insert(0, PROJECT_DIR)

from sto.formatter import process_docx_document
from tests.test_generator import create_dirty_document

if hasattr(sys.stdout, 'reconfigure'):
    try:
        sys.stdout.reconfigure(encoding='utf-8', errors='replace')
    except Exception:
        pass


def run_tests():
    temp_dir = tempfile.mkdtemp(prefix="sto_test_")
    unformatted_path = os.path.join(temp_dir, "test_dirty.docx")
    formatted_path = os.path.join(temp_dir, "test_formatted.docx")
    report_path = os.path.join(temp_dir, "test_report.txt")

    # 1. Генерация тестового документа
    create_dirty_document(unformatted_path)

    # 2. Форматирование через библиотеку sto
    report_obj = process_docx_document(
        unformatted_path,
        formatted_path,
        work_type="kr",  # Обычные листы без рамки; КП/ДП проверяет test_layout_compliance_regressions.
        update_word=False
    )
    report_obj.save_to_file(report_path)

    doc = Document(formatted_path)
    sec = doc.sections[0]

    print("=== 1. ПРОВЕРКА ГЕОМЕТРИИ ЛИСТА ===")
    assert abs(sec.page_width.mm - 210.0) < 0.5, f"Неверная ширина: {sec.page_width.mm}"
    assert abs(sec.page_height.mm - 297.0) < 0.5, f"Неверная высота: {sec.page_height.mm}"
    assert abs(sec.left_margin.mm - 25.0) < 0.5, f"Неверное левое поле: {sec.left_margin.mm}"
    assert abs(sec.right_margin.mm - 15.0) < 0.5, f"Неверное правое поле: {sec.right_margin.mm}"
    assert abs(sec.top_margin.mm - 20.0) < 0.5, f"Неверное верхнее поле: {sec.top_margin.mm}"
    assert abs(sec.bottom_margin.mm - 20.0) < 0.5, f"Неверное нижнее поле: {sec.bottom_margin.mm}"
    assert sec.different_first_page_header_footer is True
    print("✓ Геометрия листа и колонтитулов: OK")

    print("\n=== 2. ПРОВЕРКА КОЛОНТИТУЛА И РАЗМЕРА ШРИФТА (СТРОГО 12 pt) ===")
    footer = sec.footer
    fld = footer._element.xpath('.//w:fldSimple')
    assert len(fld) > 0, "Поле fldSimple не найдено в футере"
    rf = fld[0].find('.//' + qn('w:rFonts'))
    assert rf is not None and rf.get(qn('w:ascii')) == 'Liberation Serif', "Шрифт не Liberation Serif"
    sz = fld[0].find('.//' + qn('w:sz'))
    assert sz is not None and int(sz.get(qn('w:val'))) == 24, "Кегль в fldSimple не 12 pt (24 half-points)"
    print("✓ Номер страницы 12 pt Liberation Serif: OK")

    print("\n=== 3. ПРОВЕРКА ДЕДУПЛИКАЦИИ И ТОЧЕК В ПОДПИСЯХ ТАБЛИЦ И РИСУНКОВ ===")
    found_table = False
    found_figure = False
    for p in doc.paragraphs:
        t = p.text.strip()
        if t.startswith("Таблица 1"):
            assert "Таблица 1 – Таблица 1" not in t, f"Задвоение в таблице: {t}"
            assert not t.endswith('.'), f"Подпись таблицы оканчивается точкой: {t}"
            found_table = True
        elif t.startswith("Рисунок 1"):
            assert "Рисунок 1 – Рисунок 1" not in t, f"Задвоение в рисунке: {t}"
            assert not t.endswith('.'), f"Подпись рисунка оканчивается точкой: {t}"
            found_figure = True
    assert found_table and found_figure, "Подписи таблицы или рисунка не найдены"
    print("✓ Дедупликация и отсутствие точек в подписях: OK")

    print("\n=== 4. ПРОВЕРКА НУМЕРАЦИИ РИСУНКОВ В ПРИЛОЖЕНИЯХ (Рисунок А.1) ===")
    app_fig = any("Рисунок А.1" in p.text for p in doc.paragraphs)
    assert app_fig, "Рисунок А.1 не найден в приложении"
    print("✓ Нумерация рисунков приложений: OK")

    print("\n=== 5. ПРОВЕРКА БИБЛИОГРАФИИ ГОСТ (С. 15–20, ISBN) ===")
    bib_ok = False
    for p in doc.paragraphs:
        t = p.text.strip()
        if "Вестник СибГАУ" in t:
            assert 'С.\u00A015–20' in t or 'С. 15–20' in t, f"Диапазон страниц не приведен к тире: {t}"
            assert '978-5-86438-123-4' in t, f"ISBN поврежден: {t}"
            bib_ok = True
    assert bib_ok, "Библиографическая ссылка не найдена"
    print("✓ ГОСТ библиография: OK")

    print("\n=== 6. ПРОВЕРКА ФОРМУЛ И ПОЯСНЕНИЙ (п. 7.5.5, 7.5.8 СТО) ===")
    found_where = False
    formula_comma_ok = False
    for p in doc.paragraphs:
        t = p.text.strip()
        if "F = m * a" in t:
            assert ",\t(1)" in t or ", \t(1)" in t, f"Запятая между формулами подряд не установлена: {t}"
            formula_comma_ok = True
        if t.startswith("где") or t.startswith("m –") or t.startswith("c –"):
            indent = p.paragraph_format.first_line_indent.mm if p.paragraph_format.first_line_indent else 0
            assert abs(indent) < 0.1, f"Отступ у пояснения не 0 мм: {indent}"
            assert not t.startswith("где:"), f"Двоеточие не удалено: {t}"
            found_where = True
    assert found_where, "Пояснения к формуле не найдены"
    assert formula_comma_ok, "Формула F = m * a не найдена"
    print("✓ Экспликация формул со слова где и запятые между формулами подряд: OK")

    print("\n=== 7. ПРОВЕРКА ПОДРАЗДЕЛА В ПРИЛОЖЕНИИ (А.1) ===")
    found_sub = False
    for p in doc.paragraphs:
        if "А.1 Описание" in p.text:
            assert p.style.name == "Heading 2", f"Стиль не Heading 2: {p.style.name}"
            found_sub = True
    assert found_sub, "Подраздел А.1 не найден"
    print("✓ Подразделы в приложениях: OK")

    print("\n=== 8. ПРОВЕРКА МАРКЕРОВ ПЕРЕЧИСЛЕНИЙ (п. 7.4.12 СТО) ===")
    list_items = [p.text.strip() for p in doc.paragraphs if "этап тестирования" in p.text]
    assert len(list_items) == 3, f"Ожидалось 3 пункта списка, получено {len(list_items)}"
    for item in list_items:
        assert item.startswith("–"), f"Пункт списка не начинается с короткого тире: {item}"
    print("✓ Маркеры списков (короткое тире): OK")

    print("\n=== 9. ПРОВЕРКА ШАПКИ ТАБЛИЦЫ (п. 7.6.8 СТО) ===")
    tbl = doc.tables[0]
    header_texts = [c.text.strip() for c in tbl.rows[0].cells]
    assert not any(t.endswith('.') for t in header_texts), "Точка в конце ячейки шапки"
    assert all(t[0].isupper() for t in header_texts), "Ячейка шапки не с заглавной буквы"
    print("✓ Шапка таблицы без точек с прописной: OK")

    print("\n=== 10. ПРОВЕРКА ЭКСПОРТА ОТЧЕТА НОРМОКОНТРОЛЯ ===")
    assert os.path.exists(report_path), "Файл отчета не создан"
    with open(report_path, 'r', encoding='utf-8') as f:
        content = f.read()
    assert 'гомоглиф' in content.lower(), "Гомоглиф не найден в отчете"
    assert 'скрытый' in content.lower(), "Скрытый текст не найден в отчете"
    assert 'титульном листе' in content.lower(), "Предупреждение о титульном листе не найдено"
    assert 'приложении а' in content.lower(), "Предупреждение о рисунке приложения не найдено"
    assert 'точка в конце подписи таблицы' in content.lower(), "Предупреждение о точке в таблице не найдено"
    assert 'точка в конце подписи рисунка' in content.lower(), "Предупреждение о точке в рисунке не найдено"
    assert 'введение' in content.lower(), "Предупреждение об объеме введения не найдено"
    print("✓ Отчет нормоконтроля, антиплагиат, точки в подписях и объем введения: OK")

    print("\n=== 11. ПРОВЕРКА HEADING 3 (ПОЛУЖИРНЫЙ, 14 pt) ===")
    h3_found = False
    for p in doc.paragraphs:
        if "1.1.1" in p.text:
            assert p.style.name == "Heading 3", f"Стиль не Heading 3: {p.style.name}"
            for r in p.runs:
                assert r.font.bold, f"Run в Heading 3 должен быть полужирным: {r.text}"
            h3_found = True
    assert h3_found, "Пункт 1.1.1 не найден"
    print("✓ Heading 3 полужирный (14 pt bold): OK")

    print("\n=== 12. ПРОВЕРКА ПОДПИСИ ТАБЛИЦЫ (0 мм отступ, 0/0 pt интервалы, разделитель Enter) ===")
    tbl_caption_found = False
    for i, p in enumerate(doc.paragraphs):
        if p.text.strip().startswith("Таблица 1"):
            indent = p.paragraph_format.first_line_indent.mm if p.paragraph_format.first_line_indent else 0
            assert abs(indent) < 0.1, f"Отступ подписи таблицы не 0 мм: {indent}"
            sb = p.paragraph_format.space_before.pt if p.paragraph_format.space_before else 0
            sa = p.paragraph_format.space_after.pt if p.paragraph_format.space_after else 0
            assert abs(sb) < 0.1, f"space_before подписи таблицы не 0 pt: {sb}"
            assert abs(sa) < 0.1, f"space_after подписи таблицы не 0 pt: {sa}"
            # Проверяем, что перед подписью таблицы есть пустая строка-разделитель (Enter)
            assert i > 0 and not doc.paragraphs[i - 1].text.strip(), "Перед подписью таблицы отсутствует пустой абзац (Enter)!"
            tbl_caption_found = True
    assert tbl_caption_found, "Подпись таблицы не найдена"
    print("✓ Геометрия подписи таблицы (0 отступ, 0/0 pt интервалы, пустой Enter перед ней): OK")

    print("\n=== 13. ПРОВЕРКА АННОТАЦИИ (ПО ЦЕНТРУ, 0 мм ОТСТУП) ===")
    anno_found = False
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    for p in doc.paragraphs:
        if p.text.strip() == "АННОТАЦИЯ":
            assert p.paragraph_format.alignment == WD_ALIGN_PARAGRAPH.CENTER, f"Аннотация не по центру: {p.paragraph_format.alignment}"
            indent = p.paragraph_format.first_line_indent.mm if p.paragraph_format.first_line_indent else 0
            assert abs(indent) < 0.1, f"Отступ аннотации не 0 мм: {indent}"
            anno_found = True
    assert anno_found, "Аннотация не найдена"
    print("✓ Аннотация по центру с 0 мм отступом: OK")

    print("\n=== 14. ПРОВЕРКА ОТСТУПОВ РИСУНКОВ И ПОДРИСУНОЧНЫХ ПОДПИСЕЙ (0/0 pt и Enter-разделители) ===")
    paragraphs_list = list(doc.paragraphs)
    fig_idx = next(i for i, p in enumerate(paragraphs_list) if "Рисунок 1" in p.text)
    p_fig = paragraphs_list[fig_idx]
    assert p_fig.paragraph_format.space_before.pt == 0, f"space_before у рисунка не 0 pt: {p_fig.paragraph_format.space_before.pt}"
    assert p_fig.paragraph_format.space_after.pt == 0, f"space_after у рисунка не 0 pt: {p_fig.paragraph_format.space_after.pt}"

    # Проверка абзацев-разделителей сверху и снизу
    p_fig_before = paragraphs_list[fig_idx - 1]
    p_fig_after = paragraphs_list[fig_idx + 1]
    assert p_fig_before.text == "", f"Перед рисунком нет пустого абзаца: '{p_fig_before.text}'"
    assert p_fig_before.paragraph_format.space_before.pt == 0, "У разделителя перед рисунком space_before != 0 pt"
    assert p_fig_after.text == "", f"После рисунка нет пустого абзаца: '{p_fig_after.text}'"
    assert p_fig_after.paragraph_format.space_after.pt == 0, "У разделителя после рисунка space_after != 0 pt"
    print("✓ Схема изоляции рисунков и 0/0 pt интервалы: OK")

    print("\n=== 15. ПРОВЕРКА НОВЫХ ФИЧ ВАЛИДАЦИИ (ССЫЛКИ, ЛАБЫ, АВТОФИКСЫ) ===")
    from tests.test_new_features import test_references, test_lab_structure, test_report_categories, test_footer_cleanup
    test_references()
    test_lab_structure()
    test_report_categories()
    test_footer_cleanup()
    print("✓ Ссылки, структура лаб/практик, автофиксы и очистка футера: OK")

    # Удаление временной директории
    try:
        import shutil
        shutil.rmtree(temp_dir)
    except Exception:
        pass

    print("\n=======================================================")
    print("✓ ВСЕ 15 ТЕСТОВЫХ СЬЮТОВ ПРОЙДЕНЫ С ТОЧНОСТЬЮ 100%!")
    print("=======================================================")


if __name__ == "__main__":
    run_tests()
