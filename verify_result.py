import sys
import os
from docx import Document
from docx.shared import Mm, Pt
from docx.oxml.ns import qn

if hasattr(sys.stdout, 'reconfigure'):
    try:
        sys.stdout.reconfigure(encoding='utf-8', errors='replace')
    except Exception:
        pass


def verify():
    target_path = "test_sto_v2.docx"
    doc = Document(target_path)
    sec = doc.sections[0]

    print("=== 1. ПРОВЕРКА ГЕОМЕТРИИ ЛИСТА ===")
    print(f"Ширина: {sec.page_width.mm:.1f} мм (ожидается 210.0)")
    print(f"Высота: {sec.page_height.mm:.1f} мм (ожидается 297.0)")
    print(f"Поле левое: {sec.left_margin.mm:.1f} мм (ожидается 25.0)")
    print(f"Поле правое: {sec.right_margin.mm:.1f} мм (ожидается 15.0)")
    print(f"Поле верхнее: {sec.top_margin.mm:.1f} мм (ожидается 20.0)")
    print(f"Поле нижнее: {sec.bottom_margin.mm:.1f} мм (ожидается 20.0)")
    print(f"Титульный лист особый: {sec.different_first_page_header_footer}")

    print("\n=== 2. ПРОВЕРКА КОЛОНТИТУЛА И РАЗМЕРА ШРИФТА (СТРОГО 12 pt) ===")
    footer = sec.footer
    fld = footer._element.xpath('.//w:fldSimple')
    print(f"Поле номера страницы в футере: {len(fld) > 0}")
    if fld:
        instr = fld[0].get(qn('w:instr'))
        print(f"  Инструкция поля: {instr}")
        rf = fld[0].find('.//' + qn('w:rFonts'))
        if rf is not None:
            print(f"  Шрифт в поле: {rf.get(qn('w:ascii'))} (ожидается Liberation Serif)")
        sz = fld[0].find('.//' + qn('w:sz'))
        if sz is not None:
            print(f"  Размер шрифта в fldSimple: {int(sz.get(qn('w:val'))) / 2} pt (ожидается 12.0 pt)")

    s_foot = doc.styles['Footer'] if 'Footer' in doc.styles else None
    if s_foot:
        print(f"  Размер шрифта в стиле Footer: {s_foot.font.size.pt if s_foot.font.size else None} pt")
    pPr_sz = footer.paragraphs[0]._p.find('.//' + qn('w:pPr') + '/' + qn('w:rPr') + '/' + qn('w:sz'))
    if pPr_sz is not None:
        print(f"  Размер шрифта в pPr/rPr: {int(pPr_sz.get(qn('w:val'))) / 2} pt (гарантия 12 pt в Word)")

    print("\n=== 3. ПРОВЕРКА ДЕДУПЛИКАЦИИ ПОДПИСЕЙ ТАБЛИЦ И РИСУНКОВ ===")
    for p in doc.paragraphs:
        t = p.text.strip()
        if t.startswith("Таблица 1"):
            print(f"  Подпись таблицы: '{t}'")
            print(f"  Успешно дедуплицирована: {'Таблица 1 – Таблица 1' not in t}")
        elif t.startswith("Рисунок 1"):
            print(f"  Подпись рисунка: '{t}'")
            print(f"  Успешно дедуплицирована: {'Рисунок 1 – Рисунок 1' not in t}")

    print("\n=== 4. ПРОВЕРКА НУМЕРАЦИИ РИСУНКОВ В ПРИЛОЖЕНИЯХ (Рисунок А.1) ===")
    for p in doc.paragraphs:
        t = p.text.strip()
        if "Рисунок А.1" in t:
            print(f"  Рисунок приложения: '{t}' (сохранена буква приложения)")

    print("\n=== 5. ПРОВЕРКА БИБЛИОГРАФИИ ГОСТ (С. 15–20, ISBN) ===")
    for p in doc.paragraphs:
        t = p.text.strip()
        if "Вестник СибГАУ" in t:
            print(f"  Библиография: '{t}'")
            print(f"  Диапазон страниц со средним тире (С. 15–20): {'С.\u00A015–20' in t or 'С. 15–20' in t}")
            print(f"  ISBN сохранил дефисы (978-5-86438-123-4): {'978-5-86438-123-4' in t}")

    print("\n=== 6. ПРОВЕРКА ПОЯСНЕНИЙ К ФОРМУЛЕ (п. 7.5.5 СТО) ===")
    where_paragraphs = []
    for p in doc.paragraphs:
        t = p.text.strip()
        if t.startswith("где") or t.startswith("m –") or t.startswith("c –"):
            where_paragraphs.append((t, p.paragraph_format.first_line_indent.mm if p.paragraph_format.first_line_indent else 0))

    for t, indent in where_paragraphs:
        print(f"  Строка: '{t}' | Отступ: {indent} мм (ожидается 0 мм, двоеточие удалено: {not t.startswith('где:')})")

    print("\n=== 7. ПРОВЕРКА ПОДРАЗДЕЛА В ПРИЛОЖЕНИИ (А.1) ===")
    for p in doc.paragraphs:
        t = p.text.strip()
        if "А.1 Описание" in t:
            print(f"  Подраздел приложения: '{t}' | Стиль: {p.style.name} (ожидается Heading 2)")

    print("\n=== 8. ПРОВЕРКА МАРКЕРОВ ПЕРЕЧИСЛЕНИЙ (п. 7.4.12 СТО) ===")
    for p in doc.paragraphs:
        t = p.text.strip()
        if "этап тестирования" in t:
            print(f"  Перечисление: '{t}' | Начинается с короткого тире: {t.startswith('–')}")

    print("\n=== 9. ПРОВЕРКА ШАПКИ ТАБЛИЦЫ (п. 7.6.8 СТО) ===")
    tbl = doc.tables[0]
    header_texts = [c.text.strip() for c in tbl.rows[0].cells]
    print(f"  Тексты ячеек шапки: {header_texts}")
    print(f"  Точки в конце отсутствуют: {not any(t.endswith('.') for t in header_texts)}")
    print(f"  Первая буква заглавная: {all(t[0].isupper() for t in header_texts)}")

    print("\n=== 10. ПРОВЕРКА ЭКСПОРТА ОТЧЕТА НОРМОКОНТРОЛЯ ===")
    report_file = "test_sto_v2_report.txt"
    if os.path.exists(report_file):
        print(f"  Файл отчета '{report_file}' существует! Размер: {os.path.getsize(report_file)} байт")
        with open(report_file, 'r', encoding='utf-8') as f:
            content = f.read()
            print(f"  Обнаружение гомоглифов в отчете: {'гомоглиф' in content.lower()}")
            print(f"  Обнаружение скрытого текста в отчете: {'скрытый' in content.lower()}")
            print(f"  Предупреждение о пустых строках на титульном: {'титульном листе' in content.lower()}")
            print(f"  Предупреждение о номере рисунка в приложении: {'приложении а' in content.lower() and 'рисунок 2' in content.lower()}")
    else:
        print(f"  [!] Файл отчета '{report_file}' не найден!")


if __name__ == "__main__":
    verify()
