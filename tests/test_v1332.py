# -*- coding: utf-8 -*-
"""
Тесты для релиза v1.3.3.2:
1. Очистка старых границ w:tcBorders и флага w:tblHeader в строках данных таблиц.
2. Единый базовый кегль 12 пт для таблиц любой ширины по умолчанию (10 пт только с --shrink-tables).
3. Межабзацные интервалы: отсутствие двойных пустых строк перед заголовками после таблиц/рисунков и space_after = 0 пт для Heading 3.
"""
import os
import sys
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
if hasattr(sys.stdout, 'reconfigure'):
    sys.stdout.reconfigure(encoding='utf-8', errors='replace')

from docx import Document
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn
from docx.shared import Pt, Inches

from sto import __version__
import sto.config as cfg
from sto.classifier import ParagraphType, DocumentZone
from sto.formatter import (
    configure_document_styles,
    format_tables,
    format_paragraphs,
)
from sto.xml_helpers import set_table_borders_and_styling


def test_v1332_all():
    print("\n=== ТЕСТЫ РЕЛИЗА v1.3.3.2 ===")

    # 1. Проверка версии программы v1.3.3.2
    assert __version__ == '1.3.3.3', f"Ожидалась версия 1.3.3.3, получено {__version__}"
    assert cfg.VERSION == '1.3.3.3', f"Ожидалась версия cfg.VERSION 1.3.3.3, получено {cfg.VERSION}"
    print("  ✓ 1. Версия 1.3.3.3 подтверждена")

    # 2. Очистка старых w:tcBorders и w:tblHeader в строках данных
    doc = Document()
    tbl = doc.add_table(rows=4, cols=3)

    row2 = tbl.rows[2]
    trPr2 = row2._tr.get_or_add_trPr()
    trPr2.append(OxmlElement('w:tblHeader'))

    for cell in row2.cells:
        tcPr = cell._tc.get_or_add_tcPr()
        tcBorders = OxmlElement('w:tcBorders')
        bottom = OxmlElement('w:bottom')
        bottom.set(qn('w:val'), 'double')
        bottom.set(qn('w:sz'), '6')
        tcBorders.append(bottom)
        tcPr.append(tcBorders)

    assert trPr2.find(qn('w:tblHeader')) is not None
    assert row2.cells[0]._tc.get_or_add_tcPr().find(qn('w:tcBorders')) is not None

    set_table_borders_and_styling(tbl, header_rows_count=1)

    trPr0 = tbl.rows[0]._tr.get_or_add_trPr()
    assert trPr0.find(qn('w:tblHeader')) is not None, "У шапки должен быть установлен w:tblHeader"
    tcPr0 = tbl.rows[0].cells[0]._tc.find(qn('w:tcPr'))
    assert tcPr0 is not None
    tcBorders0 = tcPr0.find(qn('w:tcBorders'))
    assert tcBorders0 is not None, "У ячеек шапки должна быть настроена двойная нижняя граница"
    bottom0 = tcBorders0.find(qn('w:bottom'))
    assert bottom0 is not None and bottom0.get(qn('w:val')) == 'double'

    assert trPr2.find(qn('w:tblHeader')) is None, "В строках данных w:tblHeader должен быть удален"

    for cell in row2.cells:
        tcPr = cell._tc.find(qn('w:tcPr'))
        if tcPr is not None:
            assert tcPr.find(qn('w:tcBorders')) is None, "У ячеек данных w:tcBorders должен быть полностью очищен"
    print("  ✓ 2. Очистка w:tcBorders и флага w:tblHeader в строках данных после сшивания подтверждена")

    # 3. Единый базовый кегль 12 пт для таблиц любой ширины по умолчанию
    doc_t = Document()
    tbl_t = doc_t.add_table(rows=2, cols=8)
    for row in tbl_t.rows:
        for cell in row.cells:
            cell.text = "Данные"

    format_tables(doc_t, shrink_tables=False)
    for row in tbl_t.rows:
        for cell in row.cells:
            for p in cell.paragraphs:
                for run in p.runs:
                    assert run.font.size.pt == cfg.FONT_SIZE_TABLE_CONTENT, (
                        f"Ожидался кегль {cfg.FONT_SIZE_TABLE_CONTENT} пт по умолчанию, получено {run.font.size.pt} пт"
                    )

    format_tables(doc_t, shrink_tables=True)
    for row in tbl_t.rows:
        for cell in row.cells:
            for p in cell.paragraphs:
                for run in p.runs:
                    assert run.font.size.pt == cfg.FONT_SIZE_TABLE_MIN, (
                        f"Ожидался кегль {cfg.FONT_SIZE_TABLE_MIN} пт при shrink_tables=True, получено {run.font.size.pt} пт"
                    )
    print("  ✓ 3. Единый кегль 12 пт для таблиц (10 пт только с --shrink-tables) подтвержден")

    # 4. Межабзацные интервалы: space_after = 0 пт для Heading 3 и отсутствие лишнего Enter перед заголовком
    assert cfg.SPACING_HEADING_3_AFTER == 0.0, f"Ожидался SPACING_HEADING_3_AFTER == 0.0, получено {cfg.SPACING_HEADING_3_AFTER}"

    doc_s = Document()
    configure_document_styles(doc_s)
    s_h3 = doc_s.styles['Heading 3']
    assert s_h3.paragraph_format.space_after.pt == 0.0, "В стиле Heading 3 space_after должен быть 0 пт"

    doc2 = Document()
    p_lead = doc2.add_paragraph("На рисунке 1 представлена схема.")
    p_img = doc2.add_paragraph()
    r = p_img.add_run()
    drawing = parse_xml(r'<w:drawing xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"/>')
    r._r.append(drawing)
    p_cap = doc2.add_paragraph("Рисунок 1 – Архитектура системы")
    p_h = doc2.add_paragraph("2 РАЗРАБОТКА СИСТЕМЫ")

    classified = [
        (p_lead, DocumentZone.BODY, ParagraphType.NORMAL_TEXT, {}),
        (p_img, DocumentZone.BODY, ParagraphType.NORMAL_TEXT, {}),
        (p_cap, DocumentZone.BODY, ParagraphType.FIGURE_CAPTION, {'caption': 'Рисунок 1 – Архитектура системы'}),
        (p_h, DocumentZone.BODY, ParagraphType.HEADING_1, {'title': '2 РАЗРАБОТКА СИСТЕМЫ'}),
    ]

    format_paragraphs(doc2, classified)

    cap_idx = -1
    h_idx = -1
    for idx, p in enumerate(doc2.paragraphs):
        if "Рисунок 1" in p.text:
            cap_idx = idx
        if "азработка" in p.text:
            h_idx = idx

    assert cap_idx != -1 and h_idx != -1, f"Не найдены абзацы: cap_idx={cap_idx}, h_idx={h_idx}, texts={[p.text for p in doc2.paragraphs]}"
    assert h_idx == cap_idx + 1, (
        f"Между подписью рисунка ({cap_idx}) и заголовком ({h_idx}) не должно быть пустого абзаца: {[p.text for p in doc2.paragraphs]}"
    )
    print("  ✓ 4. Интервалы Heading 3 (0 пт после) и устранение двойных разрывов перед заголовками подтверждены")

    print("\n=======================================================")
    print("✓ ВСЕ ТЕСТЫ РЕЛИЗА v1.3.3.2 УСПЕШНО ПРОЙДЕНЫ НА 100%!")
    print("=======================================================\n")


if __name__ == '__main__':
    test_v1332_all()
