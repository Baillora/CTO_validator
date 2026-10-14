"""
Низкоуровневые утилиты OpenXML для python-docx.
1. Принудительная установка шрифтов для всех сценариев (w:ascii, w:hAnsi, w:cs, w:eastAsia)
2. Номер страницы внутри w:fldSimple с встроенным w:rPr на 12 pt
3. Запрет переносов в заголовках (w:suppressAutoHyphens)
4. Полная сетка таблицы (рамка + внутренние линии) и двойная линия под шапкой (п. 7.6.6)
5. Свойства таблиц w:cantSplit и w:tblHeader
6. Правый табулятор для нумерации формул
7. Безопасное удаление пустых абзацев
"""
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Mm, Pt, RGBColor
import sto_config as cfg


def set_run_fonts(run, font_name: str = cfg.PRIMARY_FONT, size_pt: float = cfg.FONT_SIZE_MAIN,
                  bold: bool = None, italic: bool = None, color_hex: str = '000000'):
    """
    Принудительно прописывает шрифт во все семейства WordprocessingML:
    ascii, hAnsi, cs (Complex Scripts / кириллица), eastAsia.
    """
    rPr = run._r.get_or_add_rPr()

    # 1. Шрифты (rFonts)
    rFonts = rPr.find(qn('w:rFonts'))
    if rFonts is None:
        rFonts = OxmlElement('w:rFonts')
        rPr.insert(0, rFonts)
    rFonts.set(qn('w:ascii'), font_name)
    rFonts.set(qn('w:hAnsi'), font_name)
    rFonts.set(qn('w:cs'), font_name)
    rFonts.set(qn('w:eastAsia'), font_name)

    # 2. Размер кегля в полупунктах (12 pt = 24, 14 pt = 28)
    half_points = str(int(size_pt * 2))
    sz = rPr.find(qn('w:sz'))
    if sz is None:
        sz = OxmlElement('w:sz')
        rPr.append(sz)
    sz.set(qn('w:val'), half_points)

    szCs = rPr.find(qn('w:szCs'))
    if szCs is None:
        szCs = OxmlElement('w:szCs')
        rPr.append(szCs)
    szCs.set(qn('w:val'), half_points)

    # 3. Цвет шрифта
    if color_hex:
        color = rPr.find(qn('w:color'))
        if color is None:
            color = OxmlElement('w:color')
            rPr.append(color)
        color.set(qn('w:val'), color_hex)

    # 4. Полужирный
    if bold is not None:
        b = rPr.find(qn('w:b'))
        bCs = rPr.find(qn('w:bCs'))
        if bold:
            if b is None:
                rPr.append(OxmlElement('w:b'))
            if bCs is None:
                rPr.append(OxmlElement('w:bCs'))
        else:
            if b is not None:
                rPr.remove(b)
            if bCs is not None:
                rPr.remove(bCs)

    # 5. Курсив
    if italic is not None:
        i = rPr.find(qn('w:i'))
        iCs = rPr.find(qn('w:iCs'))
        if italic:
            if i is None:
                rPr.append(OxmlElement('w:i'))
            if iCs is None:
                rPr.append(OxmlElement('w:iCs'))
        else:
            if i is not None:
                rPr.remove(i)
            if iCs is not None:
                rPr.remove(iCs)


def add_page_number_to_footer(footer, font_name: str = cfg.PRIMARY_FONT, size_pt: float = cfg.FONT_SIZE_FOOTER):
    """
    Добавляет динамический номер страницы (PAGE) в нижний колонтитул
    строго шрифтом 12 pt с гарантией сохранения размера при пересчете полей Word.
    """
    p = footer.paragraphs[0] if footer.paragraphs else footer.add_paragraph()
    p.text = ""

    # Удаляем любые пустые runs, созданные python-docx
    for r in list(p._p.xpath('.//w:r')):
        p._p.remove(r)

    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.line_spacing = 1.0
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.first_line_indent = Mm(0)

    half_points = str(int(size_pt * 2))  # 12.0 pt -> 24 half-points

    # Принудительно задаем rPr на уровне свойств абзаца pPr (Word берет кегль оттуда при обновлении полей)
    pPr = p._p.get_or_add_pPr()
    rPr_p = pPr.find(qn('w:rPr'))
    if rPr_p is None:
        rPr_p = OxmlElement('w:rPr')
        pPr.append(rPr_p)

    rFonts_p = rPr_p.find(qn('w:rFonts'))
    if rFonts_p is None:
        rFonts_p = OxmlElement('w:rFonts')
        rPr_p.insert(0, rFonts_p)
    rFonts_p.set(qn('w:ascii'), font_name)
    rFonts_p.set(qn('w:hAnsi'), font_name)
    rFonts_p.set(qn('w:cs'), font_name)
    rFonts_p.set(qn('w:eastAsia'), font_name)

    sz_p = rPr_p.find(qn('w:sz'))
    if sz_p is None:
        sz_p = OxmlElement('w:sz')
        rPr_p.append(sz_p)
    sz_p.set(qn('w:val'), half_points)

    szCs_p = rPr_p.find(qn('w:szCs'))
    if szCs_p is None:
        szCs_p = OxmlElement('w:szCs')
        rPr_p.append(szCs_p)
    szCs_p.set(qn('w:val'), half_points)

    # Добавляем само поле fldSimple с вложенным rPr
    fld_xml = (
        f'<w:fldSimple {nsdecls("w")} w:instr="PAGE">'
        f'  <w:r>'
        f'    <w:rPr>'
        f'      <w:rFonts w:ascii="{font_name}" w:hAnsi="{font_name}" w:cs="{font_name}" w:eastAsia="{font_name}"/>'
        f'      <w:sz w:val="{half_points}"/>'
        f'      <w:szCs w:val="{half_points}"/>'
        f'      <w:color w:val="000000"/>'
        f'    </w:rPr>'
        f'    <w:t>1</w:t>'
        f'  </w:r>'
        f'</w:fldSimple>'
    )
    p._p.append(parse_xml(fld_xml))


def suppress_hyphens(paragraph):
    """
    Запрещает автоматический перенос слов в абзаце (п. 6.1, 7.4.5 СТО для заголовков).
    """
    pPr = paragraph._p.get_or_add_pPr()
    if pPr.find(qn('w:suppressAutoHyphens')) is None:
        pPr.append(OxmlElement('w:suppressAutoHyphens'))


def add_right_tab_stop(paragraph, position_mm: float = cfg.CONTENT_WIDTH_MM):
    """
    Добавляет правый табулятор на позицию 170 мм для выравнивания номера формулы.
    """
    pPr = paragraph._p.get_or_add_pPr()
    tabs = pPr.find(qn('w:tabs'))
    if tabs is None:
        tabs = OxmlElement('w:tabs')
        pPr.append(tabs)

    pos_dxa = str(int(position_mm * 56.7))
    tab = OxmlElement('w:tab')
    tab.set(qn('w:val'), 'right')
    tab.set(qn('w:pos'), pos_dxa)
    tabs.append(tab)


def set_table_borders_and_styling(table):
    """
    Полное оформление таблицы по СТО 7.5.04–2019 (п. 7.6.6 и Рисунок 1):
    1. Рамка таблицы: замкнутый контур (слева, справа, сверху, снизу - одинарная линия 0.5 pt)
    2. Внутренние линии: вертикальные и горизонтальные разделители (0.5 pt)
    3. Двойная линия под шапкой (между строкой 0 и строкой 1): w:val="double" w:sz="6"
    4. Поля ячеек (отступы текста от границ)
    5. Повтор шапки (w:tblHeader) и запрет разрыва строк (w:cantSplit)
    """
    tblPr = table._tbl.tblPr

    # 1. Базовые границы таблицы (w:tblBorders) - полный замкнутый контур и сетка
    tblBorders = tblPr.find(qn('w:tblBorders'))
    if tblBorders is None:
        tblBorders = OxmlElement('w:tblBorders')
        tblPr.append(tblBorders)
    else:
        tblBorders.clear()

    for border_name in ['top', 'left', 'bottom', 'right', 'insideH', 'insideV']:
        border = OxmlElement(f'w:{border_name}')
        border.set(qn('w:val'), 'single')
        border.set(qn('w:sz'), '4')  # 0.5 pt
        border.set(qn('w:space'), '0')
        border.set(qn('w:color'), '000000')
        tblBorders.append(border)

    # 2. Отступы ячеек по умолчанию (w:tblCellMar)
    tblCellMar = tblPr.find(qn('w:tblCellMar'))
    if tblCellMar is None:
        tblCellMar = OxmlElement('w:tblCellMar')
        tblPr.append(tblCellMar)
    for m_name, dxa_val in [('top', '80'), ('bottom', '80'), ('left', '120'), ('right', '120')]:
        m_el = tblCellMar.find(qn(f'w:{m_name}'))
        if m_el is None:
            m_el = OxmlElement(f'w:{m_name}')
            tblCellMar.append(m_el)
        m_el.set(qn('w:w'), dxa_val)
        m_el.set(qn('w:type'), 'dxa')

    # 3. Настройка строк: w:cantSplit на всех, w:tblHeader на первой
    for idx, row in enumerate(table.rows):
        trPr = row._tr.get_or_add_trPr()
        if trPr.find(qn('w:cantSplit')) is None:
            trPr.append(OxmlElement('w:cantSplit'))
        if idx == 0 and trPr.find(qn('w:tblHeader')) is None:
            trPr.append(OxmlElement('w:tblHeader'))

    # 4. Двойная линия строго под первой строкой (шапкой) таблицы
    # В Word double (sz="6") естественным образом выигрывает конфликт у insideH (single, sz="4").
    # Шаг 5 с nil удален, чтобы не стирать линию и не создавать дыр в сетке!
    if len(table.rows) > 0:
        header_row = table.rows[0]
        for cell in header_row.cells:
            tcPr = cell._tc.get_or_add_tcPr()
            tcBorders = tcPr.find(qn('w:tcBorders'))
            if tcBorders is None:
                tcBorders = OxmlElement('w:tcBorders')
                tcPr.append(tcBorders)

            bottom = tcBorders.find(qn('w:bottom'))
            if bottom is None:
                bottom = OxmlElement('w:bottom')
                tcBorders.append(bottom)
            bottom.set(qn('w:val'), 'double')
            bottom.set(qn('w:sz'), '6')  # 0.75 pt двойная линия
            bottom.set(qn('w:space'), '0')
            bottom.set(qn('w:color'), '000000')


def set_table_width(table, width_mm: float = cfg.CONTENT_WIDTH_MM):
    """
    Растягивает таблицу на заданную ширину в мм (рабочая область текста: 170 мм).
    """
    tblPr = table._tbl.tblPr
    tblW = tblPr.find(qn('w:tblW'))
    if tblW is None:
        tblW = OxmlElement('w:tblW')
        tblPr.append(tblW)
    tblW.set(qn('w:w'), str(int(width_mm * 56.7)))
    tblW.set(qn('w:type'), 'dxa')


def remove_paragraph(paragraph):
    """
    Безопасно удаляет абзац из документа Word.
    """
    p = paragraph._element
    if p.getparent() is not None:
        p.getparent().remove(p)
    paragraph._p = paragraph._element = None


def has_omath(paragraph) -> bool:
    """Проверяет наличие формул OMML в абзаце."""
    return bool(paragraph._p.xpath('.//m:oMath | .//m:oMathPara'))


def has_drawing(paragraph) -> bool:
    """Проверяет наличие рисунков в абзаце."""
    return bool(paragraph._p.xpath('.//w:drawing | .//w:pict'))
