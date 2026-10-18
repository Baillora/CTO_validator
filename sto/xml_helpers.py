"""
Низкоуровневые утилиты OpenXML для python-docx.
1. Принудительная установка шрифтов для всех сценариев (w:ascii, w:hAnsi, w:cs, w:eastAsia)
2. Номер страницы внутри w:fldSimple с встроенным w:rPr на 12 pt
3. Запрет переносов в заголовках (w:suppressAutoHyphens)
4. Полная сетка таблицы (рамка + внутренние линии) и двойная линия под шапкой (п. 7.6.6)
5. Свойства таблиц w:cantSplit и w:tblHeader
6. Правый табулятор для нумерации формул
7. Безопасное удаление пустых абзацев
8. Безопасный вызов XPath (safe_xpath)
9. Очистка границ абзаца (w:pBdr) для исключения артефактных полос
10. Авто-обновление полей Word при открытии (<w:updateFields w:val="true"/>)
"""
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Mm, Pt, RGBColor

try:
    from . import config as cfg
except ImportError:
    from sto import config as cfg


def safe_xpath(element, query: str):
    """
    Безопасный вызов xpath: возвращает [], если element is None или при исключении.
    Поддерживает paragraph, run, table, cell, oxml element.
    """
    if element is None:
        return []
    raw_el = getattr(element, '_p', getattr(element, '_r', getattr(element, '_element', getattr(element, '_tbl', getattr(element, '_tc', element)))))
    if raw_el is None or not hasattr(raw_el, 'xpath'):
        return []
    try:
        return raw_el.xpath(query)
    except Exception:
        return []


RPR_ELEMENT_ORDER = [
    qn('w:rStyle'), qn('w:rFonts'), qn('w:b'), qn('w:bCs'), qn('w:i'), qn('w:iCs'),
    qn('w:caps'), qn('w:smallCaps'), qn('w:strike'), qn('w:dstrike'), qn('w:outline'),
    qn('w:shadow'), qn('w:emboss'), qn('w:imprint'), qn('w:noProof'), qn('w:snapToGrid'),
    qn('w:vanish'), qn('w:color'), qn('w:spacing'), qn('w:w'), qn('w:kern'),
    qn('w:position'), qn('w:sz'), qn('w:szCs'), qn('w:highlight'), qn('w:u'),
    qn('w:effect'), qn('w:bdr'), qn('w:shd'), qn('w:fitText'), qn('w:vertAlign'),
    qn('w:rtl'), qn('w:cs'), qn('w:em'), qn('w:lang'), qn('w:eastAsianLayout'),
    qn('w:specVanish'), qn('w:oMath'), qn('w:rPrChange')
]

PPR_ELEMENT_ORDER = [
    qn('w:pStyle'), qn('w:keepNext'), qn('w:keepLines'), qn('w:pageBreakBefore'),
    qn('w:framePr'), qn('w:widowControl'), qn('w:numPr'), qn('w:pBdr'), qn('w:shd'),
    qn('w:tabs'), qn('w:suppressAutoHyphens'), qn('w:kinsoku'), qn('w:wordWrap'),
    qn('w:spacing'), qn('w:ind'), qn('w:contextualSpacing'), qn('w:mirrorIndents'),
    qn('w:jc'), qn('w:outlineLvl'), qn('w:rPr'), qn('w:sectPr'), qn('w:pPrChange')
]

def sort_rpr_elements(rPr):
    """Сортирует дочерние элементы rPr строго по схеме OOXML (CT_RPr)."""
    if rPr is None or len(rPr) <= 1:
        return
    order_dict = {tag: i for i, tag in enumerate(RPR_ELEMENT_ORDER)}
    children = list(rPr)
    sorted_children = sorted(children, key=lambda el: order_dict.get(el.tag, 999))
    if sorted_children != children:
        for ch in children:
            rPr.remove(ch)
        for ch in sorted_children:
            rPr.append(ch)

def sort_ppr_elements(pPr):
    """Сортирует дочерние элементы pPr строго по схеме OOXML (CT_PPr)."""
    if pPr is None or len(pPr) <= 1:
        return
    order_dict = {tag: i for i, tag in enumerate(PPR_ELEMENT_ORDER)}
    children = list(pPr)
    sorted_children = sorted(children, key=lambda el: order_dict.get(el.tag, 999))
    if sorted_children != children:
        for ch in children:
            pPr.remove(ch)
        for ch in sorted_children:
            pPr.append(ch)


def set_run_fonts(run, font_name: str = cfg.PRIMARY_FONT, size_pt: float = cfg.FONT_SIZE_MAIN,
                  bold: bool = None, italic: bool = None, color_hex: str = '000000'):
    """
    Принудительно прописывает шрифт во все семейства WordprocessingML:
    ascii, hAnsi, cs (Complex Scripts / кириллица), eastAsia.
    Гарантирует 100% соблюдение последовательности элементов схемы OOXML (CT_RPr).
    """
    if run is None or getattr(run, '_r', None) is None:
        return

    try:
        rPr = run._r.get_or_add_rPr()

        # 1. Шрифты (rFonts)
        rFonts = rPr.find(qn('w:rFonts'))
        if rFonts is None:
            rFonts = OxmlElement('w:rFonts')
            rPr.append(rFonts)
        rFonts.set(qn('w:ascii'), font_name)
        rFonts.set(qn('w:hAnsi'), font_name)
        rFonts.set(qn('w:cs'), font_name)
        rFonts.set(qn('w:eastAsia'), font_name)

        # 2. Полужирный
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

        # 3. Курсив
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

        # 4. Цвет шрифта (w:color идет ДО w:sz по схеме OOXML)
        if color_hex:
            color = rPr.find(qn('w:color'))
            if color is None:
                color = OxmlElement('w:color')
                rPr.append(color)
            color.set(qn('w:val'), color_hex)

        # 5. Размер кегля в полупунктах (w:sz, w:szCs идут ПОСЛЕ w:color)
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

        # Финальная сортировка элементов rPr по схеме
        sort_rpr_elements(rPr)
    except Exception:
        pass


def clear_paragraph_borders(paragraph):
    """
    Удаляет w:pBdr из w:pPr абзаца, предотвращая артефакт в виде горизонтальной полосы (п. 1.3).
    """
    if paragraph is None:
        return
    p_elm = getattr(paragraph, '_p', getattr(paragraph, '_element', None))
    if p_elm is None:
        return
    try:
        pPr = p_elm.find(qn('w:pPr'))
        if pPr is not None:
            pBdr = pPr.find(qn('w:pBdr'))
            if pBdr is not None:
                pPr.remove(pBdr)
    except Exception:
        pass


def clear_style_borders(style):
    """Удаляет границы из свойств стиля."""
    if style is None:
        return
    s_elm = getattr(style, '_element', None)
    if s_elm is None:
        return
    try:
        pPr = s_elm.find(qn('w:pPr'))
        if pPr is not None:
            pBdr = pPr.find(qn('w:pBdr'))
            if pBdr is not None:
                pPr.remove(pBdr)
    except Exception:
        pass


def set_style_outline_level(style, level: int):
    """
    Задает уровень структуры (w:outlineLvl) для стиля (0 для Heading 1, 1 для Heading 2, 2 для Heading 3),
    чтобы в Word корректно работала панель навигации и сборка оглавления (TOC).
    """
    if style is None or getattr(style, '_element', None) is None:
        return
    try:
        pPr = style._element.get_or_add_pPr()
        outline = pPr.find(qn('w:outlineLvl'))
        if outline is None:
            outline = OxmlElement('w:outlineLvl')
            pPr.append(outline)
        outline.set(qn('w:val'), str(level))
    except Exception:
        pass


def enable_update_fields_on_open(doc):
    """
    Включает <w:updateFields w:val="true"/> в settings.xml, чтобы Word/LibreOffice
    автоматически обновляли TOC и поля при открытии документа даже без COM (п. 3.4).
    """
    try:
        settings_elm = doc.settings.element
        update_fields = settings_elm.find(qn('w:updateFields'))
        if update_fields is None:
            update_fields = OxmlElement('w:updateFields')
            settings_elm.append(update_fields)
        update_fields.set(qn('w:val'), 'true')
    except Exception:
        pass


def clear_footer(footer):
    """
    Полностью очищает колонтитул от старых номеров, блоков <w:sdt>, лишних абзацев и таблиц,
    оставляя ровно один пустой абзац w:p с его свойствами w:pPr.
    """
    if footer is None or getattr(footer, '_element', None) is None:
        return
    f_elm = footer._element

    # 1. Обеспечиваем наличие ровно одного абзаца w:p в колонтитуле
    p_elms = f_elm.findall(qn('w:p'))
    if p_elms:
        p_elm = p_elms[0]
    else:
        p_elm = OxmlElement('w:p')
        f_elm.append(p_elm)

    # Удаляем из f_elm ВСЕ элементы, кроме первого p_elm (лишние w:p, w:sdt, w:tbl и т.д.)
    for child in list(f_elm):
        if child is not p_elm:
            f_elm.remove(child)

    # 2. Внутри p_elm сохраняем только w:pPr, удаляя ВСЕ остальные дочерние элементы
    pPr = p_elm.find(qn('w:pPr'))
    for child in list(p_elm):
        if child is not pPr:
            p_elm.remove(child)

    p = footer.paragraphs[0]
    p.text = ""
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.line_spacing = 1.0
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.first_line_indent = Mm(0)


def add_page_number_to_footer(footer, font_name: str = cfg.PRIMARY_FONT, size_pt: float = cfg.FONT_SIZE_FOOTER):
    """
    Добавляет динамический номер страницы (PAGE) в нижний колонтитул
    строго шрифтом 12 pt с гарантией сохранения размера при пересчете полей Word
    и полной очисткой от старых номеров, sdt-блоков и дублирующих абзацев.
    """
    clear_footer(footer)
    p = footer.paragraphs[0]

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


def strip_leading_tabs_and_spaces(paragraph):
    """
    Удаляет ручные табуляции (\t, <w:tab/>) и паразитные ведущие пробелы в начале абзаца,
    предотвращая суммирование с абзацным отступом first_line_indent.
    Защищает формулы OMML (m:oMath) и не удаляет разделительный табулятор номера формулы.
    """
    if paragraph is None:
        return
    p_elm = getattr(paragraph, '_p', getattr(paragraph, '_element', None))
    if p_elm is None:
        return

    try:
        # Проверяем, не начинается ли абзац с математического блока (OMML)
        first_content = None
        for child in p_elm:
            if not child.tag.endswith('pPr'):
                first_content = child
                break

        if first_content is not None and ('oMath' in first_content.tag):
            return

        # 1. Удаляем ведущие элементы <w:tab/> непосредственно в w:p
        for child in list(p_elm):
            if child.tag.endswith('pPr'):
                continue
            if child.tag.endswith('tab'):
                p_elm.remove(child)
            elif child.tag.endswith('r'):
                # Внутри первого run удаляем <w:tab/> если они предшествуют тексту
                for t_child in list(child):
                    if t_child.tag.endswith('tab'):
                        child.remove(t_child)
                t_nodes = child.findall(qn('w:t'))
                r_text = "".join(t.text or "" for t in t_nodes)
                if not r_text.strip() and not child.findall(qn('w:drawing')) and not child.findall(qn('w:pict')):
                    # Пустой run после удаления tab
                    p_elm.remove(child)
                    continue
                else:
                    for t in t_nodes:
                        if t.text:
                            t.text = t.text.lstrip('\t ')
                    break
            else:
                break

        # 2. Очищаем leading \t и пробелы в runs объекта docx
        for r in paragraph.runs:
            if not r.text:
                continue
            # Защита: если run следует за блоком формулы oMath, не трогаем табулятор
            prev = r._r.getprevious()
            if prev is not None and ('oMath' in prev.tag or 'oMathPara' in prev.tag):
                break
            cleaned = r.text.lstrip('\t ')
            if cleaned != r.text:
                r.text = cleaned
            if r.text.strip():
                break
    except Exception:
        pass


def suppress_hyphens(paragraph):
    """
    Запрещает автоматический перенос слов в абзаце (п. 6.1, 7.4.5 СТО для заголовков).
    Соблюдает порядок элементов схемы OOXML (CT_PPr).
    """
    if paragraph is None or getattr(paragraph, '_p', None) is None:
        return
    pPr = paragraph._p.get_or_add_pPr()
    if pPr.find(qn('w:suppressAutoHyphens')) is None:
        pPr.append(OxmlElement('w:suppressAutoHyphens'))
    sort_ppr_elements(pPr)


def add_right_tab_stop(paragraph, position_mm: float = cfg.CONTENT_WIDTH_MM):
    """
    Добавляет правый табулятор на позицию 170 мм для выравнивания номера формулы.
    Строго соблюдает последовательность элементов схемы OOXML (CT_PPr: w:tabs идет перед w:spacing и w:jc).
    """
    if paragraph is None or getattr(paragraph, '_p', None) is None:
        return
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
    sort_ppr_elements(pPr)


def set_table_borders_and_styling(table):
    """
    Полное оформление таблицы по СТО 7.5.04–2019 (п. 7.6.6 и Рисунок 1):
    1. Рамка таблицы: замкнутый контур (слева, справа, сверху, снизу - одинарная линия 0.5 pt)
    2. Внутренние линии: вертикальные и горизонтальные разделители (0.5 pt)
    3. Двойная линия под шапкой (только если строк > 1): w:val="double" w:sz="6"
    4. Поля ячеек (отступы текста от границ)
    5. Повтор шапки (w:tblHeader) и запрет разрыва строк (w:cantSplit)
    """
    if table is None or getattr(table, '_tbl', None) is None:
        return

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

    # 4. Двойная линия строго под первой строкой (шапкой) таблицы ТОЛЬКО если в таблице > 1 строки!
    if len(table.rows) > 1:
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
    if table is None or getattr(table, '_tbl', None) is None:
        return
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
    НИ В КОЕМ СЛУЧАЕ не удаляет абзац, если в нем содержится w:sectPr (разрыв секции)
    или элементы полей Word (w:fldSimple, w:fldChar, w:instrText).
    """
    if paragraph is None:
        return
    p = getattr(paragraph, '_element', None)
    if p is None or p.getparent() is None:
        return
    # Защита разрыва секции: удаление абзаца уничтожит секцию и альбомную/A3 ориентацию
    if safe_xpath(p, './/w:sectPr'):
        return
    # Защита полей Word (TOC, автооглавление, PAGE и т.д.)
    if safe_xpath(p, './/w:fldSimple | .//w:fldChar | .//w:instrText'):
        return
    p.getparent().remove(p)
    paragraph._p = paragraph._element = None


def has_omath(paragraph) -> bool:
    """Проверяет наличие формул OMML в абзаце."""
    return bool(safe_xpath(paragraph, './/m:oMath | .//m:oMathPara'))


def has_drawing(paragraph) -> bool:
    """Проверяет наличие рисунков в абзаце."""
    return bool(safe_xpath(paragraph, './/w:drawing | .//w:pict'))
