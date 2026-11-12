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
from sto.colors import debug, debug_exception
import copy
from typing import List, Any, Tuple
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Mm, Pt, RGBColor

try:
    from . import config as cfg
except ImportError:
    debug_exception()
    from sto import config as cfg


def effective_run_fonts(run):
    """Действующие семейства шрифтов: прямое оформление, стили и тема Word."""
    part = run.part.package.main_document_part
    def properties():
        yield run._r.rPr
        for style in (run.style, run._parent.style):
            seen = set()
            while style is not None and style.style_id not in seen:
                seen.add(style.style_id)
                yield style.element.find(qn('w:rPr'))
                style = style.base_style
        yield part.styles.element.find('./' + qn('w:docDefaults') + '/' +
                                       qn('w:rPrDefault') + '/' + qn('w:rPr'))
    theme_fonts = None

    def themed(value, script):
        nonlocal theme_fonts
        if theme_fonts is None:
            theme_part = next((rel.target_part for rel in part.rels.values()
                               if not rel.is_external and rel.reltype.endswith('/theme')), None)
            blob = theme_part.blob if theme_part is not None else b''
            cached = getattr(part, '_sto_theme_fonts', None)
            if cached is not None and cached[0] == blob:
                theme_fonts = cached[1]
            else:
                theme_fonts = {}
                if blob:
                    root = parse_xml(blob)
                    for family in ('major', 'minor'):
                        for slot in ('latin', 'ea', 'cs'):
                            node = root.find('.//' + qn('a:' + family + 'Font') + '/' + qn('a:' + slot))
                            theme_fonts[family, slot] = node.get('typeface') if node is not None else None
                part._sto_theme_fonts = (blob, theme_fonts)
        family = 'major' if value.startswith('major') else 'minor'
        return theme_fonts.get((family, 'latin' if script in ('ascii', 'hAnsi') else 'cs'))

    result = {}
    for props in properties():
        fonts = props.find(qn('w:rFonts')) if props is not None else None
        if fonts is None:
            continue
        for script, theme in (('ascii', 'asciiTheme'), ('hAnsi', 'hAnsiTheme'), ('cs', 'cstheme')):
            if script in result:
                continue
            theme_value = fonts.get(qn('w:' + theme))
            if script == 'cs':
                theme_value = theme_value or fonts.get(qn('w:csTheme'))
            if theme_value:
                result[script] = themed(theme_value, script)
            elif fonts.get(qn('w:' + script)):
                result[script] = fonts.get(qn('w:' + script))
        if len(result) == 3:
            break
    return result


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
        debug_exception()
        try:
            from docx.oxml.ns import nsmap
            return raw_el.xpath(query, namespaces=nsmap)
        except Exception:
            debug_exception()
            return []


RPR_ELEMENT_ORDER = [
    qn('w:rStyle'), qn('w:rFonts'), qn('w:b'), qn('w:bCs'), qn('w:i'), qn('w:iCs'),
    qn('w:caps'), qn('w:smallCaps'), qn('w:strike'), qn('w:dstrike'), qn('w:outline'),
    qn('w:shadow'), qn('w:emboss'), qn('w:imprint'), qn('w:noProof'), qn('w:snapToGrid'),
    qn('w:vanish'), qn('w:webHidden'), qn('w:color'), qn('w:spacing'), qn('w:w'),
    qn('w:kern'), qn('w:position'), qn('w:sz'), qn('w:szCs'), qn('w:highlight'),
    qn('w:u'), qn('w:effect'), qn('w:bdr'), qn('w:shd'), qn('w:fitText'),
    qn('w:vertAlign'), qn('w:rtl'), qn('w:cs'), qn('w:em'), qn('w:lang'),
    qn('w:eastAsianLayout'), qn('w:specVanish'), qn('w:oMath'), qn('w:rPrChange')
]

PPR_ELEMENT_ORDER = [
    qn('w:pStyle'), qn('w:keepNext'), qn('w:keepLines'), qn('w:pageBreakBefore'),
    qn('w:framePr'), qn('w:widowControl'), qn('w:numPr'), qn('w:suppressLineNumbers'),
    qn('w:pBdr'), qn('w:shd'), qn('w:tabs'), qn('w:suppressAutoHyphens'),
    qn('w:kinsoku'), qn('w:wordWrap'), qn('w:overflowPunct'), qn('w:topLinePunct'),
    qn('w:autoSpaceDE'), qn('w:autoSpaceDN'), qn('w:bidi'), qn('w:adjustRightInd'),
    qn('w:snapToGrid'), qn('w:spacing'), qn('w:ind'), qn('w:contextualSpacing'),
    qn('w:mirrorIndents'), qn('w:suppressOverlap'), qn('w:jc'), qn('w:textDirection'),
    qn('w:textAlignment'), qn('w:textboxTightWrap'), qn('w:outlineLvl'), qn('w:divId'),
    qn('w:cnfStyle'), qn('w:rPr'), qn('w:sectPr'), qn('w:pPrChange')
]

def sort_rpr_elements(rPr):
    """Сортирует дочерние элементы rPr строго по схеме OOXML (CT_RPr)."""
    if rPr is None or len(rPr) <= 1:
        return
    order_dict = {tag: i for i, tag in enumerate(RPR_ELEMENT_ORDER)}
    children = list(rPr)
    sorted_children = sorted(
        enumerate(children),
        key=lambda pair: order_dict.get(pair[1].tag, 500 + pair[0])
    )
    sorted_elms = [pair[1] for pair in sorted_children]
    if sorted_elms != children:
        for ch in children:
            rPr.remove(ch)
        for ch in sorted_elms:
            rPr.append(ch)

def sort_ppr_elements(pPr):
    """Сортирует дочерние элементы pPr строго по схеме OOXML (CT_PPr)."""
    if pPr is None or len(pPr) <= 1:
        return
    order_dict = {tag: i for i, tag in enumerate(PPR_ELEMENT_ORDER)}
    children = list(pPr)
    sorted_children = sorted(
        enumerate(children),
        key=lambda pair: order_dict.get(pair[1].tag, 500 + pair[0])
    )
    sorted_elms = [pair[1] for pair in sorted_children]
    if sorted_elms != children:
        for ch in children:
            pPr.remove(ch)
        for ch in sorted_elms:
            pPr.append(ch)


def set_paragraph_text_preserve_bookmarks(p, new_text: str):
    """Правит текст, сохраняя XML-контейнеры и диапазоны Word."""
    from .safe_text import replace_text
    return replace_text(p, new_text)


def set_run_fonts(run, font_name: str = cfg.PRIMARY_FONT, size_pt: float = cfg.FONT_SIZE_MAIN,
                  bold: bool = None, italic: bool = None, color_hex: str = '000000',
                  all_caps: bool = None):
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
        for attribute in ('asciiTheme', 'hAnsiTheme', 'eastAsiaTheme', 'cstheme', 'csTheme'):
            rFonts.attrib.pop(qn('w:' + attribute), None)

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
        if size_pt is not None:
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

        # 6. Прописные буквы (w:caps) по п. 6.4.1 СТО
        if all_caps is not None:
            caps = rPr.find(qn('w:caps'))
            if all_caps:
                if caps is None:
                    caps = OxmlElement('w:caps')
                    rPr.append(caps)
            else:
                if caps is not None:
                    rPr.remove(caps)

        # Финальная сортировка элементов rPr по схеме
        sort_rpr_elements(rPr)
    except Exception:
        debug_exception()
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
        debug_exception()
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
        debug_exception()
        pass


def set_style_outline_level(style, level: int = None):
    """
    Задает уровень структуры (w:outlineLvl) для стиля (0 для Heading 1, 1 для Heading 2, 2 для Heading 3),
    чтобы в Word корректно работала панель навигации и сборка оглавления (TOC).
    Если level is None, удаляет w:outlineLvl из стиля (например, для Heading 4 по п. 7.4.11 СТО).
    """
    if style is None or getattr(style, '_element', None) is None:
        return
    try:
        pPr = style._element.get_or_add_pPr()
        outline = pPr.find(qn('w:outlineLvl'))
        if level is None:
            if outline is not None:
                pPr.remove(outline)
            return
        if outline is None:
            outline = OxmlElement('w:outlineLvl')
            pPr.append(outline)
        outline.set(qn('w:val'), str(level))
        sort_ppr_elements(pPr)
    except Exception:
        debug_exception()
        pass


def enable_update_fields_on_open(doc):
    """
    Удаляет <w:updateFields/> из settings.xml (если был добавлен ранее),
    чтобы MS Word не показывал назойливое модальное окно при каждом открытии файла.
    Все поля обновляются через Word COM.
    """
    try:
        settings_elm = doc.settings.element
        update_fields = settings_elm.find(qn('w:updateFields'))
        if update_fields is not None:
            settings_elm.remove(update_fields)
    except Exception:
        debug_exception()
        pass


def clear_footer(footer):
    """
    Полностью очищает колонтитул от старых номеров, блоков <w:sdt>, лишних абзацев и таблиц,
    оставляя ровно один абзац номера страницы без старых отступов и рамок.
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

    # 2. Старый pPr может содержать смещение, текстовую рамку или нумерацию.
    for child in list(p_elm):
        p_elm.remove(child)

    p = footer.paragraphs[0]
    try:
        p.style = 'Footer'
        # Рамка из исходного Footer или его родительского стиля также смещает
        # PAGE. Канонический стиль номера не наследует плавающее размещение.
        p.style.base_style = None
        style_props = p.style.element.find(qn('w:pPr'))
        if style_props is not None:
            for frame in list(style_props.findall(qn('w:framePr'))):
                style_props.remove(frame)
    except KeyError:
        pass
    p.text = ""
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.line_spacing = 1.0
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.first_line_indent = Mm(0)
    p.paragraph_format.left_indent = Mm(0)
    p.paragraph_format.right_indent = Mm(0)
    props = p._p.get_or_add_pPr()
    ind = props.find(qn('w:ind'))
    # Прямые нули отменяют также смещения, унаследованные от стиля.
    for name in ('leftChars', 'rightChars', 'firstLineChars', 'hangingChars', 'start', 'end', 'startChars', 'endChars'):
        ind.set(qn('w:' + name), '0')
    props.get_or_add_numPr().get_or_add_numId().val = 0
    sort_ppr_elements(props)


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
    sort_rpr_elements(rPr_p)
    sort_ppr_elements(pPr)

    # Добавляем само поле fldSimple с вложенным rPr (по схеме CT_RPr: color идет до sz/szCs)
    fld_xml = (
        f'<w:fldSimple {nsdecls("w")} w:instr="PAGE">'
        f'  <w:r>'
        f'    <w:rPr>'
        f'      <w:rFonts w:ascii="{font_name}" w:hAnsi="{font_name}" w:cs="{font_name}" w:eastAsia="{font_name}"/>'
        f'      <w:color w:val="000000"/>'
        f'      <w:sz w:val="{half_points}"/>'
        f'      <w:szCs w:val="{half_points}"/>'
        f'    </w:rPr>'
        f'    <w:t>1</w:t>'
        f'  </w:r>'
        f'</w:fldSimple>'
    )
    p._p.append(parse_xml(fld_xml))


def strip_leading_tabs_and_spaces(paragraph):
    """
    Удаляет только ведущие ручные табуляции (<w:tab/>) и ведущие пробелы в начале абзаца,
    до первого осмысленного символа текста.
    Бережно сохраняет табуляции внутри текста (например 'Автор:\tИванов'), поля (TOC, REF, fldChar, instrText)
    и формулы OMML (m:oMath).
    """
    if paragraph is None:
        return
    p_elm = getattr(paragraph, '_p', getattr(paragraph, '_element', None))
    if p_elm is None:
        return

    try:
        # Проверяем, не начинается ли абзац с математического блока (OMML) или поля
        first_content = None
        for child in p_elm:
            if not child.tag.endswith('pPr'):
                first_content = child
                break

        if first_content is not None and ('oMath' in first_content.tag or first_content.tag.endswith('fldSimple')):
            return

        # 1. Удаляем ведущие <w:tab/> непосредственно под w:p (до первого run)
        for child in list(p_elm):
            if child.tag.endswith('pPr'):
                continue
            if child.tag.endswith('tab'):
                p_elm.remove(child)
            elif child.tag.endswith('r'):
                break
            else:
                return

        # 2. Обходим runs в начале абзаца
        for r in p_elm.findall(qn('w:r')):
            # Если run содержит поля или формулы/рисунки в начале абзаца - не трогаем!
            if (r.find(qn('w:fldChar')) is not None or 
                r.find(qn('w:instrText')) is not None or 
                r.find(qn('w:drawing')) is not None or 
                r.find(qn('w:pict')) is not None or 
                'oMath' in str(r.tag)):
                return

            for ch in list(r):
                if ch.tag == qn('w:tab'):
                    r.remove(ch)  # только ведущие, до первого текста
                elif ch.tag == qn('w:t'):
                    ch.text = (ch.text or '').lstrip(' \t')
                    if ch.text:
                        return  # первый реальный текст найден - прекращаем обработку
    except Exception:
        debug_exception()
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


def add_right_tab_stop(paragraph, position_mm: float = cfg.CONTENT_WIDTH_MM, leader=None):
    """
    Добавляет правый табулятор на заданную рабочую ширину секции.
    Строго соблюдает последовательность элементов схемы OOXML (CT_PPr: w:tabs идет перед w:spacing и w:jc).
    """
    if paragraph is None or getattr(paragraph, '_p', None) is None:
        return
    pPr = paragraph._p.get_or_add_pPr()
    tabs = pPr.find(qn('w:tabs'))
    if tabs is None:
        tabs = OxmlElement('w:tabs')
        pPr.append(tabs)
    else:
        for child in list(tabs):
            tabs.remove(child)

    pos_dxa = str(Mm(position_mm).twips)
    tab = OxmlElement('w:tab')
    if leader is not None:
        tab.set(qn('w:leader'), leader)
    tab.set(qn('w:val'), 'right')
    tab.set(qn('w:pos'), pos_dxa)
    tabs.append(tab)
    sort_ppr_elements(pPr)


def detect_header_row_count(table) -> int:
    """
    Определяет число явно отмеченных строк шапки или распознаёт 1–2 строки.
    Двухэтажная шапка (2 строки) определяется наличием:
    - w:tblHeader на 2-й строке
    - объединенных ячеек по вертикали (w:vMerge continuation в строке 1),
      связанных с наличием w:vMerge="restart" или w:gridSpan в строке 0
    - объединенных колонок (w:gridSpan > 1) в строке 0 при высоте таблицы >= 3 строк
    """
    if table is None or len(table.rows) < 2:
        return 1

    # Явная непрерывная шапка Word может иметь любое число строк.
    explicit = 0
    for row in table.rows:
        flag = row._tr.get_or_add_trPr().find(qn('w:tblHeader'))
        if flag is None or flag.get(qn('w:val')) in ('0', 'false', 'off'):
            break
        explicit += 1
    if explicit > 1:
        return explicit

    # Совместимость с документами, где отмечена только вторая строка.
    trPr1 = table.rows[1]._tr.get_or_add_trPr()
    header_flag = trPr1.find(qn('w:tblHeader'))
    if header_flag is not None and header_flag.get(qn('w:val')) not in ('0', 'false', 'off'):
        return 2

    # 2. Проверяем наличие двухэтажной шапки при высоте таблицы >= 3 строк
    if len(table.rows) >= 3:
        # а) Если python-docx уже связал ячейки строки 0 и 1 (строка 1 ссылается на cell из строки 0)
        if any(c0._tc is c1._tc for c0, c1 in zip(table.rows[0].cells, table.rows[1].cells)):
            return 2

        # б) Проверяем наличие gridSpan или vMerge в строке 0
        row0_has_vmerge_restart = False
        row0_has_gridspan = False
        for cell in table.rows[0].cells:
            tcPr = cell._tc.get_or_add_tcPr()
            vm = tcPr.find(qn('w:vMerge'))
            if vm is not None:
                val = vm.get(qn('w:val'))
                if val in (None, 'restart'):
                    row0_has_vmerge_restart = True
            gs = tcPr.find(qn('w:gridSpan'))
            if gs is not None:
                val = gs.get(qn('w:val'))
                try:
                    if int(val) > 1:
                        row0_has_gridspan = True
                except (ValueError, TypeError):
                    debug_exception()
                    row0_has_gridspan = True

        # в) Проверяем реальные XML элементы ячеек строки 1 (_tr.findall('w:tc'))
        row1_has_vmerge_continue = False
        for tc in table.rows[1]._tr.findall(qn('w:tc')):
            tcPr = tc.find(qn('w:tcPr'))
            if tcPr is not None:
                vm = tcPr.find(qn('w:vMerge'))
                if vm is not None:
                    val = vm.get(qn('w:val'))
                    # val == 'restart' — это начало объединения данных (строка 1 -> 2), НЕ продолжение шапки!
                    if val in (None, 'continue'):
                        row1_has_vmerge_continue = True

        if row1_has_vmerge_continue and (row0_has_vmerge_restart or row0_has_gridspan):
            return 2
        if row0_has_gridspan and row0_has_vmerge_restart:
            return 2
        if row0_has_gridspan:
            unique_tcs_0 = len(set(c._tc for c in table.rows[0].cells))
            unique_tcs_1 = len(set(c._tc for c in table.rows[1].cells))
            if unique_tcs_1 > unique_tcs_0:
                return 2

    return 1


def set_table_borders_and_styling(table, header_rows_count: int = None):
    """
    Полное оформление таблицы по СТО 7.5.04–2019 (п. 7.6.6 и Рисунок 1):
    1. Рамка таблицы: замкнутый контур (слева, справа, сверху, снизу - одинарная линия 0.5 pt)
    2. Внутренние линии: вертикальные и горизонтальные разделители (0.5 pt)
    3. Двойная линия под шапкой (только если строк > header_rows_count): w:val="double" w:sz="6"
    4. Поля ячеек (отступы текста от границ)
    5. Повтор шапки (w:tblHeader) и запрет разрыва строк (w:cantSplit)
    """
    if table is None or getattr(table, '_tbl', None) is None:
        return

    if header_rows_count is None:
        header_rows_count = detect_header_row_count(table)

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

    # 3. Настройка строк: w:cantSplit на всех, w:tblHeader на строках шапки
    for idx, row in enumerate(table.rows):
        trPr = row._tr.get_or_add_trPr()
        if trPr.find(qn('w:cantSplit')) is None:
            trPr.append(OxmlElement('w:cantSplit'))
        if idx < header_rows_count:
            if trPr.find(qn('w:tblHeader')) is None:
                trPr.append(OxmlElement('w:tblHeader'))
        else:
            tbl_hdr = trPr.find(qn('w:tblHeader'))
            if tbl_hdr is not None:
                trPr.remove(tbl_hdr)

        # Повтор шапки и cantSplit не связывают её с первой строкой данных.
        # Цепочка keepNext заканчивается на строке данных, а не на конце таблицы.
        for cell in row.cells:
            for paragraph in cell.paragraphs:
                paragraph.paragraph_format.keep_with_next = idx < header_rows_count and idx < len(table.rows) - 1
                paragraph.paragraph_format.keep_together = True

        # Очищаем индивидуальные границы ячеек во всех строках таблицы
        for cell in row.cells:
            tcPr = cell._tc.find(qn('w:tcPr'))
            if tcPr is not None:
                tcBorders = tcPr.find(qn('w:tcBorders'))
                if tcBorders is not None:
                    tcPr.remove(tcBorders)

    # Удаления прямых диагоналей недостаточно: они могут быть в условном
    # стиле firstRow. Явное nil отключает наследование. Обрабатываем каждую
    # ячейку после очистки всех строк, в том числе при вертикальном объединении.
    header_cells = {cell._tc for row in table.rows[:header_rows_count] for cell in row.cells}
    for cell_node in header_cells:
        tcPr = cell_node.get_or_add_tcPr()
        tcBorders = OxmlElement('w:tcBorders')
        for side in ('tl2br', 'tr2bl'):
            diagonal = OxmlElement('w:' + side)
            diagonal.set(qn('w:val'), 'nil')
            tcBorders.append(diagonal)
        tcPr.append(tcBorders)

    # 4. Двойная линия строго под последней строкой шапки ТОЛЬКО если в таблице > header_rows_count строк!
    if len(table.rows) > header_rows_count:
        last_header_row = table.rows[header_rows_count - 1]
        for cell in last_header_row.cells:
            tcPr = cell._tc.get_or_add_tcPr()
            tcBorders = tcPr.find(qn('w:tcBorders'))
            if tcBorders is None:
                tcBorders = OxmlElement('w:tcBorders')
                tcPr.append(tcBorders)

            bottom = tcBorders.find(qn('w:bottom'))
            if bottom is None:
                bottom = OxmlElement('w:bottom')
                tcBorders.insert(0, bottom)
            bottom.set(qn('w:val'), 'double')
            bottom.set(qn('w:sz'), '6')  # 0.75 pt двойная линия
            bottom.set(qn('w:space'), '0')
            bottom.set(qn('w:color'), '000000')


def set_table_width(table, width_mm: float = cfg.CONTENT_WIDTH_MM):
    """
    Устанавливает согласованную ширину таблицы, сетки и ячеек, сохраняя пропорции.
    """
    if table is None or getattr(table, '_tbl', None) is None:
        return
    tblPr = table._tbl.tblPr
    tblW = tblPr.find(qn('w:tblW'))
    if tblW is None:
        tblW = OxmlElement('w:tblW')
        tblPr.append(tblW)
    total = Mm(width_mm).twips
    tblW.set(qn('w:w'), str(total))
    tblW.set(qn('w:type'), 'dxa')
    table.autofit = False
    grid = table._tbl.find(qn('w:tblGrid'))
    columns = list(grid) if grid is not None else []
    if not columns:
        return
    old = [max(int(col.get(qn('w:w'), '1')), 1) for col in columns]
    widths = [round(total * width / sum(old)) for width in old]
    widths[-1] += total - sum(widths)
    for col, width in zip(columns, widths):
        col.set(qn('w:w'), str(width))
    for row in table._tbl.findall(qn('w:tr')):
        before = row.find('./' + qn('w:trPr') + '/' + qn('w:gridBefore'))
        offset = int(before.get(qn('w:val'), '0')) if before is not None else 0
        for cell in row.findall(qn('w:tc')):
            props = cell.get_or_add_tcPr()
            span = props.find(qn('w:gridSpan'))
            count = int(span.get(qn('w:val'), '1')) if span is not None else 1
            cell_width = props.find(qn('w:tcW'))
            if cell_width is None:
                cell_width = OxmlElement('w:tcW')
                props.insert(0, cell_width)
            cell_width.set(qn('w:w'), str(sum(widths[offset:offset + count])))
            cell_width.set(qn('w:type'), 'dxa')
            offset += count


def has_significant_content(paragraph):
    """Нетекстовые данные и авторские разрывы, которые нельзя считать пустотой."""
    return bool(safe_xpath(paragraph,
        './/w:sectPr | .//w:object | .//w:sdt | .//w:drawing | .//w:pict | '
        './/m:oMath | .//m:oMathPara | .//w:fldSimple | .//w:fldChar | .//w:instrText | '
        './/w:footnoteReference | .//w:endnoteReference | .//w:footnoteRef | .//w:endnoteRef | '
        './/w:bookmarkStart | .//w:bookmarkEnd | .//w:commentReference | '
        './/w:commentRangeStart | .//w:commentRangeEnd | .//w:permStart | .//w:permEnd | '
        './/w:ins | .//w:del | .//w:moveFrom | .//w:moveTo | .//w:sym | .//w:altChunk | '
        './/w:br[@w:type="page" or @w:type="column"] | '
        './w:pPr/w:pageBreakBefore[not(@w:val="0" or @w:val="false" or @w:val="off")]'))


def remove_paragraph(paragraph):
    """
    Безопасно удаляет абзац из документа Word.
    Не удаляет абзац с объектами, полями, диапазонами Word или разрывами.
    """
    if paragraph is None:
        return
    p = getattr(paragraph, '_element', None)
    if p is None or p.getparent() is None:
        return
    if has_significant_content(p):
        return
    p.getparent().remove(p)
    paragraph._p = paragraph._element = None


def has_omath(paragraph) -> bool:
    """Проверяет наличие формул OMML в абзаце."""
    return bool(safe_xpath(paragraph, './/m:oMath | .//m:oMathPara'))


def has_drawing(paragraph) -> bool:
    """Проверяет наличие рисунков в абзаце."""
    return bool(safe_xpath(paragraph, './/w:drawing | .//w:pict'))


def normalize_numbering_bullet_markers(doc):
    """
    Приводит маркированные списки в word/numbering.xml к требованиям п. 7.4.12 СТО:
    - Маркированные списки (bullet): каноническое короткое тире '–' гарнитурой Liberation Serif.
    - Разделитель после маркера - строго пробел вместо табуляции (suff="space").
    - Категорически не меняет numFmt и lvlText у существующих цифровых и многоуровневых списков (decimal).
    """
    try:
        num_part = getattr(doc.part, 'numbering_part', None)
        if num_part is None:
            return
        num_elm = getattr(num_part, 'element', None)
        if num_elm is None:
            return
        for lvl in num_elm.findall('.//' + qn('w:lvl')):
            num_fmt = lvl.find(qn('w:numFmt'))
            num_fmt_val = num_fmt.get(qn('w:val')) if num_fmt is not None else None

            # Маркированные списки (bullet): короткое тире '–' и гарнитура PRIMARY_FONT
            if num_fmt_val == 'bullet':
                lvl_text = lvl.find(qn('w:lvlText'))
                if lvl_text is not None:
                    lvl_text.set(qn('w:val'), '–')

                rPr = lvl.find(qn('w:rPr'))
                if rPr is None:
                    rPr = OxmlElement('w:rPr')
                    lvl.append(rPr)
                rFonts = rPr.find(qn('w:rFonts'))
                if rFonts is None:
                    rFonts = OxmlElement('w:rFonts')
                    rPr.append(rFonts)
                rFonts.set(qn('w:ascii'), cfg.PRIMARY_FONT)
                rFonts.set(qn('w:hAnsi'), cfg.PRIMARY_FONT)
                rFonts.set(qn('w:cs'), cfg.PRIMARY_FONT)
                sort_rpr_elements(rPr)

            # Разделитель после маркера или номера - строго пробел вместо табуляции (п. 7.4.12 СТО)
            suff = lvl.find(qn('w:suff'))
            if suff is None:
                suff = OxmlElement('w:suff')
                lvl.append(suff)
            suff.set(qn('w:val'), 'space')

            # Для уровней ilvl="0" задаем канонический отступ: left=0, firstLine=709 (1.25 см)
            ilvl_val = lvl.get(qn('w:ilvl'))
            if ilvl_val in ('0', None):
                pPr = lvl.find(qn('w:pPr'))
                if pPr is None:
                    pPr = OxmlElement('w:pPr')
                    lvl.append(pPr)
                ind = pPr.find(qn('w:ind'))
                if ind is None:
                    ind = OxmlElement('w:ind')
                    pPr.append(ind)
                # hanging перекрывает firstLine, а символьные и start-отступы
                # могут перекрывать заданные значения в твипах.
                for attr in ('hanging', 'hangingChars', 'firstLineChars', 'leftChars', 'start', 'startChars'):
                    ind.attrib.pop(qn('w:' + attr), None)
                ind.set(qn('w:left'), '0')
                ind.set(qn('w:firstLine'), '709')
    except Exception:
        debug_exception()
        pass


def split_paragraph_by_soft_breaks(p_elm) -> List[Any]:
    """
    Разделяет параграф <w:p> по мягким переносам строк <w:br/> на отдельные параграфы <w:p>,
    сохраняя свойства параграфа (w:pPr) и свойства фрагментов текста (w:rPr).
    Исключает разрывы страниц (w:br w:type="page").
    """
    brs = p_elm.xpath('.//w:br[not(@w:type) or @w:type="textWrapping"]')
    if not brs:
        return [p_elm]

    orig_pPr = p_elm.pPr
    result_ps = []
    cur_p = OxmlElement('w:p')
    if orig_pPr is not None:
        cur_p.append(copy.deepcopy(orig_pPr))

    for child in list(p_elm):
        if child.tag.endswith('}pPr'):
            continue
        if child.tag.endswith('}r'):
            rPr = child.rPr
            cur_r = OxmlElement('w:r')
            if rPr is not None:
                cur_r.append(copy.deepcopy(rPr))
            for sub in list(child):
                if sub.tag.endswith('}rPr'):
                    continue
                if sub.tag.endswith('}br') and (not sub.get(qn('w:type')) or sub.get(qn('w:type')) == 'textWrapping'):
                    if len(cur_r) > (1 if rPr is not None else 0):
                        cur_p.append(cur_r)
                    result_ps.append(cur_p)
                    cur_p = OxmlElement('w:p')
                    if orig_pPr is not None:
                        cur_p.append(copy.deepcopy(orig_pPr))
                    cur_r = OxmlElement('w:r')
                    if rPr is not None:
                        cur_r.append(copy.deepcopy(rPr))
                else:
                    cur_r.append(sub)
            if len(cur_r) > (1 if rPr is not None else 0):
                cur_p.append(cur_r)
        else:
            cur_p.append(child)

    result_ps.append(cur_p)
    return result_ps



def format_footnotes_xml(doc):
    """Форматирует текст, маркеры и разделитель подстрочных сносок."""
    from .notes import format_notes
    return format_notes(doc)


def clamp_drawing_width(paragraph, max_width_mm: float = cfg.CONTENT_WIDTH_MM, *, max_height_mm=None):
    """
    Масштабирует изображения, выходящие за пределы рабочей полосы (170 мм = 6120000 EMU),
    пропорционально уменьшая их ширину и высоту (п. 7.7.1 СТО).
    Использует namespace-agnostic XPath с local-name() для устойчивости к произвольным
    декларациям пространств имен DrawingML.
    """
    if paragraph is None:
        return
    p_elm = getattr(paragraph, '_p', getattr(paragraph, '_element', None))
    if p_elm is None:
        return

    max_emu = int(max_width_mm * 36000)
    max_height_emu = int(max_height_mm * 36000) if max_height_mm is not None else None
    composite = sum(1 for _ in p_elm.iter(qn('pic:pic'))) > 1
    try:
        # DrawingML элементы (wp:inline, wp:anchor) через local-name()
        for extent in safe_xpath(p_elm, './/*[local-name()="inline" or local-name()="anchor"]/*[local-name()="extent"]'):
            cx_str = extent.get('cx')
            cy_str = extent.get('cy')
            if cx_str and cy_str:
                cx = int(cx_str)
                cy = int(cy_str)
                if cx > 0 and cy > 0 and (cx > max_emu or (max_height_emu is not None and cy > max_height_emu)):
                    from .figures import _single_picture
                    drawing_parent = extent.getparent()
                    if composite or drawing_parent is None or not _single_picture(drawing_parent):
                        part = getattr(paragraph, 'part', None)
                        if part is not None:
                            warnings = getattr(part, '_layout_warnings', [])
                            warnings.append('Составной рисунок/диаграмма выходит за рабочую область страницы; внутренние размеры объектов сохранены, уменьшите блок в Word')
                            part._layout_warnings = warnings
                        continue
                    scale = min(1.0, max_emu / cx, max_height_emu / cy if max_height_emu is not None else 1.0)
                    new_cx = int(cx * scale)
                    new_cy = int(cy * scale)
                    extent.set('cx', str(new_cx))
                    extent.set('cy', str(new_cy))

                    drawing_parent = extent.getparent()
                    if drawing_parent is not None:
                        for a_ext in safe_xpath(drawing_parent, './/*[local-name()="xfrm"]/*[local-name()="ext"]'):
                            a_ext.set('cx', str(new_cx))
                            a_ext.set('cy', str(new_cy))
    except Exception:
        debug_exception()
        pass


def is_list_paragraph(paragraph) -> bool:
    """
    True, если абзац входит в список Word: нумерация задана прямо в абзаце (w:numPr)
    либо наследуется от стиля (в том числе от базового стиля). numId=0 – список явно отключён.
    Определение по имени стиля («list», «bullet») ненадёжно и здесь не используется.
    """
    p = getattr(paragraph, '_p', None)
    if p is None:
        return False
    pPr = p.find(qn('w:pPr'))
    if pPr is not None:
        numPr = pPr.find(qn('w:numPr'))
        if numPr is not None:
            numId = numPr.find(qn('w:numId'))
            return not (numId is not None and numId.get(qn('w:val')) == '0')
    style = getattr(paragraph, 'style', None)
    seen = 0
    while style is not None and seen < 10:
        s_el = getattr(style, 'element', None)
        s_pPr = s_el.find(qn('w:pPr')) if s_el is not None else None
        if s_pPr is not None and s_pPr.find(qn('w:numPr')) is not None:
            return True
        style = getattr(style, 'base_style', None)
        seen += 1
    return False


def parse_numbering_definitions(doc):
    """
    Парсит word/numbering.xml и возвращает отображение:
    numId -> {ilvl: {'fmt': str, 'lvlText': str, 'start': int}}
    """
    definitions = {}
    try:
        num_part = getattr(doc.part, 'numbering_part', None)
        if num_part is None:
            return definitions
        num_elm = getattr(num_part, 'element', None)
        if num_elm is None:
            return definitions

        abstract_nums = {}
        for abs_elm in num_elm.findall('.//' + qn('w:abstractNum')):
            abs_id = abs_elm.get(qn('w:abstractNumId'))
            if not abs_id:
                continue
            levels = {}
            for lvl in abs_elm.findall('.//' + qn('w:lvl')):
                ilvl = lvl.get(qn('w:ilvl'), '0')
                fmt_elm = lvl.find(qn('w:numFmt'))
                fmt_val = fmt_elm.get(qn('w:val')) if fmt_elm is not None else 'decimal'
                txt_elm = lvl.find(qn('w:lvlText'))
                txt_val = txt_elm.get(qn('w:val')) if txt_elm is not None else None
                start_elm = lvl.find(qn('w:start'))
                try:
                    start_val = int(start_elm.get(qn('w:val'), '1')) if start_elm is not None else 1
                except (ValueError, TypeError):
                    debug_exception()
                    start_val = 1
                try:
                    ilvl_int = int(ilvl)
                except ValueError:
                    debug_exception()
                    ilvl_int = 0
                restart = lvl.find(qn('w:lvlRestart'))
                levels[ilvl_int] = {'fmt': fmt_val, 'lvlText': txt_val, 'start': start_val,
                                   'restart': int(restart.get(qn('w:val'))) if restart is not None else ilvl_int}
            abstract_nums[abs_id] = levels

        for num in num_elm.findall('.//' + qn('w:num')):
            num_id = num.get(qn('w:numId'))
            abs_ref = num.find(qn('w:abstractNumId'))
            if abs_ref is not None:
                abs_val = abs_ref.get(qn('w:val'))
                if abs_val in abstract_nums:
                    definitions[num_id] = copy.deepcopy(abstract_nums[abs_val])
                    for override in num.findall(qn('w:lvlOverride')):
                        level = int(override.get(qn('w:ilvl'), '0'))
                        start = override.find(qn('w:startOverride'))
                        if start is not None and level in definitions[num_id]:
                            definitions[num_id][level]['start'] = int(start.get(qn('w:val'), '1'))
    except Exception:
        debug_exception()
        pass
    return definitions


def get_paragraph_numpr_info(p):
    """
    Извлекает (numId, ilvl) из <w:numPr> абзаца или его стиля.
    """
    p_elm = getattr(p, '_p', None)
    if p_elm is not None:
        pPr = p_elm.find(qn('w:pPr'))
        if pPr is not None:
            numPr = pPr.find(qn('w:numPr'))
            if numPr is not None:
                numId_elm = numPr.find(qn('w:numId'))
                ilvl_elm = numPr.find(qn('w:ilvl'))
                numId = numId_elm.get(qn('w:val')) if numId_elm is not None else None
                ilvl = int(ilvl_elm.get(qn('w:val'), '0')) if ilvl_elm is not None else 0
                if numId is not None:
                    return (numId, ilvl) if numId != '0' else (None, None)

    style = getattr(p, 'style', None)
    seen = 0
    while style is not None and seen < 10:
        s_el = getattr(style, 'element', None)
        s_pPr = s_el.find(qn('w:pPr')) if s_el is not None else None
        if s_pPr is not None:
            numPr = s_pPr.find(qn('w:numPr'))
            if numPr is not None:
                numId_elm = numPr.find(qn('w:numId'))
                ilvl_elm = numPr.find(qn('w:ilvl'))
                numId = numId_elm.get(qn('w:val')) if numId_elm is not None else None
                ilvl = int(ilvl_elm.get(qn('w:val'), '0')) if ilvl_elm is not None else 0
                if numId is not None:
                    return (numId, ilvl) if numId != '0' else (None, None)
        style = getattr(style, 'base_style', None)
        seen += 1
    return None, None


def get_heading_outline_level(p):
    """
    Возвращает числовой уровень w:outlineLvl абзаца или стиля, если задан (0..9).
    """
    p_elm = getattr(p, '_p', None)
    if p_elm is not None:
        pPr = p_elm.find(qn('w:pPr'))
        if pPr is not None:
            out = pPr.find(qn('w:outlineLvl'))
            if out is not None:
                try:
                    return int(out.get(qn('w:val')))
                except (ValueError, TypeError):
                    debug_exception()
                    pass
    style = getattr(p, 'style', None)
    seen = 0
    while style is not None and seen < 10:
        s_el = getattr(style, 'element', None)
        s_pPr = s_el.find(qn('w:pPr')) if s_el is not None else None
        if s_pPr is not None:
            out = s_pPr.find(qn('w:outlineLvl'))
            if out is not None:
                try:
                    return int(out.get(qn('w:val')))
                except (ValueError, TypeError):
                    debug_exception()
                    pass
        style = getattr(style, 'base_style', None)
        seen += 1
    return None


def strip_paragraph_numpr(p):
    """
    Удаляет w:numPr из абзаца и, если стиль содержал нумерацию, явно отключает её (numId=0).
    """
    p_elm = getattr(p, '_p', None)
    if p_elm is None:
        return
    pPr = p_elm.find(qn('w:pPr'))
    if pPr is not None:
        numPr = pPr.find(qn('w:numPr'))
        if numPr is not None:
            pPr.remove(numPr)
        # Если стиль абзаца наследовал список, явно отключаем через numId=0
        style = getattr(p, 'style', None)
        has_style_num = False
        seen = 0
        while style is not None and seen < 10:
            s_el = getattr(style, 'element', None)
            s_pPr = s_el.find(qn('w:pPr')) if s_el is not None else None
            if s_pPr is not None and s_pPr.find(qn('w:numPr')) is not None:
                has_style_num = True
                break
            style = getattr(style, 'base_style', None)
            seen += 1
        if has_style_num:
            n_numPr = OxmlElement('w:numPr')
            n_numId = OxmlElement('w:numId')
            n_numId.set(qn('w:val'), '0')
            n_numPr.append(n_numId)
            pPr.append(n_numPr)


def expand_word_auto_numbered_headings(doc) -> List[Tuple[Any, str]]:
    """
    Определяет заголовки, созданные через автонумерацию Word (<w:numPr>),
    вычисляет их точный иерархический номер (1, 1.1, 1.1.1) и разворачивает
    в явный текст параграфа со сбросом <w:numPr>.
    Это гарантирует их распознавание классификатором как HEADING_1, HEADING_2, HEADING_3.
    """
    import re
    num_definitions = parse_numbering_definitions(doc)
    counters_by_num = {}
    global_heading_counters = [0] * 6
    expanded_headings = []
    levels_by_num = {}
    for paragraph in doc.paragraphs:
        num_id, ilvl = get_paragraph_numpr_info(paragraph)
        if num_id is not None:
            levels_by_num.setdefault(num_id, set()).add(ilvl)
    hierarchical_nums = {num_id for num_id, levels in levels_by_num.items() if len(levels) > 1}

    try:
        from .config import RE_HEADING_1, RE_HEADING_2, RE_HEADING_3, RE_HEADING_4
        from .classifier import structural_title, RE_APPENDIX, RE_APPENDIX_SEPARATOR
    except ImportError:
        debug_exception()
        from sto.config import RE_HEADING_1, RE_HEADING_2, RE_HEADING_3, RE_HEADING_4
        from sto.classifier import structural_title, RE_APPENDIX, RE_APPENDIX_SEPARATOR

    in_title_zone = True

    def remember_explicit(num_id, level):
        if num_id is not None:
            counters_by_num[num_id] = global_heading_counters[:level + 1] + [None] * (5 - level)

    for p in doc.paragraphs:
        text = p.text.strip()
        if not text:
            continue

        # Проверка перехода из титульной зоны в основной текст
        st = structural_title(p, in_title_assignment=in_title_zone)
        if st:
            if any(k in st for k in ['ВВЕДЕНИЕ', 'СОДЕРЖАНИЕ', 'ABSTRACT']):
                in_title_zone = False
            continue

        if RE_APPENDIX_SEPARATOR.match(text) or RE_APPENDIX.match(text):
            in_title_zone = False
            continue

        num_id, ilvl = get_paragraph_numpr_info(p)
        style_name = (getattr(p.style, 'name', '') or '').lower()
        outline = get_heading_outline_level(p)
        heading_role = bool(re.search(r'(?:heading|заголовок)\s*[1-4]', style_name)) or (
            outline is not None and 0 <= outline <= 3)
        # Жирное начертание не превращает обычный одноуровневый список
        # в заголовки. Сохраняем numPr, включая повторные проходы анализа.
        if num_id is not None and not heading_role and (
                num_id not in hierarchical_nums or 'list' in style_name or 'список' in style_name):
            continue

        # Если в тексте уже есть явный номер (например, "1.1.1 Наименование"),
        # синхронизируем счетчики и снимаем паразитный w:numPr при наличии
        m_h1 = RE_HEADING_1.match(text)
        m_h2 = RE_HEADING_2.match(text)
        m_h3 = RE_HEADING_3.match(text)
        m_h4 = RE_HEADING_4.match(text)

        if m_h1:
            in_title_zone = False
            global_heading_counters[0] = int(m_h1.group(1))
            for k in range(1, 6):
                global_heading_counters[k] = 0
            remember_explicit(num_id, 0)
            strip_paragraph_numpr(p)
            continue
        elif m_h2:
            in_title_zone = False
            global_heading_counters[0] = int(m_h2.group(1))
            global_heading_counters[1] = int(m_h2.group(2))
            for k in range(2, 6):
                global_heading_counters[k] = 0
            remember_explicit(num_id, 1)
            strip_paragraph_numpr(p)
            continue
        elif m_h3:
            in_title_zone = False
            global_heading_counters[0] = int(m_h3.group(1))
            global_heading_counters[1] = int(m_h3.group(2))
            global_heading_counters[2] = int(m_h3.group(3))
            for k in range(3, 6):
                global_heading_counters[k] = 0
            remember_explicit(num_id, 2)
            strip_paragraph_numpr(p)
            continue
        elif m_h4:
            in_title_zone = False
            global_heading_counters[0] = int(m_h4.group(1))
            global_heading_counters[1] = int(m_h4.group(2))
            global_heading_counters[2] = int(m_h4.group(3))
            global_heading_counters[3] = int(m_h4.group(4))
            for k in range(4, 6):
                global_heading_counters[k] = 0
            remember_explicit(num_id, 3)
            strip_paragraph_numpr(p)
            continue

        # Проверяем наличие автонумерации Word
        num_id, ilvl = get_paragraph_numpr_info(p)
        if num_id is None:
            continue

        num_def = num_definitions.get(num_id, {}).get(ilvl, {})
        fmt_val = num_def.get('fmt')
        if fmt_val == 'bullet' or fmt_val in ('russianLower', 'lowerLetter'):
            continue

        # Проверка: является ли абзац кандидатом в заголовки
        level = None
        style_name = (getattr(p.style, 'name', '') or '').lower()
        for lvl_idx in range(1, 5):
            if f'heading {lvl_idx}' in style_name or f'заголовок {lvl_idx}' in style_name:
                level = lvl_idx - 1
                break

        if level is None:
            out_lvl = get_heading_outline_level(p)
            if out_lvl is not None and 0 <= out_lvl <= 3:
                level = out_lvl

        if level is None:
            # Эвристика для абзацев без стиля заголовка (например, Normal с bold):
            is_bold = (p.runs and all(r.bold for r in p.runs if r.text.strip())) or text.isupper()
            not_list_punct = not text.endswith((';', ':', ','))
            short_len = len(text) < 140
            no_multiple_sentences = len(re.findall(r'[.!?]\s+[А-ЯЁA-Z]', text)) == 0
            if is_bold and not_list_punct and short_len and no_multiple_sentences:
                level = min(max(ilvl, 0), 3)

        if level is None:
            continue

        level = min(max(level, 0), 3)
        in_title_zone = False

        if num_id not in counters_by_num:
            counters_by_num[num_id] = [None] * 6

        counter = counters_by_num[num_id][level]
        counters_by_num[num_id][level] = num_def.get('start', 1) if counter is None else counter + 1
        for k in range(level + 1, 6):
            restart = num_definitions.get(num_id, {}).get(k, {}).get('restart', k)
            if restart and level < restart:
                counters_by_num[num_id][k] = None

        global_heading_counters[level] = counters_by_num[num_id][level]
        for k in range(level + 1, 6):
            global_heading_counters[k] = 0

        # Предки могли находиться в другом numId или иметь явный номер.
        # Сохраняем использованное значение: следующий родитель продолжает
        # последовательность, а не начинает её повторно с единицы.
        for ancestor in range(level):
            if counters_by_num[num_id][ancestor] is None:
                counters_by_num[num_id][ancestor] = max(global_heading_counters[ancestor], 1)

        lvl_text_tmpl = num_def.get('lvlText')
        if lvl_text_tmpl and '%1' in lvl_text_tmpl:
            formatted = lvl_text_tmpl
            for idx_c in range(1, 5):
                c_val = counters_by_num[num_id][idx_c - 1]
                if c_val is None:
                    c_val = max(global_heading_counters[idx_c - 1], 1)
                formatted = formatted.replace(f'%{idx_c}', str(c_val))
            formatted_num = formatted.rstrip('.\t ')
        else:
            parts = []
            for idx_c in range(level + 1):
                val = counters_by_num[num_id][idx_c]
                if val is None:
                    val = max(global_heading_counters[idx_c], 1)
                parts.append(str(val))
            formatted_num = ".".join(parts)

        # Разворачиваем автонумерацию в явный текст
        prefix = f"{formatted_num} "
        if p.runs:
            set_paragraph_text_preserve_bookmarks(p, prefix + p.text.lstrip())
        else:
            p.add_run(prefix + p.text.lstrip())

        strip_paragraph_numpr(p)
        expanded_headings.append((p, formatted_num))
        debug(f'Автонумерация заголовка: {text[:50]!r} -> {formatted_num} (уровень {level + 1})')

    return expanded_headings
