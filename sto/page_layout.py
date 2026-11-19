"""Рабочая ширина по свойствам именно той секции, которой принадлежит блок."""
from docx.section import Section
from docx.oxml.ns import qn


def section_for_block(doc, block=None):
    if block is None:
        return doc.sections[0]
    element = getattr(block, '_element', block)
    body = doc._body._element
    while element.getparent() is not None and element.getparent() is not body:
        element = element.getparent()
    if element.getparent() is not body:
        raise ValueError('Блок не принадлежит основному тексту документа')
    # sectPr в завершающем абзаце описывает предшествующую секцию,
    # включая сам этот абзац. Последняя секция хранит sectPr прямо в body.
    props = element.find('./' + qn('w:pPr') + '/' + qn('w:sectPr'))
    if props is None:
        props = next((n for sibling in element.itersiblings()
                      for n in ([sibling] if sibling.tag == qn('w:sectPr') else
                                sibling.findall('./' + qn('w:pPr') + '/' + qn('w:sectPr')))), None)
    if props is None:
        raise ValueError('Не найдены свойства секции для блока')
    return Section(props, doc.part)


def content_width_mm(doc, block=None):
    section = section_for_block(doc, block)
    gutter = section.gutter.mm if section.gutter is not None else 0
    width = section.page_width.mm - section.left_margin.mm - section.right_margin.mm - gutter
    if width <= 0:
        raise ValueError('Поля секции не оставляют места для текста')
    return width


def section_contents(doc, items):
    """Зоны секции и наличие иллюстраций, таблиц или листингов для A3."""
    from .title_layout import iter_zoned_blocks

    material_tags = {qn(name) for name in ('w:drawing', 'w:pict', 'w:object', 'w:tbl')}
    object_tags = material_tags | {qn('m:oMath'), qn('m:oMathPara')}
    scopes, current = {}, None
    for block in reversed(list(doc._body._element)):
        if block.tag == qn('w:sectPr'):
            current = block
        else:
            own = block.find('./' + qn('w:pPr') + '/' + qn('w:sectPr'))
            if own is not None:
                current = own
        scopes[block] = current
    zones = {section._sectPr: set() for section in doc.sections}
    materials = set()
    for block, zone, role in iter_zoned_blocks(doc, items):
        section = scopes.get(block)
        if section not in zones or block.tag == qn('w:sectPr'):
            continue
        # sdt, customXml и служебные метки могут быть обычными элементами
        # lxml: их xpath не получает пространство имён python-docx автоматически.
        significant = bool(''.join(block.itertext()).strip()) or any(node.tag in object_tags for node in block.iter())
        if significant:
            zones[section].add(zone)
        if zone in ('BODY', 'APPENDIX') and (role == 'CODE_BLOCK' or any(
                node.tag in material_tags for node in block.iter())):
            materials.add(section)
    return zones, materials


def section_zones(doc, items):
    """Зоны значимого содержимого секции."""
    return section_contents(doc, items)[0]


def paper_format(section):
    if section.page_width is None or section.page_height is None:
        return None
    short, long = sorted((section.page_width.mm, section.page_height.mm))
    for name, width, height in (('A4', 210, 297), ('A3', 297, 420), ('A2', 420, 594), ('A1', 594, 841)):
        if abs(short - width) < 2 and abs(long - height) < 2:
            return name
    return 'custom'


def allows_a3(section, zones, materials):
    return section._sectPr in materials or 'APPENDIX' in zones.get(section._sectPr, ())


def large_page_status(section, contexts):
    if paper_format(section) not in ('A2', 'A1'):
        return 'ordinary'
    zones = contexts.get(section._sectPr, set())
    if zones == {'APPENDIX'}:
        return 'appendix'
    return 'mixed' if 'APPENDIX' in zones else 'body'
