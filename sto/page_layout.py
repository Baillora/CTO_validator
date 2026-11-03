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


def section_zones(doc, items):
    """Зоны значимого содержимого секции, а не только её последнего абзаца."""
    metadata = {p._p: zone.value for p, zone, _, _ in items}
    object_tags = {qn(name) for name in ('w:drawing', 'w:pict', 'm:oMath', 'm:oMathPara')}
    scopes, current = {}, None
    for block in reversed(list(doc._body._element)):
        if block.tag == qn('w:sectPr'):
            current = block
        else:
            own = block.find('./' + qn('w:pPr') + '/' + qn('w:sectPr'))
            if own is not None:
                current = own
        scopes[block] = current
    result = {section._sectPr: set() for section in doc.sections}
    zone = 'TITLE_ASSIGNMENT'
    for block in doc._body._element:
        zone = metadata.get(block, zone)
        if block.tag == qn('w:sectPr'):
            continue
        # sdt, customXml и служебные метки могут быть обычными элементами
        # lxml: их xpath не получает пространство имён python-docx автоматически.
        significant = bool(''.join(block.itertext()).strip()) or any(node.tag in object_tags for node in block.iter())
        if significant and scopes.get(block) in result:
            result[scopes[block]].add(zone)
    return result


def large_page_status(section, contexts):
    if section.page_width is None or section.page_height is None:
        return 'ordinary'
    dims = sorted((section.page_width.mm, section.page_height.mm))
    large = any(all(abs(v - e) < 2 for v, e in zip(dims, size)) for size in ((420, 594), (594, 841)))
    if not large:
        return 'ordinary'
    zones = contexts.get(section._sectPr, set())
    if zones == {'APPENDIX'}:
        return 'appendix'
    return 'mixed' if 'APPENDIX' in zones else 'body'
